'use strict';
// 운영 기록 xlsx 단일 파일을 Vercel Blob(비공개)에 누적 저장한다.
// 일/월 쓰기 한도 카운터는 xlsx 안의 숨김 시트(_meta)에 함께 저장한다.
const ExcelJS = require('exceljs');
const blob = require('@vercel/blob');

const XLSX_PATH = process.env.XLSX_PATH || 'planetarium-log.xlsx';
const MAIN_SHEET = '운영기록';
const META_SHEET = '_meta';
const HEADERS = ['날짜', '운영자', '단체명', '인원수', '스크립트', '돔영상물',
  '시스템 이상 유무', '시스템 조치사항', '프로젝터 이상 유무', '프로젝터 조치사항'];
const COL_WIDTHS = [20, 12, 22, 9, 22, 22, 16, 34, 18, 34];

function limits() {
  return {
    daily: parseInt(process.env.DAILY_LIMIT || '20', 10),
    monthly: parseInt(process.env.MONTHLY_LIMIT || '300', 10)
  };
}

class LimitError extends Error {
  constructor(code, message) { super(message); this.code = code; }
}

function kstParts(date) {
  const k = new Date(date.getTime() + 9 * 3600 * 1000);
  const p = function (n) { return String(n).padStart(2, '0'); };
  const ymd = k.getUTCFullYear() + '-' + p(k.getUTCMonth() + 1) + '-' + p(k.getUTCDate());
  return { ymd: ymd, ym: ymd.slice(0, 7), full: ymd + ' ' + p(k.getUTCHours()) + ':' + p(k.getUTCMinutes()) + ':' + p(k.getUTCSeconds()) };
}

function newWorkbook() {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'NYSC Planetarium';
  const ws = wb.addWorksheet(MAIN_SHEET, { views: [{ state: 'frozen', ySplit: 1 }] });
  ws.columns = HEADERS.map(function (h, i) { return { header: h, width: COL_WIDTHS[i] }; });
  ws.getRow(1).font = { bold: true };
  ws.getRow(1).alignment = { vertical: 'middle', horizontal: 'center' };
  ws.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE8ECF8' } };
  const meta = wb.addWorksheet(META_SHEET, { state: 'veryHidden' });
  meta.addRow(['날짜', '건수']);
  return wb;
}

async function streamToBuffer(stream) {
  const chunks = [];
  const reader = stream.getReader();
  for (;;) {
    const r = await reader.read();
    if (r.done) break;
    chunks.push(Buffer.from(r.value));
  }
  return Buffer.concat(chunks);
}

async function loadCurrent() {
  const res = await blob.get(XLSX_PATH, { access: 'private' });
  if (!res || res.statusCode === 404) return null;
  const buf = await streamToBuffer(res.stream);
  return { buffer: buf, etag: res.blob.etag };
}

// 한도 확인 후 한 행 추가. 이번 호출로 기록되는 건수 기준(일/월).
function appendToWorkbook(wb, rec, now) {
  const lim = limits();
  const t = kstParts(now);
  const meta = wb.getWorksheet(META_SHEET) || wb.addWorksheet(META_SHEET, { state: 'veryHidden' });
  let dayRow = null, monthTotal = 0, dayCount = 0;
  meta.eachRow(function (row, n) {
    if (n === 1) return;
    const d = String(row.getCell(1).value || '');
    const c = Number(row.getCell(2).value) || 0;
    if (d.slice(0, 7) === t.ym) monthTotal += c;
    if (d === t.ymd) { dayRow = row; dayCount = c; }
  });
  if (dayCount >= lim.daily) throw new LimitError('limit_daily', '오늘 등록 가능 횟수(' + lim.daily + '회)를 초과했습니다.');
  if (monthTotal >= lim.monthly) throw new LimitError('limit_monthly', '이번 달 등록 가능 횟수(' + lim.monthly + '회)를 초과했습니다.');
  if (dayRow) dayRow.getCell(2).value = dayCount + 1; else meta.addRow([t.ymd, 1]);

  const ws = wb.getWorksheet(MAIN_SHEET);
  const headcount = /^\d+$/.test(rec.headcount) ? Number(rec.headcount) : rec.headcount;
  ws.addRow([t.full, rec.operator, rec.groupName, headcount, rec.scriptType, rec.domeVideo,
    rec.systemIssue, rec.systemNote, rec.projectorIssue, rec.projectorNote]);
  return { ymd: t.ymd, dayCount: dayCount + 1 };
}

async function appendRecord(rec, now) {
  now = now || new Date();
  for (let attempt = 0; attempt < 4; attempt++) {
    const cur = await loadCurrent();
    let wb;
    if (cur) { wb = new ExcelJS.Workbook(); await wb.xlsx.load(cur.buffer); } else { wb = newWorkbook(); }
    const info = appendToWorkbook(wb, rec, now);
    const out = Buffer.from(await wb.xlsx.writeBuffer());
    try {
      await blob.put(XLSX_PATH, out, {
        access: 'private',
        allowOverwrite: !!cur,
        ifMatch: cur ? cur.etag : undefined,
        contentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        cacheControlMaxAge: 60
      });
      return info;
    } catch (e) {
      const conflict = (blob.BlobPreconditionFailedError && e instanceof blob.BlobPreconditionFailedError) ||
        /already exists|precondition/i.test(String(e && e.message));
      if (!conflict || attempt === 3) throw e;
    }
  }
}

async function readFile() {
  const res = await blob.get(XLSX_PATH, { access: 'private' });
  if (!res || res.statusCode === 404) return null;
  return streamToBuffer(res.stream);
}

// 조회용: 메인 시트를 행 배열로 변환 (헤더 제외, 최신 행이 먼저)
async function readRows() {
  const buf = await readFile();
  if (!buf) return { headers: HEADERS, rows: [] };
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buf);
  const ws = wb.getWorksheet(MAIN_SHEET);
  const rows = [];
  if (ws) {
    ws.eachRow(function (row, n) {
      if (n === 1) return;
      const vals = [];
      for (let c = 1; c <= HEADERS.length; c++) {
        const v = row.getCell(c).value;
        vals.push(v === null || v === undefined ? '' : (typeof v === 'object' && v.text ? String(v.text) : String(v)));
      }
      rows.push(vals);
    });
  }
  rows.reverse();
  return { headers: HEADERS, rows: rows };
}

module.exports = { appendRecord, readFile, readRows, LimitError, kstParts, limits, MAIN_SHEET, META_SHEET };
