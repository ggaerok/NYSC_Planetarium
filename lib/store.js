'use strict';
// 운영 기록 xlsx 단일 파일을 Vercel Blob(비공개)에 누적 저장한다.
// 일/월 쓰기 한도 카운터는 xlsx 안의 숨김 시트(_meta)에 함께 저장한다.
const ExcelJS = require('exceljs');
const blob = require('@vercel/blob');

const XLSX_PATH = process.env.XLSX_PATH || 'planetarium-log.xlsx';
const MAIN_SHEET = '운영기록';
const META_SHEET = '_meta';
const HEADERS = ['날짜', '운영자', '단체명', '인원수', '스크립트', '돔영상물',
  '시스템 이상 유무', '시스템 조치사항', '프로젝터 이상 유무', '프로젝터 조치사항', '좌석',
  '구분', '수리·점검내역'];
const COL_WIDTHS = [20, 12, 22, 9, 22, 22, 16, 34, 18, 34, 40, 10, 50];
const KIND_REPAIR = '수리점검'; // '구분' 열 값(L열). 비어 있으면 일반 운영기록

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
  return { ymd: ymd, ym: ymd.slice(0, 7), full: ymd + ' ' + p(k.getUTCHours()) + ':' + p(k.getUTCMinutes()) };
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
    rec.systemIssue, rec.systemNote, rec.projectorIssue, rec.projectorNote, rec.seat || '']);
  ensureHeaders(ws);
  normalizeDates(ws);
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

// '초'는 기록하지 않는다: 기존 값 'YYYY-MM-DD HH:MM:SS' → 'YYYY-MM-DD HH:MM'
function normDate(v) {
  const m = /^(\d{4}-\d{2}-\d{2} \d{2}:\d{2}):\d{2}$/.exec(String(v));
  return m ? m[1] : String(v);
}
// 파일 안의 모든 기록 날짜에서 초를 지운다(바뀐 행이 있으면 true)
function normalizeDates(ws) {
  let changed = false;
  ws.eachRow(function (row, n) {
    if (n === 1) return;
    const cell = row.getCell(1);
    const cur = cellStr(cell.value), nd = normDate(cur);
    if (nd !== cur) { cell.value = nd; changed = true; }
  });
  return changed;
}

function cellStr(v) {
  return v === null || v === undefined ? '' : (typeof v === 'object' && v.text ? String(v.text) : String(v));
}
function rowVals(row) {
  const vals = [];
  for (let c = 1; c <= HEADERS.length; c++) vals.push(cellStr(row.getCell(c).value));
  vals[0] = normDate(vals[0]);
  return vals;
}

// 조회용: 메인 시트를 행 배열로 변환 (헤더 제외, 최신 행이 먼저). nos는 시트의 행 번호(수정/삭제 식별용).
async function readRows() {
  const buf = await readFile();
  if (!buf) return { headers: HEADERS, rows: [], nos: [] };
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buf);
  const ws = wb.getWorksheet(MAIN_SHEET);
  const rows = [], nos = [];
  if (ws) {
    ws.eachRow(function (row, n) {
      if (n === 1) return;
      rows.push(rowVals(row));
      nos.push(n);
    });
  }
  rows.reverse(); nos.reverse();
  return { headers: HEADERS, rows: rows, nos: nos };
}

// 기존 파일에 없는 '좌석', '구분', '수리·점검내역'(K~M열) 머리글을 보강
function ensureHeaders(ws) {
  for (let c = 11; c <= HEADERS.length; c++) {
    const cell = ws.getRow(1).getCell(c);
    if (!cell.value) {
      cell.value = HEADERS[c - 1];
      cell.font = { bold: true };
      cell.alignment = { vertical: 'middle', horizontal: 'center' };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE8ECF8' } };
      ws.getColumn(c).width = COL_WIDTHS[c - 1];
    }
  }
}

// 날짜 오름차순(오래된 것 위) 유지: 같은 날짜면 기존 행 뒤에 넣는다
function insertSorted(ws, vals) {
  let pos = 0;
  for (let n = 2; n <= ws.rowCount; n++) {
    if (normDate(cellStr(ws.getRow(n).getCell(1).value)) > vals[0]) { pos = n; break; }
  }
  if (pos) ws.insertRow(pos, vals); else ws.addRow(vals);
}

class AdminError extends Error {
  constructor(code, message) { super(message); this.code = code; }
}

// 관리자 수정/삭제: 대상 행이 조회 당시 내용과 같을 때만 반영(낙관적 동시성).
// 하루 첫 수정 직전 상태는 backup/ 아래에 보관한다.
async function mutateWb(check, apply, allowCreate) {
  for (let attempt = 0; attempt < 4; attempt++) {
    const cur = await loadCurrent();
    let wb;
    if (cur) { wb = new ExcelJS.Workbook(); await wb.xlsx.load(cur.buffer); }
    else if (allowCreate) { wb = newWorkbook(); }
    else throw new AdminError('notfound', '기록 파일이 없습니다.');
    const ws = wb.getWorksheet(MAIN_SHEET);
    if (!ws) throw new AdminError('notfound', '기록 시트를 찾을 수 없습니다.');
    if (check) check(ws);
    ensureHeaders(ws);
    normalizeDates(ws);
    apply(ws);
    const out = Buffer.from(await wb.xlsx.writeBuffer());
    const today = kstParts(new Date()).ymd;
    if (cur && global.__bkDay !== today) {
      try {
        await blob.put('backup/' + today + '-' + XLSX_PATH, cur.buffer, {
          access: 'private', allowOverwrite: false,
          contentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        });
      } catch (e) { /* 이미 오늘 백업이 있으면 그대로 진행 */ }
      global.__bkDay = today;
    }
    try {
      await blob.put(XLSX_PATH, out, {
        access: 'private', allowOverwrite: !!cur, ifMatch: cur ? cur.etag : undefined,
        contentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        cacheControlMaxAge: 60
      });
      return true;
    } catch (e) {
      const conflict = (blob.BlobPreconditionFailedError && e instanceof blob.BlobPreconditionFailedError) ||
        /precondition|already exists/i.test(String(e && e.message));
      if (!conflict || attempt === 3) throw e;
    }
  }
}

// 대상 행이 조회 당시 내용과 같을 때만 반영(낙관적 동시성)
function mutateRow(rowNo, orig, apply) {
  return mutateWb(function (ws) {
    if (!Number.isInteger(rowNo) || rowNo < 2 || rowNo > ws.rowCount) throw new AdminError('conflict', '대상 기록을 찾을 수 없습니다. 새로고침 후 다시 시도하세요.');
    const now = rowVals(ws.getRow(rowNo));
    if (now.length !== orig.length || now.some(function (v, i) { return v !== String(orig[i]); })) {
      throw new AdminError('conflict', '그 사이 기록이 바뀌었습니다. 새로고침 후 다시 시도하세요.');
    }
  }, function (ws) { apply(ws, ws.getRow(rowNo)); }, false);
}

function updateRow(rowNo, orig, vals) {
  return mutateRow(rowNo, orig, function (ws, row) {
    if (vals[0] === orig[0]) {
      for (let c = 0; c < HEADERS.length; c++) row.getCell(c + 1).value = vals[c];
      row.commit();
    } else { // 날짜가 바뀌면 날짜 순서에 맞는 위치로 옮긴다
      ws.spliceRows(rowNo, 1);
      insertSorted(ws, vals);
    }
  });
}
function deleteRow(rowNo, orig) {
  return mutateRow(rowNo, orig, function (ws) { ws.spliceRows(rowNo, 1); });
}
// 기존 기록의 '초' 정리(모든 쓰기에서도 자동 수행되지만, 즉시 정리하고 싶을 때 사용)
function normalizeAll() {
  return mutateWb(null, function () {}, false);
}
// 관리자 수기 추가: 날짜 순서에 맞는 위치에 삽입 (일/월 제출 한도에는 포함하지 않음)
function insertRecord(vals) {
  return mutateWb(null, function (ws) { insertSorted(ws, vals); }, true);
}

module.exports = { appendRecord, readFile, readRows, updateRow, deleteRow, insertRecord, normalizeAll, AdminError, KIND_REPAIR, LimitError, kstParts, limits, MAIN_SHEET, META_SHEET };
