'use strict';
// POST /api/admin  — 관리자 전용 기록 추가/수정/삭제 (ADMIN_KEY 필요)
// 보호 순서: 메서드 → Origin → 본문 크기 → IP 요청 제한 → 실패 횟수 차단 → 관리자 키 → 입력 검증 → Blob
const guard = require('../lib/guard');
const store = require('../lib/store');
const validateMod = require('../lib/validate');

const MAX_BODY = 8192;
const DATE_RE = /^(\d{4}-\d{2}-\d{2} \d{2}:\d{2})(:\d{2})?$/; // 초가 오면 버린다
const NCOL = 13; // 날짜~프로젝터(10) + 좌석 + 구분 + 수리·점검내역

// kind: 'ops'(운영기록) | 'repair'(수리 점검내역) → 시트 한 행(13칸) 또는 오류
function buildRow(kind, v) {
  const dm = DATE_RE.exec(typeof v.date === 'string' ? v.date.trim() : '');
  const date = dm ? dm[1] : '';
  if (!dm || isNaN(Date.parse(date.replace(' ', 'T') + ':00Z'))) return { error: '날짜는 YYYY-MM-DD HH:MM 형식이어야 합니다.' };
  if (kind === 'repair') {
    const operator = validateMod.str(v.operator, 30);
    const note = validateMod.str(v.repairNote, 1200);
    if (operator === null || note === null) return { error: '입력값이 너무 깁니다.' };
    if (!operator || !note) return { error: '점검자와 수리·점검내역을 입력해야 합니다.' };
    return { vals: [date, operator, null, null, null, null, null, null, null, null, null, store.KIND_REPAIR, note] };
  }
  const chk = validateMod.validate(v);
  if (chk.error) return { error: chk.error };
  const r = chk.rec;
  return { vals: [date, r.operator, r.groupName, Number(r.headcount), r.scriptType, r.domeVideo,
    r.systemIssue, r.systemNote, r.projectorIssue, r.projectorNote, r.seat, null, null] };
}

module.exports = async function handler(req, res) {
  const corsOk = guard.applyCors(req, res);
  if (req.method === 'OPTIONS') { res.statusCode = corsOk ? 204 : 403; return res.end(); }
  if (!corsOk) return guard.sendJson(res, 403, { result: 'error', code: 'origin', message: '허용되지 않은 출처입니다.' });
  if (req.method !== 'POST') return guard.sendJson(res, 405, { result: 'error', code: 'method', message: 'POST만 허용됩니다.' });
  if (!process.env.ADMIN_KEY) return guard.sendJson(res, 503, { result: 'error', code: 'disabled', message: '관리자 기능이 설정되지 않았습니다.' });

  const len = Number(req.headers['content-length'] || 0);
  if (len > MAX_BODY) return guard.sendJson(res, 413, { result: 'error', code: 'size', message: '요청이 너무 큽니다.' });

  const ip = guard.clientIp(req);
  if (guard.rateLimited('admin', ip, 30, 10 * 60 * 1000)) {
    return guard.sendJson(res, 429, { result: 'error', code: 'rate', message: '요청이 너무 잦습니다. 잠시 후 다시 시도하세요.' });
  }
  if (guard.rateBlocked('adminfail', ip, 5, 10 * 60 * 1000)) {
    return guard.sendJson(res, 429, { result: 'error', code: 'locked', message: '인증 실패가 반복되어 잠시 차단되었습니다. 10분 뒤 다시 시도하세요.' });
  }

  let body = req.body;
  try {
    if (typeof body === 'string') body = JSON.parse(body);
    else if (Buffer.isBuffer(body)) body = JSON.parse(body.toString('utf8'));
  } catch (e) { body = null; }
  if (!body || typeof body !== 'object') return guard.sendJson(res, 400, { result: 'error', code: 'body', message: '요청 형식이 올바르지 않습니다.' });
  if (JSON.stringify(body).length > MAX_BODY) return guard.sendJson(res, 413, { result: 'error', code: 'size', message: '요청이 너무 큽니다.' });

  if (!guard.safeEqual(String(body.adminKey || ''), String(process.env.ADMIN_KEY))) {
    guard.rateLimited('adminfail', ip, 5, 10 * 60 * 1000);
    return guard.sendJson(res, 401, { result: 'error', code: 'key', message: '관리자 비밀번호가 올바르지 않습니다.' });
  }

  const action = body.action;
  if (action === 'check') return guard.sendJson(res, 200, { result: 'success' });
  if (action === 'normalize') {
    try { await store.normalizeAll(); return guard.sendJson(res, 200, { result: 'success' }); }
    catch (e) {
      if (e instanceof store.AdminError) return guard.sendJson(res, 404, { result: 'error', code: e.code, message: e.message });
      console.error('normalize failed:', e && e.message);
      return guard.sendJson(res, 500, { result: 'error', code: 'server', message: '처리 중 오류가 발생했습니다.' });
    }
  }
  if (action !== 'update' && action !== 'delete' && action !== 'create') return guard.sendJson(res, 400, { result: 'error', code: 'action', message: '알 수 없는 요청입니다.' });

  try {
    if (action === 'create') {
      const kind = body.kind === 'repair' ? 'repair' : 'ops';
      const built = buildRow(kind, body.values || {});
      if (built.error) return guard.sendJson(res, 400, { result: 'error', code: 'invalid', message: built.error });
      await store.insertRecord(built.vals);
      return guard.sendJson(res, 200, { result: 'success' });
    }

    const rowNo = body.row;
    const orig = body.orig;
    if (!Number.isInteger(rowNo) || !Array.isArray(orig) || orig.length !== NCOL || orig.some(function (v) { return typeof v !== 'string'; })) {
      return guard.sendJson(res, 400, { result: 'error', code: 'invalid', message: '대상 기록 정보가 올바르지 않습니다.' });
    }
    if (action === 'delete') {
      await store.deleteRow(rowNo, orig);
      return guard.sendJson(res, 200, { result: 'success' });
    }
    const kind = orig[11] === store.KIND_REPAIR ? 'repair' : 'ops';
    const built = buildRow(kind, body.values || {});
    if (built.error) return guard.sendJson(res, 400, { result: 'error', code: 'invalid', message: built.error });
    await store.updateRow(rowNo, orig, built.vals);
    return guard.sendJson(res, 200, { result: 'success' });
  } catch (e) {
    if (e instanceof store.AdminError) {
      return guard.sendJson(res, e.code === 'conflict' ? 409 : 404, { result: 'error', code: e.code, message: e.message });
    }
    console.error('admin failed:', e && e.message);
    return guard.sendJson(res, 500, { result: 'error', code: 'server', message: '처리 중 오류가 발생했습니다.' });
  }
};
