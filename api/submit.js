'use strict';
// POST /api/submit  — 운영 정보 1건을 xlsx에 누적 저장
// 보호 순서: 메서드 → Origin → 본문 크기 → IP 요청 제한 → 쓰기 키 → 입력 검증 → (Blob 접근) 일/월 한도
const guard = require('../lib/guard');
const store = require('../lib/store');
const validateMod = require('../lib/validate');
const validate = validateMod.validate;

const MAX_BODY = 4096;
module.exports = async function handler(req, res) {
  const corsOk = guard.applyCors(req, res);
  if (req.method === 'OPTIONS') { res.statusCode = corsOk ? 204 : 403; return res.end(); }
  if (!corsOk) return guard.sendJson(res, 403, { result: 'error', code: 'origin', message: '허용되지 않은 출처입니다.' });
  if (req.method !== 'POST') return guard.sendJson(res, 405, { result: 'error', code: 'method', message: 'POST만 허용됩니다.' });

  const len = Number(req.headers['content-length'] || 0);
  if (len > MAX_BODY) return guard.sendJson(res, 413, { result: 'error', code: 'size', message: '요청이 너무 큽니다.' });

  if (guard.rateLimited('submit', guard.clientIp(req), 10, 10 * 60 * 1000)) {
    return guard.sendJson(res, 429, { result: 'error', code: 'rate', message: '요청이 너무 잦습니다. 잠시 후 다시 시도하세요.' });
  }

  let body = req.body;
  try {
    if (typeof body === 'string') body = JSON.parse(body);
    else if (Buffer.isBuffer(body)) body = JSON.parse(body.toString('utf8'));
  } catch (e) { body = null; }
  if (!body || typeof body !== 'object') return guard.sendJson(res, 400, { result: 'error', code: 'body', message: '요청 형식이 올바르지 않습니다.' });
  if (JSON.stringify(body).length > MAX_BODY) return guard.sendJson(res, 413, { result: 'error', code: 'size', message: '요청이 너무 큽니다.' });

  if (!guard.safeEqual(String(body.key || ''), String(process.env.WRITE_KEY || ''))) {
    return guard.sendJson(res, 401, { result: 'error', code: 'key', message: '인증에 실패했습니다.' });
  }

  const v = validate(body);
  if (v.error) return guard.sendJson(res, 400, { result: 'error', code: 'invalid', message: v.error });

  // 한도 도달 당일에는 같은 인스턴스에서 Blob을 다시 읽지 않도록 메모리에 표시
  const today = store.kstParts(new Date()).ymd;
  if (global.__capDay === today) {
    return guard.sendJson(res, 429, { result: 'error', code: 'limit_daily', message: '오늘 등록 가능 횟수를 초과했습니다.' });
  }

  try {
    const info = await store.appendRecord(v.rec, new Date());
    return guard.sendJson(res, 200, { result: 'success', todayCount: info.dayCount });
  } catch (e) {
    if (e instanceof store.LimitError) {
      if (e.code === 'limit_daily' || e.code === 'limit_monthly') global.__capDay = today;
      return guard.sendJson(res, 429, { result: 'error', code: e.code, message: e.message });
    }
    console.error('submit failed:', e && e.message);
    return guard.sendJson(res, 500, { result: 'error', code: 'server', message: '저장 중 오류가 발생했습니다.' });
  }
};
