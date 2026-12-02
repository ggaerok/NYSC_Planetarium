'use strict';
// GET /api/records?token=...  — 읽기 전용 조회용 JSON (xlsx 내용을 표로 보여주기 위함)
const guard = require('../lib/guard');
const store = require('../lib/store');

module.exports = async function handler(req, res) {
  if (req.method !== 'GET') return guard.sendJson(res, 405, { result: 'error', message: 'GET만 허용됩니다.' });
  if (guard.rateLimited('records', guard.clientIp(req), 30, 10 * 60 * 1000)) {
    return guard.sendJson(res, 429, { result: 'error', message: '요청이 너무 잦습니다.' });
  }
  const token = String((req.query && req.query.token) || new URL(req.url, 'http://x').searchParams.get('token') || '');
  if (!guard.safeEqual(token, String(process.env.DOWNLOAD_TOKEN || ''))) {
    return guard.sendJson(res, 401, { result: 'error', message: '인증에 실패했습니다.' });
  }
  try {
    const data = await store.readRows();
    return guard.sendJson(res, 200, { result: 'success', headers: data.headers, rows: data.rows, nos: data.nos });
  } catch (e) {
    console.error('records failed:', e && e.message);
    return guard.sendJson(res, 500, { result: 'error', message: '기록을 읽는 중 오류가 발생했습니다.' });
  }
};
