'use strict';
// GET /api/download?token=...  — 누적된 xlsx 파일 다운로드
const guard = require('../lib/guard');
const store = require('../lib/store');

module.exports = async function handler(req, res) {
  if (req.method !== 'GET') return guard.sendJson(res, 405, { result: 'error', message: 'GET만 허용됩니다.' });
  const ip = guard.clientIp(req);
  if (guard.rateLimited('download', ip, 20, 10 * 60 * 1000)) return guard.sendJson(res, 429, { result: 'error', message: '요청이 너무 잦습니다.' });

  const token = String((req.query && req.query.token) || new URL(req.url, 'http://x').searchParams.get('token') || '');
  if (!guard.safeEqual(token, String(process.env.DOWNLOAD_TOKEN || ''))) {
    return guard.sendJson(res, 401, { result: 'error', message: '인증에 실패했습니다.' });
  }
  try {
    const buf = await store.readFile();
    if (!buf) return guard.sendJson(res, 404, { result: 'error', message: '아직 기록이 없습니다.' });
    const name = '천체투영관_운영기록_' + store.kstParts(new Date()).ymd + '.xlsx';
    res.statusCode = 200;
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', "attachment; filename*=UTF-8''" + encodeURIComponent(name));
    res.setHeader('Cache-Control', 'no-store');
    res.setHeader('Content-Length', String(buf.length));
    res.end(buf);
  } catch (e) {
    console.error('download failed:', e && e.message);
    return guard.sendJson(res, 500, { result: 'error', message: '파일을 읽는 중 오류가 발생했습니다.' });
  }
};
