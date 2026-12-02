'use strict';
// 공통 보호 로직: 키 비교, CORS, 메모리 기반 요청 제한(Blob을 건드리기 전 단계에서 사용)
const crypto = require('crypto');

function safeEqual(a, b) {
  if (typeof a !== 'string' || typeof b !== 'string' || !a || !b) return false;
  const ha = crypto.createHash('sha256').update(a).digest();
  const hb = crypto.createHash('sha256').update(b).digest();
  return crypto.timingSafeEqual(ha, hb);
}

function allowedOrigins() {
  return String(process.env.ALLOWED_ORIGINS || '')
    .split(',').map(function (s) { return s.trim(); }).filter(Boolean);
}

// Origin 헤더가 있으면 허용 목록(또는 동일 출처)만 통과. 없으면(서버/curl) 키 검사에 맡긴다.
function applyCors(req, res) {
  const origin = req.headers.origin;
  res.setHeader('Vary', 'Origin');
  if (!origin) return true;
  const host = req.headers.host;
  const sameOrigin = host && (origin === 'https://' + host || origin === 'http://' + host);
  if (sameOrigin || allowedOrigins().indexOf(origin) !== -1) {
    res.setHeader('Access-Control-Allow-Origin', origin);
    res.setHeader('Access-Control-Allow-Methods', 'POST, GET, OPTIONS');
    res.setHeader('Access-Control-Allow-Headers', 'Content-Type');
    res.setHeader('Access-Control-Max-Age', '600');
    return true;
  }
  return false;
}

function clientIp(req) {
  const xff = String(req.headers['x-forwarded-for'] || '').split(',')[0].trim();
  return xff || (req.socket && req.socket.remoteAddress) || 'unknown';
}

// 인스턴스 메모리 기반 단순 제한(최선 노력). 권위 있는 한도는 xlsx 안의 일/월 카운터가 담당.
const buckets = new Map();
function rateLimited(name, ip, max, windowMs) {
  const key = name + '|' + ip;
  const now = Date.now();
  const arr = (buckets.get(key) || []).filter(function (t) { return now - t < windowMs; });
  if (arr.length >= max) { buckets.set(key, arr); return true; }
  arr.push(now);
  buckets.set(key, arr);
  if (buckets.size > 5000) buckets.clear();
  return false;
}

// 카운트를 늘리지 않고 이미 한도에 도달했는지만 확인
function rateBlocked(name, ip, max, windowMs) {
  const now = Date.now();
  const arr = (buckets.get(name + '|' + ip) || []).filter(function (t) { return now - t < windowMs; });
  return arr.length >= max;
}

function sendJson(res, status, body) {
  res.statusCode = status;
  res.setHeader('Content-Type', 'application/json; charset=utf-8');
  res.setHeader('Cache-Control', 'no-store');
  res.end(JSON.stringify(body));
}

module.exports = { safeEqual, applyCors, clientIp, rateLimited, rateBlocked, sendJson };
