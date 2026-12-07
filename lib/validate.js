'use strict';
// 운영 기록 입력값 검증 (제출/관리자 수정 공용)
const ISSUE = ['정상', '이상'];

function str(v, max) {
  if (v === undefined || v === null) return '';
  const s = String(v).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '').trim();
  return s.length > max ? null : s;
}

function validate(b) {
  const rec = {
    operator: str(b.operator, 30),
    groupName: str(b.groupName, 60),
    headcount: str(b.headcount, 6),
    scriptType: str(b.scriptType, 80),
    domeVideo: str(b.domeVideo, 80),
    systemIssue: str(b.systemIssue, 4),
    systemNote: str(b.systemNote, 600),
    projectorIssue: str(b.projectorIssue, 4),
    projectorNote: str(b.projectorNote, 600),
    seat: str(b.seat, 600)
  };
  for (const k in rec) if (rec[k] === null) return { error: '입력값이 너무 깁니다.' };
  if (!rec.operator || !rec.groupName || !rec.headcount || !rec.scriptType || !rec.domeVideo) return { error: '필수 항목이 비어 있습니다.' };
  if (!/^\d{1,5}$/.test(rec.headcount)) return { error: '인원수는 숫자로 입력해야 합니다.' };
  if (ISSUE.indexOf(rec.systemIssue) === -1 || ISSUE.indexOf(rec.projectorIssue) === -1) return { error: '이상 유무 값이 올바르지 않습니다.' };
  return { rec: rec };
}

module.exports = { str, validate, ISSUE };
