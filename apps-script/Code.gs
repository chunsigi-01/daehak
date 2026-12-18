// 대학 경1장 앱 — 사용자 등록·확인용 Apps Script
// 붙여 넣을 곳: '대학 앱 사용자 명단 (유춘택)' 시트 → 확장 프로그램 → Apps Script
// 배포: 배포 → 새 배포 → 유형 '웹 앱' → 실행: 나 / 액세스 권한: 모든 사용자

const SHEET_ID = '1x7m7rmitwYz02XqoOPBxSurwmtPhsBdXLoLRY3c8iqQ';
const TAB = '사용자';
const MAP = { '승인': 'approved', '대기': 'pending', '차단': 'blocked' };

function doGet(e) {
  const p = (e && e.parameter) || {};
  const email = String(p.email || '').trim().toLowerCase();
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email) || email.length > 120) {
    return out({ ok: false, status: 'invalid' });
  }
  const sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName(TAB);
  const find = () => {
    const rows = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues() : [];
    const r = rows.find(x => String(x[0]).trim().toLowerCase() === email);
    return r ? (MAP[String(r[3]).trim()] || 'pending') : 'none';
  };
  let status = find();
  if (status === 'none' && p.action === 'request') {
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      status = find();
      if (status === 'none') {
        const name = String(p.name || '').trim().slice(0, 40);
        const now = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm');
        sh.appendRow([email, name, "'" + now, '대기', '']);
        status = 'pending';
      }
    } finally {
      lock.releaseLock();
    }
  }
  return out({ ok: true, status: status });
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
