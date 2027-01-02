// 2035 AI 노트 워크숍 · 의견 보드 저장소 (구글 앱스 스크립트)
// 구글 시트의 [확장 프로그램 > Apps Script]에 이 코드를 그대로 붙여 넣고 웹 앱으로 배포합니다.
// 의견 보드 글은 'posts' 탭에, 사전 과업 초안은 'drafts' 탭에 쌓입니다. 숨기고 싶은 글은 hidden 칸에 TRUE를 적으면 보드에서 사라집니다.

const ROSTER = {
  P1: ['c', '과방위 소속 국회의원'],
  P2: ['c', '선거 취재 기자'],
  P3: ['c', '후보 A 캠프 커뮤니케이션 책임자'],
  P4: ['c', '20대 대상 미디어 편집장'],
  P5: ['b', '○○자동차 커뮤니케이션 책임자'],
  P6: ['b', '언론사 디지털 서비스 책임자'],
  P7: ['b', '피드온 이용자 커뮤니케이션 담당'],
  P8: ['b', '개인투자자 대상 뉴스레터 미디어 대표'],
};
const HEAD = ['id', 'time', 'world', 'code', 'role', 'replyTo', 'text', 'hidden'];

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('posts');
  if (!sh) {
    sh = ss.insertSheet('posts');
    sh.appendRow(HEAD);
    sh.setFrozenRows(1);
  }
  return sh;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function drafts_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('drafts');
  if (!sh) {
    sh = ss.insertSheet('drafts');
    sh.appendRow(['code', 'world', 'role', 'time', 'text']);
    sh.setFrozenRows(1);
  }
  return sh;
}

// 사전 과업 초안: 참가자 한 명당 한 줄. 다시 제출하면 덮어쓴다.
function saveDraft_(d, who) {
  const text = String(d.text || '').trim().slice(0, 3000);
  if (!text) return json_({ ok: false, error: 'empty' });
  const sh = drafts_();
  const codes = sh.getRange(1, 1, sh.getLastRow(), 1).getValues().map(r => r[0]);
  const row = [d.code, who[0], who[1], new Date().toISOString(), text];
  const i = codes.indexOf(d.code);
  if (i > 0) sh.getRange(i + 1, 1, 1, 5).setValues([row]);
  else sh.appendRow(row);
  return json_({ ok: true });
}

function doGet(e) {
  if (e.parameter.type === 'draft') {
    const rows = drafts_().getDataRange().getValues().slice(1);
    const r = rows.find(x => x[0] === e.parameter.code);
    return json_({ ok: true, text: r ? String(r[4]) : '' });
  }
  const world = (e.parameter.world || '').toLowerCase();
  if (world !== 'b' && world !== 'c') return json_({ ok: false, error: 'world' });
  const rows = sheet_().getDataRange().getValues().slice(1);
  const posts = rows
    .filter(r => r[2] === world && r[7] !== true)
    .map(r => ({ id: String(r[0]), time: r[1], role: r[4], replyTo: String(r[5] || ''), text: String(r[6]) }));
  const drafts = drafts_().getDataRange().getValues().slice(1)
    .filter(r => r[1] === world && String(r[4]).trim())
    .map(r => ({ code: String(r[0]), role: r[2], time: r[3], text: String(r[4]) }));
  return json_({ ok: true, posts, drafts });
}

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'json' }); }
  const who = ROSTER[d.code];
  if (!who || who[0] !== d.world) return json_({ ok: false, error: 'invalid' });
  if (d.type === 'draft') {
    const lock0 = LockService.getScriptLock();
    lock0.waitLock(10000);
    try { return saveDraft_(d, who); } finally { lock0.releaseLock(); }
  }
  const text = String(d.text || '').trim().slice(0, 500);
  if (!who || who[0] !== d.world || !text) return json_({ ok: false, error: 'invalid' });
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const id = Utilities.getUuid().slice(0, 8);
    sheet_().appendRow([id, new Date().toISOString(), d.world, d.code, who[1], String(d.replyTo || ''), text, false]);
    return json_({ ok: true, id });
  } finally {
    lock.releaseLock();
  }
}
