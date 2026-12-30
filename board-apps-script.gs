// 2035 AI 노트 워크숍 · 의견 보드 저장소 (구글 앱스 스크립트)
// 구글 시트의 [확장 프로그램 > Apps Script]에 이 코드를 그대로 붙여 넣고 웹 앱으로 배포합니다.
// 글은 이 시트의 'posts' 탭에 쌓입니다. 숨기고 싶은 글은 hidden 칸에 TRUE를 적으면 보드에서 사라집니다.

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

function doGet(e) {
  const world = (e.parameter.world || '').toLowerCase();
  if (world !== 'b' && world !== 'c') return json_({ ok: false, error: 'world' });
  const rows = sheet_().getDataRange().getValues().slice(1);
  const posts = rows
    .filter(r => r[2] === world && r[7] !== true)
    .map(r => ({ id: String(r[0]), time: r[1], role: r[4], replyTo: String(r[5] || ''), text: String(r[6]) }));
  return json_({ ok: true, posts });
}

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'json' }); }
  const who = ROSTER[d.code];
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
