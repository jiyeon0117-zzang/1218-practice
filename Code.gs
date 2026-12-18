// 정비례 활동지 응답 수합용 Apps Script
// 구글 시트 > 확장 프로그램 > Apps Script 에 이 내용을 그대로 붙여 넣으세요.

var SHEET_NAME = '활동지';
var HEADERS = ['제출시각', '반', '번호', 'y(2분)', 'y(3분)', 'y(4분)', 'y(5분)', '서술1', '서술2'];

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000); // 여러 학생이 동시에 제출해도 줄이 겹치지 않게
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
    if (sheet.getLastRow() === 0) sheet.appendRow(HEADERS); // 처음 한 번만 머리글 만들기

    var d = JSON.parse(e.postData.contents);
    sheet.appendRow([
      new Date(),
      clean(d.cls), clean(d.num),
      clean(d.y2), clean(d.y3), clean(d.y4), clean(d.y5),
      clean(d.a1), clean(d.a2)
    ]);

    return ContentService.createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

// 학생이 =, +, -, @ 로 시작하는 글을 써도 시트가 수식으로 실행하지 않도록 글자로 저장
function clean(v) {
  v = (v === undefined || v === null) ? '' : String(v);
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}
