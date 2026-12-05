// 파이썬 타자 연습 - 순위 서버 (구글 Apps Script)
// 시트 "records"에 닉네임/종목마다 최고 기록을 한 줄씩 저장합니다.

var SHEET_NAME = 'records';
var MAX_SCORE = { game: 10000000, keys: 2000, code: 2000 };

function getSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(['nick', 'cat', 'score', 'acc', 'updated']);
    sh.getRange('A:B').setNumberFormat('@');
    sh.setFrozenRows(1);
  }
  return sh;
}

function out(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// 순위 보기: 주소?cat=game
function doGet(e) {
  var cat = (e && e.parameter && e.parameter.cat) ? String(e.parameter.cat) : '';
  var vals = getSheet().getDataRange().getValues();
  var rows = [];
  for (var i = 1; i < vals.length; i++) {
    if (String(vals[i][1]) !== cat) continue;
    var d = vals[i][4];
    rows.push({
      nick: String(vals[i][0]),
      score: Number(vals[i][2]) || 0,
      acc: Number(vals[i][3]) || 0,
      date: (d instanceof Date) ? Utilities.formatDate(d, 'Asia/Seoul', 'yyyy.MM.dd') : String(d)
    });
  }
  rows.sort(function (a, b) { return (b.score - a.score) || (b.acc - a.acc); });
  return out({ ok: true, rows: rows.slice(0, 50) });
}

// 기록 저장: 기존 기록보다 높을 때만 갱신
function doPost(e) {
  var d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return out({ ok: false }); }

  var nick = String(d.nick || '').replace(/[<>"'&]/g, '').replace(/^[=+\-@\s]+/, '').trim().slice(0, 12);
  var cat = String(d.cat || '');
  var score = Math.round(Number(d.score));
  var acc = Math.max(0, Math.min(100, Math.round(Number(d.acc) || 0)));
  var kind = cat.split('-')[0];
  if (nick.length < 2 || !/^(game|keys-\d+|code-\d+)$/.test(cat) || !(score > 0) || score > MAX_SCORE[kind]) {
    return out({ ok: false });
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sh = getSheet();
    var vals = sh.getDataRange().getValues();
    for (var i = 1; i < vals.length; i++) {
      if (String(vals[i][0]) === nick && String(vals[i][1]) === cat) {
        if (score > Number(vals[i][2])) sh.getRange(i + 1, 3, 1, 3).setValues([[score, acc, new Date()]]);
        return out({ ok: true });
      }
    }
    sh.appendRow([nick, cat, score, acc, new Date()]);
    return out({ ok: true });
  } finally {
    lock.releaseLock();
  }
}
// ---- 여기까지가 끝입니다 ----
