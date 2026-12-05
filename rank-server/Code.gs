/**
 * 파이썬 타자 연습 - 온라인 순위 서버 (Google Apps Script)
 *
 * 구글 스프레드시트의 "확장 프로그램 → Apps Script"에 이 코드를 붙여넣고
 * "웹 앱"으로 배포하세요. 자세한 방법은 저장소 README의 "온라인 순위 연결하기"를 보세요.
 *
 * 시트 "records"에 닉네임·종목별로 최고 기록 한 줄씩 저장합니다.
 *   nick | cat | score | acc | updated
 * cat 값: game(단어 게임), keys-0~5(자리 연습 단계), code-0~7(코드 연습 예제)
 */

const SHEET_NAME = 'records';
// 말이 안 되는 기록(조작)을 막기 위한 상한값
const MAX_SCORE = { game: 10000000, keys: 2000, code: 2000 };

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(['nick', 'cat', 'score', 'acc', 'updated']);
    sh.getRange('A:B').setNumberFormat('@'); // 닉네임을 숫자·수식이 아닌 글자로 저장
    sh.setFrozenRows(1);
  }
  return sh;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function fmtDate_(v) {
  return v instanceof Date ? Utilities.formatDate(v, 'Asia/Seoul', 'yyyy.MM.dd') : String(v || '');
}

/** 순위 조회: ?cat=game  → { ok, rows: [{nick, score, acc, date}] } (상위 50명) */
function doGet(e) {
  const cat = String((e && e.parameter && e.parameter.cat) || '');
  const rows = sheet_().getDataRange().getValues().slice(1)
    .filter(r => String(r[1]) === cat)
    .map(r => ({ nick: String(r[0]), score: Number(r[2]) || 0, acc: Number(r[3]) || 0, date: fmtDate_(r[4]) }))
    .sort((a, b) => b.score - a.score || b.acc - a.acc)
    .slice(0, 50);
  return json_({ ok: true, rows: rows });
}

/** 기록 저장: POST body {nick, cat, score, acc} → 그 닉네임의 기존 기록보다 높을 때만 갱신 */
function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'bad json' }); }

  const nick = String(d.nick || '').replace(/[<>"'&]/g, '').replace(/^[=+\-@\s]+/, '').trim().slice(0, 12);
  const cat = String(d.cat || '');
  const score = Math.round(Number(d.score));
  const acc = Math.max(0, Math.min(100, Math.round(Number(d.acc) || 0)));
  const kind = cat.split('-')[0];

  if (nick.length < 2 || !/^(game|keys-\d+|code-\d+)$/.test(cat) || !(score > 0) || score > MAX_SCORE[kind]) {
    return json_({ ok: false, error: 'invalid' });
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000); // 여러 학생이 동시에 저장해도 꼬이지 않도록
  try {
    const sh = sheet_();
    const vals = sh.getDataRange().getValues();
    for (let i = 1; i < vals.length; i++) {
      if (String(vals[i][0]) === nick && String(vals[i][1]) === cat) {
        const improved = score > Number(vals[i][2]);
        if (improved) sh.getRange(i + 1, 3, 1, 3).setValues([[score, acc, new Date()]]);
        return json_({ ok: true, improved: improved });
      }
    }
    sh.appendRow([nick, cat, score, acc, new Date()]);
    return json_({ ok: true, improved: true });
  } finally {
    lock.releaseLock();
  }
}
