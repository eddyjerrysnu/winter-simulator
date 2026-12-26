/**
 * 겨울 시뮬레이터 - 노희준 게시판
 * 구글 시트에 "한마디"와 "맞은 횟수"를 모아 게임에 보여 줍니다.
 * 글을 숨기려면 "한마디" 시트의 숨김 칸에 아무 글자나 적거나, 그 줄을 지우세요.
 * @OnlyCurrentDoc
 */
var MAX_LEN = 60;      // 한마디 최대 글자 수
var SHOW = 50;         // 게임에 보여 줄 최근 글 수
var PER_MINUTE = 12;   // 1분에 받을 수 있는 글 수(도배 방지)

var BAD = /씨발|시발|씨빨|쉬발|ㅅㅂ|ㅆㅂ|병신|븅신|ㅂㅅ|지랄|ㅈㄹ|개새|이\s?새끼|새끼야|좆|존나|창녀|느금|니애미|니미|엠창|섹스|죽어라|뒤져라|자살해|fuck|shit|bitch/i;
var INFO = /\d{2,3}[-. ]?\d{3,4}[-. ]?\d{4}|\d{6}[- ]?\d{7}|\S+@\S+\.\S+|https?:|www\.|\.(com|net|kr|io|me)\b/i;

function doGet() {
  return out_(read_());
}

function doPost(e) {
  var q;
  try { q = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, why: 'bad' }); }
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(8000)) return out_({ ok: false, why: 'busy' });
  try {
    if (q.hit) addHits_(q.hit);
    if (q.msg !== undefined) {
      var why = addMessage_(q.msg);
      if (why) return out_({ ok: false, why: why });
    }
    SpreadsheetApp.flush();
    return out_(read_());
  } finally {
    lock.releaseLock();
  }
}

function addHits_(n) {
  n = Math.floor(Number(n));
  if (!(n > 0)) return;
  var cell = sheet_('맞은 횟수').getRange('B1');
  cell.setValue((Number(cell.getValue()) || 0) + Math.min(n, 50));
}

function addMessage_(text) {
  var t = String(text).replace(/[\u0000-\u001f\u007f-\u009f\u200b-\u200f\u202a-\u202e\u2060-\u206f\ufeff]/g, ' ').replace(/\s+/g, ' ').trim();
  if (!t) return 'empty';
  if (t.length > MAX_LEN) return 'long';
  if (INFO.test(t)) return 'info';
  if (BAD.test(t) || BAD.test(t.replace(/[^가-힣ㄱ-ㅎㅏ-ㅣa-zA-Z\s]/g, ''))) return 'word';

  var cache = CacheService.getScriptCache();
  var key = 'm' + Math.floor(Date.now() / 60000);
  var used = Number(cache.get(key)) || 0;
  if (used >= PER_MINUTE) return 'busy';

  var s = sheet_('한마디'), last = s.getLastRow();
  if (last > 1 && clean_(s.getRange(last, 2).getValue()) === t) return 'same';
  // 앞의 작은따옴표: "="로 시작하는 글이 시트에서 수식으로 실행되지 않게 막는다
  s.getRange(last + 1, 1, 1, 2).setValues([[new Date(), "'" + t]]);
  cache.put(key, String(used + 1), 120);
  return '';
}

function read_() {
  var s = sheet_('한마디'), last = s.getLastRow(), list = [];
  if (last > 1) {
    var from = Math.max(2, last - SHOW * 2 + 1);
    var rows = s.getRange(from, 1, last - from + 1, 3).getValues();
    for (var i = rows.length - 1; i >= 0 && list.length < SHOW; i--) {
      var m = clean_(rows[i][1]);
      if (!m || String(rows[i][2]).trim()) continue;
      var d = rows[i][0];
      list.push({ m: m.slice(0, MAX_LEN), d: d instanceof Date ? Utilities.formatDate(d, 'Asia/Seoul', 'M월 d일') : '' });
    }
  }
  return { ok: true, hits: Number(sheet_('맞은 횟수').getRange('B1').getValue()) || 0, list: list };
}

function clean_(v) { return String(v === null || v === undefined ? '' : v).replace(/^'/, '').trim(); }

function sheet_(name) {
  var book = SpreadsheetApp.getActiveSpreadsheet(), s = book.getSheetByName(name);
  if (s) return s;
  s = book.insertSheet(name);
  if (name === '한마디') {
    s.getRange(1, 1, 1, 3).setValues([['시각', '한마디', '숨김 (아무 글자나 적으면 숨겨져요)']]);
    s.setFrozenRows(1);
    s.setColumnWidth(1, 150); s.setColumnWidth(2, 460); s.setColumnWidth(3, 230);
  } else {
    s.getRange(1, 1, 1, 2).setValues([['노희준이 눈덩이에 맞은 횟수', 0]]);
    s.setColumnWidth(1, 220);
  }
  return s;
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
