/**
 * 클릭온 AI 디자인 공모전 투표 — Google Apps Script 서버
 *
 * 처음 한 번만:
 *  1) 새 구글 시트를 만들고 [확장 프로그램] > [Apps Script]를 열어 이 코드를 붙여 넣어요.
 *  2) 위쪽 함수 목록에서 setup 을 골라 [실행] → 권한 허용. ('투표', '설정' 시트가 생겨요)
 *  3) [배포] > [새 배포] > 유형: 웹 앱 / 실행 계정: 나 / 액세스 권한: 모든 사용자 → [배포]
 *  4) 나온 웹 앱 URL(…/exec)을 웹사이트의 config.js 에 넣어요.
 *
 * 운영:
 *  - '설정' 시트 B1 칸: TRUE면 투표 열림, FALSE면 닫힘
 *  - '설정' 시트 B2 칸: 결과 화면 비밀번호
 *  - 잘못 들어간 투표는 '투표' 시트에서 그 줄을 지우면 돼요.
 *  - 코드를 고친 뒤에는 [배포] > [배포 관리] > 수정(연필) > 버전: 새 버전 으로 다시 배포해요.
 */

var VOTES = '투표';
var SETTINGS = '설정';
var COURSES = ['유초등', '중학', '고등', '전공', '교직원', '기타'];
var MAX_PER_CAT = 2;
var KEY_RE = /^(cup|char)-\d{1,2}$/;

function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var v = ss.getSheetByName(VOTES) || ss.insertSheet(VOTES);
  if (v.getLastRow() === 0) {
    v.appendRow(['시각', '과정', '이름', '컵 투표', '캐릭터 투표', '확인용(과정+이름)']);
    v.setFrozenRows(1);
  }
  var s = ss.getSheetByName(SETTINGS) || ss.insertSheet(SETTINGS);
  if (s.getLastRow() === 0) {
    s.getRange('A1:B2').setValues([['투표 열기 (TRUE/FALSE)', true], ['결과 비밀번호', '1216']]);
  }
}

function doGet(e) {
  var p = (e && e.parameter) || {};
  try {
    if (p.action === 'status') return json({ ok: true, open: isOpen_() });
    if (p.action === 'check') {
      return json({ ok: true, open: isOpen_(), voted: hasVoted_(normKey_(p.course, p.name)) });
    }
    if (p.action === 'results') {
      if (String(p.pin || '') !== String(pin_())) return json({ ok: false, error: 'pin' });
      return json(Object.assign({ ok: true, open: isOpen_() }, tally_()));
    }
    return json({ ok: false, error: 'unknown_action' });
  } catch (err) {
    return json({ ok: false, error: 'server', message: String(err) });
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    var d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (!isOpen_()) return json({ ok: false, error: 'closed' });

    var course = String(d.course || '').trim();
    var name = String(d.name || '').replace(/\s+/g, ' ').trim();
    if (COURSES.indexOf(course) < 0) return json({ ok: false, error: 'course' });
    if (!name || name.length > 20) return json({ ok: false, error: 'name' });

    var picks = clean_(d.choices);
    if (!picks.cup.length && !picks.char.length) return json({ ok: false, error: 'empty' });

    var k = normKey_(course, name);
    if (hasVoted_(k)) return json({ ok: false, error: 'duplicate' });

    sheet_(VOTES).appendRow([new Date(), course, name, picks.cup.join(', '), picks.char.join(', '), k]);
    return json({ ok: true });
  } catch (err) {
    return json({ ok: false, error: 'server', message: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

/* ---------- 도우미 ---------- */
function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function sheet_(n) { return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(n); }
function isOpen_() {
  var v = sheet_(SETTINGS).getRange('B1').getValue();
  return v === true || String(v).toUpperCase() === 'TRUE';
}
function pin_() { return sheet_(SETTINGS).getRange('B2').getValue(); }
function normKey_(course, name) {
  return String(course || '').trim() + '|' + String(name || '').replace(/\s+/g, '').toLowerCase();
}
function hasVoted_(k) {
  var sh = sheet_(VOTES), n = sh.getLastRow();
  if (n < 2) return false;
  var col = sh.getRange(2, 6, n - 1, 1).getValues();
  for (var i = 0; i < col.length; i++) if (String(col[i][0]) === k) return true;
  return false;
}
function clean_(choices) {
  var out = { cup: [], char: [] };
  (Array.isArray(choices) ? choices : []).forEach(function (c) {
    c = String(c);
    if (!KEY_RE.test(c)) return;
    var cat = c.split('-')[0];
    if (out[cat].indexOf(c) >= 0 || out[cat].length >= MAX_PER_CAT) return;
    out[cat].push(c);
  });
  return out;
}
function tally_() {
  var sh = sheet_(VOTES), n = sh.getLastRow(), counts = {}, byCourse = {}, people = 0;
  COURSES.forEach(function (c) { byCourse[c] = 0; });
  if (n >= 2) {
    sh.getRange(2, 1, n - 1, 5).getValues().forEach(function (r) {
      if (!r[1] && !r[2]) return;
      people++;
      byCourse[r[1]] = (byCourse[r[1]] || 0) + 1;
      [r[3], r[4]].forEach(function (cell) {
        String(cell || '').split(',').forEach(function (k) {
          k = k.trim();
          if (KEY_RE.test(k)) counts[k] = (counts[k] || 0) + 1;
        });
      });
    });
  }
  return { counts: counts, people: people, byCourse: byCourse };
}
