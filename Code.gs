/** @OnlyCurrentDoc */
// "모임" 탭: 한 줄에 모임 하나. A열 모임 이름, B열 참여자(쉼표로 구분), C열 비밀번호. 사람이 직접 적는다.
// "결과" 탭: 모임별로 한 사람당 한 줄. 웹페이지가 자동으로 적는다. 열은 제목으로 찾으므로 순서를 바꿔도 되지만 제목 글자는 그대로 둔다.
const TAB_MEET = '모임';
const TAB_ANSWER = '결과';
const HEAD = ['모임', '이름', '가능한 날', '불가능한 날', '저장 시각'];
// 관리자: 모임 비밀번호가 맞으면 명단에 없어도 들어간다. 날짜를 고르기 전에는 인원수와 미답자에 넣지 않는다.
const ADMINS = ['관리자 이름']; // 실제 이름으로 바꿔 쓴다. 공개 저장소에는 실제 이름을 올리지 않는다.
const MAX_FAIL = 20; // 한 모임의 비밀번호를 10분 안에 이만큼 틀리면 그 모임 입장을 10분 동안 막는다.

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('우리 언제 만날까?')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// 화면을 다른 곳(GitHub Pages 등)에 올렸을 때 쓰는 창구. 아래 네 함수만 부를 수 있다.
function doPost(e) {
  let out;
  try {
    const q = JSON.parse(e.postData.contents);
    const api = { meetings: meetings, load: load, save: save, remove: remove };
    if (!Object.prototype.hasOwnProperty.call(api, q.fn)) throw new Error('없는 기능입니다.');
    out = { ok: api[q.fn].apply(null, q.args || []) };
  } catch (err) {
    out = { error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

// 첫 화면에 보여 줄 모임 이름. 참여자 명단은 보내지 않는다.
function meetings() {
  return meets_().map(m => m.name);
}

// 아래 세 함수는 부를 때마다 비밀번호와 명단을 모두 확인한다. 들어올 수 없으면 {stop: 이유}만 돌려준다.
function load(meeting, pw, name) {
  const who = member_(meeting, pw, name);
  return who.stop ? who : state_(who);
}

// days: 불가능한 날, likes: 가능한 날. likes 없이 부르면(이전 화면) 저장된 가능한 날을 그대로 둔다.
function save(meeting, pw, name, days, likes) {
  const bad = a => !Array.isArray(a) || a.length > 400 || a.some(d => !/^\d{4}-\d{2}-\d{2}$/.test(d));
  if (bad(days) || (likes != null && bad(likes))) throw new Error('날짜 형식이 잘못되었습니다.');
  return change_(meeting, pw, name, (sh, list, i, who) => {
    const time = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss');
    const old = i >= 0 ? list[i].can : [];
    const text = a => Array.from(new Set(a)).sort().join(',');
    const row = {
      '모임': who.meeting,
      '이름': who.me,
      '가능한 날': text((likes || old).filter(d => !days.includes(d))),
      '불가능한 날': text(days),
      '저장 시각': time,
    };
    const at = cols_(sh);
    HEAD.forEach(h => {
      const cell = sh.getRange(i < 0 ? list.length + 2 : i + 2, at[h], 1, 1);
      cell.setNumberFormat('@');
      cell.setValues([[row[h]]]);
    });
  });
}

function remove(meeting, pw, name) {
  return change_(meeting, pw, name, (sh, list, i) => {
    if (i >= 0) sh.deleteRow(i + 2);
  });
}

function change_(meeting, pw, name, work) {
  const who = member_(meeting, pw, name);
  if (who.stop) return who;
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = answers_();
    const list = replies_(sh);
    work(sh, list, list.findIndex(r => r.meeting === who.meeting && r.name === who.me), who);
    SpreadsheetApp.flush();
    return state_(who);
  } finally {
    lock.releaseLock();
  }
}

// 화면에 필요한 값: 내 이름, 명단, 명단에 있는 사람들의 답 [[이름, [불가능한 날, ...], [가능한 날, ...]], ...]
function state_(who) {
  const extra = ADMINS.filter(a => !who.members.some(x => key_(x) === key_(a)));
  const people = replies_(answers_())
    .filter(r => r.meeting === who.meeting && (who.members.includes(r.name) || extra.includes(r.name)))
    .map(r => [r.name, r.off, r.can]);
  const joined = extra.filter(a => people.some(p => p[0] === a));
  return { me: who.me, members: who.members.concat(joined), people: people };
}

function member_(meeting, pw, name) {
  const m = open_(meeting, pw);
  if (m.stop) return { stop: m.stop };
  ready_();
  const key = key_(name);
  const me = key && m.members.concat(ADMINS).find(x => key_(x) === key);
  return me ? { meeting: m.name, me: me, members: m.members } : { stop: 'denied' };
}

function open_(meeting, pw) {
  const m = meets_().find(x => x.name === meeting);
  if (!m) return { stop: 'noMeet' };
  if (!m.pw) return { stop: 'noPw' };
  const cache = CacheService.getScriptCache();
  const slot = 'fails:' + m.name.slice(0, 100);
  const fails = Number(cache.get(slot)) || 0;
  if (fails >= MAX_FAIL) return { stop: 'locked' };
  if (String(pw || '').trim() === m.pw) return m;
  cache.put(slot, String(fails + 1), 600);
  return { stop: 'wrongPw' };
}

// 띄어쓰기와 대소문자 차이는 무시하고 비교한다.
function key_(v) {
  return String(v || '').normalize('NFC').replace(/\s+/g, '').toLowerCase();
}

function meets_() {
  const sh = tab_(TAB_MEET, ['모임 이름', '참여자 (쉼표로 구분)', '비밀번호']);
  // 비밀번호 열이 없던 이전 형식이면 제목을 넣고, 0으로 시작하는 숫자도 그대로 남게 글자 형식으로 둔다.
  if (!sh.getRange(1, 3, 1, 1).getDisplayValues()[0][0]) {
    sh.getRange(1, 3, sh.getMaxRows(), 1).setNumberFormat('@');
    sh.getRange(1, 3, 1, 1).setValues([['비밀번호']]);
  }
  return rows_(sh, 3)
    .map(r => ({
      name: r[0].trim(),
      members: Array.from(new Set(r[1].split(/[,，、\n]/).map(x => x.replace(/\s+/g, ' ').trim()).filter(Boolean))),
      pw: r[2].trim(),
    }))
    .filter(m => m.name);
}

function answers_() {
  return tab_(TAB_ANSWER, HEAD);
}

// 이전 이름인 "답" 탭이 있으면 한 번만 열 순서를 맞추고 이름을 바꾼다. 저장된 답은 열과 함께 옮겨진다.
function ready_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss.getSheetByName(TAB_ANSWER)) return;
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const old = ss.getSheetByName('답');
    if (ss.getSheetByName(TAB_ANSWER) || !old) return;
    HEAD.forEach((h, i) => {
      const now = cols_(old)[h];
      if (now !== i + 1) old.moveColumns(old.getRange(1, now, old.getMaxRows(), 1), i + 1);
    });
    old.setName(TAB_ANSWER);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
}

// 제목 줄에서 각 열의 위치를 찾는다.
function cols_(sh) {
  const head = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getDisplayValues()[0].map(key_);
  const at = {};
  HEAD.forEach(h => {
    at[h] = head.indexOf(key_(h)) + 1;
    if (!at[h]) throw new Error('시트 첫 줄에서 "' + h + '" 제목을 찾지 못했습니다.');
  });
  return at;
}

function replies_(sh) {
  const at = cols_(sh);
  const days = v => (v ? v.split(',') : []);
  return rows_(sh, sh.getLastColumn()).map(r => {
    const v = h => r[at[h] - 1];
    return { meeting: v('모임'), name: v('이름'), can: days(v('가능한 날')), off: days(v('불가능한 날')) };
  });
}

function tab_(title, head) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(title);
  if (!sh) {
    sh = ss.insertSheet(title);
    sh.getRange(1, 1, 1, head.length).setValues([head]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function rows_(sh, width) {
  const last = sh.getLastRow();
  return last < 2 ? [] : sh.getRange(2, 1, last - 1, width).getDisplayValues();
}
