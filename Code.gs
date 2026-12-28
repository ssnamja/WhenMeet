/** @OnlyCurrentDoc */
// 탭 하나가 모임 하나이고, 탭 이름이 모임 이름이다. 첫 줄에 아래 제목이 모두 있는 탭만 모임으로 본다.
// 이름과 비밀번호(본인 휴대폰 뒷자리 4자리)는 사람이 직접 적고, 나머지 세 열은 웹페이지가 자동으로 적는다.
// 열은 제목으로 찾으므로 순서를 바꿔도 되지만 제목 글자는 그대로 둔다.
const HEAD = ['이름', '비밀번호', '가능한 날', '불가능한 날', '저장 시각'];
const TEMPLATE = '양식'; // 새 모임을 만들 때 복사하는 탭. 이 말로 시작하는 탭(양식의 사본 등)은 모임으로 보지 않는다.
const MAX_FAIL = 5; // 한 사람의 비밀번호를 10분 안에 이만큼 틀리면 그 이름만 10분 동안 막는다.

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
  return SpreadsheetApp.getActiveSpreadsheet().getSheets().filter(isMeet_).map(sh => sh.getName());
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
  return change_(meeting, pw, name, who => {
    const text = a => Array.from(new Set(a)).sort().join(',');
    write_(who, {
      '가능한 날': text((likes || who.me.can).filter(d => !days.includes(d))),
      '불가능한 날': text(days),
      '저장 시각': Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss'),
    });
  });
}

// 답만 비운다. 이름과 비밀번호는 그대로 둔다.
function remove(meeting, pw, name) {
  return change_(meeting, pw, name, who => write_(who, { '가능한 날': '', '불가능한 날': '', '저장 시각': '' }));
}

function change_(meeting, pw, name, work) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const who = member_(meeting, pw, name);
    if (who.stop) return who;
    work(who);
    SpreadsheetApp.flush();
    return state_({ sh: who.sh, me: who.me, list: list_(who.sh) });
  } finally {
    lock.releaseLock();
  }
}

function write_(who, row) {
  const at = cols_(who.sh);
  Object.keys(row).forEach(h => {
    const cell = who.sh.getRange(who.me.row, at[h], 1, 1);
    cell.setNumberFormat('@');
    cell.setValues([[row[h]]]);
  });
}

// 화면에 필요한 값: 내 이름, 명단, 답한 사람들의 답 [[이름, [불가능한 날, ...], [가능한 날, ...]], ...]. 비밀번호는 보내지 않는다.
function state_(who) {
  return {
    me: who.me.name,
    members: who.list.map(p => p.name),
    people: who.list.filter(p => p.time).map(p => [p.name, p.off, p.can]),
  };
}

function member_(meeting, pw, name) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(String(meeting || ''));
  if (!sh || !isMeet_(sh)) return { stop: 'noMeet' };
  const list = list_(sh);
  const key = key_(name);
  const me = key && list.find(p => key_(p.name) === key);
  if (!me) return { stop: 'denied' };
  if (!me.pw) return { stop: 'noPw' };
  const cache = CacheService.getScriptCache();
  const slot = 'fails:' + sh.getName().slice(0, 100) + ':' + key.slice(0, 40);
  const fails = Number(cache.get(slot)) || 0;
  if (fails >= MAX_FAIL) return { stop: 'locked' };
  if (String(pw || '').trim() !== me.pw) {
    cache.put(slot, String(fails + 1), 600);
    return { stop: 'wrongPw' };
  }
  if (fails) cache.remove(slot);
  return { sh: sh, me: me, list: list };
}

// 띄어쓰기와 대소문자 차이는 무시하고 비교한다.
function key_(v) {
  return String(v || '').normalize('NFC').replace(/\s+/g, '').toLowerCase();
}

function isMeet_(sh) {
  return !key_(sh.getName()).startsWith(TEMPLATE) && !!cols_(sh);
}

// 제목 줄에서 각 열의 위치를 찾는다. 제목이 하나라도 없으면 모임 탭이 아니므로 null.
function cols_(sh) {
  const head = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getDisplayValues()[0].map(key_);
  const at = {};
  HEAD.forEach(h => { at[h] = head.indexOf(key_(h)) + 1; });
  return HEAD.every(h => at[h]) ? at : null;
}

// 명단. 이름이 빈 줄은 건너뛰고, 같은 이름이 두 번 있으면 위의 줄만 쓴다.
function list_(sh) {
  const at = cols_(sh);
  const last = sh.getLastRow();
  if (last < 2) return [];
  const days = v => (v ? v.split(',') : []);
  const seen = {};
  return sh.getRange(2, 1, last - 1, sh.getLastColumn()).getDisplayValues()
    .map((r, i) => {
      const v = h => r[at[h] - 1].trim();
      const pw = v('비밀번호');
      return {
        row: i + 2,
        name: v('이름').replace(/\s+/g, ' '),
        pw: /^\d{1,3}$/.test(pw) ? pw.padStart(4, '0') : pw, // 시트가 0123을 123으로 바꾼 경우
        can: days(v('가능한 날')),
        off: days(v('불가능한 날')),
        time: v('저장 시각'),
      };
    })
    .filter(p => p.name && !seen[key_(p.name)] && (seen[key_(p.name)] = true));
}
