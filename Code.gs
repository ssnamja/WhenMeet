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

// 화면을 다른 곳(GitHub Pages 등)에 올렸을 때 쓰는 창구. 아래 다섯 함수만 부를 수 있다.
function doPost(e) {
  let out;
  try {
    const q = JSON.parse(e.postData.contents);
    const api = { meetings: meetings, load: load, save: save, remove: remove, admin: admin };
    if (!Object.prototype.hasOwnProperty.call(api, q.fn)) throw new Error('없는 기능입니다.');
    out = { ok: api[q.fn].apply(null, q.args || []) };
  } catch (err) {
    out = { error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

// 첫 화면에 보여 줄 모임 이름. 참여자 명단은 보내지 않는다.
function meetings() {
  return SpreadsheetApp.getActiveSpreadsheet().getSheets().filter(sh => isMeet_(sh) && !past_(sh)).map(sh => sh.getName());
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
    if (fixed_(who.sh)) return { stop: 'fixed' };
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

// 모임의 후보 기간 ['2027-01', '2027-02']. 정하지 않았으면 null. 탭 번호로 적어 두므로 모임 이름을 바꿔도 남는다.
function range_(sh) {
  const v = PropertiesService.getScriptProperties().getProperty('range:' + sh.getSheetId());
  return v ? v.split('~') : null;
}

// 확정한 날짜 '2027-02-13'. 확정하지 않았으면 null.
function fixed_(sh) {
  return PropertiesService.getScriptProperties().getProperty('fixed:' + sh.getSheetId()) || null;
}

// 확정한 날짜가 지났으면(다음 날 0시부터, 한국 시각) 참여자에게 숨긴다. 시트의 탭은 그대로 두고 관리자 페이지에서만 보인다.
// 관리자가 다시 보이게 하면 그 확정일을 show에 적어 두고, 그 날짜에는 자동으로 숨기지 않는다.
function past_(sh) {
  const day = fixed_(sh);
  return !!day && day < Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd')
    && PropertiesService.getScriptProperties().getProperty('show:' + sh.getSheetId()) !== day;
}

// 화면에 필요한 값: 내 이름, 후보 기간, 확정한 날짜, 명단, 답한 사람들의 답 [[이름, [불가능한 날, ...], [가능한 날, ...]], ...]. 비밀번호는 보내지 않는다.
function state_(who) {
  return {
    me: who.me.name,
    range: range_(who.sh),
    fixed: fixed_(who.sh),
    members: who.list.map(p => p.name),
    people: who.list.filter(p => p.time).map(p => [p.name, p.off, p.can]),
  };
}

function member_(meeting, pw, name) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(String(meeting || ''));
  if (!sh || !isMeet_(sh) || past_(sh)) return { stop: 'noMeet' };
  const list = list_(sh);
  const key = key_(name);
  const me = key && list.find(p => key_(p.name) === key);
  if (!me) return { stop: 'denied' };
  if (!me.pw) return { stop: 'noPw' };
  const cache = CacheService.getScriptCache();
  const slot = slot_(sh.getName(), name);
  const fails = Number(cache.get(slot)) || 0;
  if (fails >= MAX_FAIL) return { stop: 'locked' };
  if (String(pw || '').trim() !== me.pw) {
    cache.put(slot, String(fails + 1), 600);
    return { stop: 'wrongPw' };
  }
  if (fails) cache.remove(slot);
  return { sh: sh, me: me, list: list };
}

// 비밀번호를 틀린 횟수를 적어 두는 자리 이름
function slot_(meeting, name) {
  return 'fails:' + meeting.slice(0, 100) + ':' + key_(name).slice(0, 40);
}

// 띄어쓰기와 대소문자 차이는 무시하고 비교한다.
function key_(v) {
  return String(v || '').normalize('NFC').replace(/\s+/g, '').toLowerCase();
}

function isMeet_(sh) {
  return !sh.isSheetHidden() && isRoster_(sh);
}

// 숨긴 모임까지 포함한다.
function isRoster_(sh) {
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

// ---- 관리자 페이지(admin.html) ----
// 관리자 비밀번호는 코드에 적지 않고 Apps Script의 프로젝트 설정 > 스크립트 속성에 ADMIN_PW로 넣는다.
// 부를 때마다 비밀번호를 확인하고, 처리한 뒤의 모임 목록을 돌려준다. 참여자 비밀번호는 보내지 않고 등록 여부만 알린다.
function admin(pw, act, arg) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const right = PropertiesService.getScriptProperties().getProperty('ADMIN_PW');
    if (!right) return { stop: 'noSetup' };
    const cache = CacheService.getScriptCache();
    const fails = Number(cache.get('fails-admin')) || 0;
    if (fails >= MAX_FAIL) return { stop: 'locked' };
    if (String(pw || '') !== right) {
      cache.put('fails-admin', String(fails + 1), 600);
      return { stop: 'wrongPw' };
    }
    if (fails) cache.remove('fails-admin');
    const acts = adminActs_();
    if (!Object.prototype.hasOwnProperty.call(acts, act)) throw new Error('없는 기능입니다.');
    acts[act](arg || {});
    SpreadsheetApp.flush();
    return { meetings: overview_() };
  } finally {
    lock.releaseLock();
  }
}

function adminActs_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cache = CacheService.getScriptCache();
  const roster = a => {
    const sh = ss.getSheetByName(String(a.meeting || ''));
    if (!sh || !isRoster_(sh)) throw new Error('없는 모임입니다. 새로고침하세요.');
    return sh;
  };
  const person = a => {
    const sh = roster(a);
    const me = list_(sh).find(p => p.name === a.name);
    if (!me) throw new Error('명단에 없는 이름입니다. 새로고침하세요.');
    return { sh: sh, me: me };
  };
  const title = (v, self) => {
    const name = String(v || '').replace(/\s+/g, ' ').trim();
    if (!name || name.length > 50) throw new Error('모임 이름은 1~50자로 적으세요.');
    if (key_(name).startsWith(TEMPLATE)) throw new Error('"' + TEMPLATE + '"으로 시작하는 이름은 쓸 수 없습니다.');
    if (ss.getSheets().some(s => s.getName() !== self && key_(s.getName()) === key_(name))) throw new Error('같은 이름의 탭이 이미 있습니다.');
    return name;
  };
  const human = v => {
    const name = String(v || '').replace(/\s+/g, ' ').trim();
    if (!name || name.length > 20 || /^[=+\-@']/.test(name)) throw new Error('이름을 확인하세요: ' + (name || '빈 칸'));
    return name;
  };
  const code = (v, name) => {
    if (!/^\d{4}$/.test(String(v))) throw new Error(name + '의 번호는 숫자 4자리로 적으세요.');
    return String(v);
  };
  const period = v => {
    if (v == null) return null;
    if (!Array.isArray(v) || v.length !== 2 || v.some(m => !/^\d{4}-(0[1-9]|1[0-2])$/.test(m))) throw new Error('기간을 확인하세요.');
    if (v[0] > v[1]) throw new Error('끝 달이 시작 달보다 빠릅니다.');
    return v;
  };
  const put = (kind, sh, v) => {
    const props = PropertiesService.getScriptProperties();
    const key = kind + ':' + sh.getSheetId();
    if (v) props.setProperty(key, v); else props.deleteProperty(key);
  };
  const setRange = (sh, v) => put('range', sh, v && v.join('~'));
  const inRange = (d, r) => !r || (d.slice(0, 7) >= r[0] && d.slice(0, 7) <= r[1]);
  return {
    list: () => {},
    addMeeting: a => {
      const name = title(a.name);
      const range = period(a.range);
      const base = ss.getSheetByName(TEMPLATE);
      const copy = base && cols_(base);
      const sh = copy ? base.copyTo(ss) : ss.insertSheet();
      sh.setName(name);
      if (copy) {
        if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).clearContent();
        sh.showSheet();
      } else {
        sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]);
        sh.setFrozenRows(1);
      }
      setRange(sh, range);
    },
    // 명단과 번호만 복사해 새 모임을 열고, 이전 모임은 답을 남긴 채 숨긴다.
    nextMeeting: a => {
      const old = roster(a);
      const name = title(a.name);
      const range = period(a.range);
      const sh = old.copyTo(ss);
      sh.setName(name);
      sh.showSheet();
      const at = cols_(sh);
      const rows = sh.getLastRow() - 1;
      if (rows > 0) ['가능한 날', '불가능한 날', '저장 시각'].forEach(h => sh.getRange(2, at[h], rows, 1).clearContent());
      setRange(sh, range);
      old.hideSheet();
    },
    setPeriod: a => {
      const sh = roster(a);
      const range = period(a.range);
      const day = fixed_(sh);
      if (day && !inRange(day, range)) throw new Error('확정한 날짜가 이 기간 밖입니다. 먼저 확정을 취소하세요.');
      setRange(sh, range);
    },
    // 날짜를 확정하면 참여자는 답을 바꿀 수 없다. date가 비어 있으면 확정을 취소한다.
    fixDate: a => {
      const sh = roster(a);
      if (!a.date) return put('fixed', sh, null);
      const day = String(a.date);
      const t = new Date(day + 'T00:00:00Z');
      if (!/^\d{4}-\d{2}-\d{2}$/.test(day) || isNaN(t) || t.toISOString().slice(0, 10) !== day) throw new Error('날짜를 확인하세요.');
      if (!inRange(day, range_(sh))) throw new Error('후보 기간 밖의 날짜입니다.');
      put('fixed', sh, day);
    },
    renameMeeting: a => {
      const sh = roster(a);
      sh.setName(title(a.newName, sh.getName()));
    },
    hideMeeting: a => {
      const sh = roster(a);
      if (!a.hidden) {
        if (past_(sh)) put('show', sh, fixed_(sh));
        return sh.showSheet();
      }
      if (ss.getSheets().filter(s => !s.isSheetHidden()).length < 2) throw new Error('시트에 보이는 탭이 하나는 있어야 해서 숨길 수 없습니다.');
      put('show', sh, null);
      sh.hideSheet();
    },
    // 탭을 통째로 지운다. 모임 이름을 똑같이 적어 보내야 한다.
    deleteMeeting: a => {
      const sh = roster(a);
      if (String(a.confirm || '').trim() !== sh.getName()) throw new Error('모임 이름이 다릅니다. 똑같이 적으세요.');
      if (!ss.getSheets().some(s => s.getName() !== sh.getName() && !s.isSheetHidden())) throw new Error('시트에 보이는 탭이 하나는 있어야 해서 지울 수 없습니다.');
      setRange(sh, null);
      put('fixed', sh, null);
      put('show', sh, null);
      ss.deleteSheet(sh);
    },
    // people: [[이름, 번호], ...]. 하나라도 잘못되면 아무도 추가하지 않는다.
    addPeople: a => {
      const sh = roster(a);
      if (!Array.isArray(a.people) || !a.people.length || a.people.length > 100) throw new Error('한 번에 1~100명을 추가할 수 있습니다.');
      const used = list_(sh).map(p => key_(p.name));
      const add = a.people.map(p => {
        const name = human(p[0]);
        if (used.includes(key_(name))) throw new Error('이미 명단에 있거나 두 번 적은 이름입니다: ' + name);
        used.push(key_(name));
        return { '이름': name, '비밀번호': code(p[1], name), '가능한 날': '', '불가능한 날': '', '저장 시각': '' };
      });
      const start = sh.getLastRow() + 1;
      if (start + add.length - 1 > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), add.length);
      add.forEach((row, i) => write_({ sh: sh, me: { row: start + i } }, row));
    },
    renamePerson: a => {
      const who = person(a);
      const name = human(a.newName);
      if (list_(who.sh).some(p => p.row !== who.me.row && key_(p.name) === key_(name))) throw new Error('이미 명단에 있는 이름입니다: ' + name);
      write_(who, { '이름': name });
    },
    setCode: a => {
      const who = person(a);
      write_(who, { '비밀번호': code(a.code, who.me.name) });
      cache.remove(slot_(who.sh.getName(), who.me.name));
    },
    unlock: a => {
      const who = person(a);
      cache.remove(slot_(who.sh.getName(), who.me.name));
    },
    clearPerson: a => write_(person(a), { '가능한 날': '', '불가능한 날': '', '저장 시각': '' }),
    removePerson: a => {
      const who = person(a);
      who.sh.deleteRow(who.me.row);
    },
  };
}

// 고른 날을 달마다 센다: { '2027-01': [가능 일수, 불가능 일수] }
function months_(p) {
  const out = {};
  [p.can, p.off].forEach((days, i) => days.forEach(d => {
    const k = d.slice(0, 7);
    (out[k] = out[k] || [0, 0])[i]++;
  }));
  return out;
}

// 날짜마다 가능한 사람과 불가능한 사람 수: { '2027-01-09': [가능, 불가능] }
function days_(list) {
  const out = {};
  list.forEach(p => [p.can, p.off].forEach((days, i) => days.forEach(d => {
    (out[d] = out[d] || [0, 0])[i]++;
  })));
  return out;
}

function overview_() {
  const all = SpreadsheetApp.getActiveSpreadsheet().getSheets().filter(isRoster_)
    .map(sh => ({ name: sh.getName(), hidden: sh.isSheetHidden(), past: past_(sh), range: range_(sh), fixed: fixed_(sh), list: list_(sh) }));
  const slots = [].concat.apply([], all.map(m => m.list.map(p => slot_(m.name, p.name))));
  const fails = slots.length ? CacheService.getScriptCache().getAll(slots) : {};
  return all.map(m => ({
    name: m.name,
    hidden: m.hidden,
    past: m.past,
    range: m.range,
    fixed: m.fixed,
    days: days_(m.list),
    people: m.list.map(p => ({
      name: p.name, code: !!p.pw, time: p.time, can: p.can.length, off: p.off.length, months: months_(p), days: [p.can, p.off],
      locked: Number(fails[slot_(m.name, p.name)] || 0) >= MAX_FAIL,
    })),
  }));
}
