/**
 * 2학기 통학비 계산기 - 앱스크립트 서버
 *
 * '2학기 통학비 계산 시트'의 [확장 프로그램 > Apps Script]에 붙여 넣어 씁니다.
 * - 명단: '통학비 계산 시트'의 A~N열만 처음 한 번 읽습니다. 보호자 이름, 계좌번호 열과 '계좌번호시트'는 읽지도 쓰지도 않습니다.
 * - 입력 내용: 숨긴 시트 '계산기_저장'에 보관합니다. 직접 고치지 마세요.
 * - 결과표: '시트3'에 씁니다.
 */
var ROSTER = '통학비 계산 시트', STORE = '계산기_저장', RESULT = '시트3';
var CAL = {
  start: '2026-08-24', end: '2027-01-08',
  off: { '2026-08-15': '광복절', '2026-08-17': '대체휴일', '2026-09-24': '추석연휴', '2026-09-25': '추석연휴', '2026-09-26': '추석연휴', '2026-09-27': '추석연휴', '2026-10-03': '개천절', '2026-10-05': '대체휴일', '2026-10-09': '한글날', '2026-11-19': '수능 재량휴업일', '2026-12-25': '성탄절', '2027-01-01': '신정' },
  events: { '2026-08-24': '개학식', '2026-11-18': '수능 예비소집(4교시)', '2027-01-08': '졸업식·종업식' }
};

/* ---------- 시트 메뉴 ---------- */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('통학비 계산기')
    .addItem('처음 설정', 'setup')
    .addItem('접속 코드 보기', 'showCode')
    .addItem('접속 코드 바꾸기', 'changeCode')
    .addItem('시트3 다시 쓰기', 'rewriteResult')
    .addToUi();
}
function setup() {
  var made = locked_(function () {
    var ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName(STORE);
    if (sh && sh.getLastRow() > 1) return 0;
    var list = readRoster_(ss);
    if (!list.length) throw new Error("'" + ROSTER + "'에서 학생을 찾지 못했습니다.");
    if (!sh) sh = ss.insertSheet(STORE, ss.getNumSheets());
    var rows = [['id', '번호', '학년', '이름', '자료(수정 금지)']].concat(list.map(function (s, i) { s.rev = i + 1; return storeRow_(s); }));
    sh.getRange(1, 1, rows.length, 5).setNumberFormat('@').setValues(rows);
    sh.hideSheet();
    SpreadsheetApp.flush();
    CacheService.getScriptCache().remove('rev');
    return list.length;
  });
  var p = PropertiesService.getScriptProperties(), code = p.getProperty('CODE');
  if (!code) { code = newCode_(); setCode_(code); }
  SpreadsheetApp.getUi().alert((made ? '학생 ' + made + '명을 옮겼습니다.' : '이미 설정되어 있어 저장된 내용은 그대로 두었습니다.') + '\n\n선생님들께 알려 줄 접속 코드: ' + code);
}
function showCode() { SpreadsheetApp.getUi().alert('접속 코드: ' + (PropertiesService.getScriptProperties().getProperty('CODE') || "없음 ('처음 설정'을 먼저 실행해 주세요)")); }
function changeCode() {
  var ui = SpreadsheetApp.getUi(), r = ui.prompt('접속 코드 바꾸기', '새 코드를 8자 이상으로 입력해 주세요. 비워 두면 자동으로 만듭니다.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var c = r.getResponseText().trim().toUpperCase() || newCode_();
  if (c.length < 8) return ui.alert('8자 이상으로 정해 주세요. 바꾸지 않았습니다.');
  setCode_(c); ui.alert('새 접속 코드: ' + c);
}
function rewriteResult() { api_('sheet'); SpreadsheetApp.getUi().alert('시트3에 모두 기록했습니다.'); }
function newCode_() {
  var A = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789', hex = Utilities.getUuid().replace(/-/g, ''), pick = [0, 2, 4, 6, 8, 10, 18, 20], c = '';
  pick.forEach(function (i) { c += A[parseInt(hex.substr(i, 2), 16) % A.length]; });
  return c;
}
function setCode_(c) { PropertiesService.getScriptProperties().setProperty('CODE', c); CacheService.getScriptCache().put('code', c, 21600); }

/* ---------- 웹 앱 ---------- */
function doGet() { return out_({ ok: true, data: '통학비 계산기 서버가 켜져 있습니다.' }); }
function doPost(e) {
  try {
    var q = JSON.parse(e.postData.contents), cache = CacheService.getScriptCache(), code = cache.get('code');
    if (!code) { code = PropertiesService.getScriptProperties().getProperty('CODE'); if (code) cache.put('code', code, 21600); }
    if (!code) throw new Error("시트 메뉴에서 '처음 설정'을 먼저 실행해 주세요.");
    if (String(q.code || '').trim().toUpperCase() !== code) return out_({ ok: false, auth: true, error: '접속 코드가 맞지 않습니다.' });
    return out_({ ok: true, data: api_(q.fn, q.arg) });
  } catch (x) { return out_({ ok: false, error: x.message || String(x) }); }
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function api_(fn, arg) {
  switch (fn) {
    case 'getData': return getData_();
    case 'changes': return changes_(Number(arg) || 0);
    case 'saveStudent': return edit_(arg, function (s) {
      s.P = plan_(arg.P); s.S = plan_(arg.S); s.note = text_(arg.note, 500); s.excluded = !!arg.excluded;
      s.saved = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm');
    });
    case 'removeStudent': return edit_(arg, function (s, all) {
      if (arg.restore && all.some(function (x) { return x.id !== s.id && !x.deleted && x.grade === s.grade && x.name === s.name; })) throw new Error('같은 이름의 학생이 이미 있습니다.');
      s.deleted = !arg.restore;
    });
    case 'addStudent': return add_(arg);
    case 'sheet': return result_(Number(arg) || 0);
  }
  throw new Error('알 수 없는 요청입니다.');
}

/* ---------- 저장소 ---------- */
function locked_(f) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) throw new Error('다른 선생님의 저장을 처리하는 중입니다. 잠시 뒤 다시 눌러 주세요.');
  try { return f(); } finally { lock.releaseLock(); }
}
function store_() {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(STORE);
  if (!sh || sh.getLastRow() < 2) throw new Error("시트 메뉴에서 '처음 설정'을 먼저 실행해 주세요.");
  return sh;
}
function readAll_(sh) { return sh.getRange(2, 5, sh.getLastRow() - 1, 1).getValues().map(function (r) { return JSON.parse(r[0]); }); }
function maxRev_(list) { return list.reduce(function (m, s) { return Math.max(m, s.rev); }, 0); }
function safe_(v) { return typeof v === 'string' && /^[=+]/.test(v) ? ' ' + v : v; }
function storeRow_(s) { return [s.id, String(s.rev), safe_(s.grade), safe_(s.name), JSON.stringify(s)]; }
function put_(sh, row, s) {
  sh.getRange(row, 1, 1, 5).setNumberFormat('@').setValues([storeRow_(s)]);
  SpreadsheetApp.flush();
  CacheService.getScriptCache().put('rev', String(s.rev), 21600);
}
function getData_() {
  var list = readAll_(store_());
  return { calendar: { start: CAL.start, end: CAL.end, off: CAL.off, events: CAL.events, school: school_() }, students: list, rev: maxRev_(list) };
}
function changes_(since) {
  var rev = Number(CacheService.getScriptCache().get('rev')) || 0;
  if (rev && rev <= since) return { rev: rev, students: [] };
  var list = readAll_(store_()), top = maxRev_(list);
  if (!rev) CacheService.getScriptCache().put('rev', String(top), 600);
  return { rev: top, students: list.filter(function (s) { return s.rev > since; }) };
}
/* 그사이 다른 선생님이 바꿨으면 덮어쓰지 않고 알려 줍니다. */
function edit_(p, change) {
  return locked_(function () {
    var sh = store_(), all = readAll_(sh), i = all.map(function (s) { return s.id; }).indexOf(p && p.id);
    if (i < 0) throw new Error('학생을 찾지 못했습니다. 새로고침해 주세요.');
    var s = all[i];
    if (!p.force && s.rev !== (p.rev || 0) || s.deleted && !p.restore) return { conflict: s };
    change(s, all); s.rev = maxRev_(all) + 1;
    put_(sh, i + 2, s);
    return s;
  });
}
function add_(a) {
  return locked_(function () {
    var sh = store_(), all = readAll_(sh), grade = text_(a.grade, 10), name = text_(a.name, 30);
    if (!name || !/^(유치원|[초중고전]\d{1,2}-\d{1,2})$/.test(grade)) throw new Error('학년, 반, 이름을 확인해 주세요.');
    if (all.some(function (s) { return !s.deleted && s.grade === grade && s.name === name; })) throw new Error(grade + '에 같은 이름의 학생이 이미 있습니다.');
    var s = { id: Utilities.getUuid(), rev: maxRev_(all) + 1, order: all.reduce(function (m, x) { return Math.max(m, x.order || 0); }, 0) + 1, grade: grade, name: name,
      fareS: Math.max(0, Math.round(Number(a.fareS)) || 0), fareP: 1400, tripS: text_(a.tripS, 5), tripP: text_(a.tripP, 5), note: text_(a.note, 500), note2: '',
      amt0: 0, P: null, S: null, excluded: false, saved: '', added: true, deleted: false };
    put_(sh, all.length + 2, s);
    return s;
  });
}
function text_(v, n) { return String(v == null ? '' : v).trim().slice(0, n); }
function count_(n) { n = Math.round(Number(n)); if (!(n >= 0 && n <= 10)) throw new Error('하루 횟수는 0~10회로 입력해 주세요.'); return n; }
function plan_(p) {
  if (!p || !Array.isArray(p.w) || p.w.length !== 5 || !(p.a >= CAL.start && p.a <= p.b && p.b <= CAL.end)) throw new Error('적용 기간이나 요일 횟수가 올바르지 않습니다.');
  var ov = {}; school_().forEach(function (d) { if (p.ov && p.ov[d] !== undefined) ov[d] = count_(p.ov[d]); });
  return { w: p.w.map(count_), a: String(p.a), b: String(p.b), ov: ov };
}
function school_() {
  var a = []; for (var d = new Date(CAL.start + 'T00:00:00Z'); ; d.setUTCDate(d.getUTCDate() + 1)) { var k = d.toISOString().slice(0, 10); if (k > CAL.end) break; if (d.getUTCDay() % 6 && !CAL.off[k]) a.push(k); }
  return a;
}
function readRoster_(ss) {
  var sh = ss.getSheetByName(ROSTER); if (!sh) throw new Error("'" + ROSTER + "' 시트가 없습니다.");
  var num = function (t) { return Number(String(t).replace(/[^\d]/g, '')) || 0; };
  return sh.getRange(1, 1, sh.getLastRow(), 14).getDisplayValues().filter(function (r) { return /^\d+$/.test(r[0].trim()) && r[1].trim() && r[2].trim(); }).map(function (r) {
    var amt = num(r[7]) + num(r[11]), tripS = r[5].trim() || '0';
    return { id: 's' + ('00' + r[0].trim()).slice(-3), rev: 0, order: num(r[0]), grade: r[1].trim(), name: r[2].trim(), fareS: num(r[4]), fareP: num(r[8]) || 1400,
      tripS: tripS, tripP: r[9].trim() || '0', note: r[12].trim(), note2: r[13].trim(), amt0: amt, P: null, S: null, excluded: !amt && tripS === '0', saved: '', added: false, deleted: false };
  });
}

/* ---------- 시트3 결과표 ---------- */
function result_(rev) {
  return locked_(function () {
    var cache = CacheService.getScriptCache();
    if (rev && Number(cache.get('result')) >= rev) return true;
    var list = readAll_(store_()), ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName(RESULT) || ss.insertSheet(RESULT);
    var a1 = sh.getRange(1, 1).getValue(); if (a1 && a1 !== '순') throw new Error('시트3에 다른 내용이 있어 쓰지 않았습니다.');
    var rows = sheet3Rows(list, school_()), w = rows[0].length, last = sh.getLastRow();
    var fmt = rows.map(function (r) { return r.map(function (v) { return typeof v === 'number' ? '#,##0' : '@'; }); });
    sh.getRange(1, 1, rows.length, w).setNumberFormats(fmt).setValues(rows.map(function (r) { return r.map(safe_); }));
    if (last > rows.length) sh.getRange(rows.length + 1, 1, last - rows.length, w).clearContent();
    SpreadsheetApp.flush();
    cache.put('result', String(maxRev_(list)), 21600);
    return true;
  });
}
// 시트3에 쓸 표를 만듭니다. 문자와 숫자로만 이루어진 2차원 배열입니다.
function sheet3Rows(list, school) {
  var W = '일월화수목금토', LV = '유초중고전', rows = [['순', '학년', '학생명', '학생 요금', '학생 이동 횟수', '학생 일수', '학생 환급액', '보호자 요금', '보호자 이동 횟수', '보호자 일수', '보호자 환급액', '총 환급액', '비고', '상태', '요일 기본(월~금)', '적용 기간', '날짜별 변경', '저장 시각']];
  function rank(g) { var m = g.match(/^(.)(\d+)-(\d+)$/); return m ? LV.indexOf(m[1]) * 1e4 + m[2] * 100 + +m[3] : 0; }
  function base(p, d) { return d >= p.a && d <= p.b ? p.w[new Date(d + 'T00:00:00Z').getUTCDay() - 1] || 0 : 0; }
  function sum(p) {
    var by = {}, total = 0, ch = [];
    if (p) school.forEach(function (d) {
      var f = base(p, d), n = p.ov && p.ov[d] !== undefined ? p.ov[d] : f;
      if (n) { by[n] = (by[n] || 0) + 1; total += n; }
      if (n !== f) ch.push(+d.slice(5, 7) + '/' + +d.slice(8) + '(' + W[new Date(d + 'T00:00:00Z').getUTCDay()] + ') ' + f + '→' + n + '회');
    });
    var k = Object.keys(by), one = function (a) { return a.length > 1 ? a.join('/') : Number(a[0] || 0); };
    return { total: total, trips: one(k), days: one(k.map(function (x) { return by[x]; })), ch: ch };
  }
  var S = 0, P = 0, done = 0;
  var on = list.filter(function (s) { return !s.deleted; }).sort(function (a, b) { return rank(a.grade) - rank(b.grade) || (a.order || 0) - (b.order || 0); });
  on.forEach(function (s, i) {
    if (!s.saved) { rows.push([i + 1, s.grade, s.name, s.fareS, '', '', '', s.fareP, '', '', '', '', s.note || '', '미입력', '', '', '', '']); return; }
    var p = sum(s.P), q = sum(s.S), mp = s.excluded ? 0 : p.total * s.fareP, mq = s.excluded ? 0 : q.total * s.fareS;
    P += mp; S += mq; done++;
    var both = q.total > 0, tag = function (a, b) { return both ? '보호자 ' + a + (b ? ' | 학생 ' + b : '') : a; };
    rows.push([i + 1, s.grade, s.name, s.fareS, q.trips, q.days, mq, s.fareP, p.trips, p.days, mp, mp + mq, s.note || '', s.excluded ? '지급 제외' : '저장됨',
      tag(s.P.w.join(','), s.S.w.join(',')), tag(s.P.a + '~' + s.P.b, s.S.a + '~' + s.S.b), tag(p.ch.join(', ') || (both ? '-' : ''), q.ch.join(', ') || '-'), s.saved]);
  });
  rows.push(['합계', '', done + '/' + on.length + '명 입력', '', '', '', S, '', '', '', P, P + S, '', '', '', '', '', '']);
  return rows;
}
