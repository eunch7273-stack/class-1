/**
 * 수업 소통 플랫폼 — 백엔드 (Google Apps Script)
 * 구글시트에 연결된 스크립트로 붙여넣고, "웹 앱"으로 배포하세요. (README.md 참고)
 *
 * ★ 반드시 아래 ADMIN_KEY를 본인만 아는 값으로 바꾸세요.
 */
const ADMIN_KEY = 'CHANGE-ME';

const T = {
  settings:   { sheet: '설정',   cols: ['key', 'value'],                                   heads: ['항목', '값'] },
  students:   { sheet: '학생',   cols: ['id', 'name'],                                     heads: ['학번', '이름'] },
  sessions:   { sheet: '회차',   cols: ['session', 'date', 'topic'],                       heads: ['회차', '날짜', '주제'] },
  attendance: { sheet: '출석',   cols: ['session', 'id', 'status'],                        heads: ['회차', '학번', '상태(출/지/결)'] },
  groups:     { sheet: '조편성', cols: ['session', 'id', 'group'],                         heads: ['회차', '학번', '조'] },
  activities: { sheet: '활동',   cols: ['uid', 'session', 'id', 'type', 'items', 'memo'],  heads: ['고유번호', '회차', '학번', '유형', '아이템수', '메모'] },
  journals:   { sheet: '일지',   cols: ['session', 'id', 'text', 'submitted', 'score', 'feedback'], heads: ['회차', '학번', '내용', '제출시각', '점수', '피드백'] }
};

const DEFAULTS = {
  courseName: '수업', sessions: 30, midSplit: 15,
  wAtt: 20, wMid: 30, wFin: 30, wGroup: 20,
  lateWeight: 0.5, lateAfter: 10, absentAfter: 30, journalMax: 10,
  itemName: '⭐', itemPoints: 2, itemsPresenter: 1, itemsBest: 1
};
const TEXT_KEYS = ['courseName', 'itemName'];

/* ───────── 시트 입출력 ───────── */
function sheetFor_(t) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(t.sheet) || ss.insertSheet(t.sheet);
}
function read_(k) {
  const t = T[k], v = sheetFor_(t).getDataRange().getValues(), out = [];
  for (let i = 1; i < v.length; i++) {
    if (String(v[i][0]) === '' && String(v[i][1]) === '') continue;
    const o = {};
    t.cols.forEach((c, j) => { o[c] = v[i][j] === undefined || v[i][j] === null ? '' : String(v[i][j]); });
    out.push(o);
  }
  return out;
}
function write_(k, rows) {
  const t = T[k], s = sheetFor_(t);
  s.clear();
  const all = [t.heads].concat(rows.map(r => t.cols.map(c => (r[c] === undefined || r[c] === null) ? '' : String(r[c]))));
  const rg = s.getRange(1, 1, all.length, t.cols.length);
  rg.setNumberFormat('@');
  rg.setValues(all);
  s.setFrozenRows(1);
}
function getSettings_() {
  const S = {}, saved = {};
  read_('settings').forEach(r => { saved[r.key] = r.value; });
  Object.keys(DEFAULTS).forEach(k => {
    if (TEXT_KEYS.indexOf(k) >= 0) S[k] = saved[k] !== undefined && saved[k] !== '' ? saved[k] : DEFAULTS[k];
    else { const n = Number(saved[k]); S[k] = (saved[k] !== undefined && saved[k] !== '' && !isNaN(n)) ? n : DEFAULTS[k]; }
  });
  return S;
}
function loadAll_() {
  return {
    settings: getSettings_(), students: read_('students'), sessions: read_('sessions'),
    attendance: read_('attendance'), groups: read_('groups'),
    activities: read_('activities'), journals: read_('journals')
  };
}

/* ───────── 점수 계산 ───────── */
function r1_(x) { return Math.round(x * 10) / 10; }
function compute_(db, id) {
  const S = db.settings;
  let att = 0, present = 0, late = 0, absent = 0;
  db.attendance.forEach(a => {
    if (a.id !== id) return;
    if (a.status === '출') { att += 1; present++; }
    else if (a.status === '지') { att += S.lateWeight; late++; }
    else if (a.status === '결') { absent++; }
  });
  let midSum = 0, finSum = 0;
  db.journals.forEach(j => {
    if (j.id !== id || j.score === '') return;
    const sc = Number(j.score) || 0, n = Number(j.session);
    if (n <= S.midSplit) midSum += sc; else finSum += sc;
  });
  const midMax = S.midSplit * S.journalMax, finMax = (S.sessions - S.midSplit) * S.journalMax;
  let items = 0;
  db.activities.forEach(a => { if (a.id === id) items += Number(a.items) || 0; });
  const attScore = S.sessions ? S.wAtt * Math.min(1, att / S.sessions) : 0;
  const midScore = midMax ? S.wMid * Math.min(1, midSum / midMax) : 0;
  const finScore = finMax ? S.wFin * Math.min(1, finSum / finMax) : 0;
  const groupScore = Math.min(S.wGroup, items * S.itemPoints);
  return {
    present: present, late: late, absent: absent, items: items,
    attScore: r1_(attScore), midScore: r1_(midScore), finScore: r1_(finScore), groupScore: r1_(groupScore),
    total: r1_(attScore + midScore + finScore + groupScore)
  };
}

/* ───────── 요청 처리 ───────── */
function doGet() { return out_({ ok: true, msg: 'class platform api' }); }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function doPost(e) {
  let lock;
  try {
    lock = LockService.getScriptLock();
    lock.waitLock(20000);
    const req = JSON.parse(e.postData.contents);
    return out_(handle_(req));
  } catch (err) {
    return out_({ ok: false, error: String(err && err.message ? err.message : err) });
  } finally {
    if (lock) { try { lock.releaseLock(); } catch (x) {} }
  }
}

function norm_(s) { return String(s === undefined || s === null ? '' : s).replace(/\s+/g, ''); }
function requireAdmin_(req) {
  if (ADMIN_KEY === 'CHANGE-ME') throw new Error('Code.gs의 ADMIN_KEY를 먼저 변경해 주세요.');
  if (String(req.key) !== ADMIN_KEY) throw new Error('관리자 키가 올바르지 않습니다.');
}
function requireStudent_(db, req) {
  const id = norm_(req.id), name = norm_(req.name);
  const s = db.students.filter(x => norm_(x.id) === id && norm_(x.name) === name)[0];
  if (!s) throw new Error('학번 또는 이름이 명단과 일치하지 않습니다.');
  return s.id;
}

function handle_(req) {
  const a = req.action;
  if (a === 'login') return studentView_(loadAll_(), req);
  if (a === 'submitJournal') return submitJournal_(req);
  requireAdmin_(req);
  switch (a) {
    case 'adminLoad':     return adminView_(loadAll_());
    case 'saveStudents':  return saveStudents_(req);
    case 'saveSession':   return saveSession_(req);
    case 'gradeJournal':  return gradeJournal_(req);
    case 'addItems':      return addItems_(req);
    case 'deleteActivity':return deleteActivity_(req);
    case 'saveSettings':  return saveSettings_(req);
    case 'writeFinal':    return writeFinal_();
    default: throw new Error('알 수 없는 요청: ' + a);
  }
}

/* ───────── 학생 ───────── */
function studentView_(db, req) {
  const id = requireStudent_(db, req);
  const me = db.students.filter(s => s.id === id)[0];
  const S = db.settings;
  const att = {}, grp = {};
  db.attendance.forEach(x => { if (x.id === id) att[x.session] = x.status; });
  db.groups.forEach(x => { if (x.id === id) grp[x.session] = x.group; });
  return {
    ok: true,
    profile: { id: me.id, name: me.name },
    settings: S,
    sessions: db.sessions.slice().sort((p, q) => Number(p.session) - Number(q.session)),
    attendance: att, groups: grp,
    activities: db.activities.filter(x => x.id === id).map(x => ({ session: x.session, type: x.type, items: x.items, memo: x.memo })),
    journals: db.journals.filter(x => x.id === id).map(x => ({ session: x.session, text: x.text, submitted: x.submitted, score: x.score, feedback: x.feedback })),
    scores: compute_(db, id)
  };
}

function submitJournal_(req) {
  const db = loadAll_();
  const id = requireStudent_(db, req);
  const session = String(Number(req.session));
  if (!db.sessions.some(s => String(Number(s.session)) === session)) throw new Error('아직 열리지 않은 회차입니다.');
  const att = db.attendance.filter(a => a.id === id && String(Number(a.session)) === session)[0];
  if (!att || (att.status !== '출' && att.status !== '지')) throw new Error('출석(지각 포함)한 수업만 일지를 쓸 수 있습니다.');
  const text = String(req.text || '').trim();
  if (!text) throw new Error('내용을 입력해 주세요.');
  if (text.length > 5000) throw new Error('5000자 이내로 작성해 주세요.');
  const rows = db.journals;
  const cur = rows.filter(j => j.id === id && j.session === session)[0];
  if (cur && cur.score !== '') throw new Error('이미 채점된 일지는 수정할 수 없습니다.');
  const now = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm');
  if (cur) { cur.text = text; cur.submitted = now; }
  else rows.push({ session: session, id: id, text: text, submitted: now, score: '', feedback: '' });
  write_('journals', rows);
  return studentView_(loadAll_(), req);
}

/* ───────── 교수 ───────── */
function adminView_(db) {
  db.finals = db.students.map(s => Object.assign({ id: s.id, name: s.name }, compute_(db, s.id)));
  db.ok = true;
  return db;
}

function saveStudents_(req) {
  const seen = {}, rows = [];
  (req.students || []).forEach(s => {
    const id = String(s.id || '').trim(), name = String(s.name || '').trim();
    if (!id || !name || seen[id]) return;
    seen[id] = 1; rows.push({ id: id, name: name });
  });
  write_('students', rows);
  return adminView_(loadAll_());
}

function saveSession_(req) {
  const S = getSettings_();
  const n = String(Number(req.session));
  if (!(Number(n) >= 1 && Number(n) <= S.sessions)) throw new Error('회차 범위를 확인하세요.');
  // 회차
  let sessions = read_('sessions').filter(s => String(Number(s.session)) !== n);
  sessions.push({ session: n, date: req.date || '', topic: req.topic || '' });
  write_('sessions', sessions);
  // 출석
  let att = read_('attendance').filter(x => String(Number(x.session)) !== n);
  (req.attendance || []).forEach(x => {
    if (['출', '지', '결'].indexOf(x.status) >= 0) att.push({ session: n, id: String(x.id), status: x.status });
  });
  write_('attendance', att);
  // 조편성
  let grp = read_('groups').filter(x => String(Number(x.session)) !== n);
  (req.groups || []).forEach(x => { if (x.group) grp.push({ session: n, id: String(x.id), group: String(x.group) }); });
  write_('groups', grp);
  // 발표자/우수조 활동 (수동 지급은 유지)
  let act = read_('activities').filter(x => !(String(Number(x.session)) === n && (x.type === '발표자' || x.type === '우수조')));
  (req.activities || []).forEach(x => {
    const items = x.type === '발표자' ? S.itemsPresenter : (x.type === '우수조' ? S.itemsBest : 0);
    if (items > 0) act.push({ uid: Utilities.getUuid().slice(0, 8), session: n, id: String(x.id), type: x.type, items: items, memo: '' });
  });
  write_('activities', act);
  return adminView_(loadAll_());
}

function gradeJournal_(req) {
  const S = getSettings_();
  const n = String(Number(req.session)), id = String(req.id);
  let score = req.score === '' || req.score === null || req.score === undefined ? '' : Number(req.score);
  if (score !== '' && (isNaN(score) || score < 0 || score > S.journalMax)) throw new Error('점수는 0~' + S.journalMax + ' 사이여야 합니다.');
  const rows = read_('journals');
  let cur = rows.filter(j => j.id === id && j.session === n)[0];
  if (!cur) { cur = { session: n, id: id, text: '', submitted: '', score: '', feedback: '' }; rows.push(cur); }
  cur.score = score === '' ? '' : String(score);
  cur.feedback = String(req.feedback || '').slice(0, 1000);
  write_('journals', rows);
  return adminView_(loadAll_());
}

function addItems_(req) {
  const items = Number(req.items);
  if (!items || isNaN(items)) throw new Error('아이템 개수를 입력하세요.');
  const act = read_('activities');
  act.push({ uid: Utilities.getUuid().slice(0, 8), session: req.session ? String(Number(req.session)) : '', id: String(req.id), type: '수동', items: items, memo: String(req.memo || '') });
  write_('activities', act);
  return adminView_(loadAll_());
}

function deleteActivity_(req) {
  write_('activities', read_('activities').filter(x => x.uid !== req.uid));
  return adminView_(loadAll_());
}

function saveSettings_(req) {
  const cur = {};
  read_('settings').forEach(r => { cur[r.key] = r.value; });
  Object.keys(DEFAULTS).forEach(k => {
    if (req.settings && req.settings[k] !== undefined && req.settings[k] !== '') cur[k] = String(req.settings[k]);
  });
  write_('settings', Object.keys(cur).map(k => ({ key: k, value: cur[k] })));
  return adminView_(loadAll_());
}

function writeFinal_() {
  const db = loadAll_(), S = db.settings;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const s = ss.getSheetByName('최종점수') || ss.insertSheet('최종점수');
  s.clear();
  const head = ['학번', '이름', '출석(' + S.wAtt + ')', '일지-중간(' + S.wMid + ')', '일지-기말(' + S.wFin + ')',
                '조별활동(' + S.wGroup + ')', '합계', '아이템 수', '출', '지', '결'];
  const rows = db.students.map(st => {
    const c = compute_(db, st.id);
    return [st.id, st.name, c.attScore, c.midScore, c.finScore, c.groupScore, c.total, c.items, c.present, c.late, c.absent];
  });
  const all = [head].concat(rows);
  s.getRange(1, 1, all.length, head.length).setValues(all);
  s.setFrozenRows(1);
  return { ok: true, written: rows.length };
}
