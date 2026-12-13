/**
 * CEFR 어휘력 체크 — 학생 기록 저장 서버 (Google Apps Script)
 *
 * 설치
 *  1. 기록을 저장할 구글 시트를 만들고, 아래 SHEET_ID에 그 시트의 ID를 넣습니다.
 *  2. script.google.com 에서 새 프로젝트를 만들고 이 파일 내용을 Code.gs에 붙여넣고 저장합니다.
 *  3. [배포] > [새 배포] > 유형: 웹 앱
 *     - 다음 사용자 인증 정보로 실행: 나
 *     - 액세스 권한이 있는 사용자: 모든 사용자
 *  4. 나온 웹 앱 URL(…/exec)을 앱의 API 주소로 넣습니다.
 *
 * 시트
 *  - '학생'     : 학생 한 명당 한 줄. 아이디, 최근 등급, 학습 기록 등.
 *  - '진단결과' : 진단을 마칠 때마다 한 줄씩 쌓입니다.
 *
 * 로그아웃시키기
 *  - '학생' 시트에서 그 학생의 '로그인 토큰' 칸(숨긴 열)을 지우면 모든 기기에서 다시 로그인해야 해요.
 *
 * 선생님 대시보드 비밀번호
 *  - [프로젝트 설정] > [스크립트 속성]에 속성 이름 TEACHER_PW, 값에 선생님 비밀번호를 넣어 저장합니다.
 *  - 앱의 '선생님용' 화면에서 이 비밀번호로 반 전체 현황을 볼 수 있어요.
 *
 * 비밀번호 초기화
 *  - '학생' 시트에서 그 학생의 '비밀번호(암호화)' 칸을 지우면,
 *    다음에 그 아이디로 로그인할 때 입력한 비밀번호가 새 비밀번호가 됩니다.
 *    (기록은 그대로 남아요.)
 */

// 기록을 저장할 구글 시트의 ID (시트 주소의 /d/ 와 /edit 사이)
const SHEET_ID = '1Lel3Ttd9Fib2l9v6pXgJu0gFGQtQF8THwgVHmCWdxmk';
const SHEET_USERS = '학생';
const SHEET_RESULTS = '진단결과';
const USER_HEAD = ['아이디', '비밀번호(암호화)', 'salt', '로그인 토큰', '가입일', '마지막 접속',
  '최근 등급', '추정 어휘 수', '진단 횟수', '외운 단어 수', '오답 노트 단어 수', '학습 데이터', '반', '배지 수'];
const RESULT_HEAD = ['일시', '아이디', '종류', '등급', '추정 어휘 수', '반'];
const C = { id: 0, hash: 1, salt: 2, token: 3, created: 4, seen: 5, badge: 6, est: 7, tests: 8, known: 9, nb: 10, data: 11, cls: 12, badges: 13 };

// 처음 한 번 실행하면 권한을 허용하고 '학생', '진단결과' 시트를 만들어요.
function setup() { users(); results(); }

function doGet() {
  return out({ ok: true, app: 'cefr-vocab' });
}

function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return out({ ok: false, error: 'bad_request' }); }
  const lock = LockService.getScriptLock();
  try { lock.waitLock(15000); } catch (err) { return out({ ok: false, error: 'busy' }); }
  try {
    switch (req.action) {
      case 'signup': return out(signup(req));
      case 'login': return out(login(req));
      case 'load': return out(load(req));
      case 'save': return out(save(req));
      case 'result': return out(result(req));
      case 'setcls': return out(setcls(req));
      case 'teacher': return out(teacher(req));
      case 'treset': return out(tmanage(req, 'reset'));
      case 'tdelete': return out(tmanage(req, 'delete'));
      default: return out({ ok: false, error: 'bad_request' });
    }
  } catch (err) {
    return out({ ok: false, error: 'server', detail: String(err) });
  } finally {
    lock.releaseLock();
  }
}

/* ---------- 동작 ---------- */
function signup(req) {
  const id = cleanId(req.id), pw = String(req.pw || '');
  if (!id) return { ok: false, error: 'bad_id' };
  if (pw.length < 4 || pw.length > 30) return { ok: false, error: 'bad_pw' };
  const sh = users(), row = findRow(sh, id);
  if (row) return { ok: false, error: 'exists' };
  const salt = Utilities.getUuid(), token = Utilities.getUuid(), now = new Date();
  const cls = cleanCls(req.cls);
  sh.appendRow([id, hash(salt, pw), salt, token, now, now, '', '', 0, 0, 0, '', cls, 0]);
  return { ok: true, id: id, token: token, cls: cls, data: null };
}

/* 비밀번호를 5번 틀리면 10분 동안 그 아이디로 로그인할 수 없어요 */
const LOCK_MAX = 5, LOCK_SEC = 600;
function failKey(k) { return 'fail_' + String(k).toLowerCase(); }
function isLocked(k) { return Number(CacheService.getScriptCache().get(failKey(k)) || 0) >= LOCK_MAX; }
function addFail(k) { const c = CacheService.getScriptCache(), n = Number(c.get(failKey(k)) || 0) + 1; c.put(failKey(k), String(n), LOCK_SEC); return n; }
function clearFail(k) { CacheService.getScriptCache().remove(failKey(k)); }

function login(req) {
  const id = cleanId(req.id), pw = String(req.pw || '');
  if (id && isLocked(id)) return { ok: false, error: 'locked' };
  const sh = users(), row = findRow(sh, id);
  if (!row) return { ok: false, error: 'no_user' };
  const v = sh.getRange(row, 1, 1, USER_HEAD.length).getValues()[0];
  let salt = v[C.salt];
  if (!v[C.hash]) {
    // 선생님이 비밀번호 칸을 비워 두었으면, 이번에 입력한 비밀번호로 새로 정해요.
    if (pw.length < 4 || pw.length > 30) return { ok: false, error: 'bad_pw' };
    salt = Utilities.getUuid();
    sh.getRange(row, C.hash + 1, 1, 2).setValues([[hash(salt, pw), salt]]);
  } else if (hash(salt, pw) !== v[C.hash]) {
    const n = addFail(id);
    return n >= LOCK_MAX ? { ok: false, error: 'locked' } : { ok: false, error: 'wrong_pw', left: LOCK_MAX - n };
  }
  clearFail(id);
  // 여러 기기에서 함께 쓸 수 있게, 이미 있는 토큰은 그대로 써요.
  let token = v[C.token];
  if (!token) { token = Utilities.getUuid(); sh.getRange(row, C.token + 1).setValue(token); }
  sh.getRange(row, C.seen + 1).setValue(new Date());
  return { ok: true, id: v[C.id], token: token, cls: v[C.cls] || '', data: parse(v[C.data]) };
}

function load(req) {
  const a = auth(req); if (!a.ok) return a;
  const v = a.sh.getRange(a.row, 1, 1, USER_HEAD.length).getValues()[0];
  a.sh.getRange(a.row, C.seen + 1).setValue(new Date());
  return { ok: true, id: v[C.id], cls: v[C.cls] || '', data: parse(v[C.data]) };
}

function save(req) {
  const a = auth(req); if (!a.ok) return a;
  const data = req.data && typeof req.data === 'object' ? req.data : {};
  const text = JSON.stringify(data);
  if (text.length > 45000) return { ok: false, error: 'too_big' };
  const hist = Array.isArray(data.hist) ? data.hist : [];
  const known = data.known && typeof data.known === 'object' ? Object.keys(data.known).length : 0;
  const nb = data.nb && typeof data.nb === 'object' ? Object.keys(data.nb).length : 0;
  const latest = hist[0] || {};
  a.sh.getRange(a.row, C.seen + 1, 1, 7).setValues([[
    new Date(), latest.badge || '', typeof latest.est === 'number' ? latest.est : '',
    hist.length, known, nb, text
  ]]);
  const badges = data.badges && typeof data.badges === 'object' ? Object.keys(data.badges).length : 0;
  a.sh.getRange(a.row, C.badges + 1).setValue(badges);
  return { ok: true };
}

function result(req) {
  const a = auth(req); if (!a.ok) return a;
  const r = req.result || {};
  const cls = a.sh.getRange(a.row, C.cls + 1).getValue() || '';
  results().appendRow([new Date(Number(r.t) || Date.now()), a.id, String(r.mode || ''), String(r.badge || ''),
    typeof r.est === 'number' ? r.est : '', cls]);
  return { ok: true };
}

function setcls(req) {
  const a = auth(req); if (!a.ok) return a;
  const cls = cleanCls(req.cls);
  if (!cls) return { ok: false, error: 'bad_cls' };
  a.sh.getRange(a.row, C.cls + 1).setValue(cls);
  return { ok: true, cls: cls };
}

/* 선생님 대시보드: 반 전체 현황 */
function teacherAuth(req) {
  const pw = PropertiesService.getScriptProperties().getProperty('TEACHER_PW');
  if (!pw) return { ok: false, error: 'no_teacher_pw' };
  if (isLocked('#teacher')) return { ok: false, error: 'locked' };
  if (String(req.pw || '') !== pw) { addFail('#teacher'); return { ok: false, error: 'wrong_pw' }; }
  clearFail('#teacher');
  return { ok: true };
}

/* 대시보드에서 학생 비밀번호 초기화 · 삭제 */
function tmanage(req, what) {
  const t = teacherAuth(req); if (!t.ok) return t;
  const sh = users(), row = findRow(sh, cleanId(req.id));
  if (!row) return { ok: false, error: 'no_user' };
  if (what === 'reset') { sh.getRange(row, C.hash + 1, 1, 2).setValues([['', '']]); clearFail(req.id); }
  else sh.deleteRow(row);
  return { ok: true };
}

function teacher(req) {
  const t = teacherAuth(req); if (!t.ok) return t;
  const sh = users(), n = sh.getLastRow();
  const rows = n < 2 ? [] : sh.getRange(2, 1, n - 1, USER_HEAD.length).getValues();
  const students = rows.filter(v => v[C.id]).map(v => {
    const d = parse(v[C.data]) || {};
    const hist = Array.isArray(d.hist) ? d.hist : [];
    const days = d.days && typeof d.days === 'object' ? d.days : {};
    return {
      id: String(v[C.id]), cls: String(v[C.cls] || ''),
      created: v[C.created] ? new Date(v[C.created]).getTime() : 0,
      seen: v[C.seen] ? new Date(v[C.seen]).getTime() : 0,
      hist: hist.slice(0, 10).map(h => ({ t: h.t, badge: h.badge, base: h.base, est: h.est, mode: h.mode })),
      known: d.known && typeof d.known === 'object' ? Object.keys(d.known).length : 0,
      nb: d.nb && typeof d.nb === 'object' ? Object.keys(d.nb).map(w => [w, d.nb[w].lv || '', d.nb[w].k || '']) : [],
      days: Object.keys(days),
      badges: d.badges && typeof d.badges === 'object' ? Object.keys(d.badges) : []
    };
  });
  return { ok: true, students: students, now: Date.now() };
}

function cleanCls(s) {
  const c = String(s || '').trim();
  return c.length && c.length <= 12 ? c : '';
}

/* ---------- 도우미 ---------- */
function auth(req) {
  const id = cleanId(req.id), token = String(req.token || '');
  const sh = users(), row = findRow(sh, id);
  if (!row || !token) return { ok: false, error: 'auth' };
  if (sh.getRange(row, C.token + 1).getValue() !== token) return { ok: false, error: 'auth' };
  return { ok: true, sh: sh, row: row, id: id };
}

function cleanId(s) {
  const id = String(s || '').trim();
  if (id.length < 2 || id.length > 20 || /\s/.test(id)) return '';
  return id;
}

function findRow(sh, id) {
  if (!id) return 0;
  const n = sh.getLastRow();
  if (n < 2) return 0;
  const ids = sh.getRange(2, 1, n - 1, 1).getValues();
  const key = id.toLowerCase();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]).toLowerCase() === key) return i + 2;
  return 0;
}

function hash(salt, pw) {
  const b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + pw, Utilities.Charset.UTF_8);
  return b.map(x => ((x + 256) % 256).toString(16).padStart(2, '0')).join('');
}

function parse(s) { try { return s ? JSON.parse(s) : null; } catch (e) { return null; } }

function sheet(name, head) {
  const ss = SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(head);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, head.length).setFontWeight('bold');
  }
  return sh;
}
function users() {
  const sh = sheet(SHEET_USERS, USER_HEAD);
  if (sh.getLastColumn() < USER_HEAD.length) sh.getRange(1, 1, 1, USER_HEAD.length).setValues([USER_HEAD]).setFontWeight('bold');
  // 암호화된 비밀번호·salt·토큰 칸은 보기 편하게 숨겨 둡니다(내용은 그대로 있어요).
  if (!sh.isColumnHiddenByUser(C.salt + 1)) sh.hideColumns(C.salt + 1, 2);
  return sh;
}
function results() {
  const sh = sheet(SHEET_RESULTS, RESULT_HEAD);
  if (sh.getLastColumn() < RESULT_HEAD.length) sh.getRange(1, 1, 1, RESULT_HEAD.length).setValues([RESULT_HEAD]).setFontWeight('bold');
  return sh;
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
