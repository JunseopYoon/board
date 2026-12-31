/**
 * 우리집 (구 게시판) - 서버 (Google Apps Script)
 * 스프레드시트에 바인딩된 스크립트로 사용합니다. (시트 > 확장 프로그램 > Apps Script)
 *
 * 데이터 시트 'items' 컬럼: id | tab | text | qty | date | meal | done | ord | at | amount | cat | photo
 *   tab    : todo(할 일) / meal(식단) / shop(장보기) / wish(먹고 싶은 메뉴) / exp(생활비) / fun(주말)
 *   ord    : 할 일 우선순위 정렬값 (작을수록 위)
 *   date   : 날짜 (yyyy-MM-dd, 텍스트로 저장)
 *   meal   : 아침 / 점심 / 저녁 / 간식
 *   amount : 생활비 금액 (원, 숫자만)
 *   cat    : 생활비 분류
 *   photo  : 영수증 사진의 구글 드라이브 파일 ID ('게시판 영수증' 폴더)
 *
 * 세션 시트 'sessions' 컬럼: hash | email | device | created | lastSeen
 *   - 구글 로그인(또는 연결 코드)에 성공한 기기마다 한 줄. 행을 지우면 그 기기만 로그아웃됨 (최대 10분 안에 반영)
 *   - hash 는 세션 토큰의 SHA-256 값 (토큰 원문은 저장하지 않음)
 *
 * 스크립트 속성 (프로젝트 설정 > 스크립트 속성)
 *   PIN              : 접속 PIN (전환 기간용)
 *   ALLOW_PIN        : 'false' 로 두면 PIN 접속 차단. 없거나 'true' 면 PIN 허용
 *   GOOGLE_CLIENT_ID : Google Cloud 의 OAuth 웹 클라이언트 ID
 *   ALLOWED_EMAILS   : 로그인 허용 이메일, 쉼표로 구분
 *   photoFolder, ver : 자동 관리 (건드리지 않음)
 *
 * API_VER 2 (2026-12-29): amount/cat/photo 컬럼, 영수증 사진 upload/photo, info
 * API_VER 3 (2026-12-31): 구글 로그인 + 기기별 세션, 다른 기기 연결 코드, PIN 실패 시도 제한
 */

const API_VER = 3;

/** 스크립트 속성 PIN 이 없을 때만 사용. 공개 저장소이므로 비워 둠 */
const PIN_FALLBACK = '';

const SHEET_NAME = 'items';
const SESS_SHEET = 'sessions';
const COLS = ['id', 'tab', 'text', 'qty', 'date', 'meal', 'done', 'ord', 'at', 'amount', 'cat', 'photo'];
const SESS_COLS = ['hash', 'email', 'device', 'created', 'lastSeen'];
const PHOTO_FOLDER_NAME = '게시판 영수증';
const PHOTO_MAX_BYTES = 4 * 1024 * 1024; // 사진 1장 최대 4MB (화면에서 줄여서 보내므로 보통 100~200KB)
const SESS_CACHE_SEC = 600;              // 세션 확인 결과 캐시 (세션 행을 지우면 최대 10분 뒤 차단)
const PAIR_CODE_SEC = 300;               // 연결 코드 유효 시간 5분

/**
 * API (GitHub Pages 화면에서 호출)
 * POST body(text/plain): {"fn":"...","sess":"세션 토큰","pin":"PIN","args":[...]}
 * Content-Type 을 지정하지 않은 POST 라 CORS 사전요청 없이 동작
 * 로그인 없이 부를 수 있는 것: config, login, pairUse
 */
function doPost(e) {
  let out;
  try {
    const req = JSON.parse(e.postData.contents || '{}');
    const a = req.args || [];
    if (req.fn === 'config') out = config_();
    else if (req.fn === 'login') out = login_(a[0]);
    else if (req.fn === 'pairUse') out = pairUse_(a[0]);
    else {
      const who = auth_(req);
      if (req.fn === 'getAll') out = getAll_(a[0]);
      else if (req.fn === 'apply') out = apply_(a[0]);
      else if (req.fn === 'info') out = { apiVer: API_VER, email: who.email, pin: who.pin };
      else if (req.fn === 'upload') out = upload_(a[0]);
      else if (req.fn === 'photo') out = photo_(a[0]);
      else if (req.fn === 'logout') out = logout_(req.sess);
      else if (req.fn === 'pairCreate') out = pairCreate_(who);
      else out = { error: 'BAD_FN' };
    }
  } catch (err) {
    out = { error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

// 기존 Apps Script 주소(/exec)로 접속하면 예전 화면이 열림 (GitHub 이전 후에는 안 써도 됨)
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('우리집')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * 설치·업데이트 후 편집기에서 1회 실행.
 * - 시트/헤더 준비, 세션 시트, 영수증 폴더
 * - 권한 창이 뜨면 허용 (드라이브: 영수증 / 외부 요청: 구글 로그인 확인)
 */
function setup() {
  sheet_();
  sessSheet_();
  photoFolder_();
  UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=setup', { muteHttpExceptions: true });
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('ver')) p.setProperty('ver', '1');
}

/* ---------- 인증 ---------- */

function prop_(k) { return PropertiesService.getScriptProperties().getProperty(k); }
function pin_() { return prop_('PIN') || PIN_FALLBACK; }
function pinAllowed_() { return String(prop_('ALLOW_PIN') || 'true').toLowerCase() !== 'false'; }
function allowedEmails_() {
  return String(prop_('ALLOWED_EMAILS') || '').split(',').map(s => s.trim().toLowerCase()).filter(Boolean);
}
// 'AUTH:PIN' 은 PIN 으로도 들어올 수 있다는 뜻 (예전 화면은 'PIN' 글자를 보고 PIN 창을 띄움)
function authErr_() { return pinAllowed_() ? 'AUTH:PIN' : 'AUTH'; }

/** 요청 인증: 세션 토큰이 유효하면 통과, 아니면 (PIN 허용 시) PIN 확인 */
function auth_(req) {
  if (req.sess) {
    const email = sessionEmail_(req.sess);
    if (email) return { email: email, pin: false };
  }
  if (pinAllowed_()) {
    guard_('pin', 30);
    const p = pin_();
    if (!p || String(req.pin || '') === p) return { email: '', pin: true };
    if (req.pin) fail_('pin');
  }
  throw new Error(authErr_());
}

/** 기존 google.script.run 호출(예전 /exec 화면)용 PIN 확인 */
function checkPin_(pin) {
  if (!pinAllowed_()) throw new Error('AUTH');
  const p = pin_();
  if (p && String(pin) !== p) throw new Error('PIN');
}

/** 실패 시도 제한: 10분 동안 limit 번 넘게 실패하면 잠금 */
function guard_(kind, limit) {
  const n = Number(CacheService.getScriptCache().get('fail:' + kind) || 0);
  if (n >= limit) throw new Error('LOCKED');
}
function fail_(kind) {
  const c = CacheService.getScriptCache(), k = 'fail:' + kind;
  c.put(k, String(Number(c.get(k) || 0) + 1), 600);
}

/** 로그인 화면이 처음에 묻는 설정 (공개 값만) */
function config_() {
  return { apiVer: API_VER, clientId: prop_('GOOGLE_CLIENT_ID') || '', pin: pinAllowed_() };
}

/** 구글 로그인: ID 토큰을 구글에 확인 → 허용 이메일이면 세션 발급. arg = {idToken, device} */
function login_(arg) {
  guard_('login', 20);
  const clientId = prop_('GOOGLE_CLIENT_ID');
  if (!clientId) throw new Error('NO_CLIENT_ID');
  const tok = String(arg && arg.idToken || '');
  const res = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(tok), { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) { fail_('login'); throw new Error('LOGIN_FAILED'); }
  const t = JSON.parse(res.getContentText());
  const okIss = t.iss === 'accounts.google.com' || t.iss === 'https://accounts.google.com';
  const okExp = Number(t.exp) * 1000 > Date.now();
  if (t.aud !== clientId || !okIss || !okExp || String(t.email_verified) !== 'true') { fail_('login'); throw new Error('LOGIN_FAILED'); }
  const email = String(t.email || '').toLowerCase();
  if (allowedEmails_().indexOf(email) < 0) { fail_('login'); throw new Error('NOT_ALLOWED'); }
  return { sess: newSession_(email, arg && arg.device), email: email };
}

/** 다른 기기 연결 코드 만들기 (구글 로그인한 기기에서만) → 6자리, 5분 유효 */
function pairCreate_(who) {
  if (!who.email) throw new Error('NEED_LOGIN');
  const c = CacheService.getScriptCache();
  let code;
  do { code = String(Math.floor(100000 + Math.random() * 900000)); } while (c.get('pair:' + code));
  c.put('pair:' + code, who.email, PAIR_CODE_SEC);
  return { code: code, expiresIn: PAIR_CODE_SEC };
}

/** 연결 코드로 새 기기 세션 발급. arg = {code, device} */
function pairUse_(arg) {
  guard_('pair', 10);
  const c = CacheService.getScriptCache(), k = 'pair:' + String(arg && arg.code || '').replace(/\D/g, '');
  const email = c.get(k);
  if (!email || allowedEmails_().indexOf(email) < 0) { fail_('pair'); throw new Error('BAD_CODE'); }
  c.remove(k); // 한 번만 사용
  return { sess: newSession_(email, arg && arg.device), email: email };
}

function logout_(sess) {
  if (!sess) return { ok: true };
  const h = hash_(sess), sh = sessSheet_(), n = sh.getLastRow() - 1;
  if (n > 0) {
    const rows = sh.getRange(2, 1, n, 1).getValues();
    for (let i = rows.length - 1; i >= 0; i--) if (rows[i][0] === h) sh.deleteRow(i + 2);
  }
  CacheService.getScriptCache().remove('sess:' + h);
  return { ok: true };
}

function newSession_(email, device) {
  const token = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
  const h = hash_(token), now = new Date().toISOString();
  sessSheet_().appendRow([h, email, String(device || '').slice(0, 80), now, now]);
  CacheService.getScriptCache().put('sess:' + h, email, SESS_CACHE_SEC);
  return token;
}

/** 세션 토큰 → 이메일. 시트에 없거나 허용 목록에서 빠진 이메일이면 '' */
function sessionEmail_(token) {
  const h = hash_(token), c = CacheService.getScriptCache();
  const hit = c.get('sess:' + h);
  if (hit) return hit;
  const sh = sessSheet_(), n = sh.getLastRow() - 1;
  if (n < 1) return '';
  const rows = sh.getRange(2, 1, n, 2).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (rows[i][0] === h) {
      const email = String(rows[i][1]);
      if (allowedEmails_().indexOf(email) < 0) return '';
      sh.getRange(i + 2, 5).setValue(new Date().toISOString()); // lastSeen (캐시가 만료될 때마다, 최대 10분에 한 번)
      c.put('sess:' + h, email, SESS_CACHE_SEC);
      return email;
    }
  }
  return '';
}

function hash_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(s), Utilities.Charset.UTF_8)
    .map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('');
}

function sessSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SESS_SHEET);
  if (!sh) {
    sh = ss.insertSheet(SESS_SHEET);
    sh.getRange(1, 1, 1, SESS_COLS.length).setValues([SESS_COLS]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

/* ---------- 데이터 ---------- */

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.setFrozenRows(1);
  }
  // 헤더는 항상 현재 COLS로 맞춤 (컬럼이 추가돼도 기존 데이터는 그대로)
  const head = sh.getRange(1, 1, 1, COLS.length);
  if (head.getValues()[0].join('|') !== COLS.join('|')) {
    head.setValues([COLS]).setFontWeight('bold');
    sh.getRange(1, 1, sh.getMaxRows(), COLS.length).setNumberFormat('@'); // 날짜/숫자 자동변환 방지
  }
  return sh;
}

function ver_() {
  return Number(PropertiesService.getScriptProperties().getProperty('ver') || 1);
}

function readAll_() {
  const sh = sheet_();
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  const tz = Session.getScriptTimeZone();
  return sh.getRange(2, 1, n, COLS.length).getValues()
    .filter(r => r[0] !== '')
    .map(r => ({
      id: String(r[0]),
      tab: String(r[1]),
      text: String(r[2]),
      qty: String(r[3]),
      date: r[4] instanceof Date ? Utilities.formatDate(r[4], tz, 'yyyy-MM-dd') : String(r[4]),
      meal: String(r[5]),
      done: r[6] === true || String(r[6]).toUpperCase() === 'TRUE',
      ord: Number(r[7]) || 0,
      at: Number(r[8]) || 0,
      amount: String(r[9]),
      cat: String(r[10]),
      photo: String(r[11])
    }));
}

function writeAll_(items) {
  const sh = sheet_();
  const last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, COLS.length).clearContent();
  if (items.length) {
    const rows = items.map(x => COLS.map(c => c === 'done' ? (x.done ? 'TRUE' : 'FALSE') : String(x[c] ?? '')));
    sh.getRange(2, 1, rows.length, COLS.length).setNumberFormat('@').setValues(rows);
  }
}

/** 변경 여부 확인 + 전체 조회. sinceVer가 현재 버전과 같으면 목록 생략 */
function getAll_(sinceVer) {
  const ver = ver_();
  if (sinceVer && Number(sinceVer) === ver) return { ver: ver, unchanged: true };
  return { ver: ver, items: readAll_() };
}

/**
 * 변경 적용. ops = [{op:'put', item:{...}}, {op:'del', id:'...'}]
 * 두 사람이 동시에 저장해도 꼬이지 않도록 Lock 사용, 항목 단위로 병합
 * (삭제된 생활비 항목의 영수증 사진은 되돌리기를 위해 드라이브에 그대로 둠)
 */
function apply_(ops) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const map = new Map(readAll_().map(x => [x.id, x]));
    (ops || []).forEach(o => {
      if (o.op === 'put' && o.item && o.item.id) {
        const prev = map.get(o.item.id) || {};
        map.set(o.item.id, Object.assign({}, prev, sanitize_(o.item)));
      } else if (o.op === 'del' && o.id) {
        map.delete(String(o.id));
      }
    });
    writeAll_([...map.values()]);
    const ver = ver_() + 1;
    PropertiesService.getScriptProperties().setProperty('ver', String(ver));
    return { ver: ver, items: [...map.values()] };
  } finally {
    lock.releaseLock();
  }
}

function sanitize_(x) {
  const o = {};
  COLS.forEach(c => { if (c in x) o[c] = x[c]; });
  o.id = String(o.id).slice(0, 40);
  if ('text' in o) o.text = String(o.text).slice(0, 2000); // 생활비 세부 내역이 여러 줄일 수 있어 여유 있게
  if ('qty' in o) o.qty = String(o.qty).slice(0, 40);
  if ('done' in o) o.done = !!o.done;
  if ('amount' in o) o.amount = String(o.amount).replace(/[^0-9]/g, '').slice(0, 12);
  if ('cat' in o) o.cat = String(o.cat).slice(0, 20);
  if ('photo' in o) o.photo = String(o.photo).slice(0, 100);
  return o;
}

/* ---------- 영수증 사진 (구글 드라이브 '게시판 영수증' 폴더, 비공개) ---------- */

function photoFolder_() {
  const p = PropertiesService.getScriptProperties();
  const id = p.getProperty('photoFolder');
  if (id) {
    try { return DriveApp.getFolderById(id); } catch (e) { /* 지워졌으면 새로 만듦 */ }
  }
  const f = DriveApp.createFolder(PHOTO_FOLDER_NAME);
  p.setProperty('photoFolder', f.getId());
  return f;
}

/** 사진 저장. arg = {data: 'data:image/jpeg;base64,...'} → {id} */
function upload_(arg) {
  const m = /^data:(image\/(jpeg|png|webp));base64,(.+)$/.exec(String(arg && arg.data || ''));
  if (!m) throw new Error('BAD_IMAGE');
  const bytes = Utilities.base64Decode(m[3]);
  if (bytes.length > PHOTO_MAX_BYTES) throw new Error('TOO_BIG');
  const name = 'receipt_' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss') + '.' + (m[2] === 'jpeg' ? 'jpg' : m[2]);
  const file = photoFolder_().createFile(Utilities.newBlob(bytes, m[1], name));
  return { id: file.getId() };
}

/** 사진 보기. 영수증 폴더 안의 파일만 돌려줌 → {data: 'data:...;base64,...'} */
function photo_(id) {
  const file = DriveApp.getFileById(String(id));
  const folderId = photoFolder_().getId();
  const parents = file.getParents();
  let ok = false;
  while (parents.hasNext()) { if (parents.next().getId() === folderId) { ok = true; break; } }
  if (!ok) throw new Error('NOT_FOUND');
  const blob = file.getBlob();
  return { data: 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes()) };
}

/* ---------- 예전 /exec 화면(google.script.run)용 — PIN 방식 그대로 ---------- */
function info(pin) { checkPin_(pin); return { apiVer: API_VER }; }
function getAll(pin, sinceVer) { checkPin_(pin); return getAll_(sinceVer); }
function apply(pin, ops) { checkPin_(pin); return apply_(ops); }
function upload(pin, arg) { checkPin_(pin); return upload_(arg); }
function photo(pin, id) { checkPin_(pin); return photo_(id); }
