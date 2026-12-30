/**
 * 우리집 (구 게시판) - 서버 (Google Apps Script)
 * 스프레드시트에 바인딩된 스크립트로 사용합니다. (시트 > 확장 프로그램 > Apps Script)
 *
 * 데이터 시트 'items' 컬럼: id | tab | text | qty | date | meal | done | ord | at | amount | cat | photo
 *   tab    : todo(할 일) / meal(식단) / shop(장보기) / wish(먹고 싶은 메뉴) / exp(식비) / fun(주말·하고 싶은 것)
 *   ord    : 할 일 우선순위 정렬값 (작을수록 위)
 *   date   : 날짜 (yyyy-MM-dd, 텍스트로 저장)
 *   meal   : 아침 / 점심 / 저녁 / 간식
 *   amount : 식비 금액 (원, 숫자만)
 *   cat    : 식비 분류 (장보기 / 외식 / 배달 / 카페·간식)
 *   photo  : 영수증 사진의 구글 드라이브 파일 ID ('게시판 영수증' 폴더)
 *
 * API_VER 2 (2026-12-29): amount/cat/photo 컬럼, 영수증 사진 upload/photo, info
 */

const API_VER = 2;

/**
 * 접근 PIN
 * 권장: Apps Script 편집기 > 프로젝트 설정(톱니바퀴) > 스크립트 속성에 이름 PIN, 값 원하는 숫자로 저장.
 *       그러면 이 파일을 통째로 교체해도 PIN을 다시 넣을 필요가 없고, PIN이 코드(공개 저장소)에 남지 않음.
 * 스크립트 속성이 없을 때만 아래 PIN_FALLBACK을 사용. 빈 문자열이면 PIN 없이 사용.
 */
const PIN_FALLBACK = '';

const SHEET_NAME = 'items';
const COLS = ['id', 'tab', 'text', 'qty', 'date', 'meal', 'done', 'ord', 'at', 'amount', 'cat', 'photo'];
const PHOTO_FOLDER_NAME = '게시판 영수증';
const PHOTO_MAX_BYTES = 4 * 1024 * 1024; // 사진 1장 최대 4MB (화면에서 줄여서 보내므로 보통 300KB 안팎)

/**
 * API (GitHub Pages 화면에서 호출)
 * POST body(text/plain): {"fn":"getAll"|"apply"|"info"|"upload"|"photo","pin":"...","args":[...]}
 * Content-Type을 지정하지 않은 POST라 CORS 사전요청 없이 동작
 */
function doPost(e) {
  let out;
  try {
    const req = JSON.parse(e.postData.contents || '{}');
    const args = req.args || [];
    if (req.fn === 'getAll') out = getAll(req.pin, args[0]);
    else if (req.fn === 'apply') out = apply(req.pin, args[0]);
    else if (req.fn === 'info') out = info(req.pin);
    else if (req.fn === 'upload') out = upload(req.pin, args[0]);
    else if (req.fn === 'photo') out = photo(req.pin, args[0]);
    else out = { error: 'BAD_FN' };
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
 * - 시트/헤더 준비, 영수증 폴더 생성
 * - 실행 시 구글 드라이브 권한을 묻는 창이 뜨면 허용 (영수증 사진 저장에 필요)
 */
function setup() {
  sheet_();
  photoFolder_();
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('ver')) p.setProperty('ver', '1');
}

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

function pin_() {
  return PropertiesService.getScriptProperties().getProperty('PIN') || PIN_FALLBACK;
}

function checkPin_(pin) {
  const p = pin_();
  if (p && String(pin) !== p) throw new Error('PIN');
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

/** 서버 버전 확인 (화면이 새 기능을 써도 되는지 판단) */
function info(pin) {
  checkPin_(pin);
  return { apiVer: API_VER };
}

/** 변경 여부 확인 + 전체 조회. sinceVer가 현재 버전과 같으면 목록 생략 */
function getAll(pin, sinceVer) {
  checkPin_(pin);
  const ver = ver_();
  if (sinceVer && Number(sinceVer) === ver) return { ver: ver, unchanged: true };
  return { ver: ver, items: readAll_() };
}

/**
 * 변경 적용. ops = [{op:'put', item:{...}}, {op:'del', id:'...'}]
 * 두 사람이 동시에 저장해도 꼬이지 않도록 Lock 사용, 항목 단위로 병합
 * (삭제된 식비 항목의 영수증 사진은 되돌리기를 위해 드라이브에 그대로 둠)
 */
function apply(pin, ops) {
  checkPin_(pin);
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
  if ('text' in o) o.text = String(o.text).slice(0, 2000); // 식비 세부 내역이 여러 줄일 수 있어 여유 있게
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
function upload(pin, arg) {
  checkPin_(pin);
  const m = /^data:(image\/(jpeg|png|webp));base64,(.+)$/.exec(String(arg && arg.data || ''));
  if (!m) throw new Error('BAD_IMAGE');
  const bytes = Utilities.base64Decode(m[3]);
  if (bytes.length > PHOTO_MAX_BYTES) throw new Error('TOO_BIG');
  const name = 'receipt_' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss') + '.' + (m[2] === 'jpeg' ? 'jpg' : m[2]);
  const file = photoFolder_().createFile(Utilities.newBlob(bytes, m[1], name));
  return { id: file.getId() };
}

/** 사진 보기. 영수증 폴더 안의 파일만 돌려줌 → {data: 'data:...;base64,...'} */
function photo(pin, id) {
  checkPin_(pin);
  const file = DriveApp.getFileById(String(id));
  const folderId = photoFolder_().getId();
  const parents = file.getParents();
  let ok = false;
  while (parents.hasNext()) { if (parents.next().getId() === folderId) { ok = true; break; } }
  if (!ok) throw new Error('NOT_FOUND');
  const blob = file.getBlob();
  return { data: 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes()) };
}
