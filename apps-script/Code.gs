/**
 * 게시판 - 서버 (Google Apps Script)
 * 스프레드시트에 바인딩된 스크립트로 사용합니다. (시트 > 확장 프로그램 > Apps Script)
 *
 * 데이터 시트 'items' 컬럼: id | tab | text | qty | date | meal | done | ord | at
 *   tab  : todo(할 일) / meal(식단) / shop(사야할 것)
 *   ord  : 할 일 우선순위 정렬값 (작을수록 위)
 *   date : 식단 날짜 (yyyy-MM-dd, 텍스트로 저장)
 *   meal : 아침 / 점심 / 저녁 / 간식
 */

// 접근 PIN. 빈 문자열이면 PIN 없이 링크만으로 사용. 예: '0427'
const PIN = '';

const SHEET_NAME = 'items';
const COLS = ['id', 'tab', 'text', 'qty', 'date', 'meal', 'done', 'ord', 'at'];

/**
 * API (GitHub Pages 화면에서 호출)
 * POST body(text/plain): {"fn":"getAll"|"apply","pin":"...","args":[...]}
 * Content-Type을 지정하지 않은 POST라 CORS 사전요청 없이 동작
 */
function doPost(e) {
  let out;
  try {
    const req = JSON.parse(e.postData.contents || '{}');
    const args = req.args || [];
    if (req.fn === 'getAll') out = getAll(req.pin, args[0]);
    else if (req.fn === 'apply') out = apply(req.pin, args[0]);
    else out = { error: 'BAD_FN' };
  } catch (err) {
    out = { error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

// 기존 Apps Script 주소(/exec)로 접속하면 예전처럼 화면도 열림 (GitHub 이전 후에는 안 써도 됨)
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('게시판')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** 최초 1회 실행: 시트 생성 + 전 컬럼 텍스트 서식(날짜 자동변환 방지) */
function setup() {
  sheet_();
  PropertiesService.getScriptProperties().setProperty('ver', '1');
}

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.getRange(1, 1, 1, COLS.length).setValues([COLS]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange('A:I').setNumberFormat('@'); // 날짜/숫자 자동변환 방지
  }
  return sh;
}

function checkPin_(pin) {
  if (PIN && String(pin) !== PIN) throw new Error('PIN');
}

function ver_() {
  return Number(PropertiesService.getScriptProperties().getProperty('ver') || 1);
}

function readAll_() {
  const sh = sheet_();
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, COLS.length).getValues()
    .filter(r => r[0] !== '')
    .map(r => ({
      id: String(r[0]),
      tab: String(r[1]),
      text: String(r[2]),
      qty: String(r[3]),
      date: r[4] instanceof Date
        ? Utilities.formatDate(r[4], Session.getScriptTimeZone(), 'yyyy-MM-dd')
        : String(r[4]),
      meal: String(r[5]),
      done: r[6] === true || String(r[6]).toUpperCase() === 'TRUE',
      ord: Number(r[7]) || 0,
      at: Number(r[8]) || 0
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
function getAll(pin, sinceVer) {
  checkPin_(pin);
  const ver = ver_();
  if (sinceVer && Number(sinceVer) === ver) return { ver: ver, unchanged: true };
  return { ver: ver, items: readAll_() };
}

/**
 * 변경 적용. ops = [{op:'put', item:{...}}, {op:'del', id:'...'}]
 * 두 사람이 동시에 저장해도 꼬이지 않도록 Lock 사용, 항목 단위로 병합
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
  if ('text' in o) o.text = String(o.text).slice(0, 500);
  if ('qty' in o) o.qty = String(o.qty).slice(0, 40);
  if ('done' in o) o.done = !!o.done;
  return o;
}
