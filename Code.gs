/**
 * 태극당 냉동실 재고관리 DB — Google Apps Script 백엔드 (v4 · 권한/승인/출고요청)
 * ------------------------------------------------------------------
 * 스프레드시트: 태극당 냉동실 재고관리 DB
 *   https://docs.google.com/spreadsheets/d/1ede2N1fu-stCh6xY9NB4DL-V5-fe40qS0PZ2klUvG2M/edit
 *
 * 탭
 *   state      A1:version  B1:updatedAt  C1:updatedBy  D1:json   (값은 2행)
 *   출고기록   A~J : 기록ID·일시·작업자·자리·품목·용도·제조일·박스·낱개·출고처/메모
 *   생산기록   A~J : 기록ID·일시·작업자·자리·품목·용도·제조일·박스·낱개·메모
 *   일일스냅샷 A~F : 날짜·저장시각·저장자·총ea·품목요약·상태JSON  (날짜당 1행, 그날 마지막 재고)
 *   현재현황   A~H : 자리·라인·품목·용도·제조일·박스·낱개·총ea
 *   사용자권한 A~H : 이름·PIN해시·역할·상태·요청일시·승인일시·메모·권한(JSON)
 *   출고요청   A~N : 요청ID·요청일시·요청자·상태·자리·품목·용도·제조일·박스·낱개·총ea·출고처/메모·처리일시·처리자
 *
 * ★ 권한 원칙
 *   - 재고(state)는 **승인된(approved) 사용자에게만** 내려준다.
 *   - 승인 대기(pending)·거절(rejected)·회수(revoked) 사용자에게는 state를 절대 싣지 않고
 *     code 401/403 JSON만 돌려준다. (앱 화면에는 "관리자 승인 대기 중"만 표시)
 *   - 재고 저장(save)은 관리자·현장 작업자만. 출고 요청자는 요청 등록/취소만.
 *   - 맨 처음 실행하면 갈민기(PIN 1234, admin, approved)가 자동으로 시드된다.
 *
 * GET  ?action=ping                                   → { ok, ping, version, updatedAt, auth:true }
 * GET  ?u=이름&pin=PIN해시[&action=login|users]        → 로그인 확인 / 사용자 목록(관리자)
 * GET  ?u=이름&pin=PIN해시[&action=historyDates]       → { ok, dates:[YYYY-MM-DD, ...] }  (최신순)
 * GET  ?u=이름&pin=PIN해시[&action=history&date=…]     → 그날의 생산기록·출고기록·마감 스냅샷
 * GET  ?u=이름&pin=PIN해시                            → { ok, user, version, updatedAt, state }
 * POST { action:'join'|'login'|'save'|'requestShip'|'cancelRequest'|'deleteRequest'|'setPin'|'adminUser', u, pin, ... }
 *   - adminUser : how='approve'|'reject'|'revoke'|'role'|'resetPin'|'delete'(사용자 삭제, 관리자 본인 불가)
 *   - deleteRequest : 관리자가 출고요청 기록을 지운다 (state.shipRequests + 출고요청 탭, 재고·출고기록은 그대로)
 *
 * ★ 날짜별 스토리(일일 요약)
 *   - 재고를 바꾸는 저장(save)마다 오늘 날짜(Asia/Seoul) 행을 일일스냅샷에서 만들거나 덮어써
 *     '그날 마지막 재고'를 남긴다(날짜당 1행). 상태JSON에는 shipments/receipts 배열을 빼고
 *     slots·layout·customItems 등만 담아 50,000자 제한에 여유를 둔다.
 *   - 생산·출고·스냅샷의 날짜를 모아 historyDates 로 돌려주고, history&date=… 로 그날 기록을 준다.
 *   - 조회도 승인된(approved) 사용자만 — 미승인자는 401/403 JSON만 받는다.
 *
 * 웹앱 (배포 > 새 배포 > 웹 앱)
 *   실행 계정 : 나
 *   액세스 권한 : 모든 사용자
 *   → https://script.google.com/macros/s/…/exec 주소를 미니앱의 '실시간 구글 시트 연동'에 붙여넣는다.
 */

/* ===== 설정 ===== */
var SPREADSHEET_ID = '1ede2N1fu-stCh6xY9NB4DL-V5-fe40qS0PZ2klUvG2M';   /* 비워 두면 이 스크립트가 붙은 스프레드시트를 사용 */
var STATE_SHEET = 'state';
var OUT_SHEET = '출고기록';
var PROD_SHEET = '생산기록';
var SNAP_SHEET = '일일스냅샷';
var NOW_SHEET = '현재현황';
var USER_SHEET = '사용자권한';
var REQ_SHEET = '출고요청';

var OUT_HEADERS = ['기록ID', '일시', '작업자', '자리', '품목', '용도', '제조일', '박스', '낱개', '출고처/메모'];
var PROD_HEADERS = ['기록ID', '일시', '작업자', '자리', '품목', '용도', '제조일', '박스', '낱개', '메모'];
var SNAP_HEADERS = ['날짜', '저장시각', '저장자', '총ea', '품목요약', '상태JSON'];
var NOW_HEADERS = ['자리', '라인', '품목', '용도', '제조일', '박스', '낱개', '총ea'];
var STATE_HEADERS = ['version', 'updatedAt', 'updatedBy', 'json'];
var USER_HEADERS = ['이름', 'PIN해시', '역할', '상태', '요청일시', '승인일시', '메모', '권한'];
var REQ_HEADERS = ['요청ID', '요청일시', '요청자', '상태', '자리', '품목', '용도', '제조일', '박스', '낱개', '총ea', '출고처/메모', '처리일시', '처리자'];

var MAX_STATE_CHARS = 45000;   /* 셀 1개 50,000자 제한 → 여유 있게 */
var MAX_SNAPSHOT_CHARS = 45000;  /* 일일스냅샷 상태JSON도 같은 여유 */
var KEEP_SHIPMENTS = 120;      /* state 셀이 넘칠 때 남길 최근 출고 기록 수 */
var KEEP_RECEIPTS = 60;
var KEEP_REQUESTS = 200;
var KEEP_DELETED = 200;        /* 지운 출고요청 ID 기억(낡은 기기가 되살리지 않게) */

var ADMIN_NAME = '갈민기';
var ADMIN_PIN = '1234';        /* 최초 시드 전용(숫자 4자리) — 앱에서 바꾸면 시트의 PIN해시가 바뀐다. 이후 비밀번호는 4~20자 아무 글자나 가능 */
var ROLES = { admin: '관리자', worker: '현장 작업자', requester: '출고 요청자' };

/* 기능별 권한 — 사람마다 따로 준다. 관리자(role=admin)는 항상 전부 true.
 *   in 입고 · out 출고 · move 자리 이동 · approve 출고요청 승인/반려 · request 출고 요청
 *   print 인쇄 · aside 렉·선반 관리 · users 사용자·권한 관리(관리자 전용) */
var PERM_KEYS = ['in', 'out', 'move', 'approve', 'request', 'print', 'receipts', 'aside', 'users'];
/* 화면에 체크박스로 보여 주는 권한 — 렉·선반(aside)은 따로 묻지 않고 입고/출고 권한을 따른다 */
var PERM_SHOWN = ['in', 'out', 'move', 'approve', 'request', 'print', 'receipts'];
var ROLE_PERMS = {
  admin: { in: true, out: true, move: true, approve: true, request: true, print: true, receipts: true, aside: true, users: true },
  worker: { in: true, out: true, move: true, approve: true, request: true, print: true, receipts: false, aside: true, users: false },
  requester: { in: false, out: false, move: false, approve: false, request: true, print: true, receipts: false, aside: false, users: false }
};
var MAX_PIN_FAILS = 8;         /* 이름당 10분에 8회까지 (CacheService 있을 때) */
var JAALEE_TOKEN = 'FMSsFugix02+7DHdHVy9tw==';

var PURPOSES = {
  p3: { label: '3p용', eaPerBox: 100 },
  ecom: { label: '이커머스', eaPerBox: 80 },
  ice: { label: '얼음', eaPerBox: 0 }
};

/* ===== 진입점 ===== */
function doGet(e) {
  try {
    var p = (e && e.parameter) || {};
    var st = readState_();
    if (String(p.action || '') === 'ping') {
      /* 핑은 로그인 없이 버전만 알려 준다(재고는 싣지 않는다) */
      return json_({ ok: true, ping: true, version: st.version, updatedAt: st.updatedAt, updatedBy: st.updatedBy, auth: true });
    }
    var a = authenticate_(p.u, p.pin || p.p);
    if (!a.ok) return json_(denied_(a));

    var action = String(p.action || '');
    if (action === 'login') {
      return json_({ ok: true, user: a.user, version: st.version, updatedAt: st.updatedAt });
    }
    if (action === 'users') {
      if (a.user.role !== 'admin') return json_({ ok: false, code: 403, error: 'forbidden', message: '관리자만 사용자 목록을 볼 수 있습니다' });
      return json_({ ok: true, users: publicUsers_() });
    }
    if (action === 'temps') return json_({ ok: true, temps: fetchJaaleeTemps_() });
    /* 날짜별 스토리 — 승인된 사용자만 (위에서 authenticate_ 를 통과해야 여기까지 온다) */
    if (action === 'historyDates') return json_(historyDates_());
    if (action === 'history') return json_(historyFor_(p.date || p.d));
    if (action === 'state' || action === '') {
      var data = null;
      if (st.json) { try { data = JSON.parse(st.json); } catch (err) { data = null; } }
      return json_({
        ok: true, version: st.version, updatedAt: st.updatedAt, updatedBy: st.updatedBy,
        user: a.user, state: data, temps: fetchJaaleeTemps_()
      });
    }
    return json_({ ok: false, error: '알 수 없는 action: ' + action });
  } catch (err) {
    return json_({ ok: false, error: String((err && err.message) || err) });
  }
}

function doPost(e) {
  var body;
  try {
    body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
  } catch (err) {
    return json_({ ok: false, error: 'JSON 본문을 읽지 못했습니다' });
  }
  var action = String(body.action || 'save');
  try {
    if (action === 'join') return json_(join_(body));

    var a = authenticate_(body.u || body.name, body.pin || body.p);
    if (!a.ok) return json_(denied_(a));

    if (action === 'login') {
      var st0 = readState_();
      return json_({ ok: true, user: a.user, version: st0.version, updatedAt: st0.updatedAt });
    }
    if (action === 'setPin') return json_(setPin_(a.user, body));
    if (action === 'adminUser') return json_(adminUser_(a.user, body));
    if (action === 'requestShip') return json_(addRequest_(a.user, body));
    if (action === 'cancelRequest') return json_(cancelRequest_(a.user, body));
    if (action === 'deleteRequest') return json_(deleteRequest_(a.user, body));
    if (action === 'save') {
      if (!canPerm_(a.user, 'in') && !canPerm_(a.user, 'out')) {
        return json_({ ok: false, code: 403, error: 'forbidden', message: '재고를 수정할 권한이 없습니다', role: a.user.role, perms: a.user.perms });
      }
      return json_(saveState_(a.user, body));
    }
    return json_({ ok: false, error: '알 수 없는 action: ' + action });
  } catch (err) {
    return json_({ ok: false, error: String((err && err.stack) || (err && err.message) || err) });
  }
}

/** 스프레드시트를 열어 시트를 준비하고 관리자 계정을 시드한다(수동 1회 실행용). */
function setup() {
  var state = ensureSheet_(STATE_SHEET, STATE_HEADERS);
  ensureSheet_(OUT_SHEET, OUT_HEADERS);
  ensureSheet_(PROD_SHEET, PROD_HEADERS);
  ensureSheet_(SNAP_SHEET, SNAP_HEADERS);
  ensureSheet_(NOW_SHEET, NOW_HEADERS);
  ensureSheet_(REQ_SHEET, REQ_HEADERS);
  ensureUsers_();
  try { state.getRange(2, 2).setNumberFormat('@'); } catch (err) {}
  var row = state.getRange(2, 1, 1, 4).getValues()[0];
  if (!Number(row[0])) state.getRange(2, 1, 1, 4).setValues([[1, nowIso_(), '초기설정', row[3] || '']]);
  return 'ok';
}

/* ===== 공통 ===== */
function resetAuth() {
  ScriptApp.invalidateAuth();
}

function testJaaleeTemps() {
  try {
    var resp = UrlFetchApp.fetch('https://sensor.jaalee.com/v1/open/data/all', {
      method: 'get',
      headers: { Authorization: JAALEE_TOKEN },
      muteHttpExceptions: true
    });
    Logger.log('HTTP ' + resp.getResponseCode() + ' body: ' + String(resp.getContentText() || '').slice(0, 300));
  } catch (e) {
    Logger.log('ERR: ' + String(e && e.message || e));
  }
  var res = fetchJaaleeTemps_();
  Logger.log('temps: ' + JSON.stringify(res));
  return res;
}

function fetchJaaleeTemps_() {
  if (!JAALEE_TOKEN) return [];
  var cache = null;
  try {
    cache = CacheService.getScriptCache();
    var hit = cache.get('jaalee_temps_v1');
    if (hit) {
      var parsed = JSON.parse(hit);
      if (parsed && parsed.length) return parsed;
    }
  } catch (e) {}
  try {
    var resp = UrlFetchApp.fetch('https://sensor.jaalee.com/v1/open/data/all', {
      method: 'get',
      headers: { Authorization: JAALEE_TOKEN },
      muteHttpExceptions: true
    });
    if (resp.getResponseCode() !== 200) return [];
    var body = JSON.parse(resp.getContentText() || '{}');
    if (Number(body.code) !== 0 || !body.data || !body.data.length) return [];
    var out = [];
    for (var i = 0; i < body.data.length; i++) {
      var d = body.data[i];
      out.push({
        alias: String(d.alias || d.mac || ''),
        mac: String(d.mac || ''),
        temp: typeof d.temperature === 'number' ? Math.round(d.temperature * 10) / 10 : null,
        hum: typeof d.humidity === 'number' ? Math.round(d.humidity) : null,
        power: typeof d.power === 'number' ? d.power : null,
        time: d.time || 0
      });
    }
    if (cache && out.length) {
      try { cache.put('jaalee_temps_v1', JSON.stringify(out), 70); } catch (e2) {}
    }
    return out;
  } catch (err) {
    return [];
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function denied_(a) {
  return {
    ok: false, code: a.code || 403, error: a.error || 'forbidden',
    status: a.status || '', message: a.message || '사용 권한이 없습니다'
  };
}

function book_() {
  return SPREADSHEET_ID ? SpreadsheetApp.openById(SPREADSHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
}

function nowIso_() {
  return Utilities.formatDate(new Date(), 'Asia/Seoul', "yyyy-MM-dd'T'HH:mm:ss");
}

/** 시트가 날짜로 해석해 '2026-12-02 15:20:00' 으로 돌려줘도 앱과 같은 형식으로 맞춘다. */
function normalizeIso_(v) {
  if (v == null || v === '') return '';
  if (Object.prototype.toString.call(v) === '[object Date]') {
    return Utilities.formatDate(v, 'Asia/Seoul', "yyyy-MM-dd'T'HH:mm:ss");
  }
  var s = String(v).trim().replace(' ', 'T');
  var m = /^(\d{4}-\d{2}-\d{2})T(\d{2}:\d{2})(:\d{2})?/.exec(s);
  return m ? m[1] + 'T' + m[2] + (m[3] || ':00') : s;
}

/** 날짜 열·일시 값을 'YYYY-MM-DD' 로 맞춘다(시트가 Date 로 돌려줘도). */
function dateKey_(v) {
  if (v == null || v === '') return '';
  if (Object.prototype.toString.call(v) === '[object Date]') {
    return Utilities.formatDate(v, 'Asia/Seoul', 'yyyy-MM-dd');
  }
  var s = String(v).trim();
  var m = /^(\d{4})-(\d{2})-(\d{2})/.exec(s);
  if (m) return m[1] + '-' + m[2] + '-' + m[3];
  m = /^(\d{4})\/(\d{1,2})\/(\d{1,2})/.exec(s);
  if (m) return m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
  var iso = normalizeIso_(s);
  return iso.slice(0, 10);
}

/** 시트의 용도 칸(한글 label 또는 키)을 purpose 키로 바꾼다. */
function purposeKey_(v) {
  var s = String(v == null ? '' : v).trim();
  if (!s) return 'p3';
  if (PURPOSES[s]) return s;
  for (var k in PURPOSES) {
    if (PURPOSES[k].label === s) return k;
  }
  if (/이컴|ecom/i.test(s)) return 'ecom';
  if (/얼음|ice/i.test(s)) return 'ice';
  return 'p3';
}

function ensureSheet_(name, headers) {
  var ss = book_();
  var sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (headers && headers.length) {
    var first = sh.getRange(1, 1, 1, headers.length).getValues()[0];
    var same = true;
    for (var i = 0; i < headers.length; i++) {
      if (String(first[i]) !== headers[i]) { same = false; break; }
    }
    if (!same) sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  }
  return sh;
}

function readState_() {
  var sh = ensureSheet_(STATE_SHEET, STATE_HEADERS);
  var v = sh.getRange(2, 1, 1, 4).getValues()[0];
  return {
    version: Number(v[0]) || 0,
    updatedAt: normalizeIso_(v[1]),
    updatedBy: v[2] ? String(v[2]) : '',
    json: v[3] ? String(v[3]) : ''
  };
}

function writeState_(version, updatedAt, updatedBy, stateObj) {
  var sh = ensureSheet_(STATE_SHEET, STATE_HEADERS);
  var range = sh.getRange(2, 1, 1, 4);
  try { sh.getRange(2, 2).setNumberFormat('@'); } catch (err) {}   /* B2는 글자로 고정 */
  range.setValues([[version, updatedAt, updatedBy, JSON.stringify(stateObj)]]);
}

/** state 셀이 50,000자를 넘지 않도록 오래된 기록을 덜어낸다.
 *  반환: { state: 저장할 상태, dropped: 덜어낸 기록 수 }  — 출고기록 탭에는 전부 남는다. */
function trimState_(s) {
  var copy = JSON.parse(JSON.stringify(s));
  function len(o) { return JSON.stringify(o).length; }
  if (len(copy) <= MAX_STATE_CHARS) return { state: copy, dropped: 0 };
  var dropped = 0;
  var ship = (copy.shipments || []).slice(0, KEEP_SHIPMENTS);
  var rec = (copy.receipts || []).slice(0, KEEP_RECEIPTS);
  dropped += (copy.shipments || []).length - ship.length;
  dropped += (copy.receipts || []).length - rec.length;
  copy.shipments = ship;
  copy.receipts = rec;
  if (len(copy) > MAX_STATE_CHARS) {
    dropped += ship.length - Math.min(ship.length, 40) + rec.length - Math.min(rec.length, 20);
    copy.shipments = ship.slice(0, 40);
    copy.receipts = rec.slice(0, 20);
  }
  if (len(copy) > MAX_STATE_CHARS && (copy.shipRequests || []).length > KEEP_REQUESTS) {
    var reqs = copy.shipRequests.filter(function (r) { return r && (r.status === 'pending' || r.status === 'confirmed'); });
    var done = copy.shipRequests.filter(function (r) { return !r || (r.status !== 'pending' && r.status !== 'confirmed'); });
    copy.shipRequests = reqs.concat(done.slice(0, Math.max(0, KEEP_REQUESTS - reqs.length)));
    dropped += (s.shipRequests || []).length - copy.shipRequests.length;
  }
  if (len(copy) > MAX_STATE_CHARS) {
    /* 그래도 넘치면 기록을 비우고 재고만 남긴다 (원본은 출고기록 탭에 남아 있음) */
    dropped += copy.shipments.length + copy.receipts.length;
    copy.shipments = [];
    copy.receipts = [];
  }
  return { state: copy, dropped: dropped };
}

/* ===== 사용자 · 권한 ===== */
function hashPin_(pin) {
  var h = 5381, s = String(pin == null ? '' : pin);
  for (var i = 0; i < s.length; i++) h = ((h * 33) ^ s.charCodeAt(i)) >>> 0;
  return 'v1:' + h.toString(36);
}

function pinHashOk_(v) {
  return /^v\d+:[a-z0-9]{2,40}$/.test(String(v || ''));
}

function readUsers_() {
  var sh = ensureSheet_(USER_SHEET, USER_HEADERS);
  var last = sh.getLastRow();
  if (last < 2) return [];
  var rows = sh.getRange(2, 1, last - 1, USER_HEADERS.length).getValues();
  var out = [];
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    var name = String(r[0] || '').trim();
    if (!name) continue;
    out.push({
      row: i + 2, name: name, pinHash: String(r[1] || ''), role: String(r[2] || 'worker'),
      status: String(r[3] || 'pending'), requestedAt: normalizeIso_(r[4]),
      approvedAt: normalizeIso_(r[5]), note: String(r[6] || ''),
      perms: parsePerms_(r[7])
    });
  }
  return out;
}

/** 시트의 권한(JSON 글자) → 객체. 비어 있거나 깨졌으면 null(역할 기본값을 따른다). */
function parsePerms_(v) {
  if (v == null || v === '') return null;
  var obj = v;
  if (typeof v === 'string') {
    try { obj = JSON.parse(v); } catch (e) { return null; }
  }
  if (!obj || typeof obj !== 'object') return null;
  var out = {}, any = false;
  for (var i = 0; i < PERM_KEYS.length; i++) {
    var k = PERM_KEYS[i];
    if (obj[k] === undefined) continue;
    out[k] = !!obj[k];
    any = true;
  }
  return any ? out : null;
}

/** 관리자가 보낸 권한 맵 정리 — 모르는 키는 버리고 6개 보이는 권한을 명시적으로 받는다. */
function sanitizePerms_(p) {
  if (!p || typeof p !== 'object') return null;
  var out = {};
  for (var i = 0; i < PERM_KEYS.length; i++) {
    var k = PERM_KEYS[i];
    out[k] = !!p[k];
  }
  /* 렉·선반은 입고/출고를 따를 때가 많지만 관리자가 준 값이 있으면 그것을 쓴다 */
  if (p.aside === undefined) out.aside = !!(p['in'] || p.out);
  out.users = false;   /* 권한 관리는 관리자만 — 일반 사용자에게는 주지 않는다 */
  return out;
}

function defaultPerms_(role) {
  var base = ROLE_PERMS[role] || ROLE_PERMS.worker, out = {};
  for (var i = 0; i < PERM_KEYS.length; i++) out[PERM_KEYS[i]] = !!base[PERM_KEYS[i]];
  return out;
}

/** 실제로 적용되는 권한 — 관리자는 전부, 그 외에는 저장된 권한(없으면 역할 기본값). */
function effectivePerms_(userRow) {
  if (!userRow) return defaultPerms_('requester');
  if (userRow.role === 'admin') {
    var all = {};
    for (var i = 0; i < PERM_KEYS.length; i++) all[PERM_KEYS[i]] = true;
    return all;
  }
  return userRow.perms ? mergePerms_(userRow.role, userRow.perms) : defaultPerms_(userRow.role);
}

function mergePerms_(role, perms) {
  var base = defaultPerms_(role), out = {};
  for (var i = 0; i < PERM_KEYS.length; i++) {
    var k = PERM_KEYS[i];
    out[k] = (perms[k] === undefined) ? !!base[k] : !!perms[k];
  }
  out.users = role === 'admin';
  return out;
}

/** 서버 검증용 — user 는 authenticate_ 가 돌려준 { name, role, perms }. */
function canPerm_(user, key) {
  if (!user) return false;
  if (String(user.role) === 'admin') return true;
  if (key === 'users') return false;
  if (key === 'aside') return !!(user.perms && (user.perms['in'] || user.perms.out));
  return !!(user.perms && user.perms[key]);
}

function writeUserRow_(user) {
  var sh = ensureSheet_(USER_SHEET, USER_HEADERS);
  sh.getRange(user.row, 1, 1, USER_HEADERS.length).setValues([[
    user.name, user.pinHash, user.role, user.status, user.requestedAt || '', user.approvedAt || '', user.note || '',
    user.perms ? JSON.stringify(user.perms) : ''
  ]]);
}

/** 사용자 탭이 비어 있으면 갈민기(관리자)를 시드하고,
 *  관리자가 한 명도 없으면 갈민기를 관리자로 복구한다. */
function ensureUsers_() {
  var users = readUsers_();
  if (!users.length) {
    var sh = ensureSheet_(USER_SHEET, USER_HEADERS);
    var now = nowIso_();
    sh.getRange(2, 1, 1, USER_HEADERS.length).setValues([[
      ADMIN_NAME, hashPin_(ADMIN_PIN), 'admin', 'approved', now, now, '기본 관리자', JSON.stringify(defaultPerms_('admin'))
    ]]);
    return readUsers_();
  }
  var hasAdmin = false;
  for (var i = 0; i < users.length; i++) {
    if (users[i].name === ADMIN_NAME && users[i].status === 'approved' && users[i].role === 'admin') hasAdmin = true;
  }
  if (!hasAdmin) {
    var hit = null;
    for (var j = 0; j < users.length; j++) if (users[j].name === ADMIN_NAME) { hit = users[j]; break; }
    if (hit) {
      hit.role = 'admin'; hit.status = 'approved';
      if (!hit.pinHash || !pinHashOk_(hit.pinHash)) hit.pinHash = hashPin_(ADMIN_PIN);
      if (!hit.approvedAt) hit.approvedAt = nowIso_();
      writeUserRow_(hit);
      return readUsers_();
    }
    var sh2 = ensureSheet_(USER_SHEET, USER_HEADERS);
    var now2 = nowIso_();
    sh2.getRange(2, 1, 1, USER_HEADERS.length).setValues([[
      ADMIN_NAME, hashPin_(ADMIN_PIN), 'admin', 'approved', now2, now2, '기본 관리자(복구)', JSON.stringify(defaultPerms_('admin'))
    ]]);
    return readUsers_();
  }
  return users;
}

function findUser_(name) {
  var users = ensureUsers_();
  var want = String(name || '').trim();
  for (var i = 0; i < users.length; i++) if (users[i].name === want) return users[i];
  return null;
}

function failKey_(name) { return 'tgd:pin:' + String(name || ''); }
function failCount_(name) {
  try {
    if (typeof CacheService === 'undefined' || !CacheService) return 0;
    var v = CacheService.getScriptCache().get(failKey_(name));
    return Number(v) || 0;
  } catch (e) { return 0; }
}
function bumpFail_(name) {
  try {
    if (typeof CacheService === 'undefined' || !CacheService) return;
    var n = failCount_(name) + 1;
    CacheService.getScriptCache().put(failKey_(name), String(n), 600);
  } catch (e) {}
}
function clearFail_(name) {
  try {
    if (typeof CacheService === 'undefined' || !CacheService) return;
    CacheService.getScriptCache().remove(failKey_(name));
  } catch (e) {}
}

/** 이름 + PIN해시 확인. 성공: {ok:true, user} / 실패: {ok:false, code, status, message} */
function authenticate_(name, pinHash) {
  var n = String(name || '').trim();
  var h = String(pinHash || '');
  if (!n || !h) return { ok: false, code: 401, error: 'unauthorized', message: '로그인이 필요합니다' };
  var user = findUser_(n);
  if (!user) {
    return { ok: false, code: 401, error: 'unauthorized', message: '등록되지 않은 이름입니다. [회원가입]으로 요청해 주세요.' };
  }
  if (failCount_(n) >= MAX_PIN_FAILS) {
    return { ok: false, code: 429, error: 'locked', message: '비밀번호를 여러 번 틀렸습니다. 10분 뒤에 다시 시도해 주세요.' };
  }
  if (String(user.pinHash) !== h) {
    bumpFail_(n);
    return { ok: false, code: 401, error: 'unauthorized', message: '비밀번호(PIN)가 맞지 않습니다' };
  }
  clearFail_(n);
  if (user.status === 'pending') {
    return { ok: false, code: 403, status: 'pending', error: 'pending', message: '관리자(' + ADMIN_NAME + ') 승인 대기 중입니다' };
  }
  if (user.status === 'rejected') {
    return { ok: false, code: 403, status: 'rejected', error: 'rejected', message: '사용 요청이 거절되었습니다. 관리자에게 문의해 주세요.' };
  }
  if (user.status === 'revoked') {
    return { ok: false, code: 403, status: 'revoked', error: 'revoked', message: '사용 권한이 회수되었습니다. 관리자에게 다시 요청해 주세요.' };
  }
  if (user.status !== 'approved') {
    return { ok: false, code: 403, status: user.status, error: 'pending', message: '관리자 승인 대기 중입니다' };
  }
  return { ok: true, user: { name: user.name, role: user.role || 'worker', status: user.status, approvedAt: user.approvedAt || '', perms: effectivePerms_(user) } };
}

function publicUsers_() {
  return ensureUsers_().map(function (u) {
    return {
      name: u.name, role: u.role, status: u.status, requestedAt: u.requestedAt, approvedAt: u.approvedAt,
      perms: effectivePerms_(u)
    };
  });
}

/** 새 사용자 요청(회원가입). 승인 전에는 state를 볼 수 없다. 역할은 관리자가 승인할 때 정한다. */
function join_(body) {
  var name = String(body.name || body.u || '').trim();
  var pin = String(body.pin || body.pinHash || '');
  if (!name || name.length > 20) return { ok: false, error: '이름을 1~20자로 입력해 주세요' };
  if (!pinHashOk_(pin)) return { ok: false, error: '비밀번호를 공백 없이 4~20자로 정해 주세요' };
  /* 역할·권한은 회원가입 때 받지 않는다 — 관리자가 승인하면서 체크해 준다 */

  var lock = LockService.getScriptLock();
  if (lock.tryLock(20000)) {
    try {
      var user = findUser_(name);
      var now = nowIso_();
      if (!user) {
        var sh = ensureSheet_(USER_SHEET, USER_HEADERS);
        sh.appendRow([name, pin, 'worker', 'pending', now, '', '회원가입 요청', '']);
        return { ok: true, status: 'pending', message: '관리자(' + ADMIN_NAME + ') 승인 대기 중입니다', name: name, role: 'worker', perms: defaultPerms_('worker') };
      }
      if (user.status === 'approved') {
        return { ok: false, code: 409, error: 'exists', status: 'approved', message: '이미 승인된 이름입니다. 그 이름으로 로그인하거나, 다른 이름(예: ' + name + '2)으로 요청해 주세요.' };
      }
      if (user.status === 'pending') {
        user.pinHash = pin; user.role = 'worker'; user.perms = null; user.requestedAt = now; user.note = '회원가입 요청(다시)';
        writeUserRow_(user);
        return { ok: true, status: 'pending', message: '관리자(' + ADMIN_NAME + ') 승인 대기 중입니다', name: name, role: 'worker', perms: defaultPerms_('worker') };
      }
      /* 거절·회수된 이름: 다시 pending 으로 */
      user.pinHash = pin; user.role = 'worker'; user.perms = null; user.status = 'pending';
      user.requestedAt = now; user.approvedAt = ''; user.note = '회원가입 요청(재신청)';
      writeUserRow_(user);
      return { ok: true, status: 'pending', message: '관리자(' + ADMIN_NAME + ') 승인 대기 중입니다', name: name, role: 'worker', perms: defaultPerms_('worker') };
    } finally {
      try { lock.releaseLock(); } catch (e) {}
    }
  }
  return { ok: false, error: 'busy', retry: true };
}

/** 본인 PIN 변경 */
function setPin_(user, body) {
  var next = String(body.newPin || body.newPinHash || '');
  if (!pinHashOk_(next)) return { ok: false, error: '새 비밀번호를 공백 없이 4~20자로 정해 주세요' };
  var hit = findUser_(user.name);
  if (!hit) return { ok: false, error: '사용자를 찾을 수 없습니다' };
  hit.pinHash = next;
  hit.note = 'PIN 변경 ' + nowIso_();
  writeUserRow_(hit);
  return { ok: true };
}

/** 관리자: 승인 · 거절 · 권한 회수 · 역할 변경 · PIN 초기화 · 사용자 삭제 */
function adminUser_(actor, body) {
  if (!actor || actor.role !== 'admin') {
    return { ok: false, code: 403, error: 'forbidden', message: '관리자만 사용자 권한을 바꿀 수 있습니다' };
  }
  var target = String(body.target || body.name || '').trim();
  var how = String(body.how || body.act || body.do || '').trim();
  if (!target) return { ok: false, error: '대상 이름이 없습니다' };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { ok: false, error: 'busy', retry: true };
  try {
    var user = findUser_(target);
    if (!user) return { ok: false, error: '대상 사용자를 찾을 수 없습니다' };
    var now = nowIso_();

    if (how === 'approve') {
      var p = sanitizePerms_(body.perms);
      var r = String(body.role || user.role || 'worker');
      /* 권한을 체크해 보냈으면 그에 맞춰 역할 이름도 맞춘다(화면 표시용) */
      if (p) r = (p['in'] || p.out || p.move || p.approve) ? 'worker' : 'requester';
      if (r !== 'worker' && r !== 'requester' && r !== 'admin') r = 'worker';
      if (user.name === ADMIN_NAME) r = 'admin';
      user.role = r;
      /* 관리자가 체크한 권한으로 승인한다. 안 보냈으면 역할 기본값. */
      user.perms = p || user.perms || defaultPerms_(r);
      if (r === 'admin') user.perms = defaultPerms_('admin');
      user.status = 'approved'; user.approvedAt = now; user.note = '승인 ' + now;
      writeUserRow_(user);
      return { ok: true, user: { name: user.name, role: user.role, status: user.status, perms: effectivePerms_(user) }, users: publicUsers_() };
    }
    if (how === 'setPerms' || how === 'perms') {
      var np = sanitizePerms_(body.perms);
      if (!np) return { ok: false, error: '권한 값을 읽지 못했습니다' };
      if (user.name === ADMIN_NAME || user.role === 'admin') {
        user.perms = defaultPerms_('admin');
      } else {
        user.perms = np;
        /* 권한에 맞춰 역할 이름도 맞춰 둔다(화면 표시용) */
        user.role = (np['in'] || np.out || np.move || np.approve) ? 'worker' : 'requester';
      }
      user.note = '권한 변경 ' + now;
      writeUserRow_(user);
      return { ok: true, user: { name: user.name, role: user.role, status: user.status, perms: effectivePerms_(user) }, users: publicUsers_() };
    }
    if (how === 'reject') {
      if (user.name === ADMIN_NAME) return { ok: false, error: '관리자 본인은 거절할 수 없습니다' };
      user.status = 'rejected'; user.note = '거절 ' + now;
      writeUserRow_(user);
      return { ok: true, users: publicUsers_() };
    }
    if (how === 'revoke') {
      if (user.name === ADMIN_NAME) return { ok: false, error: '관리자 본인의 권한은 회수할 수 없습니다' };
      user.status = 'revoked'; user.note = '권한 회수 ' + now;
      writeUserRow_(user);
      return { ok: true, users: publicUsers_() };
    }
    if (how === 'role') {
      var nr = String(body.role || '');
      if (nr !== 'worker' && nr !== 'requester') return { ok: false, error: '역할은 작업자 또는 요청자로만 바뀔 수 있습니다' };
      if (user.name === ADMIN_NAME) return { ok: false, error: '관리자 역할은 바뀔 수 없습니다' };
      user.role = nr;
      if (!user.perms) user.perms = defaultPerms_(nr);
      user.note = '역할 변경 ' + now;
      writeUserRow_(user);
      return { ok: true, user: { name: user.name, role: user.role, status: user.status, perms: effectivePerms_(user) }, users: publicUsers_() };
    }
    if (how === 'resetPin') {
      var ph = String(body.newPin || body.newPinHash || '');
      if (!pinHashOk_(ph)) return { ok: false, error: '비밀번호를 공백 없이 4~20자로 정해 주세요' };
      user.pinHash = ph; user.note = 'PIN 초기화 ' + now;
      writeUserRow_(user);
      return { ok: true, users: publicUsers_() };
    }
    if (how === 'delete' || how === 'remove') {
      /* 본인(지금 로그인한 관리자)과 갈민기, 마지막 관리자는 지우지 않는다 */
      if (user.name === String(actor.name || '') || user.name === ADMIN_NAME) {
        return { ok: false, error: '관리자 본인은 삭제할 수 없습니다' };
      }
      if (user.role === 'admin' && user.status === 'approved') {
        var admins = 0, all = readUsers_();
        for (var ai = 0; ai < all.length; ai++) {
          if (all[ai].role === 'admin' && all[ai].status === 'approved') admins++;
        }
        if (admins <= 1) return { ok: false, error: '마지막 관리자는 삭제할 수 없습니다' };
      }
      ensureSheet_(USER_SHEET, USER_HEADERS).deleteRow(user.row);
      return { ok: true, deleted: user.name, users: publicUsers_() };
    }
    return { ok: false, error: '알 수 없는 요청: ' + how };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/* ===== 재고 저장 ===== */
function saveState_(user, body) {
  if (!body.state || !body.state.slots) {
    return { ok: false, error: 'state가 없습니다' };
  }
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) {
    return { ok: false, error: 'busy', retry: true };
  }
  try {
    var cur = readState_();
    var clientVersion = (body.clientVersion == null) ? null : Number(body.clientVersion);
    var conflict = false;

    if (clientVersion == null || clientVersion === 0) {
      /* 처음 연결하는 기기
       *  - 시트가 아직 초기 시드 그대로(version 1)면 기기 상태를 그대로 받는다
       *    (그 전에 이 기기에서 입력한 내용이 시드보다 많을 수 있다)
       *  - 이미 여러 번 저장된 상태(version > 1)면 서버를 따른다
       *    (브라우저 데이터를 지운 기기가 초기 시드로 덮어쓰는 것을 막는다) */
      if (cur.json && cur.version > 1) conflict = true;
    } else if (clientVersion < cur.version) {
      conflict = true;
    }

    if (conflict) {
      var serverState = null;
      if (cur.json) { try { serverState = JSON.parse(cur.json); } catch (err2) { serverState = null; } }
      return {
        ok: true, conflict: true, version: cur.version,
        updatedAt: cur.updatedAt, updatedBy: cur.updatedBy, state: serverState, role: user.role
      };
    }

    var incoming = body.state;
    /* 다른 기기(요청자 포함)가 그 사이 올린 출고요청을 잃지 않도록 합치고,
     * 관리자가 지운 요청(deletedRequests)은 낡은 기기가 다시 올려도 되살리지 않는다 */
    var serverStateObj = null;
    if (cur.json) { try { serverStateObj = JSON.parse(cur.json); } catch (e) { serverStateObj = null; } }
    /* 지운 요청 ID는 관리자만 남길 수 있다(일반 사용자가 save로 기록을 지우지 못하게) */
    incoming.deletedRequests = mergeDeletedRequests_(
      serverStateObj ? serverStateObj.deletedRequests : [],
      (user && user.role === 'admin') ? incoming.deletedRequests : []
    );
    if (serverStateObj) incoming.shipRequests = mergeShipRequests_(serverStateObj.shipRequests, incoming.shipRequests, incoming.deletedRequests);

    var newVersion = cur.version + 1;
    var now = nowIso_();
    var trimmed = trimState_(incoming);
    writeState_(newVersion, now, String(user.name || body.updatedBy || ''), trimmed.state);

    var added = appendShipments_(body.newShipments || []);
    var addedRec = appendReceipts_(body.newReceipts || []);
    writeCurrent_(trimmed.state);
    writeRequests_(trimmed.state);
    /* 재고가 바뀐 저장 → 그날 마지막 재고를 일일스냅샷에 남긴다(날짜당 1행) */
    var snap = writeSnapshot_(trimmed.state, user.name, now);

    return {
      ok: true, version: newVersion, updatedAt: now, role: user.role,
      addedShipments: added, addedReceipts: addedRec, snapshotDate: snap ? snap.date : '',
      trimmed: trimmed.dropped
    };
  } finally {
    try { lock.releaseLock(); } catch (err3) {}
  }
}

/** 출고요청 목록 합치기: 같은 ID는 더 진행된 상태(승인/반려/취소)를 남긴다.
 *  deleted 목록에 있는 ID는 지운 것이므로 다시 살리지 않는다. */
function mergeShipRequests_(serverList, clientList, deleted) {
  var server = serverList || [], client = clientList || [];
  var gone = {};
  (deleted || []).forEach(function (id) { gone[String(id)] = 1; });
  var rank = { pending: 0, confirmed: 1, canceled: 2, rejected: 3, approved: 4 };
  var byId = {}, order = [];
  function put(r) {
    if (!r || !r.id) return;
    if (gone[String(r.id)]) return;
    var cur = byId[r.id];
    if (!cur) { byId[r.id] = r; order.push(r.id); return; }
    var a = rank[String(cur.status || 'pending')] || 0;
    var b = rank[String(r.status || 'pending')] || 0;
    if (b > a) byId[r.id] = r;
  }
  server.forEach(put);
  client.forEach(put);
  return order.map(function (k) { return byId[k]; });
}

/** 지운 요청 ID 목록 합치기 — 중복 없이 최대 KEEP_DELETED개만 남긴다. */
function mergeDeletedRequests_(a, b) {
  var out = [], set = {};
  function add(x) {
    var id = String(x == null ? '' : x).trim();
    if (!id || set[id]) return;
    set[id] = 1;
    out.push(id);
  }
  (a || []).forEach(add);
  (b || []).forEach(add);
  return out.slice(-KEEP_DELETED);
}

/* ===== 출고 요청 ===== */
function addRequest_(user, body) {
  if (!canPerm_(user, 'request')) {
    return { ok: false, code: 403, error: 'forbidden', message: '출고 요청 권한이 없습니다', role: user.role, perms: user.perms };
  }
  var r = body.request || {};
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) return { ok: false, error: 'busy', retry: true };
  try {
    var cur = readState_();
    var data = null;
    if (cur.json) { try { data = JSON.parse(cur.json); } catch (e) { data = null; } }
    if (!data || !data.slots) return { ok: false, error: '서버 재고가 아직 준비되지 않았습니다' };
    data.shipRequests = data.shipRequests || [];

    var id = nextRequestId_(data.shipRequests, data.deletedRequests);
    var req = {
      id: id, at: nowIso_(), by: String(user.name || ''), role: user.role || 'requester',
      slotId: String(r.slotId || ''), slotLabel: String(r.slotLabel || r.slotId || ''),
      item: String(r.item || ''), purpose: String(r.purpose || 'p3'), date: String(r.date || ''),
      boxes: Number(r.boxes) || 0, ea: Number(r.ea) || 0,
      eaPerBox: Number(r.eaPerBox) || 0, pieces: Number(r.pieces) || 0,
      dest: String(r.dest || ''), memo: String(r.memo || ''),
      status: 'pending', decidedAt: '', decidedBy: '', shipId: '', rejectReason: ''
    };
    if (!req.item && !req.slotId) return { ok: false, error: '품목이나 자리를 지정해 주세요' };
    if (!(req.pieces > 0)) return { ok: false, error: '요청 수량을 입력해 주세요' };

    data.shipRequests.unshift(req);
    var now = nowIso_();
    var trimmed = trimState_(data);
    writeState_(cur.version + 1, now, user.name, trimmed.state);
    writeRequests_(trimmed.state);

    return {
      ok: true, version: cur.version + 1, updatedAt: now, request: req,
      pending: countPending_(trimmed.state), state: trimmed.state
    };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function cancelRequest_(user, body) {
  var id = String(body.id || body.requestId || '');
  if (!id) return { ok: false, error: '요청 ID가 없습니다' };
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) return { ok: false, error: 'busy', retry: true };
  try {
    var cur = readState_();
    var data = null;
    if (cur.json) { try { data = JSON.parse(cur.json); } catch (e) { data = null; } }
    if (!data || !data.shipRequests) return { ok: false, error: '출고 요청이 없습니다' };
    var hit = null;
    for (var i = 0; i < data.shipRequests.length; i++) if (data.shipRequests[i].id === id) { hit = data.shipRequests[i]; break; }
    if (!hit) return { ok: false, error: '출고 요청을 찾을 수 없습니다' };
    if (hit.status !== 'pending') return { ok: false, error: '이미 처리된 요청입니다' };
    if (user.role !== 'admin' && hit.by !== user.name) return { ok: false, code: 403, error: 'forbidden', message: '본인 요청만 취소할 수 있습니다' };
    hit.status = 'canceled';
    hit.decidedAt = nowIso_();
    hit.decidedBy = user.name;
    var now = nowIso_();
    var trimmed = trimState_(data);
    writeState_(cur.version + 1, now, user.name, trimmed.state);
    writeRequests_(trimmed.state);
    return { ok: true, version: cur.version + 1, updatedAt: now, state: trimmed.state, pending: countPending_(trimmed.state) };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/** 관리자: 출고요청 기록 삭제 — state.shipRequests 와 '출고요청' 탭에서 함께 지운다.
 *  재고(state.slots)와 출고기록(출고기록 탭)은 건드리지 않는다 — 요청 기록만 정리한다.
 *  body: { id:'Q003' } 또는 { ids:['Q003','Q004'] } */
function deleteRequest_(user, body) {
  if (!user || user.role !== 'admin') {
    return { ok: false, code: 403, error: 'forbidden', message: '관리자만 출고요청 기록을 삭제할 수 있습니다' };
  }
  var ids = [];
  if (Object.prototype.toString.call(body.ids) === '[object Array]') {
    for (var n = 0; n < body.ids.length; n++) ids.push(String(body.ids[n] || '').trim());
  }
  var one = String(body.id || body.requestId || body.reqId || '').trim();
  if (one) ids.push(one);
  ids = ids.filter(function (x) { return !!x; });
  if (!ids.length) return { ok: false, error: '요청 ID가 없습니다' };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) return { ok: false, error: 'busy', retry: true };
  try {
    var cur = readState_();
    var data = null;
    if (cur.json) { try { data = JSON.parse(cur.json); } catch (e) { data = null; } }
    if (!data) return { ok: false, error: '서버 상태를 읽지 못했습니다' };

    var list = data.shipRequests || [];
    var gone = {}, removed = [];
    for (var i = 0; i < list.length; i++) {
      var r = list[i];
      if (!r || ids.indexOf(String(r.id)) < 0) continue;
      gone[String(r.id)] = 1;
      removed.push(String(r.id));
    }
    if (!removed.length) return { ok: false, error: '출고 요청을 찾을 수 없습니다' };

    data.shipRequests = list.filter(function (x) { return !x || !gone[String(x.id)]; });
    data.deletedRequests = mergeDeletedRequests_(data.deletedRequests, removed);
    var now = nowIso_();
    var trimmed = trimState_(data);
    writeState_(cur.version + 1, now, String(user.name || ''), trimmed.state);
    writeRequests_(trimmed.state);

    return {
      ok: true, version: cur.version + 1, updatedAt: now, deleted: removed,
      pending: countPending_(trimmed.state), state: trimmed.state
    };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function countPending_(state) {
  var n = 0, list = (state && state.shipRequests) || [];
  for (var i = 0; i < list.length; i++) if (list[i] && list[i].status === 'pending') n++;
  return n;
}

function nextRequestId_(list, deleted) {
  var max = 0;
  (list || []).forEach(function (r) {
    var m = /^Q(\d+)$/.exec(String((r && r.id) || ''));
    if (m) max = Math.max(max, Number(m[1]));
  });
  /* 지운 요청 ID는 다시 쓰지 않는다 — 새 요청이 지운 기록과 ID가 겹치면 안 된다 */
  (deleted || []).forEach(function (id) {
    var m = /^Q(\d+)$/.exec(String(id || ''));
    if (m) max = Math.max(max, Number(m[1]));
  });
  return 'Q' + String(max + 1).padStart(3, '0');
}

/* ===== 출고기록 ===== */
function appendShipments_(rows) {
  if (!rows || !rows.length) return 0;
  var sh = ensureSheet_(OUT_SHEET, OUT_HEADERS);
  var last = sh.getLastRow();
  var ids = {};
  if (last > 1) {
    var col = sh.getRange(2, 1, last - 1, 1).getValues();
    for (var i = 0; i < col.length; i++) ids[String(col[i][0])] = 1;
  }
  var fresh = [];
  for (var j = 0; j < rows.length; j++) {
    var r = rows[j];
    var id = String(r && r[0] != null ? r[0] : '');
    if (!id || ids[id]) continue;
    ids[id] = 1;
    var line = [];
    for (var k = 0; k < OUT_HEADERS.length; k++) line.push(r[k] == null ? '' : r[k]);
    fresh.push(line);
  }
  if (!fresh.length) return 0;
  growRows_(sh, fresh.length);
  sh.getRange(sh.getLastRow() + 1, 1, fresh.length, OUT_HEADERS.length).setValues(fresh);
  return fresh.length;
}

/* ===== 생산기록 ===== */
function appendReceipts_(rows) {
  if (!rows || !rows.length) return 0;
  var sh = ensureSheet_(PROD_SHEET, PROD_HEADERS);
  var last = sh.getLastRow();
  var at = {}, memoOf = {};
  if (last > 1) {
    var col = sh.getRange(2, 1, last - 1, 1).getValues();
    var memos = sh.getRange(2, PROD_HEADERS.length, last - 1, 1).getValues();
    for (var i = 0; i < col.length; i++) {
      var key = String(col[i][0]);
      if (!key) continue;
      at[key] = i + 2;
      memoOf[key] = String(memos[i][0] || '');
    }
  }
  var fresh = [];
  var seen = {};
  for (var j = 0; j < rows.length; j++) {
    var r = rows[j];
    var id = String(r && r[0] != null ? r[0] : '');
    if (!id) continue;
    if (at[id]) {
      /* 이미 있는 기록: 나중에 '되돌림'이 생겼으면 메모만 갱신한다(기록ID 중복은 추가하지 않음) */
      var memo = String(r[9] == null ? '' : r[9]);
      if (/되돌림/.test(memo) && !/되돌림/.test(memoOf[id] || '')) {
        sh.getRange(at[id], PROD_HEADERS.length).setValue(memo);
        memoOf[id] = memo;
      }
      continue;
    }
    if (seen[id]) continue;   /* 같은 배치 안의 중복 행 */
    seen[id] = 1;
    var line = [];
    for (var k = 0; k < PROD_HEADERS.length; k++) line.push(r[k] == null ? '' : r[k]);
    fresh.push(line);
  }
  if (!fresh.length) return 0;
  growRows_(sh, fresh.length);
  sh.getRange(sh.getLastRow() + 1, 1, fresh.length, PROD_HEADERS.length).setValues(fresh);
  return fresh.length;
}

/* ===== 일일스냅샷 (그날 마지막 재고) ===== */
/** 스냅샷에 담을 상태 — shipments/receipts 배열은 빼서 50,000자 제한에 여유를 둔다. */
function snapshotState_(s) {
  var copy = {};
  var keys = ['version', 'createdAt', 'updatedAt', 'sheet', 'source', 'layout', 'slots', 'side', 'customItems', 'seq'];
  for (var i = 0; i < keys.length; i++) {
    if (s && s[keys[i]] !== undefined) copy[keys[i]] = s[keys[i]];
  }
  return JSON.parse(JSON.stringify(copy));
}

/** 재고 상태 → 품목·용도별 합계(자리 수 포함) */
function stateTotals_(state) {
  var map = {}, order = [], total = 0;
  var slots = (state && state.slots) || {};
  var ids = Object.keys(slots);
  for (var i = 0; i < ids.length; i++) {
    var slot = slots[ids[i]];
    if (!slot) continue;
    var lots = slot.lots || [];
    for (var j = 0; j < lots.length; j++) {
      var lot = lots[j] || {};
      if (lot.ice) continue;
      var purpose = purposeKey_(lot.purpose);
      var p = PURPOSES[purpose] || PURPOSES.p3;
      var eaPerBox = Number(lot.eaPerBox) > 0 ? Number(lot.eaPerBox) : (p.eaPerBox || 100);
      var pieces = Math.max(0, Number(lot.boxes) || 0) * eaPerBox + Math.max(0, Number(lot.ea) || 0);
      if (!pieces) continue;
      var k = String(lot.item || '') + '|' + purpose;
      if (!map[k]) {
        map[k] = { item: String(lot.item || ''), purpose: purpose, label: p.label, eaPerBox: eaPerBox, pieces: 0, slots: {} };
        order.push(k);
      }
      map[k].pieces += pieces;
      map[k].slots[slot.id] = 1;
      total += pieces;
    }
  }
  var rows = order.map(function (k) {
    var e = map[k];
    return {
      item: e.item, purpose: e.purpose, label: e.label, eaPerBox: e.eaPerBox, pieces: e.pieces,
      boxes: Math.floor(e.pieces / e.eaPerBox), ea: e.pieces % e.eaPerBox,
      slotCount: Object.keys(e.slots).length
    };
  });
  rows.sort(function (a, b) {
    if (a.item === b.item) return (a.purpose === 'ecom' ? 1 : 0) - (b.purpose === 'ecom' ? 1 : 0);
    return a.item < b.item ? -1 : (a.item > b.item ? 1 : 0);
  });
  var text = rows.map(function (r) { return r.item + ' ' + r.label + ' ' + fmtBoxEa_(r.pieces, r.eaPerBox); }).join(' · ');
  return { total: total, rows: rows, text: text.length > 900 ? text.slice(0, 897) + '…' : text };
}

/** 오늘 날짜 행을 만들거나 덮어쓴다(그날 마지막 재고). */
function writeSnapshot_(stateObj, by, at) {
  if (!stateObj || !stateObj.slots) return null;
  var sh = ensureSheet_(SNAP_SHEET, SNAP_HEADERS);
  var stamp = normalizeIso_(at) || nowIso_();
  var date = dateKey_(stamp);
  if (!date) return null;
  var t = stateTotals_(stateObj);
  var body = snapshotState_(stateObj);
  var payload = JSON.stringify(body);
  if (payload.length > MAX_SNAPSHOT_CHARS) {
    /* 그래도 넘치면 배치도(layout)를 빼고 저장한다 — 자리 현황·품목 합계는 그대로 */
    delete body.layout;
    payload = JSON.stringify(body);
  }
  if (payload.length > MAX_SNAPSHOT_CHARS) return null;
  var row = [date, stamp, String(by || ''), t.total, t.text, payload];
  var last = sh.getLastRow();
  var hit = 0;
  if (last > 1) {
    var keys = sh.getRange(2, 1, last - 1, 1).getValues();
    for (var i = 0; i < keys.length; i++) {
      if (dateKey_(keys[i][0]) === date) { hit = i + 2; break; }
    }
  }
  try { sh.getRange(2, 1).setNumberFormat('@'); } catch (e) {}   /* 날짜 열은 글자로 고정 */
  if (hit) sh.getRange(hit, 1, 1, SNAP_HEADERS.length).setValues([row]);
  else {
    growRows_(sh, 1);
    sh.getRange(sh.getLastRow() + 1, 1, 1, SNAP_HEADERS.length).setValues([row]);
  }
  return { date: date, at: stamp, by: String(by || ''), total: t.total, chars: payload.length, updated: !!hit };
}

/* ===== 날짜별 히스토리 조회 ===== */
function readSheetRows_(name, headers) {
  var sh = ensureSheet_(name, headers);
  var last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, headers.length).getValues();
}

function productionList_(date) {
  var rows = readSheetRows_(PROD_SHEET, PROD_HEADERS);
  var out = [];
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    var at = normalizeIso_(r[1]);
    if (!at || at === '') continue;
    if (date && dateKey_(at) !== date) continue;
    var purpose = purposeKey_(r[5]);
    var eaPerBox = (PURPOSES[purpose] || PURPOSES.p3).eaPerBox || 100;
    var boxes = Number(r[7]) || 0, ea = Number(r[8]) || 0;
    out.push({
      id: String(r[0] || ''), at: at, by: String(r[2] || ''), slot: String(r[3] || ''),
      item: String(r[4] || ''), purpose: purpose, purposeLabel: (PURPOSES[purpose] || PURPOSES.p3).label,
      date: dateKey_(r[6]), boxes: boxes, ea: ea, eaPerBox: eaPerBox,
      pieces: boxes * eaPerBox + ea, memo: String(r[9] || '')
    });
  }
  return out;
}

function shipmentList_(date) {
  var rows = readSheetRows_(OUT_SHEET, OUT_HEADERS);
  var out = [];
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    var at = normalizeIso_(r[1]);
    if (!at || at === '') continue;
    if (date && dateKey_(at) !== date) continue;
    var purpose = purposeKey_(r[5]);
    var eaPerBox = (PURPOSES[purpose] || PURPOSES.p3).eaPerBox || 100;
    var boxes = Number(r[7]) || 0, ea = Number(r[8]) || 0;
    var id = String(r[0] || '');
    out.push({
      id: id, at: at, by: String(r[2] || ''), slot: String(r[3] || ''),
      item: String(r[4] || ''), purpose: purpose, purposeLabel: (PURPOSES[purpose] || PURPOSES.p3).label,
      date: dateKey_(r[6]), boxes: boxes, ea: ea, eaPerBox: eaPerBox,
      pieces: boxes * eaPerBox + ea, memo: String(r[9] || ''), canceled: /-C$/.test(id)
    });
  }
  return out;
}

function snapshotList_(date) {
  var rows = readSheetRows_(SNAP_SHEET, SNAP_HEADERS);
  var out = [];
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    var d = dateKey_(r[0]);
    if (!d) continue;
    if (date && d !== date) continue;
    out.push({
      date: d, at: normalizeIso_(r[1]), by: String(r[2] || ''), total: Number(r[3]) || 0,
      summary: String(r[4] || ''), state: String(r[5] || '')
    });
  }
  return out;
}

/** 일일스냅샷·생산기록·출고기록에 있는 날짜를 최신순으로 */
function historyDates_() {
  var set = {}, list = [];
  function put(v) {
    var d = dateKey_(v);
    if (!d || d.length !== 10) return;
    if (!set[d]) { set[d] = 1; list.push(d); }
  }
  snapshotList_().forEach(function (s) { put(s.date); });
  productionList_().forEach(function (r) { put(r.at); });
  shipmentList_().forEach(function (r) { put(r.at); });
  list.sort(function (a, b) { return a < b ? 1 : (a > b ? -1 : 0); });
  return { ok: true, dates: list };
}

/** 그날의 생산기록·출고기록·마감 스냅샷 */
function historyFor_(date) {
  var d = dateKey_(date);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(d)) {
    return { ok: false, error: '날짜는 YYYY-MM-DD 형식으로 지정해 주세요' };
  }
  var prod = productionList_(d);
  var ship = shipmentList_(d);
  var snaps = snapshotList_(d);
  var snap = snaps.length ? snaps[snaps.length - 1] : null;
  return {
    ok: true, date: d,
    production: prod,
    shipments: ship,
    snapshot: snap ? {
      date: snap.date, at: snap.at, by: snap.by, total: snap.total,
      summary: snap.summary, state: snap.state
    } : null
  };
}

/* ===== 현재현황 ===== */
function writeCurrent_(state) {
  var sh = ensureSheet_(NOW_SHEET, NOW_HEADERS);
  var rows = currentRows_(state);
  var last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, NOW_HEADERS.length).clearContent();
  if (!rows.length) return;
  growRows_(sh, rows.length);
  sh.getRange(2, 1, rows.length, NOW_HEADERS.length).setValues(rows);
}

function currentRows_(state) {
  var out = [];
  var slots = (state && state.slots) || {};
  var ids = Object.keys(slots);
  for (var i = 0; i < ids.length; i++) {
    var slot = slots[ids[i]];
    if (!slot) continue;
    var isShelf = slot.zone === 'shelf';
    var lots = slot.lots || [];
    for (var j = 0; j < lots.length; j++) {
      var lot = lots[j] || {};
      var purpose = lot.ice ? 'ice' : (lot.purpose || 'p3');
      var p = PURPOSES[purpose] || PURPOSES.p3;
      var eaPerBox = Number(lot.eaPerBox) > 0 ? Number(lot.eaPerBox) : p.eaPerBox;
      var total = 0, boxes = '', ea = '';
      if (!lot.ice) {
        total = Math.max(0, Number(lot.boxes) || 0) * (eaPerBox || 100) + Math.max(0, Number(lot.ea) || 0);
        boxes = eaPerBox ? Math.floor(total / eaPerBox) : '';
        ea = eaPerBox ? total % eaPerBox : '';
      }
      out.push([
        isShelf ? String(slot.name || slot.id || '') : String(slot.id || ''),
        isShelf ? '선반' : String(slot.line || ''),
        String(lot.item || ''),
        p.label,
        lot.ice ? '' : String(lot.date || ''),
        boxes,
        ea,
        lot.ice ? '' : total
      ]);
    }
    if (!lots.length) {
      out.push([isShelf ? String(slot.name || slot.id || '') : String(slot.id || ''),
        isShelf ? '선반' : String(slot.line || ''), '', '빈 자리', '', '', '', '']);
    }
  }
  return out;
}

/* ===== 출고요청 탭 ===== */
function writeRequests_(state) {
  var sh = ensureSheet_(REQ_SHEET, REQ_HEADERS);
  var list = (state && state.shipRequests) || [];
  var rows = list.map(function (r) {
    return [
      String(r.id || ''), String(r.at || '').replace('T', ' '), String(r.by || ''),
      String(r.status || ''), String(r.slotId || r.slotLabel || ''), String(r.item || ''),
      (PURPOSES[r.purpose] || {}).label || String(r.purpose || ''), String(r.date || ''),
      Number(r.boxes) || 0, Number(r.ea) || 0, Number(r.pieces) || 0,
      [String(r.dest || ''), String(r.memo || '')].filter(function (x) { return !!x; }).join(' · '),
      String(r.decidedAt || '').replace('T', ' '), String(r.decidedBy || '')
    ];
  });
  var last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, REQ_HEADERS.length).clearContent();
  if (!rows.length) return;
  growRows_(sh, rows.length);
  sh.getRange(2, 1, rows.length, REQ_HEADERS.length).setValues(rows);
}

function fmtBoxEa_(pieces, eaPerBox) {
  var e = Number(eaPerBox) || 100;
  var p = Math.max(0, Math.round(Number(pieces) || 0));
  var b = Math.floor(p / e), r = p % e;
  return b && r ? b + '박스 ' + r + 'ea' : (b ? b + '박스' : r + 'ea');
}

function growRows_(sh, need) {
  var max = sh.getMaxRows();
  var last = sh.getLastRow();
  if (last + need > max) sh.insertRowsAfter(max, last + need - max + 20);
}
