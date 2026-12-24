/**
 * 월곡제 피크닉 좌석 예매 — 백엔드 (Google Apps Script + Google 스프레드시트)
 * =====================================================================
 * 월곡중학교 축제 「월곡제」 피크닉 좌석(60좌석 · 200명)을 학생들이
 * 학번 + 고유코드로 예매하는 작은 서버입니다. 서버 컴퓨터도, 유료 계정도 필요 없습니다.
 *
 * ■ 시트 (이 스크립트가 붙은 스프레드시트에 자동으로 만들어집니다)
 *   codes    : studentId | grade | cls | num | code | updatedAt | note
 *   bookings : bookingId | seatId | cap | leaderId | membersJson | consentsJson | status | createdAt | updatedAt | expiresAt
 *              (헤더는 그대로 유지. expiresAt 칸은 비워 둔다 — 홀드 시간 없음. 확정 시각은 confirmed 일 때 updatedAt)
 *   config   : key | value      (isOpen, openAt, closeAt, notice, blockedSeats — 예전 holdMinutes 행은 무시)
 *   admins   : adminId | password | role | label | active | updatedAt
 *
 * ■ 준비 순서 (처음 한 번)
 *   1) 구글 스프레드시트를 새로 만들고 → [확장 프로그램] → [Apps Script]
 *   2) 이 파일 내용 전체를 Code.gs 에 붙여넣고 저장(Ctrl+S)
 *   3) 함수 목록에서 setupSheets 를 골라 [실행] → 권한 검토·허용
 *   4) 시트로 돌아가 admins 시트에 「월곡제_관리자_계정_난수표.csv」 내용을 붙여넣기
 *        (또는 이 스크립트에 importAdminsFromDrive 를 추가해 실행)
 *   5) [배포] → [새 배포] → 유형 '웹 앱'
 *        · 다음 사용자로 실행 : 나
 *        · 액세스 권한       : 모든 사용자      ← 학생들이 학교 밖에서도 열 수 있게
 *   6) 나오는 웹 앱 주소(…/exec)를 예매 화면(index.html)의
 *        [선생님] → [운영 설정] → Apps Script 연결 에 붙여넣고 [연결 저장]
 *
 * ■ 꼭 기억하세요
 *   · 예매는 처음에 **닫힘(isOpen=false)** 상태입니다. 관리자가 [예매 오픈하기]를 눌러야 열립니다.
 *   · **대기(홀드) 시간은 없습니다.** [신청하기]는 좌석을 잠그지 않으므로 같은 좌석에 여러 팀이 동시에 도전합니다.
 *     · 초대받은 친구 **전원이 동의(accept)를 누른 순간** LockService 잠금 안에서 즉시 **확정**됩니다(동의 완료 선착순).
 *     · 이미 다른 팀이 확정한 좌석이면 그 팀은 확정되지 않고 **lost** 로 저장되며, 마지막에 동의를 누른 학생에게
 *       SEAT_TAKEN 안내("다른 팀이 먼저 확정했어요. 다른 좌석에 다시 신청해 주세요.")를 돌려줍니다.
 *     · 한 학생은 동의(accept)한 멤버(신청자 포함)로서 pending·confirmed 팀을 최대 1개만 가질 수 있습니다.
 *       아직 동의하지 않은 초대(pending)는 아무것도 잠그지 않습니다.
 *     · 취소는 신청자(팀을 만든 사람)만, pending 상태일 때만 할 수 있습니다. 동의한 팀원은 동의를 되돌릴 수 없고,
 *       초대받은 팀원이 거절하면 팀 신청 전체가 cancelled 됩니다. 확정된 팀은 관리자만 취소할 수 있습니다.
 *     · 팀이 cancelled 또는 lost 가 되면 그 팀에서 동의했던 학생들은 자유로워져 다른 팀에 다시 신청·동의할 수 있습니다.
 *     · status 값: 'pending' | 'confirmed' | 'cancelled' | 'lost' (예전 'expired' 는 종료 상태로 취급)
 *   · 관리자 계정(아이디·비밀번호)은 난수표로 발급됩니다. 이 파일에는 관리자 암호를 적지 않습니다.
 *   · admins 시트와 학생 고유코드는 선생님 계정의 비공개 시트에만 있습니다.
 *     공개 저장소(GitHub)나 웹에 올리지 마세요.
 *   · 학생 이름·연락처 등 개인정보는 어디에도 저장하지 않습니다. (학번 4자리만 사용)
 *
 * ■ 요청/응답
 *   POST <exec>  Content-Type: text/plain   본문: {"action":"…", …}
 *   GET  <exec>?action=status  또는  ?ping=1  (읽기 전용 확인용)
 *   모든 응답: JSON  { ok:true, … }  또는  { ok:false, code:"…", message:"…" }
 */

/* ── 설정 상수 ─────────────────────────────────────────────── */

var SHEET_CODES = 'codes';
var SHEET_BOOKINGS = 'bookings';
var SHEET_CONFIG = 'config';
var SHEET_ADMINS = 'admins';

var SPREADSHEET_TITLE = '월곡제 좌석 예매';
var LOCK_WAIT_MS = 30000;            /* 동시 신청이 몰릴 때 기다리는 최대 시간 */
var MAX_BODY_BYTES = 300 * 1024;     /* 한 요청 최대 크기 */
var ADMIN_TOKEN_TTL_MS = 12 * 3600 * 1000;  /* 관리자 로그인 유지 시간(12시간) */

var CODE_CHARS = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';  /* 혼동 문자 0, O, 1, I 제외 */
var CODE_LENGTH = 6;

var CODES_HEADERS = ['studentId', 'grade', 'cls', 'num', 'code', 'updatedAt', 'note'];
var BOOKINGS_HEADERS = ['bookingId', 'seatId', 'cap', 'leaderId', 'membersJson', 'consentsJson', 'status', 'createdAt', 'updatedAt', 'expiresAt'];
var CONFIG_HEADERS = ['key', 'value'];
var ADMINS_HEADERS = ['adminId', 'password', 'role', 'label', 'active', 'updatedAt'];

var CONFIG_DEFAULTS = {
  isOpen: 'false',        /* ★ 기본은 닫힘 — 관리자가 [예매 오픈하기]를 눌러야 열립니다 */
  openAt: '',             /* 선택: 이 시각 전에는 열리지 않음 (ISO 8601) */
  closeAt: '',            /* 선택: 이 시각 이후에는 자동 닫힘 (ISO 8601) */
  notice: '',             /* 선택: 학생 화면 안내 문구 */
  blockedSeats: ''        /* 관리자가 강제 마감한 좌석 (쉼표 구분, 예: "A03,C05") */
};
/* 좌석 홀드(예약대기) 시간은 없어졌습니다. config 시트에 남아 있는 holdMinutes 행은 읽기만 하고 무시합니다. */

/* 역할 등급: staff(조회·코드 재발급) < admin(운영 전반) < master(총괄: 관리자 계정까지) */
var ROLE_LEVEL = { staff: 1, admin: 2, master: 3 };

/* 좌석 배치: 5개 열(A~E) × 각 열 12좌석 = 60좌석, 각 열 40명 = 총 200명
 * 각 열 좌→우 8칸:
 *  1: 01-1(상) / 01-2(하)  2인    2: 02-1(상) / 02-2(하)  3인
 *  3: 03  6인(큰 칸)        4: 04  4인      5: 05  4인      6: 06  6인
 *  7: 07-1(상) / 07-2(하)  3인    8: 08-1(상) / 08-2(하)  2인
 */
var COLUMN_LETTERS = ['A', 'B', 'C', 'D', 'E'];

function buildSeatDefs_() {
  var out = [];
  COLUMN_LETTERS.forEach(function (c) {
    out.push({ id: c + '01-1', cap: 2 }, { id: c + '01-2', cap: 2 });
    out.push({ id: c + '02-1', cap: 3 }, { id: c + '02-2', cap: 3 });
    out.push({ id: c + '03', cap: 6 });
    out.push({ id: c + '04', cap: 4 });
    out.push({ id: c + '05', cap: 4 });
    out.push({ id: c + '06', cap: 6 });
    out.push({ id: c + '07-1', cap: 3 }, { id: c + '07-2', cap: 3 });
    out.push({ id: c + '08-1', cap: 2 }, { id: c + '08-2', cap: 2 });
  });
  return out;
}

/* 1~6반 + 1~6반 + 1~7반 = 19개 반 × 28명 = 532명 */
function buildClassList_() {
  var out = [];
  for (var g = 1; g <= 3; g++) {
    var last = g === 3 ? 7 : 6;
    for (var c = 1; c <= last; c++) out.push({ grade: g, cls: c });
  }
  return out;
}
function buildExpectedIds_() {
  var out = [];
  buildClassList_().forEach(function (gc) {
    for (var n = 1; n <= 28; n++) {
      out.push(String(gc.grade) + String(gc.cls) + (n < 10 ? '0' + n : String(n)));
    }
  });
  return out;
}
function studentInfo_(id) {
  return { studentId: id, grade: Number(id.charAt(0)), cls: Number(id.charAt(1)), num: Number(id.slice(2)) };
}

var SEAT_DEFS = buildSeatDefs_();
var SEAT_MAP = {};
SEAT_DEFS.forEach(function (s) { SEAT_MAP[s.id] = s; });
var CLASS_LIST = buildClassList_();
var EXPECTED_IDS = buildExpectedIds_();
var EXPECTED_SET = {};
EXPECTED_IDS.forEach(function (id) { EXPECTED_SET[id] = true; });

/* ── 진입점 ───────────────────────────────────────────────── */

function doGet(e) {
  try {
    var p = (e && e.parameter) || {};
    var action = String(p.action || (p.ping ? 'ping' : 'status')).toLowerCase();
    if (action === 'ping') return out_({ ok: true, service: 'wolgok-festival-ticket', now: nowIso_() });
    if (action === 'status') return out_(apiStatus_());
    return out_({ ok: true, service: 'wolgok-festival-ticket', message: '이 주소는 예매 화면(index.html)이 사용하는 백엔드입니다. ?action=status 로 상태를 볼 수 있습니다.' });
  } catch (err) {
    return out_({ ok: false, code: 'SERVER_ERROR', message: String(err && err.message ? err.message : err) });
  }
}

function doPost(e) {
  try {
    var body = (e && e.postData && e.postData.contents) || '';
    if (!body) return out_(err_('EMPTY', '요청 내용이 비어 있습니다.'));
    if (body.length > MAX_BODY_BYTES) return out_(err_('TOO_LARGE', '요청이 너무 큽니다.'));
    var p;
    try { p = JSON.parse(body); } catch (err) { return out_(err_('BAD_JSON', '요청 형식이 올바르지 않습니다.')); }
    if (!p || typeof p !== 'object') return out_(err_('BAD_JSON', '요청 형식이 올바르지 않습니다.'));
    return out_(dispatch_(p));
  } catch (err) {
    return out_({ ok: false, code: 'SERVER_ERROR', message: '서버 오류: ' + String(err && err.message ? err.message : err) });
  }
}

function dispatch_(p) {
  var action = String(p.action || '').trim();
  switch (action) {
    /* 학생 — status 는 읽기 전용(잠금 없음), 상태를 바꾸는 요청은 모두 잠금 안에서 처리 */
    case 'status': return apiStatus_();
    case 'login': return withLock_(function () { return apiLogin_(p); });
    case 'apply': return withLock_(function () { return apiApply_(p); });
    case 'respond': return withLock_(function () { return apiRespond_(p); });
    case 'cancel': return withLock_(function () { return apiCancel_(p); });
    /* 관리자 */
    case 'admin_login': return apiAdminLogin_(p);
    case 'admin_logout': return apiAdminLogout_(p);
    case 'admin_dashboard': return withLock_(function () { return apiAdminDashboard_(p); });
    case 'admin_generate_codes': return withLock_(function () { return apiAdminGenerateCodes_(p); });
    case 'admin_reissue_code': return withLock_(function () { return apiAdminReissueCode_(p); });
    case 'admin_import_codes': return withLock_(function () { return apiAdminImportCodes_(p); });
    case 'admin_update_config': return withLock_(function () { return apiAdminUpdateConfig_(p); });
    case 'admin_cancel_booking': return withLock_(function () { return apiAdminCancelBooking_(p); });
    case 'admin_reset_seat': return withLock_(function () { return apiAdminResetSeat_(p); });
    case 'admin_block_seat': return withLock_(function () { return apiAdminBlockSeat_(p); });
    case 'admin_change_password': return withLock_(function () { return apiAdminChangePassword_(p); });
    case 'admin_create_admin': return withLock_(function () { return apiAdminCreateAdmin_(p); });
    case 'admin_reset_password': return withLock_(function () { return apiAdminResetPassword_(p); });
    case 'admin_set_active': return withLock_(function () { return apiAdminSetActive_(p); });
    default: return err_('NO_ACTION', '알 수 없는 요청입니다: ' + action);
  }
}

/* ── 공통 도우미 ──────────────────────────────────────────── */

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function err_(code, message, extra) {
  var o = { ok: false, code: code, message: message };
  if (extra) for (var k in extra) if (Object.prototype.hasOwnProperty.call(extra, k)) o[k] = extra[k];
  return o;
}
function nowIso_() { return new Date().toISOString(); }
function parseDate_(v) {
  if (!v) return null;
  if (Object.prototype.toString.call(v) === '[object Date]') return isNaN(v.getTime()) ? null : v;
  var s = String(v).trim();
  if (!s) return null;
  var d = new Date(s);
  return isNaN(d.getTime()) ? null : d;
}
function dateStr_(v) {
  if (v === null || v === undefined || v === '') return '';
  if (Object.prototype.toString.call(v) === '[object Date]') { try { return v.toISOString(); } catch (e) { return ''; } }
  return String(v);
}
function ts_(iso) {
  if (iso === null || iso === undefined || iso === '') return 0;
  if (typeof iso === 'number') return iso;
  var s = String(iso).trim();
  if (/^\d+$/.test(s)) return Number(s);   /* epoch ms 로 저장된 경우도 받아 준다 */
  var t = Date.parse(s); return isNaN(t) ? 0 : t;
}
function toInt_(v) { var n = Number(v); return isNaN(n) ? 0 : n; }
function parseJson_(txt, fallback) {
  if (txt && typeof txt === 'object') return txt;
  try { var o = JSON.parse(String(txt)); return o === null || o === undefined ? fallback : o; } catch (e) { return fallback; }
}
function withLock_(fn) {
  var lock = LockService.getScriptLock();
  try { lock.waitLock(LOCK_WAIT_MS); }
  catch (e) { return err_('BUSY', '지금 신청이 몰려 잠시 기다려야 합니다. 잠시 후 다시 눌러 주세요.'); }
  try { return fn(); } finally { try { lock.releaseLock(); } catch (e2) {} }
}
function roundRobinCode_(used) {
  for (var tries = 0; tries < 100000; tries++) {
    var s = '';
    for (var i = 0; i < CODE_LENGTH; i++) s += CODE_CHARS.charAt(Math.floor(Math.random() * CODE_CHARS.length));
    if (!used[s]) { used[s] = true; return s; }
  }
  throw new Error('고유코드를 만들지 못했습니다.');
}

/* ── 스프레드시트 접근 ─────────────────────────────────────── */

function getSS_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss) return ss;
  try {
    var id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
    if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  } catch (e2) {}
  return null;
}
function ensureSS_() {
  var ss = getSS_();
  if (ss) return ss;
  ss = SpreadsheetApp.create(SPREADSHEET_TITLE);
  try { PropertiesService.getScriptProperties().setProperty('SPREADSHEET_ID', ss.getId()); } catch (e) {}
  return ss;
}
function headersFor_(name) {
  if (name === SHEET_CODES) return CODES_HEADERS;
  if (name === SHEET_BOOKINGS) return BOOKINGS_HEADERS;
  if (name === SHEET_ADMINS) return ADMINS_HEADERS;
  return CONFIG_HEADERS;
}
function sh_(name) {
  var ss = ensureSS_();
  var sh = ss.getSheetByName(name);
  if (sh) return sh;
  sh = ss.insertSheet(name);
  var h = headersFor_(name);
  sh.getRange(1, 1, 1, h.length).setValues([h]);
  return sh;
}
function ensureSheet_(name) {
  var ss = ensureSS_();
  var sh = ss.getSheetByName(name);
  var h = headersFor_(name);
  if (!sh) { sh = ss.insertSheet(name); sh.getRange(1, 1, 1, h.length).setValues([h]); return sh; }
  if (typeof sh.getLastRow === 'function' && sh.getLastRow() < 1) sh.getRange(1, 1, 1, h.length).setValues([h]);
  return sh;
}

/* ── 시트 읽기/쓰기 ────────────────────────────────────────── */

function loadCodes_() {
  var sh = sh_(SHEET_CODES);
  var vals = sh.getDataRange().getValues();
  var map = {}, list = [];
  for (var i = 1; i < vals.length; i++) {
    var r = vals[i];
    var id = String(r[0] === null || r[0] === undefined ? '' : r[0]).trim();
    if (!id) continue;
    var c = {
      studentId: id,
      grade: toInt_(r[1]),
      cls: toInt_(r[2]),
      num: toInt_(r[3]),
      code: String(r[4] === null || r[4] === undefined ? '' : r[4]).trim().toUpperCase(),
      updatedAt: dateStr_(r[5]),
      note: String(r[6] === null || r[6] === undefined ? '' : r[6]),
      row: i + 1
    };
    map[id] = c;
    list.push(c);
  }
  return { map: map, list: list };
}
function writeCodes_(rows) {
  var sh = sh_(SHEET_CODES);
  sh.clear();
  sh.getRange(1, 1, rows.length, CODES_HEADERS.length).setValues(rows);
}
function codeRowsFromMap_(map, overrideId, overrideCode, overrideAt, overrideNote) {
  var rows = [CODES_HEADERS.slice()];
  EXPECTED_IDS.forEach(function (id) {
    var info = studentInfo_(id);
    var c = map[id];
    if (id === overrideId) {
      rows.push([id, info.grade, info.cls, info.num, overrideCode, overrideAt, overrideNote]);
    } else if (c) {
      rows.push([id, info.grade, info.cls, info.num, c.code, c.updatedAt, c.note]);
    } else {
      rows.push([id, info.grade, info.cls, info.num, '', '', '']);
    }
  });
  return rows;
}
// (grade/cls/num 은 항상 학번에서 다시 계산해 시트 값이 비어 있어도 어긋나지 않게 한다)

function readBookings_() {
  var sh = sh_(SHEET_BOOKINGS);
  var vals = sh.getDataRange().getValues();
  var out = [];
  for (var i = 1; i < vals.length; i++) {
    var r = vals[i];
    var id = String(r[0] === null || r[0] === undefined ? '' : r[0]).trim();
    if (!id) continue;
    var members = parseJson_(r[4], []);
    var consents = parseJson_(r[5], {});
    if (Object.prototype.toString.call(members) !== '[object Array]') members = [];
    if (!consents || typeof consents !== 'object') consents = {};
    var m2 = [];
    for (var k = 0; k < members.length; k++) m2.push(String(members[k]));
    out.push({
      row: i + 1,
      bookingId: id,
      seatId: String(r[1] === null || r[1] === undefined ? '' : r[1]).trim().toUpperCase(),
      cap: toInt_(r[2]),
      leaderId: String(r[3] === null || r[3] === undefined ? '' : r[3]).trim(),
      members: m2,
      consents: consents,
      status: String(r[6] === null || r[6] === undefined ? '' : r[6]).trim(),
      createdAt: dateStr_(r[7]),
      updatedAt: dateStr_(r[8]),
      expiresAt: dateStr_(r[9])
    });
  }
  return out;
}
function bookingRow_(b) {
  return [b.bookingId, b.seatId, b.cap, b.leaderId, JSON.stringify(b.members), JSON.stringify(b.consents), b.status, b.createdAt, b.updatedAt, b.expiresAt || ''];
}
function appendBooking_(b) {
  var sh = sh_(SHEET_BOOKINGS);
  sh.appendRow(bookingRow_(b));
}
function saveBooking_(b) {
  var sh = sh_(SHEET_BOOKINGS);
  if (!b.row) { appendBooking_(b); return; }
  sh.getRange(b.row, 1, 1, BOOKINGS_HEADERS.length).setValues([bookingRow_(b)]);
}
function newBookingId_() {
  var d = new Date(Date.now() + 9 * 3600 * 1000);
  function p2(n) { return (n < 10 ? '0' : '') + n; }
  var stamp = p2(d.getUTCMonth() + 1) + p2(d.getUTCDate()) + '-' + p2(d.getUTCHours()) + p2(d.getUTCMinutes()) + p2(d.getUTCSeconds());
  var rnd = '';
  for (var i = 0; i < 3; i++) rnd += CODE_CHARS.charAt(Math.floor(Math.random() * CODE_CHARS.length));
  return 'B' + stamp + '-' + rnd;
}

function loadConfig_() {
  var sh = sh_(SHEET_CONFIG);
  var vals = sh.getDataRange().getValues();
  var cfg = {};
  for (var k in CONFIG_DEFAULTS) cfg[k] = CONFIG_DEFAULTS[k];
  for (var i = 1; i < vals.length; i++) {
    var key = String(vals[i][0] === null || vals[i][0] === undefined ? '' : vals[i][0]).trim();
    if (!key) continue;
    var v = vals[i][1];
    cfg[key] = (v === null || v === undefined) ? '' : String(v);
  }
  return cfg;
}
function saveConfig_(cfg) {
  var sh = sh_(SHEET_CONFIG);
  var rows = [CONFIG_HEADERS.slice()];
  Object.keys(cfg).forEach(function (k) { rows.push([k, cfg[k]]); });
  sh.clear();
  sh.getRange(1, 1, rows.length, CONFIG_HEADERS.length).setValues(rows);
}
function blockedSet_(cfg) {
  var set = {};
  String(cfg.blockedSeats || '').split(',').forEach(function (s) {
    var id = s.trim().toUpperCase();
    if (SEAT_MAP[id]) set[id] = true;
  });
  return set;
}
function publicConfig_(cfg) {
  return {
    isOpen: String(cfg.isOpen).toLowerCase() === 'true',
    openAt: cfg.openAt || '',
    closeAt: cfg.closeAt || '',
    notice: cfg.notice || '',
    blockedSeats: Object.keys(blockedSet_(cfg)).sort()
  };
}
/* 활성 팀(pending | confirmed)에서 동의(accept)한 멤버만 '붙잡힌 학생'이다.
 * 초대만 받고 아직 동의하지 않은 멤버(pending)는 아무것도 잠그지 않는다. */
function acceptedBusy_(bookings) {
  var busy = {};
  for (var i = 0; i < bookings.length; i++) {
    var b = bookings[i];
    if (b.status !== 'pending' && b.status !== 'confirmed') continue;
    for (var j = 0; j < b.members.length; j++) {
      var id = b.members[j];
      if (b.consents[id] !== 'accept') continue;
      if (busy[id] === 'confirmed') continue;
      busy[id] = b.status;
    }
  }
  return busy;
}
var MSG_SEAT_TAKEN = '이미 확정된 좌석입니다. 다른 좌석을 선택해 주세요.';
var MSG_LOST = '다른 팀이 먼저 확정했어요. 다른 좌석에 다시 신청해 주세요.';
var MSG_CONFIRMED = '모든 친구가 동의했습니다! 좌석이 확정됐어요.';

/* 예매 열림 상태 계산: 수동 스위치 + 선택적 오픈/마감 시각 */
function openState_(cfg) {
  var now = new Date();
  var openAt = parseDate_(cfg.openAt);
  var closeAt = parseDate_(cfg.closeAt);
  var st = {
    isOpen: false, reason: '', notice: cfg.notice || '',
    openAt: openAt ? openAt.toISOString() : '', closeAt: closeAt ? closeAt.toISOString() : '',
    serverNow: now.toISOString()
  };
  if (String(cfg.isOpen).toLowerCase() !== 'true') { st.reason = 'manual'; return st; }
  if (openAt && now.getTime() < openAt.getTime()) { st.reason = 'before'; return st; }
  if (closeAt && now.getTime() > closeAt.getTime()) { st.reason = 'after'; return st; }
  st.isOpen = true;
  return st;
}
function closedMessage_(st) {
  var base;
  if (st.reason === 'before') base = '아직 예매 오픈 전입니다. 오픈 시각이 되면 신청할 수 있어요.';
  else if (st.reason === 'after') base = '예매가 마감되었습니다.';
  else base = '현재 예매 오픈 전(또는 일시 중단)입니다. 관리자 오픈 후 이용할 수 있습니다.';
  if (st.notice && base.indexOf(st.notice) < 0) return base + ' (' + st.notice + ')';
  return base;
}

/* ── 학생 검증/공개 변환 ───────────────────────────────────── */

function verifyStudent_(codes, studentId, code) {
  var id = String(studentId === null || studentId === undefined ? '' : studentId).trim();
  var cd = String(code === null || code === undefined ? '' : code).trim().toUpperCase();
  var row = codes.map[id];
  if (!row || !row.code) return null;
  if (row.code.toUpperCase() !== cd) return null;
  return row;
}
function publicBooking_(b, viewerId) {
  return {
    bookingId: b.bookingId, seatId: b.seatId, cap: b.cap, leaderId: b.leaderId,
    members: b.members.slice(), consents: JSON.parse(JSON.stringify(b.consents)),
    status: b.status, createdAt: b.createdAt, updatedAt: b.updatedAt,
    confirmedAt: b.status === 'confirmed' ? b.updatedAt : '',
    isLeader: b.leaderId === viewerId, myConsent: b.consents[viewerId] || ''
  };
}
function allAccepted_(b) {
  for (var i = 0; i < b.members.length; i++) if (b.consents[b.members[i]] !== 'accept') return false;
  return true;
}
function bookingEndedMessage_(status) {
  if (status === 'confirmed') return '이미 확정된 신청입니다.';
  if (status === 'lost') return MSG_LOST;
  if (status === 'expired') return '종료된 신청입니다.';
  return '이미 취소된 신청입니다.';
}

/* ── 학생 API ─────────────────────────────────────────────── */

/* 공개 현황 — 개인정보·코드 없이 좌석 상태만
 * seats: [{ seatId, state: 'confirmed' | 'blocked' | 'open', challengers }]
 *  · confirmed = 확정되어 마감된 좌석.   blocked = 관리자가 강제 마감한 좌석.
 *  · open + challengers(N) = 아직 확정 전이고 지금 N개 팀이 도전(동의 대기) 중인 좌석.
 *    좌석을 잠그지 않으므로 누구나 계속 신청할 수 있다. */
function apiStatus_() {
  var cfg = loadConfig_();
  var st = openState_(cfg);
  var blocked = blockedSet_(cfg);
  var bookings = readBookings_();
  var agg = {};
  SEAT_DEFS.forEach(function (s) { agg[s.id] = { seatId: s.id, state: '', challengers: 0 }; });
  bookings.forEach(function (b) {
    var a = agg[b.seatId];
    if (!a) return;
    if (b.status === 'confirmed') a.state = 'confirmed';
    else if (b.status === 'pending' && a.state !== 'confirmed') a.challengers += 1;
  });
  Object.keys(blocked).forEach(function (id) {
    if (agg[id] && agg[id].state !== 'confirmed') { agg[id].state = 'blocked'; agg[id].challengers = 0; }
  });
  var seats = [];
  Object.keys(agg).forEach(function (k) {
    var a = agg[k];
    if (!a.state && !a.challengers) return;
    seats.push({ seatId: a.seatId, state: a.state || 'open', challengers: a.state ? 0 : a.challengers });
  });
  return {
    ok: true, isOpen: st.isOpen, reason: st.reason, openAt: st.openAt, closeAt: st.closeAt,
    notice: st.notice, serverNow: st.serverNow, seats: seats
  };
}

function apiLogin_(p) {
  var cfg = loadConfig_();
  var codes = loadCodes_();
  var me = verifyStudent_(codes, p.studentId, p.code);
  if (!me) return err_('BAD_LOGIN', '학번 또는 고유코드가 맞지 않습니다. 다시 확인해 주세요.');
  var bookings = readBookings_();
  var active = [], lastEnded = null;
  bookings.forEach(function (b) {
    if (b.members.indexOf(me.studentId) < 0) return;
    if (b.status === 'pending' || b.status === 'confirmed') active.push(publicBooking_(b, me.studentId));
    else if (!lastEnded || ts_(b.updatedAt) > ts_(lastEnded.updatedAt)) lastEnded = publicBooking_(b, me.studentId);
  });
  active.sort(function (a, b) {
    if (a.status !== b.status) return a.status === 'confirmed' ? -1 : 1;
    return ts_(b.createdAt) - ts_(a.createdAt);
  });
  return {
    ok: true, studentId: me.studentId, grade: me.grade, cls: me.cls, num: me.num,
    active: active, lastEnded: lastEnded,
    open: openState_(cfg), serverNow: nowIso_()
  };
}

/* 신청(신청자) — 좌석을 잠그지 않는다. 같은 좌석에 여러 팀이 도전할 수 있다. */
function apiApply_(p) {
  var cfg = loadConfig_();
  var st = openState_(cfg);
  if (!st.isOpen) return err_('CLOSED', closedMessage_(st));
  var codes = loadCodes_();
  var me = verifyStudent_(codes, p.studentId, p.code);
  if (!me) return err_('BAD_LOGIN', '학번 또는 고유코드가 맞지 않습니다. 다시 로그인해 주세요.');
  var nowMs = Date.now();

  var seatId = String(p.seatId || '').trim().toUpperCase();
  var seat = SEAT_MAP[seatId];
  if (!seat) return err_('NO_SEAT', '없는 좌석입니다.');
  var blocked = blockedSet_(cfg);
  if (blocked[seatId]) return err_('SEAT_BLOCKED', '선생님이 마감한 좌석입니다. 다른 좌석을 선택해 주세요.');

  var rawMembers = p.members;
  if (Object.prototype.toString.call(rawMembers) !== '[object Array]') rawMembers = [];
  var members = [];
  for (var x = 0; x < rawMembers.length; x++) members.push(String(rawMembers[x] === null || rawMembers[x] === undefined ? '' : rawMembers[x]).trim());

  var bookings = readBookings_();
  var i, b;

  /* 확정된 좌석에는 새로 신청할 수 없다 */
  for (i = 0; i < bookings.length; i++) {
    b = bookings[i];
    if (b.seatId === seatId && b.status === 'confirmed') return err_('SEAT_TAKEN', MSG_SEAT_TAKEN);
  }

  /* 한 사람 한 팀(동의한 멤버 기준): 신청자 본인이 이미 다른 팀에 동의해 진행 중·확정이면 거절 */
  var busyIds = acceptedBusy_(bookings);
  if (busyIds[me.studentId] === 'confirmed') return err_('ALREADY_CONFIRMED', '이미 확정된 좌석이 있습니다. 한 사람은 한 팀에만 동의할 수 있습니다.');
  if (busyIds[me.studentId] === 'pending') return err_('ALREADY_ACTIVE', '이미 다른 좌석 신청에 동의해 진행 중입니다. 그 신청이 확정되거나 취소·종료된 뒤에 다시 신청할 수 있어요.');

  if (members.length !== seat.cap - 1) return err_('BAD_MEMBERS', '이 좌석은 본인을 빼고 ' + (seat.cap - 1) + '명의 친구 학번을 입력해야 합니다.');
  var seen = {};
  for (i = 0; i < members.length; i++) {
    var id = members[i];
    if (id === me.studentId) return err_('SELF_MEMBER', '친구 칸에 본인 학번은 넣을 수 없습니다.');
    if (!/^\d{4}$/.test(id)) return err_('BAD_MEMBER_ID', '친구 학번은 4자리 숫자로 입력해 주세요.');
    if (seen[id]) return err_('DUP_MEMBER', '친구 학번 ' + id + '이(가) 두 번 들어갔습니다.');
    seen[id] = true;
    if (!codes.map[id] || !codes.map[id].code) return err_('UNKNOWN_MEMBER', '학번 ' + id + '을(를) 찾을 수 없습니다. 학번을 다시 확인해 주세요.');
  }
  /* 아직 동의하지 않은 초대(pending)는 무시하고, 이미 다른 팀에 동의(accept)한 친구만 막는다 */
  var busyFriends = members.filter(function (id) { return !!busyIds[id]; });
  if (busyFriends.length) return err_('MEMBER_BUSY', '이미 다른 좌석 신청에 동의한 친구가 있습니다: ' + busyFriends.join(', ') + '. 그 친구를 빼고 다시 신청해 주세요.');

  var now = new Date(nowMs).toISOString();
  var team = [me.studentId].concat(members);
  var consents = {};
  team.forEach(function (id, idx) { consents[id] = idx === 0 ? 'accept' : 'pending'; });
  var booking = {
    row: 0, bookingId: newBookingId_(), seatId: seatId, cap: seat.cap, leaderId: me.studentId,
    members: team, consents: consents, status: 'pending', createdAt: now, updatedAt: now, expiresAt: ''
  };
  appendBooking_(booking);
  return { ok: true, booking: publicBooking_(booking, me.studentId), serverNow: now };
}

function apiRespond_(p) {
  var cfg = loadConfig_();
  var st = openState_(cfg);
  if (!st.isOpen) return err_('CLOSED', closedMessage_(st));
  var codes = loadCodes_();
  var me = verifyStudent_(codes, p.studentId, p.code);
  if (!me) return err_('BAD_LOGIN', '학번 또는 고유코드가 맞지 않습니다. 다시 로그인해 주세요.');
  var decision = p.decision === 'accept' ? 'accept' : (p.decision === 'decline' ? 'decline' : '');
  if (!decision) return err_('BAD_REQUEST', 'decision 값이 올바르지 않습니다.');

  var nowMs = Date.now();
  var bookings = readBookings_();
  var target = null, i, b;
  for (i = 0; i < bookings.length; i++) if (bookings[i].bookingId === String(p.bookingId || '')) { target = bookings[i]; break; }
  if (!target) return err_('NO_BOOKING', '신청을 찾을 수 없습니다. 새로고침 후 다시 시도해 주세요.');
  if (target.members.indexOf(me.studentId) < 0) return err_('NOT_MEMBER', '이 신청의 멤버가 아닙니다.');
  if (target.leaderId === me.studentId) return err_('LEADER_AUTO', '신청자는 자동으로 동의한 상태입니다.');
  if (target.status !== 'pending') {
    var extra = { status: target.status };
    if (target.status === 'lost') {
      if (decision === 'accept') { extra.booking = publicBooking_(target, me.studentId); return err_('SEAT_TAKEN', MSG_LOST, extra); }
      return err_('BOOKING_CLOSED', '다른 팀이 먼저 확정해 종료된 신청입니다.', extra);
    }
    return err_('BOOKING_CLOSED', bookingEndedMessage_(target.status), extra);
  }
  if (target.consents[me.studentId] !== 'pending') return err_('ALREADY_RESPONDED', '이미 응답한 초대입니다. 동의는 되돌릴 수 없습니다.');

  var now = new Date(nowMs).toISOString();

  /* 거절 → 팀 신청 전체를 취소한다 (아직 동의하지 않은 초대라서 동의 규칙에는 걸리지 않는다) */
  if (decision === 'decline') {
    target.consents[me.studentId] = 'decline';
    target.status = 'cancelled';
    target.updatedAt = now;
    saveBooking_(target);
    return { ok: true, declined: true, confirmed: false, booking: publicBooking_(target, me.studentId), message: '초대를 거절해 팀 신청이 취소됐어요. 다른 팀이 그 좌석에 다시 신청할 수 있습니다.' };
  }

  /* 동의(accept) — 한 사람 한 팀: 이미 다른 팀에 동의해 진행 중·확정이면 거절 */
  var busyIds = acceptedBusy_(bookings);
  if (busyIds[me.studentId] === 'confirmed') return err_('ALREADY_CONFIRMED', '이미 다른 좌석이 확정되어 있어 동의할 수 없습니다. 한 사람은 한 팀에만 동의할 수 있습니다.');
  if (busyIds[me.studentId] === 'pending') return err_('ALREADY_ACTIVE', '이미 다른 좌석 신청에 동의해 진행 중입니다. 그 신청이 확정되거나 취소·종료된 뒤에 다시 동의할 수 있어요.');

  target.consents[me.studentId] = 'accept';
  target.updatedAt = now;

  if (allAccepted_(target)) {
    /* 같은 좌석에 이미 확정한 팀이 있으면 이 팀은 확정되지 않고 종료(lost) */
    var already = null;
    for (i = 0; i < bookings.length; i++) {
      if (bookings[i] === target) continue;
      if (bookings[i].seatId === target.seatId && bookings[i].status === 'confirmed') { already = bookings[i]; break; }
    }
    if (already) {
      target.status = 'lost';
      saveBooking_(target);
      return err_('SEAT_TAKEN', MSG_LOST, { status: 'lost', booking: publicBooking_(target, me.studentId) });
    }
    /* 전원 동의 완료 — 이 순간이 동의 완료 시각(선착순). LockService 잠금 안이므로 두 팀이 함께 확정되지 않는다 */
    target.status = 'confirmed';
    target.updatedAt = now;
    saveBooking_(target);
    /* 같은 좌석에 도전하던 다른 팀들은 더 이상 확정될 수 없으므로 lost 로 닫고, 동의했던 멤버들을 자유롭게 한다 */
    for (i = 0; i < bookings.length; i++) {
      b = bookings[i];
      if (b === target) continue;
      if (b.seatId === target.seatId && b.status === 'pending') {
        b.status = 'lost';
        b.updatedAt = now;
        if (b.row) saveBooking_(b);
      }
    }
    return { ok: true, confirmed: true, booking: publicBooking_(target, me.studentId), message: MSG_CONFIRMED };
  }
  saveBooking_(target);
  return { ok: true, confirmed: false, booking: publicBooking_(target, me.studentId), message: '동의했습니다. 다른 친구의 동의를 기다리는 중입니다.' };
}

/* 신청 취소 — 팀을 만든 신청자만, pending 상태일 때만. 동의한 팀원은 취소·번복할 수 없다. */
function apiCancel_(p) {
  var codes = loadCodes_();
  var me = verifyStudent_(codes, p.studentId, p.code);
  if (!me) return err_('BAD_LOGIN', '학번 또는 고유코드가 맞지 않습니다. 다시 로그인해 주세요.');
  var nowMs = Date.now();
  var bookings = readBookings_();
  var target = null;
  for (var i = 0; i < bookings.length; i++) if (bookings[i].bookingId === String(p.bookingId || '')) { target = bookings[i]; break; }
  if (!target) return err_('NO_BOOKING', '신청을 찾을 수 없습니다. 새로고침 후 다시 시도해 주세요.');
  if (target.leaderId !== me.studentId) return err_('NOT_LEADER', '신청 취소는 팀을 만든 신청자만 할 수 있습니다.');
  if (target.status === 'confirmed') return err_('ALREADY_CONFIRMED', '확정된 좌석은 취소할 수 없습니다. 선생님께 문의해 주세요.');
  if (target.status !== 'pending') return err_('BOOKING_CLOSED', '이미 종료된 신청입니다.', { status: target.status });
  target.status = 'cancelled';
  target.updatedAt = new Date(nowMs).toISOString();
  saveBooking_(target);
  return { ok: true, booking: publicBooking_(target, me.studentId), message: '신청을 취소했어요. 팀원들은 다른 좌석에 다시 신청할 수 있습니다.' };
}

/* ── 관리자 계정(admins 시트) ─────────────────────────────── */

function loadAdmins_() {
  var sh = sh_(SHEET_ADMINS);
  var vals = sh.getDataRange().getValues();
  var list = [];
  for (var i = 1; i < vals.length; i++) {
    var r = vals[i];
    var id = String(r[0] === null || r[0] === undefined ? '' : r[0]).trim();
    if (!id) continue;
    list.push({
      row: i + 1,
      adminId: id,
      password: String(r[1] === null || r[1] === undefined ? '' : r[1]).trim(),
      role: String(r[2] === null || r[2] === undefined ? '' : r[2]).trim().toLowerCase(),
      label: String(r[3] === null || r[3] === undefined ? '' : r[3]).trim(),
      active: String(r[4] === null || r[4] === undefined ? 'true' : r[4]).trim().toLowerCase() !== 'false' && String(r[4]).trim() !== '0',
      updatedAt: dateStr_(r[5])
    });
  }
  return list;
}
function adminRow_(a) {
  return [a.adminId, a.password, a.role, a.label, a.active ? 'true' : 'false', a.updatedAt || nowIso_()];
}
function tokenStore_() {
  var props = PropertiesService.getScriptProperties();
  var raw = props.getProperty('ADMIN_TOKENS');
  var map = parseJson_(raw, {});
  if (!map || typeof map !== 'object') map = {};
  return map;
}
function saveTokenStore_(map) {
  var now = Date.now(), clean = {};
  Object.keys(map).forEach(function (t) { if (map[t] && map[t].exp && map[t].exp > now) clean[t] = map[t]; });
  PropertiesService.getScriptProperties().setProperty('ADMIN_TOKENS', JSON.stringify(clean));
  return clean;
}
function newToken_() {
  var u = String(Utilities.getUuid()).replace(/-/g, '') + String(Utilities.getUuid()).replace(/-/g, '');
  return u.slice(0, 40);
}

/* 요청의 token 을 검증해 관리자(admins 시트의 행)를 돌려준다 */
function authAdmin_(p, minRole) {
  var token = String(p && p.token ? p.token : '').trim();
  if (!token) return { err: err_('BAD_TOKEN', '관리자 로그인이 필요합니다.') };
  var map = tokenStore_();
  var entry = map[token];
  if (!entry || !entry.exp || entry.exp < Date.now()) return { err: err_('BAD_TOKEN', '관리자 로그인이 만료되었습니다. 다시 로그인해 주세요.') };
  var admins = loadAdmins_();
  var admin = null;
  for (var i = 0; i < admins.length; i++) if (admins[i].adminId === entry.adminId) { admin = admins[i]; break; }
  if (!admin) return { err: err_('BAD_TOKEN', '관리자 계정을 찾을 수 없습니다. 다시 로그인해 주세요.') };
  if (!admin.active) return { err: err_('BAD_TOKEN', '사용이 중지된 관리자 계정입니다.') };
  var need = ROLE_LEVEL[minRole || 'staff'] || 1;
  var have = ROLE_LEVEL[admin.role] || 0;
  if (have < need) return { err: err_('FORBIDDEN', '이 작업을 할 수 있는 권한이 없습니다. (필요: ' + minRole + ', 내 역할: ' + (admin.role || '없음') + ')') };
  return { admin: admin, token: token };
}
function publicAdmin_(a) {
  return { adminId: a.adminId, role: a.role, label: a.label, active: a.active, updatedAt: a.updatedAt };
}

function apiAdminLogin_(p) {
  var adminId = String(p.adminId === null || p.adminId === undefined ? '' : p.adminId).trim().toUpperCase();
  var password = String(p.password === null || p.password === undefined ? '' : p.password);
  if (!adminId || !password) return err_('BAD_REQUEST', '관리자 아이디와 비밀번호를 모두 입력해 주세요.');
  var admins = loadAdmins_();
  if (!admins.length) return err_('NO_ADMINS', '관리자 계정이 아직 없습니다. 스프레드시트의 admins 시트에 관리자 계정 난수표를 붙여넣어 주세요.');
  var found = null;
  for (var i = 0; i < admins.length; i++) if (admins[i].adminId.toUpperCase() === adminId) { found = admins[i]; break; }
  if (!found || found.password !== password) return err_('BAD_LOGIN', '관리자 아이디 또는 비밀번호가 맞지 않습니다.');
  if (!found.active) return err_('DISABLED', '사용이 중지된 관리자 계정입니다. 총괄 관리자에게 문의하세요.');
  if (!(ROLE_LEVEL[found.role] >= 1)) return err_('DISABLED', '역할이 설정되지 않은 관리자 계정입니다. admins 시트의 role 값(master/admin/staff)을 확인하세요.');
  var token = newToken_();
  var map = tokenStore_();
  map[token] = { adminId: found.adminId, exp: Date.now() + ADMIN_TOKEN_TTL_MS };
  saveTokenStore_(map);
  return { ok: true, token: token, admin: publicAdmin_(found), expiresInSec: Math.floor(ADMIN_TOKEN_TTL_MS / 1000) };
}

function apiAdminLogout_(p) {
  var token = String(p.token || '').trim();
  if (token) {
    var map = tokenStore_();
    delete map[token];
    saveTokenStore_(map);
  }
  return { ok: true };
}

function apiAdminDashboard_(p) {
  var auth = authAdmin_(p, 'staff');
  if (auth.err) return auth.err;
  var cfg = loadConfig_();
  var st = openState_(cfg);
  var codes = loadCodes_();
  var allBookings = readBookings_();
  var bookings = allBookings.map(function (b) {
    return {
      bookingId: b.bookingId, seatId: b.seatId, cap: b.cap, leaderId: b.leaderId,
      members: b.members, consents: b.consents, status: b.status, createdAt: b.createdAt, updatedAt: b.updatedAt,
      confirmedAt: b.status === 'confirmed' ? b.updatedAt : ''
    };
  });
  bookings.sort(function (a, b) { return ts_(b.updatedAt) - ts_(a.updatedAt); });
  var codeList = codes.list.map(function (c) {
    return { studentId: c.studentId, grade: c.grade, cls: c.cls, num: c.num, code: c.code, updatedAt: c.updatedAt, note: c.note };
  });
  codeList.sort(function (a, b) { return a.studentId < b.studentId ? -1 : a.studentId > b.studentId ? 1 : 0; });
  var res = {
    ok: true,
    admin: publicAdmin_(auth.admin), role: auth.admin.role,
    config: publicConfig_(cfg), open: st,
    codes: codeList, expected: EXPECTED_IDS,
    bookings: bookings, serverNow: st.serverNow
  };
  if ((ROLE_LEVEL[auth.admin.role] || 0) >= ROLE_LEVEL.master) {
    res.admins = loadAdmins_().map(function (a) {
      return { adminId: a.adminId, role: a.role, label: a.label, active: a.active, updatedAt: a.updatedAt, hasPassword: !!a.password };
    });
  }
  return res;
}

function apiAdminGenerateCodes_(p) {
  var auth = authAdmin_(p, 'staff');
  if (auth.err) return auth.err;
  var mode = p.mode === 'reset' ? 'reset' : 'keep';
  var cur = loadCodes_();
  var used = {}, rows = [CODES_HEADERS.slice()];
  var now = nowIso_(), created = 0, kept = 0;
  if (mode === 'keep') {
    EXPECTED_IDS.forEach(function (id) { var c = cur.map[id]; if (c && c.code) used[c.code] = true; });
  }
  EXPECTED_IDS.forEach(function (id) {
    var info = studentInfo_(id);
    var existing = mode === 'keep' ? cur.map[id] : null;
    var code, updatedAt = now, note = '';
    if (existing && existing.code) {
      code = existing.code; updatedAt = existing.updatedAt || now; note = existing.note || ''; kept++;
    } else {
      code = roundRobinCode_(used); created++;
      note = (mode === 'reset' && cur.map[id] && cur.map[id].code) ? '초기화 ' + now.slice(0, 10) : '';
    }
    rows.push([id, info.grade, info.cls, info.num, code, updatedAt, note]);
  });
  writeCodes_(rows);
  return { ok: true, mode: mode, created: created, kept: kept, total: EXPECTED_IDS.length };
}

function apiAdminReissueCode_(p) {
  var auth = authAdmin_(p, 'staff');
  if (auth.err) return auth.err;
  var sid = String(p.studentId || '').trim();
  if (!EXPECTED_SET[sid]) return err_('NO_STUDENT', '없는 학번입니다: ' + sid);
  var cur = loadCodes_();
  var used = {};
  cur.list.forEach(function (c) { if (c.code) used[c.code] = true; });
  var code = roundRobinCode_(used);
  var rows = codeRowsFromMap_(cur.map, sid, code, nowIso_(), '재발급 ' + nowIso_().slice(0, 10));
  writeCodes_(rows);
  return { ok: true, studentId: sid, code: code, message: '학번 ' + sid + '의 새 고유코드를 발급했습니다. 기존 코드는 바로 쓸 수 없습니다.' };
}

/* CSV 가져오기: "학번,학년,반,번호,고유코드" 또는 "학번,고유코드" (헤더 줄은 건너뜀) */
function apiAdminImportCodes_(p) {
  var auth = authAdmin_(p, 'staff');
  if (auth.err) return auth.err;
  var csv = String(p.csv || '').replace(/^\uFEFF/, '');
  var lines = csv.split(/\r?\n/);
  var found = {}, errors = [];
  for (var i = 0; i < lines.length; i++) {
    var line = lines[i].trim();
    if (!line) continue;
    var parts = line.split(/[,\t;]/).map(function (s) { return s.trim().replace(/^"|"$/g, ''); });
    var id = parts[0];
    var code;
    if (parts.length >= 5) code = parts[4];
    else if (parts.length === 2) code = parts[1];
    else { if (i === 0) continue; errors.push((i + 1) + '번째 줄: 칸 수가 맞지 않습니다'); continue; }
    if (i === 0 && !/^\d{4}$/.test(id)) continue;   /* 헤더 줄 */
    id = id.replace(/[^0-9]/g, '');
    code = String(code || '').trim().toUpperCase();
    if (!EXPECTED_SET[id]) { errors.push((i + 1) + '번째 줄: 없는 학번 ' + parts[0]); continue; }
    if (!/^[ABCDEFGHJKLMNPQRSTUVWXYZ23456789]{6}$/.test(code)) { errors.push((i + 1) + '번째 줄: 고유코드 형식이 아님 (' + code + ')'); continue; }
    if (found[id]) { errors.push((i + 1) + '번째 줄: 학번 ' + id + ' 중복'); continue; }
    found[id] = code;
  }
  var ids = Object.keys(found);
  if (!ids.length && !errors.length) return err_('EMPTY', '가져올 내용이 없습니다.');
  if (errors.length) return err_('BAD_CSV', 'CSV에 문제가 있어 아무것도 바꾸지 않았습니다: ' + errors.slice(0, 5).join(' / ') + (errors.length > 5 ? ' …' : ''));
  var cur = loadCodes_();
  /* 다른 학번과 고유코드가 겹치지 않는지 최종 상태로 확인 */
  var owner = {}, dupMsg = '';
  EXPECTED_IDS.forEach(function (sid) {
    var code = found[sid] || (cur.map[sid] ? cur.map[sid].code : '');
    if (!code) return;
    if (owner[code] && owner[code] !== sid) dupMsg = code + ' (' + owner[code] + ' · ' + sid + ')';
    owner[code] = sid;
  });
  if (dupMsg) return err_('BAD_CSV', '다른 학번과 고유코드가 겹칩니다: ' + dupMsg);
  var rows = [CODES_HEADERS.slice()], now = nowIso_(), n = 0;
  EXPECTED_IDS.forEach(function (sid) {
    var info = studentInfo_(sid);
    var c = cur.map[sid];
    if (found[sid]) { rows.push([sid, info.grade, info.cls, info.num, found[sid], now, '가져오기']); n++; }
    else if (c) rows.push([sid, c.grade, c.cls, c.num, c.code, c.updatedAt, c.note]);
    else rows.push([sid, info.grade, info.cls, info.num, '', '', '']);
  });
  writeCodes_(rows);
  return { ok: true, imported: n, total: EXPECTED_IDS.length };
}

function apiAdminUpdateConfig_(p) {
  var auth = authAdmin_(p, 'admin');
  if (auth.err) return auth.err;
  var cfg = loadConfig_();
  var patch = (p.patch && typeof p.patch === 'object') ? p.patch : {};
  if (Object.prototype.hasOwnProperty.call(patch, 'isOpen')) cfg.isOpen = patch.isOpen ? 'true' : 'false';
  if (Object.prototype.hasOwnProperty.call(patch, 'openAt')) {
    var oa = String(patch.openAt || '').trim();
    if (oa) { var od = parseDate_(oa); if (!od) return err_('BAD_DATE', '오픈 시각 형식이 올바르지 않습니다.'); cfg.openAt = od.toISOString(); }
    else cfg.openAt = '';
  }
  if (Object.prototype.hasOwnProperty.call(patch, 'closeAt')) {
    var ca = String(patch.closeAt || '').trim();
    if (ca) { var cd = parseDate_(ca); if (!cd) return err_('BAD_DATE', '마감 시각 형식이 올바르지 않습니다.'); cfg.closeAt = cd.toISOString(); }
    else cfg.closeAt = '';
  }
  if (Object.prototype.hasOwnProperty.call(patch, 'notice')) cfg.notice = String(patch.notice === null || patch.notice === undefined ? '' : patch.notice).slice(0, 500);
  if (Object.prototype.hasOwnProperty.call(patch, 'blockedSeats') && Object.prototype.toString.call(patch.blockedSeats) === '[object Array]') {
    var set = {};
    patch.blockedSeats.forEach(function (s) { var id = String(s || '').trim().toUpperCase(); if (SEAT_MAP[id]) set[id] = true; });
    cfg.blockedSeats = Object.keys(set).sort().join(',');
  }
  /* holdMinutes 는 없어진 설정이다. 요청에 들어 있어도 무시하고 시트의 기존 행도 건드리지 않는다. */
  saveConfig_(cfg);
  return { ok: true, config: publicConfig_(cfg), open: openState_(cfg) };
}

function apiAdminCancelBooking_(p) {
  var auth = authAdmin_(p, 'admin');
  if (auth.err) return auth.err;
  var bookingId = String(p.bookingId || '').trim();
  var bookings = readBookings_();
  var target = null;
  for (var i = 0; i < bookings.length; i++) if (bookings[i].bookingId === bookingId) { target = bookings[i]; break; }
  if (!target) return err_('NO_BOOKING', '신청을 찾을 수 없습니다: ' + bookingId);
  if (target.status === 'cancelled') return { ok: true, already: true };
  target.status = 'cancelled';
  target.updatedAt = nowIso_();
  saveBooking_(target);
  return { ok: true, bookingId: bookingId, seatId: target.seatId };
}

function apiAdminResetSeat_(p) {
  var auth = authAdmin_(p, 'admin');
  if (auth.err) return auth.err;
  var seatId = String(p.seatId || '').trim().toUpperCase();
  if (!SEAT_MAP[seatId]) return err_('NO_SEAT', '없는 좌석입니다: ' + seatId);
  var now = nowIso_(), cleared = 0;
  var bookings = readBookings_();
  bookings.forEach(function (b) {
    if (b.seatId !== seatId) return;
    if (b.status === 'pending' || b.status === 'confirmed') { b.status = 'cancelled'; b.updatedAt = now; saveBooking_(b); cleared++; }
  });
  return { ok: true, seatId: seatId, cleared: cleared };
}

function apiAdminBlockSeat_(p) {
  var auth = authAdmin_(p, 'admin');
  if (auth.err) return auth.err;
  var seatId = String(p.seatId || '').trim().toUpperCase();
  if (!SEAT_MAP[seatId]) return err_('NO_SEAT', '없는 좌석입니다: ' + seatId);
  var want = !!p.blocked;
  var cfg = loadConfig_();
  var set = blockedSet_(cfg);
  var bookings = readBookings_();
  if (want) {
    for (var i = 0; i < bookings.length; i++) {
      if (bookings[i].seatId === seatId && bookings[i].status === 'confirmed') {
        return err_('SEAT_CONFIRMED', '확정된 팀이 있어 강제 마감할 수 없습니다. 먼저 [확정 취소]를 해 주세요.');
      }
    }
    set[seatId] = true;
    var now = nowIso_();
    bookings.forEach(function (b) {
      if (b.seatId === seatId && b.status === 'pending') { b.status = 'cancelled'; b.updatedAt = now; saveBooking_(b); }
    });
  } else {
    delete set[seatId];
  }
  cfg.blockedSeats = Object.keys(set).sort().join(',');
  saveConfig_(cfg);
  return { ok: true, config: publicConfig_(cfg) };
}

var ADMIN_PASSWORD_CHARS = 'abcdefghjkmnpqrstuvwxyzABCDEFGHJKLMNPQRSTUVWXYZ23456789';
function randomPassword_(len) {
  len = len || 10;
  for (var tries = 0; tries < 100; tries++) {
    var s = '', hasU = false, hasL = false, hasD = false;
    for (var i = 0; i < len; i++) {
      var ch = ADMIN_PASSWORD_CHARS.charAt(Math.floor(Math.random() * ADMIN_PASSWORD_CHARS.length));
      s += ch;
      if (ch >= 'A' && ch <= 'Z') hasU = true;
      else if (ch >= 'a' && ch <= 'z') hasL = true;
      else hasD = true;
    }
    if (hasU && hasL && hasD) return s;
  }
  return 'Aa1' + Math.random().toString(36).slice(2, len + 4);
}
function newAdminId_(existing) {
  for (var tries = 0; tries < 10000; tries++) {
    var s = 'WG-';
    for (var i = 0; i < CODE_LENGTH; i++) s += CODE_CHARS.charAt(Math.floor(Math.random() * CODE_CHARS.length));
    if (!existing[s.toUpperCase()]) return s;
  }
  throw new Error('관리자 아이디를 만들지 못했습니다.');
}

/* 본인 비밀번호 변경: 현재 비밀번호를 한 번 더 확인합니다 */
function apiAdminChangePassword_(p) {
  var auth = authAdmin_(p, 'staff');
  if (auth.err) return auth.err;
  var cur = String(p.currentPassword === null || p.currentPassword === undefined ? '' : p.currentPassword);
  var next = String(p.newPassword === null || p.newPassword === undefined ? '' : p.newPassword).trim();
  if (auth.admin.password !== cur) return err_('BAD_PASSWORD', '현재 비밀번호가 맞지 않습니다.');
  if (!/^[A-Za-z0-9!@#$%^&*()_\-+=.]{8,64}$/.test(next)) return err_('BAD_PASSWORD_FORMAT', '새 비밀번호는 영문/숫자/기호 8~64자로 정해 주세요.');
  auth.admin.password = next;
  auth.admin.updatedAt = nowIso_();
  saveAdmin_(auth.admin);
  /* 본인 제외 다른 토큰은 그대로 두고, 비밀번호만 바꾼다 */
  return { ok: true, message: '비밀번호를 바꿨습니다.' };
}
function saveAdmin_(a) {
  var sh = sh_(SHEET_ADMINS);
  if (!a.row) { sh.appendRow(adminRow_(a)); return; }
  sh.getRange(a.row, 1, 1, ADMINS_HEADERS.length).setValues([adminRow_(a)]);
}

/* 총괄(master) 전용: 관리자 추가 / 비밀번호 재발급 / 사용 중지 */
function apiAdminCreateAdmin_(p) {
  var auth = authAdmin_(p, 'master');
  if (auth.err) return auth.err;
  var role = String(p.role || 'staff').trim().toLowerCase();
  if (!ROLE_LEVEL[role]) return err_('BAD_ROLE', '역할은 master / admin / staff 중 하나입니다.');
  var label = String(p.label || '').trim().slice(0, 40) || ('관리자 ' + role);
  var admins = loadAdmins_();
  var existing = {};
  admins.forEach(function (a) { existing[a.adminId.toUpperCase()] = true; });
  var id = newAdminId_(existing);
  var pw = randomPassword_(10);
  var row = { row: 0, adminId: id, password: pw, role: role, label: label, active: true, updatedAt: nowIso_() };
  appendAdmin_(row);
  return { ok: true, adminId: id, password: pw, role: role, label: label };
}
function appendAdmin_(a) {
  var sh = sh_(SHEET_ADMINS);
  sh.appendRow(adminRow_(a));
}
function apiAdminResetPassword_(p) {
  var auth = authAdmin_(p, 'master');
  if (auth.err) return auth.err;
  var targetId = String(p.adminId || '').trim().toUpperCase();
  var admins = loadAdmins_();
  var target = null;
  for (var i = 0; i < admins.length; i++) if (admins[i].adminId.toUpperCase() === targetId) { target = admins[i]; break; }
  if (!target) return err_('NO_ADMIN', '관리자 계정을 찾을 수 없습니다: ' + targetId);
  var pw = randomPassword_(10);
  target.password = pw;
  target.updatedAt = nowIso_();
  saveAdmin_(target);
  /* 본인 비밀번호를 바꾼 경우에도 지금 로그인 토큰은 그대로 유효하다 */
  return { ok: true, adminId: target.adminId, password: pw };
}
function apiAdminSetActive_(p) {
  var auth = authAdmin_(p, 'master');
  if (auth.err) return auth.err;
  var targetId = String(p.adminId || '').trim().toUpperCase();
  var want = !!p.active;
  var admins = loadAdmins_();
  var target = null, masters = 0;
  for (var i = 0; i < admins.length; i++) {
    if (admins[i].adminId.toUpperCase() === targetId) target = admins[i];
    if (admins[i].active && admins[i].role === 'master') masters++;
  }
  if (!target) return err_('NO_ADMIN', '관리자 계정을 찾을 수 없습니다: ' + targetId);
  if (!want && target.adminId === auth.admin.adminId) return err_('SELF_DISABLE', '지금 로그인한 본인 계정은 사용 중지할 수 없습니다.');
  if (!want && target.role === 'master' && target.active && masters <= 1) return err_('LAST_MASTER', '마지막 총괄 관리자 계정은 사용 중지할 수 없습니다.');
  target.active = want;
  target.updatedAt = nowIso_();
  saveAdmin_(target);
  return { ok: true, adminId: target.adminId, active: target.active };
}

/* ── 처음 한 번 실행하는 준비 함수 ─────────────────────────── */

function setupSheets() {
  ensureSheet_(SHEET_CODES);
  ensureSheet_(SHEET_BOOKINGS);
  ensureSheet_(SHEET_CONFIG);
  ensureSheet_(SHEET_ADMINS);
  var cfg = loadConfig_();
  saveConfig_(cfg);   /* 빠진 기본 키(isOpen=false 포함)를 채워 둔다 */
  var ss = ensureSS_();
  var lines = [
    '준비 완료!',
    '시트 주소: ' + (ss && ss.getUrl ? ss.getUrl() : '(현재 시트)'),
    '- codes: ' + loadCodes_().list.length + '명 코드 있음',
    '- admins: ' + loadAdmins_().length + '개 관리자 계정 있음',
    '- 예매 상태: ' + (String(loadConfig_().isOpen) === 'true' ? '열림' : '닫힘(오픈 전)')
  ];
  if (!loadAdmins_().length) lines.push('※ admins 시트에 관리자 계정 난수표를 붙여넣어 주세요(README 3단계).');
  var msg = lines.join('\n');
  Logger.log(msg);
  return msg;
}

/* 선택: 드라이브에 올려 둔 CSV 를 읽어 시트에 채우는 도우미
 *  - importCodesFromDrive()  : 파일 이름 '월곡제_학번별_고유코드_532명.csv' → codes 시트
 *  - importAdminsFromDrive() : 파일 이름 '월곡제_관리자_계정_난수표.csv'  → admins 시트
 * (DriveApp 권한을 추가로 허용해야 합니다. 시트에 직접 붙여넣어도 됩니다.) */
function findCsvText_(fileName) {
  var it = DriveApp.getFilesByName(fileName);
  if (!it.hasNext()) throw new Error('드라이브에서 파일을 찾지 못했습니다: ' + fileName);
  return it.next().getBlob().getDataAsString('UTF-8').replace(/^\uFEFF/, '');
}
function importCodesFromDrive() {
  var csv = findCsvText_('월곡제_학번별_고유코드_532명.csv');
  var lines = csv.split(/\r?\n/), found = {}, now = nowIso_(), bad = [];
  lines.forEach(function (line) {
    var p = line.trim().split(/[,\t;]/).map(function (s) { return s.trim().replace(/^"|"$/g, ''); });
    if (p.length < 5 || !/^\d{4}$/.test(p[0])) return;
    var id = p[0], code = String(p[4] || '').toUpperCase();
    if (!EXPECTED_SET[id]) { bad.push(id); return; }
    if (!/^[ABCDEFGHJKLMNPQRSTUVWXYZ23456789]{6}$/.test(code)) { bad.push(id); return; }
    found[id] = code;
  });
  var rows = [CODES_HEADERS.slice()], n = 0;
  EXPECTED_IDS.forEach(function (sid) {
    var info = studentInfo_(sid);
    if (found[sid]) { rows.push([sid, info.grade, info.cls, info.num, found[sid], now, 'CSV 가져오기']); n++; }
    else rows.push([sid, info.grade, info.cls, info.num, '', '', '']);
  });
  writeCodes_(rows);
  var msg = '고유코드 ' + n + '명분을 불러왔습니다. 잘못된 줄: ' + bad.length;
  Logger.log(msg);
  return msg;
}
function importAdminsFromDrive() {
  var csv = findCsvText_('월곡제_관리자_계정_난수표.csv');
  var lines = csv.split(/\r?\n/), rows = [ADMINS_HEADERS.slice()], n = 0, now = nowIso_();
  lines.forEach(function (line) {
    var p = line.trim().split(/[,\t;]/).map(function (s) { return s.trim().replace(/^"|"$/g, ''); });
    if (p.length < 5 || !/^WG-[A-Z0-9]{6}$/i.test(p[0])) return;
    var role = String(p[2] || 'staff').toLowerCase();
    if (!ROLE_LEVEL[role]) role = 'staff';
    rows.push([p[0].toUpperCase(), p[1], role, p[3] || '', String(p[4]).toLowerCase() === 'false' ? 'false' : 'true', now]);
    n++;
  });
  if (n === 0) throw new Error('관리자 계정 줄을 찾지 못했습니다. 파일 형식을 확인하세요.');
  var sh = sh_(SHEET_ADMINS);
  sh.clear();
  sh.getRange(1, 1, rows.length, ADMINS_HEADERS.length).setValues(rows);
  var msg = '관리자 계정 ' + n + '개를 불러왔습니다.';
  Logger.log(msg);
  return msg;
}
