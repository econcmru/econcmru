/**
 * edoc backend — reconstructed Apps Script Web App for ภาควิชาเศรษฐศาสตร์ (econcmru)
 * ============================================================================
 * NOT THE ORIGINAL SCRIPT. The original Communication Arts backend was never
 * published to GitHub (only the static LIFF frontend in this repo was), so
 * this file is a best-effort reconstruction built purely by reading what
 * index.html / app.html send and expect back. It implements the full action
 * surface the frontend calls, with a reasonable (documented) guess at the
 * business rules the UI implies. Review every TODO/ASSUMPTION note below
 * before trusting this with real department records.
 *
 * Run setupSheetsAndConfig() once from the Apps Script editor (Run menu) on
 * a bound or attached Spreadsheet before deploying. See SETUP.md.
 */

// ===================================================================
// Fill these in, then run setupSheetsAndConfig() once — it writes them
// into Script Properties for you, so there is no separate manual step.
// ===================================================================
var LINE_LOGIN_CHANNEL_ID = '2013226435';
var WEB_URL = 'https://econcmru.github.io/econcmru/app.html'; // web login link put in emails
var MAX_PENDING_REGISTRATIONS = 100; // public register form: stop flooding the admin list / mailbox
var LIFF_URL = 'https://liff.line.me/2013226435-LtbWKnGe'; // link put in the approval email (your LIFF ID)
var FILES_FOLDER_ID = '1_4ZrIeiRtwAHeNseimPbH7-MJEENzsa9';
// Leave this blank if this script was created from inside the Sheet itself
// (Extensions → Apps Script) — it's bound automatically and doesn't need this.
// If instead you created this as its own project (script.new / script.google.com),
// paste the Sheet's ID here — the long id in its URL:
// https://docs.google.com/spreadsheets/d/THIS_PART_HERE/edit
var SHEET_ID = '12Gz0b90K_yoKKAqt1eyVP1Z-nj0UowU6I6M7KYo_J-w';
// Document number = this prefix + the running number, e.g. อว 0612.05.07/1, /2, /3 ...
// The running number restarts at 1 each Buddhist year; next = lowest number not held by an active doc.
var DOC_NO_PREFIX = 'อว 0612.05.07/';

// ===================================================================
// Config / constants
// ===================================================================
var SESSION_DAYS = 180;           // how long a login stays valid (both "remember" and not — see ASSUMPTION in SETUP.md)
var OTP_MINUTES = 10;             // must match the "minutes" the frontend displays
var TICKET_TTL_MS = 2 * 60 * 1000; // LINE one-time login ticket lifetime
var OTP_MAX_ATTEMPTS = 5;
var OTP_RESEND_SECONDS = 60;      // asking again within this time does not send a second mail (the first code still works)
var OTP_MAX_PER_HOUR = 10;        // codes per email address per hour
var ADMIN_NOTICES_PER_6H = 12;    // "new request" mails to admins; more requests still show in the app
var MAIL_RESERVE = 15;            // keep this many of the day's mails for OTP codes; notices stop first
var UPLOADS_ENABLED = false;      // file upload was removed from the app; true re-opens the old upload calls

var SHEETS = {
  Config:     ['key', 'value'],
  Users:      ['user_id', 'name', 'role', 'status', 'valid_until', 'perms', 'created_at', 'display_name'],
  Emails:     ['email', 'user_id', 'by', 'added_at'],
  Registrations: ['email', 'name', 'status', 'requested_at', 'updated_at', 'user_id'],
  LineLinks:  ['line_user_id', 'line_name', 'email', 'user_id', 'status', 'requested_at', 'updated_at'],
  Sessions:   ['sid', 'user_id', 'token_hash', 'device', 'created_at', 'last_used', 'expires_at', 'revoked', 'email'],
  Otp:        ['email', 'purpose', 'code_hash', 'target_user_id', 'expires_at', 'attempts', 'created_at'],
  Tickets:    ['ticket', 'user_id', 'expires_at', 'used', 'email'],
  Docs:       ['doc_key', 'doc_no', 'year_be', 'seq', 'title', 'to_name', 'doc_date', 'owner_id', 'owner_name',
               'status', 'void_reason', 'created_at', 'updated_at'],
  Enclosures: ['encl_id', 'doc_key', 'no', 'label', 'status'],
  Files:      ['file_id', 'doc_key', 'kind', 'encl_id', 'version', 'status', 'filename', 'mime', 'size',
               'drive_file_id', 'uploaded_by', 'uploaded_at']
};

// default Config rows created by setupSheetsAndConfig(); edit the sheet afterwards, not this list
var DEFAULT_CONFIG = {
  max_mb: '10',
  max_encl: '5',
  email_domain: 'g.cmru.ac.th'
};

// ===================================================================
// Entry point
// ===================================================================
// Calls that only read. Everything else runs one at a time under the script lock: row numbers shift
// when a row is deleted, so two overlapping writers could otherwise change each other's rows.
var READ_ONLY = { api_me: 1, api_listDocs: 1, api_listUsers: 1, api_listLineRequests: 1, api_listRegistrations: 1,
  api_listSessions: 1, api_exportCsv: 1, api_myAccount: 1, api_getFile: 1, api_fileHistory: 1 };
var LOCKED = false;
var MAIL_QUEUE = []; // notices, sent after the lock is released so nobody waits for the mail server

function doPost(e) {
  var out;
  MAIL_QUEUE = [];
  try {
    var body = JSON.parse(e.postData.contents);
    var data = (body.action === 'api' && READ_ONLY[body.fn] === 1) ? dispatch(body) : runLocked(body);
    out = { ok: true, data: data };
    sendQueuedMail();
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
function runLocked(body) {
  // ask LINE before taking the lock, so a slow reply from LINE does not hold everyone up
  if (body.action === 'lineEnter' || body.action === 'lineRegister') body.line = verifyLineIdToken(body.idToken);
  var lock = LockService.getScriptLock();
  try { lock.waitLock(30000); } catch (e) { throw new Error('ระบบกำลังมีผู้ใช้งานพร้อมกันจำนวนมาก กรุณาลองอีกครั้ง'); }
  LOCKED = true;
  try {
    var data = dispatch(body);
    return data;
  } finally {
    try { SpreadsheetApp.flush(); } finally { LOCKED = false; lock.releaseLock(); }
  }
}
function queueMail(to, subject, body) { MAIL_QUEUE.push([to, subject, body]); }
function sendQueuedMail() {
  MAIL_QUEUE.forEach(function (m) {
    // a notice that cannot be sent must never undo what was already saved
    try { if (MailApp.getRemainingDailyQuota() > MAIL_RESERVE) MailApp.sendEmail(m[0], m[1], m[2]); } catch (e) { /* ignore */ }
  });
  MAIL_QUEUE = [];
}
// counts uses of a key within a time window; false once the limit is passed
function underLimit(key, max, seconds) {
  try {
    var c = CacheService.getScriptCache(), n = Number(c.get(key) || 0);
    if (n >= max) return false;
    c.put(key, String(n + 1), seconds);
  } catch (e) { /* cache unavailable: do not block people */ }
  return true;
}

function dispatch(body) {
  if (body.action === 'lineEnter') return lineEnter(body.line);
  if (body.action === 'lineRegister') return lineRegister(body.line, body.email);
  if (body.action === 'api') {
    var fn = Object.prototype.hasOwnProperty.call(API, body.fn) ? API[body.fn] : null;
    if (!fn) throw new Error('ไม่รู้จักคำสั่ง: ' + body.fn);
    return fn.apply(null, body.args || []);
  }
  throw new Error('ไม่รู้จักคำสั่ง');
}

// ===================================================================
// LINE LIFF login (index.html)
// ===================================================================
function verifyLineIdToken(idToken) {
  if (!idToken) throw new Error('ยืนยันตัวตนกับ LINE ไม่สำเร็จ: ไม่มี idToken');
  var channelId = PropertiesService.getScriptProperties().getProperty('LINE_LOGIN_CHANNEL_ID') || LINE_LOGIN_CHANNEL_ID;
  if (!channelId) throw new Error('ยังไม่ได้ตั้งค่า LINE_LOGIN_CHANNEL_ID');
  var res = UrlFetchApp.fetch('https://api.line.me/oauth2/v2.1/verify', {
    method: 'post',
    payload: { id_token: idToken, client_id: channelId },
    muteHttpExceptions: true
  });
  var j = JSON.parse(res.getContentText() || '{}');
  if (res.getResponseCode() !== 200 || j.error) {
    // frontend matches this exact Thai phrase to trigger a one-time re-login
    throw new Error('ยืนยันตัวตนกับ LINE ไม่สำเร็จ: ' + (j.error_description || j.error || res.getResponseCode()));
  }
  return { sub: j.sub, name: j.name || '' }; // j.sub = stable LINE user id
}

function lineEnter(p) {
  var link = findRow('LineLinks', { line_user_id: p.sub });
  if (!link) return { status: 'none' };
  if (link.status === 'pending') return { status: 'pending', email: link.email };
  if (link.status === 'rejected') return { status: 'rejected', canRetry: true };
  if (link.status !== 'active') return { status: 'disabled' };

  var user = linkedUser(link);
  // active, but the user it points to is gone (or was never made): wait for อนุมัติ in the app
  if (!user) return { status: 'pending', email: link.email };
  if (link.user_id !== user.user_id) updateRow('LineLinks', { line_user_id: p.sub }, { user_id: user.user_id, updated_at: nowTh() });
  var emails = rowsWhere('Emails', { user_id: user.user_id }).map(function (r) { return r.email; });
  if (!isUserUsable(user) || !emails.length) return { status: 'rejected' };

  // the address typed at registration may have been corrected since: use one the user really has
  var ticket = makeTicket(user.user_id, emails.indexOf(link.email) >= 0 ? link.email : emails[0]);
  return { status: 'ok', name: String(user.display_name || '').trim() || user.name, ticket: ticket };
}
// the user a LINE link belongs to: by user_id, else (user deleted and re-added, or link set by hand) by email
function linkedUser(link) {
  return (link.user_id && findRow('Users', { user_id: link.user_id })) || userByEmail(link.email);
}
function linkNeedsApproval(link) {
  return link.status === 'pending' || (link.status === 'active' && !linkedUser(link));
}

function lineRegister(p, email) {
  var em = String(email || '').trim().toLowerCase();
  var domain = cfg('email_domain');
  if (!validEmail(em) || em.slice(em.lastIndexOf('@') + 1) !== domain) {
    throw new Error('กรุณาใช้อีเมล @' + domain);
  }
  var existing = findRow('LineLinks', { line_user_id: p.sub });
  if (existing && existing.status === 'active' && linkedUser(existing)) return { status: 'active' };
  if (existing && existing.status === 'disabled') return { status: 'disabled' };
  if (existing) {
    updateRow('LineLinks', { line_user_id: p.sub }, { email: em, line_name: p.name, user_id: '', status: 'pending', updated_at: nowTh() });
  } else {
    appendRow('LineLinks', { line_user_id: p.sub, line_name: p.name, email: em, user_id: '', status: 'pending',
      requested_at: nowTh(), updated_at: nowTh() });
  }
  notifyAdmins('มีคำขอเชื่อมบัญชี LINE ใหม่ — สารบรรณออนไลน์',
    'ชื่อใน LINE: ' + p.name + '\nอีเมลที่ขอ: ' + em +
    '\n\nเข้าแอป แท็บ ผู้ใช้ > คำขอเชื่อม LINE แล้วกดอนุมัติ');
  return { status: 'pending' };
}

// tell the person who asked (at the university email they typed) how their request ended
function notifyRequester(email, approved) {
  if (!email) return;
  var subject = approved ? 'อนุมัติแล้ว — เข้าใช้สารบรรณออนไลน์ผ่าน LINE ได้เลย' : 'คำขอเชื่อม LINE ไม่ได้รับอนุมัติ — สารบรรณออนไลน์';
  var body = approved
    ? 'คำขอเชื่อมบัญชี LINE กับสารบรรณออนไลน์ของคุณได้รับการอนุมัติแล้ว\n\nเปิดจากเมนูสารบรรณใน LINE อีกครั้ง หรือเปิดลิงก์นี้ในแอป LINE:\n' + LIFF_URL +
      '\n\n(หากหน้าจอยังค้างที่ "รอผู้ดูแลอนุมัติ" ให้ปิดหน้านั้นแล้วเปิดใหม่)'
    : 'คำขอเชื่อมบัญชี LINE กับสารบรรณออนไลน์ของคุณไม่ได้รับอนุมัติ\nกรุณาติดต่อเจ้าหน้าที่ภาควิชา';
  queueMail(email, subject, body);
}

// mail every active admin — used to flag new LINE registration requests so nobody has to
// keep checking the LineLinks sheet by hand
function notifyAdmins(subject, body) {
  var emails = {};
  allRows('Users').filter(function (u) { return u.role === 'admin' && isUserUsable(u); }).forEach(function (u) {
    rowsWhere('Emails', { user_id: u.user_id }).forEach(function (e) { emails[e.email] = true; });
  });
  var list = Object.keys(emails);
  if (!list.length) return; // no admin email on file yet — nothing to send
  // the register forms are public: cap these so a flood of requests cannot use up the day's mail and block OTP codes
  if (underLimit('admin_notice', ADMIN_NOTICES_PER_6H, 21600)) queueMail(list.join(','), subject, body);
}

function makeTicket(userId, email) {
  // every LINE menu tap makes a ticket; drop used/expired ones so the sheet stays small
  deleteWhere('Tickets', function (r) { return r.used === 'yes' || isExpired(r.expires_at); });
  var t = randomHex(64); // frontend requires exactly /[a-f0-9]{64}/
  appendRow('Tickets', { ticket: t, user_id: userId, expires_at: nowIso(TICKET_TTL_MS), used: 'no', email: email || '' });
  return t;
}

// ===================================================================
// Authenticated API (app.html) — functions map 1:1 to the frontend's api_* names
// ===================================================================
var API = {};

API.api_ticketLogin = function (ticket, device) {
  var row = findRow('Tickets', { ticket: ticket });
  if (!row || row.used === 'yes' || isExpired(row.expires_at)) throw new Error('ตั๋วเข้าใช้งานหมดอายุ กรุณาเปิดจากเมนู LINE อีกครั้ง');
  updateRow('Tickets', { ticket: ticket }, { used: 'yes' });
  return startSession(row.user_id, 'LINE ' + String(device || '').replace(/^LINE /, ''), row.email);
};

API.api_requestOtp = function (email) {
  var em = String(email || '').trim().toLowerCase();
  var row = findRow('Emails', { email: em });
  if (!row) throw new Error('ไม่พบอีเมลนี้ในระบบ กรุณาติดต่อเจ้าหน้าที่ภาควิชาให้เพิ่มอีเมลนี้ก่อน');
  var user = findRow('Users', { user_id: row.user_id });
  if (!user || !isUserUsable(user)) throw new Error('บัญชีนี้ไม่สามารถใช้งานได้ กรุณาติดต่อเจ้าหน้าที่ภาควิชา');
  // asked again within a minute (double tap, or went back a page): the code already mailed still works
  if (otpJustSent(em, 'login')) return { minutes: OTP_MINUTES };
  var code = newOtpCode(em);
  sendOtpMail(em, 'รหัส OTP เข้าสู่ระบบสารบรรณออนไลน์',
    'รหัสของคุณคือ ' + code + ' (ใช้ได้ภายใน ' + OTP_MINUTES + ' นาที)\nหากไม่ได้ร้องขอ กรุณาเพิกเฉยต่ออีเมลนี้');
  saveOtp(em, 'login', code, '');
  return { minutes: OTP_MINUTES };
};
function otpJustSent(em, purpose) {
  var o = findRow('Otp', { email: em, purpose: purpose });
  if (!o || isExpired(o.expires_at) || Date.now() - parseTh(o.created_at) > OTP_RESEND_SECONDS * 1000) return false;
  if (Number(o.attempts) >= OTP_MAX_ATTEMPTS) throw new Error('ลองผิดหลายครั้งเกินไป กรุณารอ 1 นาทีแล้วขอรหัสใหม่');
  return true;
}
function newOtpCode(em) {
  if (!underLimit('otp_' + sha256(em), OTP_MAX_PER_HOUR, 3600)) throw new Error('ขอรหัสบ่อยเกินไป กรุณาลองใหม่ในอีก 1 ชั่วโมง');
  return String(100000 + parseInt(randomHex(12), 16) % 900000);
}
// mail first, save after: if the mail cannot be sent the person sees why and can try again at once
function sendOtpMail(em, subject, body) {
  try { MailApp.sendEmail(em, subject, body); }
  catch (e) { throw new Error('ส่งอีเมลไม่สำเร็จ (อาจเกินโควตาอีเมลของวันนี้) กรุณาลองใหม่ภายหลังหรือติดต่อผู้ดูแล'); }
}
function saveOtp(em, purpose, code, targetUserId) {
  deleteWhere('Otp', function (r) { return isExpired(r.expires_at) || (r.email === em && r.purpose === purpose); });
  appendRow('Otp', { email: em, purpose: purpose, code_hash: sha256(code), target_user_id: targetUserId,
    expires_at: nowIso(OTP_MINUTES * 60000), attempts: '0', created_at: nowTh() });
}

API.api_verifyOtp = function (email, code, device) {
  var em = String(email || '').trim().toLowerCase();
  var row = findRow('Otp', { email: em, purpose: 'login' });
  if (!row || isExpired(row.expires_at)) throw new Error('รหัสหมดอายุ กรุณาขอรหัสใหม่');
  if (Number(row.attempts) >= OTP_MAX_ATTEMPTS) throw new Error('ลองผิดหลายครั้งเกินไป กรุณาขอรหัสใหม่');
  if (sha256(String(code || '').trim()) !== row.code_hash) {
    updateRow('Otp', { email: em, purpose: 'login' }, { attempts: String(Number(row.attempts) + 1) });
    throw new Error('รหัสไม่ถูกต้อง');
  }
  deleteRows('Otp', { email: em, purpose: 'login' });
  var emRow = findRow('Emails', { email: em });
  if (!emRow) throw new Error('ไม่พบอีเมลนี้ในระบบ');
  return startSession(emRow.user_id, String(device || '').replace(/^(LINE )+/, ''), em);
};

API.api_me = function (token) {
  var s = requireSession(token);
  return { user: userView(s.user), config: configView() };
};

API.api_logout = function (token) {
  var s = requireSession(token);
  updateRow('Sessions', { sid: s.sid }, { revoked: 'yes' });
  return {};
};

API.api_logoutAll = function (token) {
  var s = requireSession(token);
  rowsWhere('Sessions', { user_id: s.user.user_id }).forEach(function (r) {
    updateRow('Sessions', { sid: r.sid }, { revoked: 'yes' });
  });
  return {};
};

function startSession(userId, device, email) {
  var user = findRow('Users', { user_id: userId });
  if (!user || !isUserUsable(user)) throw new Error('บัญชีนี้ไม่สามารถใช้งานได้ กรุณาติดต่อเจ้าหน้าที่ภาควิชา');
  // Sessions is read on every request, so keep it small: drop this user's dead sessions, and
  // since opening from LINE logs in afresh each time, replace the previous LINE session from the
  // same kind of device rather than piling up a new row per tap.
  var fromLine = /^LINE /.test(device || '');
  deleteWhere('Sessions', function (r) {
    if (r.user_id !== userId) return false;
    return r.revoked === 'yes' || isExpired(r.expires_at) || (fromLine && r.device === device);
  });
  var token = randomHex(48);
  appendRow('Sessions', { sid: Utilities.getUuid(), user_id: userId, token_hash: sha256(token), device: String(device || '').slice(0, 80),
    created_at: nowTh(), last_used: nowTh(), expires_at: nowIso(SESSION_DAYS * 86400000), revoked: 'no', email: email || '' });
  return { token: token, user: userView(user), config: configView() };
}

function requireSession(token) {
  if (!token) throw new Error('AUTH_REQUIRED');
  var hash = sha256(token);
  var s = findRow('Sessions', { token_hash: hash });
  if (!s || s.revoked === 'yes' || isExpired(s.expires_at)) throw new Error('AUTH_REQUIRED');
  var user = findRow('Users', { user_id: s.user_id });
  if (!user || !isUserUsable(user)) throw new Error('AUTH_REQUIRED');
  // a remembered device only works while what it logged in with still exists:
  //  - email login: that email must still be on this user (delete/move the email -> signed out)
  //  - LINE login: the user needs an active LINE link and at least one email. Not one exact email,
  //    or correcting a mistyped address would lock the person out of LINE.
  var mine = rowsWhere('Emails', { user_id: s.user_id });
  if (/^LINE /.test(s.device)) {
    if (!mine.length || !findRow('LineLinks', { user_id: s.user_id, status: 'active' })) throw new Error('AUTH_REQUIRED');
  } else if (s.email && !mine.some(function (r) { return r.email === s.email; })) {
    throw new Error('AUTH_REQUIRED');
  }
  // only write last_used if it's more than 10 minutes old — saves a sheet write on almost every call
  var last = parseTh(s.last_used);
  if (!last || Date.now() - last > 10 * 60000) touchSession(s.sid);
  return { sid: s.sid, user: user, label: loginLabel(s.email, user) };
}

function touchSession(sid) {
  if (LOCKED) { updateRow('Sessions', { sid: sid }, { last_used: nowTh() }); return; }
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(50)) return; // someone is writing; the next request will record it
  try {
    delete ROW_CACHE.Sessions; // rows may have moved since we read them without the lock
    updateRow('Sessions', { sid: sid }, { last_used: nowTh() });
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
}
// after someone removes the email this device signed in with, keep the device signed in under another of their emails
function rebindSession(s) {
  var row = findRow('Sessions', { sid: s.sid }), mine = rowsWhere('Emails', { user_id: s.user.user_id });
  if (!row || !row.email || !mine.length || mine.some(function (r) { return r.email === row.email; })) return;
  updateRow('Sessions', { sid: s.sid }, { email: mine[0].email });
}

// ---------- emails ----------
function validEmail(em) { return em.length <= 120 && /^[a-z0-9][a-z0-9._%+-]*@[a-z0-9-]+(\.[a-z0-9-]+)+$/.test(em); }
// the user an email belongs to. An Emails row whose user was deleted by hand counts as free.
function userByEmail(email) {
  var row = email ? findRow('Emails', { email: String(email).trim().toLowerCase() }) : null;
  return row ? findRow('Users', { user_id: row.user_id }) : null;
}
function addEmailRow(em, userId, by) {
  deleteRows('Emails', { email: em }); // only a leftover of a deleted user can still be here
  appendRow('Emails', { email: em, user_id: userId, by: by, added_at: nowTh() });
}

// what the page shows as ผู้บันทึก / อัปโหลดโดย:
//  0. the formal name the user chose themselves (Users.display_name, set in "บัญชีของฉัน")
//  1. the university email without its domain (kanta.th@g.cmru.ac.th -> kanta.th), preferring the
//     one used for this login, else any of the user's emails on that domain
//  2. otherwise the LINE name of the user's linked LINE account
//  3. otherwise the full login email (e.g. a Gmail), otherwise the user's name
function loginLabel(email, user) {
  if (String(user.display_name || '').trim()) return String(user.display_name).trim();
  var suffix = ('@' + cfg('email_domain')).toLowerCase();
  var isUni = function (e) { return String(e).slice(-suffix.length).toLowerCase() === suffix; };
  var cur = String(email || '');
  var all = rowsWhere('Emails', { user_id: user.user_id }).map(function (r) { return String(r.email || ''); }).filter(Boolean);
  var uni = isUni(cur) ? cur : (all.filter(isUni)[0] || '');
  if (uni) return uni.slice(0, -suffix.length);
  var links = rowsWhere('LineLinks', { user_id: user.user_id }).filter(function (l) { return l.status === 'active' && l.line_name; });
  if (links.length) return links[0].line_name;
  return cur || all[0] || user.name;
}
// the owner shown on a document: the owner's current formal name if they set one (so changing it
// updates their old documents too), otherwise the label saved when the document was created
function ownerNameOf(d) {
  var u = d.owner_id ? findRow('Users', { user_id: d.owner_id }) : null;
  return (u && String(u.display_name || '').trim()) || d.owner_name;
}
function isUserUsable(user) {
  if (String(user.status || '').trim().toLowerCase() !== 'active') return false;
  if (user.valid_until && dateOnly(user.valid_until) < todayIso()) return false;
  return true;
}

// who may manage users and roles: admin and head (หัวหน้าภาควิชา)
function requireManager(s) {
  if (s.user.role !== 'admin' && s.user.role !== 'head') throw new Error('เฉพาะผู้ดูแลระบบหรือหัวหน้าภาควิชา');
}
function requireAdmin(s) {
  if (s.user.role !== 'admin') throw new Error('เฉพาะผู้ดูแลระบบเท่านั้นที่กำหนดหรือแก้ไขผู้ดูแลระบบได้');
}
// a head can manage everyone except admins (so a head cannot escalate or lock out an admin)
function guardAdminTarget(s, userId) {
  if (!userId || s.user.role === 'admin') return;
  var t = findRow('Users', { user_id: userId });
  if (t && t.role === 'admin') requireAdmin(s);
}
function userView(user) {
  var perms = String(user.perms || '').split(',').map(function (s) { return s.trim(); }).filter(Boolean);
  var emails = rowsWhere('Emails', { user_id: user.user_id }).map(function (r) { return r.email; });
  return {
    user_id: user.user_id, name: user.name, display_name: String(user.display_name || ''), role: user.role,
    isAdmin: user.role === 'admin', canManage: user.role === 'admin' || user.role === 'head', perms: perms, emails: emails
  };
}

function configView() {
  return { max_mb: Number(cfg('max_mb') || 10), max_encl: Number(cfg('max_encl') || 5), year_be: currentYearBe() };
}

// ---------- permission helper ----------
function canEditDoc(session, doc) {
  var u = session.user;
  if (u.role === 'admin' || u.role === 'head') return true;
  var perms = String(u.perms || '').split(',');
  if (perms.indexOf('edit_all') >= 0) return true;
  return doc.owner_id === u.user_id;
}
function can(session, perm) {
  var u = session.user;
  if (u.role === 'admin') return true;
  return String(u.perms || '').split(',').indexOf(perm) >= 0;
}

// ===================================================================
// Documents (สารบรรณ)
// ===================================================================
API.api_listDocs = function (token, year) {
  var s = requireSession(token);
  var years = distinctValues('Docs', 'year_be').map(Number).filter(function (y) { return y > 2400; });
  var defYear = currentYearBe(); // changes by itself on 1 January
  if (years.indexOf(defYear) < 0) years.push(defYear);
  years.sort(function (a, b) { return b - a; });
  var y = Number(year) || defYear;
  var docs = rowsWhere('Docs', { year_be: String(y) })
    .sort(function (a, b) { return seqOf(b) - seqOf(a); })
    .map(function (d) { return docView(d, s); });
  return { docs: docs, year: y, years: years };
};

function docView(d, session) {
  var files = allRows('Files').filter(function (f) { return f.doc_key === d.doc_key && f.status === 'current'; });
  var mainWord = files.filter(function (f) { return f.kind === 'word'; })[0];
  var mainPdf = files.filter(function (f) { return f.kind === 'pdf'; })[0];
  var encls = rowsWhere('Enclosures', { doc_key: d.doc_key, status: 'active' })
    .sort(function (a, b) { return Number(a.no) - Number(b.no); })
    .map(function (e) {
      var f = files.filter(function (x) { return x.encl_id === e.encl_id; })[0];
      return { encl_id: e.encl_id, no: Number(e.no), label: e.label, file: f ? fileView(f) : null };
    });
  return {
    doc_key: d.doc_key, doc_no: d.doc_no, title: d.title, to: d.to_name, date: dateOnly(d.doc_date),
    owner_id: d.owner_id, owner_name: ownerNameOf(d), status: d.status, void_reason: d.void_reason || '',
    created_at: d.created_at, updated_at: d.updated_at, year_be: Number(d.year_be),
    canEdit: d.status === 'active' && canEditDoc(session, d),
    files: { word: mainWord ? fileView(mainWord) : null, pdf: mainPdf ? fileView(mainPdf) : null },
    enclosures: encls
  };
}
function fileView(f) {
  return { file_id: f.file_id, filename: f.filename, version: Number(f.version), size: Number(f.size),
    uploaded_by: f.uploaded_by, uploaded_at: f.uploaded_at };
}
function requireDoc(key) {
  var d = findRow('Docs', { doc_key: key });
  if (!d) throw new Error('ไม่พบเอกสารนี้');
  return d;
}
function requireEditable(session, d) {
  if (d.status !== 'active') throw new Error('เอกสารนี้ถูกยกเลิกแล้ว');
  if (!canEditDoc(session, d)) throw new Error('ไม่มีสิทธิ์แก้ไขเอกสารนี้');
}

API.api_createDoc = function (token, data) {
  var s = requireSession(token);
  var title = cleanText(data && data.title, 300);
  var to = cleanText(data && data.to, 200);
  var date = cleanDate((data && data.date) || todayIso());
  if (!title || !to) throw new Error('กรุณากรอกชื่อเรื่องและเรียน');
  var yearBe = String(gregorianToBe(date));
  var row = withNextSeq(yearBe, function (seq) {
    return { doc_key: Utilities.getUuid(), doc_no: DOC_NO_PREFIX + seq, year_be: yearBe, seq: String(seq), title: title, to_name: to,
      doc_date: date, owner_id: s.user.user_id, owner_name: s.label, status: 'active', void_reason: '',
      created_at: nowTh(), updated_at: nowTh() };
  });
  return docView(row, s);
};

API.api_updateDoc = function (token, key, patch) {
  var s = requireSession(token);
  var d = requireDoc(key); requireEditable(s, d);
  var up = { updated_at: nowTh() };
  if (patch && patch.title != null) up.title = cleanText(patch.title, 300);
  if (patch && patch.to != null) up.to_name = cleanText(patch.to, 200);
  if (up.title === '' || up.to_name === '') throw new Error('กรุณากรอกชื่อเรื่องและเรียน');
  if (patch && patch.date != null) {
    up.doc_date = cleanDate(patch.date);
    // the number belongs to its year's register, so the date cannot move to another year
    if (String(gregorianToBe(up.doc_date)) !== d.year_be) throw new Error('เปลี่ยนวันที่ข้ามปีไม่ได้ เพราะเลขที่นี้เป็นของปี พ.ศ. ' + d.year_be + ' กรุณาขอเลขใหม่');
  }
  updateRow('Docs', { doc_key: key }, up);
  return docView(findRow('Docs', { doc_key: key }), s);
};

API.api_voidDoc = function (token, key, reason) {
  var s = requireSession(token);
  var d = requireDoc(key);
  if (!can(s, 'void')) throw new Error('ไม่มีสิทธิ์ยกเลิกเลข');
  if (d.status !== 'active') throw new Error('เอกสารนี้ถูกยกเลิกไปแล้ว');
  // release the number right away: the cancelled row keeps its history as "<number> (ยกเลิก)"
  // and the next new document can take the number
  updateRow('Docs', { doc_key: key }, { status: 'void', void_reason: cleanText(reason, 300), seq: '',
    doc_no: String(d.doc_no).replace(/ \(ยกเลิก\)$/, '') + ' (ยกเลิก)', updated_at: nowTh() });
  return docView(findRow('Docs', { doc_key: key }), s);
};

// ---------- main files (word/pdf) ----------
function requireUploads() { if (!UPLOADS_ENABLED) throw new Error('ระบบปิดการแนบไฟล์แล้ว'); }
API.api_uploadFile = function (token, key, kind, filename, b64) {
  var s = requireSession(token);
  requireUploads();
  var d = requireDoc(key); requireEditable(s, d);
  if (kind !== 'word' && kind !== 'pdf') throw new Error('ประเภทไฟล์ไม่ถูกต้อง');
  replaceCurrentFile(d, kind, null, filename, b64, s.label);
  return docView(findRow('Docs', { doc_key: key }), s);
};
API.api_removeFile = function (token, key, kind) {
  var s = requireSession(token);
  var d = requireDoc(key); requireEditable(s, d);
  markFileRemoved(d.doc_key, kind, null);
  updateRow('Docs', { doc_key: key }, { updated_at: nowTh() });
  return docView(findRow('Docs', { doc_key: key }), s);
};

// ---------- enclosures (สิ่งที่ส่งมาด้วย) ----------
API.api_addEnclosure = function (token, key, label, filename, b64) {
  var s = requireSession(token);
  requireUploads();
  var d = requireDoc(key); requireEditable(s, d);
  var maxEncl = Number(cfg('max_encl') || 5);
  var existing = rowsWhere('Enclosures', { doc_key: key, status: 'active' });
  if (existing.length >= maxEncl) throw new Error('เพิ่มได้ไม่เกิน ' + maxEncl + ' รายการ');
  var no = existing.length ? Math.max.apply(null, existing.map(function (e) { return Number(e.no); })) + 1 : 1;
  var encl_id = Utilities.getUuid();
  appendRow('Enclosures', { encl_id: encl_id, doc_key: key, no: String(no), label: String(label || '').trim() || 'สิ่งที่ส่งมาด้วย', status: 'active' });
  if (filename && b64) replaceCurrentFile(d, '', encl_id, filename, b64, s.label);
  updateRow('Docs', { doc_key: key }, { updated_at: nowTh() });
  return docView(findRow('Docs', { doc_key: key }), s);
};
API.api_updateEnclosure = function (token, key, enclId, label) {
  var s = requireSession(token);
  var d = requireDoc(key); requireEditable(s, d);
  updateRow('Enclosures', { encl_id: enclId }, { label: String(label || '').trim() });
  return docView(findRow('Docs', { doc_key: key }), s);
};
API.api_removeEnclosure = function (token, key, enclId) {
  var s = requireSession(token);
  var d = requireDoc(key); requireEditable(s, d);
  updateRow('Enclosures', { encl_id: enclId }, { status: 'removed' });
  markFileRemoved(key, '', enclId);
  updateRow('Docs', { doc_key: key }, { updated_at: nowTh() });
  return docView(findRow('Docs', { doc_key: key }), s);
};
API.api_replaceEnclosureFile = function (token, key, enclId, filename, b64) {
  var s = requireSession(token);
  requireUploads();
  var d = requireDoc(key); requireEditable(s, d);
  replaceCurrentFile(d, '', enclId, filename, b64, s.label);
  updateRow('Docs', { doc_key: key }, { updated_at: nowTh() });
  return docView(findRow('Docs', { doc_key: key }), s);
};

API.api_fileHistory = function (token, key) {
  var s = requireSession(token);
  requireDoc(key);
  var encls = {}; rowsWhere('Enclosures', { doc_key: key }).forEach(function (e) { encls[e.encl_id] = e.label; });
  return allRows('Files').filter(function (f) { return f.doc_key === key; })
    .sort(function (a, b) { return a.uploaded_at < b.uploaded_at ? -1 : 1; })
    .map(function (f) {
      return { file_id: f.file_id, kind: f.kind, encl_label: f.encl_id ? (encls[f.encl_id] || '') : '',
        version: Number(f.version), status: f.status, filename: f.filename, size: Number(f.size),
        uploaded_by: f.uploaded_by, uploaded_at: f.uploaded_at };
    });
};

API.api_getFile = function (token, fileId) {
  requireSession(token);
  var f = findRow('Files', { file_id: fileId });
  if (!f) throw new Error('ไม่พบไฟล์นี้');
  var blob = DriveApp.getFileById(f.drive_file_id).getBlob();
  return { base64: Utilities.base64Encode(blob.getBytes()), mime: f.mime || blob.getContentType(), name: f.filename };
};

function replaceCurrentFile(doc, kind, enclId, filename, b64, uploadedBy) {
  var folder = filesFolder();
  var bytes = Utilities.base64Decode(b64);
  var mime = guessMime(filename);
  var blob = Utilities.newBlob(bytes, mime, filename);
  var driveFile = folder.createFile(blob);
  var prevList = allRows('Files').filter(function (f) {
    return f.doc_key === doc.doc_key && f.status === 'current' && (enclId ? f.encl_id === enclId : f.kind === kind);
  });
  var version = 1;
  prevList.forEach(function (f) { version = Math.max(version, Number(f.version) + 1); updateRow('Files', { file_id: f.file_id }, { status: 'removed' }); });
  appendRow('Files', {
    file_id: Utilities.getUuid(), doc_key: doc.doc_key, kind: kind || '', encl_id: enclId || '', version: String(version),
    status: 'current', filename: filename, mime: mime, size: String(bytes.length), drive_file_id: driveFile.getId(),
    uploaded_by: uploadedBy, uploaded_at: nowTh()
  });
}
function markFileRemoved(docKey, kind, enclId) {
  allRows('Files').filter(function (f) {
    return f.doc_key === docKey && f.status === 'current' && (enclId ? f.encl_id === enclId : f.kind === kind);
  }).forEach(function (f) { updateRow('Files', { file_id: f.file_id }, { status: 'removed' }); });
}
function filesFolder() {
  var id = PropertiesService.getScriptProperties().getProperty('FILES_FOLDER_ID') || FILES_FOLDER_ID;
  if (!id) throw new Error('ยังไม่ได้ตั้งค่า FILES_FOLDER_ID');
  return DriveApp.getFolderById(id);
}
function guessMime(filename) {
  var ext = String(filename).split('.').pop().toLowerCase();
  if (ext === 'pdf') return 'application/pdf';
  if (ext === 'doc') return 'application/msword';
  if (ext === 'docx') return 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
  return 'application/octet-stream';
}

// ===================================================================
// Users (admin only)
// ===================================================================
API.api_listUsers = function (token) {
  var s = requireSession(token);
  requireManager(s);
  return allRows('Users').map(function (u) {
    var emails = rowsWhere('Emails', { user_id: u.user_id }).map(function (r) { return r.email; });
    var line = !!findRow('LineLinks', { user_id: u.user_id, status: 'active' });
    return {
      user_id: u.user_id, name: u.name, role: u.role, status: u.status, valid_until: dateOnly(u.valid_until),
      perms: String(u.perms || '').split(',').map(function (x) { return x.trim(); }).filter(Boolean),
      emails: emails, display_name: String(u.display_name || ''), line: line
    };
  });
};

// ---- LINE registration requests: approve / reject from the app (no sheet editing, user_id auto-generated) ----
API.api_listLineRequests = function (token) {
  var s = requireSession(token);
  requireManager(s);
  return allRows('LineLinks').filter(linkNeedsApproval).map(function (l) {
    var u = userByEmail(l.email);
    return { line_user_id: l.line_user_id, line_name: l.line_name, email: l.email, requested_at: l.requested_at,
      existing_user: u ? (String(u.display_name || '').trim() || u.name) : '' };
  });
};
API.api_approveLine = function (token, lineUserId, data) {
  var s = requireSession(token);
  requireManager(s);
  var link = findRow('LineLinks', { line_user_id: lineUserId });
  if (!link) throw new Error('ไม่พบคำขอนี้');
  if (!linkNeedsApproval(link)) throw new Error('คำขอนี้ถูกดำเนินการไปแล้ว กรุณารีเฟรชหน้า');
  var email = link.email;
  if (!validEmail(email)) throw new Error('อีเมลในคำขอไม่ถูกต้อง');
  var owner = userByEmail(email), userId;
  if (owner) {
    guardAdminTarget(s, owner.user_id); // linking LINE to an admin account hands over admin access: admins only
    if (!isUserUsable(owner)) throw new Error('อีเมลนี้เป็นของ ' + owner.name + ' ซึ่งปิดใช้งานหรือหมดอายุแล้ว กรุณาเปิดใช้งานผู้ใช้ก่อน');
    userId = owner.user_id; // this email already belongs to a user: just link LINE to them
  } else {
    var name = cleanText(data && data.name, 100) || link.line_name || email;
    userId = createUser(s, { name: name, role: (data && data.role) || 'teacher' });
    addEmailRow(email, userId, 'admin');
  }
  updateRow('LineLinks', { line_user_id: lineUserId }, { user_id: userId, status: 'active', updated_at: nowTh() });
  notifyRequester(email, true);
  return { ok: true };
};
API.api_rejectLine = function (token, lineUserId) {
  var s = requireSession(token);
  requireManager(s);
  var rj = findRow('LineLinks', { line_user_id: lineUserId });
  if (!rj) throw new Error('ไม่พบคำขอนี้');
  if (!linkNeedsApproval(rj)) throw new Error('คำขอนี้ถูกดำเนินการไปแล้ว กรุณารีเฟรชหน้า');
  updateRow('LineLinks', { line_user_id: lineUserId }, { status: 'rejected', updated_at: nowTh() });
  notifyRequester(rj.email, false);
  return { ok: true };
};
// ---- self-registration from the web login page (no LINE needed; LINE can be linked later) ----
API.api_webRegister = function (email, name) {
  var em = String(email || '').trim().toLowerCase();
  var nm = cleanText(name, 100);
  if (!validEmail(em)) throw new Error('รูปแบบอีเมลไม่ถูกต้อง');
  if (nm.length < 2) throw new Error('กรุณากรอกชื่อ-นามสกุล');
  var known = userByEmail(em);
  if (known && !isUserUsable(known)) throw new Error('บัญชีนี้ไม่สามารถใช้งานได้ กรุณาติดต่อเจ้าหน้าที่ภาควิชา');
  if (known) throw new Error('อีเมลนี้ลงทะเบียนไว้แล้ว กลับไปกด "ส่งรหัส OTP" เพื่อเข้าสู่ระบบได้เลย');
  var cur = findRow('Registrations', { email: em });
  if (cur && cur.status === 'pending') {
    updateRow('Registrations', { email: em }, { name: nm, updated_at: nowTh() });
    return { status: 'pending' };
  }
  if (rowsWhere('Registrations', { status: 'pending' }).length >= MAX_PENDING_REGISTRATIONS) {
    throw new Error('ขณะนี้มีคำขอรออยู่จำนวนมาก กรุณาติดต่อเจ้าหน้าที่ภาควิชา');
  }
  if (cur) updateRow('Registrations', { email: em }, { name: nm, status: 'pending', updated_at: nowTh() });
  else appendRow('Registrations', { email: em, name: nm, status: 'pending', requested_at: nowTh(), updated_at: nowTh(), user_id: '' });
  notifyAdmins('มีผู้ขอลงทะเบียนใช้งานสารบรรณใหม่ — ' + nm,
    nm + ' (' + em + ') ขอลงทะเบียนใช้งาน\nเข้าแอป แท็บ ผู้ใช้ > คำขอสมัครใช้งาน เพื่ออนุมัติ\n' + WEB_URL);
  return { status: 'pending' };
};
API.api_listRegistrations = function (token) {
  var s = requireSession(token);
  requireManager(s);
  return rowsWhere('Registrations', { status: 'pending' }).map(function (r) {
    return { email: r.email, name: r.name, requested_at: r.requested_at };
  });
};
API.api_approveRegistration = function (token, email, data) {
  var s = requireSession(token);
  requireManager(s);
  var em = String(email || '').toLowerCase();
  var reg = findRow('Registrations', { email: em });
  if (!reg) throw new Error('ไม่พบคำขอนี้');
  if (reg.status !== 'pending') throw new Error('คำขอนี้ถูกดำเนินการไปแล้ว กรุณารีเฟรชหน้า');
  var userId, have = userByEmail(em);
  if (have) {
    userId = have.user_id; // someone added this email meanwhile: just close the request
  } else {
    var name = cleanText(data && data.name, 100) || reg.name;
    userId = createUser(s, { name: name, display_name: name, role: (data && data.role) || 'teacher' });
    addEmailRow(em, userId, 'register');
  }
  updateRow('Registrations', { email: em }, { status: 'approved', user_id: userId, updated_at: nowTh() });
  queueMail(em, 'อนุมัติแล้ว — เข้าใช้สารบรรณออนไลน์ได้เลย',
      'คำขอลงทะเบียนใช้งานสารบรรณออนไลน์ของคุณได้รับการอนุมัติแล้ว\n\nเข้าสู่ระบบด้วยอีเมลนี้ที่\n' + WEB_URL +
      '\nแล้วกด "ส่งรหัส OTP"\n\nหากต้องการเข้าผ่าน LINE ให้เปิดเมนูสารบรรณใน LINE แล้วลงทะเบียนด้วยอีเมลเดียวกัน');
  return { ok: true };
};
API.api_rejectRegistration = function (token, email) {
  var s = requireSession(token);
  requireManager(s);
  var em = String(email || '').toLowerCase();
  var reg = findRow('Registrations', { email: em });
  if (!reg) throw new Error('ไม่พบคำขอนี้');
  if (reg.status !== 'pending') throw new Error('คำขอนี้ถูกดำเนินการไปแล้ว กรุณารีเฟรชหน้า');
  updateRow('Registrations', { email: em }, { status: 'rejected', updated_at: nowTh() });
  queueMail(em, 'คำขอลงทะเบียนไม่ได้รับอนุมัติ — สารบรรณออนไลน์', 'คำขอลงทะเบียนใช้งานสารบรรณออนไลน์ของคุณไม่ได้รับอนุมัติ\nกรุณาติดต่อเจ้าหน้าที่ภาควิชา');
  return { ok: true };
};
var ROLES = ['teacher', 'adjunct', 'staff', 'head', 'admin'];
var PERMS = ['edit_all', 'void', 'export'];
function createUser(s, u) {
  if (ROLES.indexOf(u.role) < 0) throw new Error('บทบาทไม่ถูกต้อง');
  if (u.role === 'admin') requireAdmin(s); // only an admin can make someone an admin
  var id = Utilities.getUuid(); // auto-generated user id
  appendRow('Users', { user_id: id, name: u.name, display_name: u.display_name || '', role: u.role, status: u.status || 'active',
    valid_until: u.valid_until || '', perms: u.perms || '', created_at: nowTh() });
  return id;
}
API.api_saveUser = function (token, data) {
  var s = requireSession(token);
  requireManager(s);
  data = data || {};
  var userId = data.user_id || '';
  guardAdminTarget(s, userId);
  if (data.role === 'admin') requireAdmin(s);
  var u = { name: cleanText(data.name, 120), role: data.role || 'teacher', status: data.status || 'active',
    valid_until: data.valid_until ? cleanDate(data.valid_until) : '',
    perms: (data.perms || []).filter(function (p) { return PERMS.indexOf(p) >= 0; }).join(',') };
  if (!u.name) throw new Error('กรุณากรอกชื่อ-สกุล');
  if (ROLES.indexOf(u.role) < 0 || ['active', 'inactive'].indexOf(u.status) < 0) throw new Error('บทบาทหรือสถานะไม่ถูกต้อง');
  var emails = [];
  (data.emails || []).forEach(function (e) {
    var em = String(e).trim().toLowerCase();
    if (!em || emails.indexOf(em) >= 0) return;
    if (!validEmail(em)) throw new Error('รูปแบบอีเมลไม่ถูกต้อง: ' + em);
    var owner = userByEmail(em);
    if (owner && owner.user_id !== userId) throw new Error('อีเมล ' + em + ' ถูกใช้โดยผู้ใช้อื่นแล้ว');
    emails.push(em);
  });
  if (!userId) {
    userId = createUser(s, u);
  } else {
    var old = findRow('Users', { user_id: userId });
    if (!old) throw new Error('ไม่พบผู้ใช้นี้');
    // never leave the system without an admin who can log in
    if (old.role === 'admin' && !(u.role === 'admin' && isUserUsable(u) && emails.length)) {
      var others = allRows('Users').some(function (x) {
        return x.user_id !== userId && x.role === 'admin' && isUserUsable(x) && findRow('Emails', { user_id: x.user_id });
      });
      if (!others) throw new Error('ต้องมีผู้ดูแลระบบที่ใช้งานได้อย่างน้อย 1 คน กรุณาตั้งผู้ดูแลคนอื่นก่อน');
    }
    updateRow('Users', { user_id: userId }, u);
  }
  // add new ones first, then remove: the user is never without an email, so their devices stay signed in
  var had = rowsWhere('Emails', { user_id: userId }).map(function (r) { return r.email; });
  emails.forEach(function (e) { if (had.indexOf(e) < 0) addEmailRow(e, userId, 'admin'); });
  deleteWhere('Emails', function (r) { return r.user_id === userId && emails.indexOf(r.email) < 0; });
  if (userId === s.user.user_id) rebindSession(s);
  return { user_id: userId };
};

API.api_listSessions = function (token, userId) {
  var s = requireSession(token);
  requireManager(s);
  guardAdminTarget(s, userId);
  return rowsWhere('Sessions', { user_id: userId, revoked: 'no' }).filter(function (r) { return !isExpired(r.expires_at); })
    .map(function (r) { return { sid: r.sid, device: r.device, current: r.sid === s.sid, last_used: r.last_used }; });
};
API.api_revokeSessions = function (token, userId, sid) {
  var s = requireSession(token);
  requireManager(s);
  guardAdminTarget(s, userId);
  rowsWhere('Sessions', { user_id: userId }).forEach(function (r) {
    if (!sid || r.sid === sid) updateRow('Sessions', { sid: r.sid }, { revoked: 'yes' });
  });
  return {};
};

// ===================================================================
// Report
// ===================================================================
API.api_exportCsv = function (token, year) {
  var s = requireSession(token);
  if (!can(s, 'export')) throw new Error('ไม่มีสิทธิ์ส่งออก CSV');
  var y = String(Number(year) || currentYearBe());
  var rows = rowsWhere('Docs', { year_be: y }).sort(function (a, b) { return seqOf(a) - seqOf(b); });
  var lines = ['เลขที่,ชื่อเรื่อง,เรียน,วันที่,ผู้บันทึก,สถานะ,เหตุผลยกเลิก'];
  rows.forEach(function (d) {
    lines.push([d.doc_no, d.title, d.to_name, dateOnly(d.doc_date), ownerNameOf(d), d.status === 'void' ? 'ยกเลิก' : 'ใช้งาน', d.void_reason || '']
      .map(csvCell).join(','));
  });
  return { text: lines.join('\r\n'), name: 'sarabun-' + y + '.csv' };
};
// a leading ' stops Excel from running a title such as =... or +... as a formula
function csvCell(v) { return '"' + String(v == null ? '' : v).replace(/^(?=[=+\-@\t\r])/, "'").replace(/"/g, '""') + '"'; }

// ===================================================================
// My account (self-service emails)
// ===================================================================
var MAX_EMAILS_PER_USER = 3;

API.api_myAccount = function (token) {
  var s = requireSession(token);
  return accountView(s.user.user_id);
};
function accountView(userId) {
  var emails = rowsWhere('Emails', { user_id: userId }).map(function (r) { return { email: r.email, by: r.by }; });
  var link = findRow('LineLinks', { user_id: userId, status: 'active' });
  var u = findRow('Users', { user_id: userId });
  return { emails: emails, max_emails: MAX_EMAILS_PER_USER, line: link ? { name: link.line_name } : null,
    display_name: u ? String(u.display_name || '') : '', name: u ? u.name : '' };
}
API.api_setDisplayName = function (token, name) {
  var s = requireSession(token);
  var n = cleanText(name, 100);
  updateRow('Users', { user_id: s.user.user_id }, { display_name: n });
  return accountView(s.user.user_id);
};
API.api_removeEmail = function (token, email) {
  var s = requireSession(token);
  var em = String(email || '').trim().toLowerCase();
  var row = findRow('Emails', { email: em, user_id: s.user.user_id });
  if (!row) throw new Error('ไม่พบอีเมลนี้ในบัญชีของคุณ');
  var all = rowsWhere('Emails', { user_id: s.user.user_id });
  if (all.length <= 1) throw new Error('ต้องมีอีเมลสำหรับเข้าสู่ระบบอย่างน้อย 1 รายการ');
  deleteRows('Emails', { email: em, user_id: s.user.user_id });
  rebindSession(s);
  return accountView(s.user.user_id);
};
API.api_addEmailRequest = function (token, email) {
  var s = requireSession(token);
  var em = String(email || '').trim().toLowerCase();
  if (!validEmail(em)) throw new Error('รูปแบบอีเมลไม่ถูกต้อง');
  if (userByEmail(em)) throw new Error('อีเมลนี้ถูกใช้แล้ว');
  var existing = rowsWhere('Emails', { user_id: s.user.user_id });
  if (existing.length >= MAX_EMAILS_PER_USER) throw new Error('เพิ่มอีเมลได้สูงสุด ' + MAX_EMAILS_PER_USER + ' รายการ');
  var prev = findRow('Otp', { email: em, purpose: 'addemail' });
  if (prev && prev.target_user_id === s.user.user_id && otpJustSent(em, 'addemail')) return {};
  var code = newOtpCode(em);
  sendOtpMail(em, 'รหัสยืนยันการเพิ่มอีเมล (สารบรรณออนไลน์)',
    'รหัสของคุณคือ ' + code + ' (ใช้ได้ภายใน ' + OTP_MINUTES + ' นาที)');
  saveOtp(em, 'addemail', code, s.user.user_id);
  return {};
};
API.api_addEmailVerify = function (token, email, code) {
  var s = requireSession(token);
  var em = String(email || '').trim().toLowerCase();
  var row = findRow('Otp', { email: em, purpose: 'addemail', target_user_id: s.user.user_id });
  if (!row || isExpired(row.expires_at)) throw new Error('รหัสหมดอายุ กรุณาขอรหัสใหม่');
  if (Number(row.attempts) >= OTP_MAX_ATTEMPTS) throw new Error('ลองผิดหลายครั้งเกินไป กรุณาขอรหัสใหม่');
  if (sha256(String(code || '').trim()) !== row.code_hash) {
    updateRow('Otp', { email: em, purpose: 'addemail', target_user_id: s.user.user_id }, { attempts: String(Number(row.attempts) + 1) });
    throw new Error('รหัสไม่ถูกต้อง');
  }
  deleteRows('Otp', { email: em, purpose: 'addemail' });
  if (userByEmail(em)) throw new Error('อีเมลนี้ถูกใช้แล้ว');
  if (rowsWhere('Emails', { user_id: s.user.user_id }).length >= MAX_EMAILS_PER_USER) throw new Error('เพิ่มอีเมลได้สูงสุด ' + MAX_EMAILS_PER_USER + ' รายการ');
  addEmailRow(em, s.user.user_id, 'self');
  return accountView(s.user.user_id);
};

// ===================================================================
// Generic sheet helpers (tiny row store on top of Google Sheets)
// ===================================================================
// ---------- per-request cache ----------
// Each web-app call is its own execution, so these start empty every request.
// Reading a whole sheet costs ~100-500 ms; with the cache each sheet is read at
// most once per request instead of once per lookup.
var ROW_CACHE = {};   // sheet name -> array of row objects
var SHEET_CACHE = {}; // sheet name -> Sheet object
var SS_CACHE = null;

function ss() {
  if (SS_CACHE) return SS_CACHE;
  var a = SpreadsheetApp.getActive();
  if (a) return (SS_CACHE = a);
  var id = SHEET_ID || PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (id) return (SS_CACHE = SpreadsheetApp.openById(id));
  throw new Error('This script is not bound to a Spreadsheet and no SHEET_ID is set. ' +
    'Either open this project via the Sheet\'s own Extensions → Apps Script menu, ' +
    'or paste the Sheet\'s ID into the SHEET_ID constant near the top of this file and re-run.');
}
function sheetFor(name) {
  if (SHEET_CACHE[name]) return SHEET_CACHE[name];
  var sh = ss().getSheetByName(name);
  if (!sh) {
    try { sh = ss().insertSheet(name); sh.appendRow(SHEETS[name]); sh.setFrozenRows(1); }
    catch (e) { sh = ss().getSheetByName(name); if (!sh) throw e; } // another request made it a moment ago
  }
  return (SHEET_CACHE[name] = sh);
}
function headerOf(name) { return SHEETS[name]; }
function allRows(name) {
  if (ROW_CACHE[name]) return ROW_CACHE[name];
  var sh = sheetFor(name), vals = sh.getDataRange().getValues();
  var header = SHEETS[name], out = [];
  var tz = ss().getSpreadsheetTimeZone();
  // a newer version of this script may have added columns at the end — add the header cells once
  if (vals[0].length < header.length || vals[0][header.length - 1] !== header[header.length - 1]) {
    sh.getRange(1, 1, 1, header.length).setValues([header]);
  }
  for (var r = 1; r < vals.length; r++) {
    var obj = {}; var blank = true;
    for (var c = 0; c < header.length; c++) {
      var v = vals[r][c];
      if (v == null) v = ''; // column added after this row was written
      if (v !== '' && v != null) blank = false;
      // Sheets sometimes auto-converts a plain "YYYY-MM-DD" or ISO datetime string we wrote into a
      // real Date cell. Re-render with both date and time so either a date-only field (first 10
      // chars) or a full timestamp (chars 11-16 = "HH:mm", used by the frontend's thTime()) still
      // comes back in the shape the frontend expects.
      obj[header[c]] = fromCell(header[c], v instanceof Date ? Utilities.formatDate(v, tz, "yyyy-MM-dd'T'HH:mm:ss") : String(v));
    }
    obj.__row = r + 1;
    if (!blank) out.push(obj);
  }
  return (ROW_CACHE[name] = out);
}
// Text people type is written with a leading ' (Sheets' own "this is plain text" mark, not part of the
// value). Without it Sheets RUNS anything starting with = as a formula — and the register forms are open
// to anyone — and turns a title such as 1/2 into a date.
var TEXT_FIELDS = { title: 1, to_name: 1, name: 1, display_name: 1, line_name: 1, owner_name: 1, void_reason: 1, device: 1,
  label: 1, filename: 1, uploaded_by: 1, email: 1 };
function toCell(field, v) {
  if (v == null) return '';
  if (typeof v !== 'string' || v === '') return v;
  return TEXT_FIELDS[field] || /^[=+\-@']/.test(v) || /^\d{4}-\d{2}-\d{2}/.test(v) ? "'" + v : v;
}
// forgive small slips in cells typed by hand: spaces, capitals
function fromCell(field, v) {
  if (v.charAt(0) === "'") v = v.slice(1);
  if (field === 'email' || field === 'status' || field === 'role') return v.trim().toLowerCase();
  if (field === 'user_id' || field === 'line_user_id' || field === 'key') return v.trim();
  return v;
}
function rowsWhere(name, match) {
  return allRows(name).filter(function (o) {
    return Object.keys(match).every(function (k) { return String(o[k]) === String(match[k]); });
  });
}
function findRow(name, match) { return rowsWhere(name, match)[0] || null; }
function appendRow(name, obj) {
  var header = headerOf(name);
  sheetFor(name).appendRow(header.map(function (h) { return toCell(h, obj[h]); }));
  delete ROW_CACHE[name]; // next read picks up the new row and its real row number
}
function updateRow(name, match, patch) {
  var sh = sheetFor(name), header = headerOf(name);
  var rows = rowsWhere(name, match);
  rows.forEach(function (row) {
    Object.keys(patch).forEach(function (k) {
      var col = header.indexOf(k);
      if (col < 0) return;
      sh.getRange(row.__row, col + 1).setValue(toCell(k, patch[k]));
      row[k] = String(patch[k]); // keep the cached copy in step, no re-read needed
    });
  });
  return rows.length;
}
function deleteWhere(name, test) {
  var sh = sheetFor(name);
  var rows = allRows(name).filter(test).sort(function (a, b) { return b.__row - a.__row; }); // bottom-up
  rows.forEach(function (row) { sh.deleteRow(row.__row); });
  if (rows.length) delete ROW_CACHE[name];
}
function deleteRows(name, match) {
  var sh = sheetFor(name);
  var rows = rowsWhere(name, match).sort(function (a, b) { return b.__row - a.__row; }); // bottom-up so row numbers stay valid
  rows.forEach(function (row) { sh.deleteRow(row.__row); });
  if (rows.length) delete ROW_CACHE[name]; // row numbers below have shifted
}
function distinctValues(name, col) {
  var seen = {}, out = [];
  allRows(name).forEach(function (r) { if (!(r[col] in seen)) { seen[r[col]] = true; out.push(r[col]); } });
  return out;
}

// ---------- Config sheet ----------
function cfg(key) {
  var row = findRow('Config', { key: key });
  return row ? row.value : (DEFAULT_CONFIG[key] != null ? DEFAULT_CONFIG[key] : '');
}

// ===================================================================
// misc utils
// ===================================================================
// local Thai clock time, for anything the page shows (created/updated/uploaded/last used)
function nowTh() { return Utilities.formatDate(new Date(), 'Asia/Bangkok', "yyyy-MM-dd'T'HH:mm:ss"); }
function parseTh(v) { return new Date(String(v || '').slice(0, 19) + '+07:00').getTime(); }
function nowIso(plusMs) { return new Date(Date.now() + (plusMs || 0)).toISOString(); }
function isExpired(iso) { return !(new Date(iso || '').getTime() >= Date.now()); } // blank or unreadable counts as expired
function dateOnly(v) { return String(v || '').slice(0, 10); }
function todayIso() { return Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd'); }
function currentYearBe() { return gregorianToBe(todayIso()); }
function cleanText(v, max) { return String(v == null ? '' : v).replace(/\s+/g, ' ').trim().slice(0, max); }
// a real YYYY-MM-DD date; a Buddhist year typed into the date box (2569-12-16) is converted
function cleanDate(v) {
  var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(v || '').trim());
  var y = m ? Number(m[1]) : 0;
  if (y >= 2400) y -= 543;
  var d = m ? new Date(Date.UTC(y, Number(m[2]) - 1, Number(m[3]))) : null;
  if (!d || y < 2000 || y > 2100 || d.getUTCMonth() !== Number(m[2]) - 1) throw new Error('วันที่ไม่ถูกต้อง');
  return d.toISOString().slice(0, 10);
}
// running number of a document, read from doc_no when the seq cell is blank (cancelled, or cleared by hand)
function seqOf(d) {
  var m = /\/(\d+)(?: \(ยกเลิก\))?$/.exec(d.doc_no);
  return Number(d.seq) || (m ? Number(m[1]) : 0);
}
function gregorianToBe(iso) {
  var y = Number(String(iso).slice(0, 4));
  return (y || new Date().getFullYear()) + 543;
}
function sha256(str) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, str, Utilities.Charset.UTF_8);
  return bytes.map(function (b) { return ('0' + (b & 0xFF).toString(16)).slice(-2); }).join('');
}
function randomHex(nChars) {
  var out = '';
  while (out.length < nChars) out += sha256(Utilities.getUuid() + Date.now() + Math.random());
  return out.slice(0, nChars);
}

// ---------- atomic running-number (per Buddhist year) ----------
// A new document takes the LOWEST number in the year that no active document holds:
//  - a number freed by deleting a row from the Docs sheet is reused
//  - a number whose document was cancelled (void) is reused; the cancelled row keeps its
//    history but is relabelled "<number> (ยกเลิก)" with no seq, so two rows never share a number
function withNextSeq(yearBe, build) {
  // doPost holds the script lock for the whole call, so choosing the number and writing the row
  // cannot overlap with another person's request.
  var held = {}, voidBy = {};
  rowsWhere('Docs', { year_be: String(yearBe) }).forEach(function (d) {
    if (d.status === 'void') { if (Number(d.seq)) voidBy[Number(d.seq)] = d; }
    else held[seqOf(d)] = true;
  });
  var n = 1;
  while (held[n]) n++;
  if (voidBy[n]) { // cancelled by an older version of this script, which left the number on the row
    updateRow('Docs', { doc_key: voidBy[n].doc_key },
      { seq: '', doc_no: voidBy[n].doc_no.replace(/ \(ยกเลิก\)$/, '') + ' (ยกเลิก)', updated_at: nowTh() });
  }
  var row = build(n);
  appendRow('Docs', row);
  return row;
}

// ===================================================================
// One-time setup — run this manually from the Apps Script editor
// ===================================================================
function setupSheetsAndConfig() {
  // write LINE_LOGIN_CHANNEL_ID / FILES_FOLDER_ID into Script Properties so you don't
  // have to add them by hand — edit the two constants near the top of this file first
  // if you need to change either value, then re-run this function.
  PropertiesService.getScriptProperties().setProperties({
    LINE_LOGIN_CHANNEL_ID: LINE_LOGIN_CHANNEL_ID,
    FILES_FOLDER_ID: FILES_FOLDER_ID
  });

  Object.keys(SHEETS).forEach(function (name) { sheetFor(name); });
  Object.keys(DEFAULT_CONFIG).forEach(function (key) {
    if (!findRow('Config', { key: key })) appendRow('Config', { key: key, value: DEFAULT_CONFIG[key] });
  });
  // seed one admin user so you're never locked out — EDIT THE EMAIL BELOW FIRST
  if (!allRows('Users').length) {
    var adminId = Utilities.getUuid();
    appendRow('Users', { user_id: adminId, name: 'ผู้ดูแลระบบ', role: 'admin', status: 'active', valid_until: '', perms: '', created_at: nowTh() });
    appendRow('Emails', { email: 'CHANGE-ME@g.cmru.ac.th', user_id: adminId, by: 'admin', added_at: nowTh() });
    Logger.log('Seeded an admin user with placeholder email CHANGE-ME@g.cmru.ac.th — edit the Emails sheet now.');
  }
  Logger.log('Sheets ready and Script Properties set. Now Deploy as a Web App. See SETUP.md.');
}
