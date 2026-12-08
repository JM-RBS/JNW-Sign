// ===== Dealer e-Sign — ไฟล์เดียว (สร้างจาก tools/bundle.py ห้ามแก้มือ) =====

// ---------- Code.gs ----------
/**
 * Dealer e-Sign — ระบบเซ็นรับทราบใบส่งของ/ใบกำกับภาษี (Google Apps Script Web App)
 *
 * ช่องเซ็นในเอกสาร
 *   ผู้ส่งสินค้า/Deliver   = ร้านค้า (Dealer) เซ็นผ่านลิงก์
 *   ผู้รับสินค้า/Receiver  = พนักงานที่เข้าระบบแล้วอัปโหลดใบนั้น (ใช้ลายเซ็นที่ลงทะเบียนไว้)
 *   ผู้มีอำนาจลงนาม        = Manager เท่านั้น (ใช้ลายเซ็นที่ Manager ลงทะเบียนไว้)
 *   วันที่ทุกช่อง          = วันที่พนักงานอัปโหลดเข้าระบบ
 *
 * รหัส admin (Manager): ตั้งที่ Script properties ชื่อ ADMIN_PASSWORD · ล็อกอินด้วยชื่อผู้ใช้ admin
 * ไฟล์ในโปรเจกต์: Code.gs (ตั้งค่า/หน้าเว็บ) · Auth.gs · Db.gs · Dealer.gs · Admin.gs · Mail.gs
 */

var CONFIG = {
  DEALER_SHEET_ID: '1LZ2tHM99V9SdKfm5WJvDXJWx0EygmPyZXsYLqJgW-58',
  DEALER_SHEET_NAME: 'WSS',
  DEALER_FIRST_ROW: 3,
  COL_CUST: 1,        // A  Cust. Code         -> ใช้ค้นหาร้าน
  COL_SG: 2,          // B  USER SG          -> ร้านค้าเข้าระบบด้วย 4 ตัวท้าย
  COL_CODE0: 3,       // C  Code 0 (วางเครดิต) -> จับคู่กับ Customer Code ใน PDF
  COL_NAME: 5,        // E  Dealer/ชื่อ/ร้านค้า
  COL_EMAIL: 9,       // I  อีเมล             -> ส่งต้นฉบับลูกค้า + แจ้งเตือน
  OVERDUE_DAYS: 3,    // ค้างเกินกี่วันถือว่า "เกินกำหนด" และส่งอีเมลเตือน
  REMIND_EVERY_DAYS: 3,
  REMIND_HOUR: 9,     // ส่งอีเมลเตือนทุกวันเวลา 9 โมง
  SESSION_HOURS: 8,
  MAX_FAIL_PER_DEVICE: 5,
  MAX_FAIL_GLOBAL: 60,
  LOCK_MINUTES: 15,
  MAX_PDF_BYTES: 15 * 1024 * 1024,
  COMPANY_NAME: 'บริษัท เจมาร์ท โมบาย จำกัด',
  BRANCH_NAME: 'สาขาโรบินสันสุรินทร์ ชั้น 2'
};

/* ============================ ติดตั้ง (รันครั้งเดียวในตัวแก้ไขสคริปต์) ============================ */

function setup() {
  var props = PropertiesService.getScriptProperties();
  if (!props.getProperty('FOLDER_ID')) {
    var root = DriveApp.createFolder('Dealer e-Sign (ห้ามแชร์)');
    props.setProperty('FOLDER_ID', root.getId());
    props.setProperty('ORIG_FOLDER_ID', root.createFolder('original').getId());
    props.setProperty('SIGNED_FOLDER_ID', root.createFolder('signed').getId());
    props.setProperty('SIG_FOLDER_ID', root.createFolder('signatures').getId());
    var ss = SpreadsheetApp.create('Dealer e-Sign DB');
    DriveApp.getFileById(ss.getId()).moveTo(root);
    ss.getSheets()[0].setName(TABLES.Invoices.name);
    props.setProperty('DB_ID', ss.getId());
  }
  ensureSchema_();
  // ตั้งเวลาส่งอีเมลเตือนทุกวัน
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'dailyReminder') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('dailyReminder').timeBased().everyDays(1).atHour(CONFIG.REMIND_HOUR).inTimezone('Asia/Bangkok').create();
  Logger.log('Setup OK. โฟลเดอร์: https://drive.google.com/drive/folders/' + props.getProperty('FOLDER_ID'));
  if (!props.getProperty('ADMIN_PASSWORD'))
    Logger.log('⚠️ ยังไม่ได้ตั้งรหัส admin: ไปที่ การตั้งค่าโปรเจ็กต์ → พร็อพเพอร์ตี้ของสคริปต์ → เพิ่ม ADMIN_PASSWORD (ตั้งกี่ตัวก็ได้)');
}

/* ============================ หน้าเว็บ ============================ */

var VERSION = '2026-12-08.3';

function doGet(e) {
  var p = (e && e.parameter) || {};
  if (p.page === 'ping') return ContentService.createTextOutput('OK · Dealer e-Sign ' + VERSION);   // ทดสอบว่าลิงก์ทำงาน
  try {
    var page = p.page === 'admin' ? 'Admin' : 'Dealer';
    var url = ScriptApp.getService().getUrl();
    if (url) try { PropertiesService.getScriptProperties().setProperty('APP_URL', url); } catch (err) {}
    var t = tpl_(page);
    t.invId = String(p.inv || '').replace(/[^A-Za-z0-9]/g, '').slice(0, 40);
    t.appUrl = url;
    t.branch = CONFIG.BRANCH_NAME;
    return t.evaluate()
      .setTitle(page === 'Admin' ? 'Dealer e-Sign — หลังบ้าน' : 'Dealer e-Sign — เซ็นรับทราบเอกสาร')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
  } catch (err) {
    return ContentService.createTextOutput('เปิดหน้าเว็บไม่สำเร็จ: ' + err.message);   // แทนหน้าขาว จะได้รู้สาเหตุ
  }
}
/** แปลงค่าเป็น JS literal ที่ปลอดภัย (ใช้ใน <?!= js_(x) ?> เท่านั้น) */
function js_(v) { return JSON.stringify(v == null ? '' : v).replace(/</g, '\\u003c').replace(/\u2028/g, '\\u2028').replace(/\u2029/g, '\\u2029'); }
/** โหมดไฟล์เดียว (dist/Code.gs): หน้าเว็บฝังอยู่ในตัวแปร HTML_ / โหมดหลายไฟล์: อ่านจากไฟล์ .html */
function tpl_(name) { return (typeof HTML_ !== 'undefined') ? HtmlService.createTemplate(HTML_[name]) : HtmlService.createTemplateFromFile(name); }
function include_(name) { return (typeof HTML_ !== 'undefined') ? HTML_[name] : HtmlService.createHtmlOutputFromFile(name).getContent(); }
function appUrl_() { return PropertiesService.getScriptProperties().getProperty('APP_URL') || ScriptApp.getService().getUrl() || ''; }

// ---------- Db.gs ----------
/* ============================ ฐานข้อมูล (Google Sheet แยกต่างหาก) ============================ */

var TABLES = {
  Invoices: { name: 'Invoices', headers: ['id', 'invoiceNo', 'customerCode', 'dealerSg', 'dealerName', 'docDate', 'total', 'pages',
    'fileName', 'originalFileId', 'preparedFileId', 'signedFileId', 'customerFileId', 'signatureFileId', 'status',
    'uploadedAt', 'uploadDate', 'uploadedBy', 'uploadedByName', 'managerName', 'viewedAt', 'signedAt',
    'pageLabelsJson', 'anchorsJson', 'signedSha256', 'signerInfo',
    'emailTo', 'emailStatus', 'emailedAt', 'reminderCount', 'lastReminderAt', 'printedAt', 'printCount'] },
  Users: { name: 'Users', headers: ['username', 'role', 'salt', 'passHash', 'mustChangePassword', 'active',
    'fullName', 'position', 'signatureFileId', 'registeredAt', 'createdAt', 'lastLoginAt'] },
  AuditLog: { name: 'AuditLog', headers: ['time', 'actor', 'action', 'refId', 'detail'] },
  MailLog: { name: 'MailLog', headers: ['time', 'type', 'to', 'invoiceIds', 'status', 'detail'] }
};
var STATUS = { NEW: 'NEW', SIGNED: 'SIGNED' };

function db_() { return SpreadsheetApp.openById(prop_('DB_ID')); }

/** สร้างแท็บ/คอลัมน์ที่ขาดให้อัตโนมัติ (อัปเดตเวอร์ชันได้โดยไม่ต้องย้ายข้อมูล) */
function ensureSchema_() {
  var ss = db_();
  Object.keys(TABLES).forEach(function (k) {
    var t = TABLES[k], sh = ss.getSheetByName(t.name) || ss.insertSheet(t.name);
    var cur = sh.getLastRow() ? sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0].filter(String) : [];
    var missing = t.headers.filter(function (h) { return cur.indexOf(h) < 0; });
    if (missing.length) sh.getRange(1, cur.length + 1, 1, missing.length).setValues([missing]).setFontWeight('bold');
    sh.setFrozenRows(1);
  });
}

function sheet_(table) { return db_().getSheetByName(TABLES[table].name); }
function headerMap_(sh) {
  var h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0], m = {};
  h.forEach(function (x, i) { if (x) m[x] = i; }); return { list: h, map: m };
}
function readTable_(table) {
  var sh = sheet_(table); if (!sh || sh.getLastRow() < 2) return [];
  var hm = headerMap_(sh), data = sh.getRange(2, 1, sh.getLastRow() - 1, hm.list.length).getValues();
  return data.filter(function (r) { return r[0] !== ''; }).map(function (r) {
    var o = {}; hm.list.forEach(function (h, i) { if (h) o[h] = r[i] instanceof Date ? r[i].toISOString() : String(r[i]); }); return o;
  });
}
function appendRow_(table, obj) {
  var sh = sheet_(table), hm = headerMap_(sh);
  sh.getRange(sh.getLastRow() + 1, 1, 1, hm.list.length).setNumberFormat('@')
    .setValues([hm.list.map(function (h) { return obj[h] == null ? '' : String(obj[h]); })]);
}
/** แก้แถวที่คอลัมน์แรก (key) ตรงกับ id */
function updateRow_(table, id, patch) {
  var sh = sheet_(table), hm = headerMap_(sh), n = sh.getLastRow() - 1; if (n < 1) return false;
  var keys = sh.getRange(2, 1, n, 1).getValues();
  for (var i = 0; i < keys.length; i++) if (String(keys[i][0]) === String(id)) {
    var rng = sh.getRange(i + 2, 1, 1, hm.list.length), vals = rng.getValues()[0];
    Object.keys(patch).forEach(function (k) { if (k in hm.map) vals[hm.map[k]] = patch[k] == null ? '' : String(patch[k]); });
    rng.setNumberFormat('@').setValues([vals]); return true;
  }
  return false;
}
function deleteRow_(table, id) {
  var sh = sheet_(table), n = sh.getLastRow() - 1; if (n < 1) return false;
  var keys = sh.getRange(2, 1, n, 1).getValues();
  for (var i = 0; i < keys.length; i++) if (String(keys[i][0]) === String(id)) { sh.deleteRow(i + 2); return true; }
  return false;
}
function getInvoice_(id) { return readTable_('Invoices').filter(function (r) { return r.id === String(id); })[0]; }
function audit_(actor, action, id, detail) { try { appendRow_('AuditLog', { time: nowIso_(), actor: actor, action: action, refId: id, detail: detail }); } catch (e) {} }

/* ---------- ร้านค้าจากชีต WSS ---------- */
function getDealers_() {
  var cache = CacheService.getScriptCache(), c = cache.get('dealers'); if (c) return JSON.parse(c);
  var sh = SpreadsheetApp.openById(CONFIG.DEALER_SHEET_ID).getSheetByName(CONFIG.DEALER_SHEET_NAME);
  var n = sh.getLastRow() - CONFIG.DEALER_FIRST_ROW + 1; if (n <= 0) return [];
  var width = Math.max(CONFIG.COL_SG, CONFIG.COL_CODE0, CONFIG.COL_NAME, CONFIG.COL_EMAIL);
  var list = sh.getRange(CONFIG.DEALER_FIRST_ROW, 1, n, width).getDisplayValues().map(function (v) {
    return {
      cust: String(v[CONFIG.COL_CUST - 1]).trim(),
      sg: String(v[CONFIG.COL_SG - 1]).trim().toUpperCase(),
      code0s: String(v[CONFIG.COL_CODE0 - 1]).split(/[\s,\/]+/).map(function (x) { return x.replace(/\D/g, ''); }).filter(String),
      name: String(v[CONFIG.COL_NAME - 1]).trim(),
      emails: String(v[CONFIG.COL_EMAIL - 1]).split(/[\s,;]+/).filter(function (e) { return /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(e); })
    };
  }).filter(function (d) { return d.sg.length >= 4; });
  cache.put('dealers', JSON.stringify(list), 300);
  return list;
}
function findDealerBySg_(sg) { return getDealers_().filter(function (d) { return d.sg === sg; })[0]; }
function findDealerByCode0_(code) { return getDealers_().filter(function (d) { return d.code0s.indexOf(code) >= 0; })[0]; }

/* ---------- ทั่วไป ---------- */
function prop_(k) { var v = PropertiesService.getScriptProperties().getProperty(k); if (!v) throw new Error('ยังไม่ได้รัน setup()'); return v; }
function nowIso_() { return Utilities.formatDate(new Date(), 'Asia/Bangkok', "yyyy-MM-dd'T'HH:mm:ss"); }
function todayTh_() { return Utilities.formatDate(new Date(), 'Asia/Bangkok', 'dd/MM/yyyy'); }
function daysSince_(iso) { if (!iso) return 0; return (Date.now() - new Date(iso + '+07:00').getTime()) / 86400000; }
function sha256Hex_(input) {
  var d = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, input);
  return d.map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('');
}
function isPdf_(bytes) { return Utilities.newBlob(bytes.slice(0, 5)).getDataAsString() === '%PDF-'; }
function isPng_(bytes) { return bytes.length > 8 && (bytes[1] & 255) === 0x50 && (bytes[2] & 255) === 0x4E && (bytes[3] & 255) === 0x47; }
function fileB64_(id) { return Utilities.base64Encode(DriveApp.getFileById(id).getBlob().getBytes()); }
function cleanId_(s) { return String(s || 'anon').replace(/[^A-Za-z0-9-]/g, '').slice(0, 64) || 'anon'; }

// ---------- Auth.gs ----------
/* ============================ การเข้าระบบ / สิทธิ์ ============================ */

/* ---------- ร้านค้า: ค้นหาร้าน -> ใส่ 4 ตัวท้าย USER SG ---------- */

/** ค้นหาร้าน (ชื่อร้าน / ชื่อเจ้าของ / Cust. Code) — คืนเฉพาะชื่อร้านและรหัสที่ปิดบังแล้ว */
function dealerSearch(q) {
  q = String(q || '').trim().toLowerCase();
  if (q.length < 2) return [];
  return getDealers_().filter(function (d) {
    return d.name.toLowerCase().indexOf(q) >= 0 || d.cust.indexOf(q) >= 0 || d.code0s.some(function (c) { return c.indexOf(q) >= 0; });
  }).slice(0, 15).map(function (d) { return { key: dealerKey_(d.sg), name: d.name, sgMasked: maskSg_(d.sg) }; });
}

function dealerLogin(key, pin, deviceId) {
  pin = String(pin || '').trim();
  deviceId = cleanId_(deviceId);
  var d = getDealers_().filter(function (x) { return dealerKey_(x.sg) === String(key); })[0];
  if (!d) throw new Error('ไม่พบร้านค้า กรุณาค้นหาใหม่');
  var lockKey = 'dealer_' + dealerKey_(d.sg);
  checkLock_(lockKey, deviceId);
  if (!/^\d{4}$/.test(pin) || d.sg.slice(-4) !== pin) {
    var left = registerFail_(lockKey, deviceId);
    audit_('dealer:' + d.sg, 'login-fail', '', deviceId);
    throw new Error(left > 0 ? 'รหัส 4 ตัวท้าย USER SG ไม่ถูกต้อง (เหลือโอกาสอีก ' + left + ' ครั้ง)'
                             : 'ใส่รหัสผิดเกินกำหนด กรุณารอ ' + CONFIG.LOCK_MINUTES + ' นาทีแล้วลองใหม่');
  }
  clearFail_(lockKey, deviceId);
  audit_('dealer:' + d.sg, 'login', '', '');
  return { token: newSession_({ role: 'dealer', sg: d.sg }), name: d.name, sgMasked: maskSg_(d.sg) };
}

/* ---------- พนักงาน / Manager ---------- */
var ADMIN_USER = 'admin';

function staffLogin(username, password, deviceId) {
  username = String(username || '').trim().toLowerCase();
  deviceId = cleanId_(deviceId);
  checkLock_('staff', deviceId);
  var u = readTable_('Users').filter(function (x) { return x.username === username; })[0];
  var adminPw = PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD');
  var passOk;
  if (username === ADMIN_USER && adminPw) {
    // บัญชี admin (Manager) ใช้รหัสจาก Script properties — เปลี่ยนค่าแล้วมีผลทันที
    passOk = sha256Hex_('adm|' + String(password || '')) === sha256Hex_('adm|' + adminPw);
    if (passOk && (!u || u.role !== 'MANAGER' || u.active !== 'TRUE')) {
      upsertUser_(ADMIN_USER, 'MANAGER', Utilities.getUuid(), false);
      u = readTable_('Users').filter(function (x) { return x.username === ADMIN_USER; })[0];
    }
  } else {
    passOk = !!u && hashPw_(u.salt, password) === u.passHash;
  }
  if (!u || u.active !== 'TRUE' || !passOk) {
    var left = registerFail_('staff', deviceId);
    throw new Error(left > 0 ? 'ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง (เหลือโอกาสอีก ' + left + ' ครั้ง)' : 'ใส่รหัสผิดเกินกำหนด กรุณารอ ' + CONFIG.LOCK_MINUTES + ' นาที');
  }
  clearFail_('staff', deviceId);
  updateRow_('Users', u.username, { lastLoginAt: nowIso_() });
  audit_(u.username, 'login', '', u.role);
  return { token: newSession_({ role: u.role === 'MANAGER' ? 'manager' : 'staff', username: u.username }), me: publicUser_(u) };
}

/** ข้อมูลผู้ใช้ปัจจุบัน (ใช้ตรวจว่าต้องลงทะเบียนลายเซ็น/เปลี่ยนรหัสผ่านหรือยัง) */
function staffMe(token) { return publicUser_(currentUser_(requireSession_(token, ['staff', 'manager']))); }

/** ลงทะเบียนครั้งแรก: ชื่อ-สกุล, ตำแหน่ง, ลายเซ็น (PNG ที่รวมชื่อ/ตำแหน่งไว้ใต้ลายเซ็น) และรหัสผ่านใหม่ (ถ้าต้องเปลี่ยน) */
function staffRegister(token, fullName, position, signaturePngB64, newPassword) {
  var s = requireSession_(token, ['staff', 'manager']);
  var u = currentUser_(s);
  fullName = String(fullName || '').trim().slice(0, 80); position = String(position || '').trim().slice(0, 60);
  if (fullName.length < 3) throw new Error('กรุณากรอกชื่อ-นามสกุล');
  if (position.length < 2) throw new Error('กรุณากรอกตำแหน่ง');
  var png = Utilities.base64Decode(signaturePngB64 || '');
  if (!isPng_(png) || png.length > 2 * 1024 * 1024) throw new Error('ลายเซ็นไม่ถูกต้อง');
  var patch = { fullName: fullName, position: position, registeredAt: nowIso_() };
  if (u.mustChangePassword === 'TRUE' || newPassword) {
    if (!String(newPassword || '')) throw new Error('กรุณาตั้งรหัสผ่านใหม่');
    patch.salt = Utilities.getUuid(); patch.passHash = hashPw_(patch.salt, newPassword); patch.mustChangePassword = 'FALSE';
  }
  var f = DriveApp.getFolderById(prop_('SIG_FOLDER_ID')).createFile(Utilities.newBlob(png, 'image/png', u.username + '_' + Date.now() + '.png'));
  if (u.signatureFileId) try { DriveApp.getFileById(u.signatureFileId).setTrashed(true); } catch (e) {}
  patch.signatureFileId = f.getId();
  updateRow_('Users', u.username, patch);
  audit_(u.username, 'register-signature', '', fullName + ' / ' + position);
  return staffMe(token);
}

function currentUser_(s) {
  var u = readTable_('Users').filter(function (x) { return x.username === s.username; })[0];
  if (!u || u.active !== 'TRUE') throw new Error('SESSION_EXPIRED');
  return u;
}
function publicUser_(u) {
  return { username: u.username, role: u.role, fullName: u.fullName, position: u.position, active: u.active === 'TRUE',
    registered: !!u.signatureFileId, mustChangePassword: u.mustChangePassword === 'TRUE', registeredAt: u.registeredAt, lastLoginAt: u.lastLoginAt };
}
function upsertUser_(username, role, password, mustChange) {
  username = String(username || '').trim().toLowerCase();
  if (!/^[a-z0-9._-]{3,30}$/.test(username)) throw new Error('ชื่อผู้ใช้ใช้ได้เฉพาะ a-z 0-9 . _ - (3-30 ตัว)');
  var salt = Utilities.getUuid(), hash = hashPw_(salt, password);
  var exists = readTable_('Users').some(function (x) { return x.username === username; });
  var patch = { role: role, salt: salt, passHash: hash, mustChangePassword: mustChange ? 'TRUE' : 'FALSE', active: 'TRUE' };
  if (exists) updateRow_('Users', username, patch);
  else { patch.username = username; patch.createdAt = nowIso_(); appendRow_('Users', patch); }
}
function hashPw_(salt, pw) { var h = String(salt) + '|' + String(pw || ''); for (var i = 0; i < 300; i++) h = sha256Hex_(salt + h); return h; }

/* ---------- Session / กันเดารหัส ---------- */
function newSession_(data) {
  var token = Utilities.getUuid() + Utilities.getUuid();
  data.exp = Date.now() + CONFIG.SESSION_HOURS * 3600 * 1000;
  CacheService.getScriptCache().put('s_' + token, JSON.stringify(data), Math.min(CONFIG.SESSION_HOURS * 3600, 21600));
  return token;
}
function requireSession_(token, roles) {
  roles = [].concat(roles);
  var c = token && CacheService.getScriptCache().get('s_' + String(token)), s = c && JSON.parse(c);
  if (!s || roles.indexOf(s.role) < 0 || s.exp < Date.now()) throw new Error('SESSION_EXPIRED');
  return s;
}
function logout(token) { if (token) CacheService.getScriptCache().remove('s_' + String(token)); return true; }

function checkLock_(scope, deviceId) {
  var c = CacheService.getScriptCache();
  if (Number(c.get('f_' + scope + '_' + deviceId) || 0) >= CONFIG.MAX_FAIL_PER_DEVICE ||
      Number(c.get('f_' + scope) || 0) >= CONFIG.MAX_FAIL_PER_DEVICE * 3 ||
      Number(c.get('f_all') || 0) >= CONFIG.MAX_FAIL_GLOBAL)
    throw new Error('ใส่รหัสผิดเกินกำหนด กรุณารอ ' + CONFIG.LOCK_MINUTES + ' นาทีแล้วลองใหม่');
}
/** นับครั้งที่ผิด (ต่อเครื่อง, ต่อร้าน, ทั้งระบบ) คืนจำนวนครั้งที่เหลือ */
function registerFail_(scope, deviceId) {
  var c = CacheService.getScriptCache(), ttl = CONFIG.LOCK_MINUTES * 60, n = 0;
  ['f_' + scope + '_' + deviceId, 'f_' + scope, 'f_all'].forEach(function (k, i) {
    var v = Number(c.get(k) || 0) + 1; c.put(k, String(v), ttl); if (i === 0) n = v;
  });
  Utilities.sleep(700);
  return Math.max(0, CONFIG.MAX_FAIL_PER_DEVICE - n);
}
function clearFail_(scope, deviceId) { CacheService.getScriptCache().remove('f_' + scope + '_' + deviceId); }
function dealerKey_(sg) { return sha256Hex_(prop_('FOLDER_ID') + '|' + sg).slice(0, 16); }
function maskSg_(sg) { return sg.length > 4 ? sg.slice(0, -4) + 'XXXX' : 'XXXX'; }

// ---------- Dealer.gs ----------
/* ============================ ร้านค้า (Dealer) ============================ */

function dealerListInvoices(token) {
  var s = requireSession_(token, 'dealer'), dealer = findDealerBySg_(s.sg);
  var codes = dealer ? dealer.code0s : [];
  var rows = readTable_('Invoices').filter(function (r) { return codes.indexOf(r.customerCode) >= 0; });
  rows.sort(sortInvoices_);
  return { name: dealer ? dealer.name : '', invoices: rows.map(publicInvoice_) };
}

function dealerOpenInvoice(token, id) {
  var s = requireSession_(token, 'dealer'), r = getOwnedInvoice_(s, id);
  if (!r.viewedAt) updateRow_('Invoices', r.id, { viewedAt: nowIso_() });
  var signed = r.status === STATUS.SIGNED;
  return {
    invoice: publicInvoice_(r),
    // ก่อนเซ็น: ไฟล์ที่พนักงาน+Manager เซ็นแล้ว / หลังเซ็น: เฉพาะหน้า "ต้นฉบับลูกค้า"
    pdfBase64: fileB64_(signed ? (r.customerFileId || r.signedFileId) : r.preparedFileId),
    anchors: signed ? [] : JSON.parse(r.anchorsJson || '[]').filter(function (a) { return a.role === 'deliver'; }),
    pageLabels: JSON.parse(r.pageLabelsJson || '[]')
  };
}

/** รับไฟล์ที่ร้านค้าเซ็นแล้ว + ไฟล์เฉพาะหน้าต้นฉบับลูกค้า -> บันทึก แล้วส่งอีเมลต้นฉบับลูกค้าทันที */
function dealerSubmitSigned(token, id, signedPdfB64, customerPdfB64, signaturePngB64, clientInfo) {
  var s = requireSession_(token, 'dealer');
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  var r;
  try {
    r = getOwnedInvoice_(s, id);
    if (r.status === STATUS.SIGNED) throw new Error('เอกสารนี้เซ็นไปแล้ว');
    var pdf = Utilities.base64Decode(signedPdfB64), cust = Utilities.base64Decode(customerPdfB64), sig = Utilities.base64Decode(signaturePngB64);
    [pdf, cust].forEach(function (b) { if (b.length > CONFIG.MAX_PDF_BYTES || !isPdf_(b)) throw new Error('ไฟล์ไม่ถูกต้อง'); });
    if (!isPng_(sig) || sig.length > 2 * 1024 * 1024) throw new Error('ลายเซ็นไม่ถูกต้อง');
    if (pdf.length < DriveApp.getFileById(r.preparedFileId).getSize() * 0.9) throw new Error('ไฟล์ที่เซ็นไม่สมบูรณ์');

    var folder = DriveApp.getFolderById(prop_('SIGNED_FOLDER_ID'));
    var base = (r.invoiceNo || r.id) + '_' + Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyyMMdd-HHmmss');
    var fSigned = folder.createFile(Utilities.newBlob(pdf, 'application/pdf', base + '_signed.pdf'));
    var fCust = folder.createFile(Utilities.newBlob(cust, 'application/pdf', 'INV_' + (r.invoiceNo || r.id) + '_ต้นฉบับลูกค้า.pdf'));
    var fSig = folder.createFile(Utilities.newBlob(sig, 'image/png', base + '_dealer_signature.png'));
    updateRow_('Invoices', r.id, {
      status: STATUS.SIGNED, signedFileId: fSigned.getId(), customerFileId: fCust.getId(), signatureFileId: fSig.getId(),
      signedAt: nowIso_(), signedSha256: sha256Hex_(pdf),
      signerInfo: JSON.stringify({ sg: s.sg, ua: String((clientInfo || {}).ua || '').slice(0, 300) })
    });
    audit_('dealer:' + s.sg, 'sign', r.id, r.invoiceNo);
  } finally { lock.releaseLock(); }
  var mail = sendCustomerCopy_(getInvoice_(r.id));   // ส่งอีเมลทันที
  return { ok: true, email: mail };
}

function getOwnedInvoice_(s, id) {
  var dealer = findDealerBySg_(s.sg), r = getInvoice_(id);
  if (!r || !dealer || dealer.code0s.indexOf(r.customerCode) < 0) throw new Error('ไม่พบเอกสาร หรือคุณไม่มีสิทธิ์เข้าถึง');
  return r;
}

function publicInvoice_(r) {
  var age = daysSince_(r.uploadedAt);
  return { id: r.id, invoiceNo: r.invoiceNo, customerCode: r.customerCode, dealerName: r.dealerName, dealerSg: r.dealerSg,
    dealerFound: !!r.dealerSg, docDate: r.docDate, total: r.total, pages: r.pages, fileName: r.fileName, status: r.status,
    uploadedAt: r.uploadedAt, uploadDate: r.uploadDate, uploadedByName: r.uploadedByName, viewedAt: r.viewedAt, signedAt: r.signedAt,
    ageDays: Math.floor(age), overdue: r.status === STATUS.NEW && age >= CONFIG.OVERDUE_DAYS,
    emailTo: r.emailTo, emailStatus: r.emailStatus, emailedAt: r.emailedAt, reminderCount: Number(r.reminderCount) || 0,
    lastReminderAt: r.lastReminderAt, printedAt: r.printedAt, printCount: Number(r.printCount) || 0 };
}

function sortInvoices_(a, b) {
  if (a.status !== b.status) return a.status === STATUS.NEW ? -1 : 1;   // ยังไม่รับทราบ อยู่บนสุด
  return String(b.uploadedAt).localeCompare(String(a.uploadedAt));      // ใหม่ล่าสุดก่อน
}

// ---------- Admin.gs ----------
/* ============================ หลังบ้าน (พนักงาน / Manager) ============================ */

var STAFF_ROLES = ['staff', 'manager'];

/** ข้อมูลที่หน้าอัปโหลดต้องใช้: ลายเซ็นพนักงาน (Receiver) + ลายเซ็น Manager (ผู้มีอำนาจลงนาม) + วันที่วันนี้ */
function adminUploadContext(token) {
  var me = currentUser_(requireSession_(token, STAFF_ROLES));
  if (!me.signatureFileId) throw new Error('กรุณาลงทะเบียนลายเซ็นก่อนอัปโหลด');
  var mgr = activeManager_();
  if (!mgr) throw new Error('Manager ยังไม่ได้ลงทะเบียนลายเซ็น — อัปโหลดไม่ได้จนกว่า Manager จะลงทะเบียน');
  return { today: todayTh_(), receiverPng: fileB64_(me.signatureFileId), managerPng: fileB64_(mgr.signatureFileId),
    me: publicUser_(me), manager: { fullName: mgr.fullName, position: mgr.position } };
}
function activeManager_() {
  return readTable_('Users').filter(function (u) { return u.role === 'MANAGER' && u.active === 'TRUE' && u.signatureFileId; })
    .sort(function (a, b) { return String(b.registeredAt).localeCompare(String(a.registeredAt)); })[0];
}

/**
 * อัปโหลด: originalB64 = ไฟล์เดิม, preparedB64 = ไฟล์ที่วางลายเซ็นพนักงาน + Manager + วันที่ (ทำในเบราว์เซอร์)
 * meta = ข้อมูลที่อ่านจาก PDF (pdf.js)
 */
function adminUpload(token, fileName, originalB64, preparedB64, meta, uploadDate) {
  var me = currentUser_(requireSession_(token, STAFF_ROLES));
  if (!me.signatureFileId) throw new Error('กรุณาลงทะเบียนลายเซ็นก่อนอัปโหลด');
  var mgr = activeManager_(); if (!mgr) throw new Error('Manager ยังไม่ได้ลงทะเบียนลายเซ็น');
  if (uploadDate !== todayTh_()) throw new Error('วันที่ไม่ตรงกับวันนี้ กรุณารีเฟรชหน้าแล้วอัปโหลดใหม่');
  var orig = Utilities.base64Decode(originalB64), prep = Utilities.base64Decode(preparedB64);
  [orig, prep].forEach(function (b) { if (b.length > CONFIG.MAX_PDF_BYTES) throw new Error('ไฟล์ใหญ่เกิน 15MB'); if (!isPdf_(b)) throw new Error('ไฟล์ไม่ใช่ PDF'); });
  meta = meta || {};
  var codes = (meta.customerCodes || []).map(String);
  if (codes.length !== 1) throw new Error(codes.length ? 'พบ Customer Code มากกว่า 1 รหัสในไฟล์เดียว กรุณาแยกไฟล์' : 'ไม่พบ "รหัสลูกค้า / Customer Code" ในไฟล์');
  var anchors = sanitizeAnchors_(meta.anchors || []);
  ['deliver', 'receiver', 'manager'].forEach(function (role) {
    if (!anchors.some(function (a) { return a.role === role; })) throw new Error('ไม่พบช่องเซ็น "' + ({ deliver: 'ผู้ส่งสินค้า/Deliver', receiver: 'ผู้รับสินค้า/Receiver', manager: 'ผู้มีอำนาจลงนาม' })[role] + '" ในไฟล์');
  });
  var code = codes[0], invoiceNo = String(meta.invoiceNo || '').replace(/[^0-9A-Za-z-]/g, '');

  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var dup = invoiceNo && readTable_('Invoices').filter(function (r) { return r.invoiceNo === invoiceNo; })[0];
    if (dup) throw new Error('เลขที่เอกสาร ' + invoiceNo + ' อัปโหลดแล้ว (' + (dup.status === STATUS.SIGNED ? 'เซ็นแล้ว' : 'รอเซ็น') + ')');
    var dealer = findDealerByCode0_(code);
    var id = Utilities.getUuid().replace(/-/g, '');
    var safe = String(fileName || 'invoice.pdf').replace(/[\\\/:*?"<>|]/g, '_').slice(0, 120);
    var fo = DriveApp.getFolderById(prop_('ORIG_FOLDER_ID'));
    var fOrig = fo.createFile(Utilities.newBlob(orig, 'application/pdf', (invoiceNo || id) + '_original_' + safe));
    var fPrep = fo.createFile(Utilities.newBlob(prep, 'application/pdf', (invoiceNo || id) + '_prepared.pdf'));
    var row = {
      id: id, invoiceNo: invoiceNo, customerCode: code, dealerSg: dealer ? dealer.sg : '', dealerName: dealer ? dealer.name : '',
      docDate: String(meta.docDate || '').slice(0, 20), total: String(meta.total || '').slice(0, 30), pages: Number(meta.pages) || '',
      fileName: safe, originalFileId: fOrig.getId(), preparedFileId: fPrep.getId(), status: STATUS.NEW,
      uploadedAt: nowIso_(), uploadDate: uploadDate, uploadedBy: me.username, uploadedByName: me.fullName, managerName: mgr.fullName,
      pageLabelsJson: JSON.stringify((meta.pageLabels || []).map(function (x) { return String(x).slice(0, 40); })),
      anchorsJson: JSON.stringify(anchors), reminderCount: 0, printCount: 0
    };
    appendRow_('Invoices', row);
    audit_(me.username, 'upload', id, invoiceNo + ' ' + code);
    return { invoice: publicInvoice_(row), dealerFound: !!dealer };
  } finally { lock.releaseLock(); }
}

function adminListInvoices(token) {
  requireSession_(token, STAFF_ROLES);
  var rows = readTable_('Invoices'); rows.sort(sortInvoices_);
  return rows.map(publicInvoice_);
}

/** สรุปรายร้าน: ทั้งหมด / เซ็นแล้ว / ยังไม่เซ็น / เกิน 3 วัน / อัปโหลดล่าสุด */
function adminDashboard(token) {
  requireSession_(token, STAFF_ROLES);
  var inv = readTable_('Invoices').map(publicInvoice_), shops = {};
  inv.forEach(function (i) {
    var k = i.customerCode, s = shops[k] || (shops[k] = { customerCode: k, dealerName: i.dealerName || '(ไม่พบร้านค้าใน Col C)', dealerFound: i.dealerFound,
      total: 0, signed: 0, pending: 0, overdue: 0, lastUploadAt: '', lastSignedAt: '', oldestPendingDays: 0 });
    s.total++;
    if (i.status === STATUS.SIGNED) { s.signed++; if (i.signedAt > s.lastSignedAt) s.lastSignedAt = i.signedAt; }
    else { s.pending++; if (i.overdue) s.overdue++; s.oldestPendingDays = Math.max(s.oldestPendingDays, i.ageDays); }
    if (i.uploadedAt > s.lastUploadAt) s.lastUploadAt = i.uploadedAt;
  });
  var today = nowIso_().slice(0, 10);
  var list = Object.keys(shops).map(function (k) { return shops[k]; });
  list.sort(function (a, b) { return b.overdue - a.overdue || b.pending - a.pending || String(b.lastUploadAt).localeCompare(a.lastUploadAt); });
  return {
    totals: { total: inv.length, signed: inv.filter(function (i) { return i.status === STATUS.SIGNED; }).length,
      pending: inv.filter(function (i) { return i.status === STATUS.NEW; }).length,
      overdue: inv.filter(function (i) { return i.overdue; }).length,
      uploadedToday: inv.filter(function (i) { return String(i.uploadedAt).slice(0, 10) === today; }).length,
      toPrint: inv.filter(function (i) { return i.status === STATUS.SIGNED && !i.printCount; }).length },
    shops: list, overdueDays: CONFIG.OVERDUE_DAYS
  };
}

/** ไฟล์ PDF สำหรับดาวน์โหลด/พิมพ์ — which: original | prepared | signed | customer */
function adminGetPdf(token, id, which) {
  requireSession_(token, STAFF_ROLES);
  var r = getInvoice_(id); if (!r) throw new Error('ไม่พบเอกสาร');
  var fid = { original: r.originalFileId, prepared: r.preparedFileId, signed: r.signedFileId, customer: r.customerFileId }[which];
  if (!fid) throw new Error('ยังไม่มีไฟล์นี้');
  return { name: 'INV_' + (r.invoiceNo || r.id) + '_' + which + '.pdf', base64: fileB64_(fid), pageLabels: JSON.parse(r.pageLabelsJson || '[]'), invoiceNo: r.invoiceNo };
}
function adminMarkPrinted(token, ids) {
  var s = requireSession_(token, STAFF_ROLES);
  [].concat(ids).forEach(function (id) {
    var r = getInvoice_(id); if (!r) return;
    updateRow_('Invoices', id, { printedAt: nowIso_(), printCount: (Number(r.printCount) || 0) + 1 });
  });
  audit_(s.username, 'print', [].concat(ids).join(','), '');
  return true;
}
function adminResendEmail(token, id) {
  var s = requireSession_(token, STAFF_ROLES), r = getInvoice_(id);
  if (!r || r.status !== STATUS.SIGNED) throw new Error('ส่งได้เฉพาะเอกสารที่เซ็นแล้ว');
  audit_(s.username, 'resend-email', id, '');
  return sendCustomerCopy_(r);
}
function adminDelete(token, id) {
  var s = requireSession_(token, 'manager');   // ลบได้เฉพาะ Manager
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var r = getInvoice_(id); if (!r) throw new Error('ไม่พบเอกสาร');
    ['originalFileId', 'preparedFileId', 'signedFileId', 'customerFileId', 'signatureFileId'].forEach(function (k) {
      if (r[k]) try { DriveApp.getFileById(r[k]).setTrashed(true); } catch (e) {}
    });
    deleteRow_('Invoices', id); audit_(s.username, 'delete', id, r.invoiceNo); return { ok: true };
  } finally { lock.releaseLock(); }
}

/* ---------- จัดการพนักงาน (Manager เท่านั้น) ---------- */
function adminListUsers(token) { requireSession_(token, 'manager'); return readTable_('Users').map(publicUser_); }
/** เพิ่มพนักงาน / รีเซ็ตรหัสผ่าน: พนักงานต้องเปลี่ยนรหัสและลงทะเบียนลายเซ็นตอนเข้าครั้งแรก */
function adminSaveUser(token, username, tempPassword, role) {
  var s = requireSession_(token, 'manager');
  if (!String(tempPassword || '')) throw new Error('กรุณาใส่รหัสผ่านชั่วคราว');
  if (String(username || '').trim().toLowerCase() === ADMIN_USER) throw new Error('ชื่อ admin ใช้รหัสจาก Script properties (ADMIN_PASSWORD) — ตั้งชื่อผู้ใช้อื่น');
  upsertUser_(username, role === 'MANAGER' ? 'MANAGER' : 'STAFF', tempPassword, true);
  audit_(s.username, 'save-user', username, role);
  return adminListUsers(token);
}
function adminSetUserActive(token, username, active) {
  var s = requireSession_(token, 'manager');
  if (String(username) === s.username) throw new Error('ปิดบัญชีตัวเองไม่ได้');
  updateRow_('Users', username, { active: active ? 'TRUE' : 'FALSE' });
  audit_(s.username, active ? 'enable-user' : 'disable-user', username, '');
  return adminListUsers(token);
}

function sanitizeAnchors_(anchors) {
  return anchors.slice(0, 300).map(function (a) {
    var n = function (v) { v = Number(v); if (!isFinite(v)) throw new Error('bad anchor'); return Math.round(v * 100) / 100; };
    var role = ['deliver', 'receiver', 'manager'].indexOf(a.role) >= 0 ? a.role : 'deliver';
    return { role: role, page: Math.max(0, Math.floor(n(a.page))), sig: { cx: n(a.sig.cx), baseY: n(a.sig.baseY), maxW: n(a.sig.maxW) },
      date: a.date ? { x: n(a.date.x), y: n(a.date.y), w: n(a.date.w), s: String(a.date.s).slice(0, 80) } : null };
  });
}

// ---------- Mail.gs ----------
/* ============================ อีเมล ============================ */

/** ส่งเฉพาะ "ต้นฉบับลูกค้า" ที่ลงนามครบแล้ว ไปยังอีเมลของร้าน (ชีต WSS คอลัมน์ I) */
function sendCustomerCopy_(r) {
  var dealer = findDealerByCode0_(r.customerCode);
  var to = dealer ? dealer.emails : [];
  if (!to.length) {
    updateRow_('Invoices', r.id, { emailStatus: 'NO_EMAIL' });
    logMail_('customer-copy', '', [r.id], 'NO_EMAIL', 'ไม่มีอีเมลในชีต');
    return { sent: false, reason: 'ร้านนี้ไม่มีอีเมลในชีต' };
  }
  try {
    var html = mailFrame_('เอกสารลงนามเรียบร้อยแล้ว',
      '<p>เรียน ' + esc_(dealer.name) + '</p>' +
      '<p>ขอบคุณที่ลงนามรับทราบเอกสาร <b>ใบส่งของ/ใบกำกับภาษี เลขที่ ' + esc_(r.invoiceNo) + '</b>' +
      (r.docDate ? ' ลงวันที่ ' + esc_(r.docDate) : '') + (r.total ? ' ยอดรวม ' + esc_(r.total) + ' บาท' : '') + '</p>' +
      '<p>แนบไฟล์ <b>ต้นฉบับลูกค้า</b> ที่ลงนามครบถ้วนแล้วมากับอีเมลนี้ กรุณาเก็บไว้เป็นหลักฐาน</p>');
    MailApp.sendEmail({
      to: to.join(','), name: CONFIG.COMPANY_NAME,
      subject: 'ต้นฉบับลูกค้า INV ' + r.invoiceNo + ' — ลงนามเรียบร้อยแล้ว',
      htmlBody: html,
      attachments: [DriveApp.getFileById(r.customerFileId).getBlob().setName('INV_' + r.invoiceNo + '_ต้นฉบับลูกค้า.pdf')]
    });
    updateRow_('Invoices', r.id, { emailTo: to.join(','), emailStatus: 'SENT', emailedAt: nowIso_() });
    logMail_('customer-copy', to.join(','), [r.id], 'SENT', '');
    return { sent: true, to: to.join(', ') };
  } catch (e) {
    updateRow_('Invoices', r.id, { emailTo: to.join(','), emailStatus: 'ERROR' });
    logMail_('customer-copy', to.join(','), [r.id], 'ERROR', e.message);
    return { sent: false, reason: e.message };
  }
}

/** รันอัตโนมัติทุกวัน (ตั้งโดย setup): เตือนร้านที่มีเอกสารค้างเซ็นครบ 3 วัน แล้วเตือนซ้ำทุก 3 วัน */
function dailyReminder() {
  var due = readTable_('Invoices').filter(function (r) {
    return r.status === STATUS.NEW && r.dealerSg && daysSince_(r.uploadedAt) >= CONFIG.OVERDUE_DAYS &&
      (!r.lastReminderAt || daysSince_(r.lastReminderAt) >= CONFIG.REMIND_EVERY_DAYS - 0.1);
  });
  var byDealer = {};
  due.forEach(function (r) { (byDealer[r.dealerSg] = byDealer[r.dealerSg] || []).push(r); });
  var url = appUrl_(), sent = 0;
  Object.keys(byDealer).forEach(function (sg) {
    var dealer = findDealerBySg_(sg), list = byDealer[sg];
    if (!dealer || !dealer.emails.length) { logMail_('reminder', '', list.map(function (r) { return r.id; }), 'NO_EMAIL', sg); return; }
    if (MailApp.getRemainingDailyQuota() < 1) { logMail_('reminder', dealer.emails.join(','), [], 'QUOTA', 'โควตาอีเมลวันนี้หมด'); return; }
    var rows = list.map(function (r) {
      return '<tr><td style="padding:6px 10px;border-bottom:1px solid #eee"><b>INV ' + esc_(r.invoiceNo) + '</b></td>' +
        '<td style="padding:6px 10px;border-bottom:1px solid #eee">' + esc_(r.docDate) + '</td>' +
        '<td style="padding:6px 10px;border-bottom:1px solid #eee;text-align:right">' + esc_(r.total) + '</td>' +
        '<td style="padding:6px 10px;border-bottom:1px solid #eee"><a href="' + url + '?inv=' + r.id + '">เปิดเพื่อลงนาม</a></td></tr>';
    }).join('');
    var html = mailFrame_('มีเอกสารรอท่านลงนาม ' + list.length + ' รายการ',
      '<p>เรียน ' + esc_(dealer.name) + '</p>' +
      '<p>ทางเราขอแจ้งให้ทราบว่ายังมีเอกสารที่รอท่านลงนามรับทราบ ตามรายการด้านล่าง</p>' +
      '<table style="border-collapse:collapse;font-size:14px;margin:8px 0">' +
      '<tr style="background:#f6f6f6"><th style="padding:6px 10px;text-align:left">เลขที่</th><th style="padding:6px 10px;text-align:left">วันที่เอกสาร</th><th style="padding:6px 10px;text-align:right">ยอดรวม (บาท)</th><th></th></tr>' + rows + '</table>' +
      '<p>การลงนามนี้<b>ไม่ได้เป็นการบังคับ</b> แต่เอกสารดังกล่าวมีความสำคัญต่อการตรวจสอบและยืนยันการรับส่งสินค้า ' +
      'จึงขอความกรุณาท่านเข้าไปลงนามเมื่อสะดวก ใช้เวลาไม่ถึง 1 นาที</p>' +
      '<p style="text-align:center;margin:20px 0"><a href="' + url + '" style="background:#c8102e;color:#fff;padding:12px 28px;border-radius:999px;text-decoration:none;font-weight:bold">เข้าระบบเพื่อลงนาม</a></p>' +
      '<p style="color:#888;font-size:13px">เข้าระบบด้วยการค้นหาชื่อร้าน แล้วกรอกรหัส 4 ตัวท้ายของ USER SG<br>หากลงนามแล้ว กรุณาข้ามอีเมลฉบับนี้ ขอบคุณค่ะ</p>');
    try {
      MailApp.sendEmail({ to: dealer.emails.join(','), name: CONFIG.COMPANY_NAME, subject: 'แจ้งเตือน: มีเอกสารรอท่านลงนาม ' + list.length + ' รายการ', htmlBody: html });
      list.forEach(function (r) { updateRow_('Invoices', r.id, { lastReminderAt: nowIso_(), reminderCount: (Number(r.reminderCount) || 0) + 1 }); });
      logMail_('reminder', dealer.emails.join(','), list.map(function (r) { return r.id; }), 'SENT', '');
      sent++;
    } catch (e) { logMail_('reminder', dealer.emails.join(','), [], 'ERROR', e.message); }
  });
  return sent;
}

function mailFrame_(title, body) {
  return '<div style="font-family:Tahoma,sans-serif;max-width:600px;margin:auto;border:1px solid #eee;border-radius:12px;overflow:hidden">' +
    '<div style="background:#c8102e;color:#fff;padding:14px 20px;font-weight:bold">Jaymart MOBILE · ' + esc_(CONFIG.BRANCH_NAME) + '</div>' +
    '<div style="padding:20px;color:#222;font-size:15px;line-height:1.6"><h2 style="margin-top:0;font-size:20px">' + esc_(title) + '</h2>' + body + '</div>' +
    '<div style="background:#fafafa;color:#999;font-size:12px;padding:10px 20px">' + esc_(CONFIG.COMPANY_NAME) + ' — อีเมลนี้ส่งอัตโนมัติ</div></div>';
}
function logMail_(type, to, ids, status, detail) { try { appendRow_('MailLog', { time: nowIso_(), type: type, to: to, invoiceIds: ids.join(','), status: status, detail: detail }); } catch (e) {} }
function esc_(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }

// ---------- หน้าเว็บ (ฝังเป็นข้อความ) ----------
var HTML_ = {"Admin": "<!DOCTYPE html>\n<html>\n<head>\n  <base target=\"_top\">\n  <meta charset=\"utf-8\">\n  <?!= include_('Style') ?>\n</head>\n<body>\n  <!-- เข้าระบบ / ลงทะเบียน -->\n  <div id=\"vGate\" class=\"wrap\">\n    <div class=\"topbar\"><div id=\"brand\"></div></div>\n    <section id=\"vLogin\" class=\"center-page\">\n      <h1 class=\"title\" style=\"margin-top:22px\">หลังบ้าน</h1>\n      <div class=\"sub\">ระบบเซ็นรับทราบใบส่งของ · สำหรับ<b>พนักงาน / Manager</b> (Manager ใช้ชื่อผู้ใช้ <b>admin</b>)</div>\n      <div class=\"card accent\">\n        <label class=\"f\">ชื่อผู้ใช้</label><input id=\"user\" type=\"text\" autocomplete=\"username\">\n        <label class=\"f\" style=\"margin-top:12px\">รหัสผ่าน</label><input id=\"pw\" type=\"password\" autocomplete=\"current-password\">\n        <button id=\"btnLogin\" class=\"block\" style=\"margin-top:16px\">เข้าระบบ</button>\n        <div id=\"loginErr\" class=\"err\"></div>\n      </div>\n    </section>\n\n    <section id=\"vRegister\" class=\"hidden center-page\" style=\"max-width:600px\">\n      <h1 class=\"title\" style=\"margin-top:22px\">ลงทะเบียนครั้งแรก</h1>\n      <div class=\"sub\">ลายเซ็นนี้จะถูกใช้ในช่อง <b id=\"regSlot\"></b> ของเอกสารที่เกี่ยวข้องโดยอัตโนมัติ (บนเอกสารเป็นลายเซ็นล้วน ไม่มีชื่อพิมพ์)</div>\n      <div class=\"card accent\">\n        <div class=\"row\" style=\"gap:12px\">\n          <div style=\"flex:1;min-width:200px\"><label class=\"f\">ชื่อ-นามสกุล</label><input id=\"regName\" type=\"text\" maxlength=\"80\" placeholder=\"เช่น นายสมชาย ใจดี\"></div>\n          <div style=\"flex:1;min-width:200px\"><label class=\"f\">ตำแหน่ง</label><input id=\"regPos\" type=\"text\" maxlength=\"60\" placeholder=\"เช่น เจ้าหน้าที่คลังสินค้า\"></div>\n        </div>\n        <div class=\"muted\" style=\"margin-top:6px\">ชื่อและตำแหน่งใช้ระบุตัวตนในระบบหลังบ้านเท่านั้น</div>\n        <label class=\"f\" style=\"margin-top:16px\">ลายเซ็น <span class=\"muted\">· เซ็นในกรอบด้านล่าง</span></label>\n        <canvas id=\"regSig\" class=\"sigbox\"></canvas>\n        <div class=\"row\" style=\"margin-top:8px\"><button class=\"light sm\" id=\"regClear\">ล้างลายเซ็น</button><span class=\"spacer\"></span><span class=\"muted\">ตัวอย่างบนเอกสาร</span>\n          <canvas id=\"regPreview\" style=\"height:48px;width:auto;border:1px dashed #ddd;border-radius:8px;background:#fff\"></canvas></div>\n        <div id=\"regPwBox\" style=\"margin-top:16px\">\n          <label class=\"f\">ตั้งรหัสผ่านใหม่</label>\n          <input id=\"regPw1\" type=\"password\" autocomplete=\"new-password\">\n          <input id=\"regPw2\" type=\"password\" autocomplete=\"new-password\" placeholder=\"ยืนยันรหัสผ่านใหม่\" style=\"margin-top:8px\">\n        </div>\n        <button id=\"regSave\" class=\"block\" style=\"margin-top:18px\">บันทึกการลงทะเบียน</button>\n        <button id=\"regCancel\" class=\"light block hidden\" style=\"margin-top:8px\">ยกเลิก</button>\n        <div id=\"regErr\" class=\"err\"></div>\n      </div>\n    </section>\n  </div>\n\n  <!-- หลังเข้าระบบ -->\n  <div id=\"vMain\" class=\"app hidden\">\n    <aside class=\"side\">\n      <div id=\"brand2\"></div>\n      <nav class=\"nav\">\n        <button data-tab=\"dash\" class=\"on\"><span class=\"ic\">▦</span>ภาพรวม</button>\n        <button data-tab=\"docs\"><span class=\"ic\">▤</span>เอกสาร<span class=\"cnt hidden\" id=\"navPending\">0</span></button>\n        <button data-tab=\"users\" class=\"mgr hidden\"><span class=\"ic\">☺</span>พนักงาน</button>\n        <button data-tab=\"me\"><span class=\"ic\">✎</span>ลายเซ็นฉัน</button>\n      </nav>\n      <div class=\"me\"><div class=\"av\" id=\"meAv\">?</div><div class=\"who\"><b id=\"meName\"></b><span id=\"meRole\"></span></div><button id=\"btnLogout\" class=\"light sm\">ออก</button></div>\n    </aside>\n\n    <main class=\"content\">\n      <!-- ภาพรวม -->\n      <div id=\"tab-dash\">\n        <div class=\"pagehead\"><div><h2>ภาพรวมร้านค้า</h2><p class=\"sub\" id=\"dashNote\"></p></div><span class=\"spacer\" style=\"flex:1\"></span>\n          <select id=\"dashFilter\" style=\"width:auto\"><option value=\"\">ทุกร้าน</option><option value=\"overdue\">มีรายการเกินกำหนด</option><option value=\"pending\">ยังไม่เซ็น</option><option value=\"done\">เซ็นครบแล้ว</option></select>\n          <button class=\"light\" id=\"dashRefresh\">↻ รีเฟรช</button></div>\n        <div class=\"tiles\" id=\"tiles\"></div>\n        <div class=\"card\" style=\"padding:6px 14px 14px\"><div style=\"overflow:auto\"><table>\n          <thead><tr><th>ร้านค้า</th><th>สถานะ</th><th style=\"min-width:130px\">ความคืบหน้า</th><th class=\"num\">ยังไม่เซ็น</th><th class=\"num\">เกินกำหนด</th><th class=\"num\">ค้างนานสุด</th><th>อัปโหลดล่าสุด</th><th>เซ็นล่าสุด</th></tr></thead>\n          <tbody id=\"shopRows\"></tbody></table></div></div>\n      </div>\n\n      <!-- เอกสาร -->\n      <div id=\"tab-docs\" class=\"hidden\">\n        <div class=\"pagehead\"><div><h2>เอกสาร</h2><p class=\"sub\">อัปโหลดใบส่งของ ติดตามสถานะ และพิมพ์สำเนา</p></div></div>\n        <div class=\"card accent upload\">\n          <label class=\"drop\" id=\"drop\"><div style=\"font-size:26px\">⬆</div><b>ลากไฟล์ PDF มาวาง</b> หรือ <u>คลิกเพื่อเลือกไฟล์</u><div class=\"muted\">เลือกได้หลายไฟล์ · ระบบจับคู่ร้านจาก Customer Code ให้อัตโนมัติ</div>\n            <input type=\"file\" id=\"file\" accept=\"application/pdf\" multiple class=\"hidden\"></label>\n          <div class=\"sigstat\" id=\"upCtxBox\"><div class=\"muted\">ช่องที่ระบบเซ็นให้อัตโนมัติ</div><div id=\"upCtx\" class=\"muted\"></div></div>\n          <div id=\"uploadLog\" style=\"grid-column:1/-1;font-size:14px\"></div>\n        </div>\n        <div class=\"card\" style=\"padding:14px\">\n          <div class=\"row\" style=\"margin-bottom:12px\">\n            <input type=\"search\" id=\"q\" placeholder=\"🔍 ค้นหา INV / ร้านค้า / รหัส\" style=\"width:260px\">\n            <select id=\"fStatus\" style=\"width:auto\">\n              <option value=\"\">ทุกสถานะ</option><option value=\"NEW\">ยังไม่เซ็น</option><option value=\"OVERDUE\">เกินกำหนด</option>\n              <option value=\"SIGNED\">เซ็นแล้ว</option><option value=\"TOPRINT\">เซ็นแล้ว · ยังไม่พิมพ์</option><option value=\"NOMATCH\">ไม่พบร้านค้า</option></select>\n            <span id=\"shopChip\" class=\"badge grey hidden\" style=\"cursor:pointer;padding:6px 12px\"></span>\n            <span class=\"muted\" id=\"counts\"></span><span class=\"spacer\"></span>\n            <button id=\"btnPrintSel\" disabled>🖨 พิมพ์สำเนา (<span id=\"selCount\">0</span>)</button>\n            <button class=\"light\" id=\"btnDlSel\" disabled>ดาวน์โหลด</button>\n          </div>\n          <div class=\"muted\" style=\"margin:-4px 0 8px\">การพิมพ์ = เฉพาะหน้า <b>สำเนาบัญชี / สำเนาคลังสินค้า</b> (ไม่รวมต้นฉบับลูกค้า)</div>\n          <div style=\"overflow:auto;max-height:68vh\"><table class=\"tbl\">\n            <thead><tr><th><input type=\"checkbox\" id=\"selAll\" title=\"เลือกที่เซ็นแล้วทั้งหมด\"></th><th>สถานะ</th><th>เลขที่ INV</th><th>ร้านค้า</th><th>วันที่เอกสาร</th><th class=\"num\">ยอดรวม</th><th>อัปโหลดโดย</th><th class=\"num\">อายุ</th><th>เซ็นเมื่อ</th><th>อีเมล</th><th>พิมพ์</th><th></th></tr></thead>\n            <tbody id=\"rows\"></tbody></table></div>\n        </div>\n      </div>\n\n      <!-- พนักงาน -->\n      <div id=\"tab-users\" class=\"hidden\">\n        <div class=\"pagehead\"><div><h2>พนักงาน</h2><p class=\"sub\">เพิ่มพนักงาน รีเซ็ตรหัส หรือปิดการใช้งาน (เฉพาะ Manager)</p></div></div>\n        <div class=\"card accent\">\n          <b>เพิ่มพนักงาน / รีเซ็ตรหัสผ่าน</b>\n          <div class=\"muted\">พนักงานต้องตั้งรหัสผ่านใหม่และลงทะเบียนลายเซ็นตอนเข้าครั้งแรก</div>\n          <div class=\"row\" style=\"margin-top:10px\">\n            <input id=\"nuUser\" type=\"text\" placeholder=\"ชื่อผู้ใช้ (a-z 0-9)\" style=\"flex:1;min-width:160px\">\n            <input id=\"nuPw\" type=\"text\" placeholder=\"รหัสผ่านชั่วคราว\" style=\"flex:1;min-width:160px\">\n            <select id=\"nuRole\" style=\"width:auto\"><option value=\"STAFF\">พนักงาน</option><option value=\"MANAGER\">Manager</option></select>\n            <button id=\"nuSave\">บันทึก</button>\n          </div>\n        </div>\n        <div class=\"card\" style=\"padding:6px 14px 14px\"><div style=\"overflow:auto\"><table>\n          <thead><tr><th>ชื่อผู้ใช้</th><th>บทบาท</th><th>ชื่อ-นามสกุล</th><th>ตำแหน่ง</th><th>ลงทะเบียน</th><th>เข้าระบบล่าสุด</th><th>สถานะ</th><th></th></tr></thead>\n          <tbody id=\"userRows\"></tbody></table></div></div>\n      </div>\n\n      <!-- ลายเซ็นของฉัน -->\n      <div id=\"tab-me\" class=\"hidden\">\n        <div class=\"pagehead\"><div><h2>ลายเซ็นของฉัน</h2></div></div>\n        <div class=\"card accent\" style=\"max-width:560px\">\n          <div id=\"meInfo\"></div>\n          <button class=\"soft\" id=\"btnReRegister\" style=\"margin-top:14px\">ลงทะเบียนลายเซ็นใหม่</button>\n        </div>\n      </div>\n    </main>\n  </div>\n  <div id=\"printArea\"></div>\n\n\n  <?!= include_('Common') ?>\n  <?!= include_('Stamp') ?>\n  <script>\n    var APP_URL = <?!= js_(appUrl) ?>, BRANCH = <?!= js_(branch) ?>;\n    var token = SS.getItem('staffToken'), me = null, all = [], dash = null, shopFilter = '', regPad = null, upCtx = null, selected = {};\n    $('brand').innerHTML = brandBar(BRANCH); $('brand2').innerHTML = brandBar(BRANCH);\n\n    function shopName(n) { return String(n || '').replace(/^Dealer\\s+/, ''); }\n    function view(v) { $('vGate').classList.toggle('hidden', v === 'vMain'); ['vLogin', 'vRegister', 'vMain'].forEach(function (x) { $(x).classList.toggle('hidden', x !== v); }); window.scrollTo(0, 0); }\n    function tab(t) {\n      Array.prototype.forEach.call(document.querySelectorAll('.nav button'), function (b) { b.classList.toggle('on', b.dataset.tab === t); });\n      ['dash', 'docs', 'users', 'me'].forEach(function (x) { $('tab-' + x).classList.toggle('hidden', x !== t); });\n      if (t === 'dash') loadDash(); if (t === 'docs') loadDocs(); if (t === 'users') loadUsers(); if (t === 'me') renderMe();\n    }\n    Array.prototype.forEach.call(document.querySelectorAll('.nav button'), function (b) { b.onclick = function () { tab(b.dataset.tab); }; });\n\n    /* ---------- เข้าระบบ ---------- */\n    async function doLogin() {\n      $('loginErr').textContent = '';\n      try {\n        var r = await api('staffLogin', $('user').value, $('pw').value, deviceId());\n        token = r.token; SS.setItem('staffToken', token); $('pw').value = ''; me = r.me; route();\n      } catch (e) { $('loginErr').textContent = e.message; }\n    }\n    function route() {\n      $('meName').textContent = me.fullName || me.username; $('meRole').textContent = (me.role === 'MANAGER' ? 'Manager' : 'พนักงาน') + (me.position ? ' · ' + me.position : ''); $('meAv').textContent = (me.fullName || me.username || '?').replace(/^(นาย|นางสาว|นาง|น\\.ส\\.)\\s*/, '').charAt(0).toUpperCase();\n      Array.prototype.forEach.call(document.querySelectorAll('.mgr'), function (el) { el.classList.toggle('hidden', me.role !== 'MANAGER'); });\n      if (!me.registered || me.mustChangePassword) return showRegister(false);\n      view('vMain'); tab('dash');\n    }\n    $('btnLogin').onclick = doLogin;\n    $('pw').onkeydown = function (e) { if (e.key === 'Enter') doLogin(); };\n    $('btnLogout').onclick = function () { api('logout', token).catch(function () {}); SS.clear(); location.reload(); };\n\n    /* ---------- ลงทะเบียนลายเซ็น ---------- */\n    function showRegister(isRedo) {\n      view('vRegister');\n      $('regSlot').textContent = me.role === 'MANAGER' ? 'ผู้มีอำนาจลงนาม' : 'ผู้รับสินค้า/Receiver';\n      $('regName').value = me.fullName || ''; $('regPos').value = me.position || '';\n      $('regPwBox').classList.toggle('hidden', !me.mustChangePassword);\n      $('regCancel').classList.toggle('hidden', !isRedo); $('regErr').textContent = '';\n      regPad = new SigPad($('regSig'), drawPreview);\n      $('regClear').onclick = function () { regPad.clear(); };\n    }\n    /** รวมลายเซ็น + (ชื่อ) ตำแหน่ง เป็นรูปเดียว ขนาดพอดีช่องเซ็นบนเอกสาร */\n    /** บนเอกสารใช้ \"ลายเซ็นล้วน\" (ไม่พิมพ์ชื่อ/ตำแหน่ง) */\n    function makeSigCard() {\n      if (regPad.isEmpty()) { var e = document.createElement('canvas'); e.width = 80; e.height = 40; return e; }\n      return regPad.trimmed();\n    }\n    function drawPreview() {\n      if (!regPad) return;\n      var card = makeSigCard(), p = $('regPreview');\n      p.width = card.width; p.height = card.height; p.style.width = (48 * card.width / card.height) + 'px'; p.getContext('2d').drawImage(card, 0, 0);\n    }\n    \n    $('regCancel').onclick = function () { view('vMain'); tab('me'); };\n    $('regSave').onclick = async function () {\n      $('regErr').textContent = '';\n      if (regPad.isEmpty()) { $('regErr').textContent = 'กรุณาเซ็นลายมือชื่อ'; return; }\n      if (me.mustChangePassword && $('regPw1').value !== $('regPw2').value) { $('regErr').textContent = 'รหัสผ่านใหม่ทั้งสองช่องไม่ตรงกัน'; return; }\n      busy(true, 'กำลังบันทึก…');\n      try {\n        await document.fonts.ready;\n        me = await api('staffRegister', token, $('regName').value, $('regPos').value, bytesToB64(canvasToPng(makeSigCard())), me.mustChangePassword ? $('regPw1').value : '');\n        upCtx = null; toast('ลงทะเบียนเรียบร้อย'); route();\n      } catch (e) { $('regErr').textContent = e.message; } finally { busy(false); }\n    };\n    function renderMe() {\n      $('meInfo').innerHTML = '<div><b>' + esc(me.fullName) + '</b> · ' + esc(me.position) + '</div><div class=\"muted\">ผู้ใช้ ' + esc(me.username) + ' · ' +\n        (me.role === 'MANAGER' ? 'Manager — ลายเซ็นใช้ในช่อง “ผู้มีอำนาจลงนาม”' : 'พนักงาน — ลายเซ็นใช้ในช่อง “ผู้รับสินค้า/Receiver”') +\n        '</div><div class=\"muted\">ลงทะเบียนเมื่อ ' + esc(fmtTime(me.registeredAt)) + '</div>';\n    }\n    $('btnReRegister').onclick = function () { showRegister(true); };\n\n    /* ---------- ภาพรวมร้านค้า ---------- */\n    async function loadDash() {\n      busy(true);\n      try { dash = await api('adminDashboard', token); renderDash(); } catch (e) { toast(e.message); } finally { busy(false); }\n    }\n    function renderDash() {\n      var t = dash.totals;\n      var tiles = [['อัปโหลดวันนี้', t.uploadedToday, '', '', '⬆'], ['เอกสารทั้งหมด', t.total, '', '', '▤'], ['เซ็นแล้ว', t.signed, 'green', 'SIGNED', '✓'],\n        ['ยังไม่เซ็น', t.pending, 'red', 'NEW', '●'], ['เกิน ' + dash.overdueDays + ' วัน', t.overdue, 'amber', 'OVERDUE', '⚠'], ['เซ็นแล้ว · รอพิมพ์', t.toPrint, '', 'TOPRINT', '🖨']];\n      $('navPending').textContent = t.pending; $('navPending').classList.toggle('hidden', !t.pending);\n      $('tiles').innerHTML = tiles.map(function (x) { return '<div class=\"tile ' + x[2] + '\" data-f=\"' + x[3] + '\"><div class=\"ico\">' + x[4] + '</div><div><div class=\"n\">' + x[1] + '</div><div class=\"l\">' + x[0] + '</div></div></div>'; }).join('');\n      Array.prototype.forEach.call(document.querySelectorAll('.tile'), function (el) { el.onclick = function () { shopFilter = ''; $('fStatus').value = el.dataset.f; tab('docs'); }; });\n      $('dashNote').textContent = 'เกินกำหนด = ยังไม่เซ็นนานเกิน ' + dash.overdueDays + ' วัน · ระบบส่งอีเมลเตือนร้านค้าให้อัตโนมัติ';\n      var f = $('dashFilter').value;\n      var shops = dash.shops.filter(function (s) { return !f || (f === 'overdue' ? s.overdue : f === 'pending' ? s.pending : !s.pending); });\n      $('shopRows').innerHTML = shops.map(function (s) {\n        var st = !s.pending ? '<span class=\"badge signed\">✓ เซ็นครบ</span>' : s.overdue ? '<span class=\"badge warn\">⚠ เกิน ' + dash.overdueDays + ' วัน</span>' : '<span class=\"badge new\">● ค้างเซ็น</span>';\n        if (!s.dealerFound) st += ' <span class=\"badge grey\">ไม่พบใน Col C</span>';\n        return '<tr class=\"click\" data-code=\"' + esc(s.customerCode) + '\"><td><b>' + esc(shopName(s.dealerName)) + '</b><div class=\"muted\">' + esc(s.customerCode) + '</div></td><td>' + st + '</td>' +\n          '<td><div class=\"bar\"><i style=\"width:' + Math.round(100 * s.signed / s.total) + '%\"></i></div><div class=\"muted\">เซ็นแล้ว ' + s.signed + '/' + s.total + '</div></td><td class=\"num\">' + (s.pending ? '<b style=\"color:var(--red)\">' + s.pending + '</b>' : 0) + '</td>' +\n          '<td class=\"num\">' + (s.overdue ? '<b style=\"color:var(--amber)\">' + s.overdue + '</b>' : 0) + '</td><td class=\"num\">' + (s.pending ? s.oldestPendingDays + ' วัน' : '-') + '</td>' +\n          '<td>' + esc(fmtTime(s.lastUploadAt)) + '</td><td>' + esc(s.lastSignedAt ? fmtTime(s.lastSignedAt) : '-') + '</td></tr>';\n      }).join('') || '<tr><td colspan=\"9\" class=\"muted\" style=\"text-align:center\">ยังไม่มีข้อมูล</td></tr>';\n      Array.prototype.forEach.call(document.querySelectorAll('#shopRows tr.click'), function (tr) { tr.onclick = function () { shopFilter = tr.dataset.code; $('fStatus').value = ''; tab('docs'); }; });\n    }\n    $('dashFilter').onchange = renderDash; $('dashRefresh').onclick = loadDash;\n\n    /* ---------- เอกสาร ---------- */\n    async function loadDocs() {\n      busy(true);\n      try { all = await api('adminListInvoices', token); selected = {}; renderDocs(); } catch (e) { toast(e.message); } finally { busy(false); }\n      ensureUploadCtx(false);\n    }\n    function filtered() {\n      var q = $('q').value.trim().toLowerCase(), f = $('fStatus').value;\n      return all.filter(function (i) {\n        if (shopFilter && i.customerCode !== shopFilter) return false;\n        if (f === 'NEW' && i.status !== 'NEW') return false;\n        if (f === 'SIGNED' && i.status !== 'SIGNED') return false;\n        if (f === 'OVERDUE' && !i.overdue) return false;\n        if (f === 'TOPRINT' && !(i.status === 'SIGNED' && !i.printCount)) return false;\n        if (f === 'NOMATCH' && i.dealerFound) return false;\n        return !q || [i.invoiceNo, i.dealerName, i.customerCode, i.fileName].join(' ').toLowerCase().indexOf(q) >= 0;\n      });\n    }\n    function renderDocs() {\n      var list = filtered();\n      var chip = $('shopChip'); chip.classList.toggle('hidden', !shopFilter);\n      if (shopFilter) { var s = all.filter(function (i) { return i.customerCode === shopFilter; })[0]; chip.textContent = (s ? shopName(s.dealerName) : shopFilter) + '  ✕'; }\n      $('counts').textContent = '· แสดง ' + list.length + ' จาก ' + all.length + ' รายการ';\n      $('rows').innerHTML = list.map(function (i) {\n        var signed = i.status === 'SIGNED';\n        var st = signed ? '<span class=\"badge signed\">✓ เซ็นแล้ว</span>' : (i.overdue ? '<span class=\"badge warn\">⚠ เกินกำหนด</span>' : '<span class=\"badge new\">● ยังไม่เซ็น</span>') + (i.viewedAt ? '<div class=\"muted\">เปิดดูแล้ว</div>' : '');\n        var mail = signed ? ({ SENT: '<span class=\"badge signed\">ส่งแล้ว</span>', NO_EMAIL: '<span class=\"badge grey\">ไม่มีอีเมล</span>', ERROR: '<span class=\"badge warn\">ส่งไม่สำเร็จ</span>' }[i.emailStatus] || '-')\n          : (i.reminderCount ? '<span class=\"muted\">เตือนแล้ว ' + i.reminderCount + ' ครั้ง</span>' : '-');\n        return '<tr data-id=\"' + esc(i.id) + '\"><td>' + (signed ? '<input type=\"checkbox\" class=\"sel\"' + (selected[i.id] ? ' checked' : '') + '>' : '') + '</td><td>' + st + '</td>' +\n          '<td><b>' + esc(i.invoiceNo || '-') + '</b></td>' +\n          '<td>' + (i.dealerFound ? esc(shopName(i.dealerName)) : '<span class=\"badge warn\">ไม่พบ ' + esc(i.customerCode) + ' ใน Col C</span>') + '</td>' +\n          '<td>' + esc(i.docDate) + '</td><td class=\"num\">' + esc(i.total) + '</td>' +\n          '<td>' + esc(fmtTime(i.uploadedAt)) + '<div class=\"muted\">' + esc(i.uploadedByName || '') + '</div></td>' +\n          '<td class=\"num\">' + (signed ? '-' : i.ageDays + ' วัน') + '</td><td>' + esc(signed ? fmtTime(i.signedAt) : '-') + '</td><td>' + mail + '</td>' +\n          '<td>' + (i.printCount ? '<span class=\"muted\">✓ ' + esc(fmtDate(i.printedAt)) + '</span>' : '-') + '</td>' +\n          '<td style=\"white-space:nowrap\">' + (signed ? '<button class=\"sm\" data-act=\"print\">🖨 พิมพ์</button> ' : '<button class=\"soft sm\" data-act=\"link\">🔗 ลิงก์</button> ') +\n          '<select class=\"sm more\" style=\"width:auto;padding:5px 8px;font-size:13px\"><option value=\"\">⋯</option>' +\n            '<option value=\"original\">ดาวน์โหลดต้นฉบับ (ไม่มีลายเซ็น)</option><option value=\"prepared\">ดาวน์โหลดฉบับก่อนร้านเซ็น</option>' +\n            (signed ? '<option value=\"signed\">ดาวน์โหลดฉบับเซ็นครบ</option><option value=\"customer\">ดาวน์โหลดต้นฉบับลูกค้า</option><option value=\"resend\">ส่งอีเมลต้นฉบับลูกค้าอีกครั้ง</option>' : '<option value=\"link\">คัดลอกลิงก์ให้ร้านค้า</option>') +\n            (me.role === 'MANAGER' ? '<option value=\"del\">ลบเอกสาร</option>' : '') + '</select></td></tr>';\n      }).join('') || '<tr><td colspan=\"12\" class=\"muted\" style=\"text-align:center\">ไม่มีรายการ</td></tr>';\n      updateSel();\n    }\n    function updateSel() {\n      var n = Object.keys(selected).length; $('selCount').textContent = n;\n      $('btnPrintSel').disabled = $('btnDlSel').disabled = !n;\n    }\n    $('rows').onchange = function (e) {\n      var tr = e.target.closest('tr'); if (!tr) return; var id = tr.dataset.id;\n      if (e.target.classList.contains('sel')) { if (e.target.checked) selected[id] = 1; else delete selected[id]; updateSel(); }\n      if (e.target.classList.contains('more')) { var v = e.target.value; e.target.value = ''; if (v) act(id, v); }\n    };\n    $('rows').onclick = function (e) { var b = e.target.closest('button'); if (b) act(b.closest('tr').dataset.id, b.dataset.act); };\n    $('selAll').onchange = function () {\n      var on = this.checked; selected = {};\n      if (on) filtered().forEach(function (i) { if (i.status === 'SIGNED') selected[i.id] = 1; });\n      renderDocs();\n    };\n    $('shopChip').onclick = function () { shopFilter = ''; renderDocs(); };\n    $('q').oninput = renderDocs; $('fStatus').onchange = renderDocs;\n\n    async function act(id, a) {\n      var inv = all.filter(function (x) { return x.id === id; })[0];\n      try {\n        if (a === 'link') { await copy(APP_URL + '?inv=' + encodeURIComponent(id)); toast('คัดลอกลิงก์แล้ว — ส่งให้ร้านค้าได้เลย'); }\n        else if (a === 'print') await printCopies([id], true);\n        else if (a === 'resend') { busy(true, 'กำลังส่งอีเมล…'); var r = await api('adminResendEmail', token, id); toast(r.sent ? 'ส่งไปที่ ' + r.to : 'ส่งไม่ได้: ' + r.reason); await loadDocs(); }\n        else if (a === 'del') { if (!confirm('ลบเอกสาร INV ' + inv.invoiceNo + ' ? (ไฟล์จะถูกย้ายไปถังขยะ)')) return; busy(true); await api('adminDelete', token, id); await loadDocs(); }\n        else { busy(true); var f = await api('adminGetPdf', token, id, a); downloadBytes(b64ToBytes(f.base64), f.name); }\n      } catch (e) { toast(e.message); } finally { busy(false); }\n    }\n    async function copy(text) {\n      try { await navigator.clipboard.writeText(text); }\n      catch (e) { var t = document.createElement('textarea'); t.value = text; document.body.appendChild(t); t.select(); document.execCommand('copy'); t.remove(); }\n    }\n\n    /* ---------- พิมพ์ เฉพาะสำเนาบัญชี / สำเนาคลังสินค้า ---------- */\n    async function buildCopiesPdf(ids) {\n      var bytesList = [], pagesList = [];\n      for (var k = 0; k < ids.length; k++) {\n        busy(true, 'กำลังเตรียมเอกสาร ' + (k + 1) + '/' + ids.length + '…');\n        var f = await api('adminGetPdf', token, ids[k], 'signed'), bytes = b64ToBytes(f.base64);\n        var n = (await PDFLib.PDFDocument.load(bytes, { updateMetadata: false })).getPageCount();\n        var idx = PdfLogic.copyPages(f.pageLabels, n);\n        if (idx.length) { bytesList.push(bytes); pagesList.push(idx); }\n      }\n      if (!bytesList.length) throw new Error('ไม่พบหน้าสำเนาบัญชี/สำเนาคลังสินค้า');\n      return PdfLogic.subset(PDFLib, bytesList, pagesList);\n    }\n    async function printCopies(ids, doPrint) {\n      busy(true, 'กำลังเตรียมเอกสาร…');\n      try {\n        var pdf = await buildCopiesPdf(ids);\n        if (!doPrint) { downloadBytes(pdf, 'สำเนาบัญชี-คลัง_' + ids.length + 'ใบ.pdf'); }\n        else {\n          busy(true, 'กำลังเตรียมหน้าพิมพ์…');\n          var area = $('printArea'); area.innerHTML = '';\n          var doc = await pdfjsLib.getDocument({ data: pdf.slice() }).promise;\n          for (var p = 1; p <= doc.numPages; p++) {\n            var page = await doc.getPage(p), vp = page.getViewport({ scale: 2.5 });\n            var c = document.createElement('canvas'); c.width = vp.width; c.height = vp.height;\n            await page.render({ canvasContext: c.getContext('2d'), viewport: vp }).promise;\n            var img = new Image(); img.src = c.toDataURL('image/jpeg', 0.92); area.appendChild(img);\n            await img.decode();\n          }\n          busy(false);\n          window.print();\n          area.innerHTML = '';\n        }\n        await api('adminMarkPrinted', token, ids);\n        all.forEach(function (i) { if (ids.indexOf(i.id) >= 0) { i.printCount = (i.printCount || 0) + 1; i.printedAt = new Date().toISOString().slice(0, 19); } });\n        renderDocs();\n      } finally { busy(false); }\n    }\n    $('btnPrintSel').onclick = function () { printCopies(Object.keys(selected), true).catch(function (e) { toast(e.message); }); };\n    $('btnDlSel').onclick = function () { printCopies(Object.keys(selected), false).catch(function (e) { toast(e.message); }); };\n\n    /* ---------- อัปโหลด ---------- */\n    async function ensureUploadCtx(throwErr) {\n      if (upCtx) return upCtx;\n      try {\n        upCtx = await api('adminUploadContext', token);\n        upCtx.receiver = b64ToBytes(upCtx.receiverPng); upCtx.manager = b64ToBytes(upCtx.managerPng);\n        $('upCtx').innerHTML = '<div><img src=\"data:image/png;base64,' + upCtx.receiverPng + '\"> Receiver: ' + esc(upCtx.me.fullName) + '</div><div><img src=\"data:image/png;base64,' + upCtx.managerPng + '\"> ผู้มีอำนาจลงนาม: ' + esc(upCtx.manager.fullName) + '</div><div>📅 วันที่ในเอกสาร: <b>' + esc(upCtx.today) + '</b></div>';\n        $('upCtx').style.color = '';\n        return upCtx;\n      } catch (e) { $('upCtx').innerHTML = '⚠ ' + esc(e.message); $('upCtx').style.color = 'var(--red)'; if (throwErr) throw e; }\n    }\n    async function uploadFiles(files) {\n      for (var k = 0; k < files.length; k++) {\n        var f = files[k], line = document.createElement('div');\n        line.textContent = '⏳ ' + f.name; $('uploadLog').prepend(line);\n        try {\n          var ctx = await ensureUploadCtx(true);\n          if (f.type && f.type !== 'application/pdf') throw new Error('ไม่ใช่ไฟล์ PDF');\n          var bytes = new Uint8Array(await f.arrayBuffer());\n          var meta = await PdfLogic.extract(pdfjsLib, bytes.slice());\n          var prepared = await PdfLogic.stamp(PDFLib, bytes, { receiver: ctx.receiver, manager: ctx.manager }, meta.anchors, ctx.today);\n          var r = await api('adminUpload', token, f.name, bytesToB64(bytes), bytesToB64(prepared), meta, ctx.today);\n          line.innerHTML = '✅ ' + esc(f.name) + ' → INV <b>' + esc(r.invoice.invoiceNo) + '</b> · ' +\n            (r.dealerFound ? esc(r.invoice.dealerName) : '<span class=\"badge warn\">ไม่พบ Customer Code ' + esc(r.invoice.customerCode) + ' ในคอลัมน์ C</span>');\n        } catch (e) { line.innerHTML = '❌ ' + esc(f.name) + ' — <span style=\"color:var(--red)\">' + esc(e.message) + '</span>'; }\n      }\n      await loadDocs();\n    }\n    $('file').onchange = function () { uploadFiles(Array.prototype.slice.call(this.files)); this.value = ''; };\n    var drop = $('drop');\n    drop.ondragover = function (e) { e.preventDefault(); drop.classList.add('over'); };\n    drop.ondragleave = function () { drop.classList.remove('over'); };\n    drop.ondrop = function (e) { e.preventDefault(); drop.classList.remove('over'); uploadFiles(Array.prototype.slice.call(e.dataTransfer.files)); };\n\n    /* ---------- พนักงาน (Manager) ---------- */\n    async function loadUsers() {\n      try { renderUsers(await api('adminListUsers', token)); } catch (e) { toast(e.message); }\n    }\n    function renderUsers(users) {\n      $('userRows').innerHTML = users.map(function (u) {\n        return '<tr data-u=\"' + esc(u.username) + '\"><td><b>' + esc(u.username) + '</b></td><td>' + (u.role === 'MANAGER' ? 'Manager' : 'พนักงาน') + '</td>' +\n          '<td>' + esc(u.fullName || '-') + '</td><td>' + esc(u.position || '-') + '</td>' +\n          '<td>' + (u.registered ? '<span class=\"badge signed\">✓ ' + esc(fmtDate(u.registeredAt)) + '</span>' : '<span class=\"badge new\">ยังไม่ลงทะเบียน</span>') + '</td>' +\n          '<td>' + esc(fmtTime(u.lastLoginAt)) + '</td><td>' + (u.active ? 'ใช้งาน' : '<span class=\"badge grey\">ปิดใช้งาน</span>') + '</td>' +\n          '<td style=\"white-space:nowrap\"><button class=\"light sm\" data-a=\"reset\">รีเซ็ตรหัส</button> ' +\n          (u.username === me.username ? '' : '<button class=\"light sm\" data-a=\"' + (u.active ? 'off' : 'on') + '\">' + (u.active ? 'ปิดใช้งาน' : 'เปิดใช้งาน') + '</button>') + '</td></tr>';\n      }).join('');\n    }\n    $('userRows').onclick = async function (e) {\n      var b = e.target.closest('button'); if (!b) return; var u = b.closest('tr').dataset.u;\n      try {\n        if (b.dataset.a === 'reset') {\n          var pw = prompt('รหัสผ่านชั่วคราวใหม่ของ ' + u); if (!pw) return;\n          var role = b.closest('tr').children[1].textContent === 'Manager' ? 'MANAGER' : 'STAFF';\n          renderUsers(await api('adminSaveUser', token, u, pw, role)); toast('รีเซ็ตแล้ว — ผู้ใช้ต้องตั้งรหัสใหม่ตอนเข้าระบบ');\n        } else renderUsers(await api('adminSetUserActive', token, u, b.dataset.a === 'on'));\n      } catch (err) { toast(err.message); }\n    };\n    $('nuSave').onclick = async function () {\n      try { renderUsers(await api('adminSaveUser', token, $('nuUser').value, $('nuPw').value, $('nuRole').value)); $('nuUser').value = $('nuPw').value = ''; toast('บันทึกแล้ว'); }\n      catch (e) { toast(e.message); }\n    };\n\n    if (token) api('staffMe', token).then(function (u) { me = u; route(); }).catch(function () { view('vLogin'); }); else view('vLogin');\n  </script>\n</body>\n</html>\n", "Dealer": "<!DOCTYPE html>\n<html>\n<head>\n  <base target=\"_top\">\n  <meta charset=\"utf-8\">\n  <?!= include_('Style') ?>\n</head>\n<body>\n  <div class=\"wrap\">\n    <div class=\"topbar\"><div id=\"brand\"></div><span class=\"spacer\"></span><button id=\"btnLogout\" class=\"light sm hidden\">ออกจากระบบ</button></div>\n\n    <!-- 1) ค้นหาร้าน -->\n    <section id=\"vLogin\">\n      <h1 class=\"title\">เซ็นรับทราบใบส่งของ</h1>\n      <div class=\"sub\">สำหรับ<b>ร้านค้า Dealer</b>เท่านั้น · ค้นหาร้านของท่าน แล้วยืนยันด้วยรหัส USER SG</div>\n      <div class=\"card accent\">\n        <label class=\"f\" for=\"q\">ค้นหาร้านค้า</label>\n        <input id=\"q\" type=\"search\" placeholder=\"พิมพ์ชื่อร้าน / ชื่อเจ้าของ / Cust. Code\" autocomplete=\"off\">\n        <div id=\"results\" class=\"results\"></div>\n      </div>\n    </section>\n\n    <!-- 2) รายการเอกสาร -->\n    <section id=\"vList\" class=\"hidden\">\n      <h1 class=\"title\" id=\"shopName\"></h1>\n      <div class=\"sub\" id=\"summary\"></div>\n      <div id=\"list\"></div>\n    </section>\n\n    <!-- 3) เอกสาร + เซ็น -->\n    <section id=\"vDoc\" class=\"hidden\">\n      <div class=\"row\" style=\"margin:22px 0 12px\">\n        <button class=\"light sm\" id=\"btnBack\">← กลับ</button>\n        <div><b id=\"docTitle\" style=\"font-size:18px\"></b> <span id=\"docBadge\"></span><div class=\"muted\" id=\"docSub\"></div></div>\n      </div>\n      <div class=\"pdfwrap\" id=\"pdfView\"></div>\n      <div id=\"signArea\" class=\"card accent hidden\" style=\"margin-top:14px\">\n        <b>ลงลายมือชื่อในกรอบด้านล่าง</b>\n        <div class=\"muted\">ลายเซ็นจะถูกวางในช่อง “ผู้ส่งสินค้า/Deliver” ทุกหน้าของเอกสาร</div>\n        <canvas id=\"sig\" class=\"sigbox\" style=\"margin-top:10px\"></canvas>\n        <div class=\"row\" style=\"margin-top:10px\"><button class=\"light sm\" id=\"btnClear\">ล้างลายเซ็น</button></div>\n        <label class=\"row\" style=\"margin-top:14px;gap:8px;font-size:14px\"><input type=\"checkbox\" id=\"agree\"> ข้าพเจ้ารับทราบและยืนยันความถูกต้องของเอกสารฉบับนี้</label>\n        <button id=\"btnSign\" class=\"block\" style=\"margin-top:14px\" disabled>ยืนยันการลงนาม</button>\n        <div id=\"signErr\" class=\"err\"></div>\n      </div>\n      <div id=\"signedArea\" class=\"card hidden\" style=\"margin-top:14px\">\n        <div>✅ ลงนามเรียบร้อยเมื่อ <b id=\"signedWhen\"></b></div>\n        <div class=\"muted\" id=\"emailInfo\" style=\"margin-top:4px\"></div>\n        <button class=\"soft\" id=\"btnDownload\" style=\"margin-top:12px\">ดาวน์โหลดต้นฉบับลูกค้า (PDF)</button>\n      </div>\n    </section>\n  </div>\n\n  <!-- Modal ยืนยันตัวตนร้านค้า -->\n  <div id=\"modal\" class=\"modal-bg hidden\">\n    <div class=\"modal\">\n      <h2>ยืนยันตัวตนร้านค้า</h2>\n      <div class=\"shopname\" id=\"mShop\"></div>\n      <div class=\"sgbox\"><small>รหัส USER SG ของร้านที่เลือก</small><div class=\"sg\" id=\"mSg\"></div></div>\n      <div class=\"hint\">กรอกรหัส <b>4 ตัวสุดท้าย</b> ของ USER SG</div>\n      <input id=\"pin\" class=\"pin\" type=\"password\" inputmode=\"numeric\" maxlength=\"4\" autocomplete=\"one-time-code\" placeholder=\"• • • •\">\n      <div id=\"mErr\" class=\"errbar hidden\"><span class=\"ico\">!</span><span id=\"mErrTxt\"></span></div>\n      <div class=\"actions\"><button class=\"grey\" id=\"btnCancel\">ยกเลิก</button><button id=\"btnVerify\">ตรวจสอบรหัส</button></div>\n    </div>\n  </div>\n\n  <?!= include_('Common') ?>\n  <?!= include_('Stamp') ?>\n  <script>\n    var INV_ID = <?!= js_(invId) ?>, BRANCH = <?!= js_(branch) ?>;\n    var token = SS.getItem('dealerToken'), current = null, pad = null, chosen = null, searchTimer = null;\n    $('brand').innerHTML = brandBar(BRANCH);\n\n    function show(v) { ['vLogin', 'vList', 'vDoc'].forEach(function (x) { $(x).classList.toggle('hidden', x !== v); }); $('btnLogout').classList.toggle('hidden', v === 'vLogin'); window.scrollTo(0, 0); }\n\n    /* ---------- ค้นหาร้าน + ยืนยันตัวตน ---------- */\n    $('q').oninput = function () {\n      clearTimeout(searchTimer);\n      var q = this.value.trim();\n      if (q.length < 2) { $('results').innerHTML = ''; return; }\n      searchTimer = setTimeout(async function () {\n        try {\n          var list = await api('dealerSearch', q);\n          $('results').innerHTML = list.length ? list.map(function (d, i) {\n            return '<div class=\"shop\" data-i=\"' + i + '\"><span class=\"nm\">' + esc(d.name) + '</span><span class=\"code\">' + esc(d.sgMasked) + '</span></div>';\n          }).join('') : '<div class=\"muted\" style=\"margin-top:10px\">ไม่พบร้านค้า</div>';\n          Array.prototype.forEach.call(document.querySelectorAll('.shop'), function (el) { el.onclick = function () { openModal(list[el.dataset.i]); }; });\n        } catch (e) { toast(e.message); }\n      }, 300);\n    };\n    function openModal(d) {\n      chosen = d; $('mShop').textContent = d.name; $('mSg').textContent = d.sgMasked;\n      $('pin').value = ''; $('mErr').classList.add('hidden'); $('modal').classList.remove('hidden'); setTimeout(function () { $('pin').focus(); }, 50);\n    }\n    $('btnCancel').onclick = function () { $('modal').classList.add('hidden'); };\n    async function verify() {\n      $('btnVerify').disabled = true; $('mErr').classList.add('hidden');\n      try {\n        var r = await api('dealerLogin', chosen.key, $('pin').value, deviceId());\n        token = r.token; SS.setItem('dealerToken', token); SS.setItem('dealerName', r.name);\n        $('modal').classList.add('hidden'); await afterLogin();\n      } catch (e) { $('mErrTxt').textContent = e.message; $('mErr').classList.remove('hidden'); $('pin').select(); }\n      finally { $('btnVerify').disabled = false; }\n    }\n    $('btnVerify').onclick = verify;\n    $('pin').onkeydown = function (e) { if (e.key === 'Enter') verify(); };\n    $('pin').oninput = function () { this.value = this.value.replace(/\\D/g, ''); };\n\n    async function afterLogin() {\n      if (INV_ID) { var id = INV_ID; INV_ID = ''; await openDoc(id); } else await loadList();\n    }\n\n    /* ---------- รายการเอกสาร ---------- */\n    async function loadList() {\n      busy(true);\n      try {\n        var r = await api('dealerListInvoices', token);\n        show('vList');\n        $('shopName').textContent = r.name;\n        var pending = r.invoices.filter(function (i) { return i.status === 'NEW'; }).length;\n        $('summary').innerHTML = 'เอกสารทั้งหมด ' + r.invoices.length + ' รายการ · <b>ยังไม่รับทราบ ' + pending + ' รายการ</b>';\n        $('list').innerHTML = r.invoices.length ? r.invoices.map(function (i) {\n          var isNew = i.status === 'NEW';\n          return '<div class=\"card inv' + (isNew ? ' unread' : '') + '\" data-id=\"' + esc(i.id) + '\">' +\n            '<div class=\"main\"><div class=\"no\">INV ' + esc(i.invoiceNo || '-') + '</div>' +\n            '<div class=\"muted\">วันที่เอกสาร ' + esc(i.docDate || '-') + (i.total ? ' · ยอดรวม ' + esc(i.total) + ' บาท' : '') + '</div>' +\n            '<div class=\"muted\">ส่งมาเมื่อ ' + esc(fmtTime(i.uploadedAt)) + '</div></div>' +\n            (isNew ? '<span class=\"badge new\">● ยังไม่รับทราบ</span>' : '<span class=\"badge signed\">✓ รับทราบแล้ว</span>') + '</div>';\n        }).join('') : '<div class=\"card muted\" style=\"text-align:center\">ยังไม่มีเอกสาร</div>';\n        Array.prototype.forEach.call(document.querySelectorAll('.inv'), function (el) { el.onclick = function () { openDoc(el.dataset.id); }; });\n      } catch (e) { toast(e.message); } finally { busy(false); }\n    }\n\n    /* ---------- เปิดเอกสาร / เซ็น ---------- */\n    async function openDoc(id) {\n      busy(true, 'กำลังเปิดเอกสาร…');\n      try {\n        var r = await api('dealerOpenInvoice', token, id);\n        current = r; current.bytes = b64ToBytes(r.pdfBase64); delete current.pdfBase64;\n        show('vDoc');\n        var inv = r.invoice, signed = inv.status === 'SIGNED';\n        $('docTitle').textContent = 'INV ' + (inv.invoiceNo || '-');\n        $('docBadge').innerHTML = signed ? '<span class=\"badge signed\">✓ รับทราบแล้ว</span>' : '<span class=\"badge new\">● ยังไม่รับทราบ</span>';\n        $('docSub').textContent = 'วันที่เอกสาร ' + (inv.docDate || '-') + (inv.total ? ' · ยอดรวม ' + inv.total + ' บาท' : '');\n        $('signArea').classList.toggle('hidden', signed);\n        $('signedArea').classList.toggle('hidden', !signed);\n        $('signedWhen').textContent = fmtTime(inv.signedAt);\n        $('emailInfo').textContent = inv.emailStatus === 'SENT' ? 'ส่งต้นฉบับลูกค้าไปที่อีเมลของร้านแล้ว' : '';\n        await renderPdf(current.bytes, $('pdfView'));\n        if (!signed) { $('agree').checked = false; pad = new SigPad($('sig'), update); $('btnClear').onclick = function () { pad.clear(); }; }\n      } catch (e) { toast(e.message); await loadList(); } finally { busy(false); }\n    }\n    function update() { $('btnSign').disabled = !(pad && !pad.isEmpty() && $('agree').checked); }\n    async function doSign() {\n      $('signErr').textContent = '';\n      if (!current.anchors.length) { $('signErr').textContent = 'ไม่พบตำแหน่งช่องเซ็นในเอกสาร กรุณาติดต่อเจ้าหน้าที่'; return; }\n      $('btnSign').disabled = true; busy(true, 'กำลังบันทึกลายเซ็น…');\n      try {\n        var png = pad.toPngBytes();\n        var signed = await PdfLogic.stamp(PDFLib, current.bytes, { deliver: png }, current.anchors, null);\n        var custPdf = await PdfLogic.subset(PDFLib, [signed], [PdfLogic.customerPages(current.pageLabels)]);\n        var r = await api('dealerSubmitSigned', token, current.invoice.id, bytesToB64(signed), bytesToB64(custPdf), bytesToB64(png), { ua: navigator.userAgent });\n        toast(r.email && r.email.sent ? 'ลงนามเรียบร้อย · ส่งต้นฉบับลูกค้าเข้าอีเมลแล้ว' : 'ลงนามเรียบร้อย');\n        await openDoc(current.invoice.id);\n      } catch (e) { $('signErr').textContent = e.message; update(); } finally { busy(false); }\n    }\n    $('agree').onchange = update;\n    $('btnSign').onclick = doSign;\n    $('btnBack').onclick = loadList;\n    $('btnDownload').onclick = function () { downloadBytes(current.bytes, 'INV_' + (current.invoice.invoiceNo || current.invoice.id) + '_ต้นฉบับลูกค้า.pdf'); };\n    $('btnLogout').onclick = function () { api('logout', token).catch(function () {}); SS.clear(); location.reload(); };\n\n    if (token) afterLogin().catch(function () { show('vLogin'); }); else show('vLogin');\n  </script>\n</body>\n</html>\n", "Common": "<script src=\"https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/build/pdf.min.js\" integrity=\"sha384-/1qUCSGwTur9vjf/z9lmu/eCUYbpOTgSjmpbMQZ1/CtX2v/WcAIKqRv+U1DUCG6e\" crossorigin=\"anonymous\"></script>\n<script src=\"https://cdn.jsdelivr.net/npm/pdf-lib@1.17.1/dist/pdf-lib.min.js\" integrity=\"sha384-weMABwrltA6jWR8DDe9Jp5blk+tZQh7ugpCsF3JwSA53WZM9/14PjS5LAJNHNjAI\" crossorigin=\"anonymous\"></script>\n<script>\n  pdfjsLib.GlobalWorkerOptions.workerSrc = 'https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/build/pdf.worker.min.js';\n\n  function mkStore(name) {\n    try { var s = window[name]; s.setItem('_t', '1'); s.removeItem('_t'); return s; }\n    catch (e) { var m = {}; return { getItem: function (k) { return k in m ? m[k] : null; }, setItem: function (k, v) { m[k] = String(v); }, removeItem: function (k) { delete m[k]; }, clear: function () { m = {}; } }; }\n  }\n  var SS = mkStore('sessionStorage'), LS = mkStore('localStorage');\n  function $(id) { return document.getElementById(id); }\n  function esc(s) { return String(s == null ? '' : s).replace(/[&<>\"']/g, function (c) { return ({'&':'&amp;','<':'&lt;','>':'&gt;','\"':'&quot;',\"'\":'&#39;'})[c]; }); }\n  function deviceId() {\n    var k = 'design_device', v = LS.getItem(k);\n    if (!v) { v = (crypto.randomUUID ? crypto.randomUUID() : String(Math.random()).slice(2) + Date.now()); LS.setItem(k, v); }\n    return v;\n  }\n  /** เรียกฟังก์ชันฝั่งเซิร์ฟเวอร์แบบ Promise */\n  function api(fn) {\n    var args = Array.prototype.slice.call(arguments, 1);\n    return new Promise(function (resolve, reject) {\n      google.script.run.withSuccessHandler(resolve).withFailureHandler(function (e) {\n        var msg = String((e && e.message) || e).replace(/^(Exception|Error):\\s*/, '');\n        if (/SESSION_EXPIRED/.test(msg)) { SS.clear(); toast('หมดเวลาการใช้งาน กรุณาเข้าระบบใหม่'); setTimeout(function () { location.reload(); }, 1200); }\n        reject(new Error(msg));\n      })[fn].apply(null, args);\n    });\n  }\n  function toast(msg) { var t = document.createElement('div'); t.className = 'toast'; t.textContent = msg; document.body.appendChild(t); setTimeout(function () { t.remove(); }, 3200); }\n  function busy(on, msg) {\n    var o = $('busy'); if (!o) { o = document.createElement('div'); o.id = 'busy'; o.className = 'overlay'; document.body.appendChild(o); }\n    o.textContent = msg || 'กำลังโหลด…'; o.classList.toggle('hidden', !on);\n  }\n  function b64ToBytes(b64) { var bin = atob(b64), u = new Uint8Array(bin.length); for (var i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i); return u; }\n  function bytesToB64(bytes) { var s = '', ch = 0x8000; for (var i = 0; i < bytes.length; i += ch) s += String.fromCharCode.apply(null, bytes.subarray(i, i + ch)); return btoa(s); }\n  function fmtTime(iso) { if (!iso) return '-'; var p = iso.split('T'), d = p[0].split('-'); return d[2] + '/' + d[1] + '/' + d[0] + ' ' + (p[1] || '').slice(0, 5); }\n  function fmtDate(iso) { return iso ? fmtTime(iso).slice(0, 10) : '-'; }\n  function downloadBytes(bytes, name) {\n    var url = URL.createObjectURL(new Blob([bytes], { type: 'application/pdf' }));\n    var a = document.createElement('a'); a.href = url; a.download = name; document.body.appendChild(a); a.click(); a.remove();\n    setTimeout(function () { URL.revokeObjectURL(url); }, 5000);\n  }\n  async function renderPdf(bytes, container) {\n    container.innerHTML = '';\n    var doc = await pdfjsLib.getDocument({ data: bytes.slice() }).promise;\n    for (var p = 1; p <= doc.numPages; p++) {\n      var page = await doc.getPage(p), vp = page.getViewport({ scale: 2 });\n      var c = document.createElement('canvas'); c.width = vp.width; c.height = vp.height; container.appendChild(c);\n      await page.render({ canvasContext: c.getContext('2d'), viewport: vp }).promise;\n    }\n  }\n  function brandBar(branch) {\n    return '<div class=\"brand\"><span class=\"jm\">Jaymart</span><span class=\"mb\">MOBILE</span><span class=\"br\">' + esc(branch) + '</span></div>';\n  }\n\n  /** กรอบเซ็นลายมือ */\n  function SigPad(canvas, onChange) {\n    var ctx, drawing = false, last = null, dirty = false, bbox = null;\n    function resize() {\n      var r = canvas.getBoundingClientRect(), dpr = window.devicePixelRatio || 1;\n      canvas.width = Math.max(1, r.width * dpr); canvas.height = Math.max(1, r.height * dpr);\n      ctx = canvas.getContext('2d'); ctx.scale(dpr, dpr);\n      ctx.lineCap = 'round'; ctx.lineJoin = 'round'; ctx.strokeStyle = '#0d1f80'; ctx.fillStyle = '#0d1f80'; ctx.lineWidth = 2.6;\n      dirty = false; bbox = null; onChange && onChange();\n    }\n    function pos(e) { var r = canvas.getBoundingClientRect(); return { x: e.clientX - r.left, y: e.clientY - r.top }; }\n    function grow(p) { bbox = bbox ? { x0: Math.min(bbox.x0, p.x), y0: Math.min(bbox.y0, p.y), x1: Math.max(bbox.x1, p.x), y1: Math.max(bbox.y1, p.y) } : { x0: p.x, y0: p.y, x1: p.x, y1: p.y }; }\n    canvas.onpointerdown = function (e) { e.preventDefault(); canvas.setPointerCapture(e.pointerId); drawing = true; last = pos(e); grow(last); ctx.beginPath(); ctx.arc(last.x, last.y, 1.2, 0, 7); ctx.fill(); };\n    canvas.onpointermove = function (e) { if (!drawing) return; e.preventDefault(); var p = pos(e); ctx.beginPath(); ctx.moveTo(last.x, last.y); ctx.lineTo(p.x, p.y); ctx.stroke(); last = p; grow(p); dirty = true; onChange && onChange(); };\n    canvas.onpointerup = canvas.onpointercancel = function () { drawing = false; };\n    this.clear = resize;\n    this.isEmpty = function () { return !dirty || !bbox || (bbox.x1 - bbox.x0 < 15 && bbox.y1 - bbox.y0 < 15); };\n    /** ตัดขอบว่างแล้วคืนเป็น canvas */\n    this.trimmed = function () {\n      var dpr = window.devicePixelRatio || 1, pad = 6;\n      var x = Math.max(0, (bbox.x0 - pad) * dpr), y = Math.max(0, (bbox.y0 - pad) * dpr);\n      var w = Math.min(canvas.width - x, (bbox.x1 - bbox.x0 + 2 * pad) * dpr), h = Math.min(canvas.height - y, (bbox.y1 - bbox.y0 + 2 * pad) * dpr);\n      var o = document.createElement('canvas'); o.width = w; o.height = h; o.getContext('2d').drawImage(canvas, x, y, w, h, 0, 0, w, h);\n      return o;\n    };\n    this.toPngBytes = function () { return canvasToPng(this.trimmed()); };\n    resize();\n  }\n  function canvasToPng(c) { return b64ToBytes(c.toDataURL('image/png').split(',')[1]); }\n</script>\n", "Stamp": "<script>\n/* ===== Shared PDF logic (Admin + Dealer pages, and test/) ===== */\nvar PdfLogic = (function () {\n  // ช่องเซ็น 3 ช่อง: ร้านค้า = Deliver, พนักงานที่อัปโหลด = Receiver, Manager = ผู้มีอำนาจลงนาม\n  var ROLES = [\n    { role: 'deliver',  re: /ผู้ส่งสินค้า\\s*\\/\\s*Deliver/i },\n    { role: 'receiver', re: /ผู้รับสินค้า\\s*\\/\\s*Receiver/i },\n    { role: 'manager',  re: /ผู้มีอำนาจลงนาม/ }\n  ];\n  var DATE_LABEL = /วันที่\\s*\\/\\s*Date\\s*\\.{3,}/i;\n  var PAGE_LABEL = /(ต้นฉบับลูกค้า|สำเนาบัญชี|สำเนาคลังสินค้า|ต้นฉบับ\\S*|สำเนา\\S*)/;\n\n  function norm(s) { return String(s || '').replace(/\\s+/g, ' ').trim(); }\n\n  /** อ่านข้อมูลจาก PDF: Customer Code, เลขที่เอกสาร, วันที่, ยอดรวม, ชื่อหน้า (ต้นฉบับ/สำเนา) และตำแหน่งช่องเซ็นทุกหน้า */\n  async function extract(pdfjsLib, bytes) {\n    var doc = await pdfjsLib.getDocument({ data: bytes }).promise;\n    var info = { pages: doc.numPages, customerCodes: [], invoiceNo: '', docDate: '', total: '', anchors: [], pageLabels: [] };\n    for (var p = 1; p <= doc.numPages; p++) {\n      var page = await doc.getPage(p);\n      var items = (await page.getTextContent()).items.map(function (it) {\n        return { s: norm(it.str), x: it.transform[4], y: it.transform[5], w: it.width };\n      }).filter(function (it) { return it.s; });\n\n      var label = '';\n      items.forEach(function (it) {\n        var m = it.s.match(/Customer\\s*Code\\s*:?\\s*(\\d{6,})/i);\n        if (m && info.customerCodes.indexOf(m[1]) < 0) info.customerCodes.push(m[1]);\n        if (!info.invoiceNo) { var b = it.s.match(/^\\*(\\d{8,20})\\*$/); if (b) info.invoiceNo = b[1]; }\n        if (!info.docDate) { var d = it.s.match(/Date\\s*:\\s*(\\d{1,2}\\/\\d{1,2}\\/\\d{2,4})/i); if (d) info.docDate = d[1]; }\n        if (!label && it.y > 700) { var l = it.s.match(PAGE_LABEL); if (l) label = l[1]; }\n        if (!info.total && /Total/i.test(it.s) && /รวม/.test(it.s)) {\n          var right = items.filter(function (o) { return Math.abs(o.y - it.y) < 3 && o.x > it.x && /^[\\d,]+\\.\\d{2}$/.test(o.s); });\n          if (right.length) info.total = right[right.length - 1].s;\n        }\n      });\n      info.pageLabels.push(label);\n      if (!info.invoiceNo) {\n        var noLbl = items.filter(function (it) { return /N[0O]\\.\\s*:/.test(it.s); })[0];\n        if (noLbl) {\n          var cand = items.filter(function (o) { return /^\\d{10,20}$/.test(o.s) && o.y < noLbl.y && noLbl.y - o.y < 25; })[0];\n          if (cand) info.invoiceNo = cand.s;\n        }\n      }\n      ROLES.forEach(function (R) {\n        items.filter(function (it) { return R.re.test(it.s); }).forEach(function (lbl) {\n          var cx = lbl.x + lbl.w / 2;\n          var line = items.filter(function (o) { return /^\\.{10,}$/.test(o.s) && o.y > lbl.y && o.y - lbl.y < 40 && o.x <= cx && o.x + o.w >= cx; })[0];\n          var date = items.filter(function (o) { return DATE_LABEL.test(o.s) && o.y < lbl.y && lbl.y - o.y < 40 && o.x <= cx && o.x + o.w >= cx; })[0];\n          info.anchors.push({\n            role: R.role, page: p - 1,\n            sig: { cx: cx, baseY: line ? line.y + 1 : lbl.y + 16, maxW: line ? Math.min(line.w, 130) : 110 },\n            date: date ? { x: date.x, y: date.y, w: date.w, s: date.s } : null\n          });\n        });\n      });\n    }\n    return info;\n  }\n\n  function isCustomerPage(label) { return /ต้นฉบับ/.test(label || ''); }\n  /** หน้าที่เป็น \"ต้นฉบับลูกค้า\" (ส่งอีเมลให้ร้านค้า) — ถ้าไม่พบชื่อหน้า ใช้หน้าแรก */\n  function customerPages(labels) {\n    var idx = []; (labels || []).forEach(function (l, i) { if (isCustomerPage(l)) idx.push(i); });\n    return idx.length ? idx : [0];\n  }\n  /** หน้าสำเนา (บัญชี/คลังสินค้า) สำหรับพิมพ์ = ทุกหน้าที่ไม่ใช่ต้นฉบับลูกค้า */\n  function copyPages(labels, nPages) {\n    var cust = customerPages(labels), idx = [];\n    for (var i = 0; i < nPages; i++) if (cust.indexOf(i) < 0) idx.push(i);\n    return idx;\n  }\n\n  /**\n   * วางลายเซ็น/วันที่ทับบนหน้าเดิม (ไม่แก้เนื้อหาเดิม)\n   * sigs = { deliver: pngBytes, receiver: pngBytes, manager: pngBytes } — ใส่เฉพาะที่ต้องการ\n   * dateStr = 'dd/mm/yyyy' หรือ null (ไม่เขียนวันที่)\n   */\n  async function stamp(PDFLib, pdfBytes, sigs, anchors, dateStr) {\n    var pdf = await PDFLib.PDFDocument.load(pdfBytes, { updateMetadata: false });\n    var imgs = {};\n    for (var k in sigs) if (sigs[k]) imgs[k] = await pdf.embedPng(sigs[k]);\n    var font = await pdf.embedFont(PDFLib.StandardFonts.Helvetica);\n    var ink = PDFLib.rgb(0.05, 0.12, 0.5);\n    var pages = pdf.getPages();\n    anchors.forEach(function (a) {\n      var page = pages[a.page]; if (!page) return;\n      var png = imgs[a.role || 'deliver'];\n      if (png) {\n        var sc = Math.min(a.sig.maxW / png.width, 30 / png.height);\n        var w = png.width * sc, h = png.height * sc;\n        page.drawImage(png, { x: a.sig.cx - w / 2, y: a.sig.baseY + 1.5, width: w, height: h });\n      }\n      if (a.date && dateStr) {\n        var parts = dateStr.split('/');\n        var dots = a.date.s.replace(/^.*?Date\\s*/i, '');\n        var prefixRatio = (a.date.s.length - dots.length) / a.date.s.length;\n        var dotsX = a.date.x + a.date.w * prefixRatio + 4, dotsW = a.date.w * (1 - prefixRatio) - 4;\n        var total = dots.length, acc = 0, size = 8.5;\n        dots.split('/').forEach(function (seg, i) {\n          var segX = dotsX + dotsW * (acc / total), segW = dotsW * (seg.length / total);\n          var t = parts[i] || '', tw = font.widthOfTextAtSize(t, size);\n          page.drawText(t, { x: segX + (segW - tw) / 2, y: a.date.y + 1.5, size: size, font: font, color: ink });\n          acc += seg.length + 1;\n        });\n      }\n    });\n    return await pdf.save({ useObjectStreams: false, updateFieldAppearances: false });\n  }\n\n  /** สร้าง PDF ใหม่จากบางหน้า (หน้าเหมือนเดิมทุกอย่าง) — ใช้แยกต้นฉบับลูกค้า / สำเนาสำหรับพิมพ์ */\n  async function subset(PDFLib, pdfBytesList, pageIdxList) {\n    var out = await PDFLib.PDFDocument.create();\n    for (var n = 0; n < pdfBytesList.length; n++) {\n      var src = await PDFLib.PDFDocument.load(pdfBytesList[n], { updateMetadata: false });\n      var pages = await out.copyPages(src, pageIdxList[n]);\n      pages.forEach(function (pg) { out.addPage(pg); });\n    }\n    return await out.save({ useObjectStreams: false });\n  }\n\n  return { extract: extract, stamp: stamp, subset: subset, customerPages: customerPages, copyPages: copyPages, ROLES: ROLES };\n})();\nif (typeof module !== 'undefined') module.exports = PdfLogic;\n</script>\n", "Style": "<link rel=\"preconnect\" href=\"https://fonts.googleapis.com\">\n<link rel=\"preconnect\" href=\"https://fonts.gstatic.com\" crossorigin>\n<link href=\"https://fonts.googleapis.com/css2?family=Prompt:wght@400;500;600;700&display=swap\" rel=\"stylesheet\">\n<style>\n  :root {\n    --red:#c8102e; --red-dark:#a50d25; --red-soft:#fdecee; --red-line:#f3a6b1;\n    --ink:#1f2328; --muted:#6b7280; --line:#e5e7eb; --bg:#f4f4f5; --grey-btn:#6b7480;\n    --green:#0f8a4b; --green-soft:#e8f7ee; --amber:#b45309; --amber-soft:#fff5e6;\n  }\n  * { box-sizing:border-box; }\n  body { margin:0; font-family:\"Prompt\",\"Noto Sans Thai\",Tahoma,sans-serif; color:var(--ink); background:var(--bg); font-size:15px; }\n  .wrap { max-width:560px; margin:0 auto; padding:28px 18px 40px; }\n  .wrap.wide { max-width:1240px; }\n\n  /* แถบหัว Jaymart MOBILE | สาขา */\n  .brand { display:inline-flex; align-items:center; gap:12px; background:var(--red); color:#fff; border-radius:999px; padding:6px 18px 6px 6px; box-shadow:0 6px 16px rgba(200,16,46,.28); max-width:100%; }\n  .brand .jm { background:#fff; color:var(--red); font-weight:700; border-radius:999px; padding:6px 18px; }\n  .brand .mb { font-weight:700; letter-spacing:.5px; }\n  .brand .br { border-left:1px solid rgba(255,255,255,.55); padding-left:12px; white-space:nowrap; overflow:hidden; text-overflow:ellipsis; }\n  .topbar { display:flex; align-items:center; gap:10px; flex-wrap:wrap; }\n  .topbar .spacer { flex:1; }\n\n  h1.title { font-size:24px; font-weight:700; margin:26px 0 4px; }\n  .sub { color:var(--muted); font-size:14px; margin-bottom:18px; }\n  .sub b { color:var(--red); }\n\n  .card { background:#fff; border:1px solid var(--line); border-radius:16px; padding:20px; margin-bottom:14px; }\n  .card.accent { border-top:4px solid var(--red); }\n  label.f { display:block; font-weight:600; margin:0 0 8px; }\n  input[type=text], input[type=password], input[type=search], select, textarea {\n    width:100%; font:inherit; padding:12px 14px; border:1px solid #d1d5db; border-radius:10px; background:#fff; color:var(--ink); }\n  input:focus, select:focus { outline:none; border-color:var(--red); box-shadow:0 0 0 3px rgba(200,16,46,.12); }\n\n  button, .btn { font:inherit; font-weight:600; border:0; border-radius:999px; padding:10px 22px; cursor:pointer; background:var(--red); color:#fff; display:inline-flex; align-items:center; gap:6px; justify-content:center; text-decoration:none; }\n  button:hover { filter:brightness(.95); }\n  button.grey { background:var(--grey-btn); }\n  button.light { background:#fff; color:var(--ink); border:1px solid var(--line); }\n  button.soft { background:var(--red-soft); color:var(--red); }\n  button.sm { padding:6px 14px; font-size:13px; }\n  button.block { width:100%; padding:14px; font-size:16px; }\n  button:disabled { opacity:.45; cursor:not-allowed; }\n\n  /* ผลการค้นหาร้าน */\n  .results { margin-top:10px; }\n  .shop { display:flex; align-items:center; gap:10px; padding:12px 14px; border:1px solid var(--line); border-radius:12px; margin-top:8px; cursor:pointer; background:#fff; }\n  .shop:hover { border-color:var(--red-line); background:#fffafa; }\n  .shop .nm { flex:1; font-weight:500; }\n  .shop .code { color:var(--muted); font-size:13px; font-family:ui-monospace,Menlo,Consolas,monospace; }\n\n  /* Modal ยืนยันตัวตน */\n  .modal-bg { position:fixed; inset:0; background:rgba(40,40,40,.5); display:flex; align-items:center; justify-content:center; padding:16px; z-index:30; }\n  .modal { background:#fff; border-radius:18px; width:100%; max-width:520px; padding:30px 28px 26px; text-align:center; box-shadow:0 20px 60px rgba(0,0,0,.25); }\n  .modal h2 { margin:0 0 20px; font-size:26px; font-weight:700; color:#3a3f45; }\n  .shopname { background:#f5f6f7; border:1px solid var(--line); border-radius:10px; padding:10px; font-weight:600; color:#4b5058; }\n  .sgbox { margin-top:12px; background:var(--red-soft); border:1px dashed var(--red-line); border-radius:10px; padding:10px; }\n  .sgbox small { color:var(--muted); display:block; }\n  .sgbox .sg { color:var(--red); font-family:ui-monospace,Menlo,Consolas,monospace; font-weight:700; font-size:22px; letter-spacing:3px; }\n  .hint { color:#4b5058; margin:16px 0 14px; }\n  .pin { text-align:center; font-size:22px !important; letter-spacing:10px; font-weight:700; font-family:ui-monospace,Menlo,Consolas,monospace !important; border:1.5px solid var(--red-line) !important; padding:12px !important; }\n  .errbar { background:#efefef; margin:18px -28px 0; padding:10px 18px; color:#4b5058; font-size:14px; display:flex; align-items:center; justify-content:center; gap:8px; }\n  .errbar .ico { width:22px; height:22px; border-radius:50%; background:#f06a6a; color:#fff; font-weight:700; display:inline-flex; align-items:center; justify-content:center; flex:none; }\n  .actions { display:flex; gap:10px; justify-content:center; margin-top:22px; }\n\n  /* รายการเอกสาร */\n  .inv { display:flex; align-items:center; gap:12px; cursor:pointer; }\n  .inv:hover { border-color:var(--red-line); }\n  .inv.unread { border-left:5px solid var(--red); }\n  .inv .main { flex:1; min-width:0; }\n  .inv .no { font-weight:700; font-size:16px; }\n  .muted { color:var(--muted); font-size:13px; }\n  .badge { display:inline-block; font-size:12px; padding:3px 10px; border-radius:999px; font-weight:600; white-space:nowrap; }\n  .badge.new { background:var(--red-soft); color:var(--red); }\n  .badge.signed { background:var(--green-soft); color:var(--green); }\n  .badge.warn { background:var(--amber-soft); color:var(--amber); }\n  .badge.grey { background:#f1f1f1; color:#555; }\n\n  .pdfwrap { background:#5b5e62; padding:8px; border-radius:12px; overflow:auto; max-height:72vh; }\n  .pdfwrap canvas { display:block; margin:0 auto 8px; max-width:100%; background:#fff; }\n  .sigbox { border:2px dashed #c9ccd1; border-radius:12px; background:#fff; touch-action:none; width:100%; height:190px; display:block; }\n\n  /* หลังบ้าน */\n  .tabs { display:flex; gap:6px; margin:20px 0 14px; flex-wrap:wrap; }\n  .tabs button { background:#fff; color:var(--ink); border:1px solid var(--line); }\n  .tabs button.on { background:var(--red); color:#fff; border-color:var(--red); }\n  .tiles { display:grid; grid-template-columns:repeat(auto-fit,minmax(160px,1fr)); gap:12px; margin-bottom:14px; }\n  .tile { background:#fff; border:1px solid var(--line); border-radius:14px; padding:14px 16px; cursor:pointer; }\n  .tile .n { font-size:28px; font-weight:700; line-height:1.2; }\n  .tile .l { color:var(--muted); font-size:13px; }\n  .tile.red .n { color:var(--red); } .tile.green .n { color:var(--green); } .tile.amber .n { color:var(--amber); }\n  table { width:100%; border-collapse:collapse; font-size:14px; }\n  th, td { text-align:left; padding:9px 8px; border-bottom:1px solid var(--line); vertical-align:middle; }\n  th { color:var(--muted); font-weight:500; font-size:13px; white-space:nowrap; }\n  td.num, th.num { text-align:right; }\n  tr.click { cursor:pointer; } tr.click:hover td { background:#fffafa; }\n  .drop { border:2px dashed #d1d5db; border-radius:14px; padding:26px; text-align:center; cursor:pointer; display:block; color:#4b5058; }\n  .drop.over { background:var(--red-soft); border-color:var(--red); }\n  .row { display:flex; gap:8px; align-items:center; flex-wrap:wrap; }\n  .row .spacer { flex:1; }\n  .err { color:var(--red); min-height:1.3em; margin-top:8px; font-size:14px; }\n  .hidden { display:none !important; }\n  .toast { position:fixed; bottom:22px; left:50%; transform:translateX(-50%); background:#222; color:#fff; padding:10px 20px; border-radius:999px; z-index:60; font-size:14px; max-width:90vw; text-align:center; }\n  .overlay { position:fixed; inset:0; background:rgba(255,255,255,.75); display:flex; align-items:center; justify-content:center; z-index:50; font-weight:600; color:var(--red); }\n  #printArea { display:none; }\n\n  @media (max-width:600px) {\n    .wrap { padding:18px 12px 30px; }\n    .brand { gap:8px; padding-right:12px; font-size:14px; }\n    .brand .jm { padding:5px 12px; }\n    h1.title { font-size:21px; }\n    .modal { padding:24px 18px 20px; } .modal h2 { font-size:22px; } .errbar { margin:16px -18px 0; }\n  }\n  @media print {\n    @page { size:A4; margin:0; }\n    body { background:#fff; }\n    body > *:not(#printArea) { display:none !important; }\n    #printArea { display:block !important; }\n    #printArea img { width:210mm; height:297mm; display:block; page-break-after:always; break-after:page; }\n    #printArea img:last-child { page-break-after:auto; break-after:auto; }\n  }\n\n  /* ===== App shell (หลังบ้าน): แถบเมนูด้านข้าง + เนื้อหา ===== */\n  .app { display:grid; grid-template-columns:240px 1fr; min-height:100vh; }\n  .side { background:#fff; border-right:1px solid var(--line); padding:18px 14px; display:flex; flex-direction:column; gap:6px; position:sticky; top:0; height:100vh; }\n  .side .brand { font-size:13px; box-shadow:none; margin-bottom:14px; }\n  .side .brand .br { display:none; }\n  .nav { display:flex; flex-direction:column; gap:4px; }\n  .nav button { background:transparent; color:#3d444d; justify-content:flex-start; border-radius:12px; padding:11px 14px; font-weight:500; width:100%; gap:12px; }\n  .nav button:hover { background:#f6f6f7; filter:none; }\n  .nav button.on { background:var(--red-soft); color:var(--red); font-weight:600; }\n  .nav .ic { width:20px; text-align:center; font-size:17px; }\n  .nav .cnt { margin-left:auto; background:var(--red); color:#fff; border-radius:999px; font-size:12px; padding:1px 8px; font-weight:600; }\n  .nav .cnt.hidden { display:none; }\n  .me { margin-top:auto; border-top:1px solid var(--line); padding-top:14px; display:flex; gap:10px; align-items:center; }\n  .me .av { width:38px; height:38px; border-radius:50%; background:var(--red); color:#fff; display:flex; align-items:center; justify-content:center; font-weight:700; flex:none; }\n  .me .who { min-width:0; flex:1; line-height:1.25; } .me .who b { display:block; overflow:hidden; text-overflow:ellipsis; white-space:nowrap; font-size:14px; }\n  .me .who span { color:var(--muted); font-size:12px; }\n  .content { padding:26px 30px 60px; min-width:0; max-width:1300px; }\n  .pagehead { display:flex; align-items:flex-end; gap:12px; flex-wrap:wrap; margin-bottom:18px; }\n  .pagehead h2 { margin:0; font-size:24px; } .pagehead .sub { margin:0; }\n  .tile { display:flex; gap:12px; align-items:center; transition:transform .12s, box-shadow .12s; }\n  .tile:hover { transform:translateY(-2px); box-shadow:0 6px 16px rgba(0,0,0,.07); }\n  .tile .ico { width:42px; height:42px; border-radius:12px; display:flex; align-items:center; justify-content:center; font-size:20px; background:#f1f2f4; flex:none; }\n  .tile.red .ico { background:var(--red-soft); } .tile.green .ico { background:var(--green-soft); } .tile.amber .ico { background:var(--amber-soft); }\n  .bar { height:6px; border-radius:999px; background:#eee; overflow:hidden; min-width:70px; }\n  .bar i { display:block; height:100%; background:var(--green); border-radius:999px; }\n  table thead th { position:sticky; top:0; background:#fafafa; z-index:1; }\n  tbody tr:hover td { background:#fcfcfd; }\n  .upload { display:grid; grid-template-columns:1fr auto; gap:18px; align-items:center; }\n  .upload .drop { padding:18px; }\n  .sigstat { display:flex; flex-direction:column; gap:6px; font-size:13px; min-width:230px; }\n  .sigstat div { display:flex; align-items:center; gap:8px; } .sigstat img { height:26px; }\n  #upCtx { display:flex; flex-direction:column; gap:6px; }\n  .tbl { min-width:1150px; } .tbl td:nth-child(4) { min-width:210px; } .tbl td { white-space:nowrap; } .tbl td:nth-child(4), .tbl td:nth-child(7) { white-space:normal; }\n  .center-page { max-width:480px; margin:6vh auto 0; }\n  @media (max-width:860px) {\n    .app { grid-template-columns:1fr; padding-bottom:70px; }\n    .side { position:fixed; bottom:0; left:0; right:0; top:auto; height:auto; flex-direction:row; padding:6px 8px; z-index:20; border-top:1px solid var(--line); border-right:0; }\n    .side .brand, .side .me { display:none; }\n    .nav { flex-direction:row; width:100%; justify-content:space-around; }\n    .nav button { flex-direction:column; gap:2px; padding:6px 4px; font-size:11px; justify-content:center; }\n    .nav .cnt { position:absolute; margin:0; transform:translate(16px,-10px); }\n    .content { padding:16px 12px; }\n    .upload { grid-template-columns:1fr; }\n  }\n</style>\n"};
