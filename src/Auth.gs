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
