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
