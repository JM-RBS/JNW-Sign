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
