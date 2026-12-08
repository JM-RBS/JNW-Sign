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
