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
