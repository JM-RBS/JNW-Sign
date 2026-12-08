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
