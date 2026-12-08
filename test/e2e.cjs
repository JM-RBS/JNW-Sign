// E2E: จำลอง Apps Script ใน Node + เปิดหน้าเว็บจริงใน Chromium
const fs = require('fs'), assert = require('assert');
const H = require('./harness.cjs');
const PDF = process.argv[2];
if (!PDF) { console.error('usage: node test/e2e.cjs <invoice.pdf>'); process.exit(1); }
process.chdir(require('os').tmpdir());
const ok = (m) => console.log('  ✓', m);

(async () => {
  const browser = await H.chromium.launch();
  const mkPage = async (tpl, vars, vp) => {
    const page = await browser.newPage({ viewport: vp || { width: 1360, height: 900 }, deviceScaleFactor: 1 });
    page.on('pageerror', e => { console.log('PAGEERROR', e.message); process.exitCode = 1; });
    await page.exposeFunction('__gas', (fn, args) => {
      try { if (fn.endsWith('_') || typeof H.ctx[fn] !== 'function') throw new Error('private'); return JSON.stringify({ val: H.ctx[fn](...JSON.parse(args)) ?? null }); }
      catch (e) { return JSON.stringify({ err: e.message }); }
    });
    await page.route('https://cdn.jsdelivr.net/npm/**', r => {
      const u = new URL(r.request().url()).pathname.replace('/npm/', '').replace(/@[\d.]+/, '');
      r.fulfill({ path: H.NM + '/' + u, contentType: 'application/javascript', headers: { 'access-control-allow-origin': '*' } });
    });
    await page.route('https://fonts.googleapis.com/**', r => r.fulfill({ body: '', contentType: 'text/css' }));
    await page.route('https://app.test/', r => r.fulfill({ contentType: 'text/html', body: H.renderTemplate(tpl, vars) }));
    await page.goto('https://app.test/');
    return page;
  };
  const scribble = async (page, sel) => {
    await page.locator(sel).scrollIntoViewIfNeeded(); const b = await page.locator(sel).boundingBox();
    await page.mouse.move(b.x + 30, b.y + b.height * .7); await page.mouse.down();
    for (const [x, y] of [[70, .2], [110, .8], [150, .25], [200, .75], [260, .2]]) await page.mouse.move(b.x + x, b.y + b.height * y, { steps: 5 });
    await page.mouse.up();
  };
  const V = { appUrl: 'https://script.google.com/macros/s/TEST/exec', branch: 'สาขาโรบินสันสุรินทร์ ชั้น 2', invId: '' };
  const staffLogin = async (page, u, p) => { await page.fill('#user', u); await page.fill('#pw', p); await page.click('#btnLogin'); };
  const C = H.ctx;
  H.props.ADMIN_PASSWORD = '1234';   // รหัส admin จาก Script properties (สั้นได้)
  C.upsertUser_('somchai', 'STAFF', 'temp-pass-1', true);

  console.log('1) พนักงานเข้าระบบก่อน Manager ลงทะเบียน');
  const a = await mkPage('Admin', V);
  await staffLogin(a, 'somchai', 'wrong'); await a.waitForTimeout(200);
  assert(/ไม่ถูกต้อง/.test(await a.textContent('#loginErr'))); ok('รหัสผิดถูกปฏิเสธ');
  await staffLogin(a, 'somchai', 'temp-pass-1');
  await a.waitForSelector('#vRegister:not(.hidden)'); ok('เข้าครั้งแรกถูกบังคับลงทะเบียน');
  await a.fill('#regName', 'นายสมชาย ใจดี'); await a.fill('#regPos', 'เจ้าหน้าที่คลังสินค้า');
  await scribble(a, '#regSig'); await a.fill('#regPw1', 'new-pass-123'); await a.fill('#regPw2', 'new-pass-123');
  await a.screenshot({ path: 'reg.png' });
  await a.click('#regSave'); await a.waitForSelector('#vMain:not(.hidden)'); ok('พนักงานลงทะเบียนสำเร็จ');
  await a.click('[data-tab=docs]'); await a.waitForTimeout(500);
  await a.setInputFiles('#file', PDF);
  await a.waitForFunction(() => /✅|❌/.test(document.getElementById('uploadLog').textContent), null, { timeout: 30000 });
  const m1 = await a.textContent('#uploadLog'); assert(/❌/.test(m1) && /Manager/.test(m1)); ok('Manager ยังไม่ลงทะเบียน → อัปโหลดไม่ได้: ' + m1.trim().slice(0, 80));

  console.log('2) Manager ลงทะเบียน');
  const m = await mkPage('Admin', V);
  await staffLogin(m, 'admin', 'wrong'); await m.waitForTimeout(200); assert(/ไม่ถูกต้อง/.test(await m.textContent('#loginErr')));
  await staffLogin(m, 'admin', '1234'); await m.waitForSelector('#vRegister:not(.hidden)'); assert(await m.isHidden('#regPwBox')); ok('admin เข้าด้วยรหัสจาก Script properties (4 ตัว) และไม่ต้องตั้งรหัสซ้ำ');
  await m.fill('#regName', 'นางสาวมานี มีสุข'); await m.fill('#regPos', 'Branch Manager'); await scribble(m, '#regSig');
  await m.click('#regSave');
  await m.waitForSelector('#vMain:not(.hidden)'); ok('Manager ลงทะเบียนสำเร็จ');
  H.props.ADMIN_PASSWORD = '9999'; assert.throws(() => C.staffLogin('admin', '1234', 'x')); assert(C.staffLogin('admin', '9999', 'x').token); H.props.ADMIN_PASSWORD = '1234'; ok('เปลี่ยน ADMIN_PASSWORD แล้วมีผลทันที');

  console.log('3) พนักงานอัปโหลด');
  await a.reload(); await a.waitForSelector('#vMain:not(.hidden)'); await a.click('[data-tab=docs]'); await a.waitForTimeout(400);
  await a.setInputFiles('#file', PDF);
  await a.waitForFunction(() => /✅|❌/.test(document.getElementById('uploadLog').textContent), null, { timeout: 30000 });
  const m2 = await a.textContent('#uploadLog'); assert(/✅/.test(m2), m2); ok(m2.trim());
  await a.setInputFiles('#file', PDF);
  await a.waitForFunction(() => document.querySelectorAll('#uploadLog div').length === 2 && /❌|✅/.test(document.querySelector('#uploadLog div').textContent), null, { timeout: 30000 });
  assert(/อัปโหลดแล้ว/.test(await a.textContent('#uploadLog div'))); ok('อัปโหลดซ้ำถูกปฏิเสธ');
  const inv = C.readTable_('Invoices')[0], id = inv.id;
  assert.equal(inv.uploadedByName, 'นายสมชาย ใจดี'); assert.equal(inv.status, 'NEW');
  fs.writeFileSync('prepared.pdf', H.files[inv.preparedFileId].bytes);

  console.log('4) แจ้งเตือนเกิน 3 วัน');
  assert.equal(C.dailyReminder(), 0); ok('ยังไม่ครบ 3 วัน → ไม่ส่งอีเมลเตือน');
  const old = new Date(Date.now() - 4 * 86400000 + 7 * 3600000).toISOString().slice(0, 19);
  C.updateRow_('Invoices', id, { uploadedAt: old });
  assert.equal(C.dailyReminder(), 1);
  const rem = H.mails[0]; assert(/ycphone@example.com/.test(rem.to) && /ไม่ได้เป็นการบังคับ/.test(rem.htmlBody) && rem.htmlBody.includes('?inv=' + id)); ok('ส่งอีเมลเตือนถึงร้าน (ไม่บังคับ + ลิงก์ตรง): ' + rem.subject);
  assert.equal(C.dailyReminder(), 0); ok('วันเดียวกันไม่ส่งซ้ำ');
  await a.click('[data-tab=dash]'); await a.waitForTimeout(600);
  assert(/เกิน 3 วัน/.test(await a.textContent('#shopRows'))); await a.screenshot({ path: 'dash.png', fullPage: true }); ok('แดชบอร์ดแสดงร้านที่เกิน 3 วัน');

  console.log('5) ร้านค้าเข้าระบบ (ค้นหาร้าน → ใส่ 4 ตัวท้าย USER SG)');
  const d = await mkPage('Dealer', { ...V, invId: id }, { width: 420, height: 880 });
  await d.fill('#q', 'วายซี'); await d.waitForSelector('.shop'); await d.screenshot({ path: 'd-search.png' });
  assert(!/JNW148000054/.test(await d.content())); ok('ผลค้นหาไม่เผยรหัส SG เต็ม');
  await d.click('.shop'); await d.fill('#pin', '1234'); await d.click('#btnVerify'); await d.waitForSelector('#mErr:not(.hidden)');
  console.log('    ', (await d.textContent('#mErrTxt')).trim()); await d.screenshot({ path: 'd-modal.png' });
  await d.fill('#pin', '0054'); await d.click('#btnVerify');
  await d.waitForSelector('#vDoc:not(.hidden)'); await d.waitForFunction(() => document.querySelectorAll('#pdfView canvas').length === 3 && document.getElementById('busy').classList.contains('hidden')); ok('รหัสถูก → เปิดเอกสารจากลิงก์ตรง');
  await scribble(d, '#sig'); await d.check('#agree'); await d.click('#btnSign');
  await d.waitForSelector('#signedArea:not(.hidden)', { timeout: 30000 }); ok('ร้านค้าเซ็นสำเร็จ');
  assert.equal(H.mails.length, 2); const cm = H.mails[1];
  assert(/ycphone@example.com/.test(cm.to) && cm.attachments.length === 1); ok('ส่งอีเมลต้นฉบับลูกค้าทันที: ' + cm.subject);
  fs.writeFileSync('customer.pdf', cm.attachments[0].bytes);
  const fin = C.getInvoice_(id); fs.writeFileSync('signed.pdf', H.files[fin.signedFileId].bytes);
  assert.equal(fin.emailStatus, 'SENT'); assert.equal(fin.status, 'SIGNED');

  console.log('6) พิมพ์เฉพาะสำเนา');
  await a.reload(); await a.waitForSelector('#vMain:not(.hidden)'); await a.click('[data-tab=docs]'); await a.waitForSelector('#rows .sel');
  await a.evaluate(() => { window.print = () => { window.__printImgs = document.querySelectorAll('#printArea img').length; }; });
  await a.click('#rows button[data-act=print]'); await a.waitForFunction(() => window.__printImgs);
  const n = await a.evaluate(() => window.__printImgs); assert.equal(n, 2); ok('พิมพ์ ' + n + ' หน้า (สำเนาบัญชี + สำเนาคลังสินค้า ไม่รวมต้นฉบับลูกค้า)');
  assert.equal(C.getInvoice_(id).printCount, '1');
  await a.screenshot({ path: 'docs.png', fullPage: true });
  await browser.close(); console.log('PASS');
})().catch(e => { console.error('FAIL', e); process.exit(1); });
