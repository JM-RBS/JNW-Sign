// E2E harness: runs src/Code.gs in Node with Apps Script stubs and serves the HTML pages through Playwright
const fs = require('fs'), vm = require('vm'), crypto = require('crypto'), path = require('path');
const SRC = require('path').join(__dirname, '..', 'src');
const NM = require('path').join(__dirname, '..', 'node_modules');
const { chromium } = require('playwright');

const toSigned = buf => Array.from(buf, b => (b > 127 ? b - 256 : b));
const toBuf = arr => Buffer.from(arr.map(b => b & 255));
function mkSheet(rows) {
  const s = { rows, name: '' };
  s.setName = n => (s.name = n, s);
  s.getLastRow = () => s.rows.length;
  s.getLastColumn = () => Math.max(1, ...s.rows.map(r => r.length));
  s.getMaxRows = () => 1000;
  s.setFrozenRows = () => {};
  s.appendRow = r => s.rows.push(r.slice());
  s.deleteRow = n => s.rows.splice(n - 1, 1);
  s.getDataRange = () => s.getRange(1, 1, s.rows.length, Math.max(...s.rows.map(r => r.length), 1));
  s.getRange = (r, c, n = 1, m = 1) => ({
    getValues: () => Array.from({ length: n }, (_, i) => Array.from({ length: m }, (_, j) => ((s.rows[r - 1 + i] || [])[c - 1 + j] ?? ''))),
    getDisplayValues() { return this.getValues().map(x => x.map(String)); },
    setValues(v) { v.forEach((row, i) => { s.rows[r - 1 + i] = s.rows[r - 1 + i] || []; row.forEach((x, j) => s.rows[r - 1 + i][c - 1 + j] = x); }); return this; },
    setNumberFormat() { return this; }, setFontWeight() { return this; }
  });
  return s;
}
const dealerRows = [['h'], ['h'],
  ['148026090039', 'JNW148000054', '000126090851', '', 'Dealer คุณ ชยพัทธ์ บุญปัน (ร้านวายซีโฟน)', '', '', '', 'ycphone@example.com'],
  ['148024100038', 'JNW148000010', '000125121343', '', 'Dealer คุณ สรสิช เงินดี (ร้าน แดน โมบาย)'],
  ['148024070067', 'JNW148000033', '', '', 'Dealer คุณ สุภาพร สุภาพ (ร้าน บิวตี้โมบาย 5989)']];
const sheets = {};
const dealerSS = { getSheetByName: () => mkSheet(dealerRows) };
let dbSS = null;
const files = {}; let fid = 0;
const mkFolder = () => ({ getId: () => 'fo' + (++fid), createFolder: mkFolder,
  createFile: blob => { const id = 'f' + (++fid); files[id] = blob; return { getId: () => id }; } });
const props = {}, cache = {}, mails = [];
const ctx = {
  Logger: { log: (...a) => console.log('[Logger]', ...a) },
  PropertiesService: { getScriptProperties: () => ({ getProperty: k => props[k] || null, setProperty: (k, v) => props[k] = v }) },
  CacheService: { getScriptCache: () => ({ get: k => cache[k] ?? null, put: (k, v) => cache[k] = v, remove: k => delete cache[k] }) },
  LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) },
  ScriptApp: { getService: () => ({ getUrl: () => 'https://script.google.com/macros/s/TEST/exec' }), getProjectTriggers: () => [], deleteTrigger() {},
    newTrigger: () => { const t = { timeBased: () => t, everyDays: () => t, atHour: () => t, inTimezone: () => t, create: () => t }; return t; } },
  MailApp: { sendEmail: o => mails.push(o), getRemainingDailyQuota: () => 100 },
  DriveApp: {
    createFolder: mkFolder, getFolderById: () => mkFolder(),
    getFileById: id => ({ moveTo() {}, getSize: () => files[id].bytes.length, setTrashed() { delete files[id]; }, getBlob: () => ({ getBytes: () => toSigned(files[id].bytes), setName(n) { this.name = n; return this; }, bytes: files[id].bytes }) })
  },
  SpreadsheetApp: {
    create: () => { const tabs = [mkSheet([])]; dbSS = { getId: () => 'DB', getSheets: () => tabs,
      insertSheet: n => { const s = mkSheet([]); s.name = n; tabs.push(s); return s; },
      getSheetByName: n => tabs.find(t => t.name === n) }; return dbSS; },
    openById: id => id === 'DB' ? dbSS : dealerSS
  },
  Utilities: {
    getUuid: () => crypto.randomUUID(), sleep() {},
    base64Encode: arr => toBuf(arr).toString('base64'),
    base64Decode: s => toSigned(Buffer.from(s, 'base64')),
    newBlob: (bytes, type, name) => ({ bytes: Buffer.isBuffer(bytes) ? bytes : toBuf(bytes), type, name,
      getDataAsString() { return this.bytes.toString('latin1'); } }),
    DigestAlgorithm: { SHA_256: 'sha256' },
    computeDigest: (alg, input) => toSigned(crypto.createHash('sha256').update(Array.isArray(input) ? toBuf(input) : Buffer.from(input, 'utf8')).digest()),
    formatDate: (d, tz, fmt) => {
      const p = Object.fromEntries(new Intl.DateTimeFormat('en-GB', { timeZone: tz, year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', second: '2-digit', hour12: false }).formatToParts(d).map(x => [x.type, x.value]));
      return fmt.replace("'T'", 'T').replace('yyyy', p.year).replace('MM', p.month).replace('dd', p.day).replace('HH', p.hour).replace('mm', p.minute).replace('ss', p.second);
    }
  }
};
vm.createContext(ctx);
for (const f of ['Code', 'Db', 'Auth', 'Dealer', 'Admin', 'Mail']) vm.runInContext(fs.readFileSync(path.join(SRC, f + '.gs'), 'utf8'), ctx, { filename: f + '.gs' });
ctx.setup();

function renderTemplate(name, vars) {
  let h = fs.readFileSync(path.join(SRC, name + '.html'), 'utf8');
  h = h.replace(/<\?!= include_\('(\w+)'\) \?>/g, (_, n) => fs.readFileSync(path.join(SRC, n + '.html'), 'utf8'));
  h = h.replace(/<\?!= js_\((\w+)\) \?>/g, (_, v) => ctx.js_(vars[v]));
  h = h.replace(/<\?= (\w+) \?>/g, (_, v) => String(vars[v] || ''));   // เหมือน Apps Script: ไม่มีเครื่องหมายคำพูด
  const shim = `<script>window.google={script:{run:(function mk(ok,fail){return new Proxy({},{get(_,k){
    if(k==='withSuccessHandler')return f=>mk(f,fail); if(k==='withFailureHandler')return f=>mk(ok,f);
    return (...a)=>window.__gas(k,JSON.stringify(a)).then(r=>{r=JSON.parse(r); r.err?fail&&fail(new Error(r.err)):ok&&ok(r.val)});}})})()}};</script>`;
  return h.replace('<head>', '<head>' + shim);
}
module.exports = { ctx, files, mails, props, renderTemplate, dbSS: () => dbSS, NM, chromium };
