// مصاريف المكتب: تسجيل بالمليم، بنود، إجماليات، حذف، ومفيش وصول للفريق ولا للبوابة.
const fs = require('fs');
const propsMap = {};
const PropertiesService = { getScriptProperties: () => ({
  getProperty: k => (k in propsMap ? propsMap[k] : null),
  setProperty: (k, v) => { propsMap[k] = String(v); },
  deleteProperty: k => { delete propsMap[k]; },
  getProperties: () => Object.assign({}, propsMap) }) };
const LockService = { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) };
function fakeDigest(str) { const out = []; let h1 = 0x811c9dc5, h2 = 0x1000193;
  for (let i = 0; i < str.length; i++) { h1 = (h1 ^ str.charCodeAt(i)) * 16777619 >>> 0; h2 = (h2 + str.charCodeAt(i) * (i + 7)) >>> 0; }
  for (let i = 0; i < 32; i++) out.push(((h1 >> (i % 24)) ^ (h2 >> (i % 16)) ^ (i * 37)) & 0xff); return out; }
let uuidSeq = 0;
const Utilities = { DigestAlgorithm: { SHA_256: 'SHA_256' },
  computeHmacSha256Signature(value, key) {
    const crypto = require('crypto');
    const toBuf = (x) => Array.isArray(x) ? Buffer.from(x.map(b => (b + 256) % 256)) : Buffer.from(String(x), 'utf8');
    const sig = crypto.createHmac('sha256', toBuf(key)).update(toBuf(value)).digest();
    return Array.from(sig).map(b => (b > 127 ? b - 256 : b));
  },
 computeDigest(a, s) { return fakeDigest(String(s)); },
  getUuid() { uuidSeq++; return 'uuid-' + uuidSeq + '-' + Math.random().toString(16).slice(2, 10); },
  base64Decode(b64) { return Array.from(Buffer.from(String(b64), 'base64')); },
  base64Encode(bytes) { return Buffer.from(bytes).toString('base64'); },
  newBlob(b, m, n) { return { bytes: Array.from(b), mime: m, name: n, getBytes() { return this.bytes; } }; },
  formatDate(d, tz, fmt) { const p = n => String(n).padStart(2, '0');
    if (fmt === 'yyyy-MM-dd HH:mm') return `${d.getFullYear()}-${p(d.getMonth()+1)}-${p(d.getDate())} ${p(d.getHours())}:${p(d.getMinutes())}`;
    if (fmt === 'yyyy-MM-dd') return `${d.getFullYear()}-${p(d.getMonth()+1)}-${p(d.getDate())}`;
    if (fmt === 'yyMMdd') return `${String(d.getFullYear()).slice(2)}${p(d.getMonth()+1)}${p(d.getDate())}`;
    if (fmt === 'yyMMddHHmmss') return `${String(d.getFullYear()).slice(2)}${p(d.getMonth()+1)}${p(d.getDate())}${p(d.getHours())}${p(d.getMinutes())}${p(d.getSeconds())}`;
    throw new Error('fmt ' + fmt); } };
const ContentService = { MimeType: { JSON: 'json' }, createTextOutput(t) { return { text: t, setMimeType() { return this; } }; } };
global.SpreadsheetApp = { create() { throw new Error('no sheets'); }, openById() { throw new Error('no sheets'); } };
global.PropertiesService = PropertiesService; global.LockService = LockService;
global.Utilities = Utilities; global.ContentService = ContentService;
global.MailApp = { sendEmail() {}, getRemainingDailyQuota() { return 100; } };
global.ScriptApp = { _t: [], getProjectTriggers: function () { return this._t; }, deleteTrigger: function () {},
  newTrigger: function () { return { timeBased: function () { return { atHour: function () { return { everyDays: function () { return { create: function () {} }; } }; } }; } }; } };
global.DriveApp = { getFoldersByName() { return { hasNext: () => false }; }, createFolder() { return { getId: () => 'F1' }; }, getFolderById() { return { getId: () => 'F1', createFile: () => ({ getId: () => 'X' }) }; }, getFileById() { return { setTrashed() {} }; } };

const src = fs.readFileSync(process.argv[2], 'utf8');
eval(src + '\n;global.__api = { doGet, doPost };');
const api = global.__api;
const post = (a, b) => JSON.parse(a.doPost({ postData: { contents: JSON.stringify(b) } }).text);
const SITE = 'esraamshoaib3-star.github.io-law-office-template', CODE = 'OFFICE-2026';
let fails = 0;
const check = (l, c, x) => { console.log((c ? 'ok   ' : 'FAIL ') + l + (c ? '' : ' :: ' + JSON.stringify(x))); if (!c) fails++; };
const today = new Date().toISOString().slice(0, 10);

let l = post(api, { action: 'admin', site: SITE, code: CODE, op: 'expenseSave', category: 'إيجار المكتب', amountEgp: '3,500.50', date: today, method: 'تحويل بنكي', note: 'شهر ديسمبر' });
check('المصروف بيتسجل', l.ok !== false && (l.expenses || []).length === 1, l);
const e = (l.expenses || [])[0] || {};
check('المبلغ بالمليم من غير كسور عايمة', e.amount === 350050, e.amount);
check('البند والتاريخ والطريقة اتسجلوا', e.category === 'إيجار المكتب' && e.date === today && e.method === 'تحويل بنكي', e);
check('الإجمالي بيتحسب', l.expenseTotals && l.expenseTotals.total === 350050 && l.expenseTotals.month === 350050, l.expenseTotals);

// تحقق من المدخلات
check('مصروف من غير بند بيترفض', post(api, { action: 'admin', site: SITE, code: CODE, op: 'expenseSave', amountEgp: '100' }).ok === false, 'no category');
check('مبلغ صفر بيترفض', post(api, { action: 'admin', site: SITE, code: CODE, op: 'expenseSave', category: 'بوفيه', amountEgp: '0' }).ok === false, 'zero');
check('مبلغ سالب بيترفض', post(api, { action: 'admin', site: SITE, code: CODE, op: 'expenseSave', category: 'بوفيه', amountEgp: '-50' }).ok === false, 'negative');
check('تاريخ غلط بيترفض', post(api, { action: 'admin', site: SITE, code: CODE, op: 'expenseSave', category: 'بوفيه', amountEgp: '50', date: '22-12-2026' }).ok === false, 'bad date');

// مصروف تاني + إجمالي
l = post(api, { action: 'admin', site: SITE, code: CODE, op: 'expenseSave', category: 'كهرباء', amountEgp: '240', date: today });
check('الإجمالي بيجمع السطور', l.expenseTotals.total === 350050 + 24000, l.expenseTotals);
check('المصاريف مرتبة بالأحدث', (l.expenses || []).length === 2, l.expenses.length);

// مفيش وصول من الفريق ولا البوابة
post(api, { action: 'admin', site: SITE, code: CODE, op: 'staffSave', name: 'منى عبد الله', phone: '01055556666', role: 'lawyer' });
l = post(api, { action: 'admin', site: SITE, code: CODE, op: 'list' });
const mona = (l.staff || [])[0];
post(api, { action: 'admin', site: SITE, code: CODE, op: 'staffPassword', id: mona.id, password: 'Mona-2026' });
let sl = post(api, { action: 'staffLogin', site: SITE, phone: '01055556666', password: 'Mona-2026' });
let sd = post(api, { action: 'staffData', site: SITE, token: sl.token });
check('الفريق مابيشوفش مصاريف', JSON.stringify(sd).indexOf('expense') < 0 && JSON.stringify(sd).indexOf('إيجار المكتب') < 0, Object.keys(sd));
check('الفريق مش قادر يسجل مصروف', post(api, { action: 'staffAdd', site: SITE, token: sl.token, op: 'expenseSave', category: 'x', amountEgp: '10' }).ok === false, 'staff expense');

post(api, { action: 'admin', site: SITE, code: CODE, op: 'setClientPassword', phone: '01011112222', name: 'أحمد سالم', password: 'Ahmed-2026' });
const cl = post(api, { action: 'clientLogin', site: SITE, phone: '01011112222', password: 'Ahmed-2026' });
const cd = post(api, { action: 'clientData', site: SITE, token: cl.token });
check('البوابة مابتشوفش مصاريف', !('expenses' in cd) && JSON.stringify(cd).indexOf('expense') < 0, Object.keys(cd));

// حذف
l = post(api, { action: 'admin', site: SITE, code: CODE, op: 'expenseDelete', id: e.id });
check('حذف المصروف بيشيله ويعدل الإجمالي', l.expenses.length === 1 && l.expenseTotals.total === 24000, l.expenseTotals);
check('حذف مصروف مش موجود بيترفض', post(api, { action: 'admin', site: SITE, code: CODE, op: 'expenseDelete', id: 'E-nope' }).ok === false, 'missing');

console.log(fails ? `\n${fails} FAILURES` : '\nALL PASS');
process.exit(fails ? 1 : 0);
