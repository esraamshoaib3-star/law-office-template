// مسح البيانات التجريبية: بيمسح اللي قبل حساب المكتب بس، ويسيب الحساب والإعدادات وأي حاجة بعد كده.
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
const files = {};
global.DriveApp = { getFoldersByName() { return { hasNext: () => false }; }, createFolder() { return { getId: () => 'F1' }; },
  getFolderById() { return { getId: () => 'F1', createFile: (b) => { const id = 'F' + Object.keys(files).length; files[id] = { trashed: false }; return { getId: () => id }; } }; },
  getFileById(id) { return { setTrashed() { if (files[id]) files[id].trashed = true; }, getBlob: () => ({ getBytes: () => [1, 2, 3] }) }; } };

const src = fs.readFileSync(process.argv[2], 'utf8');
eval(src + '\n;global.__api = { doGet, doPost };');
const api = global.__api;
const post = (a, b) => JSON.parse(a.doPost({ postData: { contents: JSON.stringify(b) } }).text);

// الساعة بتتقدم مع كل تسجيل عشان نقدر نفصل قبل/بعد حساب المكتب
let clock = new Date('2026-12-22T20:00:00').getTime();
const realNow = Date.now;
Date.now = () => clock;
const RealDate = Date;
global.Date = class extends RealDate {
  constructor(...a) { if (a.length === 0) super(clock); else super(...a); }
  static now() { return clock; }
};

const SITE = 'esraamshoaib3-star.github.io-law-office-template', CODE = 'OFFICE-2026';
let fails = 0;
const check = (l, c, x) => { console.log((c ? 'ok   ' : 'FAIL ') + l + (c ? '' : ' :: ' + JSON.stringify(x))); if (!c) fails++; };

// بيانات تجريبية قبل حساب المكتب
post(api, { action: 'create', site: SITE, data: { name: 'أحمد سالم', phone: '01011112222', type: 'عقارية', details: 'نزاع إيجار' } });
let l = post(api, { action: 'admin', site: SITE, code: CODE, op: 'saveCase', phone: '01011112222', name: 'أحمد سالم', title: 'نزاع إيجار شقة المعادي', court: 'محكمة جنوب القاهرة', caseNo: '1234/2026' });
const caseId = l.cases[0].id;
post(api, { action: 'admin', site: SITE, code: CODE, op: 'saveHearing', caseId, date: '2026-12-29', time: '10:30', type: 'مرافعة' });
post(api, { action: 'admin', site: SITE, code: CODE, op: 'setClientPassword', phone: '01011112222', name: 'أحمد سالم', password: 'Ahmed-2026' });
post(api, { action: 'admin', site: SITE, code: CODE, op: 'staffSave', name: 'منى عبد الله', phone: '01055556666', role: 'lawyer' });
post(api, { action: 'admin', site: SITE, code: CODE, op: 'setFee', phone: '01011112222', amountEgp: '1250.75' });
post(api, { action: 'admin', site: SITE, code: CODE, op: 'addPayment', phone: '01011112222', amountEgp: '500.25', date: '2026-12-20' });
post(api, { action: 'admin', site: SITE, code: CODE, op: 'docUpload', caseId, name: 'عقد.pdf', mime: 'application/pdf', data: Buffer.from('x').toString('base64') });
post(api, { action: 'admin', site: SITE, code: CODE, op: 'saveDeadline', caseId, title: 'استئناف', date: '2026-12-30' });
post(api, { action: 'admin', site: SITE, code: CODE, op: 'expenseSave', category: 'كهرباء', amountEgp: '240', date: '2026-12-20' });

// دلوقتي المكتب بيعمل حسابه
clock += 60 * 60 * 1000;
let r = post(api, { action: 'ownerSetup', site: SITE, login: 'lawyer', password: 'OwnerPass-2026' });
check('حساب المكتب اتعمل', r.ok === true && r.token, r);
const token = r.token;
post(api, { action: 'ownerChange', site: SITE, token, password: 'OwnerPass-2026' });

// بيانات بعد حساب المكتب (مالك حقيقي بيسجل شغل)
clock += 60 * 1000;
l = post(api, { action: 'admin', site: SITE, token, op: 'saveCase', phone: '01099998888', name: 'عميل حقيقي', title: 'قضية حقيقية', court: 'محكمة', caseNo: '9999/2026' });
check('قضية جديدة بعد الحساب اتسجلت', l.ok !== false && l.cases.some(c => c.title === 'قضية حقيقية'), l.cases && l.cases.length);

// معاينة المسح
let pv = post(api, { action: 'admin', site: SITE, token, op: 'demoPreview' });
check('المعاينة شغالة', pv.ok === true && pv.total > 0, pv);
check('المعاينة فيها الموكل التجريبي', pv.items.clients.some(c => c.phone === '01011112222'), pv.items.clients);
check('المعاينة فيها القضية والجلسة والميعاد', pv.items.cases.some(c => c.title.indexOf('نزاع') === 0) && pv.items.hearings.length === 1 && pv.items.deadlines.length === 1, pv.counts);
check('المعاينة فيها المستند والمصروف والدفعة والفريق', pv.items.documents.length === 1 && pv.items.expenses.length === 1 && pv.items.payments.length === 1 && pv.items.staff.length === 1, pv.counts);
check('المعاينة فيها الطلب التجريبي', pv.items.requests.length >= 1, pv.items.requests);
check('المعاينة مابتشملش القضية الحقيقية', !pv.items.cases.some(c => c.title === 'قضية حقيقية'), pv.items.cases);

// المسح
l = post(api, { action: 'admin', site: SITE, token, op: 'demoWipe' });
check('المسح اتنفذ', l.ok === true && l.wiped, l.wiped);
check('الموكل التجريبي اتشال', (l.clients || []).every(c => c.phone !== '01011112222'), l.clients);
check('القضية التجريبية اتشالت', (l.cases || []).every(c => c.title.indexOf('نزاع') !== 0), (l.cases || []).map(c => c.title));
check('القضية الحقيقية فضلت', (l.cases || []).some(c => c.title === 'قضية حقيقية'), (l.cases || []).map(c => c.title));
check('الجلسات والمواعيد والمستندات والمصاريف اتمسحوا', (l.hearings || []).length === 0 && (l.deadlines || []).length === 0 && (l.documents || []).length === 0 && (l.expenses || []).length === 0, { h: l.hearings.length, d: l.deadlines.length, f: l.documents.length, e: l.expenses.length });
check('الفريق التجريبي اتشال', (l.staff || []).length === 0, l.staff);
check('الطلبات التجريبية اتشالت', (l.requests || []).length === 0, l.requests && l.requests.length);
check('الفلوس التجريبية اتشالت', !(l.accounts || []).some(a => a.phone === '01011112222'), l.accounts);
check('حساب المكتب فضل شغال', (function () {
  const again = post(api, { action: 'ownerLogin', site: SITE, login: 'lawyer', password: 'OwnerPass-2026' });
  return again.ok === true;
})(), 'owner login');
check('إعدادات المكتب فضلت', post(api, { action: 'admin', site: SITE, token, op: 'list' }).ok === true, 'settings');
check('المسح التاني مابيمسحش القضية الحقيقية', (function () {
  const l2 = post(api, { action: 'admin', site: SITE, token, op: 'demoWipe' });
  return l2.ok === true && (l2.cases || []).some(c => c.title === 'قضية حقيقية');
})(), 'idempotent');
check('مفيش مسح من غير جلسة مالك', post(api, { action: 'admin', site: SITE, code: CODE, op: 'demoWipe' }).ok === false, 'auth');

console.log(fails ? `\n${fails} FAILURES` : '\nALL PASS');
process.exit(fails ? 1 : 0);
