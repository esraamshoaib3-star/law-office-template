// Client portal, cases and hearings — props backend (the live mode).
const fs = require('fs');

const propsMap = {};
const PropertiesService = {
  getScriptProperties: () => ({
    getProperty: k => (k in propsMap ? propsMap[k] : null),
    setProperty: (k, v) => { propsMap[k] = String(v); },
    deleteProperty: k => { delete propsMap[k]; },
    getProperties: () => Object.assign({}, propsMap)
  })
};
const LockService = { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) };
function fakeDigest(str) {
  // deterministic 32-byte digest stand-in
  const out = [];
  let h1 = 0x811c9dc5, h2 = 0x1000193;
  for (let i = 0; i < str.length; i++) {
    h1 = (h1 ^ str.charCodeAt(i)) * 16777619 >>> 0;
    h2 = (h2 + str.charCodeAt(i) * (i + 7)) >>> 0;
  }
  for (let i = 0; i < 32; i++) out.push(((h1 >> (i % 24)) ^ (h2 >> (i % 16)) ^ (i * 37)) & 0xff);
  return out;
}
let uuidSeq = 0;
const Utilities = {
  DigestAlgorithm: { SHA_256: 'SHA_256' },
  computeHmacSha256Signature(value, key) {
    const crypto = require('crypto');
    const toBuf = (x) => Array.isArray(x) ? Buffer.from(x.map(b => (b + 256) % 256)) : Buffer.from(String(x), 'utf8');
    const sig = crypto.createHmac('sha256', toBuf(key)).update(toBuf(value)).digest();
    return Array.from(sig).map(b => (b > 127 ? b - 256 : b));
  },

  computeDigest(algo, str) { return fakeDigest(String(str)); },
  getUuid() { uuidSeq++; return 'uuid-' + uuidSeq + '-' + Math.random().toString(16).slice(2, 10); },
  formatDate(d, tz, fmt) {
    const p = n => String(n).padStart(2, '0');
    if (fmt === 'yyyy-MM-dd HH:mm') return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())} ${p(d.getHours())}:${p(d.getMinutes())}`;
    if (fmt === 'yyyy-MM-dd') return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}`;
    if (fmt === 'yyMMdd') return `${String(d.getFullYear()).slice(2)}${p(d.getMonth() + 1)}${p(d.getDate())}`;
    if (fmt === 'yyMMddHHmmss') return `${String(d.getFullYear()).slice(2)}${p(d.getMonth() + 1)}${p(d.getDate())}${p(d.getHours())}${p(d.getMinutes())}${p(d.getSeconds())}`;
    throw new Error('fmt ' + fmt);
  }
};
const ContentService = { MimeType: { JSON: 'json' }, createTextOutput(t) { return { text: t, setMimeType() { return this; } }; } };
const PERM = 'no sheets';
global.SpreadsheetApp = { create() { throw new Error(PERM); }, openById() { throw new Error(PERM); } };
global.PropertiesService = PropertiesService;
global.LockService = LockService;
global.Utilities = Utilities;
global.ContentService = ContentService;

const src = fs.readFileSync(process.argv[2], 'utf8');
function load() {
  eval(src + '\n;global.__api = { doGet, doPost };');
  return global.__api;
}
function post(api, body) { return JSON.parse(api.doPost({ postData: { contents: JSON.stringify(body) } }).text); }

const SITE = 'esraamshoaib3-star.github.io-law-office-template';
const CODE = 'OFFICE-2026';
let fails = 0;
const check = (label, cond, extra) => { console.log((cond ? 'ok   ' : 'FAIL ') + label + (cond ? '' : ' :: ' + JSON.stringify(extra))); if (!cond) fails++; };
global.MailApp = { sendEmail() {}, getRemainingDailyQuota() { return 100; } };
global.ScriptApp = {
  getProjectTriggers: function () { return []; },
  newTrigger: function () {
    return { timeBased: function () { return { atHour: function () { return { everyDays: function () { return { create: function () {} }; } }; } }; } };
  },
  deleteTrigger: function () {}
};
let api = load();

// ---- التصدير ----
// 1) مكتب فاضي: التصدير بيرجع سجلات فاضية مش خطأ
let r = post(api, { action: 'ownerSetup', site: SITE, login: 'office', password: 'Esraa-2026-office' });
check('office account created', r.ok === true && !!r.token, r);
const OT = r.token;
let ex = post(api, { action: 'admin', site: SITE, token: OT, op: 'export' });
check('empty office exports empty tables', ex.ok === true && Array.isArray(ex.data.cases) && ex.data.cases.length === 0, ex.ok);
check('export carries the time', !!ex.exportedAt, ex.exportedAt);

// 2) بيانات حقيقية
let l = post(api, { action: 'admin', site: SITE, token: OT, op: 'setClientPassword', phone: '01011112222', name: 'أحمد سالم', password: 'Ahmed-2026' });
check('client added', l.ok === true, l.ok);
l = post(api, { action: 'admin', site: SITE, token: OT, op: 'saveCase', phone: '01011112222', name: 'أحمد سالم',
  title: 'نزاع إيجار شقة المعادي', opponent: 'وردة محمد علي', filedAt: '2026-09-15', court: 'محكمة جنوب القاهرة', caseNo: '1234/2026' });
const cid = (l.cases || [])[0].id;
l = post(api, { action: 'admin', site: SITE, token: OT, op: 'saveHearing', caseId: cid, date: '2026-12-29', time: '10:30', court: 'محكمة جنوب القاهرة', roll: '34', note: 'مرافعة ختامية' });
check('hearing added', (l.hearings || []).length === 1, (l.hearings || []).length);
l = post(api, { action: 'admin', site: SITE, token: OT, op: 'saveDeadline', title: 'استئناف الحكم', date: '2027-01-19', caseId: cid });
check('deadline added', (l.deadlines || []).length === 1, (l.deadlines || []).length);
l = post(api, { action: 'admin', site: SITE, token: OT, op: 'setFee', phone: '01011112222', feeEgp: '1250.75' });
l = post(api, { action: 'admin', site: SITE, token: OT, op: 'addPayment', phone: '01011112222', amountEgp: '500.25', date: '2026-12-01', method: 'نقدي' });
check('payment added', l.ok === true && (l.accounts || []).length === 1, l.ok);
l = post(api, { action: 'admin', site: SITE, token: OT, op: 'expenseSave', category: 'إيجار المكتب', amountEgp: '3500.50', date: '2026-12-01' });
check('expense added', l.ok !== false && (l.expenses || []).length === 1, l.ok);
l = post(api, { action: 'admin', site: SITE, token: OT, op: 'staffSave', name: 'منى عبد الله', phone: '01055556666', role: 'lawyer' });
check('staff added', l.ok === true && (l.staff || []).length === 1, l.ok);
l = post(api, { action: 'admin', site: SITE, token: OT, op: 'setStatus', number: 'NOPE' });
post(api, { action: 'admin', site: SITE, token: OT, op: 'demoWipe' });  /* لا يمس البيانات المسجلة بعد الحساب */

ex = post(api, { action: 'admin', site: SITE, token: OT, op: 'export' });
const d = ex.data || {};
check('export ok on real data', ex.ok === true, ex.ok);
check('clients exported', (d.clients || []).length === 1 && d.clients[0].name === 'أحمد سالم', d.clients);
check('cases exported', (d.cases || []).length === 1 && d.cases[0].title.indexOf('نزاع إيجار') === 0, d.cases && d.cases.length);
check('hearings exported with the note', (d.hearings || []).length === 1 && d.hearings[0].note === 'مرافعة ختامية', d.hearings && d.hearings.length);
check('deadlines exported', (d.deadlines || []).length === 1, d.deadlines && d.deadlines.length);
check('documents key present (names, not files)', Array.isArray(d.documents), typeof d.documents);
check('expenses exported in piastres', (d.expenses || []).length === 1 && d.expenses[0].amount === 350050, d.expenses);
check('accounts ledger exported', (d.accounts || []).length === 1 && d.accounts[0].balance === 75050, d.accounts && d.accounts[0]);
check('staff exported', (d.staff || []).length === 1 && d.staff[0].name === 'منى عبد الله', d.staff);
check('staff activity exported', Array.isArray(d.staffActivity), typeof d.staffActivity);
check('no password fields in the export', !/"(hash|salt|pwh|pws)"/.test(JSON.stringify(ex)), 'secret found');

// 3) مين يقدر يصدّر
check('a made-up token cannot export', post(api, { action: 'admin', site: SITE, token: 'made-up', op: 'export' }).ok === false, 'token');
l = post(api, { action: 'staffLogin', site: SITE, phone: '01055556666', password: 'Mona-2026' });
const st = l.token;
if (st) check('a staff session cannot export', post(api, { action: 'admin', site: SITE, token: st, op: 'export' }).ok === false, 'staff');
else check('staff needs a password set first (skipped staff token check)', true, 'n/a');

console.log(fails ? 'FAILURES: ' + fails : 'ALL PASS');
process.exit(fails ? 1 : 0);
