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

const OFFICE = require('/workspace/law-office-template/export-file.js');

let r = post(api, { action: 'ownerSetup', site: SITE, login: 'office', password: 'Esraa-2026-office' });
const OT = r.token;
post(api, { action: 'admin', site: SITE, token: OT, op: 'setClientPassword', phone: '01011112222', name: 'أحمد سالم', password: 'Ahmed-2026' });
post(api, { action: 'admin', site: SITE, token: OT, op: 'setClientPassword', phone: '01033334444', name: 'هدى فتحي', password: 'Huda-2026' });
let l = post(api, { action: 'admin', site: SITE, token: OT, op: 'saveCase', phone: '01011112222', name: 'أحمد سالم',
  title: 'نزاع إيجار شقة المعادي', opponent: 'وردة محمد علي', filedAt: '2026-09-15', court: 'محكمة جنوب القاهرة', caseNo: '1234/2026' });
const cid = l.cases[0].id;
post(api, { action: 'admin', site: SITE, token: OT, op: 'saveHearing', caseId: cid, date: '2026-12-29', time: '10:30', court: 'محكمة جنوب القاهرة', roll: '34', note: 'مرافعة ختامية ومذكرة دفاع' });
post(api, { action: 'admin', site: SITE, token: OT, op: 'saveDeadline', title: 'استئناف الحكم', date: '2027-01-19', caseId: cid, kind: 'استئناف' });
post(api, { action: 'admin', site: SITE, token: OT, op: 'setFee', phone: '01011112222', feeEgp: '1250.75' });
post(api, { action: 'admin', site: SITE, token: OT, op: 'addPayment', phone: '01011112222', amountEgp: '500.25', date: '2026-12-01', method: 'نقدي' });
post(api, { action: 'admin', site: SITE, token: OT, op: 'addPayment', phone: '01011112222', amountEgp: '750.50', date: '2026-12-10', method: 'تحويل بنكي' });
post(api, { action: 'admin', site: SITE, token: OT, op: 'expenseSave', category: 'إيجار المكتب', amountEgp: '3500.50', date: '2026-12-01' });
post(api, { action: 'admin', site: SITE, token: OT, op: 'staffSave', name: 'منى عبد الله', phone: '01055556666', role: 'lawyer' });

const ex = post(api, { action: 'admin', site: SITE, token: OT, op: 'export' });
check('export ok', ex.ok === true, ex.ok);

const TABLES = ["clients", "cases", "hearings", "deadlines", "documents", "expenses", "requests", "staff", "staffActivity", "accounts", "events"];
const files = [{ name: "office-backup.json", text: JSON.stringify({ exportedAt: ex.exportedAt, site: ex.site, office: ex.office, data: ex.data }, null, 2) }];
TABLES.forEach(function (k) {
  const rows = (ex.data && ex.data[k]) || [];
  files.push({ name: "csv/" + k + ".csv", text: OFFICE.csvOf(rows) });
});
const bytes = OFFICE.zipBytes(files);
fs.writeFileSync('/tmp/office-backup-sample.zip', Buffer.from(bytes));
console.log('zip bytes: ' + bytes.length);
console.log('csv clients head: ' + files[1].text.split('\r\n')[0].slice(0, 80));
console.log('csv clients row1: ' + (files[1].text.split('\r\n')[1] || '').slice(0, 120));
console.log(fails ? 'FAILURES: ' + fails : 'ALL PASS');
process.exit(fails ? 1 : 0);
