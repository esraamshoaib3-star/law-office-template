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

// 1) a brand-new office: nothing exists, and the first screen is the office-account setup
let st = post(api, { action: 'ownerState', site: SITE });
check('fresh office has no owner account (setup screen first)', st.ok && st.hasOwner === false, st);
let r = post(api, { action: 'admin', site: SITE, token: 'anything', op: 'list' });
check('no token, no data', r.ok === false, r);

// 2) after the office account exists, every list is empty
r = post(api, { action: 'ownerSetup', site: SITE, login: 'office', password: 'Esraa-2026-office' });
check('office account created', r.ok === true && !!r.token, r);
const t = r.token;
r = post(api, { action: 'admin', site: SITE, token: t, op: 'list' });
const lists = ['clients','cases','hearings','deadlines','documents','expenses','payments','requests','staff','activity','events'];
console.log('list keys: ' + Object.keys(r).join(','));
lists.forEach(function (k) {
  if (!(k in r)) return;
  const v = r[k];
  check('empty ' + k, Array.isArray(v) && v.length === 0, v);
});
check('empty appointments', Array.isArray(r.appointments) && r.appointments.length === 0, r.appointments);
check('empty staff activity', Array.isArray(r.staffActivity) && r.staffActivity.length === 0, r.staffActivity);
check('empty accounts ledger', Array.isArray(r.accounts) && r.accounts.length === 0, r.accounts);
check('zero office totals', r.totals && Number(r.totals.fees || 0) === 0 && Number(r.totals.paid || 0) === 0, r.totals);
check('zero expense totals', !r.expenseTotals || Number(r.expenseTotals.total || 0) === 0, r.expenseTotals);
check('reminder not configured', !r.reminder || !r.reminder.email, r.reminder);
check('nothing to wipe as demo data', JSON.stringify(r).indexOf('أحمد سالم') < 0, 'demo name present');

// 3) no client can log in to a brand-new office
r = post(api, { action: 'clientLogin', site: SITE, phone: '01011112222', password: 'Ahmed-2026' });
check('no client login on a fresh office', r.ok === false, r);
r = post(api, { action: 'staffLogin', site: SITE, phone: '01055556666', password: 'Mona-2026' });
check('no staff login on a fresh office', r.ok === false, r);

console.log(fails ? 'FAILURES: ' + fails : 'ALL PASS');
process.exit(fails ? 1 : 0);
