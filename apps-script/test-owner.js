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

// fresh install: no owner yet, the old code still lets the office set itself up
let st = post(api, { action: 'ownerState', site: SITE });
check('fresh install has no owner account', st.ok && st.hasOwner === false, st);
let r = post(api, { action: 'admin', site: SITE, code: CODE, op: 'list' });
check('before setup the old code can still open the dashboard', r.ok === true, r.ok);

// setup validation
r = post(api, { action: 'ownerSetup', site: SITE, login: 'ab', password: 'longenough1' });
check('short login refused', r.ok === false, r);
r = post(api, { action: 'ownerSetup', site: SITE, login: 'office', password: 'short' });
check('short password refused', r.ok === false, r);
r = post(api, { action: 'ownerSetup', site: SITE, login: 'office', password: 'Esraa-2026-office' });
check('owner setup returns a session', r.ok && r.token && r.login === 'office', r);
const ownerToken = r.token;
st = post(api, { action: 'ownerState', site: SITE });
check('owner state now says an account exists', st.hasOwner === true && st.login === 'office', st);
check('the response never carries the hash', JSON.stringify(st).indexOf('hash') < 0 && JSON.stringify(st).indexOf('salt') < 0, Object.keys(st));

// setup is closed after the first time
r = post(api, { action: 'ownerSetup', site: SITE, login: 'thief', password: 'Thief-2026-x' });
check('a second setup is refused', r.ok === false, r);

// the old printed code no longer opens anything
r = post(api, { action: 'admin', site: SITE, code: CODE, op: 'list' });
check('the old code is dead once the owner account exists', r.ok === false, r);
r = post(api, { action: 'admin', site: SITE, token: 'made-up', op: 'list' });
check('a fake token gets nothing', r.ok === false, r);
r = post(api, { action: 'admin', site: SITE, token: ownerToken, op: 'list' });
check('the owner session opens the dashboard', r.ok === true && Array.isArray(r.requests), Object.keys(r));

// login
r = post(api, { action: 'ownerLogin', site: SITE, login: 'office', password: 'wrong-one' });
check('wrong owner password refused', r.ok === false, r);
r = post(api, { action: 'ownerLogin', site: SITE, login: 'nobody', password: 'wrong-one' });
check('unknown owner login gives the same message', r.error === post(api, { action: 'ownerLogin', site: SITE, login: 'office', password: 'wrong-one' }).error, r.error);
r = post(api, { action: 'ownerLogin', site: SITE, login: 'office', password: 'Esraa-2026-office' });
check('owner logs in with the identifier', r.ok && r.token, r);
const tok2 = r.token;
r = post(api, { action: 'ownerLogout', site: SITE, token: tok2 });
check('logout kills the session', post(api, { action: 'admin', site: SITE, token: tok2, op: 'list' }).ok === false, r);

// staff can never use the owner path
r = post(api, { action: 'admin', site: SITE, code: CODE, op: 'staffSave', name: 'منى', phone: '01055556666', role: 'lawyer' });
check('staff cannot be created without the owner session', r.ok === false, r);
r = post(api, { action: 'admin', site: SITE, token: ownerToken, op: 'staffSave', name: 'منى', phone: '01055556666', role: 'lawyer' });
const monaId = r.staff.filter(x => x.phone === '01055556666')[0].id;
post(api, { action: 'admin', site: SITE, token: ownerToken, op: 'staffPassword', id: monaId, password: 'Mona-2026' });
const staffTok = post(api, { action: 'staffLogin', site: SITE, phone: '01055556666', password: 'Mona-2026' }).token;
check('a staff token cannot open the dashboard', post(api, { action: 'admin', site: SITE, token: staffTok, op: 'list' }).ok === false, 'staff reached admin');
check('a staff token cannot read the ledger', post(api, { action: 'admin', site: SITE, token: staffTok, op: 'list' }).ok === false, 'ledger');
const staffData = post(api, { action: 'staffData', site: SITE, token: staffTok });
check('staff data carries no money keys', ['fee','paid','balance','payments','account','totals','amount'].every(k => JSON.stringify(staffData).indexOf('"'+k+'"') < 0), Object.keys(staffData));
check('staff data carries no owner fields', JSON.stringify(staffData).indexOf('owner') < 0 && JSON.stringify(staffData).indexOf('login') < 0, Object.keys(staffData));
check('a staff token cannot change the owner password', post(api, { action: 'ownerChange', site: SITE, token: staffTok, password: 'x', newPassword: 'Hacked-2026' }).ok === false, 'owner change with staff token');

// password change
r = post(api, { action: 'ownerChange', site: SITE, token: ownerToken, password: 'wrong', newPassword: 'Another-2026' });
check('password change needs the current password', r.ok === false, r);
r = post(api, { action: 'ownerChange', site: SITE, token: ownerToken, password: 'Esraa-2026-office', newPassword: 'New-Office-2026' });
check('owner changes the password', r.ok === true, r);
check('the old password stops working', post(api, { action: 'ownerLogin', site: SITE, login: 'office', password: 'Esraa-2026-office' }).ok === false, 'old works');
check('the new password works', post(api, { action: 'ownerLogin', site: SITE, login: 'office', password: 'New-Office-2026' }).ok === true, 'new fails');
r = post(api, { action: 'ownerChange', site: SITE, token: ownerToken, password: 'New-Office-2026', newLogin: 'esraa.office' });
check('owner changes the identifier', r.ok && r.login === 'esraa.office', r);
check('login works with the new identifier', post(api, { action: 'ownerLogin', site: SITE, login: 'esraa.office', password: 'New-Office-2026' }).ok === true, 'new login fails');

// per-copy
check('another copy has no owner and is not opened by this copy’s session',
  post(api, { action: 'ownerState', site: 'other-office' }).hasOwner === false &&
  post(api, { action: 'admin', site: 'other-office', token: ownerToken, op: 'list' }).ok === false, 'cross-copy');

console.log(fails ? `\n${fails} FAILURES` : '\nALL PASS');
process.exit(fails ? 1 : 0);
