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

let fails = 0;
const check = (label, cond, extra) => { console.log((cond ? 'ok   ' : 'FAIL ') + label + (cond ? '' : ' :: ' + JSON.stringify(extra))); if (!cond) fails++; };
const SITE = 'esraamshoaib3-star.github.io-law-office-template';
const CODE = 'OFFICE-2026';
let api = load();

// --- two clients with requests ---
const a = post(api, { action: 'create', site: SITE, data: { name: 'أحمد سالم', phone: '01011112222', type: 'عقارية أو إيجار', details: 'نزاع إيجار' } });
const b = post(api, { action: 'create', site: SITE, data: { name: 'هدى فتحي', phone: '01033334444', type: 'أسرة أو ميراث', details: 'نفقة' } });
check('two requests created', a.ok && b.ok, [a, b]);

// --- weak password rejected ---
const weak = post(api, { action: 'admin', site: SITE, code: CODE, op: 'setClientPassword', phone: '01011112222', password: '123' });
check('short password rejected', weak.ok === false, weak);

// --- set passwords ---
const setA = post(api, { action: 'admin', site: SITE, code: CODE, op: 'setClientPassword', phone: '01011112222', password: 'Ahmed-2026', name: 'أحمد سالم' });
check('password set for client A', setA.ok === true, setA);
check('no hash or salt leaks in admin payload', JSON.stringify(setA).indexOf('"hash"') < 0 && JSON.stringify(setA).indexOf('"salt"') < 0, Object.keys(setA));
const setB = post(api, { action: 'admin', site: SITE, code: CODE, op: 'setClientPassword', phone: '01033334444', password: 'Huda-2026', name: 'هدى فتحي' });
check('password set for client B', setB.ok === true, setB);
check('client list shows hasPassword', setA.clients.filter(c => c.phone === '01011112222')[0].hasPassword === true, setA.clients);

// --- login failures do not leak existence ---
const wrongPass = post(api, { action: 'clientLogin', site: SITE, phone: '01011112222', password: 'nope-nope' });
const unknownPhone = post(api, { action: 'clientLogin', site: SITE, phone: '01099990000', password: 'nope-nope' });
check('wrong password rejected', wrongPass.ok === false, wrongPass);
check('unknown phone rejected', unknownPhone.ok === false, unknownPhone);
check('same error text for both', wrongPass.error === unknownPhone.error, [wrongPass.error, unknownPhone.error]);

// --- login ok ---
const loginA = post(api, { action: 'clientLogin', site: SITE, phone: '01011112222', password: 'Ahmed-2026' });
check('client A logs in', loginA.ok === true && !!loginA.token, loginA);
check('login does not return a hash', JSON.stringify(loginA).indexOf('hash') < 0, loginA);
const loginAPhoneIntl = post(api, { action: 'clientLogin', site: SITE, phone: '+20 101 111 2222', password: 'Ahmed-2026' });
check('login accepts formatted phone', loginAPhoneIntl.ok === true, loginAPhoneIntl);

// --- case + hearings ---
const caseA = post(api, { action: 'admin', site: SITE, code: CODE, op: 'saveCase', phone: '01011112222', name: 'أحمد سالم', title: 'نزاع إيجار شقة المعادي', court: 'محكمة جنوب القاهرة', caseNo: '1234/2026', type: 'مدني', status: 'قيد النظر', note: '' });
check('case created', caseA.ok === true && caseA.cases.length === 1, caseA.cases);
const caseId = caseA.cases[0].id;
const h1 = post(api, { action: 'admin', site: SITE, code: CODE, op: 'saveHearing', caseId: caseId, date: '2026-12-29', time: '10:30', court: 'محكمة جنوب القاهرة', caseNo: '1234/2026', type: 'مرافعة', note: 'تحضير المذكرات' });
check('hearing created', h1.ok === true && h1.hearings.length === 1, h1.hearings);
const h2 = post(api, { action: 'admin', site: SITE, code: CODE, op: 'saveHearing', caseId: caseId, date: '2026-12-24', time: '09:00', court: 'محكمة جنوب القاهرة', caseNo: '1234/2026', type: 'جلسة إجرائية', note: '' });
check('second hearing created', h2.ok === true && h2.hearings.length === 2, h2.hearings);
check('client list flags next hearing', h2.clients.filter(c => c.phone === '01011112222')[0].nextHearing === '2026-12-24 09:00', h2.clients);

// --- hearing validation ---
const badHearing = post(api, { action: 'admin', site: SITE, code: CODE, op: 'saveHearing', caseId: 'nope', date: '2026-12-30' });
check('hearing on unknown case rejected', badHearing.ok === false, badHearing);
const badCase = post(api, { action: 'admin', site: SITE, code: CODE, op: 'saveCase', phone: '', title: '' });
check('case without phone/title rejected', badCase.ok === false, badCase);

// --- client sees only their own data ---
const dataA = post(api, { action: 'clientData', site: SITE, token: loginA.token });
check('client data ok', dataA.ok === true, dataA);
check('client sees own request only', dataA.requests.length === 1 && dataA.requests[0].name === 'أحمد سالم', dataA.requests);
check('client sees own case', dataA.cases.length === 1 && dataA.cases[0].title.indexOf('المعادي') >= 0, dataA.cases);
check('client sees hearings sorted', dataA.cases[0].hearings.length === 2 && dataA.cases[0].hearings[0].date === '2026-12-24', dataA.cases[0].hearings);
check('client payload has no other client data', JSON.stringify(dataA).indexOf('هدى') < 0, dataA.client);
check('client payload has no hash', JSON.stringify(dataA).indexOf('hash') < 0, Object.keys(dataA));

// --- second client sees nothing of the first ---
const loginB = post(api, { action: 'clientLogin', site: SITE, phone: '01033334444', password: 'Huda-2026' });
const dataB = post(api, { action: 'clientData', site: SITE, token: loginB.token });
check('client B sees own request', dataB.requests.length === 1 && dataB.requests[0].name === 'هدى فتحي', dataB.requests);
check('client B sees no cases', dataB.cases.length === 0, dataB.cases);
check('client B cannot see A data', JSON.stringify(dataB).indexOf('أحمد') < 0, dataB.client);

// --- session handling ---
const badToken = post(api, { action: 'clientData', site: SITE, token: 'not-a-token' });
check('bad token rejected', badToken.ok === false, badToken);
const out1 = post(api, { action: 'clientLogout', site: SITE, token: loginB.token });
check('logout ok', out1.ok === true, out1);
const afterLogout = post(api, { action: 'clientData', site: SITE, token: loginB.token });
check('token dead after logout', afterLogout.ok === false, afterLogout);

// expired session
const sessKey = Object.keys(propsMap).filter(k => k.indexOf('D:' + SITE + ':session:') === 0)[0];
const sess = JSON.parse(propsMap[sessKey]);
sess.exp = Date.now() - 1000;
propsMap[sessKey] = JSON.stringify(sess);
const expired = post(api, { action: 'clientData', site: SITE, token: sess.id });
check('expired session rejected', expired.ok === false, expired);

// --- password reset replaces the old one ---
const resetA = post(api, { action: 'admin', site: SITE, code: CODE, op: 'setClientPassword', phone: '01011112222', password: 'Ahmed-2027' });
check('reset ok', resetA.ok === true, resetA);
const oldPass = post(api, { action: 'clientLogin', site: SITE, phone: '01011112222', password: 'Ahmed-2026' });
const newPass = post(api, { action: 'clientLogin', site: SITE, phone: '01011112222', password: 'Ahmed-2027' });
check('old password stops working', oldPass.ok === false, oldPass);
check('new password works', newPass.ok === true, newPass);

// --- delete case removes its hearings ---
const delCase = post(api, { action: 'admin', site: SITE, code: CODE, op: 'deleteCase', id: caseId });
check('case deleted', delCase.ok === true && delCase.cases.length === 0, delCase.cases);
check('its hearings deleted too', delCase.hearings.length === 0, delCase.hearings);

// --- admin auth still required ---
const noAuth = post(api, { action: 'admin', site: SITE, code: 'x', op: 'saveCase', phone: '01011112222', title: 'x' });
check('case save needs admin code', noAuth.ok === false, noAuth);

// --- tenant isolation for clients ---
const otherTenant = post(api, { action: 'clientLogin', site: 'other-office', phone: '01011112222', password: 'Ahmed-2027' });
check('client login is per copy', otherTenant.ok === false, otherTenant);

console.log(fails ? `\n${fails} FAILURES` : '\nALL PASS');
process.exit(fails ? 1 : 0);
