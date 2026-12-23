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
const api = require('/tmp/api-eval.js');
const send = api.post;
let fails = 0;
function check(name, cond, extra) { if (cond) console.log('ok   ' + name); else { fails++; console.log('FAIL ' + name + ' :: ' + JSON.stringify(extra)); } }

// 1) إنشاء حساب المكتب وجلسته
let r = send({ action: 'ownerSetup', site: SITE, login: 'lawyer', password: 'Owner-2026' });
check('إنشاء حساب المكتب بيرجع توكن', r.ok === true && !!r.token, r);
const tok = r.token;
const DAY = 86400000;
function sessExp(type, id) {
  const raw = api.props()[api.key(SITE, type, id)];
  return raw ? Number(JSON.parse(raw).exp) : 0;
}
const now = Date.now();
check('جلسة المكتب 30 يوم', Math.abs(sessExp('ownersession', tok) - now - 30 * DAY) < 5 * 60000, (sessExp('ownersession', tok) - now) / DAY);
r = send({ action: 'admin', site: SITE, token: tok, op: 'list' });
check('التوكن بيفتح اللوحة', r.ok === true, r.error);

// 2) التجديد مع الاستخدام: لو فضل أقل من نص المدة، الجلسة تتمدد
api.setDoc(SITE, 'ownersession', { id: tok, exp: now + DAY });
r = send({ action: 'admin', site: SITE, token: tok, op: 'list' });
check('الجلسة بتتجدد لوحدها مع الاستخدام', Math.abs(sessExp('ownersession', tok) - Date.now() - 30 * DAY) < 5 * 60000, (sessExp('ownersession', tok) - Date.now()) / DAY);

// 3) الجلسة المنتهية بترجع كود AUTH مش رسالة عامة
api.setDoc(SITE, 'ownersession', { id: tok, exp: Date.now() - 1000 });
r = send({ action: 'admin', site: SITE, token: tok, op: 'list' });
check('الجلسة المنتهية كودها AUTH', r.ok === false && r.code === 'AUTH', r);

// 4) جلسة الفريق والموكل 7 أيام
r = send({ action: 'admin', site: SITE, token: api.freshOwner(SITE), op: 'staffSave', name: 'منى عبد الله', phone: '01055556666', role: 'lawyer' });
const st = (r.staff || [])[0];
send({ action: 'admin', site: SITE, token: api.freshOwner(SITE), op: 'staffPassword', id: st.id, password: 'Mona-2026' });
const sl = send({ action: 'staffLogin', site: SITE, phone: '01055556666', password: 'Mona-2026' });
check('جلسة الفريق 7 أيام', Math.abs(sessExp('staffsession', sl.token) - Date.now() - 7 * DAY) < 5 * 60000, (sessExp('staffsession', sl.token) - Date.now()) / DAY);
const sd = send({ action: 'staffData', site: SITE, token: 'nope' });
check('توكن الفريق الغلط كوده AUTH', sd.ok === false && sd.code === 'AUTH', sd);

send({ action: 'admin', site: SITE, token: api.freshOwner(SITE), op: 'setClientPassword', phone: '01011112222', name: 'أحمد سالم', password: 'Ahmed-2026' });
const cl = send({ action: 'clientLogin', site: SITE, phone: '01011112222', password: 'Ahmed-2026' });
check('جلسة الموكل 7 أيام', Math.abs(sessExp('session', cl.token) - Date.now() - 7 * DAY) < 5 * 60000, (sessExp('session', cl.token) - Date.now()) / DAY);
const cd = send({ action: 'clientData', site: SITE, token: 'nope' });
check('توكن الموكل الغلط كوده AUTH', cd.ok === false && cd.code === 'AUTH', cd);

// 5) الخروج بيمسح الجلسة
const t2 = api.freshOwner(SITE);
send({ action: 'ownerLogout', site: SITE, token: t2 });
r = send({ action: 'admin', site: SITE, token: t2, op: 'list' });
check('بعد الخروج التوكن مابيفتحش', r.ok === false && r.code === 'AUTH', r);

console.log(fails ? `\n${fails} FAILURES` : '\nALL PASS');
process.exit(fails ? 1 : 0);
