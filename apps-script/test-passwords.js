// تخزين كلمات السر: PBKDF2-HMAC-SHA256 بصيغة iterations:salt:hash، وترقية القديم أول دخول.
const fs = require('fs');
const crypto = require('crypto');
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
  computeDigest(a, s) { return fakeDigest(String(s)); },
  computeHmacSha256Signature(value, key) {
    const toBuf = (x) => Array.isArray(x) ? Buffer.from(x.map(b => (b + 256) % 256)) : Buffer.from(String(x), 'utf8');
    const sig = crypto.createHmac('sha256', toBuf(key)).update(toBuf(value)).digest();
    return Array.from(sig).map(b => (b > 127 ? b - 256 : b));
  },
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
global.DriveApp = { getFoldersByName() { return { hasNext: () => false }; }, createFolder() { return { getId: () => 'F' }; },
  getFolderById() { return { getId: () => 'F', createFile: () => ({ getId: () => 'X' }) }; }, getFileById() { return { setTrashed() {}, getBlob: () => ({ getBytes: () => [1] }) }; } };

const src = fs.readFileSync(process.argv[2], 'utf8');
eval(src + '\n;global.__api = { doGet, doPost }; global.__probe = { passVerify_, passSet_, pbkdf2Hex_, hash_, docGet, docPut, newSalt_ };');
const api = global.__api, probe = global.__probe;
const post = (a, b) => JSON.parse(a.doPost({ postData: { contents: JSON.stringify(b) } }).text);
const SITE = 'esraamshoaib3-star.github.io-law-office-template', CODE = 'OFFICE-2026';
let fails = 0;
const check = (l, c, x) => { console.log((c ? 'ok   ' : 'FAIL ') + l + (c ? '' : ' :: ' + JSON.stringify(x))); if (!c) fails++; };

// 1) عميل جديد: التخزين بالصيغة الجديدة
let l = post(api, { action: 'admin', site: SITE, code: CODE, op: 'setClientPassword', phone: '01011112222', name: 'أحمد سالم', password: 'Ahmed-2026' });
const cdoc = probe.docGet(SITE, 'client', '01011112222');
check('كلمة سر العميل متخزنة بصيغة iterations:salt:hash', /^\d+:[^:]+:[0-9a-f]{64}$/.test(String(cdoc.hash)), cdoc.hash);
check('عدد التكرارات 10000 على الأقل', parseInt(String(cdoc.hash).split(':')[0], 10) >= 10000, String(cdoc.hash).split(':')[0]);
check('الملح القديم مش مستخدم', cdoc.salt === '', cdoc.salt);
check('النوع مسجل', cdoc.alg === 'pbkdf2-sha256', cdoc.alg);
check('العميل بيدخل بكلمة السر الصح', post(api, { action: 'clientLogin', site: SITE, phone: '01011112222', password: 'Ahmed-2026' }).ok === true, 'login');
check('كلمة سر غلط بتترفض', post(api, { action: 'clientLogin', site: SITE, phone: '01011112222', password: 'Ahmed-2027' }).ok === false, 'wrong');

// 2) ترقية حساب قديم (SHA-256) أول دخول ناجح
const legacy = probe.hash_('Huda-2026', 'oldsalt123');
probe.docPut(SITE, 'client', { id: '01033334444', phone: '01033334444', name: 'هدى فتحي', salt: 'oldsalt123', hash: legacy });
let before = probe.docGet(SITE, 'client', '01033334444');
check('الحساب القديم متخزن بالطريقة القديمة', !/^\d+:[^:]+:[0-9a-f]{64}$/.test(before.hash), before.hash);
check('الحساب القديم بيدخل بكلمة السر الصح', post(api, { action: 'clientLogin', site: SITE, phone: '01033334444', password: 'Huda-2026' }).ok === true, 'legacy login');
let after = probe.docGet(SITE, 'client', '01033334444');
check('اترقّى تلقائي للصيغة الجديدة بعد الدخول', /^\d+:[^:]+:[0-9a-f]{64}$/.test(after.hash), after.hash);
check('وبيدخل تاني بالصيغة الجديدة', post(api, { action: 'clientLogin', site: SITE, phone: '01033334444', password: 'Huda-2026' }).ok === true, 'post-upgrade login');
check('وكلمة سر غلط لسه بتترفض بعد الترقية', post(api, { action: 'clientLogin', site: SITE, phone: '01033334444', password: 'Huda-2025' }).ok === false, 'post-upgrade wrong');

// 3) حساب قديم بكلمة سر غلط: مفيش ترقية
probe.docPut(SITE, 'client', { id: '01066667777', phone: '01066667777', name: 'سلمى', salt: 's2', hash: probe.hash_('Salma-2026', 's2') });
post(api, { action: 'clientLogin', site: SITE, phone: '01066667777', password: 'wrong-one' });
check('الدخول الغلط مابيرقّيش الحساب', probe.docGet(SITE, 'client', '01066667777').hash === probe.hash_('Salma-2026', 's2'), 'not upgraded');

// 4) صاحب المكتب
let r = post(api, { action: 'ownerSetup', site: SITE, login: 'lawyer', password: 'OwnerPass-2026' });
check('حساب المالك اتعمل', r.ok === true && !!r.token, r);
const odoc = probe.docGet(SITE, 'owner', 'main');
check('كلمة سر المالك بالصيغة الجديدة', /^\d+:[^:]+:[0-9a-f]{64}$/.test(String(odoc.hash)), odoc.hash);
check('المالك بيدخل', post(api, { action: 'ownerLogin', site: SITE, login: 'lawyer', password: 'OwnerPass-2026' }).ok === true, 'owner login');
check('المالك بكلمة غلط بيترفض', post(api, { action: 'ownerLogin', site: SITE, login: 'lawyer', password: 'OwnerPass-2027' }).ok === false, 'owner wrong');
r = post(api, { action: 'ownerChange', site: SITE, token: r.token, password: 'OwnerPass-2026', newPassword: 'NewOwnerPass-2026' });
check('تغيير كلمة سر المالك بيشتغل', r.ok === true, r);
check('كلمة السر القديمة بقت مرفوضة', post(api, { action: 'ownerLogin', site: SITE, login: 'lawyer', password: 'OwnerPass-2026' }).ok === false, 'old');
check('الجديدة بتفتح', post(api, { action: 'ownerLogin', site: SITE, login: 'lawyer', password: 'NewOwnerPass-2026' }).ok === true, 'new');
check('تغيير كلمة السر بكلمة حالية غلط بيترفض', post(api, { action: 'ownerChange', site: SITE, token: r.token || '', password: 'nope', newPassword: 'X1234567' }).ok === false, 'change with wrong current');

// 5) الفريق
const oTok = post(api, { action: 'ownerLogin', site: SITE, login: 'lawyer', password: 'NewOwnerPass-2026' }).token;
l = post(api, { action: 'admin', site: SITE, token: oTok, op: 'staffSave', name: 'منى عبد الله', phone: '01055556666', role: 'lawyer' });
const mona = (l.staff || [])[0];
post(api, { action: 'admin', site: SITE, token: oTok, op: 'staffPassword', id: mona.id, password: 'Mona-2026' });
const sdoc = probe.docGet(SITE, 'staff', mona.id);
check('كلمة سر الفريق بالصيغة الجديدة', /^\d+:[^:]+:[0-9a-f]{64}$/.test(String(sdoc.hash)), sdoc.hash);
check('الفريق بيدخل', post(api, { action: 'staffLogin', site: SITE, phone: '01055556666', password: 'Mona-2026' }).ok === true, 'staff login');
check('الفريق بكلمة غلط بيترفض', post(api, { action: 'staffLogin', site: SITE, phone: '01055556666', password: 'Mona-2025' }).ok === false, 'staff wrong');

// 6) عدد التكرارات بيتقرا من السجل نفسه
const salt2 = probe.newSalt_();
const custom = '20000:' + salt2 + ':' + probe.pbkdf2Hex_('Custom-2026', salt2, 20000, 32);
probe.docPut(SITE, 'client', { id: '01099990000', phone: '01099990000', name: 'اختبار', hash: custom, salt: '' });
check('سجل بعدد تكرارات مختلف بيدخل', post(api, { action: 'clientLogin', site: SITE, phone: '01099990000', password: 'Custom-2026' }).ok === true, 'custom iter');
check('وسجل تالف مابيكسرش الدخول', (function () {
  probe.docPut(SITE, 'client', { id: '01088880000', phone: '01088880000', name: 'تالف', hash: 'xxx:yyy:zzz', salt: '' });
  const res = post(api, { action: 'clientLogin', site: SITE, phone: '01088880000', password: 'whatever' });
  return res.ok === false && /غير صحيح/.test(res.error || '');
})(), 'broken record');

// 7) نفس كلمة السر مابتطلعش نفس الهاش (ملح مختلف)
const a1 = probe.passSet_({}, 'SamePass-2026').hash;
const a2 = probe.passSet_({}, 'SamePass-2026').hash;
check('نفس كلمة السر بتطلع هاشين مختلفين', a1 !== a2 && /^\d+:[^:]+:[0-9a-f]{64}$/.test(a1), [a1.slice(0, 20), a2.slice(0, 20)]);

console.log(fails ? `\n${fails} FAILURES` : '\nALL PASS');
process.exit(fails ? 1 : 0);
