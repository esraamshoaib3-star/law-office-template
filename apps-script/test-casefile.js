// ملف القضية: الخصم وتاريخ رفع الدعوى، رول الجلسة والقرار، وربط مرفق بجلسة.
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
global.DriveApp = { getFoldersByName() { return { hasNext: () => false }; }, createFolder() { return { getId: () => 'FD' }; },
  getFolderById() { return { getId: () => 'FD', createFile: (b) => { const id = 'F' + Object.keys(files).length; files[id] = { trashed: false, bytes: b.getBytes() }; return { getId: () => id }; } }; },
  getFileById(id) { return { setTrashed() { files[id].trashed = true; }, getBlob: () => ({ getBytes: () => files[id].bytes }) }; } };

const src = fs.readFileSync(process.argv[2], 'utf8');
eval(src + '\n;global.__api = { doGet, doPost };');
const api = global.__api;
const post = (a, b) => JSON.parse(a.doPost({ postData: { contents: JSON.stringify(b) } }).text);
const SITE = 'esraamshoaib3-star.github.io-law-office-template', CODE = 'OFFICE-2026';
let fails = 0;
const check = (l, c, x) => { console.log((c ? 'ok   ' : 'FAIL ') + l + (c ? '' : ' :: ' + JSON.stringify(x))); if (!c) fails++; };

post(api, { action: 'create', site: SITE, data: { name: 'أحمد سالم', phone: '01011112222', type: 'عقارية', details: 'نزاع إيجار' } });
let l = post(api, { action: 'admin', site: SITE, code: CODE, op: 'saveCase', phone: '01011112222', name: 'أحمد سالم',
  title: 'نزاع إيجار شقة المعادي', opponent: 'ورثة محمد علي', filedAt: '2026-09-15', court: 'محكمة جنوب القاهرة', caseNo: '1234/2026' });
const c = (l.cases || [])[0] || {};
check('الخصم وتاريخ رفع الدعوى اتسجلوا', c.opponent === 'ورثة محمد علي' && c.filedAt === '2026-09-15', c);

// 3 جلسات بالترتيب
const dates = ['2026-10-06', '2026-11-10', '2026-12-29'];
const ids = [];
for (let i = 0; i < dates.length; i++) {
  l = post(api, { action: 'admin', site: SITE, code: CODE, op: 'saveHearing', caseId: c.id, date: dates[i], time: '10:30',
    type: 'مرافعة', roll: 'رول ' + (120 + i), decision: i === 2 ? 'حجز للحكم' : 'تأجيل للمرافعة',
    note: 'ملاحظات الجلسة ' + (i + 1) });
  ids.push((l.hearings || []).filter(h => h.date === dates[i])[0].id);
}
l = post(api, { action: 'admin', site: SITE, code: CODE, op: 'list' });
const hs = (l.hearings || []).filter(h => h.caseId === c.id).sort((a, b) => String(a.date).localeCompare(String(b.date)));
check('تلات جلسات مسجلين بالترتيب', hs.length === 3 && hs.map(h => h.date).join() === dates.join(), hs.map(h => h.date));
check('رول الجلسة والقرار اتسجلوا', hs[0].roll === 'رول 120' && hs[2].decision === 'حجز للحكم', hs.map(h => [h.roll, h.decision]));

// مرفق مربوط بجلسة
l = post(api, { action: 'admin', site: SITE, code: CODE, op: 'docUpload', caseId: c.id, hearingId: ids[1],
  name: 'محضر-الجلسة.pdf', mime: 'application/pdf', data: Buffer.from('محضر').toString('base64') });
const doc = (l.documents || [])[0] || {};
check('المرفق اتربط بالجلسة', doc.hearingId === ids[1], doc);
l = post(api, { action: 'admin', site: SITE, code: CODE, op: 'docUpload', caseId: c.id, name: 'توكيل.pdf', mime: 'application/pdf', data: Buffer.from('توكيل').toString('base64') });
const plain = (l.documents || []).filter(d => d.name === 'توكيل.pdf')[0] || {};
check('مرفق القضية من غير جلسة فضل من غير ربط', !plain.hearingId, plain);

// الفريق المسند له يشوف القرارات والمرفقات
post(api, { action: 'admin', site: SITE, code: CODE, op: 'staffSave', name: 'منى عبد الله', phone: '01055556666', role: 'lawyer' });
l = post(api, { action: 'admin', site: SITE, code: CODE, op: 'list' });
const mona = (l.staff || [])[0];
post(api, { action: 'admin', site: SITE, code: CODE, op: 'staffPassword', id: mona.id, password: 'Mona-2026' });
post(api, { action: 'admin', site: SITE, code: CODE, op: 'assign', kind: 'case', id: c.id, staffId: mona.id });
const sl = post(api, { action: 'staffLogin', site: SITE, phone: '01055556666', password: 'Mona-2026' });
const sd = post(api, { action: 'staffData', site: SITE, token: sl.token });
check('الفريق بيشوف جلسات القضية بقراراتها', (sd.cases[0].hearings || []).length === 3 && sd.cases[0].hearings[2].decision === 'حجز للحكم', sd.cases[0].hearings);
check('الفريق بيشوف مرفقات القضية بالربط', (sd.documents || []).some(d => d.hearingId === ids[1]), sd.documents);

// البوابة مابتشوفش قرارات ولا مرفقات
post(api, { action: 'admin', site: SITE, code: CODE, op: 'setClientPassword', phone: '01011112222', name: 'أحمد سالم', password: 'Ahmed-2026' });
const cl = post(api, { action: 'clientLogin', site: SITE, phone: '01011112222', password: 'Ahmed-2026' });
const cd = post(api, { action: 'clientData', site: SITE, token: cl.token });
const raw = JSON.stringify(cd);
check('البوابة مابتشوفش القرارات ولا الملاحظات ولا المرفقات', raw.indexOf('حجز للحكم') < 0 && raw.indexOf('ملاحظات الجلسة') < 0 && raw.indexOf('documents') < 0 && raw.indexOf('roll') < 0, raw.slice(0, 300));
check('البوابة لسه شايفة مواعيد الجلسات', (cd.cases[0].hearings || []).length === 3 && cd.cases[0].hearings[0].date === dates[0], cd.cases[0].hearings);

// تعديل جلسة بيحافظ على القرار لو مش مبعوت
l = post(api, { action: 'admin', site: SITE, code: CODE, op: 'saveHearing', id: ids[2], caseId: c.id, date: dates[2], time: '11:00' });
const edited = (l.hearings || []).filter(h => h.id === ids[2])[0];
check('تعديل الجلسة بيحافظ على القرار والرول', edited.decision === 'حجز للحكم' && edited.roll === 'رول 122' && edited.time === '11:00', edited);

// إسناد القضية مايضيعش لوحده
const caseId0 = c.id;
l = post(api, { action: 'admin', site: SITE, code: CODE, op: 'saveCase', id: caseId0, title: 'نزاع إيجار شقة المعادي', phone: '01011112222', name: 'أحمد سالم', court: 'محكمة جنوب القاهرة', caseNo: '1234/2026' });
let kept = (l.cases || []).filter(x => x.id === caseId0)[0] || {};
check('تعديل القضية من غير خانة المسؤول بيحافظ على الإسناد', String(kept.assignedTo) === String(mona.id), kept.assignedTo);
l = post(api, { action: 'admin', site: SITE, code: CODE, op: 'saveCase', id: caseId0, title: 'نزاع إيجار شقة المعادي', phone: '01011112222', name: 'أحمد سالم', assignedTo: 'S-NOPE' });
check('مش بيقبل إسناد لشخص مش موجود', l.ok === false && /غير موجود/.test(l.error || ''), l);
l = post(api, { action: 'admin', site: SITE, code: CODE, op: 'list' });
kept = (l.cases || []).filter(x => x.id === caseId0)[0] || {};
check('الإسناد فضل زي ما هو بعد المحاولة المرفوضة', String(kept.assignedTo) === String(mona.id), kept.assignedTo);

console.log(fails ? `\n${fails} FAILURES` : '\nALL PASS');
process.exit(fails ? 1 : 0);
