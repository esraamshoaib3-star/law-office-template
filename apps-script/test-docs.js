// مستندات القضايا: رفع، تنزيل، حذف، صلاحيات الفريق، وحذف القضية.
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
  newBlob(bytes, mime, name) { return { bytes: Array.from(bytes), mime: mime, name: name, getBytes() { return this.bytes; } }; },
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
global.ScriptApp = {
  _t: [],
  getProjectTriggers: function () { return this._t; },
  deleteTrigger: function () {},
  newTrigger: function () { return { timeBased: function () { return { atHour: function () { return { everyDays: function () { return { create: function () {} }; } }; } }; } }; }
};

// درايف وهمي
const drive = { files: {}, folders: {}, seq: 0 };
function makeFile(name, bytes, mime) {
  drive.seq++;
  const id = 'FILE-' + drive.seq;
  drive.files[id] = { id, name, bytes, mime, trashed: false };
  return { getId: () => id, getBlob: () => ({ getBytes: () => drive.files[id].bytes, mime: mime }), setTrashed: v => { drive.files[id].trashed = v; } };
}
let driveBroken = false;
global.DriveApp = {
  createFolder(name) { drive.seq++; const id = 'FOLDER-' + drive.seq; drive.folders[id] = { id, name }; return { getId: () => id, createFile(blob) { return makeFile(blob.name, blob.getBytes(), blob.mime); } }; },
  getFolderById(id) { if (driveBroken) throw new Error('Authorization is required to perform that action.'); if (!drive.folders[id]) throw new Error('not found'); const f = drive.folders[id]; return { getId: () => f.id, createFile(blob) { if (driveBroken) throw new Error('Authorization is required to perform that action.'); return makeFile(blob.name, blob.getBytes(), blob.mime); } }; },
  getFoldersByName(name) { const hit = Object.values(drive.folders).filter(f => f.name === name); let i = 0; return { hasNext: () => i < hit.length, next: () => ({ getId: () => hit[i++].id }) }; },
  getFileById(id) { if (driveBroken) throw new Error('Authorization is required to perform that action.'); const f = drive.files[id]; if (!f) throw new Error('not found'); return { getId: () => f.id, getBlob: () => ({ getBytes: () => f.bytes, mime: f.mime }), setTrashed: v => { f.trashed = v; } }; }
};

const src = fs.readFileSync(process.argv[2], 'utf8');
eval(src + '\n;global.__api = { doGet, doPost };');
const api = global.__api;
const post = (a, b) => JSON.parse(a.doPost({ postData: { contents: JSON.stringify(b) } }).text);
const SITE = 'esraamshoaib3-star.github.io-law-office-template', CODE = 'OFFICE-2026';
let fails = 0;
const check = (l, c, x) => { console.log((c ? 'ok   ' : 'FAIL ') + l + (c ? '' : ' :: ' + JSON.stringify(x))); if (!c) fails++; };

post(api, { action: 'create', site: SITE, data: { name: 'أحمد سالم', phone: '01011112222', type: 'عقارية', details: 'نزاع إيجار' } });
let l = post(api, { action: 'admin', site: SITE, code: CODE, op: 'saveCase', phone: '01011112222', name: 'أحمد سالم', title: 'نزاع إيجار', court: 'محكمة جنوب القاهرة', caseNo: '1234/2026' });
const caseId = l.cases[0].id;
l = post(api, { action: 'admin', site: SITE, code: CODE, op: 'staffSave', name: 'منى عبد الله', phone: '01055556666', role: 'lawyer' });
const mona = l.staff[0];
post(api, { action: 'admin', site: SITE, code: CODE, op: 'staffPassword', id: mona.id, password: 'Mona-2026' });
post(api, { action: 'admin', site: SITE, code: CODE, op: 'assign', kind: 'case', id: caseId, staffId: mona.id });

// 1) رفع مستند
const payload = Buffer.from('عقد إيجار — نسخة مصورة').toString('base64');
l = post(api, { action: 'admin', site: SITE, code: CODE, op: 'docUpload', caseId, name: 'عقد-الإيجار.pdf', mime: 'application/pdf', data: payload });
check('المستند اترفع', l.ok !== false && (l.documents || []).length === 1, l);
const doc0 = (l.documents || [])[0] || {};
check('الاسم والنوع والحجم مسجلين', doc0.name === 'عقد-الإيجار.pdf' && doc0.mime === 'application/pdf' && doc0.size > 0, doc0);
check('الملف اتحفظ في فولدر المكتب', Object.values(drive.folders).some(f => f.name.indexOf('مستندات المكتب') === 0), Object.keys(drive.folders));
check('مفيش محتوى الملف في السجل', !('data' in doc0) && !('bytes' in doc0), Object.keys(doc0));

// 2) تنزيل
let d = post(api, { action: 'admin', site: SITE, code: CODE, op: 'docDownload', id: doc0.id });
check('التنزيل بيرجع نفس الملف', d.ok === true && d.name === 'عقد-الإيجار.pdf' && Buffer.from(d.data, 'base64').toString() === 'عقد إيجار — نسخة مصورة', d && d.name);

// 3) تحقق
check('رفع بدون قضية بيترفض', post(api, { action: 'admin', site: SITE, code: CODE, op: 'docUpload', name: 'x.pdf', data: payload }).ok === false, 'no case');
check('رفع بملف فاضي بيترفض', post(api, { action: 'admin', site: SITE, code: CODE, op: 'docUpload', caseId, name: 'x.pdf', data: '' }).ok === false, 'empty');
check('رفع بملف أكبر من 10 ميجا بيترفض', (function () {
  const big = Buffer.alloc(10 * 1024 * 1024 + 5).toString('base64');
  return post(api, { action: 'admin', site: SITE, code: CODE, op: 'docUpload', caseId, name: 'big.pdf', data: big }).ok === false;
})(), 'size');

// 4) صلاحية درايف ناقصة: رسالة واضحة
driveBroken = true;
d = post(api, { action: 'admin', site: SITE, code: CODE, op: 'docUpload', caseId, name: 'تاني.pdf', data: payload });
check('نقص صلاحية درايف بيترجع رسالة واضحة', d.ok === false && d.needsPerm === true && /درايف/.test(d.error), d);
driveBroken = false;

// 5) الفريق: منى تنزّل مستند قضيتها
let sl = post(api, { action: 'staffLogin', site: SITE, phone: '01055556666', password: 'Mona-2026' });
let sd = post(api, { action: 'staffData', site: SITE, token: sl.token });
check('منى شايفة مستندات قضيتها', (sd.documents || []).length === 1 && sd.documents[0].name === 'عقد-الإيجار.pdf', sd.documents);
d = post(api, { action: 'staffAdd', site: SITE, token: sl.token, op: 'docDownload', id: doc0.id });
check('منى بتنزّل المستند', d.ok === true && Buffer.from(d.data, 'base64').toString().indexOf('عقد') === 0, d && d.name);

// كريم مش مسند له حاجة
l = post(api, { action: 'admin', site: SITE, code: CODE, op: 'staffSave', name: 'كريم فتحي', phone: '01077778888', role: 'assistant' });
post(api, { action: 'admin', site: SITE, code: CODE, op: 'staffPassword', id: l.staff.filter(s => s.name === 'كريم فتحي')[0].id, password: 'Karim-2026' });
let kl = post(api, { action: 'staffLogin', site: SITE, phone: '01077778888', password: 'Karim-2026' });
let kd = post(api, { action: 'staffData', site: SITE, token: kl.token });
check('كريم مش شايف مستندات حد تاني', (kd.documents || []).length === 0, kd.documents);
check('كريم مش قادر ينزّل مستند مش بتاعه', post(api, { action: 'staffAdd', site: SITE, token: kl.token, op: 'docDownload', id: doc0.id }).ok === false, 'perm');

// 6) البوابة مابتشوفش مستندات
post(api, { action: 'admin', site: SITE, code: CODE, op: 'setClientPassword', phone: '01011112222', name: 'أحمد سالم', password: 'Ahmed-2026' });
const cl = post(api, { action: 'clientLogin', site: SITE, phone: '01011112222', password: 'Ahmed-2026' });
const cd = post(api, { action: 'clientData', site: SITE, token: cl.token });
check('بوابة الموكل مابتجيبش مستندات', !('documents' in cd), Object.keys(cd));

// 7) حذف مستند
l = post(api, { action: 'admin', site: SITE, code: CODE, op: 'docDelete', id: doc0.id });
check('حذف المستند بيشيله من السجل', (l.documents || []).length === 0, l.documents);
check('الملف بيروح للسلة في درايف', Object.values(drive.files).some(f => f.trashed), Object.keys(drive.files));

// 8) حذف القضية بيشيل مستنداتها
l = post(api, { action: 'admin', site: SITE, code: CODE, op: 'docUpload', caseId, name: 'مستند-تاني.pdf', mime: 'application/pdf', data: payload });
check('اترفع مستند تاني', (l.documents || []).length === 1, l.documents);
post(api, { action: 'admin', site: SITE, code: CODE, op: 'deleteCase', id: caseId });
l = post(api, { action: 'admin', site: SITE, code: CODE, op: 'list' });
check('حذف القضية بيشيل مستنداتها', (l.documents || []).length === 0, l.documents);

console.log(fails ? `\n${fails} FAILURES` : '\nALL PASS');
process.exit(fails ? 1 : 0);
