// المواعيد القانونية: إنشاء، إسناد، قفل، حذف، التذكير، وصلاحيات الفريق.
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
  formatDate(d, tz, fmt) { const p = n => String(n).padStart(2, '0');
    if (fmt === 'yyyy-MM-dd HH:mm') return `${d.getFullYear()}-${p(d.getMonth()+1)}-${p(d.getDate())} ${p(d.getHours())}:${p(d.getMinutes())}`;
    if (fmt === 'yyyy-MM-dd') return `${d.getFullYear()}-${p(d.getMonth()+1)}-${p(d.getDate())}`;
    if (fmt === 'yyMMdd') return `${String(d.getFullYear()).slice(2)}${p(d.getMonth()+1)}${p(d.getDate())}`;
    if (fmt === 'yyMMddHHmmss') return `${String(d.getFullYear()).slice(2)}${p(d.getMonth()+1)}${p(d.getDate())}${p(d.getHours())}${p(d.getMinutes())}${p(d.getSeconds())}`;
    throw new Error('fmt ' + fmt); } };
const ContentService = { MimeType: { JSON: 'json' }, createTextOutput(t) { return { text: t, setMimeType() { return this; } }; } };
const PERM = 'no sheets';
global.SpreadsheetApp = { create() { throw new Error(PERM); }, openById() { throw new Error(PERM); } };
global.PropertiesService = PropertiesService; global.LockService = LockService;
global.Utilities = Utilities; global.ContentService = ContentService;
const sent = [];
global.MailApp = { sendEmail(o) { sent.push(o); }, getRemainingDailyQuota() { return 100; } };
global.ScriptApp = { _t: [], getProjectTriggers() { return this._t; }, deleteTrigger(t) { this._t = this._t.filter(x => x !== t); },
  newTrigger(fn) { const self = this; return { timeBased() { return { atHour() { return { everyDays() { return { create() { self._t.push({ getHandlerFunction: () => fn }); } }; } }; } }; } }; } };

const src = fs.readFileSync(process.argv[2], 'utf8');
eval(src + '\n;global.__api = { doGet, doPost };');
const api = global.__api;
const post = (a, b) => JSON.parse(a.doPost({ postData: { contents: JSON.stringify(b) } }).text);

const SITE = 'esraamshoaib3-star.github.io-law-office-template', CODE = 'OFFICE-2026';
let fails = 0;
const check = (l, c, x) => { console.log((c ? 'ok   ' : 'FAIL ') + l + (c ? '' : ' :: ' + JSON.stringify(x))); if (!c) fails++; };
const today = o => { const d = new Date(); d.setDate(d.getDate() + o); const p = n => String(n).padStart(2, '0'); return `${d.getFullYear()}-${p(d.getMonth()+1)}-${p(d.getDate())}`; };

// قضية + فردين فريق
post(api, { action: 'create', site: SITE, data: { name: 'أحمد سالم', phone: '01011112222', type: 'عقارية', details: 'نزاع إيجار' } });
let l = post(api, { action: 'admin', site: SITE, code: CODE, op: 'saveCase', phone: '01011112222', name: 'أحمد سالم', title: 'نزاع إيجار', court: 'محكمة جنوب القاهرة', caseNo: '1234/2026' });
const caseId = l.cases[0].id;
l = post(api, { action: 'admin', site: SITE, code: CODE, op: 'staffSave', name: 'منى عبد الله', phone: '01055556666', role: 'lawyer', canAssign: false });
const mona = l.staff.filter(s => s.name === 'منى عبد الله')[0];
post(api, { action: 'admin', site: SITE, code: CODE, op: 'staffPassword', id: mona.id, password: 'Mona-2026' });
l = post(api, { action: 'admin', site: SITE, code: CODE, op: 'staffSave', name: 'كريم فتحي', phone: '01077778888', role: 'assistant' });
const karim = l.staff.filter(s => s.name === 'كريم فتحي')[0];
post(api, { action: 'admin', site: SITE, code: CODE, op: 'staffPassword', id: karim.id, password: 'Karim-2026' });
post(api, { action: 'admin', site: SITE, code: CODE, op: 'assign', kind: 'case', id: caseId, staffId: mona.id });

// 1) إنشاء ميعاد
l = post(api, { action: 'admin', site: SITE, code: CODE, op: 'saveDeadline', caseId, title: 'استئناف على الحكم', kind: 'استئناف', date: today(0), time: '10:00', note: 'آخر يوم' });
check('الميعاد بيتسجل', l.ok !== false && (l.deadlines || []).length === 1, l);
const dl = (l.deadlines || [])[0] || {};
check('الميعاد مربوط بالقضية وبعنوانه', dl.caseId === caseId && dl.title === 'استئناف على الحكم' && dl.kind === 'استئناف', dl);
check('الميعاد بيبدأ مفتوح', dl.done === false && !dl.doneAt, dl);

// 2) تحقق من المدخلات
check('ميعاد من غير عنوان بيترفض', post(api, { action: 'admin', site: SITE, code: CODE, op: 'saveDeadline', date: today(1) }).ok === false, 'no title');
check('ميعاد من غير تاريخ بيترفض', post(api, { action: 'admin', site: SITE, code: CODE, op: 'saveDeadline', title: 'تسليم مستندات' }).ok === false, 'no date');
check('ميعاد على قضية مش موجودة بيترفض', post(api, { action: 'admin', site: SITE, code: CODE, op: 'saveDeadline', caseId: 'C-nope', title: 'x', date: today(1) }).ok === false, 'bad case');
check('إسناد لشخص مش موجود بيترفض', post(api, { action: 'admin', site: SITE, code: CODE, op: 'saveDeadline', title: 'x', date: today(1), assignedTo: 'S-nope' }).ok === false, 'bad staff');

// 3) ميعاد بكرة + ميعاد بعيد
l = post(api, { action: 'admin', site: SITE, code: CODE, op: 'saveDeadline', caseId, title: 'تسليم مذكرة', kind: 'تسليم مستندات', date: today(1) });
const dlTomorrow = l.deadlines.filter(d => d.title === 'تسليم مذكرة')[0];
post(api, { action: 'admin', site: SITE, code: CODE, op: 'saveDeadline', title: 'تجديد رخصة المكتب', kind: 'ميعاد إداري', date: today(30) });
l = post(api, { action: 'admin', site: SITE, code: CODE, op: 'list' });
check('تلات مواعيد مسجلة', l.deadlines.length === 3, l.deadlines.length);
check('المواعيد بتوصل للوحة مرتبة بالتاريخ', l.deadlines.map(d => d.date).join() === [today(0), today(1), today(30)].sort().join(), l.deadlines.map(d => d.date));

// 4) القفل
l = post(api, { action: 'admin', site: SITE, code: CODE, op: 'deadlineDone', id: dl.id });
const dlDone = l.deadlines.filter(d => d.id === dl.id)[0];
check('الميعاد بيتقفل', dlDone.done === true && !!dlDone.doneAt, dlDone);
l = post(api, { action: 'admin', site: SITE, code: CODE, op: 'deadlineDone', id: dl.id, done: false });
check('الميعاد بيرجع مفتوح', l.deadlines.filter(d => d.id === dl.id)[0].done === false, 'reopen');

// 5) الفريق: منى شايفة مواعيد قضيتها، كريم لأ
let sl = post(api, { action: 'staffLogin', site: SITE, phone: '01055556666', password: 'Mona-2026' });
const monaTok = sl.token;
let md = post(api, { action: 'staffData', site: SITE, token: monaTok });
check('منى شايفة مواعيد القضية المسندة لها', (md.deadlines || []).length === 2, (md.deadlines || []).length);
check('معاها اسم الموكل والقضية', (md.deadlines[0] || {}).clientName === 'أحمد سالم', md.deadlines && md.deadlines[0]);
let kl = post(api, { action: 'staffLogin', site: SITE, phone: '01077778888', password: 'Karim-2026' });
let kd = post(api, { action: 'staffData', site: SITE, token: kl.token });
check('كريم مش شايف مواعيد حد تاني', (kd.deadlines || []).length === 0, (kd.deadlines || []).length);
check('كريم مش قادر يقفل ميعاد منى', post(api, { action: 'staffAdd', site: SITE, token: kl.token, op: 'deadlineDone', id: dlTomorrow.id }).ok === false, 'perm');
let mr = post(api, { action: 'staffAdd', site: SITE, token: monaTok, op: 'deadlineDone', id: dlTomorrow.id });
check('منى بتقفل ميعادها', mr.ok === true && mr.deadline.done === true, mr);
md = post(api, { action: 'staffData', site: SITE, token: monaTok });
check('القفل ظاهر عندها', md.deadlines.filter(d => d.id === dlTomorrow.id)[0].done === true, 'not done');
// النشاط بيتسجل عند صاحب المكتب
l = post(api, { action: 'admin', site: SITE, code: CODE, op: 'list' });
check('قفل الميعاد مسجل في نشاط الفريق', (l.staffActivity || []).some(a => a.staffId === mona.id && /ميعاد/.test(a.text)), l.staffActivity.slice(0, 3));

// 6) التذكير: مواعيد الغد بس، والمقفول مش بيتذكر
l = post(api, { action: 'admin', site: SITE, code: CODE, op: 'saveDeadline', caseId, title: 'تقديم مذكرة استئناف', kind: 'استئناف', date: today(1) });
l = post(api, { action: 'admin', site: SITE, code: CODE, op: 'reminderSave', email: 'office@example.com', enabled: true });
sent.length = 0;
let r = post(api, { action: 'admin', site: SITE, code: CODE, op: 'reminderNow' });
check('الإيميل اتبعت', r.send && r.send.ok === true, r.send);
const mail = sent[0] || {};
check('الإيميل فيه مواعيد الغد', /مواعيد قانونية غدًا/.test(mail.body) && mail.body.indexOf('تقديم مذكرة استئناف') >= 0, mail.body);
check('الإيميل فيه تاريخ بكرة', mail.body.indexOf(today(1)) >= 0, 'date');
check('ميعاد النهاردة مش في الإيميل', mail.body.indexOf(today(0)) < 0 && mail.body.indexOf('استئناف على الحكم') < 0, mail.body);
check('الميعاد المقفول مش في الإيميل', mail.body.indexOf('تسليم مذكرة') < 0, 'done leaked');
check('الميعاد البعيد مش في الإيميل', mail.body.indexOf('تجديد رخصة المكتب') < 0, 'far leaked');
check('الإيميل لسه بيقول مفيش رسالة للعميل', mail.body.indexOf('لم تُرسل أي رسالة إلى أي عميل') >= 0, 'note');
check('html فيه جدول المواعيد', /مواعيد قانونية غدًا/.test(mail.htmlBody) && mail.htmlBody.indexOf('تقديم مذكرة استئناف') >= 0, 'html');
check('عدد المُرسل بيعد مواعيد الغد', r.send.deadlines === 1 && r.send.hearings === 0, r.send);

// 7) حدث تنبيه للميعاد لما التنبيهات مش إيميل
post(api, { action: 'admin', site: SITE, code: CODE, op: 'reminderSave', email: 'office@example.com', enabled: false });
post(api, { action: 'admin', site: SITE, code: CODE, op: 'notifySave', channel: 'telegram', telegramToken: 'tok', telegramChat: '1' });
l = post(api, { action: 'admin', site: SITE, code: CODE, op: 'list' });
check('حدث الميعاد اتسجل مرة واحدة', l.events.filter(e => String(e.type).indexOf('deadline') === 0).length <= 1, l.events.filter(e => String(e.type).indexOf('deadline') === 0));

// 8) البوابة مابتشوفش مواعيد ولا فلوس
l = post(api, { action: 'admin', site: SITE, code: CODE, op: 'setClientPassword', phone: '01011112222', name: 'أحمد سالم', password: 'Ahmed-2026' });
const cl = post(api, { action: 'clientLogin', site: SITE, phone: '01011112222', password: 'Ahmed-2026' });
const cd = post(api, { action: 'clientData', site: SITE, token: cl.token });
check('بوابة الموكل مابتجيبش مواعيد قانونية', !('deadlines' in cd), Object.keys(cd));
check('بوابة الموكل مابتجيبش فلوس', JSON.stringify(cd).indexOf('payments') < 0 && JSON.stringify(cd).indexOf('balance') < 0, 'money');

// 9) حذف القضية بيشيل مواعيدها
post(api, { action: 'admin', site: SITE, code: CODE, op: 'deleteCase', id: caseId });
l = post(api, { action: 'admin', site: SITE, code: CODE, op: 'list' });
check('مواعيد القضية المحذوفة بتتشال', l.deadlines.length === 1 && l.deadlines[0].title === 'تجديد رخصة المكتب', l.deadlines.map(d => d.title));
// 10) حذف ميعاد
l = post(api, { action: 'admin', site: SITE, code: CODE, op: 'deleteDeadline', id: l.deadlines[0].id });
check('حذف الميعاد بيشتغل', (l.deadlines || []).length === 0, l.deadlines);

console.log(fails ? `\n${fails} FAILURES` : '\nALL PASS');
process.exit(fails ? 1 : 0);
