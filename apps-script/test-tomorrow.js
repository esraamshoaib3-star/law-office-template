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
let fails2 = 0;
const check = (label, cond, extra) => { console.log((cond ? 'ok   ' : 'FAIL ') + label + (cond ? '' : ' :: ' + JSON.stringify(extra))); if (!cond) fails2++; };

// stub mail
const sent = [];
global.MailApp = { sendEmail(o) { sent.push(o); }, getRemainingDailyQuota() { return 100; } };
global.ScriptApp = {
  _triggers: [],
  deleteTrigger(t) { this._triggers = this._triggers.filter(x => x !== t); },
  getProjectTriggers() { return this._triggers; },
  deleteTrigger(t) { this._t = this._t.filter(x => x !== t); },
  newTrigger(fn) { const self = this; return { timeBased() { return { atHour() { return { everyDays() { return { create() { self._triggers.push({ getHandlerFunction: () => fn }); } }; } }; } }; } }; }
};
let api = load();

function today(offset) { const d = new Date(); d.setDate(d.getDate() + offset); const p = n => String(n).padStart(2, '0'); return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}`; }

// قضية فيها: جلسة النهاردة، جلسة بكرة، ميعاد استئناف بكرة، ميعاد طعن بعد 5 أيام، ميعاد استئناف النهاردة
let l = post(api, { action: 'admin', site: SITE, code: CODE, op: 'saveCase', phone: '01011112222', name: 'أحمد سالم', title: 'نزاع إيجار شقة المعادي', court: 'محكمة جنوب القاهرة', caseNo: '1234/2026' });
const caseId = l.cases[0].id;
post(api, { action: 'admin', site: SITE, code: CODE, op: 'saveHearing', caseId, date: today(0), time: '09:00', type: 'مرافعة', note: 'جلسة اليوم' });
post(api, { action: 'admin', site: SITE, code: CODE, op: 'saveHearing', caseId, date: today(1), time: '10:30', type: 'مرافعة', note: 'مرافعة ختامية' });
post(api, { action: 'admin', site: SITE, code: CODE, op: 'saveDeadline', caseId, title: 'استئناف على الحكم', kind: 'استئناف', date: today(1), time: '10:00' });
post(api, { action: 'admin', site: SITE, code: CODE, op: 'saveDeadline', caseId, title: 'طعن بالنقض', kind: 'طعن', date: today(5) });
post(api, { action: 'admin', site: SITE, code: CODE, op: 'saveDeadline', caseId, title: 'تقديم أصل المستندات', kind: 'تسليم مستندات', date: today(1) });
post(api, { action: 'admin', site: SITE, code: CODE, op: 'saveDeadline', caseId, title: 'استئناف على قرار', kind: 'استئناف', date: today(0) });

// تنبيهات على تيليجرام (من غير ملخص إيميل) عشان نشوف الأحداث
post(api, { action: 'admin', site: SITE, code: CODE, op: 'notifySave', channel: 'telegram', telegramToken: 'tok', telegramChat: '7' });
const run = JSON.parse(api.doGet({ triggerUid: 'x' }).text);
let st = post(api, { action: 'admin', site: SITE, code: CODE, op: 'list' });
const ev = st.events || [];
const ofType = t => ev.filter(e => e.type === t);

check('جلسة بكرة: تنبيه واحد', ofType('hearing.tomorrow').length === 1, ofType('hearing.tomorrow').map(e => e.title));
check('جلسة النهاردة: مفيش تنبيه', ofType('hearing.today').length === 0, ofType('hearing.today').length);
check('مواعيد بكرة: تنبيهين (استئناف + تسليم مستندات)', ofType('deadline.tomorrow').length === 2, ofType('deadline.tomorrow').map(e => e.title));
check('ميعاد بعد 5 أيام: مفيش تنبيه', ev.filter(e => /deadline/.test(e.type) && e.title.indexOf('طعن بالنقض') >= 0).length === 0, 'far');
const finals = ofType('deadline.final');
check('الاستئناف اللي النهاردة: تنبيه أخير واحد', finals.length === 1 && finals[0].title.indexOf('استئناف على قرار') >= 0, finals.map(e => e.title));
check('نص التنبيهين مختلف', finals.length === 1 && ofType('deadline.tomorrow').length === 2 &&
  finals[0].title !== ofType('deadline.tomorrow')[0].title, [finals[0] && finals[0].title, ofType('deadline.tomorrow')[0] && ofType('deadline.tomorrow')[0].title]);
check('التنبيه الأخير بيقول إن الميعاد النهاردة', finals.length === 1 && /اليوم/.test(finals[0].title) && !/غدًا/.test(finals[0].title), finals[0]);
check('تنبيه الغد بيقول غدًا', ofType('deadline.tomorrow').every(e => /غدًا/.test(e.title)), ofType('deadline.tomorrow').map(e => e.title));

// ملخص الإيميل: جلسات ومواعيد الغد بس
post(api, { action: 'admin', site: SITE, code: CODE, op: 'reminderSave', email: 'office@example.com', enabled: true });
sent.length = 0;
let r = post(api, { action: 'admin', site: SITE, code: CODE, op: 'reminderNow' });
const mail = sent[sent.length - 1] || {};
check('الإيميل اتبعت', r.send && r.send.sent === true, r.send);
check('الإيميل فيه جلسة بكرة', mail.body.indexOf('مرافعة ختامية') >= 0 || mail.body.indexOf(today(1)) >= 0, mail.body);
check('الإيميل فيه مواعيد بكرة', mail.body.indexOf('استئناف على الحكم') >= 0 && mail.body.indexOf('تقديم أصل المستندات') >= 0, mail.body);
check('الإيميل مش فيه جلسة النهاردة', mail.body.indexOf('جلسة اليوم') < 0 && mail.body.indexOf(today(0)) < 0, mail.body);
check('الإيميل مش فيه ميعاد النهاردة', mail.body.indexOf('استئناف على قرار') < 0, mail.body);
check('الإيميل مش فيه ميعاد بعد 5 أيام', mail.body.indexOf('طعن بالنقض') < 0 && mail.body.indexOf(today(5)) < 0, mail.body);
check('العنوان بيقول الغد', /جلسات الغد/.test(mail.subject) && mail.subject.indexOf(today(1)) >= 0, mail.subject);
check('عدد المُرسل: جلسة واحدة + ميعادين', r.send.hearings === 1 && r.send.deadlines === 2, r.send);

fs.writeFileSync('/tmp/digest-preview.html', mail.htmlBody || '');
console.log('SUBJECT: ' + mail.subject);
console.log('--- TEXT BODY ---');
console.log(mail.body);
console.log(fails2 ? `\n${fails2} FAILURES` : 'ALL PASS');
process.exit(fails2 ? 1 : 0);
