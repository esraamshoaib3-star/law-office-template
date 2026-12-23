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

// ثلاث جلسات: النهاردة، بكرة، وبعد 3 أيام
post(api, { action: 'create', site: SITE, data: { name: 'أحمد سالم', phone: '01011112222', type: 'عقارية', details: 'نزاع إيجار' } });
let l = post(api, { action: 'admin', site: SITE, code: CODE, op: 'saveCase', phone: '01011112222', name: 'أحمد سالم', title: 'نزاع إيجار', court: 'محكمة جنوب القاهرة', caseNo: '1234/2026' });
const caseId = l.cases[0].id;
post(api, { action: 'admin', site: SITE, code: CODE, op: 'saveHearing', caseId, date: today(0), time: '09:00', type: 'مرافعة', note: 'جلسة اليوم' });
post(api, { action: 'admin', site: SITE, code: CODE, op: 'saveHearing', caseId, date: today(1), time: '12:00', type: 'استئناف', note: 'جلسة بكرة' });
post(api, { action: 'admin', site: SITE, code: CODE, op: 'saveHearing', caseId, date: today(3), time: '10:00', type: 'مرافعة', note: 'بعد ثلاث أيام' });

post(api, { action: 'admin', site: SITE, code: CODE, op: 'reminderSave', email: 'office@example.com', enabled: true });
let r = post(api, { action: 'admin', site: SITE, code: CODE, op: 'reminderNow' });
check('digest sent', r.send && r.send.sent === true, r.send);
const mail = sent[sent.length - 1] || {};
check('only one hearing in the digest', r.send && r.send.hearings === 1, r.send);
check('the digest is about tomorrow', mail.body.indexOf(today(1)) >= 0, mail.body);
check('today\'s hearing is not in it', mail.body.indexOf(today(0)) < 0, mail.body);
check('the hearing three days out is not in it', mail.body.indexOf(today(3)) < 0, mail.body);
check('the subject says tomorrow', /جلسات الغد \(/.test(mail.subject) && mail.subject.indexOf(today(1)) >= 0, mail.subject);
check('the note of the tomorrow hearing is the one carried', r.send.hearings === 1 && mail.body.indexOf('أحمد سالم') >= 0, 'client');

// لو مفيش جلسة بكرة: مفيش إيميل
post(api, { action: 'admin', site: SITE, code: CODE, op: 'deleteHearing', id: (post(api, { action: 'admin', site: SITE, code: CODE, op: 'list' }).hearings.filter(h => h.date === today(1))[0] || {}).id });
const before = sent.length;
const run = JSON.parse(api.doGet({ triggerUid: 'x' }).text);
check('no tomorrow hearings, the daily run sends no email', run.ran === 1 && sent.length === before, { run: run, sent: sent.length });

console.log(fails2 ? `\n${fails2} FAILURES` : 'ALL PASS');
process.exit(fails2 ? 1 : 0);
