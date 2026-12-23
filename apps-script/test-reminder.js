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

post(api, { action: 'create', site: SITE, data: { name: 'أحمد سالم', phone: '01011112222', type: 'عقارية', details: 'نزاع إيجار' } });
let l = post(api, { action: 'admin', site: SITE, code: CODE, op: 'saveCase', phone: '01011112222', name: 'أحمد سالم', title: 'نزاع إيجار', court: 'محكمة جنوب القاهرة', caseNo: '1234/2026' });
const caseId = l.cases[0].id;
post(api, { action: 'admin', site: SITE, code: CODE, op: 'saveHearing', caseId, date: today(0), time: '10:30', type: 'مرافعة', note: 'تحضير المذكرات' });
post(api, { action: 'admin', site: SITE, code: CODE, op: 'saveHearing', caseId, date: today(1), time: '12:00', type: 'استئناف' });
post(api, { action: 'admin', site: SITE, code: CODE, op: 'saveHearing', caseId, date: today(5), time: '09:00', type: 'مرافعة' });

// off by default
let st = post(api, { action: 'admin', site: SITE, code: CODE, op: 'list' });
check('reminders are off by default', st.reminder && st.reminder.enabled === false && st.reminder.email === '', st.reminder);
check('no trigger exists yet', st.reminderTrigger === false, st.reminderTrigger);
check('digest not sent while off', sent.length === 0, sent.length);

// cannot enable without email
let r = post(api, { action: 'admin', site: SITE, code: CODE, op: 'reminderSave', enabled: true });
check('cannot enable without an email', r.ok === false, r);
r = post(api, { action: 'admin', site: SITE, code: CODE, op: 'reminderSave', email: 'not-an-email', enabled: true });
check('bad email refused', r.ok === false, r);

// enable
r = post(api, { action: 'admin', site: SITE, code: CODE, op: 'reminderSave', email: 'office@example.com', enabled: true });
check('owner enables reminders', r.ok && r.reminder.enabled === true && r.reminder.email === 'office@example.com', r.reminder);
check('the daily trigger was created', r.trigger && r.trigger.ok && r.trigger.created === true, r.trigger);
st = post(api, { action: 'admin', site: SITE, code: CODE, op: 'list' });
check('list shows the trigger', st.reminderTrigger === true, st.reminderTrigger);

// digest contents: today + tomorrow only
r = post(api, { action: 'admin', site: SITE, code: CODE, op: 'reminderNow' });
check('manual send reports success', r.send && r.send.ok && r.send.sent === true, r.send);
check('one email went out', sent.length === 1, sent.length);
const mail = sent[0];
check('email goes to the office address', mail.to === 'office@example.com', mail.to);
check('subject names tomorrow\'s digest', /جلسات الغد/.test(mail.subject), mail.subject);
check('body lists tomorrow only, not today and not five days out', mail.body.indexOf(today(1)) >= 0 && mail.body.indexOf(today(0)) < 0 && mail.body.indexOf(today(5)) < 0, mail.body);
check('body carries the case and court', mail.body.indexOf('نزاع إيجار') >= 0 && mail.body.indexOf('محكمة جنوب القاهرة') >= 0, mail.body);
check('body says no client message was sent', mail.body.indexOf('لم تُرسل أي رسالة إلى أي عميل') >= 0, 'missing note');
check('html body has a table', /<table/.test(mail.htmlBody) && mail.htmlBody.indexOf('1234/2026') >= 0, 'html');
check('lastSent is recorded', (post(api, { action: 'admin', site: SITE, code: CODE, op: 'list' }).reminder.lastSent || '').length > 0, 'lastSent');

// disabling stops it
r = post(api, { action: 'admin', site: SITE, code: CODE, op: 'reminderSave', email: 'office@example.com', enabled: false });
check('owner can switch it off', r.ok && r.reminder.enabled === false, r.reminder);
const before = sent.length;
const daily = post(api, { action: 'admin', site: SITE, code: CODE, op: 'list' });
// run the trigger body directly
const runRes = JSON.parse(api.doGet({ triggerUid: 'x', year: 2026 }).text);
check('the daily run sends nothing while switched off', runRes.ran === 0 && sent.length === before, runRes);

// on again, then the daily run sends
post(api, { action: 'admin', site: SITE, code: CODE, op: 'reminderSave', email: 'office@example.com', enabled: true });
const run2 = JSON.parse(api.doGet({ triggerUid: 'x', year: 2026 }).text);
check('the daily run sends one digest', run2.ran === 1 && run2.results[0].sent === true && run2.results[0].count === 1, run2);
check('the clock run did not create a second trigger', ScriptApp.getProjectTriggers().length === 1, ScriptApp.getProjectTriggers().length);

// mail permission missing -> clear message, nothing claimed as sent
const realSend = global.MailApp.sendEmail;
global.MailApp.sendEmail = () => { throw new Error('Authorization is required to perform that action.'); };
r = post(api, { action: 'admin', site: SITE, code: CODE, op: 'reminderNow' });
check('missing mail permission is reported, not swallowed', r.send && r.send.ok === false && r.send.needsPerm === true, r.send);
check('the error tells the owner what to do', /صلاحية/.test(r.send.error), r.send.error);
global.MailApp.sendEmail = realSend;

// other copy untouched
const other = post(api, { action: 'admin', site: 'other-office', code: CODE, op: 'list' });
check('reminders are per copy', other.reminder.enabled === false && other.reminder.email === '', other.reminder);

console.log(fails2 ? `\n${fails2} FAILURES` : '\nALL PASS');
process.exit(fails2 ? 1 : 0);
