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
let fails3 = 0;
const check = (label, cond, extra) => { console.log((cond ? 'ok   ' : 'FAIL ') + label + (cond ? '' : ' :: ' + JSON.stringify(extra))); if (!cond) fails3++; };
const mails = [];
global.MailApp = { sendEmail(o) { mails.push(o); }, getRemainingDailyQuota() { return 100; } };
const tg = [];
global.UrlFetchApp = { fetch(url, opts) { tg.push({ url, payload: JSON.parse(opts.payload) }); return { getResponseCode: () => 200 }; } };
global.ScriptApp = {
  _t: [],
  deleteTrigger(t) { this._t = this._t.filter(x => x !== t); },
  getProjectTriggers() { return this._t; },
  deleteTrigger(t) { this._t = this._t.filter(x => x !== t); },
  newTrigger(fn) { const self = this; return { timeBased() { return { atHour() { return { everyDays() { return { create() { self._t.push({ getHandlerFunction: () => fn }); } }; } }; } }; } }; }
};
let api = load();
function today(offset) { const d = new Date(); d.setDate(d.getDate() + offset); const p = n => String(n).padStart(2, '0'); return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}`; }

// channel is unset by default
let st = post(api, { action: 'admin', site: SITE, code: CODE, op: 'list' });
check('no notification channel is set', st.notify && st.notify.channel === '', st.notify);
check('no events yet', (st.events || []).length === 0, st.events);

// a new request fires exactly one event
post(api, { action: 'create', site: SITE, data: { name: 'أحمد سالم', phone: '01011112222', type: 'عقارية', details: 'نزاع إيجار' } });
st = post(api, { action: 'admin', site: SITE, code: CODE, op: 'list' });
check('a new request records one event', st.events.filter(e => e.type === 'request.created').length === 1, st.events);
check('the event is not marked delivered without a channel', st.events[0].delivered === false && st.events[0].channel === '', st.events[0]);
check('nothing was sent anywhere', mails.length === 0 && tg.length === 0, [mails.length, tg.length]);

// the same request again (same number) does not duplicate the event
const req = st.requests[0].number;
const dup = post(api, { action: 'create', site: SITE, data: { name: 'أحمد سالم', phone: '01011112222', type: 'عقارية', details: 'تاني' } });
st = post(api, { action: 'admin', site: SITE, code: CODE, op: 'list' });
check('a second request makes its own event, not a repeat', st.events.filter(e => e.type === 'request.created').length === 2, st.events.length);

// new client event fires once per phone
post(api, { action: 'admin', site: SITE, code: CODE, op: 'setClientPassword', phone: '01011112222', password: 'Ahmed-2026', name: 'أحمد سالم' });
post(api, { action: 'admin', site: SITE, code: CODE, op: 'setClientPassword', phone: '01011112222', password: 'Ahmed-2027', name: 'أحمد سالم' });
st = post(api, { action: 'admin', site: SITE, code: CODE, op: 'list' });
check('a new client fires once, a password change does not fire again', st.events.filter(e => e.type === 'client.created' && e.id.indexOf('01011112222') >= 0).length === 1, st.events.filter(e => e.type === 'client.created'));

// hearings today and tomorrow, fired by the daily run
const c = post(api, { action: 'admin', site: SITE, code: CODE, op: 'saveCase', phone: '01011112222', name: 'أحمد سالم', title: 'نزاع إيجار', court: 'محكمة جنوب القاهرة', caseNo: '1234/2026' });
const caseId = c.cases[0].id;
post(api, { action: 'admin', site: SITE, code: CODE, op: 'saveHearing', caseId, date: today(0), time: '10:30', type: 'مرافعة' });
post(api, { action: 'admin', site: SITE, code: CODE, op: 'saveHearing', caseId, date: today(1), time: '12:00', type: 'استئناف' });
post(api, { action: 'admin', site: SITE, code: CODE, op: 'saveHearing', caseId, date: today(9), time: '09:00', type: 'مرافعة' });
// the daily run only knows about sites in the registry
post(api, { action: 'admin', site: SITE, code: CODE, op: 'notifySave', channel: 'telegram', telegramToken: 'tok', telegramChat: '42' });
const run = JSON.parse(api.doGet({ triggerUid: 'x' }).text);
st = post(api, { action: 'admin', site: SITE, code: CODE, op: 'list' });
const hToday = st.events.filter(e => e.type === 'hearing.today');
const hTomorrow = st.events.filter(e => e.type === 'hearing.tomorrow');
check('a hearing today fires nothing (the reminder is the day before)', hToday.length === 0, hToday);
check('tomorrow hearing fires one event', hTomorrow.length === 1, hTomorrow);
check('a hearing nine days out fires nothing', st.events.filter(e => /hearing\./.test(e.type) && e.id.indexOf(today(9)) >= 0).length === 0, st.events);
check('telegram delivery was attempted once (tomorrow only)', tg.length === 1, tg.length);
check('telegram got the hearing text', tg[0].payload.text.indexOf('محكمة جنوب القاهرة') >= 0, tg[0].payload.text);
check('delivered events are marked delivered', st.events.filter(e => e.delivered).length >= 1, st.events.filter(e => e.delivered).length);

// running the daily job again does not repeat any event
const before = st.events.length;
const run2 = JSON.parse(api.doGet({ triggerUid: 'x' }).text);
st = post(api, { action: 'admin', site: SITE, code: CODE, op: 'list' });
check('a second daily run adds no events', st.events.length === before, [before, st.events.length]);
check('and sends nothing twice', tg.length === 1, tg.length);

// switching to email uses the adapter, not new code
post(api, { action: 'admin', site: SITE, code: CODE, op: 'notifySave', channel: 'email', email: 'office@example.com' });
const test = post(api, { action: 'admin', site: SITE, code: CODE, op: 'notifyTest' });
check('test delivery goes through the email adapter', test.delivery && test.delivery.delivered === true && test.delivery.via === 'email', test.delivery);
check('one email was sent', mails.length === 1 && mails[0].to === 'office@example.com', mails.length);

// whatsapp is refused as paid
post(api, { action: 'admin', site: SITE, code: CODE, op: 'notifySave', channel: 'whatsapp' });
const wa = post(api, { action: 'admin', site: SITE, code: CODE, op: 'notifyTest' });
check('whatsapp is refused, not faked', wa.delivery && wa.delivery.delivered === false && /مدفوعة/.test(wa.delivery.error), wa.delivery);

// digest on email covers hearings, so hearing events are not doubled there
const SITE2 = 'second-office';
const c2 = post(api, { action: 'admin', site: SITE2, code: CODE, op: 'saveCase', phone: '01022223333', name: 'عميل تاني', title: 'قضية تانية', court: 'محكمة الجيزة' });
post(api, { action: 'admin', site: SITE2, code: CODE, op: 'saveHearing', caseId: c2.cases[0].id, date: today(1), time: '09:00', type: 'مرافعة' });
post(api, { action: 'admin', site: SITE2, code: CODE, op: 'notifySave', channel: 'email', email: 'office2@example.com' });
post(api, { action: 'admin', site: SITE2, code: CODE, op: 'reminderSave', email: 'office2@example.com', enabled: true });
JSON.parse(api.doGet({ triggerUid: 'y' }).text);
const st2 = post(api, { action: 'admin', site: SITE2, code: CODE, op: 'list' });
check('with the digest on, hearing events are not duplicated', st2.events.filter(e => /hearing\./.test(e.type)).length === 0, st2.events);
check('the digest itself still went out for that copy', mails.some(m => m.to === 'office2@example.com'), mails.map(m => m.to));

console.log(fails3 ? `\n${fails3} FAILURES` : '\nALL PASS');
process.exit(fails3 ? 1 : 0);
