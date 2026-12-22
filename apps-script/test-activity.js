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
let fails = 0;
const check = (l, c, e) => { console.log((c ? 'ok   ' : 'FAIL ') + l + (c ? '' : ' :: ' + JSON.stringify(e))); if (!c) fails++; };
global.MailApp = { sendEmail() {}, getRemainingDailyQuota() { return 100; } };
global.ScriptApp = { getProjectTriggers: function () { return []; }, newTrigger: function () { return { timeBased: function () { return { atHour: function () { return { everyDays: function () { return { create: function () {} }; } }; } }; } }; }, deleteTrigger: function () {} };
let api = load();
function p1(b) { return post(api, b); }

const setup = p1({ action: 'ownerSetup', site: SITE, login: 'office', password: 'Owner-2026-pass' });
const OT = setup.token;
const mk = p1({ action: 'admin', site: SITE, token: OT, op: 'staffSave', name: 'منى', phone: '01055556666', role: 'lawyer' });
const monaId = mk.staff.filter(x => x.phone === '01055556666')[0].id;
p1({ action: 'admin', site: SITE, token: OT, op: 'staffPassword', id: monaId, password: 'Mona-2026' });
const stok = p1({ action: 'staffLogin', site: SITE, phone: '01055556666', password: 'Mona-2026' }).token;

const c = p1({ action: 'admin', site: SITE, token: OT, op: 'saveCase', phone: '01011112222', name: 'أحمد سالم', title: 'نزاع إيجار', court: 'جنوب القاهرة' });
const caseId = c.cases[0].id;
p1({ action: 'admin', site: SITE, token: OT, op: 'assign', kind: 'case', id: caseId, staffId: monaId });
p1({ action: 'create', site: SITE, data: { name: 'أحمد سالم', phone: '01011112222', type: 'عقارية', details: 'طلب' } });
const reqNum = p1({ action: 'admin', site: SITE, token: OT, op: 'list' }).requests[0].number;
p1({ action: 'admin', site: SITE, token: OT, op: 'assign', kind: 'request', number: reqNum, staffId: monaId });

let before = p1({ action: 'admin', site: SITE, token: OT, op: 'list' }).staffActivity;
const beforeCount = (before || []).length;

p1({ action: 'staffAdd', site: SITE, token: stok, op: 'note', caseId, text: 'راجعت المستندات' });
p1({ action: 'staffAdd', site: SITE, token: stok, op: 'hearing', caseId, date: '2027-01-12', time: '11:00', type: 'مرافعة' });
p1({ action: 'staffAdd', site: SITE, token: stok, op: 'status', number: reqNum, status: 'قيد المراجعة' });

const act = p1({ action: 'admin', site: SITE, token: OT, op: 'list' }).staffActivity;
check('three staff actions recorded', act.length === beforeCount + 3, [beforeCount, act.length]);
check('newest first', act[0].at >= act[1].at && act[1].at >= act[2].at, act.map(a => a.at));
check('entries name the person', act.every(a => a.staffName === 'منى'), act.map(a => a.staffName));
check('a note entry says what happened', act.some(a => a.type === 'note' && a.text.indexOf('راجعت المستندات') >= 0), act.map(a => a.text));
check('a hearing entry carries the date', act.some(a => a.type === 'hearing' && a.text.indexOf('2027-01-12') >= 0), act.map(a => a.text));
check('a status entry names the new status', act.some(a => a.type === 'status' && a.text.indexOf('قيد المراجعة') >= 0), act.map(a => a.text));
check('every entry has a time', act.every(a => /\d{4}-\d{2}-\d{2} \d{2}:\d{2}/.test(a.at)), act.map(a => a.at));
check('a refused action is not recorded', (function () {
  const n = act.length;
  p1({ action: 'staffAdd', site: SITE, token: stok, op: 'note', caseId: 'C-nope', text: 'x' });
  return p1({ action: 'admin', site: SITE, token: OT, op: 'list' }).staffActivity.length === n;
})(), 'refused logged');
check('owner actions are not logged as staff activity', act.every(a => a.staffId === monaId), act.map(a => a.staffId));

console.log(fails ? `\n${fails} FAILURES` : '\nALL PASS');
process.exit(fails ? 1 : 0);
