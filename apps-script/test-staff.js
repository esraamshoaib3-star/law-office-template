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

let fails = 0;
const check = (label, cond, extra) => { console.log((cond ? 'ok   ' : 'FAIL ') + label + (cond ? '' : ' :: ' + JSON.stringify(extra))); if (!cond) fails++; };

const SITE = 'esraamshoaib3-star.github.io-law-office-template';
const CODE = 'OFFICE-2026';
let api = load();

// طلبين من عميلين
post(api, { action: 'create', site: SITE, data: { name: 'أحمد سالم', phone: '01011112222', type: 'عقارية أو إيجار', details: 'نزاع إيجار' } });
post(api, { action: 'create', site: SITE, data: { name: 'هدى فتحي', phone: '01033334444', type: 'أسرة أو ميراث', details: 'نفقة' } });
let list = post(api, { action: 'admin', site: SITE, code: CODE, op: 'list' });
const reqA = list.requests.filter(r => r.phone === '01011112222')[0].number;
const reqB = list.requests.filter(r => r.phone === '01033334444')[0].number;

// قضية وجلسة للموكل الأول، وحساب مالي عليه
const savedCase = post(api, { action: 'admin', site: SITE, code: CODE, op: 'saveCase', phone: '01011112222', name: 'أحمد سالم', title: 'نزاع إيجار شقة المعادي', court: 'محكمة جنوب القاهرة', caseNo: '1234/2026' });
const caseId = savedCase.cases[0].id;
post(api, { action: 'admin', site: SITE, code: CODE, op: 'saveHearing', caseId: caseId, date: '2026-12-29', time: '10:30', type: 'مرافعة' });
post(api, { action: 'admin', site: SITE, code: CODE, op: 'setFee', phone: '01011112222', feeEgp: '1250.75' });
post(api, { action: 'admin', site: SITE, code: CODE, op: 'addPayment', phone: '01011112222', amountEgp: '500.25', date: '2026-12-10', method: 'كاش' });

// --- فريق المكتب ---
let r = post(api, { action: 'admin', site: SITE, code: 'wrong', op: 'staffSave', name: 'منى', phone: '01055556666', role: 'lawyer' });
check('staff save needs the owner code', r.ok === false, r);
r = post(api, { action: 'admin', site: SITE, code: CODE, op: 'staffSave', name: 'منى عبد الله', phone: '01055556666', role: 'lawyer' });
check('owner adds a lawyer', r.ok && r.staff.filter(x => x.phone === '01055556666')[0].name === 'منى عبد الله', r.staff || r);
const mona = r.staff.filter(x => x.phone === '01055556666')[0].id;
r = post(api, { action: 'admin', site: SITE, code: CODE, op: 'staffSave', name: 'كريم', phone: '01077778888', role: 'assistant' });
const karim = r.staff.filter(x => x.phone === '01077778888')[0].id;
check('owner adds an assistant', r.ok && r.staff.filter(x => x.phone === '01077778888')[0].role === 'assistant', r.staff);
check('two staff got different ids', mona !== karim, [mona, karim]);
r = post(api, { action: 'admin', site: SITE, code: CODE, op: 'staffSave', name: 'مكرر', phone: '01055556666', role: 'assistant' });
check('duplicate phone refused', r.ok === false, r);
r = post(api, { action: 'admin', site: SITE, code: CODE, op: 'staffSave', name: 'بدون رقم', phone: '', role: 'assistant' });
check('staff without phone refused', r.ok === false, r);

// كلمة السر
r = post(api, { action: 'admin', site: SITE, code: CODE, op: 'staffPassword', id: mona, password: '123' });
check('short staff password refused', r.ok === false, r);
r = post(api, { action: 'admin', site: SITE, code: CODE, op: 'staffPassword', id: mona, password: 'Mona-2026' });
check('owner sets staff password', r.ok === true, r);
r = post(api, { action: 'admin', site: SITE, code: CODE, op: 'staffPassword', id: karim, password: 'Karim-2026' });
check('second staff password', r.ok === true, r);
list = post(api, { action: 'admin', site: SITE, code: CODE, op: 'list' });
const monaRow = list.staff.filter(s => s.id === mona)[0];
check('staff list never carries the hash or salt', !('hash' in monaRow) && !('salt' in monaRow), Object.keys(monaRow));
check('staff list shows a password is set', monaRow.hasPassword === true, monaRow);

// دخول الفريق
r = post(api, { action: 'staffLogin', site: SITE, phone: '01055556666', password: 'wrong' });
const wrongMsg1 = r.error;
r = post(api, { action: 'staffLogin', site: SITE, phone: '01099990000', password: 'wrong' });
check('staff wrong password and unknown phone give one message', wrongMsg1 === r.error && r.ok === false, [wrongMsg1, r]);
r = post(api, { action: 'staffLogin', site: SITE, phone: '01055556666', password: 'Mona-2026' });
check('staff logs in', r.ok && r.token && r.role === 'lawyer', r);
const monaToken = r.token;
r = post(api, { action: 'staffLogin', site: SITE, phone: '01077778888', password: 'Karim-2026' });
const karimToken = r.token;
check('second staff logs in', r.ok === true, r);

// --- الإسناد (المالك) ---
r = post(api, { action: 'admin', site: SITE, code: CODE, op: 'assign', kind: 'case', id: caseId, staffId: mona });
check('owner assigns a case to the lawyer', r.ok && r.cases.filter(c => c.id === caseId)[0].assignedTo === mona, r.cases);
r = post(api, { action: 'admin', site: SITE, code: CODE, op: 'assign', kind: 'request', number: reqA, staffId: mona });
check('owner assigns a request', r.ok && r.reqAssign[reqA.toUpperCase()] === mona, r.reqAssign);
r = post(api, { action: 'admin', site: SITE, code: CODE, op: 'assign', kind: 'case', id: caseId, staffId: 'S-nope' });
check('assign to an unknown person refused', r.ok === false, r);

// --- اللي المساعد بيشوفه ---
let d = post(api, { action: 'staffData', site: SITE, token: karimToken });
const rawK = JSON.stringify(d);
check('assistant sees no assigned case', (d.cases || []).length === 0, d.cases);
check('assistant sees no requests', (d.requests || []).length === 0, d.requests);
check('assistant response has no money keys', ['fee','paid','balance','payments','account','totals','amount'].every(k => rawK.indexOf('"'+k+'"') < 0), Object.keys(d));
check('assistant response has no money words', !/ج\.م|رسوم|مدفوع|متبقي/.test(rawK), rawK.slice(0,150));
check('assistant response has no staff list to assign', (d.team || []).length === 0, d.team);

d = post(api, { action: 'staffData', site: SITE, token: monaToken });
const rawM = JSON.stringify(d);
check('lawyer sees the assigned case', (d.cases || []).length === 1 && d.cases[0].id === caseId, d.cases);
check('lawyer sees its hearing', (d.cases[0].hearings || []).length === 1, d.cases[0].hearings);
check('lawyer sees the assigned request', (d.requests || []).length === 1 && d.requests[0].number === reqA, d.requests);
check('lawyer sees nothing about the other request', rawM.indexOf(reqB) < 0, reqB);
check('lawyer response has no money keys', ['fee','paid','balance','payments','account','totals','amount','piastres'].every(k => rawM.indexOf('"'+k+'"') < 0), Object.keys(d));
check('lawyer response has no money words', !/ج\.م|رسوم|مدفوع|متبقي|1250/.test(rawM), rawM.slice(0,200));
check('lawyer response has no client portal hash', rawM.indexOf('hash') < 0, 'hash');
check('lawyer cannot see another staff member', rawM.indexOf('كريم') < 0 && rawM.indexOf(karim) < 0, 'karim leak');
check('lawyer has no team list because canAssign is off', (d.team || []).length === 0, d.team);

// --- إضافة عمل على القضية المسندة ---
r = post(api, { action: 'staffAdd', site: SITE, token: karimToken, op: 'note', caseId: caseId, text: 'محاولة' });
check('staff cannot add a note to a case that is not theirs', r.ok === false, r);
r = post(api, { action: 'staffAdd', site: SITE, token: monaToken, op: 'note', caseId: caseId, text: 'تم تجهيز المذكرة' });
check('staff adds a note to their own case', r.ok && r.note && r.note.text === 'تم تجهيز المذكرة' && r.note.by === 'منى عبد الله', r);
d = post(api, { action: 'staffData', site: SITE, token: monaToken });
check('the note comes back on the case', (d.cases[0].log || []).length === 1, d.cases[0].log);
r = post(api, { action: 'staffAdd', site: SITE, token: monaToken, op: 'hearing', caseId: caseId, date: '2027-01-12', time: '11:00', type: 'مرافعة' });
check('staff adds a hearing to their own case', r.ok && r.hearing && r.hearing.date === '2027-01-12' && r.hearing.assignedTo === mona, r);
r = post(api, { action: 'staffAdd', site: SITE, token: monaToken, op: 'status', number: reqB, status: 'مكتمل' });
check('staff cannot change a request that is not theirs', r.ok === false, r);
r = post(api, { action: 'staffAdd', site: SITE, token: monaToken, op: 'status', number: reqA, status: 'قيد المراجعة' });
check('staff updates the status of their own request', r.ok === true, r);
list = post(api, { action: 'admin', site: SITE, code: CODE, op: 'list' });
check('owner sees the staff status change', list.requests.filter(x => x.number === reqA)[0].status === 'قيد المراجعة', list.requests);
check('owner still sees the whole ledger', list.accounts.length === 1 && list.totals.fee === 125075 && list.totals.paid === 50025, list.totals);

// --- الإسناد من غير إذن المالك ---
r = post(api, { action: 'staffAdd', site: SITE, token: monaToken, op: 'assign', kind: 'case', id: caseId, staffId: karim });
check('staff cannot reassign without permission', r.ok === false, r);
post(api, { action: 'admin', site: SITE, code: CODE, op: 'staffSave', id: mona, name: 'منى عبد الله', phone: '01055556666', role: 'lawyer', canAssign: true });
d = post(api, { action: 'staffData', site: SITE, token: monaToken });
check('permitted staff gets a team list to assign to', (d.team || []).length === 1 && d.team[0].id === karim, d.team);
r = post(api, { action: 'staffAdd', site: SITE, token: monaToken, op: 'assign', kind: 'case', id: caseId, staffId: karim });
check('permitted staff can hand their own case on', r.ok === true, r);
d = post(api, { action: 'staffData', site: SITE, token: monaToken });
check('after handing it on, it leaves their list', (d.cases || []).length === 0, d.cases);
d = post(api, { action: 'staffData', site: SITE, token: karimToken });
check('and it appears for the new owner', (d.cases || []).length === 1 && d.cases[0].id === caseId, d.cases);
check('the new owner still gets no money', JSON.stringify(d).indexOf('"balance"') < 0, Object.keys(d));

// --- التعطيل ---
post(api, { action: 'admin', site: SITE, code: CODE, op: 'staffSave', id: karim, name: 'كريم', phone: '01077778888', role: 'assistant', active: false });
d = post(api, { action: 'staffData', site: SITE, token: karimToken });
check('a deactivated staff session stops working', d.ok === false, d);
r = post(api, { action: 'staffLogin', site: SITE, phone: '01077778888', password: 'Karim-2026' });
check('a deactivated staff cannot log in', r.ok === false, r);

// --- الفصل بين النسخ ---
r = post(api, { action: 'staffLogin', site: 'other-office', phone: '01055556666', password: 'Mona-2026' });
check('staff accounts are per copy', r.ok === false, r);
r = post(api, { action: 'staffData', site: SITE, token: 'made-up-token' });
check('a fake token gets nothing', r.ok === false, r);

console.log(fails ? `\n${fails} FAILURES` : '\nALL PASS');
process.exit(fails ? 1 : 0);
