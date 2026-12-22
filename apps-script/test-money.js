// Client accounts: integer piastres, immutable payments, derived balance.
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
  const out = []; let h1 = 0x811c9dc5, h2 = 0x1000193;
  for (let i = 0; i < str.length; i++) { h1 = (h1 ^ str.charCodeAt(i)) * 16777619 >>> 0; h2 = (h2 + str.charCodeAt(i) * (i + 7)) >>> 0; }
  for (let i = 0; i < 32; i++) out.push(((h1 >> (i % 24)) ^ (h2 >> (i % 16)) ^ (i * 37)) & 0xff);
  return out;
}
let seq = 0;
const Utilities = {
  DigestAlgorithm: { SHA_256: 'SHA_256' },
  computeHmacSha256Signature(value, key) {
    const crypto = require('crypto');
    const toBuf = (x) => Array.isArray(x) ? Buffer.from(x.map(b => (b + 256) % 256)) : Buffer.from(String(x), 'utf8');
    const sig = crypto.createHmac('sha256', toBuf(key)).update(toBuf(value)).digest();
    return Array.from(sig).map(b => (b > 127 ? b - 256 : b));
  },

  computeDigest(a, s) { return fakeDigest(String(s)); },
  getUuid() { seq++; return 'u' + seq; },
  formatDate(d, tz, fmt) {
    const p = n => String(n).padStart(2, '0');
    if (fmt === 'yyyy-MM-dd HH:mm') return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())} ${p(d.getHours())}:${p(d.getMinutes())}`;
    if (fmt === 'yyyy-MM-dd') return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}`;
    if (fmt === 'yyMMdd') return `${String(d.getFullYear()).slice(2)}${p(d.getMonth() + 1)}${p(d.getDate())}`;
    if (fmt === 'yyMMddHHmmss') return `${String(d.getFullYear()).slice(2)}${p(d.getMonth() + 1)}${p(d.getDate())}${p(d.getHours())}${p(d.getMinutes())}${p(d.getSeconds())}`;
    throw new Error('fmt');
  }
};
const ContentService = { MimeType: { JSON: 'json' }, createTextOutput(t) { return { text: t, setMimeType() { return this; } }; } };
global.SpreadsheetApp = { create() { throw new Error('no sheets'); }, openById() { throw new Error('no sheets'); } };
global.PropertiesService = PropertiesService;
global.LockService = LockService;
global.Utilities = Utilities;
global.ContentService = ContentService;

const src = fs.readFileSync(process.argv[2], 'utf8');
eval(src + '\n;global.__api = { doGet, doPost };');
const post = b => JSON.parse(global.__api.doPost({ postData: { contents: JSON.stringify(b) } }).text);

let fails = 0;
const check = (l, c, x) => { console.log((c ? 'ok   ' : 'FAIL ') + l + (c ? '' : ' :: ' + JSON.stringify(x))); if (!c) fails++; };
const SITE = 'office-demo';
const CODE = 'OFFICE-2026';
const A = '01011112222', B = '01033334444';

// clients exist via requests
post({ action: 'create', site: SITE, data: { name: 'أحمد سالم', phone: A, type: 'مدني', details: '' } });
post({ action: 'create', site: SITE, data: { name: 'هدى فتحي', phone: B, type: 'أسرة', details: '' } });

// fee: 1250.75 EGP
let r = post({ action: 'admin', site: SITE, code: CODE, op: 'setFee', phone: A, feeEgp: '1250.75' });
check('fee set', r.ok === true, r);
const accA = () => r.accounts.filter(a => a.phone === A)[0];
check('fee stored in piastres', accA().fee === 125075, accA());
check('balance starts at the fee', accA().balance === 125075 && accA().paid === 0, accA());

// payment 1: 500.25
r = post({ action: 'admin', site: SITE, code: CODE, op: 'addPayment', phone: A, amountEgp: '500.25', date: '2026-12-10', method: 'كاش', note: 'دفعة أولى' });
check('first payment recorded', r.ok === true && r.accounts.filter(a => a.phone === A)[0].paid === 50025, r.accounts);
const p1 = r.accounts.filter(a => a.phone === A)[0].payments[0];

// payment 2: 750.50
r = post({ action: 'admin', site: SITE, code: CODE, op: 'addPayment', phone: A, amountEgp: '750.50', date: '2026-12-20', method: 'فودافون كاش', note: 'باقي الرسوم' });
const afterTwo = r.accounts.filter(a => a.phone === A)[0];
check('two payments sum exactly', afterTwo.paid === 125075, afterTwo);
check('balance is zero after full payment', afterTwo.balance === 0, afterTwo);
check('two payment rows kept', afterTwo.payments.length === 2, afterTwo.payments);

// totals reconcile
const totals = r.totals;
check('office totals equal the accounts', totals.fee === 125075 && totals.paid === 125075 && totals.balance === 0, totals);

// second client: fee 300.10, payment 100.05
r = post({ action: 'admin', site: SITE, code: CODE, op: 'setFee', phone: B, feeEgp: '300.10' });
r = post({ action: 'admin', site: SITE, code: CODE, op: 'addPayment', phone: B, amountEgp: '100.05', date: '2026-12-21', method: 'تحويل بنكي' });
const accB = r.accounts.filter(a => a.phone === B)[0];
check('second client balance', accB.fee === 30010 && accB.paid === 10005 && accB.balance === 20005, accB);
check('totals across both clients', r.totals.fee === 155085 && r.totals.paid === 135080 && r.totals.balance === 20005, r.totals);
check('no floating point drift', (r.totals.fee - r.totals.paid) === r.totals.balance, r.totals);

// reversal is a new entry, history untouched
r = post({ action: 'admin', site: SITE, code: CODE, op: 'reversePayment', phone: A, paymentId: p1.id, note: 'شيك مرتجع' });
const revA = r.accounts.filter(a => a.phone === A)[0];
check('reversal recorded', r.ok === true && revA.paid === 75050, revA);
check('balance back up after reversal', revA.balance === 50025, revA);
check('original payment unchanged', revA.payments.filter(p => p.id === p1.id)[0].amount === 50025, revA.payments);
check('reversal is its own row', revA.payments.some(p => p.kind === 'reversal' && p.amount === -50025 && p.reverses === p1.id), revA.payments);
check('three rows now', revA.payments.length === 3, revA.payments.length);

// double reversal refused
r = post({ action: 'admin', site: SITE, code: CODE, op: 'reversePayment', phone: A, paymentId: p1.id });
check('double reversal refused', r.ok === false, r);
// reversing a reversal refused
const revId = revA.payments.filter(p => p.kind === 'reversal')[0].id;
r = post({ action: 'admin', site: SITE, code: CODE, op: 'reversePayment', phone: A, paymentId: revId });
check('reversing a reversal refused', r.ok === false, r);

// validation
check('negative fee refused', post({ action: 'admin', site: SITE, code: CODE, op: 'setFee', phone: A, feeEgp: '-5' }).ok === false);
check('zero payment refused', post({ action: 'admin', site: SITE, code: CODE, op: 'addPayment', phone: A, amountEgp: '0', date: '2026-12-22' }).ok === false);
check('bad date refused', post({ action: 'admin', site: SITE, code: CODE, op: 'addPayment', phone: A, amountEgp: '10', date: '22-12-2026' }).ok === false);
check('unknown payment refused', post({ action: 'admin', site: SITE, code: CODE, op: 'reversePayment', phone: A, paymentId: 'nope' }).ok === false);
check('payment needs admin code', post({ action: 'admin', site: SITE, code: 'x', op: 'addPayment', phone: A, amountEgp: '10' }).ok === false);

// client portal sees own account only
post({ action: 'admin', site: SITE, code: CODE, op: 'setClientPassword', phone: A, password: 'Ahmed-2026', name: 'أحمد سالم' });
post({ action: 'admin', site: SITE, code: CODE, op: 'setClientPassword', phone: B, password: 'Huda-2026', name: 'هدى فتحي' });
const loginA = post({ action: 'clientLogin', site: SITE, phone: A, password: 'Ahmed-2026' });
const dataA = post({ action: 'clientData', site: SITE, token: loginA.token });
const rawA = JSON.stringify(dataA);
check('portal response carries no account object', !('account' in dataA), Object.keys(dataA));
['fee', 'paid', 'balance', 'payments', 'account', 'totals', 'amount', 'piastres'].forEach(function (k) {
  check('portal response has no money key: ' + k, rawA.indexOf('"' + k + '"') < 0, rawA.slice(0, 200));
});
check('portal response has no money words', !/ج\.م|رسوم|مدفوع|متبقي/.test(rawA), rawA.slice(0, 200));
post({ action: 'admin', site: SITE, code: CODE, op: 'saveCase', phone: A, title: 'نزاع إيجار', court: 'محكمة جنوب القاهرة', caseNo: '1234/2026', name: 'أحمد سالم' });
const caseA = (post({ action: 'admin', site: SITE, code: CODE, op: 'list' }).cases || [])[0];
post({ action: 'admin', site: SITE, code: CODE, op: 'saveHearing', caseId: caseA.id, date: '2026-12-29', time: '10:30', court: 'محكمة جنوب القاهرة', type: 'مرافعة' });
const dataA2 = post({ action: 'clientData', site: SITE, token: loginA.token });
check('portal still returns the case', (dataA2.cases || []).length === 1 && dataA2.cases[0].title === 'نزاع إيجار', dataA2.cases);
check('portal still returns hearings', (dataA2.cases[0].hearings || []).length === 1 && dataA2.cases[0].hearings[0].date === '2026-12-29', dataA2.cases[0].hearings);
check('portal response after case still has no money', JSON.stringify(dataA2).indexOf('"balance"') < 0, Object.keys(dataA2));
check('client never sees the other client', rawA.indexOf('هدى') < 0, dataA.client);
const loginB = post({ action: 'clientLogin', site: SITE, phone: B, password: 'Huda-2026' });
const dataB = post({ action: 'clientData', site: SITE, token: loginB.token });
const rawB = JSON.stringify(dataB);
check('other client gets no money either', !('account' in dataB) && rawB.indexOf('"fee"') < 0, Object.keys(dataB));
check('other client sees only their own cases (none yet) and no Ahmed', rawB.indexOf('أحمد') < 0 && (dataB.cases || []).length === 0, dataB.cases);

// tenant isolation
const other = post({ action: 'admin', site: 'other-office', code: CODE, op: 'list' });
check('accounts are per copy', other.accounts.length === 0 && other.totals.fee === 0, other.totals);

// persistence across a fresh instance
eval(src + '\n;global.__api2 = { doGet, doPost };');
const again = JSON.parse(global.__api2.doPost({ postData: { contents: JSON.stringify({ action: 'admin', site: SITE, code: CODE, op: 'list' }) } }).text);
check('ledger survives a new instance', again.accounts.length === 2 && again.totals.paid === 85055 && again.totals.balance === 70030, again.totals);

console.log(fails ? `\n${fails} FAILURES` : '\nALL PASS');
process.exit(fails ? 1 : 0);
