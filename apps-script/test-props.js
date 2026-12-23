// Props-fallback path: the deployment has no Sheets permission.
// Verifies storage works anyway, and that data migrates to the sheet once permission exists.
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
const Utilities = {
  computeHmacSha256Signature(value, key) {
    const crypto = require('crypto');
    const toBuf = (x) => Array.isArray(x) ? Buffer.from(x.map(b => (b + 256) % 256)) : Buffer.from(String(x), 'utf8');
    const sig = crypto.createHmac('sha256', toBuf(key)).update(toBuf(value)).digest();
    return Array.from(sig).map(b => (b > 127 ? b - 256 : b));
  },

  formatDate(d, tz, fmt) {
    const p = n => String(n).padStart(2, '0');
    if (fmt === 'yyyy-MM-dd HH:mm') return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())} ${p(d.getHours())}:${p(d.getMinutes())}`;
    if (fmt === 'yyyy-MM-dd') return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}`;
    if (fmt === 'yyMMdd') return `${String(d.getFullYear()).slice(2)}${p(d.getMonth() + 1)}${p(d.getDate())}`;
    throw new Error('fmt');
  }
};
const ContentService = { MimeType: { JSON: 'json' }, createTextOutput(t) { return { text: t, setMimeType() { return this; } }; } };

let sheetsAllowed = false;
const PERM = 'Specified permissions are not sufficient to call SpreadsheetApp.create. Required permissions: https://www.googleapis.com/auth/spreadsheets';

// minimal sheet world used after permission is granted
const ss = { id: 'SSX', sheets: [{ name: 'Sheet1', rows: [] }] };
function wrapSheet(sh) {
  return {
    setName(n) { sh.name = n; },
    getLastRow: () => sh.rows.length,
    getLastColumn: () => sh.rows.reduce((a, r) => Math.max(a, r.length), 0),
    setFrozenRows() {},
    getRange(r, c, nr, nc) {
      nr = nr || 1; nc = nc || 1;
      return {
        getValues() {
          const out = [];
          for (let i = 0; i < nr; i++) {
            const row = sh.rows[r - 1 + i] || [];
            const line = [];
            for (let j = 0; j < nc; j++) line.push(row[c - 1 + j] === undefined ? '' : row[c - 1 + j]);
            out.push(line);
          }
          return out;
        },
        setValues(vals) {
          vals.forEach((line, i) => {
            while (sh.rows.length < r + i) sh.rows.push([]);
            line.forEach((v, j) => { sh.rows[r - 1 + i][c - 1 + j] = v; });
          });
          return this;
        },
        setValue(v) {
          while (sh.rows.length < r) sh.rows.push([]);
          const row = sh.rows[r - 1];
          while (row.length < c) row.push('');
          row[c - 1] = v;
          return this;
        },
        setNumberFormat() { return this; },
        setFontWeight() { return this; }
      };
    },
    appendRow(vals) { sh.rows.push(vals.slice()); },
    deleteRow(r) { sh.rows.splice(r - 1, 1); }
  };
}
function ssApi() {
  if (!sheetsAllowed) throw new Error(PERM);
  return {
    getId: () => ss.id,
    getSheets: () => ss.sheets.map(wrapSheet),
    getSheetByName: n => { const s = ss.sheets.find(x => x.name === n); return s ? wrapSheet(s) : null; },
    insertSheet: n => { const s = { name: n, rows: [] }; ss.sheets.push(s); return wrapSheet(s); }
  };
}
const SpreadsheetApp = {
  create() { return ssApi(); },
  openById() { return ssApi(); }
};

global.SpreadsheetApp = SpreadsheetApp;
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
function get(api, params) { return JSON.parse(api.doGet({ parameter: params }).text); }

let fails = 0;
const check = (label, cond, extra) => { console.log((cond ? 'ok   ' : 'FAIL ') + label + (cond ? '' : ' :: ' + JSON.stringify(extra))); if (!cond) fails++; };

const SITE = 'esraamshoaib3-star.github.io-law-office-template';

// --- no sheets permission ---
let api = load();
const ping = get(api, { action: 'ping' });
check('ping reports props store', ping.ok === true && ping.store === 'props', ping);

const c1 = post(api, { action: 'create', site: SITE, data: { name: 'عميل وهمي', phone: '01011112222', type: 'عقارية أو إيجار', details: 'اختبار' } });
check('create works without sheets permission', c1.ok === true && /^AL-\d{6}-\d+$/.test(c1.number), c1);

const c2 = post(api, { action: 'create', site: SITE, data: { name: 'عميل تاني', phone: '01033334444', type: 'أسرة أو ميراث', details: '' } });
check('second request increments', Number(c2.number.split('-')[2]) === Number(c1.number.split('-')[2]) + 1, [c1.number, c2.number]);

const t = post(api, { action: 'track', site: SITE, number: c1.number, phone: '01011112222' });
check('track works', t.ok === true && t.request.number === c1.number, t);

const tBad = post(api, { action: 'track', site: SITE, number: c1.number, phone: '01099999999' });
check('track rejects wrong phone', tBad.ok === false, tBad);

const pay = post(api, { action: 'pay', site: SITE, number: c1.number, phone: '01011112222', ref: 'VF-1' });
check('pay works', pay.ok === true && pay.request.payStatus === 'بانتظار تأكيد التحويل', pay);

const bad = post(api, { action: 'admin', site: SITE, code: 'nope', op: 'list' });
check('admin rejects wrong code', bad.ok === false, bad);

const st = post(api, { action: 'admin', site: SITE, code: 'OFFICE-2026', op: 'setStatus', number: c2.number, status: 'قيد المراجعة' });
check('setStatus works', st.ok === true && st.requests.find(r => r.number === c2.number).status === 'قيد المراجعة', st);

const ap = post(api, { action: 'admin', site: SITE, code: 'OFFICE-2026', op: 'setAppointment', number: c2.number, at: '2026-12-27 12:00' });
check('setAppointment works', ap.ok === true && ap.appointments.length === 1, ap);

const other = post(api, { action: 'create', site: 'other-site', data: { name: 'مكتب تاني', phone: '01055556666', type: 'عامة', details: '' } });
const listOther = post(api, { action: 'admin', site: 'other-site', code: 'OFFICE-2026', op: 'list' });
check('copies stay separate in props store', listOther.requests.length === 1 && listOther.requests[0].name === 'مكتب تاني', listOther);


// delete while still in props mode (before the sheet permission arrives)
const pv = post(api, { action: 'admin', site: SITE, code: 'OFFICE-2026', op: 'list' });
const pvictim = pv.requests.find(r => r.name === 'عميل وهمي').number;
const pgone = post(api, { action: 'admin', site: SITE, code: 'OFFICE-2026', op: 'deleteRequest', number: pvictim });
check('delete works in props mode', pgone.ok === true && !pgone.requests.some(r => r.number === pvictim), pgone);
const ptrack = post(api, { action: 'track', site: SITE, number: pvictim, phone: '01011112222' });
check('track after delete in props mode says not found', ptrack.ok === false && /لا يوجد طلب/.test(ptrack.error || ''), ptrack);
check('props key removed', !propsMap['R:' + SITE + ':' + pvictim], Object.keys(propsMap).filter(k => k.indexOf('R:') === 0));

// fresh instance, same props: data survives
api = load();
const again = post(api, { action: 'admin', site: SITE, code: 'OFFICE-2026', op: 'list' });
check('data survives a new instance', again.ok === true && again.requests.length === 1, again);

// --- sheets permission granted: migration ---
sheetsAllowed = true;
api = load();
const ping2 = get(api, { action: 'ping' });
check('ping now reports sheet store', ping2.store === 'sheet', ping2);
const afterMigrate = post(api, { action: 'admin', site: SITE, code: 'OFFICE-2026', op: 'list' });
check('props rows migrated into the sheet', afterMigrate.ok === true && afterMigrate.requests.length === 1, afterMigrate);
check('migrated status kept', afterMigrate.requests.find(r => r.name === 'عميل تاني').status === 'قيد المراجعة', afterMigrate.requests);
check('migrated record kept', afterMigrate.requests[0].name === 'عميل تاني', afterMigrate.requests);
check('props index cleared after migration', !propsMap['I:' + SITE], Object.keys(propsMap));

const c3 = post(api, { action: 'create', site: SITE, data: { name: 'بعد الشيت', phone: '01077778888', type: 'عامة', details: '' } });
check('create works in sheet mode', c3.ok === true && c3.number, c3);
const t3 = post(api, { action: 'track', site: SITE, number: c3.number, phone: '01077778888' });
check('track works in sheet mode', t3.ok === true, t3);


// delete in props mode happens before the migration part above? no: run it on the sheet side too
const pre = post(api, { action: 'admin', site: SITE, code: 'OFFICE-2026', op: 'list' });
const victim = pre.requests[0].number;
const gone = post(api, { action: 'admin', site: SITE, code: 'OFFICE-2026', op: 'deleteRequest', number: victim });
check('delete works in sheet mode after migration', gone.ok === true && !gone.requests.some(r => r.number === victim), gone);
const goneTrack = post(api, { action: 'track', site: SITE, number: victim, phone: '01077778888' });
check('track after delete in sheet mode', goneTrack.ok === false, goneTrack);

console.log(fails ? `\n${fails} FAILURES` : '\nALL PASS');
process.exit(fails ? 1 : 0);
