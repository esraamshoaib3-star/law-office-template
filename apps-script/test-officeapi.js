// Simulates the Apps Script runtime enough to exercise OfficeApi.gs end to end.
const fs = require('fs');

function makeSheet(name) {
  return { name, rows: [] };
}
function makeSpreadsheet(id, title) {
  const ss = { id, title, sheets: [makeSheet('Sheet1')] };
  return ss;
}
let ssCounter = 0;
const props = {};
const spreadsheets = {};

function sheetByName(ss, name) { return ss.sheets.find(s => s.name === name) || null; }

const SpreadsheetApp = {
  create(title) {
    ssCounter++;
    const ss = makeSpreadsheet('SS' + ssCounter, title);
    spreadsheets[ss.id] = ss;
    return wrapSS(ss);
  },
  openById(id) {
    const ss = spreadsheets[id];
    if (!ss) throw new Error('not found');
    return wrapSS(ss);
  }
};

function wrapSS(ss) {
  return {
    getId: () => ss.id,
    getSheets: () => ss.sheets.map(sh => wrapSheet(ss, sh)),
    getSheetByName: (n) => { const sh = sheetByName(ss, n); return sh ? wrapSheet(ss, sh) : null; },
    insertSheet: (n) => { const sh = makeSheet(n); ss.sheets.push(sh); return wrapSheet(ss, sh); }
  };
}

function wrapSheet(ss, sh) {
  const api = {
    setName(n) { sh.name = n; },
    getLastRow() { return sh.rows.length; },
    getLastColumn() { return sh.rows.reduce((m, r) => Math.max(m, r.length), 0); },
    setFrozenRows() {},
    getRange(r, c, nr, nc) {
      nr = nr || 1; nc = nc || 1;
      return makeRange(sh, r, c, nr, nc);
    },
    appendRow(vals) {
      const copy = vals.slice();
      sh.rows.push(copy);
    },
    deleteRow(r) { sh.rows.splice(r - 1, 1); },
    getMaxRows() { return 1000; }
  };
  return api;
}

function makeRange(sh, r, c, nr, nc) {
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
    getValue() { const v = (sh.rows[r - 1] || [])[c - 1]; return v === undefined ? '' : v; },
    setValues(vals) {
      vals.forEach((line, i) => {
        while (sh.rows.length < r - 1 + i + 1) sh.rows.push([]);
        const row = sh.rows[r - 1 + i];
        line.forEach((v, j) => { row[c - 1 + j] = v; });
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
}

const PropertiesService = {
  getScriptProperties: () => ({
    getProperty: k => (k in props ? props[k] : null),
    setProperty: (k, v) => { props[k] = v; }
  })
};
const LockService = {
  getScriptLock: () => ({ waitLock() {}, releaseLock() {} })
};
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
    throw new Error('fmt ' + fmt);
  }
};
const ContentService = {
  MimeType: { JSON: 'json' },
  createTextOutput(text) { return { text, setMimeType() { return this; } }; }
};

global.SpreadsheetApp = SpreadsheetApp;
global.PropertiesService = PropertiesService;
global.LockService = LockService;
global.Utilities = Utilities;
global.ContentService = ContentService;

const src = fs.readFileSync(process.argv[2], 'utf8');
eval(src + '\n;global.__api = { doGet, doPost };');

function post(body) {
  const res = global.__api.doPost({ postData: { contents: JSON.stringify(body) } });
  return JSON.parse(res.text);
}
function get(params) {
  const res = global.__api.doGet({ parameter: params });
  return JSON.parse(res.text);
}

let fails = 0;
function check(label, cond, extra) {
  if (cond) console.log('ok   ' + label);
  else { fails++; console.log('FAIL ' + label + (extra ? ' :: ' + JSON.stringify(extra) : '')); }
}

// 1 ping
check('ping', get({ action: 'ping' }).ok === true, get({ action: 'ping' }));

// 2 create in tenant A
const a1 = post({ action: 'create', site: 'template_system_v1', data: { name: 'عميل تجريبي 1', phone: '01000000001', type: 'عقارية أو إيجار', details: 'نزاع إيجار' } });
check('create ok', a1.ok === true && /^AL-\d{6}-\d+$/.test(a1.number || ''), a1);
check('create returns request', a1.request && a1.request.status === 'جديد' && a1.request.phone === '01000000001', a1.request);

// 3 second create increments sequence
const a2 = post({ action: 'create', site: 'template_system_v1', data: { name: 'عميل تجريبي 2', phone: '01000000002', type: 'أسرة أو ميراث', details: '' } });
check('sequence increments', a2.number !== a1.number && Number(a2.number.split('-')[2]) === Number(a1.number.split('-')[2]) + 1, [a1.number, a2.number]);

// 4 tenant isolation
const b1 = post({ action: 'create', site: 'office_two', data: { name: 'عميل مكتب تاني', phone: '01111111111', type: 'عامة', details: '' } });
check('other tenant gets its own sequence', Number(b1.number.split('-')[2]) === 1001, b1.number);

// 5 track
const t1 = post({ action: 'track', site: 'template_system_v1', number: a1.number, phone: '01000000001' });
check('track ok', t1.ok === true && t1.request.number === a1.number, t1);
const t2 = post({ action: 'track', site: 'template_system_v1', number: a1.number, phone: '01000009999' });
check('track wrong phone rejected', t2.ok === false, t2);
const t3 = post({ action: 'track', site: 'office_two', number: a1.number, phone: '01000000001' });
check('track cross-tenant rejected', t3.ok === false, t3);

// 6 pay
const p1 = post({ action: 'pay', site: 'template_system_v1', number: a1.number, phone: '01000000001', ref: 'VF-777' });
check('pay sets waiting status', p1.ok === true && p1.request.payStatus === 'بانتظار تأكيد التحويل' && p1.request.payRef === 'VF-777', p1);

// 7 admin auth
const bad = post({ action: 'admin', site: 'template_system_v1', code: 'nope', op: 'list' });
check('admin rejects bad code', bad.ok === false, bad);
const listA = post({ action: 'admin', site: 'template_system_v1', code: 'OFFICE-2026', op: 'list' });
check('admin list tenant A only', listA.ok === true && listA.requests.length === 2 && listA.requests.every(r => r.name !== 'عميل مكتب تاني'), listA);
const listB = post({ action: 'admin', site: 'office_two', code: 'OFFICE-2026', op: 'list' });
check('admin list tenant B only', listB.ok === true && listB.requests.length === 1 && listB.requests[0].number === b1.number, listB);

// 8 setStatus
const s1 = post({ action: 'admin', site: 'template_system_v1', code: 'OFFICE-2026', op: 'setStatus', number: a2.number, status: 'قيد المراجعة' });
const a2row = s1.requests.find(r => r.number === a2.number);
check('setStatus persists', a2row && a2row.status === 'قيد المراجعة', s1);

// 9 setAppointment
const s2 = post({ action: 'admin', site: 'template_system_v1', code: 'OFFICE-2026', op: 'setAppointment', number: a2.number, at: '2026-12-25 11:00', kind: 'استشارة في المكتب' });
const a2b = s2.requests.find(r => r.number === a2.number);
check('setAppointment persists', a2b && a2b.appointment === '2026-12-25 11:00', a2b);
check('appointment keeps explicit status', a2b && a2b.status === 'قيد المراجعة', a2b);
const a3 = post({ action: 'create', site: 'template_system_v1', data: { name: 'عميل 3', phone: '01000000003', type: 'عامة', details: '' } });
const s2b = post({ action: 'admin', site: 'template_system_v1', code: 'OFFICE-2026', op: 'setAppointment', number: a3.number, at: '2026-12-26 10:00' });
const a3b = s2b.requests.find(r => r.number === a3.number);
check('appointment auto-promotes new request', a3b && a3b.status === 'محدد له ميعاد', a3b);
check('agenda entry', s2.appointments.length === 1 && s2.appointments[0].number === a2.number, s2.appointments);

// 10 confirmPay
const s3 = post({ action: 'admin', site: 'template_system_v1', code: 'OFFICE-2026', op: 'confirmPay', number: a1.number });
const a1b = s3.requests.find(r => r.number === a1.number);
check('confirmPay persists', a1b && a1b.payStatus === 'مؤكد', a1b);

// 11 addNote
const s4 = post({ action: 'admin', site: 'template_system_v1', code: 'OFFICE-2026', op: 'addNote', number: a1.number, note: 'اتصلنا بالعميل' });
const a1c = s4.requests.find(r => r.number === a1.number);
check('addNote persists', a1c && a1c.note === 'اتصلنا بالعميل', a1c);

// 12 get list endpoint (for curl checks)
const g1 = get({ action: 'list', site: 'template_system_v1', code: 'OFFICE-2026' });
check('GET list works', g1.ok === true && g1.requests.length === 3, g1);

// 13 phone keeps leading zero
const ph = g1.requests.map(r => r.phone).sort();
check('phone keeps leading zero', ph[0] === '01000000001', ph);

// 14 persistence: reload script with same props (simulates a later call / new deployment run)
const propsBefore = Object.assign({}, props);
const src2 = src;
eval(src2 + '\n;global.__api2 = { doGet, doPost };');
const again = JSON.parse(global.__api2.doPost({ postData: { contents: JSON.stringify({ action: 'admin', site: 'template_system_v1', code: 'OFFICE-2026', op: 'list' }) } }).text);
check('data survives a fresh script instance', again.ok === true && again.requests.length === 3, again);

// 15 unknown action
check('unknown action handled', post({ action: 'zzz' }).ok === false);

// 16 bad json
const badJson = JSON.parse(global.__api.doPost({ postData: { contents: 'not json' } }).text);
check('bad json handled', badJson.ok === false, badJson);


// 17 per-copy admin code override from the الإعدادات tab
const ssObj = spreadsheets['SS1'];
const setSheet = ssObj.sheets.find(x => x.name === 'الإعدادات');
setSheet.rows.push(['office_two', 'مكتب تاني', 'SECRET-9']);
const ov = post({ action: 'admin', site: 'office_two', code: 'SECRET-9', op: 'list' });
check('per-copy admin code from settings tab', ov.ok === true && ov.requests.length === 1, ov);
const ov2 = post({ action: 'admin', site: 'office_two', code: 'OFFICE-2026', op: 'list' });
check('default code rejected when override set', ov2.ok === false, ov2);


// 18 delete a request (sheet backend)
const beforeDel = post({ action: 'admin', site: 'template_system_v1', code: 'OFFICE-2026', op: 'list' });
const target = beforeDel.requests[0].number;
const afterDel = post({ action: 'admin', site: 'template_system_v1', code: 'OFFICE-2026', op: 'deleteRequest', number: target });
check('delete removes the row', afterDel.ok === true && !afterDel.requests.some(r => r.number === target), afterDel);
check('delete keeps the others', afterDel.requests.length === beforeDel.requests.length - 1, [beforeDel.requests.length, afterDel.requests.length]);
const trackDeleted = post({ action: 'track', site: 'template_system_v1', number: target, phone: '01000000001' });
check('track after delete says not found', trackDeleted.ok === false && /لا يوجد طلب/.test(trackDeleted.error || ''), trackDeleted);
const delMissing = post({ action: 'admin', site: 'template_system_v1', code: 'OFFICE-2026', op: 'deleteRequest', number: 'AL-000000-9999' });
check('deleting an unknown number reports not found', delMissing.ok === false, delMissing);

console.log(fails === 0 ? '\nALL PASS' : `\n${fails} FAILURES`);
process.exit(fails ? 1 : 0);
