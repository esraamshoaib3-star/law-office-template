// Verifies the exact launcher text that setup.html gives her:
// it must fetch OfficeApi.gs and route doGet/doPost into the real code.
const fs = require('fs');

const html = fs.readFileSync('/workspace/law-office-template/setup.html', 'utf8');
const m = html.match(/<pre class="code" id="code">([\s\S]*?)<\/pre>/);
if (!m) { console.log('FAIL no code block'); process.exit(1); }

// textContent of a <pre>: decode the entities the page uses
const launcher = m[1]
  .replace(/&lt;/g, '<')
  .replace(/&gt;/g, '>')
  .replace(/&amp;/g, '&');

console.log('--- first line: ' + launcher.split('\n')[0]);
console.log('--- lines: ' + launcher.split('\n').length + ', chars: ' + launcher.length);

// ---- stubs the launcher needs ----
const realSrc = fs.readFileSync('/workspace/law-office-template/apps-script/OfficeApi.gs', 'utf8');
let fetchedUrl = null;
global.UrlFetchApp = {
  fetch(url) {
    fetchedUrl = url;
    return { getContentText: () => realSrc };
  }
};
const outputs = [];
global.ContentService = {
  MimeType: { JSON: 'json' },
  createTextOutput(text) { const o = { text, setMimeType() { return o; } }; outputs.push(o); return o; }
};
// stubs the real code needs
const props = {};
const ss = { id: 'SS1', sheets: [{ name: 'Sheet1', rows: [] }] };
global.PropertiesService = { getScriptProperties: () => ({ getProperty: k => props[k] || null, setProperty: (k, v) => { props[k] = v; } }) };
global.LockService = { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) };
global.Utilities = {
  formatDate(d, tz, fmt) {
    const p = n => String(n).padStart(2, '0');
    if (fmt === 'yyyy-MM-dd HH:mm') return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())} ${p(d.getHours())}:${p(d.getMinutes())}`;
    if (fmt === 'yyyy-MM-dd') return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}`;
    if (fmt === 'yyMMdd') return `${String(d.getFullYear()).slice(2)}${p(d.getMonth() + 1)}${p(d.getDate())}`;
    throw new Error('fmt');
  }
};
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
    appendRow(vals) { sh.rows.push(vals.slice()); }
  };
}
global.SpreadsheetApp = {
  create: () => ({
    getId: () => ss.id,
    getSheets: () => [wrapSheet(ss.sheets[0])],
    getSheetByName: n => { const s = ss.sheets.find(x => x.name === n); return s ? wrapSheet(s) : null; },
    insertSheet: n => { const s = { name: n, rows: [] }; ss.sheets.push(s); return wrapSheet(s); }
  }),
  openById: () => {
    if (props.SHEET_ID !== ss.id) throw new Error('nope');
    return {
      getId: () => ss.id,
      getSheets: () => ss.sheets.map(wrapSheet),
      getSheetByName: n => { const s = ss.sheets.find(x => x.name === n); return s ? wrapSheet(s) : null; },
      insertSheet: n => { const s = { name: n, rows: [] }; ss.sheets.push(s); return wrapSheet(s); }
    };
  }
};

// ---- run the launcher exactly as pasted ----
eval(launcher);
let fails = 0;
const check = (label, cond, extra) => { console.log((cond ? 'ok   ' : 'FAIL ') + label + (cond ? '' : ' :: ' + JSON.stringify(extra))); if (!cond) fails++; };

check('launcher defines doGet/doPost', typeof doGet === 'function' && typeof doPost === 'function');
const ping = JSON.parse(doGet({ parameter: { action: 'ping' } }).text);
check('doGet routes to real code', ping.ok === true && ping.service === 'law-office', ping);
check('fetched the repo url', /law-office-template\/apps-script\/OfficeApi\.gs/.test(fetchedUrl || ''), fetchedUrl);
const created = JSON.parse(doPost({ postData: { contents: JSON.stringify({ action: 'create', site: 'esraamshoaib3-star.github.io-law-office-template', data: { name: 'عميل وهمي', phone: '01000000009', type: 'استشارة عامة', details: 'اختبار' } }) } }).text);
check('doPost routes to real code', created.ok === true && created.number, created);
const listed = JSON.parse(doGet({ parameter: { action: 'list', site: 'esraamshoaib3-star.github.io-law-office-template', code: 'OFFICE-2026' } }).text);
check('list returns the created request', listed.ok === true && listed.requests.length === 1, listed);
const firstLine = launcher.split('\n')[0].trim();
check('first line is the check line', firstLine === '// LAW-OFFICE-API v1', firstLine);
console.log(fails ? `\n${fails} FAILURES` : '\nALL PASS');
process.exit(fails ? 1 : 0);
