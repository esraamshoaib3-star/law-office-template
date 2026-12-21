/**
 * \u0646\u0638\u0627\u0645 \u0637\u0644\u0628\u0627\u062a \u0627\u0644\u0627\u0633\u062a\u0634\u0627\u0631\u0629 \u2014 \u0645\u0643\u062a\u0628 \u0639\u0644\u064a \u0645\u062d\u0645\u062f \u0644\u0644\u0645\u062d\u0627\u0645\u0627\u0629 (\u0646\u0633\u062e\u0629 \u062f\u064a\u0645\u0648)
 * \u0627\u0644\u0646\u0634\u0631: Deploy > New deployment > Web app > Execute as: Me > Who has access: Anyone
 */
var SHEET_ID = '1NgFt_SpbnyvyHlZHckNvme4uZkqrbUKb_XkyII0tvMc';
var SH_REQ = '\u0627\u0644\u0637\u0644\u0628\u0627\u062a';
var SH_APP = '\u0627\u0644\u0645\u0648\u0627\u0639\u064a\u062f';
var SH_SET = '\u0627\u0644\u0625\u0639\u062f\u0627\u062f\u0627\u062a';
var ADMIN_CODE = 'OFFICE-2026';

function doPost(e) {
  var out;
  try {
    var body = JSON.parse(e.postData.contents);
    var action = body.action;
    if (action === 'create') out = createRequest(body.data || {});
    else if (action === 'track') out = trackRequest(body.number, body.phone);
    else if (action === 'pay') out = payRequest(body.number, body.phone, body.ref);
    else if (action === 'admin') out = adminCall(body);
    else out = { ok: false, error: 'action \u063a\u064a\u0631 \u0645\u0639\u0631\u0648\u0641' };
  } catch (err) {
    out = { ok: false, error: String(err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return ContentService.createTextOutput(JSON.stringify({ ok: true, service: 'ali-consultation' }))
    .setMimeType(ContentService.MimeType.JSON);
}

function ss_() { return SpreadsheetApp.openById(SHEET_ID); }

function sheet_(name) {
  var s = ss_().getSheetByName(name);
  if (!s) throw new Error('\u0627\u0644\u0634\u064a\u062a \u0645\u0634 \u0645\u0648\u062c\u0648\u062f: ' + name);
  return s;
}

function now_() {
  return Utilities.formatDate(new Date(), 'Africa/Cairo', 'yyyy-MM-dd HH:mm');
}

function today_() {
  return Utilities.formatDate(new Date(), 'Africa/Cairo', 'yyyy-MM-dd');
}

function rows_() {
  var s = sheet_(SH_REQ);
  var values = s.getDataRange().getValues();
  if (values.length < 2) return [];
  var head = values[0];
  var out = [];
  for (var i = 1; i < values.length; i++) {
    var r = values[i];
    if (!r[0]) continue;
    var o = {};
    for (var j = 0; j < head.length; j++) o[String(head[j])] = r[j];
    o._row = i + 1;
    out.push(o);
  }
  return out;
}

function toReq_(o) {
  return {
    number: String(o['\u0631\u0642\u0645 \u0627\u0644\u0637\u0644\u0628']),
    createdAt: String(o['\u0627\u0644\u062a\u0627\u0631\u064a\u062e']),
    name: String(o['\u0627\u0644\u0627\u0633\u0645']),
    phone: String(o['\u0627\u0644\u0647\u0627\u062a\u0641']),
    type: String(o['\u0646\u0648\u0639 \u0627\u0644\u0645\u0644\u0641']),
    details: String(o['\u0645\u0644\u062e\u0635 \u0627\u0644\u0645\u0648\u0636\u0648\u0639']),
    status: String(o['\u0627\u0644\u062d\u0627\u0644\u0629']),
    appointment: String(o['\u062a\u0627\u0631\u064a\u062e \u0627\u0644\u0645\u064a\u0639\u0627\u062f'] || ''),
    payRef: String(o['\u0645\u0631\u062c\u0639 \u0627\u0644\u062a\u062d\u0648\u064a\u0644'] || ''),
    payStatus: String(o['\u062d\u0627\u0644\u0629 \u0627\u0644\u062a\u062d\u0648\u064a\u0644'] || '\u0644\u0627 \u064a\u0648\u062c\u062f'),
    note: String(o['\u0645\u0644\u0627\u062d\u0638\u0627\u062a'] || ''),
    updatedAt: String(o['\u0622\u062e\u0631 \u062a\u062d\u062f\u064a\u062b'] || '')
  };
}

function createRequest(data) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var s = sheet_(SH_REQ);
    var count = s.getLastRow();
    var seq = 1000 + count;
    var d = new Date();
    var ymd = Utilities.formatDate(d, 'Africa/Cairo', 'yyMMdd');
    var number = 'AL-' + ymd + '-' + seq;
    s.appendRow([
      number, today_(), String(data.name || ''), String(data.phone || ''),
      String(data.type || '\u063a\u064a\u0631 \u0645\u062d\u062f\u062f'), String(data.details || ''), '\u062c\u062f\u064a\u062f',
      '', '', '\u0644\u0627 \u064a\u0648\u062c\u062f', '', now_()
    ]);
    return { ok: true, number: number, request: { number: number, status: '\u062c\u062f\u064a\u062f' } };
  } finally {
    lock.releaseLock();
  }
}

function findByNumber_(number) {
  var all = rows_();
  var n = String(number || '').trim().toUpperCase();
  for (var i = 0; i < all.length; i++) {
    if (String(all[i]['\u0631\u0642\u0645 \u0627\u0644\u0637\u0644\u0628']).toUpperCase() === n) return all[i];
  }
  return null;
}

function find_(number, phone) {
  var all = rows_();
  var n = String(number || '').trim().toUpperCase();
  var p = String(phone || '').trim();
  for (var i = 0; i < all.length; i++) {
    if (String(all[i]['\u0631\u0642\u0645 \u0627\u0644\u0637\u0644\u0628']).toUpperCase() === n && String(all[i]['\u0627\u0644\u0647\u0627\u062a\u0641']) === p) return all[i];
  }
  return null;
}

function trackRequest(number, phone) {
  var r = find_(number, phone);
  if (!r) return { ok: false, error: '\u0645\u0641\u064a\u0634 \u0637\u0644\u0628 \u0628\u0627\u0644\u0631\u0642\u0645 \u0648\u0627\u0644\u0645\u0648\u0628\u0627\u064a\u0644 \u062f\u0648\u0644.' };
  return { ok: true, request: toReq_(r) };
}

function payRequest(number, phone, ref) {
  var r = find_(number, phone);
  if (!r) return { ok: false, error: '\u0645\u0641\u064a\u0634 \u0637\u0644\u0628 \u0628\u0627\u0644\u0631\u0642\u0645 \u0648\u0627\u0644\u0645\u0648\u0628\u0627\u064a\u0644 \u062f\u0648\u0644.' };
  var s = sheet_(SH_REQ);
  s.getRange(r._row, 9, 1, 2).setValues([[String(ref || ''), '\u0628\u0627\u0646\u062a\u0638\u0627\u0631 \u062a\u0623\u0643\u064a\u062f \u0627\u0644\u062a\u062d\u0648\u064a\u0644']]);
  s.getRange(r._row, 12).setValue(now_());
  return { ok: true, request: toReq_(find_(number, phone)) };
}

function appointments_() {
  var s = sheet_(SH_APP);
  var values = s.getDataRange().getValues();
  if (values.length < 2) return [];
  var out = [];
  for (var i = 1; i < values.length; i++) {
    if (!values[i][0]) continue;
    out.push({
      number: String(values[i][0]),
      name: String(values[i][1]),
      at: String(values[i][2]),
      kind: String(values[i][3]),
      state: String(values[i][4])
    });
  }
  return out;
}

function adminCall(body) {
  if (String(body.code || '') !== ADMIN_CODE) return { ok: false, error: '\u0631\u0645\u0632 \u0627\u0644\u062f\u062e\u0648\u0644 \u063a\u0644\u0637.' };
  var op = body.op;
  var s = sheet_(SH_REQ);
  var r = body.number ? findByNumber_(body.number) : null;

  if (op === 'list') {
    return {
      ok: true,
      requests: rows_().map(toReq_),
      appointments: appointments_()
    };
  }

  if (!r) return { ok: false, error: '\u0627\u0644\u0637\u0644\u0628 \u0645\u0634 \u0645\u0648\u062c\u0648\u062f.' };

  if (op === 'setStatus') {
    s.getRange(r._row, 7).setValue(String(body.status || '\u062c\u062f\u064a\u062f'));
    s.getRange(r._row, 12).setValue(now_());
  } else if (op === 'setAppointment') {
    var at = String(body.at || '');
    s.getRange(r._row, 8).setValue(at);
    if (at && String(r['\u0627\u0644\u062d\u0627\u0644\u0629']) === '\u062c\u062f\u064a\u062f') s.getRange(r._row, 7).setValue('\u0645\u062d\u062f\u062f \u0644\u0647 \u0645\u064a\u0639\u0627\u062f');
    s.getRange(r._row, 12).setValue(now_());
    if (at) {
      sheet_(SH_APP).appendRow([String(r['\u0631\u0642\u0645 \u0627\u0644\u0637\u0644\u0628']), String(r['\u0627\u0644\u0627\u0633\u0645']), at, String(body.kind || '\u0627\u0633\u062a\u0634\u0627\u0631\u0629 \u0641\u064a \u0627\u0644\u0645\u0643\u062a\u0628'), '\u0645\u0624\u0642\u062a']);
    }
  } else if (op === 'confirmPay') {
    s.getRange(r._row, 10).setValue('\u0645\u0624\u0643\u062f');
    s.getRange(r._row, 12).setValue(now_());
  } else if (op === 'addNote') {
    s.getRange(r._row, 11).setValue(String(body.note || ''));
    s.getRange(r._row, 12).setValue(now_());
  } else {
    return { ok: false, error: 'op \u063a\u064a\u0631 \u0645\u0639\u0631\u0648\u0641' };
  }

  return { ok: true, requests: rows_().map(toReq_), appointments: appointments_() };
}
