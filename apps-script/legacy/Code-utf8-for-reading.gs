/**
 * نظام طلبات الاستشارة — مكتب علي محمد للمحاماة (نسخة ديمو)
 * النشر: Deploy > New deployment > Web app > Execute as: Me > Who has access: Anyone
 */
var SHEET_ID = '1NgFt_SpbnyvyHlZHckNvme4uZkqrbUKb_XkyII0tvMc';
var SH_REQ = 'الطلبات';
var SH_APP = 'المواعيد';
var SH_SET = 'الإعدادات';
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
    else out = { ok: false, error: 'action غير معروف' };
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
  if (!s) throw new Error('الشيت مش موجود: ' + name);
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
    number: String(o['رقم الطلب']),
    createdAt: String(o['التاريخ']),
    name: String(o['الاسم']),
    phone: String(o['الهاتف']),
    type: String(o['نوع الملف']),
    details: String(o['ملخص الموضوع']),
    status: String(o['الحالة']),
    appointment: String(o['تاريخ الميعاد'] || ''),
    payRef: String(o['مرجع التحويل'] || ''),
    payStatus: String(o['حالة التحويل'] || 'لا يوجد'),
    note: String(o['ملاحظات'] || ''),
    updatedAt: String(o['آخر تحديث'] || '')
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
      String(data.type || 'غير محدد'), String(data.details || ''), 'جديد',
      '', '', 'لا يوجد', '', now_()
    ]);
    return { ok: true, number: number, request: { number: number, status: 'جديد' } };
  } finally {
    lock.releaseLock();
  }
}

function findByNumber_(number) {
  var all = rows_();
  var n = String(number || '').trim().toUpperCase();
  for (var i = 0; i < all.length; i++) {
    if (String(all[i]['رقم الطلب']).toUpperCase() === n) return all[i];
  }
  return null;
}

function find_(number, phone) {
  var all = rows_();
  var n = String(number || '').trim().toUpperCase();
  var p = String(phone || '').trim();
  for (var i = 0; i < all.length; i++) {
    if (String(all[i]['رقم الطلب']).toUpperCase() === n && String(all[i]['الهاتف']) === p) return all[i];
  }
  return null;
}

function trackRequest(number, phone) {
  var r = find_(number, phone);
  if (!r) return { ok: false, error: 'مفيش طلب بالرقم والموبايل دول.' };
  return { ok: true, request: toReq_(r) };
}

function payRequest(number, phone, ref) {
  var r = find_(number, phone);
  if (!r) return { ok: false, error: 'مفيش طلب بالرقم والموبايل دول.' };
  var s = sheet_(SH_REQ);
  s.getRange(r._row, 9, 1, 2).setValues([[String(ref || ''), 'بانتظار تأكيد التحويل']]);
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
  if (String(body.code || '') !== ADMIN_CODE) return { ok: false, error: 'رمز الدخول غلط.' };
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

  if (!r) return { ok: false, error: 'الطلب مش موجود.' };

  if (op === 'setStatus') {
    s.getRange(r._row, 7).setValue(String(body.status || 'جديد'));
    s.getRange(r._row, 12).setValue(now_());
  } else if (op === 'setAppointment') {
    var at = String(body.at || '');
    s.getRange(r._row, 8).setValue(at);
    if (at && String(r['الحالة']) === 'جديد') s.getRange(r._row, 7).setValue('محدد له ميعاد');
    s.getRange(r._row, 12).setValue(now_());
    if (at) {
      sheet_(SH_APP).appendRow([String(r['رقم الطلب']), String(r['الاسم']), at, String(body.kind || 'استشارة في المكتب'), 'مؤقت']);
    }
  } else if (op === 'confirmPay') {
    s.getRange(r._row, 10).setValue('مؤكد');
    s.getRange(r._row, 12).setValue(now_());
  } else if (op === 'addNote') {
    s.getRange(r._row, 11).setValue(String(body.note || ''));
    s.getRange(r._row, 12).setValue(now_());
  } else {
    return { ok: false, error: 'op غير معروف' };
  }

  return { ok: true, requests: rows_().map(toReq_), appointments: appointments_() };
}
