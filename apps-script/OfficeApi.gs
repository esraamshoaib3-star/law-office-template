// =====================================================================
// LAW-OFFICE-API v1 — السجل المشترك لطلبات الاستشارة
// نشر واحد بس بيخدم كل نسخ القالب. الموقع بيحفظ الطلبات هنا بدل متصفح الزائر.
//
//   POST {action:'create', site, data:{name,phone,type,details}}
//   POST {action:'track',  site, number, phone}
//   POST {action:'pay',    site, number, phone, ref}
//   POST {action:'admin',  site, code, op:'list'|'setStatus'|'setAppointment'|'confirmPay'|'addNote', ...}
//   GET  ?action=ping            -> {ok:true, service:'law-office', v:1, store:'sheet'|'props'}
//   GET  ?action=list&site=..&code=..
//
// التخزين: شيت جوجل لو السكريبت معاه صلاحية الشيتات (الوضع الطبيعي)،
// وإلا خصائص السكريبت نفسها، عشان النسخة تشتغل من غير أي خطوة زيادة.
// كل صف فيه عمود «النسخة» (site) — ده اللي بيفصل بيانات كل نسخة عن التانية.
// =====================================================================
var VERSION = 1;
var ADMIN_CODE = 'OFFICE-2026';   // الرمز الافتراضي؛ ممكن تغيّره لكل نسخة من شيت «الإعدادات»
var PROP_SHEET = 'SHEET_ID';
var SH_REQ = 'الطلبات';
var SH_APP = 'المواعيد';
var SH_SET = 'الإعدادات';

var HEAD_REQ = ['النسخة', 'رقم الطلب', 'التاريخ', 'الاسم', 'الهاتف', 'نوع الملف',
  'ملخص الموضوع', 'الحالة', 'تاريخ الميعاد', 'مرجع التحويل', 'حالة التحويل', 'ملاحظات', 'آخر تحديث'];
var HEAD_APP = ['النسخة', 'رقم الطلب', 'الاسم', 'الميعاد', 'النوع', 'الحالة'];
var HEAD_SET = ['النسخة', 'اسم المكتب', 'رمز الدخول'];

var C_REQ = {
  site: 'النسخة', number: 'رقم الطلب', createdAt: 'التاريخ', name: 'الاسم', phone: 'الهاتف',
  type: 'نوع الملف', details: 'ملخص الموضوع', status: 'الحالة', appointment: 'تاريخ الميعاد',
  payRef: 'مرجع التحويل', payStatus: 'حالة التحويل', note: 'ملاحظات', updatedAt: 'آخر تحديث'
};

var _backend = '';

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function now_() {
  return Utilities.formatDate(new Date(), 'Africa/Cairo', 'yyyy-MM-dd HH:mm');
}
function today_() {
  return Utilities.formatDate(new Date(), 'Africa/Cairo', 'yyyy-MM-dd');
}
function site_(v) {
  var s = String(v == null ? '' : v).trim();
  return s || 'demo';
}
function text_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, 'Africa/Cairo', 'yyyy-MM-dd HH:mm');
  return v == null ? '' : String(v).trim();
}

/* ---------- اختيار المخزن ---------- */
function backend_() {
  if (_backend) return _backend;
  try {
    book_();
    _backend = 'sheet';
  } catch (err) {
    _backend = 'props';
  }
  return _backend;
}

/* ---------- الشيت ---------- */
function head_(sh, cols) {
  sh.getRange(1, 1, 1, cols.length).setValues([cols]);
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, cols.length).setFontWeight('bold');
}

function book_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty(PROP_SHEET);
  if (id) {
    try {
      return SpreadsheetApp.openById(id);
    } catch (e) {
      // الشيت اتمسح أو الرابط بقى غلط — بنعمل واحد جديد
    }
  }
  var ss = SpreadsheetApp.create('سجل طلبات المكاتب — نسخة تجريبية');
  var first = ss.getSheets()[0];
  first.setName(SH_REQ);
  ss.insertSheet(SH_APP);
  ss.insertSheet(SH_SET);
  head_(ss.getSheetByName(SH_REQ), HEAD_REQ);
  head_(ss.getSheetByName(SH_APP), HEAD_APP);
  head_(ss.getSheetByName(SH_SET), HEAD_SET);
  props.setProperty(PROP_SHEET, ss.getId());
  migrateProps_(ss);   // لو كان فيه بيانات محفوظة في خصائص السكريبت، بننقلها للشيت مرة واحدة
  return ss;
}

/* نقل بيانات «خصائص السكريبت» للشيت أول ما صلاحية الشيتات تتوفر */
function migrateProps_(ss) {
  try {
    var props = PropertiesService.getScriptProperties();
    var all = props.getProperties();
    var sites = {};
    for (var k in all) {
      if (k.indexOf('I:') === 0) sites[k.slice(2)] = true;
    }
    for (var site in sites) {
      var db = propsDb_(site);
      for (var i = 0; i < db.requests.length; i++) {
        var r = db.requests[i];
        ss.getSheetByName(SH_REQ).appendRow([site, r.number, r.createdAt, r.name, r.phone, r.type,
          r.details, r.status, r.appointment, r.payRef, r.payStatus, r.note, r.updatedAt]);
      }
      for (var j = 0; j < db.appointments.length; j++) {
        var a = db.appointments[j];
        ss.getSheetByName(SH_APP).appendRow([site, a.number, a.name, a.at, a.kind, a.state]);
      }
      props.deleteProperty('I:' + site);
      props.deleteProperty('A:' + site);
      for (var m = 0; m < db.requests.length; m++) props.deleteProperty(pKey_(site, db.requests[m].number));
    }
  } catch (err) {
    // النقل مش حرج: لو فشل بنكمل عادي
  }
}

function sheet_(name, cols) {
  var ss = book_();
  var sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  var width = sh.getLastColumn();
  var head = width ? sh.getRange(1, 1, 1, width).getValues()[0] : [];
  if (!head.length || !String(head[0] || '').trim()) head_(sh, cols);
  return sh;
}

function rows_(sh) {
  var last = sh.getLastRow();
  var width = sh.getLastColumn();
  if (last < 2 || !width) return [];
  var head = sh.getRange(1, 1, 1, width).getValues()[0].map(function (h) {
    return String(h == null ? '' : h).trim();
  });
  var vals = sh.getRange(2, 1, last - 1, width).getValues();
  var list = [];
  for (var i = 0; i < vals.length; i++) {
    var o = { _row: i + 2 };
    var any = false;
    for (var j = 0; j < head.length; j++) {
      if (!head[j]) continue;
      o[head[j]] = vals[i][j];
      if (String(vals[i][j] == null ? '' : vals[i][j]).trim()) any = true;
    }
    if (any) list.push(o);
  }
  return list;
}

function reqObj_(o) {
  return {
    number: text_(o[C_REQ.number]),
    createdAt: text_(o[C_REQ.createdAt]),
    name: text_(o[C_REQ.name]),
    phone: text_(o[C_REQ.phone]),
    type: text_(o[C_REQ.type]),
    details: text_(o[C_REQ.details]),
    status: text_(o[C_REQ.status]) || 'جديد',
    appointment: text_(o[C_REQ.appointment]),
    payRef: text_(o[C_REQ.payRef]),
    payStatus: text_(o[C_REQ.payStatus]) || 'لا يوجد',
    note: text_(o[C_REQ.note]),
    updatedAt: text_(o[C_REQ.updatedAt])
  };
}

function colOf_(sh, name) {
  var width = sh.getLastColumn();
  var head = sh.getRange(1, 1, 1, width).getValues()[0];
  for (var i = 0; i < head.length; i++) if (String(head[i]).trim() === name) return i + 1;
  return 0;
}

function sheetRows_(site) {
  return rows_(sheet_(SH_REQ, HEAD_REQ)).filter(function (o) {
    return site_(o[C_REQ.site]) === site;
  });
}

function settings_(site) {
  if (backend_() === 'props') {
    var raw = PropertiesService.getScriptProperties().getProperty('SET:' + site);
    if (!raw) return { name: '', code: '' };
    try {
      var s = JSON.parse(raw);
      return { name: text_(s.name), code: text_(s.code) };
    } catch (e) {
      return { name: '', code: '' };
    }
  }
  var all = rows_(sheet_(SH_SET, HEAD_SET));
  for (var i = 0; i < all.length; i++) {
    if (site_(all[i]['النسخة']) === site) {
      return { name: text_(all[i]['اسم المكتب']), code: text_(all[i]['رمز الدخول']) };
    }
  }
  return { name: '', code: '' };
}

/* ---------- خصائص السكريبت (بديل لما الشيتات مش مسموحة) ---------- */
function pKey_(site, number) { return 'R:' + site + ':' + number; }

function propsDb_(site) {
  var props = PropertiesService.getScriptProperties();
  var idx = [];
  try {
    idx = JSON.parse(props.getProperty('I:' + site) || '[]');
  } catch (e) { idx = []; }
  var requests = [];
  for (var i = 0; i < idx.length; i++) {
    var raw = props.getProperty(pKey_(site, idx[i]));
    if (!raw) continue;
    try { requests.push(JSON.parse(raw)); } catch (e2) {}
  }
  var appointments = [];
  try {
    appointments = JSON.parse(props.getProperty('A:' + site) || '[]');
  } catch (e3) { appointments = []; }
  return { requests: requests, appointments: appointments };
}

function propsSave_(site, db) {
  var props = PropertiesService.getScriptProperties();
  var idx = [];
  for (var i = 0; i < db.requests.length; i++) {
    var r = db.requests[i];
    props.setProperty(pKey_(site, r.number), JSON.stringify(r));
    idx.push(r.number);
  }
  props.setProperty('I:' + site, JSON.stringify(idx));
  props.setProperty('A:' + site, JSON.stringify(db.appointments || []));
}

/* ---------- واجهة موحدة للتخزين ---------- */
function dbList(site) {
  if (backend_() === 'props') {
    var db = propsDb_(site);
    var list = db.requests.slice().reverse();
    return { requests: list, appointments: db.appointments };
  }
  var all = sheetRows_(site).map(reqObj_);
  all.reverse();
  var appts = rows_(sheet_(SH_APP, HEAD_APP)).filter(function (o) {
    return site_(o['النسخة']) === site;
  }).map(function (o) {
    return {
      number: text_(o['رقم الطلب']), name: text_(o['الاسم']), at: text_(o['الميعاد']),
      kind: text_(o['النوع']), state: text_(o['الحالة'])
    };
  });
  return { requests: all, appointments: appts };
}

function dbFind(site, number) {
  var n = String(number == null ? '' : number).trim().toUpperCase();
  if (!n) return null;
  var list = dbList(site).requests;
  for (var i = 0; i < list.length; i++) {
    if (String(list[i].number).toUpperCase() === n) return list[i];
  }
  return null;
}

/* رقم الطلب: أعلى رقم موجود لنفس النسخة + 1، عشان الحذف ما يخليش رقم يتكرر */
function nextNumber_(site) {
  var list = dbList(site).requests;
  var max = 1000;
  for (var i = 0; i < list.length; i++) {
    var parts = String(list[i].number).split('-');
    var n = parseInt(parts[parts.length - 1], 10);
    if (!isNaN(n) && n > max) max = n;
  }
  var ymd = Utilities.formatDate(new Date(), 'Africa/Cairo', 'yyMMdd');
  return 'AL-' + ymd + '-' + (max + 1);
}

function dbCreate(site, data) {
  var number;
  var row = {
    createdAt: today_(), name: String(data.name || '').trim(), phone: String(data.phone || '').trim(),
    type: String(data.type || 'غير محدد').trim(), details: String(data.details || '').trim(),
    status: 'جديد', appointment: '', payRef: '', payStatus: 'لا يوجد', note: '', updatedAt: now_()
  };
  if (backend_() === 'props') {
    var db = propsDb_(site);
    number = nextNumber_(site);
    row.number = number;
    db.requests.push(row);
    propsSave_(site, db);
    return { ok: true, number: number, request: row };
  }
  var sh = sheet_(SH_REQ, HEAD_REQ);
  number = nextNumber_(site);
  row.number = number;
  sh.appendRow([site, number, row.createdAt, row.name, row.phone, row.type, row.details,
    row.status, row.appointment, row.payRef, row.payStatus, row.note, row.updatedAt]);
  var phoneCol = colOf_(sh, C_REQ.phone);
  if (phoneCol) sh.getRange(sh.getLastRow(), phoneCol).setNumberFormat('@').setValue(row.phone);
  return { ok: true, number: number, request: row };
}

function dbUpdate(site, number, fields) {
  if (backend_() === 'props') {
    var db = propsDb_(site);
    for (var i = 0; i < db.requests.length; i++) {
      if (String(db.requests[i].number).toUpperCase() === String(number).toUpperCase()) {
        for (var k in fields) if (Object.prototype.hasOwnProperty.call(fields, k)) db.requests[i][k] = fields[k];
        db.requests[i].updatedAt = now_();
        propsSave_(site, db);
        return true;
      }
    }
    return false;
  }
  var sh = sheet_(SH_REQ, HEAD_REQ);
  var all = rows_(sh);
  var target = null;
  for (var j = 0; j < all.length; j++) {
    if (site_(all[j][C_REQ.site]) === site &&
      text_(all[j][C_REQ.number]).toUpperCase() === String(number).toUpperCase()) {
      target = all[j];
      break;
    }
  }
  if (!target) return false;
  for (var key in fields) {
    if (!Object.prototype.hasOwnProperty.call(fields, key)) continue;
    var col = colOf_(sh, C_REQ[key]);
    if (col) sh.getRange(target._row, col).setValue(fields[key]);
  }
  sh.getRange(target._row, colOf_(sh, C_REQ.updatedAt)).setValue(now_());
  return true;
}

function dbDelete(site, number) {
  var n = String(number == null ? '' : number).trim().toUpperCase();
  if (!n) return false;
  if (backend_() === 'props') {
    var db = propsDb_(site);
    var kept = [];
    for (var i = 0; i < db.requests.length; i++) {
      if (String(db.requests[i].number).toUpperCase() !== n) kept.push(db.requests[i]);
    }
    if (kept.length === db.requests.length) return false;
    PropertiesService.getScriptProperties().deleteProperty(pKey_(site, number));
    db.requests = kept;
    propsSave_(site, db);
    return true;
  }
  var sh = sheet_(SH_REQ, HEAD_REQ);
  var all = rows_(sh);
  for (var j = 0; j < all.length; j++) {
    if (site_(all[j][C_REQ.site]) === site && text_(all[j][C_REQ.number]).toUpperCase() === n) {
      sh.deleteRow(all[j]._row);
      return true;
    }
  }
  return false;
}

function dbAddAppointment(site, appt) {
  if (backend_() === 'props') {
    var db = propsDb_(site);
    db.appointments.push(appt);
    propsSave_(site, db);
    return;
  }
  sheet_(SH_APP, HEAD_APP).appendRow([site, appt.number, appt.name, appt.at, appt.kind, appt.state]);
}

/* ---------- العمليات ---------- */
function create_(site, data) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    return dbCreate(site, data);
  } finally {
    lock.releaseLock();
  }
}

function track_(site, number, phone) {
  var r = dbFind(site, number);
  if (!r || String(r.phone) !== String(phone == null ? '' : phone).trim()) {
    return { ok: false, error: 'مفيش طلب بالرقم والموبايل دول.' };
  }
  return { ok: true, request: r };
}

function pay_(site, number, phone, ref) {
  var r = dbFind(site, number);
  if (!r || String(r.phone) !== String(phone == null ? '' : phone).trim()) {
    return { ok: false, error: 'مفيش طلب بالرقم والموبايل دول.' };
  }
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    dbUpdate(site, r.number, { payRef: String(ref || ''), payStatus: 'بانتظار تأكيد التحويل' });
  } finally {
    lock.releaseLock();
  }
  return { ok: true, request: dbFind(site, r.number) };
}

function list_(site) {
  var data = dbList(site);
  return { ok: true, requests: data.requests, appointments: data.appointments };
}

function admin_(body) {
  var site = site_(body.site);
  var set = settings_(site);
  var expected = set.code || ADMIN_CODE;
  if (String(body.code == null ? '' : body.code) !== expected) {
    return { ok: false, error: 'رمز الدخول غلط.' };
  }
  var op = String(body.op || '');
  if (op === 'list') return list_(site);

  var r = dbFind(site, body.number);
  if (!r) return { ok: false, error: 'الطلب مش موجود.' };

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (op === 'setStatus') {
      dbUpdate(site, r.number, { status: String(body.status || 'جديد') });
    } else if (op === 'setAppointment') {
      var at = String(body.at || '').trim();
      var patch = { appointment: at };
      if (at && r.status === 'جديد') patch.status = 'محدد له ميعاد';
      dbUpdate(site, r.number, patch);
      if (at) {
        dbAddAppointment(site, {
          number: r.number, name: r.name, at: at,
          kind: String(body.kind || 'استشارة في المكتب'), state: 'مؤقت'
        });
      }
    } else if (op === 'confirmPay') {
      dbUpdate(site, r.number, { payStatus: 'مؤكد' });
    } else if (op === 'addNote') {
      dbUpdate(site, r.number, { note: String(body.note || '') });
    } else if (op === 'deleteRequest') {
      dbDelete(site, r.number);
      return list_(site);
    } else {
      return { ok: false, error: 'op غير معروف' };
    }
  } finally {
    lock.releaseLock();
  }
  return list_(site);
}

/* ---------- نقاط الدخول ---------- */
function doPost(e) {
  var body = {};
  try {
    body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
  } catch (err) {
    return out_({ ok: false, error: 'bad json' });
  }
  try {
    var site = site_(body.site);
    var action = String(body.action || '');
    if (action === 'create') return out_(create_(site, body.data || {}));
    if (action === 'track') return out_(track_(site, body.number, body.phone));
    if (action === 'pay') return out_(pay_(site, body.number, body.phone, body.ref));
    if (action === 'admin') return out_(admin_(body));
    return out_({ ok: false, error: 'action غير معروف' });
  } catch (err) {
    return out_({ ok: false, error: String((err && err.message) || err) });
  }
}

function doGet(e) {
  var p = (e && e.parameter) || {};
  var action = String(p.action || 'ping');
  try {
    if (action === 'ping') {
      return out_({ ok: true, service: 'law-office', v: VERSION, store: backend_() });
    }
    if (action === 'list') {
      var site = site_(p.site);
      var set = settings_(site);
      if (String(p.code || '') !== (set.code || ADMIN_CODE)) return out_({ ok: false, error: 'رمز الدخول غلط.' });
      return out_(list_(site));
    }
    return out_({ ok: false, error: 'action غير معروف' });
  } catch (err) {
    return out_({ ok: false, error: String((err && err.message) || err) });
  }
}
