// =====================================================================
// LAW-OFFICE-API v1 — السجل المشترك لطلبات الاستشارة
// نشر واحد بس بيخدم كل نسخ القالب. الموقع بيحفظ الطلبات هنا بدل متصفح الزائر.
//
//   POST {action:'create', site, data:{name,phone,type,details}}
//   POST {action:'track',  site, number, phone}
//   POST {action:'pay',    site, number, phone, ref}
//   POST {action:'admin',  site, code, op:'list'|'setStatus'|'setAppointment'|'confirmPay'|'addNote', ...}
//   GET  ?action=ping            -> {ok:true, service:'law-office', v:1}
//   GET  ?action=list&site=..&code=..
//
// الشيت بيتعمل لوحده أول مرة، وبيتحفظ في Script Properties.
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
  return ss;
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

function findRow_(site, number) {
  var sh = sheet_(SH_REQ, HEAD_REQ);
  var all = rows_(sh);
  var n = String(number == null ? '' : number).trim().toUpperCase();
  for (var i = 0; i < all.length; i++) {
    if (site_(all[i][C_REQ.site]) !== site) continue;
    if (text_(all[i][C_REQ.number]).toUpperCase() === n) return all[i];
  }
  return null;
}

function appointments_(site) {
  var sh = sheet_(SH_APP, HEAD_APP);
  return rows_(sh).filter(function (o) {
    return site_(o['النسخة']) === site;
  }).map(function (o) {
    return {
      number: text_(o['رقم الطلب']), name: text_(o['الاسم']), at: text_(o['الميعاد']),
      kind: text_(o['النوع']), state: text_(o['الحالة'])
    };
  });
}

function settings_(site) {
  var sh = sheet_(SH_SET, HEAD_SET);
  var all = rows_(sh);
  for (var i = 0; i < all.length; i++) {
    if (site_(all[i]['النسخة']) === site) {
      return { name: text_(all[i]['اسم المكتب']), code: text_(all[i]['رمز الدخول']) };
    }
  }
  return { name: '', code: '' };
}

/* ---------- العمليات ---------- */
function create_(site, data) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = sheet_(SH_REQ, HEAD_REQ);
    var mine = rows_(sh).filter(function (o) { return site_(o[C_REQ.site]) === site; });
    var seq = 1000 + mine.length + 1;
    var ymd = Utilities.formatDate(new Date(), 'Africa/Cairo', 'yyMMdd');
    var number = 'AL-' + ymd + '-' + seq;
    var row = {
      createdAt: today_(), name: String(data.name || '').trim(), phone: String(data.phone || '').trim(),
      type: String(data.type || 'غير محدد').trim(), details: String(data.details || '').trim(),
      status: 'جديد', appointment: '', payRef: '', payStatus: 'لا يوجد', note: '', updatedAt: now_()
    };
    sh.appendRow([site, number, row.createdAt, row.name, row.phone, row.type, row.details,
      row.status, row.appointment, row.payRef, row.payStatus, row.note, row.updatedAt]);
    // الهاتف نص مش رقم، عشان الصفر اللي في الأول ما يضيعش
    var phoneCol = colOf_(sh, C_REQ.phone);
    if (phoneCol) sh.getRange(sh.getLastRow(), phoneCol).setNumberFormat('@').setValue(row.phone);
    row.number = number;
    return { ok: true, number: number, request: row };
  } finally {
    lock.releaseLock();
  }
}

function track_(site, number, phone) {
  var r = findRow_(site, number);
  if (!r) return { ok: false, error: 'مفيش طلب بالرقم والموبايل دول.' };
  if (text_(r[C_REQ.phone]) !== String(phone == null ? '' : phone).trim()) {
    return { ok: false, error: 'مفيش طلب بالرقم والموبايل دول.' };
  }
  return { ok: true, request: reqObj_(r) };
}

function pay_(site, number, phone, ref) {
  var r = findRow_(site, number);
  if (!r || text_(r[C_REQ.phone]) !== String(phone == null ? '' : phone).trim()) {
    return { ok: false, error: 'مفيش طلب بالرقم والموبايل دول.' };
  }
  var sh = sheet_(SH_REQ, HEAD_REQ);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    sh.getRange(r._row, colOf_(sh, C_REQ.payRef)).setValue(String(ref || ''));
    sh.getRange(r._row, colOf_(sh, C_REQ.payStatus)).setValue('بانتظار تأكيد التحويل');
    sh.getRange(r._row, colOf_(sh, C_REQ.updatedAt)).setValue(now_());
  } finally {
    lock.releaseLock();
  }
  return { ok: true, request: reqObj_(findRow_(site, number)) };
}

function list_(site) {
  var all = rows_(sheet_(SH_REQ, HEAD_REQ)).filter(function (o) {
    return site_(o[C_REQ.site]) === site;
  }).map(reqObj_);
  all.reverse();
  return { ok: true, requests: all, appointments: appointments_(site) };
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

  var r = findRow_(site, body.number);
  if (!r) return { ok: false, error: 'الطلب مش موجود.' };

  var sh = sheet_(SH_REQ, HEAD_REQ);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (op === 'setStatus') {
      sh.getRange(r._row, colOf_(sh, C_REQ.status)).setValue(String(body.status || 'جديد'));
    } else if (op === 'setAppointment') {
      var at = String(body.at || '').trim();
      sh.getRange(r._row, colOf_(sh, C_REQ.appointment)).setValue(at);
      if (at && text_(r[C_REQ.status]) === 'جديد') {
        sh.getRange(r._row, colOf_(sh, C_REQ.status)).setValue('محدد له ميعاد');
      }
      if (at) {
        sheet_(SH_APP, HEAD_APP).appendRow([site, text_(r[C_REQ.number]), text_(r[C_REQ.name]), at,
          String(body.kind || 'استشارة في المكتب'), 'مؤقت']);
      }
    } else if (op === 'confirmPay') {
      sh.getRange(r._row, colOf_(sh, C_REQ.payStatus)).setValue('مؤكد');
    } else if (op === 'addNote') {
      sh.getRange(r._row, colOf_(sh, C_REQ.note)).setValue(String(body.note || ''));
    } else {
      return { ok: false, error: 'op غير معروف' };
    }
    sh.getRange(r._row, colOf_(sh, C_REQ.updatedAt)).setValue(now_());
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
    if (action === 'ping') return out_({ ok: true, service: 'law-office', v: VERSION });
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
