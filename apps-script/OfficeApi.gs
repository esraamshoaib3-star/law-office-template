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
// كل صف فيه عمود «النسخة» (site) — هذا ما يفصل بيانات كل نسخة عن الأخرى.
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
  migrateProps_(ss);   // إذا كانت هناك بيانات محفوظة في خصائص السكريبت، ننقلها إلى الشيت مرة واحدة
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

/* ---------- مخزن مستندات بسيط: قضايا، جلسات، حسابات الموكلين، الجلسات المفتوحة ---------- */
var SH_DOC = 'البيانات';
var HEAD_DOC = ['النسخة', 'النوع', 'المعرّف', 'JSON'];

function dKey_(site, type, id) { return 'D:' + site + ':' + type + ':' + id; }
function dIdx_(site, type) { return 'DI:' + site + ':' + type; }

function docList(site, type) {
  var out = [];
  if (backend_() === 'props') {
    var props = PropertiesService.getScriptProperties();
    var ids = [];
    try { ids = JSON.parse(props.getProperty(dIdx_(site, type)) || '[]'); } catch (e) { ids = []; }
    for (var i = 0; i < ids.length; i++) {
      var raw = props.getProperty(dKey_(site, type, ids[i]));
      if (!raw) continue;
      try { out.push(JSON.parse(raw)); } catch (e2) {}
    }
    return out;
  }
  var sh = sheet_(SH_DOC, HEAD_DOC);
  var all = rows_(sh);
  for (var j = 0; j < all.length; j++) {
    if (site_(all[j]['النسخة']) !== site) continue;
    if (String(all[j]['النوع']) !== type) continue;
    try { out.push(JSON.parse(String(all[j]['JSON']))); } catch (e3) {}
  }
  return out;
}

function docGet(site, type, id) {
  var list = docList(site, type);
  for (var i = 0; i < list.length; i++) if (String(list[i].id) === String(id)) return list[i];
  return null;
}

function docPut(site, type, doc) {
  if (backend_() === 'props') {
    var props = PropertiesService.getScriptProperties();
    props.setProperty(dKey_(site, type, doc.id), JSON.stringify(doc));
    var ids = [];
    try { ids = JSON.parse(props.getProperty(dIdx_(site, type)) || '[]'); } catch (e) { ids = []; }
    if (ids.indexOf(doc.id) < 0) { ids.push(doc.id); props.setProperty(dIdx_(site, type), JSON.stringify(ids)); }
    return doc;
  }
  var sh = sheet_(SH_DOC, HEAD_DOC);
  var all = rows_(sh);
  for (var i = 0; i < all.length; i++) {
    if (site_(all[i]['النسخة']) === site && String(all[i]['النوع']) === type &&
      String(all[i]['المعرّف']) === String(doc.id)) {
      sh.getRange(all[i]._row, 4).setValue(JSON.stringify(doc));
      return doc;
    }
  }
  sh.appendRow([site, type, String(doc.id), JSON.stringify(doc)]);
  return doc;
}

function docDelete(site, type, id) {
  if (backend_() === 'props') {
    var props = PropertiesService.getScriptProperties();
    props.deleteProperty(dKey_(site, type, id));
    var ids = [];
    try { ids = JSON.parse(props.getProperty(dIdx_(site, type)) || '[]'); } catch (e) { ids = []; }
    var kept = [];
    for (var i = 0; i < ids.length; i++) if (String(ids[i]) !== String(id)) kept.push(ids[i]);
    props.setProperty(dIdx_(site, type), JSON.stringify(kept));
    return true;
  }
  var sh = sheet_(SH_DOC, HEAD_DOC);
  var all = rows_(sh);
  for (var j = 0; j < all.length; j++) {
    if (site_(all[j]['النسخة']) === site && String(all[j]['النوع']) === type &&
      String(all[j]['المعرّف']) === String(id)) {
      sh.deleteRow(all[j]._row);
      return true;
    }
  }
  return false;
}

/* ---------- كلمات السر: تخزين مُهشَّر، ولا تُقرأ تاني ---------- */
function normPhone_(v) {
  var d = String(v == null ? '' : v).replace(/[^\d]/g, '');
  if (d.indexOf('0020') === 0) d = d.slice(4);
  if (d.indexOf('20') === 0 && d.length > 10) d = d.slice(2);
  if (d.length === 10 && d.charAt(0) === '1') d = '0' + d;
  return d;
}
function hex_(bytes) {
  var out = '';
  for (var i = 0; i < bytes.length; i++) {
    var v = (bytes[i] < 0 ? bytes[i] + 256 : bytes[i]).toString(16);
    out += v.length === 1 ? '0' + v : v;
  }
  return out;
}
function hash_(password, salt) {
  return hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(salt) + '|' + String(password)));
}
/* ---------- تخزين كلمات السر ----------
   بدل SHA-256 السريع: PBKDF2-HMAC-SHA256 بعدد تكرارات، ومخزّن في صورة
   iterations:salt:hash. الحسابات القديمة (SHA-256 بملح واحد) لسه بتفتح،
   وبتتحول تلقائيًا للصيغة الجديدة أول دخول ناجح. */
var PBKDF2_ITER = 10000;
var PBKDF2_DKLEN = 32;

function bytes_(str) {
  var s = String(str == null ? '' : str);
  var out = [];
  for (var i = 0; i < s.length; i++) {
    var c = s.charCodeAt(i);
    if (c < 128) out.push(c);
    else if (c < 2048) { out.push(192 | (c >> 6)); out.push(128 | (c & 63)); }
    else { out.push(224 | (c >> 12)); out.push(128 | ((c >> 6) & 63)); out.push(128 | (c & 63)); }
  }
  return out;
}
function unsigned_(arr) {
  var out = [];
  for (var i = 0; i < arr.length; i++) out.push((arr[i] + 256) % 256);
  return out;
}
function signed_(arr) {
  var out = [];
  for (var i = 0; i < arr.length; i++) out.push(arr[i] > 127 ? arr[i] - 256 : arr[i]);
  return out;
}
function hexOf_(arr) {
  var out = '';
  for (var i = 0; i < arr.length; i++) {
    var h = (arr[i] & 255).toString(16);
    out += (h.length < 2 ? '0' + h : h);
  }
  return out;
}
function hmac_(bytesArr, keyArr) {
  return unsigned_(Utilities.computeHmacSha256Signature(signed_(bytesArr), signed_(keyArr)));
}
function pbkdf2Hex_(password, salt, iterations, dkLen) {
  var passBytes = bytes_(password);
  var saltBytes = bytes_(salt);
  var iter = Math.max(1, parseInt(iterations, 10) || PBKDF2_ITER);
  var len = dkLen || PBKDF2_DKLEN;
  var out = [];
  var block = 1;
  while (out.length < len) {
    var first = saltBytes.concat([(block >>> 24) & 255, (block >>> 16) & 255, (block >>> 8) & 255, block & 255]);
    var u = hmac_(first, passBytes);
    var t = u.slice();
    for (var j = 1; j < iter; j++) {
      u = hmac_(u, passBytes);
      for (var k = 0; k < t.length; k++) t[k] = t[k] ^ u[k];
    }
    out = out.concat(t);
    block++;
  }
  return hexOf_(out.slice(0, len));
}

/* بيرجع { ok, needsUpgrade } وبيشتغل مع الصيغة الجديدة والقديمة */
function passVerify_(doc, password) {
  var stored = String((doc && doc.hash) || '');
  var pass = String(password == null ? '' : password);
  var m = /^(\d+):([^:]*):([0-9a-f]+)$/.exec(stored);
  if (m) {
    var iter = parseInt(m[1], 10);
    var salt = m[2];
    var expected = m[3];
    if (!iter || iter < 1 || iter > 500000) return { ok: false, needsUpgrade: false };
    var got = pbkdf2Hex_(pass, salt, iter, Math.floor(expected.length / 2));
    return { ok: got === expected, needsUpgrade: iter < PBKDF2_ITER };
  }
  /* الصيغة القديمة: SHA-256(salt|password) */
  return { ok: hash_(pass, doc && doc.salt) === stored, needsUpgrade: true };
}

function passSet_(doc, password) {
  var salt = newSalt_();
  doc.salt = '';
  doc.hash = PBKDF2_ITER + ':' + salt + ':' + pbkdf2Hex_(password, salt, PBKDF2_ITER, PBKDF2_DKLEN);
  doc.alg = 'pbkdf2-sha256';
  doc.hashAt = now_();
  return doc;
}

function newSalt_() { return Utilities.getUuid().replace(/-/g, ''); }
function newToken_() { return Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, ''); }

/* مدة الجلسات: المكتب 30 يوم، الفريق والموكلين 7 أيام، وبتتجدد مع الاستخدام
   (لما يفضل أقل من نص المدة، بنمددها تاني). الخروج بيمسح التوكن. */
var OWNER_SESSION_DAYS = 30;
var STAFF_SESSION_DAYS = 7;
var CLIENT_SESSION_DAYS = 7;
var DAY_MS = 86400000;

function renewSession_(site, type, sess, days) {
  if (!sess) return sess;
  var now = new Date().getTime();
  var full = days * DAY_MS;
  if (Number(sess.exp || 0) - now > full / 2) return sess;
  sess.exp = now + full;
  try { docPut(site, type, sess); } catch (e) {}
  return sess;
}

function clientLogin_(site, phone, password) {
  var p = normPhone_(phone);
  var pass = String(password == null ? '' : password);
  var doc = p ? docGet(site, 'client', p) : null;
  if (!doc) {
    // نفس الحساب ونفس الرسالة، عشان ما نسرّبش إذا كان الرقم موجود
    hash_(pass, 'unknown-phone-salt');
    return { ok: false, error: 'رقم الموبايل أو كلمة السر غير صحيح.' };
  }
  var vClient = passVerify_(doc, pass);
  if (!vClient.ok) {
    return { ok: false, error: 'رقم الموبايل أو كلمة السر غير صحيح.' };
  }
  if (vClient.needsUpgrade) {
    /* ترقية تلقائية للصيغة الأقوى أول دخول ناجح */
    passSet_(doc, pass);
    docPut(site, 'client', doc);
  }
  var token = newToken_();
  var exp = new Date().getTime() + CLIENT_SESSION_DAYS * DAY_MS;
  docPut(site, 'session', { id: token, phone: p, exp: exp });
  return { ok: true, token: token, name: doc.name || '', phone: p };
}

function clientSession_(site, token) {
  var t = String(token == null ? '' : token);
  if (!t) return null;
  var s = docGet(site, 'session', t);
  if (!s) return null;
  if (Number(s.exp) < new Date().getTime()) {
    docDelete(site, 'session', t);
    return null;
  }
  return renewSession_(site, 'session', s, CLIENT_SESSION_DAYS);
}

function clientData_(site, token) {
  var s = clientSession_(site, token);
  if (!s) return { ok: false, code: 'AUTH', error: 'انتهت الجلسة. سجّل الدخول مرة أخرى.' };
  var phone = normPhone_(s.phone);
  var me = docGet(site, 'client', phone) || { name: '' };
  var requests = dbList(site).requests.filter(function (r) {
    return normPhone_(r.phone) === phone;
  });
  var cases = docList(site, 'case').filter(function (c) { return normPhone_(c.phone) === phone; });
  /* الاسم: من حساب العميل، وإلا من أول قضية أو طلب على نفس الرقم */
  var displayName = String(me.name || '').trim();
  if (!displayName) {
    for (var ci = 0; ci < cases.length && !displayName; ci++) displayName = String(cases[ci].name || '').trim();
    for (var ri = 0; ri < requests.length && !displayName; ri++) displayName = String(requests[ri].name || '').trim();
  }
  var hearings = docList(site, 'hearing');
  var out = cases.map(function (c) {
    var mine = hearings.filter(function (h) { return String(h.caseId) === String(c.id); });
    mine.sort(function (a, b) { return String(a.date + ' ' + a.time).localeCompare(String(b.date + ' ' + b.time)); });
    var copy = {};
    for (var k in c) if (Object.prototype.hasOwnProperty.call(c, k)) copy[k] = c[k];
    /* بوابة الموكلين بتشوف مواعيد الجلسات بس: مفيش قرارات ولا ملاحظات داخلية ولا مرفقات
       ولا أي بيانات فريق. القرارات والمرفقات للمكتب بس. */
    copy.hearings = mine.map(function (h) {
      return { id: h.id, caseId: h.caseId, date: h.date, time: h.time || '',
               court: h.court || '', caseNo: h.caseNo || '', type: h.type || 'جلسة' };
    });
    return copy;
  });
  /* بوابة الموكلين مابترجعش أي حاجة عن الفلوس: الحسابات في لوحة المكتب بس.
     الحساب بيتشال من الرد نفسه، مش من العرض، فالبيانات مش بتوصل لمتصفح العميل. */
  return {
    ok: true, client: { name: displayName, phone: phone },
    requests: requests, cases: out
  };
}

/* ---------- حسابات الموكلين: كل الحسابات بالقروش (أعداد صحيحة) ---------- */
function toP_(v) {
  var raw = String(v == null ? '' : v).trim();
  if (!raw || raw.indexOf('-') >= 0 || !/[\d]/.test(raw)) return null;
  var s = raw.replace(/[^\d.]/g, '');
  if (!s) return null;
  var parts = s.split('.');
  var egp = parts[0] === '' ? '0' : parts[0];
  var frac = (parts[1] || '');
  frac = frac.slice(0, 2);
  while (frac.length < 2) frac += '0';
  var whole = parseInt(egp, 10);
  var cents = parseInt(frac, 10);
  if (isNaN(whole) || isNaN(cents)) return null;
  return whole * 100 + cents;
}

function accountOf_(site, phone) {
  return docGet(site, 'account', normPhone_(phone)) || { id: normPhone_(phone), phone: normPhone_(phone), fee: 0, updatedAt: '' };
}

function paymentsOf_(site, phone) {
  var p = normPhone_(phone);
  return docList(site, 'payment').filter(function (x) { return normPhone_(x.phone) === p; })
    .sort(function (a, b) { return String(a.date + ' ' + a.createdAt).localeCompare(String(b.date + ' ' + b.createdAt)); });
}

function accountSummary_(site, phone) {
  var p = normPhone_(phone);
  var acc = accountOf_(site, p);
  var fee = parseInt(acc.fee, 10) || 0;
  var pays = paymentsOf_(site, p);
  var paid = 0;
  for (var i = 0; i < pays.length; i++) paid += parseInt(pays[i].amount, 10) || 0;
  return { phone: p, fee: fee, paid: paid, balance: fee - paid, payments: pays, updatedAt: acc.updatedAt || '' };
}

function accountsAll_(site) {
  var phones = {};
  docList(site, 'account').forEach(function (a) { phones[normPhone_(a.phone)] = true; });
  docList(site, 'payment').forEach(function (p) { phones[normPhone_(p.phone)] = true; });
  var out = [];
  var totals = { fee: 0, paid: 0, balance: 0 };
  for (var ph in phones) {
    if (!Object.prototype.hasOwnProperty.call(phones, ph)) continue;
    var s2 = accountSummary_(site, ph);
    out.push(s2);
    totals.fee += s2.fee;
    totals.paid += s2.paid;
    totals.balance += s2.balance;
  }
  return { accounts: out, totals: totals };
}

function setFee_(site, body) {
  var phone = normPhone_(body.phone);
  if (!phone) return { ok: false, error: 'رقم الموبايل مطلوب.' };
  var fee = toP_(body.feeEgp);
  if (fee === null || fee < 0) return { ok: false, error: 'اكتب مبلغ الرسوم صح.' };
  var acc = accountOf_(site, phone);
  acc.fee = fee;
  acc.updatedAt = now_();
  docPut(site, 'account', acc);
  return { ok: true };
}

function addPayment_(site, body) {
  var phone = normPhone_(body.phone);
  if (!phone) return { ok: false, error: 'رقم الموبايل مطلوب.' };
  var amount = toP_(body.amountEgp);
  if (amount === null || amount <= 0) return { ok: false, error: 'اكتب مبلغ الدفعة صح.' };
  var date = String(body.date || '').trim() || today_();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) return { ok: false, error: 'تاريخ الدفعة لازم يكون YYYY-MM-DD.' };
  var pay = {
    id: nextId_('P'),
    phone: phone,
    kind: 'payment',
    amount: amount,
    date: date,
    method: String(body.method || 'كاش').trim(),
    note: String(body.note || '').trim(),
    by: String(body.by || 'المكتب').trim(),
    createdAt: now_()
  };
  docPut(site, 'payment', pay);
  return { ok: true, payment: pay };
}

function reversePayment_(site, body) {
  var phone = normPhone_(body.phone);
  var id = String(body.paymentId || '').trim();
  if (!phone || !id) return { ok: false, error: 'الدفعة غير محددة.' };
  var original = docGet(site, 'payment', id);
  if (!original || normPhone_(original.phone) !== phone) return { ok: false, error: 'الدفعة غير موجودة.' };
  if (String(original.kind) !== 'payment') return { ok: false, error: 'ينفع نعكس دفعة أصلية بس.' };
  var existing = docList(site, 'payment').filter(function (p) { return String(p.reverses) === id; });
  if (existing.length) return { ok: false, error: 'تم عكس هذه الدفعة سابقًا.' };
  var rev = {
    id: nextId_('R'),
    phone: phone,
    kind: 'reversal',
    reverses: id,
    amount: -Math.abs(parseInt(original.amount, 10) || 0),
    date: today_(),
    method: String(original.method || ''),
    note: String(body.note || 'عكس دفعة'),
    by: String(body.by || 'المكتب').trim(),
    createdAt: now_()
  };
  docPut(site, 'payment', rev);
  return { ok: true, reversal: rev };
}

/* ---------- قضايا وجلسات ---------- */
function nextId_(prefix) {
  return prefix + '-' + Utilities.formatDate(new Date(), 'Africa/Cairo', 'yyMMddHHmmss') + '-' + Math.floor(Math.random() * 900 + 100);
}

function saveCase_(site, body) {
  var id = String(body.id || '').trim() || nextId_('C');
  var existing = docGet(site, 'case', id) || {};
  var doc = {
    id: id,
    phone: normPhone_(body.phone || existing.phone || ''),
    name: String(body.name || existing.name || '').trim(),
    title: String(body.title || existing.title || '').trim(),
    opponent: String(body.opponent == null ? (existing.opponent || '') : body.opponent).trim(),
    filedAt: String(body.filedAt == null ? (existing.filedAt || '') : body.filedAt).trim(),
    court: String(body.court || existing.court || '').trim(),
    caseNo: String(body.caseNo || existing.caseNo || '').trim(),
    type: String(body.type || existing.type || '').trim(),
    status: String(body.status || existing.status || 'قيد النظر').trim(),
    note: String(body.note == null ? (existing.note || '') : body.note).trim(),
    assignedTo: String(body.assignedTo == null ? (existing.assignedTo || '') : body.assignedTo).trim(),
    log: existing.log || [],
    createdAt: existing.createdAt || now_(),
    updatedAt: now_()
  };
  if (!doc.phone || !doc.title) return { ok: false, error: 'لازم رقم موبايل العميل وموضوع القضية.' };
  if (doc.assignedTo && String(doc.assignedTo) !== String(existing.assignedTo || '') && !staffById_(site, doc.assignedTo)) {
    return { ok: false, error: 'هذا الشخص غير موجود.' };
  }
  docPut(site, 'case', doc);
  return { ok: true, case: doc };
}

function saveHearing_(site, body) {
  var id = String(body.id || '').trim() || nextId_('H');
  var existing = docGet(site, 'hearing', id) || {};
  var doc = {
    id: id,
    caseId: String(body.caseId || existing.caseId || '').trim(),
    date: String(body.date || existing.date || '').trim(),
    time: String(body.time || existing.time || '').trim(),
    court: String(body.court || existing.court || '').trim(),
    caseNo: String(body.caseNo || existing.caseNo || '').trim(),
    type: String(body.type || existing.type || 'جلسة').trim(),
    roll: String(body.roll == null ? (existing.roll || '') : body.roll).trim(),
    decision: String(body.decision == null ? (existing.decision || '') : body.decision).trim(),
    nextDate: String(body.nextDate == null ? (existing.nextDate || '') : body.nextDate).trim(),
    note: String(body.note == null ? (existing.note || '') : body.note).trim(),
    assignedTo: String(body.assignedTo == null ? (existing.assignedTo || '') : body.assignedTo).trim(),
    createdAt: existing.createdAt || now_(),
    updatedAt: now_()
  };
  if (!doc.caseId || !doc.date) return { ok: false, error: 'لازم القضية وتاريخ الجلسة.' };
  if (doc.nextDate && !/^\d{4}-\d{2}-\d{2}$/.test(doc.nextDate)) return { ok: false, error: 'تاريخ الجلسة التالية لازم يكون YYYY-MM-DD.' };
  if (doc.nextDate && String(doc.nextDate) < String(doc.date)) return { ok: false, error: 'تاريخ الجلسة التالية لا يسبق تاريخ الجلسة نفسها.' };
  if (!docGet(site, 'case', doc.caseId)) return { ok: false, error: 'القضية غير موجودة.' };
  docPut(site, 'hearing', doc);
  return { ok: true, hearing: doc };
}

/* ---------- البيانات التجريبية ----------
   كل حاجة اتسجلت قبل ما حساب المكتب يتعمل هي بيانات عرض/تجريب. بنستخدم وقت
   إنشاء الحساب كعلامة، فمش بنلمس أي حاجة المكتب بيسجلها بعد كده.
   حساب المكتب نفسه وإعداداته (التذكير والتنبيهات) مابيتلمسوش. */
function demoPreview_(site) {
  var o = ownerGet_(site);
  var cutoff = o ? String(o.setAt || '') : '';
  if (!cutoff) return { ok: false, error: 'لا يوجد حساب مكتب بعد، فلا توجد علامة تميز البيانات التجريبية.' };
  function before_(t) { return !t || String(t) < cutoff; }
  var items = { clients: [], cases: [], hearings: [], deadlines: [], documents: [], expenses: [], payments: [], requests: [], staff: [], activity: [], events: [] };
  docList(site, 'client').forEach(function (c) { if (before_(c.setAt || c.createdAt)) items.clients.push({ phone: c.phone, name: c.name || '' }); });
  docList(site, 'case').forEach(function (c) { if (before_(c.createdAt)) items.cases.push({ title: c.title || '', name: c.name || '', phone: c.phone || '' }); });
  docList(site, 'hearing').forEach(function (h) { if (before_(h.createdAt)) items.hearings.push({ date: h.date || '', time: h.time || '', caseId: h.caseId || '' }); });
  docList(site, 'deadline').forEach(function (d) { if (before_(d.createdAt)) items.deadlines.push({ title: d.title || '', date: d.date || '' }); });
  docList(site, 'document').forEach(function (f) { if (before_(f.at)) items.documents.push({ name: f.name || '' }); });
  docList(site, 'expense').forEach(function (e) { if (before_(e.at)) items.expenses.push({ category: e.category || '', amount: e.amount || 0 }); });
  docList(site, 'payment').forEach(function (p) { if (before_(p.createdAt)) items.payments.push({ phone: p.phone || '', amount: p.amount || 0 }); });
  docList(site, 'staff').forEach(function (st) { if (before_(st.createdAt)) items.staff.push({ name: st.name || '', phone: st.phone || '', role: st.role || '' }); });
  docList(site, 'stafflog').forEach(function (l) { if (before_(l.at)) items.activity.push({ text: l.text || '', at: l.at || '' }); });
  docList(site, 'event').forEach(function (e) { if (before_(e.at)) items.events.push({ title: e.title || '', at: e.at || '' }); });
  dbList(site).requests.forEach(function (r) { if (before_(r.updatedAt || r.createdAt)) items.requests.push({ number: r.number, name: r.name || '', phone: r.phone || '' }); });
  var counts = {};
  Object.keys(items).forEach(function (k) { counts[k] = items[k].length; });
  var total = 0;
  Object.keys(counts).forEach(function (k) { total += counts[k]; });
  return { ok: true, cutoff: cutoff, counts: counts, total: total, items: items };
}

function demoWipe_(site) {
  var pv = demoPreview_(site);
  if (!pv.ok) return pv;
  var removed = { clients: 0, cases: 0, hearings: 0, deadlines: 0, documents: 0, expenses: 0, payments: 0, requests: 0, staff: 0, activity: 0, events: 0 };
  docList(site, 'document').forEach(function (f) {
    if (!f.at || String(f.at) < pv.cutoff) { docDelete_(site, { id: f.id }); removed.documents++; }
  });
  docList(site, 'payment').forEach(function (p) { if (!p.createdAt || String(p.createdAt) < pv.cutoff) { docDelete(site, 'payment', p.id); removed.payments++; } });
  docList(site, 'expense').forEach(function (e) { if (!e.at || String(e.at) < pv.cutoff) { docDelete(site, 'expense', e.id); removed.expenses++; } });
  docList(site, 'deadline').forEach(function (d) { if (!d.createdAt || String(d.createdAt) < pv.cutoff) { docDelete(site, 'deadline', d.id); removed.deadlines++; } });
  docList(site, 'hearing').forEach(function (h) { if (!h.createdAt || String(h.createdAt) < pv.cutoff) { docDelete(site, 'hearing', h.id); removed.hearings++; } });
  docList(site, 'case').forEach(function (c) { if (!c.createdAt || String(c.createdAt) < pv.cutoff) { docDelete(site, 'case', c.id); removed.cases++; } });
  docList(site, 'client').forEach(function (c) {
    if (!(c.setAt || c.createdAt) || String(c.setAt || c.createdAt) < pv.cutoff) { docDelete(site, 'client', c.phone); removed.clients++; }
  });
  docList(site, 'staff').forEach(function (st) {
    if (!st.createdAt || String(st.createdAt) < pv.cutoff) {
      docList(site, 'staffsession').forEach(function (sess) { if (String(sess.staffId) === String(st.id)) docDelete(site, 'staffsession', sess.id); });
      docDelete(site, 'staff', st.id); removed.staff++;
    }
  });
  docList(site, 'stafflog').forEach(function (l) { if (!l.at || String(l.at) < pv.cutoff) { docDelete(site, 'stafflog', l.id); removed.activity++; } });
  docList(site, 'event').forEach(function (e) { if (!e.at || String(e.at) < pv.cutoff) { docDelete(site, 'event', e.id); removed.events++; } });
  dbList(site).requests.forEach(function (r) {
    if (!(r.updatedAt || r.createdAt) || String(r.updatedAt || r.createdAt) < pv.cutoff) { dbDelete(site, r.number); removed.requests++; }
  });
  return { ok: true, cutoff: pv.cutoff, removed: removed };
}

/* ---------- مصاريف المكتب ----------
   كل مصروف سطر ثابت بالمليم: تاريخ، بند، مبلغ، طريقة دفع، ملاحظة.
   مفيش تعديل على المبلغ بعد التسجيل — الغلط بيتشال ويتكتب من جديد، والسجل بيفضل واضح.
   المصاريف للمالك بس، ومابتخرجش للفريق ولا للبوابة. */
function expensesList_(site) {
  return docList(site, 'expense').sort(function (a, b) {
    return String(b.date + b.at).localeCompare(String(a.date + a.at));
  });
}

function expensesTotals_(site) {
  var list = expensesList_(site);
  var month = today_().slice(0, 7);
  var total = 0, thisMonth = 0;
  list.forEach(function (e) {
    total += Number(e.amount || 0);
    if (String(e.date).slice(0, 7) === month) thisMonth += Number(e.amount || 0);
  });
  return { total: total, month: thisMonth, count: list.length };
}

function expenseSave_(site, body) {
  var amount = toP_(body.amountEgp);
  if (amount === null || amount <= 0) return { ok: false, error: 'اكتب مبلغ المصروف صح.' };
  var date = String(body.date || '').trim() || today_();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) return { ok: false, error: 'تاريخ المصروف لازم يكون YYYY-MM-DD.' };
  var category = String(body.category || '').trim();
  if (!category) return { ok: false, error: 'اختار بند المصروف.' };
  var doc = {
    id: nextId_('E'), date: date, category: category, amount: amount,
    method: String(body.method || 'كاش').trim(),
    note: String(body.note || '').trim(),
    by: String(body.by || 'المكتب').trim(),
    at: now_()
  };
  docPut(site, 'expense', doc);
  return { ok: true, expense: doc };
}

function expenseDelete_(site, body) {
  var rec = docGet(site, 'expense', body.id);
  if (!rec) return { ok: false, error: 'المصروف غير موجود.' };
  docDelete(site, 'expense', body.id);
  return { ok: true };
}

/* ---------- مستندات القضايا (درايف المكتب) ----------
   الملف نفسه بيتحفظ في فولدر على درايف المكتب، والسجل بيحتفظ بالبيانات الوصفية بس
   (الاسم والنوع والحجم ومين رفعه وامتى). التنزيل بيرجع الملف من درايف.
   الفولدر بيتعمل أول مرة لوحده، ولو صلاحية درايف مش ممنوحة بنرجع رسالة واضحة. */
var DOC_FOLDER_PREFIX = 'مستندات المكتب — ';

function docsFolderId_(site) {
  var meta = docGet(site, 'docmeta', 'main') || {};
  if (meta.folderId) {
    try { DriveApp.getFolderById(meta.folderId); return meta.folderId; } catch (e) {}
  }
  var name = DOC_FOLDER_PREFIX + String(site).slice(0, 60);
  var it = DriveApp.getFoldersByName(name);
  var folder = it.hasNext() ? it.next() : DriveApp.createFolder(name);
  meta.folderId = folder.getId();
  meta.createdAt = meta.createdAt || now_();
  docPut(site, 'docmeta', meta);
  return meta.folderId;
}

function docsOf_(site, caseId) {
  return docList(site, 'document').filter(function (d) {
    return !caseId || String(d.caseId) === String(caseId);
  }).sort(function (a, b) { return String(b.at).localeCompare(String(a.at)); })
    .map(function (d) {
      return { id: d.id, caseId: d.caseId, hearingId: d.hearingId || '', name: d.name, mime: d.mime, size: d.size,
               at: d.at, by: d.by, note: d.note || '' };
    });
}

function docUpload_(site, body) {
  var caseId = String(body.caseId || '').trim();
  var name = String(body.name || '').trim();
  var mime = String(body.mime || 'application/octet-stream').trim();
  var data = String(body.data || '');
  if (!caseId || !docGet(site, 'case', caseId)) return { ok: false, error: 'اختر القضية أولًا.' };
  if (!name) return { ok: false, error: 'اسم الملف مطلوب.' };
  if (!data) return { ok: false, error: 'الملف فارغ أو غير قابل للقراءة.' };
  var bytes;
  try { bytes = Utilities.base64Decode(data); } catch (e) { return { ok: false, error: 'الملف غير قابل للقراءة.' }; }
  var size = bytes.length;
  if (size > 10 * 1024 * 1024) return { ok: false, error: 'أقصى حجم للملف 10 ميجا.' };
  var id = nextId_('F');
  try {
    var folder = DriveApp.getFolderById(docsFolderId_(site));
    var blob = Utilities.newBlob(bytes, mime, name);
    var file = folder.createFile(blob);
    var rec = {
      id: id, caseId: caseId, hearingId: String(body.hearingId || ''), name: name, mime: mime, size: size,
      driveId: file.getId(), at: now_(), by: String(body.by || ''), note: String(body.note || '')
    };
    docPut(site, 'document', rec);
    return { ok: true, document: { id: rec.id, caseId: rec.caseId, name: rec.name, mime: rec.mime, size: rec.size, at: rec.at, by: rec.by, note: rec.note } };
  } catch (err) {
    return {
      ok: false, needsPerm: true,
      error: 'رفع المستندات يحتاج صلاحية درايف من جوجل. ' + String((err && err.message) || err)
    };
  }
}

function docDownload_(site, body) {
  var rec = docGet(site, 'document', body.id);
  if (!rec) return { ok: false, error: 'المستند غير موجود.' };
  try {
    var file = DriveApp.getFileById(rec.driveId);
    var blob = file.getBlob();
    return { ok: true, name: rec.name, mime: rec.mime, data: Utilities.base64Encode(blob.getBytes()) };
  } catch (err) {
    return { ok: false, needsPerm: true, error: 'تنزيل المستند يحتاج صلاحية درايف من جوجل. ' + String((err && err.message) || err) };
  }
}

function docDelete_(site, body) {
  var rec = docGet(site, 'document', body.id);
  if (!rec) return { ok: false, error: 'المستند غير موجود.' };
  try { DriveApp.getFileById(rec.driveId).setTrashed(true); } catch (e) {}
  docDelete(site, 'document', body.id);
  return { ok: true };
}

/* ---------- المواعيد القانونية (آجال الاستئناف والطعن والتسليم) ----------
   ميعاد بيتسجل بتاريخ، وبيتبع قضية أو يكون ميعاد للمكتب، وبيتقفل لما يخلص.
   بيظهر في الأجندة وفي الطباعة وفي ملخص الإيميل الصباحي. */
function saveDeadline_(site, body) {
  var id = String(body.id || '').trim() || nextId_('D');
  var existing = docGet(site, 'deadline', id) || {};
  var doc = {
    id: id,
    caseId: String(body.caseId == null ? (existing.caseId || '') : body.caseId).trim(),
    title: String(body.title || existing.title || '').trim(),
    kind: String(body.kind || existing.kind || 'ميعاد قانوني').trim(),
    date: String(body.date || existing.date || '').trim(),
    time: String(body.time == null ? (existing.time || '') : body.time).trim(),
    note: String(body.note == null ? (existing.note || '') : body.note).trim(),
    assignedTo: String(body.assignedTo == null ? (existing.assignedTo || '') : body.assignedTo).trim(),
    done: body.done == null ? !!existing.done : !!body.done,
    doneAt: existing.doneAt || '',
    createdAt: existing.createdAt || now_(),
    updatedAt: now_()
  };
  if (!doc.title) return { ok: false, error: 'اكتب عنوان الميعاد.' };
  if (!doc.date) return { ok: false, error: 'لازم تاريخ الميعاد.' };
  if (doc.caseId && !docGet(site, 'case', doc.caseId)) return { ok: false, error: 'القضية غير موجودة.' };
  if (doc.assignedTo && !staffById_(site, doc.assignedTo)) return { ok: false, error: 'هذا الشخص غير موجود.' };
  if (doc.done) { if (!doc.doneAt) doc.doneAt = now_(); } else { doc.doneAt = ''; }
  docPut(site, 'deadline', doc);
  return { ok: true, deadline: doc };
}

/* ---------- الموكلون في اللوحة ---------- */
function clients_(site) {
  var map = {};
  function touch(phone, name) {
    var p = normPhone_(phone);
    if (!p) return null;
    if (!map[p]) map[p] = { phone: p, name: '', cases: 0, requests: 0, hasPassword: false, nextHearing: '' };
    if (name && !map[p].name) map[p].name = String(name).trim();
    return map[p];
  }
  dbList(site).requests.forEach(function (r) {
    var c = touch(r.phone, r.name);
    if (c) c.requests++;
  });
  docList(site, 'case').forEach(function (c) {
    var row = touch(c.phone, c.name);
    if (row) row.cases++;
  });
  docList(site, 'client').forEach(function (cl) {
    var row = touch(cl.phone, cl.name);
    if (row) row.hasPassword = !!cl.hash;
  });
  var hearings = docList(site, 'hearing');
  var cases = docList(site, 'case');
  hearings.forEach(function (h) {
    var parent = null;
    for (var i = 0; i < cases.length; i++) if (String(cases[i].id) === String(h.caseId)) parent = cases[i];
    if (!parent) return;
    var row = map[normPhone_(parent.phone)];
    if (!row) return;
    var at = String(h.date + ' ' + (h.time || '00:00'));
    if (!row.nextHearing || at < row.nextHearing) {
      if (at >= today_()) row.nextHearing = at;
    }
  });
  var out = [];
  for (var k in map) if (Object.prototype.hasOwnProperty.call(map, k)) out.push(map[k]);
  out.sort(function (a, b) { return String(a.name).localeCompare(String(b.name), 'ar'); });
  return out;
}

function fullList_(site) {
  var base = list_(site);
  base.cases = docList(site, 'case');
  base.hearings = docList(site, 'hearing');
  base.deadlines = docList(site, 'deadline');
  base.documents = docsOf_(site, '');
  base.expenses = expensesList_(site);
  base.expenseTotals = expensesTotals_(site);
  base.clients = clients_(site);
  base.staff = staffList_(site);
  base.reqAssign = reqAssignMap_(site);
  base.reminder = reminderCfg_(site);
  base.reminderTrigger = reminderTriggerExists_();
  base.staffActivity = staffActivity_(site, 200);
  base.notify = notifyPublic_(site);
  base.events = eventsList_(site, 30);
  var money = accountsAll_(site);
  base.accounts = money.accounts;
  base.totals = money.totals;
  return base;
}

/* ---------- تصدير نسخة كاملة من بيانات المكتب (للمالك فقط) ----------
   بترجع كل السجلات كاملة، وبتشيل أي حقل فيه كلمة سر أو بصمتها قبل ما تطلع. */
function exportClean_(v) {
  if (v == null) return v;
  if (Array.isArray(v)) return v.map(exportClean_);
  if (typeof v === 'object') {
    var o = {};
    for (var k in v) {
      if (!Object.prototype.hasOwnProperty.call(v, k)) continue;
      if (/^(hash|salt|pwh|pws|digest|iter|algo|pwhash|pwsalt)$/i.test(k)) continue;
      o[k] = exportClean_(v[k]);
    }
    return o;
  }
  return v;
}

function exportAll_(site) {
  var base = fullList_(site);
  var office = settings_(site) || {};
  return {
    ok: true,
    exportedAt: now_(),
    site: site,
    office: { name: office.name || '', email: (reminderCfg_(site) || {}).email || '' },
    data: exportClean_({
      requests: base.requests,
      appointments: base.appointments,
      clients: base.clients,
      cases: base.cases,
      hearings: base.hearings,
      deadlines: base.deadlines,
      documents: docsOf_(site, ''),
      expenses: base.expenses,
      expenseTotals: base.expenseTotals,
      staff: base.staff,
      staffActivity: staffActivity_(site, 5000),
      accounts: base.accounts,
      totals: base.totals,
      events: eventsList_(site, 5000)
    })
  };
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
  var res;
  try {
    res = dbCreate(site, data);
  } finally {
    lock.releaseLock();
  }
  /* تنبيه المكتب بطلب جديد — مرة واحدة لكل طلب */
  if (res && res.ok && res.number) {
    emitEvent_(site, 'request.created', res.number, 'طلب جديد من الموقع',
      ['الاسم: ' + (data.name || '—'), 'الموبايل: ' + (data.phone || '—'),
       'النوع: ' + (data.type || '—'), 'رقم الطلب: ' + res.number,
       'التفاصيل: ' + String(data.details || '').slice(0, 140)]);
  }
  return res;
}

function track_(site, number, phone) {
  var r = dbFind(site, number);
  var p = normPhone_(phone);
  if (!r || normPhone_(r.phone) !== p) {
    return { ok: false, error: 'لا يوجد طلب بهذا الرقم والموبايل.' };
  }
  return { ok: true, request: r, hearings: hearingsForPhone_(site, p) };
}

/* جلسات العميل اللي بتظهر جنب تتبع الطلب */
function hearingsForPhone_(site, phone) {
  var cases = docList(site, 'case').filter(function (c) { return normPhone_(c.phone) === normPhone_(phone); });
  var out = [];
  var hearings = docList(site, 'hearing');
  for (var i = 0; i < cases.length; i++) {
    for (var j = 0; j < hearings.length; j++) {
      if (String(hearings[j].caseId) !== String(cases[i].id)) continue;
      out.push({
        id: hearings[j].id, date: hearings[j].date, time: hearings[j].time || '',
        court: hearings[j].court || cases[i].court || '', caseNo: hearings[j].caseNo || cases[i].caseNo || '',
        type: hearings[j].type || 'جلسة', title: cases[i].title
      });
    }
  }
  out.sort(function (a, b) { return String(a.date + ' ' + a.time).localeCompare(String(b.date + ' ' + b.time)); });
  return out;
}

function pay_(site, number, phone, ref) {
  var r = dbFind(site, number);
  if (!r || String(r.phone) !== String(phone == null ? '' : phone).trim()) {
    return { ok: false, error: 'لا يوجد طلب بهذا الرقم والموبايل.' };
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
  var owner = ownerGet_(site);
  var allowed = false;
  if (owner) {
    /* بعد ما حساب المكتب يتعمل: الجلسة بس هي اللي تفتح */
    allowed = !!ownerSession_(site, body.token);
  } else {
    /* قبل إنشاء الحساب، يعمل رمز الإعداد القديم ليضبط المكتب نفسه */
    var set = settings_(site);
    var expected = set.code || ADMIN_CODE;
    allowed = String(body.code == null ? '' : body.code) === expected;
  }
  if (!allowed) {
    return { ok: false, code: 'AUTH', error: owner ? 'انتهت الجلسة. سجّل الدخول مرة أخرى.' : 'رمز الدخول غير صحيح.' };
  }
  var op = String(body.op || '');
  if (op === 'list') return fullList_(site);
  if (op === 'export') return exportAll_(site);

  /* عمليات الموكلين والقضايا والجلسات */
  if (op === 'setClientPassword') {
    var phone = normPhone_(body.phone);
    var pass = String(body.password == null ? '' : body.password);
    if (!phone) return { ok: false, error: 'رقم الموبايل مطلوب.' };
    if (pass.length < 6) return { ok: false, error: 'كلمة السر لازم 6 حروف أو أرقام على الأقل.' };
    var isNewClient = !docGet(site, 'client', phone);
    var doc = docGet(site, 'client', phone) || { id: phone, phone: phone, name: '' };
    passSet_(doc, pass);
    doc.name = String(body.name || doc.name || '').trim();
    doc.setAt = now_();
    docPut(site, 'client', doc);
    if (isNewClient) {
      emitEvent_(site, 'client.created', phone, 'عميل جديد على بوابة الموكلين',
        ['الاسم: ' + (doc.name || '—'), 'الموبايل: ' + phone]);
    }
    return fullList_(site);
  }
  if (op === 'setFee') {
    var resFee = setFee_(site, body);
    return resFee.ok ? fullList_(site) : resFee;
  }
  if (op === 'addPayment') {
    var resPay = addPayment_(site, body);
    return resPay.ok ? fullList_(site) : resPay;
  }
  if (op === 'reversePayment') {
    var resRev = reversePayment_(site, body);
    return resRev.ok ? fullList_(site) : resRev;
  }
  if (op === 'saveCase') {
    var hadCase = docList(site, 'case').some(function (c) { return normPhone_(c.phone) === normPhone_(body.phone); });
    var resCase = saveCase_(site, body);
    if (resCase.ok && !hadCase && !body.id) {
      emitEvent_(site, 'client.created', normPhone_(body.phone), 'عميل جديد في المكتب',
        ['الاسم: ' + (body.name || '—'), 'الموبايل: ' + normPhone_(body.phone), 'القضية: ' + (body.title || '—')]);
    }
    return resCase.ok ? fullList_(site) : resCase;
  }
  if (op === 'deleteCase') {
    docDelete(site, 'case', body.id);
    docList(site, 'hearing').forEach(function (h) {
      if (String(h.caseId) === String(body.id)) docDelete(site, 'hearing', h.id);
    });
    docList(site, 'deadline').forEach(function (d) {
      if (String(d.caseId) === String(body.id)) docDelete(site, 'deadline', d.id);
    });
    docList(site, 'document').forEach(function (f) {
      if (String(f.caseId) === String(body.id)) docDelete_(site, { id: f.id });
    });
    return fullList_(site);
  }
  if (op === 'saveHearing') {
    var resH = saveHearing_(site, body);
    return resH.ok ? fullList_(site) : resH;
  }
  if (op === 'deleteHearing') {
    docDelete(site, 'hearing', body.id);
    return fullList_(site);
  }

  /* البيانات التجريبية */
  if (op === 'demoPreview') return demoPreview_(site);
  if (op === 'demoWipe') {
    var resW = demoWipe_(site);
    if (!resW.ok) return resW;
    var outW = fullList_(site);
    outW.wiped = resW.removed;
    return outW;
  }

  /* مصاريف المكتب */
  if (op === 'expenseSave') {
    var resEx = expenseSave_(site, body);
    return resEx.ok ? fullList_(site) : resEx;
  }
  if (op === 'expenseDelete') {
    var resExD = expenseDelete_(site, body);
    return resExD.ok ? fullList_(site) : resExD;
  }

  /* مستندات القضايا */
  if (op === 'docUpload') {
    var resUp = docUpload_(site, body);
    if (!resUp.ok) return resUp;
    var outUp = fullList_(site);
    outUp.document = resUp.document;
    return outUp;
  }
  if (op === 'docDownload') return docDownload_(site, body);
  if (op === 'docDelete') {
    var resDD = docDelete_(site, body);
    return resDD.ok ? fullList_(site) : resDD;
  }

  /* المواعيد القانونية */
  if (op === 'saveDeadline') {
    var resDl = saveDeadline_(site, body);
    return resDl.ok ? fullList_(site) : resDl;
  }
  if (op === 'deleteDeadline') {
    docDelete(site, 'deadline', body.id);
    return fullList_(site);
  }
  if (op === 'deadlineDone') {
    var dl = docGet(site, 'deadline', body.id);
    if (!dl) return { ok: false, error: 'الميعاد غير موجود.' };
    dl.done = body.done == null ? !dl.done : !!body.done;
    dl.doneAt = dl.done ? now_() : '';
    dl.updatedAt = now_();
    docPut(site, 'deadline', dl);
    return fullList_(site);
  }

  /* ---------- فريق المكتب والإسناد (للمالك بس) ---------- */
  if (op === 'staffSave') {
    var resS = staffSave_(site, body);
    return resS.ok ? fullList_(site) : resS;
  }
  if (op === 'staffPassword') {
    var resSP = staffPassword_(site, body);
    return resSP.ok ? fullList_(site) : resSP;
  }
  if (op === 'staffDelete') {
    var resSD = staffDelete_(site, body);
    return resSD.ok ? fullList_(site) : resSD;
  }
  if (op === 'reminderSave') {
    var resRem = reminderSave_(site, body);
    if (!resRem.ok) return resRem;
    var trig = resRem.reminder.enabled ? ensureDigestTrigger_(resRem.reminder.hour) : { ok: true };
    var outRem = fullList_(site);
    outRem.trigger = trig;
    return outRem;
  }
  if (op === 'notifySave') {
    var resN = notifySave_(site, body);
    if (!resN.ok) return resN;
    var outN = fullList_(site);
    return outN;
  }
  if (op === 'notifyTest') {
    var testEvt = { id: 'test:' + new Date().getTime(), type: 'test', at: now_(), title: 'تنبيه تجربة من سجل المكتب',
      lines: ['هذا تنبيه تجربة للتأكد من أن القناة تعمل.', 'لو وصل، التنبيهات الحقيقية هتوصل بنفس الشكل.'] };
    var dres = notifyDeliver_(site, testEvt);
    var outT = fullList_(site);
    outT.delivery = dres;
    return outT;
  }
  if (op === 'reminderNow') {
    var resNow = sendDigest_(site, { force: true, to: body.email });
    var outNow = fullList_(site);
    outNow.send = resNow;
    return outNow;
  }
  if (op === 'assign') {
    var aKind = String(body.kind || '');
    var aTarget = String(body.staffId || '');
    if (aTarget && !staffById_(site, aTarget)) return { ok: false, error: 'هذا الشخص غير موجود.' };
    if (aKind === 'case') {
      var aCase = docGet(site, 'case', body.id);
      if (!aCase) return { ok: false, error: 'القضية غير موجودة.' };
      aCase.assignedTo = aTarget; aCase.updatedAt = now_();
      docPut(site, 'case', aCase);
      return fullList_(site);
    }
    if (aKind === 'hearing') {
      var aH = docGet(site, 'hearing', body.id);
      if (!aH) return { ok: false, error: 'الجلسة غير موجودة.' };
      aH.assignedTo = aTarget; aH.updatedAt = now_();
      docPut(site, 'hearing', aH);
      return fullList_(site);
    }
    if (aKind === 'request') {
      if (!dbFind(site, body.number)) return { ok: false, error: 'الطلب غير موجود.' };
      setReqAssign_(site, body.number, aTarget);
      return fullList_(site);
    }
    return { ok: false, error: 'نوع الإسناد غير معروف.' };
  }

  var r = dbFind(site, body.number);
  if (!r) return { ok: false, error: 'الطلب غير موجود.' };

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


/* ---------- فريق المكتب: محامون ومساعدون ----------
   كل واحد له حساب بكلمة سر مُهشَّرة بملح خاص بيه. اللي بيوصل لصفحة الفريق
   هو بياناته المسندة له بس. الحسابات والفلوس مبتخرجش من هنا خالص. */
function staffPublic_(s) {
  return {
    id: s.id, name: s.name, phone: s.phone, role: s.role, active: s.active !== false,
    canAssign: !!s.canAssign, hasPassword: !!s.hash, createdAt: s.createdAt, setAt: s.setAt || ''
  };
}

function staffList_(site) {
  var list = docList(site, 'staff').map(staffPublic_);
  list.sort(function (a, b) { return String(a.name).localeCompare(String(b.name), 'ar'); });
  return list;
}

function staffById_(site, id) {
  var list = docList(site, 'staff');
  for (var i = 0; i < list.length; i++) if (String(list[i].id) === String(id)) return list[i];
  return null;
}

function staffByPhone_(site, phone) {
  var p = normPhone_(phone);
  if (!p) return null;
  var list = docList(site, 'staff');
  for (var i = 0; i < list.length; i++) if (normPhone_(list[i].phone) === p) return list[i];
  return null;
}

function staffSave_(site, body) {
  var name = String(body.name || '').trim();
  var phone = normPhone_(body.phone);
  var role = String(body.role || 'assistant');
  if (role !== 'lawyer' && role !== 'assistant') role = 'assistant';
  if (!name) return { ok: false, error: 'اسم المحامي أو المساعد مطلوب.' };
  if (!phone) return { ok: false, error: 'رقم الموبايل مطلوب.' };
  var existing = body.id ? staffById_(site, body.id) : null;
  if (body.id && !existing) return { ok: false, error: 'المحامي أو المساعد غير موجود.' };
  var clash = staffByPhone_(site, phone);
  if (clash && (!existing || String(clash.id) !== String(existing.id))) {
    return { ok: false, error: 'هذا الرقم مستخدم لفرد آخر في المكتب.' };
  }
  var doc = existing || { id: nextId_('S'), createdAt: now_() };
  doc.name = name;
  doc.phone = phone;
  doc.role = role;
  doc.canAssign = !!body.canAssign;
  if (body.active === undefined) { if (!existing) doc.active = true; }
  else doc.active = !!body.active;
  doc.updatedAt = now_();
  docPut(site, 'staff', doc);
  return { ok: true, staff: staffPublic_(doc) };
}

function staffPassword_(site, body) {
  var s = staffById_(site, body.id);
  var pass = String(body.password == null ? '' : body.password);
  if (!s) return { ok: false, error: 'المحامي أو المساعد غير موجود.' };
  if (pass.length < 6) return { ok: false, error: 'كلمة السر لازم 6 حروف أو أرقام على الأقل.' };
  passSet_(s, pass);
  s.setAt = now_();
  docPut(site, 'staff', s);
  return { ok: true };
}

function staffDelete_(site, body) {
  var s = staffById_(site, body.id);
  if (!s) return { ok: false, error: 'المحامي أو المساعد غير موجود.' };
  docDelete(site, 'staff', s.id);
  return { ok: true };
}

function staffLogin_(site, phone, password) {
  var p = normPhone_(phone);
  var pass = String(password == null ? '' : password);
  var s = p ? staffByPhone_(site, p) : null;
  if (!s || s.active === false || !s.hash) {
    hash_(pass, 'unknown-staff-salt');   /* نفس التكلفة ونفس الرسالة */
    return { ok: false, error: 'رقم الموبايل أو كلمة السر غير صحيح.' };
  }
  var vStaff = passVerify_(s, pass);
  if (!vStaff.ok) return { ok: false, error: 'رقم الموبايل أو كلمة السر غير صحيح.' };
  if (vStaff.needsUpgrade) { passSet_(s, pass); docPut(site, 'staff', s); }
  var token = newToken_();
  docPut(site, 'staffsession', { id: token, staffId: s.id, exp: new Date().getTime() + STAFF_SESSION_DAYS * DAY_MS });
  return { ok: true, token: token, name: s.name || '', role: s.role || 'assistant', canAssign: !!s.canAssign };
}

function staffSession_(site, token) {
  var t = String(token == null ? '' : token);
  if (!t) return null;
  var sess = docGet(site, 'staffsession', t);
  if (!sess) return null;
  if (Number(sess.exp) < new Date().getTime()) { docDelete(site, 'staffsession', t); return null; }
  var s = staffById_(site, sess.staffId);
  if (!s || s.active === false) return null;
  renewSession_(site, 'staffsession', sess, STAFF_SESSION_DAYS);
  return s;
}

/* إسناد الطلبات بيتحفظ كمستند لوحده عشان يشتغل في الوضعين (خصائص أو شيت) */
function reqAssignMap_(site) {
  var map = {};
  docList(site, 'reqassign').forEach(function (r) { if (r.id) map[String(r.id).toUpperCase()] = String(r.staffId || ''); });
  return map;
}

function setReqAssign_(site, number, staffId) {
  var n = String(number || '').toUpperCase();
  if (!n) return false;
  if (!staffId) { docDelete(site, 'reqassign', n); return true; }
  docPut(site, 'reqassign', { id: n, number: n, staffId: String(staffId), updatedAt: now_() });
  return true;
}

function effectiveHearingOwner_(h, caseDoc) {
  var own = String(h.assignedTo || '');
  if (own) return own;
  return caseDoc ? String(caseDoc.assignedTo || '') : '';
}

/* سجل نشاط الفريق: بيتكتب وقت الحدث نفسه، مرة واحدة، ومفيش أي تقدير */
function staffLog_(site, s, type, text, ref) {
  var entry = {
    id: 'L-' + new Date().getTime() + '-' + Math.floor(Math.random() * 900 + 100),
    staffId: String(s.id), staffName: String(s.name || ''),
    type: String(type || ''), text: String(text || ''), ref: String(ref || ''), at: now_()
  };
  docPut(site, 'stafflog', entry);
  return entry;
}

function staffActivity_(site, limit) {
  var list = docList(site, 'stafflog').sort(function (a, b) { return String(b.at).localeCompare(String(a.at)); });
  return list.slice(0, limit || 200).map(function (e) {
    return { id: e.id, staffId: e.staffId, staffName: e.staffName, type: e.type, text: e.text, ref: e.ref, at: e.at };
  });
}

function staffWork_(site, s) {
  var me = String(s.id);
  var cases = docList(site, 'case');
  var hearings = docList(site, 'hearing');
  var byId = {};
  cases.forEach(function (c) { byId[String(c.id)] = c; });
  function clone(o) { var c = {}; for (var k in o) if (Object.prototype.hasOwnProperty.call(o, k)) c[k] = o[k]; return c; }
  function byDate(a, b) { return String(a.date + ' ' + (a.time || '')).localeCompare(String(b.date + ' ' + (b.time || ''))); }

  var mine = cases.filter(function (c) { return String(c.assignedTo || '') === me; }).map(function (c) {
    var copy = clone(c);
    copy.hearings = hearings.filter(function (h) { return String(h.caseId) === String(c.id); }).sort(byDate);
    return copy;
  });
  var loose = hearings.filter(function (h) {
    if (String(h.assignedTo || '') !== me) return false;
    var c = byId[String(h.caseId)];
    return !c || String(c.assignedTo || '') !== me;
  }).map(function (h) {
    var copy = clone(h);
    var c = byId[String(h.caseId)] || {};
    copy.caseTitle = c.title || '';
    copy.clientName = c.name || '';
    copy.casePhone = c.phone || '';
    return copy;
  }).sort(byDate);

  var reqMap = reqAssignMap_(site);
  var requests = dbList(site).requests.filter(function (r) { return String(reqMap[String(r.number).toUpperCase()] || '') === me; })
    .map(function (r) {
      /* الطلبات بتوصل من غير أي بيانات فلوس */
      return { number: r.number, createdAt: r.createdAt, name: r.name, phone: r.phone, type: r.type,
               details: r.details, status: r.status, appointment: r.appointment || '', note: r.note || '', updatedAt: r.updatedAt };
    });

  var team = s.canAssign ? staffList_(site).filter(function (x) { return x.active && x.id !== s.id; })
    .map(function (x) { return { id: x.id, name: x.name, role: x.role }; }) : [];

  /* المواعيد القانونية المسندة له، أو التابعة لقضية مسندة له */
  var deadlines = docList(site, 'deadline').filter(function (d) {
    var ownerId = String(d.assignedTo || '');
    if (ownerId) return ownerId === me;
    var c = byId[String(d.caseId)];
    return !!c && String(c.assignedTo || '') === me;
  }).map(function (d) {
    var copy = clone(d);
    var c = byId[String(d.caseId)] || {};
    copy.caseTitle = c.title || '';
    copy.clientName = c.name || '';
    copy.casePhone = c.phone || '';
    return copy;
  }).sort(function (a, b) { return String(a.date).localeCompare(String(b.date)); });

  /* مستندات القضايا المسندة له: بيانات الملف بس، والتنزيل بيتم بصلاحية */
  var docs = docList(site, 'document').filter(function (d) {
    var c = byId[String(d.caseId)];
    return !!c && String(c.assignedTo || '') === me;
  }).map(function (d) {
    return { id: d.id, caseId: d.caseId, hearingId: d.hearingId || '', name: d.name, mime: d.mime, size: d.size, at: d.at,
             caseTitle: (byId[String(d.caseId)] || {}).title || '' };
  }).sort(function (a, b) { return String(b.at).localeCompare(String(a.at)); });

  return { cases: mine, hearings: loose, requests: requests, team: team, deadlines: deadlines, documents: docs };
}

function staffData_(site, token) {
  var s = staffSession_(site, token);
  if (!s) return { ok: false, code: 'AUTH', error: 'انتهت الجلسة. سجّل الدخول مرة أخرى.' };
  var work = staffWork_(site, s);
  return {
    ok: true,
    me: { id: s.id, name: s.name, role: s.role, canAssign: !!s.canAssign },
    cases: work.cases, hearings: work.hearings, requests: work.requests, team: work.team,
    deadlines: work.deadlines || [], documents: work.documents || []
  };
}

function staffAdd_(site, token, body) {
  var s = staffSession_(site, token);
  if (!s) return { ok: false, error: 'انتهت الجلسة. سجّل الدخول مرة أخرى.' };
  var me = String(s.id);
  var op = String(body.op || '');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (op === 'note') {
      var c = docGet(site, 'case', body.caseId);
      if (!c) return { ok: false, error: 'القضية غير موجودة.' };
      if (String(c.assignedTo || '') !== me) return { ok: false, error: 'هذه القضية غير مسندة إليك.' };
      var text = String(body.text || '').trim();
      if (text.length < 2) return { ok: false, error: 'اكتب الملاحظة أولًا.' };
      c.log = c.log || [];
      c.log.push({ at: now_(), by: s.name || me, staffId: me, text: text });
      c.updatedAt = now_();
      docPut(site, 'case', c);
      staffLog_(site, s, 'note', 'أضاف ملاحظة على قضية «' + String(c.title || '') + '»: ' + text.slice(0, 90), String(c.id));
      return { ok: true, note: c.log[c.log.length - 1] };
    }
    if (op === 'hearing') {
      var c2 = docGet(site, 'case', body.caseId);
      if (!c2) return { ok: false, error: 'القضية غير موجودة.' };
      if (String(c2.assignedTo || '') !== me) return { ok: false, error: 'هذه القضية غير مسندة إليك.' };
      var doc = {
        id: nextId_('H'), caseId: String(c2.id), date: String(body.date || '').trim(),
        time: String(body.time || '').trim(), court: String(body.court || c2.court || '').trim(),
        caseNo: String(body.caseNo || c2.caseNo || '').trim(), type: String(body.type || 'جلسة').trim(),
        note: String(body.note || '').trim(), roll: String(body.roll || '').trim(),
        decision: String(body.decision || '').trim(),
        assignedTo: me, createdAt: now_(), updatedAt: now_()
      };
      if (!doc.date) return { ok: false, error: 'لازم تاريخ الجلسة.' };
      docPut(site, 'hearing', doc);
      staffLog_(site, s, 'hearing', 'أضاف جلسة ' + doc.date + (doc.time ? ' الساعة ' + doc.time : '') + ' على قضية «' + String(c2.title || '') + '»', String(doc.id));
      return { ok: true, hearing: doc };
    }
    if (op === 'status') {
      var reqMap = reqAssignMap_(site);
      var num = String(body.number || '').toUpperCase();
      if (String(reqMap[num] || '') !== me) return { ok: false, error: 'هذا الطلب غير مسند إليك.' };
      if (!dbFind(site, num)) return { ok: false, error: 'الطلب غير موجود.' };
      var newStatus = String(body.status || 'جديد');
      dbUpdate(site, num, { status: newStatus });
      staffLog_(site, s, 'status', 'غيّر حالة الطلب ' + num + ' إلى «' + newStatus + '»', num);
      return { ok: true };
    }
    if (op === 'docDownload') {
      var drec = docGet(site, 'document', body.id);
      if (!drec) return { ok: false, error: 'المستند غير موجود.' };
      var dcase = docGet(site, 'case', drec.caseId);
      if (!dcase || String(dcase.assignedTo || '') !== me) return { ok: false, error: 'هذا المستند ليس على قضية مسندة إليك.' };
      var dres = docDownload_(site, { id: drec.id });
      if (dres.ok) staffLog_(site, s, 'document', 'نزّل المستند «' + String(drec.name || '') + '»', String(drec.id));
      return dres;
    }
    if (op === 'deadlineDone') {
      var dl = docGet(site, 'deadline', body.id);
      if (!dl) return { ok: false, error: 'الميعاد غير موجود.' };
      var dlCase = dl.caseId ? docGet(site, 'case', dl.caseId) : null;
      var dlOwner = String(dl.assignedTo || (dlCase ? dlCase.assignedTo : '') || '');
      if (dlOwner !== me) return { ok: false, error: 'هذا الميعاد غير مسند إليك.' };
      var wantDone = body.done == null ? !dl.done : !!body.done;
      dl.done = wantDone;
      dl.doneAt = wantDone ? now_() : '';
      dl.updatedAt = now_();
      docPut(site, 'deadline', dl);
      staffLog_(site, s, 'deadline', (wantDone ? 'قفل الميعاد «' : 'رجّع الميعاد «') + String(dl.title || '') + '»', String(dl.id));
      return { ok: true, deadline: dl };
    }
    if (op === 'assign') {
      if (!s.canAssign) return { ok: false, error: 'الإسناد للمكتب بس.' };
      var target = String(body.staffId || '');
      if (target && !staffById_(site, target)) return { ok: false, error: 'هذا الشخص غير موجود.' };
      var kind = String(body.kind || '');
      if (kind === 'case') {
        var c3 = docGet(site, 'case', body.id);
        if (!c3 || String(c3.assignedTo || '') !== me) return { ok: false, error: 'هذه القضية غير مسندة إليك.' };
        c3.assignedTo = target; c3.updatedAt = now_(); docPut(site, 'case', c3);
        var toName = target ? (staffById_(site, target) || {}).name || '' : 'المكتب';
        staffLog_(site, s, 'assign', 'أسند قضية «' + String(c3.title || '') + '» إلى ' + toName, String(c3.id));
        return { ok: true };
      }
      if (kind === 'hearing') {
        var h = docGet(site, 'hearing', body.id);
        var hc = h ? docGet(site, 'case', h.caseId) : null;
        if (!h || effectiveHearingOwner_(h, hc) !== me) return { ok: false, error: 'هذه الجلسة غير مسندة إليك.' };
        h.assignedTo = target; h.updatedAt = now_(); docPut(site, 'hearing', h);
        return { ok: true };
      }
      if (kind === 'request') {
        var num2 = String(body.number || '').toUpperCase();
        if (String(reqAssignMap_(site)[num2] || '') !== me) return { ok: false, error: 'هذا الطلب غير مسند إليك.' };
        setReqAssign_(site, num2, target);
        return { ok: true };
      }
      return { ok: false, error: 'نوع الإسناد غير معروف.' };
    }
    return { ok: false, error: 'عملية غير معروفة.' };
  } finally {
    lock.releaseLock();
  }
}


/* ---------- تذكير الجلسات بالإيميل ----------
   التذكير مقفول لحد ما المكتب يحط إيميله ويشغّله. الإرسال بيتم من حساب
   المكتب نفسه (MailApp) على مؤقت يومي، ومفيش أي رسالة بتتبعت لعميل. */
var REMINDER_SITES = 'REMINDERS';

function reminderCfg_(site) {
  var d = docGet(site, 'reminder', 'main') || {};
  return {
    email: String(d.email || '').trim(),
    enabled: !!d.enabled,
    hour: d.hour == null ? 7 : Number(d.hour),
    lastSent: String(d.lastSent || '')
  };
}

function reminderSites_() {
  try {
    var raw = PropertiesService.getScriptProperties().getProperty(REMINDER_SITES) || '[]';
    var list = JSON.parse(raw);
    return Array.isArray(list) ? list : [];
  } catch (e) { return []; }
}

function reminderSitesSave_(site, on) {
  var list = reminderSites_();
  var has = list.indexOf(site) >= 0;
  if (on && !has) list.push(site);
  if (!on && has) list = list.filter(function (x) { return x !== site; });
  PropertiesService.getScriptProperties().setProperty(REMINDER_SITES, JSON.stringify(list));
}

function addDays_(dateStr, n) {
  var d = new Date(String(dateStr) + 'T00:00:00');
  d.setDate(d.getDate() + n);
  return Utilities.formatDate(d, 'Africa/Cairo', 'yyyy-MM-dd');
}

function reminderSave_(site, body) {
  var email = String(body.email || '').trim();
  if (email && !/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(email)) return { ok: false, error: 'اكتب إيميل صحيح.' };
  var want = !!body.enabled;
  if (want && !email) return { ok: false, error: 'اكتب إيميل المكتب أولًا.' };
  var doc = docGet(site, 'reminder', 'main') || { id: 'main' };
  doc.email = email;
  doc.enabled = want;
  doc.hour = body.hour == null ? (doc.hour == null ? 7 : Number(doc.hour)) : Number(body.hour);
  doc.updatedAt = now_();
  docPut(site, 'reminder', doc);
  reminderSitesSave_(site, doc.enabled || !!notifyCfg_(site).channel);
  return { ok: true, reminder: reminderCfg_(site) };
}

function reminderTriggerExists_() {
  try {
    var t = ScriptApp.getProjectTriggers();
    for (var i = 0; i < t.length; i++) if (String(t[i].getHandlerFunction()) === 'doGet') return true;
    return false;
  } catch (e) { return null; }
}

function ensureDigestTrigger_(hour) {
  var h = hour == null ? 7 : Number(hour);
  if (isNaN(h) || h < 0 || h > 23) h = 7;
  var all;
  try {
    all = ScriptApp.getProjectTriggers();
  } catch (err) {
    return { ok: false, needsPerm: true, error: 'يحتاج السجل صلاحية إضافية لضبط التذكير اليومي: يجب لصق الكود مرة أخرى من صفحة التشغيل مع الموافقة على صلاحية البريد.' };
  }
  try {
    /* مؤقت واحد بس: بنشيل القديم ونعمل واحد على الساعة المطلوبة */
    for (var i = 0; i < all.length; i++) {
      if (String(all[i].getHandlerFunction()) === 'doGet') ScriptApp.deleteTrigger(all[i]);
    }
    ScriptApp.newTrigger('doGet').timeBased().atHour(h).everyDays(1).create();
    return { ok: true, created: true, hour: h };
  } catch (err2) {
    return { ok: false, needsPerm: true, error: 'تعذّر ضبط التذكير اليومي: ' + String((err2 && err2.message) || err2) };
  }
}

function digestRows_(site) {
  /* التذكير بيتبعت قبل الجلسة بيوم، عشان المحامي يلحق يحضر */
  var today = today_();
  var tomorrow = addDays_(today, 1);
  var cases = docList(site, 'case');
  var byId = {};
  cases.forEach(function (c) { byId[String(c.id)] = c; });
  return docList(site, 'hearing').filter(function (h) {
    return String(h.date) === tomorrow;
  }).sort(function (a, b) {
    return String(a.date + ' ' + (a.time || '')).localeCompare(String(b.date + ' ' + (b.time || '')));
  }).map(function (h) {
    var c = byId[String(h.caseId)] || {};
    var ownerId = String(h.assignedTo || c.assignedTo || '');
    var st = ownerId ? staffById_(site, ownerId) : null;
    return {
      day: 'غدًا',
      date: String(h.date), time: h.time || '',
      court: h.court || c.court || '', caseNo: h.caseNo || c.caseNo || '',
      client: c.name || '', phone: c.phone || '', title: c.title || '',
      type: h.type || 'جلسة', note: h.note || '', staff: st ? st.name : ''
    };
  });
}

/* المواعيد القانونية اللي بتحل النهاردة أو غدًا */
function digestDeadlines_(site) {
  /* التذكير بيتبعت قبل الميعاد بيوم */
  var tomorrow = addDays_(today_(), 1);
  var cases = docList(site, 'case');
  var byId = {};
  cases.forEach(function (c) { byId[String(c.id)] = c; });
  return docList(site, 'deadline').filter(function (d) {
    if (d.done) return false;
    return String(d.date) === tomorrow;
  }).sort(function (a, b) { return String(a.date + ' ' + (a.time || '')).localeCompare(String(b.date + ' ' + (b.time || ''))); })
    .map(function (d) {
      var c = byId[String(d.caseId)] || {};
      var ownerId = String(d.assignedTo || c.assignedTo || '');
      var st = ownerId ? staffById_(site, ownerId) : null;
      return {
        day: 'غدًا',
        date: String(d.date), time: d.time || '', title: d.title || '',
        kind: d.kind || 'ميعاد قانوني', client: c.name || '',
        caseNo: c.caseNo || '', staff: st ? st.name : '', note: d.note || ''
      };
    });
}

function digestText_(rows, day, dls) {
  dls = dls || [];
  if (!rows.length && !dls.length) return 'لا توجد جلسات غدًا (' + day + ')، ولا مواعيد قانونية غدًا.';
  return 'جلسات الغد (' + day + '):\n\n' + rows.map(function (r) {
    return '- ' + r.day + ' ' + r.date + (r.time ? ' الساعة ' + r.time : '') +
      ' — ' + (r.client || 'بدون اسم') + (r.title ? ' — ' + r.title : '') +
      (r.court ? ' — ' + r.court : '') + (r.caseNo ? ' — قضية ' + r.caseNo : '') +
      (r.staff ? ' — المسؤول: ' + r.staff : '');
  }).join('\n') +
    (dls.length ? '\n\nمواعيد قانونية غدًا:\n' + dls.map(function (d) {
      return '- ' + d.day + ' ' + d.date + (d.time ? ' الساعة ' + d.time : '') +
        ' — ' + d.title + (d.kind ? ' (' + d.kind + ')' : '') +
        (d.client ? ' — ' + d.client : '') + (d.caseNo ? ' — قضية ' + d.caseNo : '') +
        (d.staff ? ' — المسؤول: ' + d.staff : '');
    }).join('\n') : '') +
    '\n\nهذا تذكير تلقائي من سجل المكتب، ولم تُرسل أي رسالة إلى أي عميل.';
}

function digestHtml_(rows, day, dls) {
  dls = dls || [];
  var head = '<div style="font-family:Tahoma,Arial,sans-serif;direction:rtl;text-align:right;color:#16202e">' +
    '<h2 style="margin:0 0 4px">جلسات الغد</h2>' +
    '<p style="color:#666;margin:0 0 14px">' + day + '</p>';
  var dlHtml = '';
  if (dls.length) {
    dlHtml = '<h3 style="margin:18px 0 6px">مواعيد قانونية غدًا</h3>' +
      '<table style="border-collapse:collapse;font-size:13px"><tr>' +
      ['متى', 'التاريخ', 'الوقت', 'الميعاد', 'النوع', 'الموكل', 'رقم القضية', 'المسؤول', 'ملاحظات'].map(function (h) {
        return '<th style="border:1px solid #bbb;padding:6px;background:#f0f0f0">' + h + '</th>';
      }).join('') + '</tr>' +
      dls.map(function (d) {
        return '<tr>' + [d.day, d.date, d.time, d.title, d.kind, d.client, d.caseNo, d.staff, d.note].map(function (v) {
          return '<td style="border:1px solid #bbb;padding:6px">' + String(v == null ? '' : v) + '</td>';
        }).join('') + '</tr>';
      }).join('') + '</table>';
  }
  if (!rows.length) return head + '<p>لا توجد جلسات مسجلة غدًا.</p>' + dlHtml + '</div>';
  var cols = ['متى', 'التاريخ', 'الوقت', 'المحكمة', 'رقم القضية', 'الموكل', 'موضوع القضية', 'نوع الجلسة', 'المسؤول', 'ملاحظات'];
  var th = cols.map(function (h) { return '<th style="border:1px solid #bbb;padding:6px;background:#f0f0f0">' + h + '</th>'; }).join('');
  var tr = rows.map(function (r) {
    return '<tr>' + [r.day, r.date, r.time, r.court, r.caseNo, r.client, r.title, r.type, r.staff, r.note].map(function (v) {
      return '<td style="border:1px solid #bbb;padding:6px">' + String(v == null ? '' : v) + '</td>';
    }).join('') + '</tr>';
  }).join('');
  return head + '<table style="border-collapse:collapse;font-size:13px">' + '<tr>' + th + '</tr>' + tr + '</table>' + dlHtml +
    '<p style="color:#777;font-size:12px;margin-top:12px">تذكير تلقائي من سجل المكتب. لم تُرسل أي رسالة إلى أي عميل.</p></div>';
}

function sendDigest_(site, opts) {
  opts = opts || {};
  var cfg = reminderCfg_(site);
  var to = String(opts.to || cfg.email || '').trim();
  if (!to) return { ok: false, error: 'لا يوجد إيميل مسجل للمكتب.' };
  var rows = digestRows_(site);
  var dls = digestDeadlines_(site);
  if (!rows.length && !dls.length && !opts.force) return { ok: true, sent: false, count: 0, reason: 'لا توجد جلسات غدًا ولا مواعيد قانونية اليوم أو غدًا.' };
  var tomorrow = addDays_(today_(), 1);
  try {
    MailApp.sendEmail({
      to: to,
      subject: 'أجندة المكتب: جلسات الغد (' + tomorrow + ')',
      body: digestText_(rows, tomorrow, dls),
      htmlBody: digestHtml_(rows, tomorrow, dls),
      name: 'مكتب المحاماة'
    });
  } catch (err) {
    return {
      ok: false, needsPerm: true,
      error: 'الإرسال يحتاج صلاحية البريد من جوجل. ' + String((err && err.message) || err)
    };
  }
  var doc = docGet(site, 'reminder', 'main') || { id: 'main' };
  doc.lastSent = now_();
  docPut(site, 'reminder', doc);
  return { ok: true, sent: true, count: rows.length + dls.length, hearings: rows.length, deadlines: dls.length, to: to };
}

function sendDailyDigests_() {
  /* أحداث الجلسات بتتولد في نفس التشغيل اليومي، ومرة واحدة لكل جلسة */
  try {
    reminderSites_().forEach(function (site) { emitHearingEvents_(site); });
  } catch (e) {}
  try { reminderSites_().forEach(function (site) { emitDeadlineEvents_(site); }); } catch (e2) {}
  var results = [];
  reminderSites_().forEach(function (site) {
    var cfg = reminderCfg_(site);
    if (!cfg.enabled || !cfg.email) return;
    var res = sendDigest_(site, {});
    results.push({ site: site, ok: !!res.ok, sent: !!res.sent, count: res.count || 0, error: res.error || '' });
  });
  return { ok: true, ran: results.length, results: results };
}


/* ---------- التنبيهات: أحداث بتتحسب مرة واحدة، وقناة توصيل منفصلة ----------
   الحدث بيتسجل في سجل أحداث قبل أي إرسال، ومفتاحه بيخلي الحدث ما يتكررش أبدًا
   (طلب جديد، عميل جديد، جلسة غدًا، جلسة النهاردة).
   التوصيل في دالة واحدة (notifyDeliver_) ليكون تغيير القناة تعديلًا صغيرًا.
   القناة فاضية معناها: بنسجل الحدث وبنستنى، ومفيش أي ادعاء إنه اتوصل. */
function notifyCfg_(site) {
  var d = docGet(site, 'notify', 'main') || {};
  return {
    channel: String(d.channel || ''),              /* '' | email | telegram | whatsapp */
    email: String(d.email || '').trim(),
    telegramToken: String(d.telegramToken || ''),
    telegramChat: String(d.telegramChat || ''),
    updatedAt: String(d.updatedAt || '')
  };
}

/* نسخة آمنة للعرض: توكن البوت مابيرجعش للصفحة تاني */
function notifyPublic_(site) {
  var c = notifyCfg_(site);
  return { channel: c.channel, email: c.email, telegramChat: c.telegramChat, hasTelegram: !!(c.telegramToken && c.telegramChat), updatedAt: c.updatedAt };
}

function notifySave_(site, body) {
  var ch = String(body.channel || '');
  if (ch && ['email', 'telegram', 'whatsapp'].indexOf(ch) < 0) return { ok: false, error: 'قناة غير معروفة.' };
  var doc = docGet(site, 'notify', 'main') || { id: 'main' };
  doc.channel = ch;
  doc.email = String(body.email == null ? (doc.email || '') : body.email).trim();
  doc.telegramToken = String(body.telegramToken == null ? (doc.telegramToken || '') : body.telegramToken).trim();
  doc.telegramChat = String(body.telegramChat == null ? (doc.telegramChat || '') : body.telegramChat).trim();
  doc.updatedAt = now_();
  docPut(site, 'notify', doc);
  /* إذا كانت هناك قناة محددة، نحتاج تشغيل المؤقت اليومي لأحداث الجلسات */
  if (doc.channel) {
    reminderSitesSave_(site, true);
    ensureDigestTrigger_(reminderCfg_(site).hour);
  }
  return { ok: true, notify: notifyCfg_(site) };
}

function eventText_(evt) {
  return evt.title + '\n' + (evt.lines || []).join('\n') + '\n' + evt.at;
}

/* التوصيل: كل القنوات من هنا. القناة الفاضية = تسجيل بس. */
function notifyDeliver_(site, evt) {
  var cfg = notifyCfg_(site);
  var ch = cfg.channel;
  if (!ch) return { ok: true, delivered: false, reason: 'channel unset' };
  var text = eventText_(evt);
  if (ch === 'email') {
    var to = cfg.email || reminderCfg_(site).email;
    if (!to) return { ok: false, delivered: false, error: 'لا يوجد إيميل للتنبيهات.' };
    try {
      MailApp.sendEmail({ to: to, subject: evt.title, body: text, name: 'مكتب المحاماة' });
      return { ok: true, delivered: true, via: 'email', to: to };
    } catch (err) {
      return { ok: false, delivered: false, needsPerm: true, error: 'الإرسال يحتاج صلاحية البريد: ' + String((err && err.message) || err) };
    }
  }
  if (ch === 'telegram') {
    if (!cfg.telegramToken || !cfg.telegramChat) return { ok: false, delivered: false, error: 'تيليجرام يحتاج توكن البوت ومعرّف المحادثة.' };
    try {
      var res = UrlFetchApp.fetch('https://api.telegram.org/bot' + cfg.telegramToken + '/sendMessage', {
        method: 'post', contentType: 'application/json', muteHttpExceptions: true,
        payload: JSON.stringify({ chat_id: cfg.telegramChat, text: text })
      });
      var code = res.getResponseCode();
      if (code >= 200 && code < 300) return { ok: true, delivered: true, via: 'telegram' };
      return { ok: false, delivered: false, error: 'تيليجرام رجّع ' + code };
    } catch (err2) {
      return { ok: false, delivered: false, error: 'تيليجرام غير متاح: ' + String((err2 && err2.message) || err2) };
    }
  }
  if (ch === 'whatsapp') {
    return { ok: false, delivered: false, error: 'واتساب التلقائي يحتاج خدمة مدفوعة، وليس جزءًا من هذه النسخة.' };
  }
  return { ok: false, delivered: false, error: 'قناة غير معروفة.' };
}

/* حدث واحد لكل مفتاح: إذا كان موجودًا سابقًا لا نفعل شيئًا */
function emitEvent_(site, type, key, title, lines) {
  var id = type + ':' + String(key);
  var existing = docGet(site, 'event', id);
  if (existing) return { ok: true, duplicate: true, id: id };
  var evt = { id: id, type: type, key: String(key), at: now_(), title: title, lines: lines || [], delivered: false, channel: '', note: '' };
  docPut(site, 'event', evt);
  var res = notifyDeliver_(site, evt);
  if (res && res.delivered) {
    evt.delivered = true;
    evt.channel = res.via || '';
    evt.sentAt = now_();
  } else {
    evt.note = (res && (res.reason || res.error)) || '';
  }
  docPut(site, 'event', evt);
  return { ok: true, duplicate: false, id: id, delivered: !!evt.delivered, note: evt.note };
}

function eventsList_(site, limit) {
  var list = docList(site, 'event').sort(function (a, b) { return String(b.at).localeCompare(String(a.at)); });
  return list.slice(0, limit || 30).map(function (e) {
    return { id: e.id, type: e.type, at: e.at, title: e.title, delivered: !!e.delivered, channel: e.channel || '', note: e.note || '' };
  });
}

/* أحداث الجلسات: بتتولّد من التشغيل اليومي، ومفتاحها الجلسة + يوم التنبيه */
function emitHearingEvents_(site) {
  var cfg = reminderCfg_(site);
  var notifyCh = notifyCfg_(site).channel;
  /* لو ملخص الإيميل اليومي شغال، الجلسات بتوصل فيه، فمابنكررهاش كتنبيهات */
  if (cfg.enabled && cfg.email && notifyCh === 'email') return { skipped: 'digest covers hearings' };
  /* تنبيه قبل الجلسة بيوم واحد فقط، زي ملخص الإيميل */
  var tomorrow = addDays_(today_(), 1);
  var cases = docList(site, 'case');
  var byId = {};
  cases.forEach(function (c) { byId[String(c.id)] = c; });
  var out = [];
  docList(site, 'hearing').forEach(function (h) {
    if (String(h.date) !== tomorrow) return;
    var c = byId[String(h.caseId)] || {};
    out.push(emitEvent_(site, 'hearing.tomorrow', String(h.id) + '@' + String(h.date),
      'جلسة غدًا',
      ['العميل: ' + (c.name || '—'), 'القضية: ' + (c.title || '—'),
       'المحكمة: ' + (h.court || c.court || '—'), 'رقم القضية: ' + (h.caseNo || c.caseNo || '—'),
       'الوقت: ' + (h.time || '—')]));
  });
  return { count: out.length };
}


/* الميعاد اللي فواته مالوش رجوع: الطعن والاستئناف.
   دي بتاخد تنبيهين: قبل الميعاد بيوم، وتنبيه أخير يوم الميعاد نفسه. */
function deadlineIsAppeal_(d) {
  var text = String(d.kind || '') + ' ' + String(d.title || '');
  return /استئناف|طعن/.test(text);
}

/* أحداث المواعيد القانونية: مرة واحدة لكل ميعاد في اليوم.
   الباقي كله قبل الميعاد بيوم، والاستئناف والطعن بزيادة تنبيه أخير يوم الميعاد. */
function emitDeadlineEvents_(site) {
  var cfg = reminderCfg_(site);
  var notifyCh = notifyCfg_(site).channel;
  /* ملخص الإيميل بيغطي مواعيد الغد، لكن التنبيه الأخير يوم الميعاد مالوش بديل فيه */
  var digestCovers = !!(cfg.enabled && cfg.email && notifyCh === 'email');
  var today = today_();
  var tomorrow = addDays_(today, 1);
  var cases = docList(site, 'case');
  var byId = {};
  cases.forEach(function (c) { byId[String(c.id)] = c; });
  var out = [];
  docList(site, 'deadline').forEach(function (d) {
    if (d.done) return;
    var date = String(d.date);
    var c = byId[String(d.caseId)] || {};
    var base = ['النوع: ' + (d.kind || 'ميعاد قانوني'), 'العميل: ' + (c.name || '—'),
      'القضية: ' + (c.title || '—'), 'رقم القضية: ' + (c.caseNo || '—'),
      'التاريخ: ' + date, 'الوقت: ' + (d.time || '—')];
    if (date === tomorrow && !digestCovers) {
      out.push(emitEvent_(site, 'deadline.tomorrow', String(d.id) + '@' + date,
        'ميعاد قانوني غدًا: ' + String(d.title || ''), base));
    } else if (date === today && deadlineIsAppeal_(d)) {
      out.push(emitEvent_(site, 'deadline.final', String(d.id) + '@' + date,
        'تنبيه أخير — الميعاد اليوم: ' + String(d.title || ''),
        ['اليوم آخر يوم في هذا الميعاد، وفواته لا يمكن تداركه.'].concat(base)));
    }
  });
  return { count: out.length };
}

/* ---------- حساب المالك ----------
   بدل رمز واحد مطبوع على الصفحة: اسم دخول وكلمة سر، متشفّرة بملح،
   وبتتغيّر من لوحة المكتب. أول مرة بس: المكتب بيعمل الحساب بنفسه. */
function ownerGet_(site) { return docGet(site, 'owner', 'main'); }

function ownerPublic_(site) {
  var o = ownerGet_(site);
  return { ok: true, hasOwner: !!o, login: o ? String(o.login || '') : '', setAt: o ? String(o.setAt || '') : '' };
}

function ownerSetup_(site, body) {
  if (ownerGet_(site)) return { ok: false, error: 'حساب المكتب مُنشأ بالفعل. ادخل باسم الدخول وكلمة السر.' };
  var login = String(body.login || '').trim().toLowerCase();
  var pass = String(body.password == null ? '' : body.password);
  if (login.length < 3) return { ok: false, error: 'اسم الدخول لازم 3 حروف على الأقل.' };
  if (!/^[a-z0-9._@-]+$/.test(login)) return { ok: false, error: 'اسم الدخول بحروف إنجليزية أو أرقام أو نقطة فقط.' };
  if (pass.length < 8) return { ok: false, error: 'كلمة السر لازم 8 حروف أو أرقام على الأقل.' };
  var ownerDoc = { id: 'main', login: login, setAt: now_(), updatedAt: now_() };
  passSet_(ownerDoc, pass);
  docPut(site, 'owner', ownerDoc);
  return ownerLogin_(site, login, pass);
}

function ownerLogin_(site, login, password) {
  var o = ownerGet_(site);
  var l = String(login || '').trim().toLowerCase();
  var pass = String(password == null ? '' : password);
  if (!o) return { ok: false, error: 'حساب المكتب لم يُنشأ بعد.', needsSetup: true };
  if (l !== String(o.login || '').toLowerCase()) {
    hash_(pass, 'unknown-owner-salt');
    return { ok: false, error: 'اسم الدخول أو كلمة السر غير صحيح.' };
  }
  var vOwner = passVerify_(o, pass);
  if (!vOwner.ok) {
    return { ok: false, error: 'اسم الدخول أو كلمة السر غير صحيح.' };
  }
  if (vOwner.needsUpgrade) { passSet_(o, pass); docPut(site, 'owner', o); }
  var token = newToken_();
  docPut(site, 'ownersession', { id: token, exp: new Date().getTime() + OWNER_SESSION_DAYS * DAY_MS });
  return { ok: true, token: token, login: o.login };
}

function ownerSession_(site, token) {
  var t = String(token == null ? '' : token);
  if (!t) return null;
  var sess = docGet(site, 'ownersession', t);
  if (!sess) return null;
  if (Number(sess.exp) < new Date().getTime()) { docDelete(site, 'ownersession', t); return null; }
  if (!ownerGet_(site)) return null;
  return renewSession_(site, 'ownersession', sess, OWNER_SESSION_DAYS);
}

function ownerChange_(site, token, body) {
  if (!ownerSession_(site, token)) return { ok: false, error: 'انتهت الجلسة. سجّل الدخول مرة أخرى.' };
  var o = ownerGet_(site);
  var pass = String(body.password == null ? '' : body.password);
  var vCur = passVerify_(o, pass);
  if (!vCur.ok) return { ok: false, error: 'كلمة السر الحالية غير صحيحة.' };
  var newPass = body.newPassword == null ? null : String(body.newPassword);
  var newLogin = body.newLogin == null ? null : String(body.newLogin).trim().toLowerCase();
  if (newLogin != null) {
    if (newLogin.length < 3 || !/^[a-z0-9._@-]+$/.test(newLogin)) return { ok: false, error: 'اسم الدخول لا يقل عن 3 حروف إنجليزية أو أرقام.' };
    o.login = newLogin;
  }
  if (newPass != null) {
    if (newPass.length < 8) return { ok: false, error: 'كلمة السر الجديدة لازم 8 حروف أو أرقام على الأقل.' };
    passSet_(o, newPass);
  }
  o.updatedAt = now_();
  docPut(site, 'owner', o);
  return { ok: true, login: o.login };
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
    if (action === 'ownerState') return out_(ownerPublic_(site));
    if (action === 'ownerSetup') return out_(ownerSetup_(site, body));
    if (action === 'ownerLogin') return out_(ownerLogin_(site, body.login, body.password));
    if (action === 'ownerLogout') {
      if (ownerSession_(site, body.token)) docDelete(site, 'ownersession', String(body.token));
      return out_({ ok: true });
    }
    if (action === 'ownerChange') return out_(ownerChange_(site, body.token, body));
    if (action === 'staffLogin') return out_(staffLogin_(site, body.phone, body.password));
    if (action === 'staffData') return out_(staffData_(site, body.token));
    if (action === 'staffLogout') {
      if (staffSession_(site, body.token)) docDelete(site, 'staffsession', String(body.token));
      return out_({ ok: true });
    }
    if (action === 'staffAdd') return out_(staffAdd_(site, body.token, body));
    if (action === 'clientLogin') return out_(clientLogin_(site, body.phone, body.password));
    if (action === 'clientData') return out_(clientData_(site, body.token));
    if (action === 'clientLogout') {
      var sess = clientSession_(site, body.token);
      if (sess) docDelete(site, 'session', String(body.token));
      return out_({ ok: true });
    }
    return out_({ ok: false, error: 'action غير معروف' });
  } catch (err) {
    return out_({ ok: false, error: String((err && err.message) || err) });
  }
}

function doGet(e) {
  /* مؤقت يومي: جوجل بينده الدالة دي من غير باراميترز وبتبعت triggerUid */
  if (e && e.triggerUid && !e.parameter) return out_(sendDailyDigests_());
  var p = (e && e.parameter) || {};
  var action = String(p.action || 'ping');
  try {
    if (action === 'ping') {
      return out_({ ok: true, service: 'law-office', v: VERSION, store: backend_() });
    }
    if (action === 'list') {
      var site = site_(p.site);
      var own = ownerGet_(site);
      var okGet = own ? !!ownerSession_(site, p.token) : (String(p.code || '') === (settings_(site).code || ADMIN_CODE));
      if (!okGet) return out_({ ok: false, error: 'انتهت الجلسة. سجّل الدخول مرة أخرى.' });
      return out_(fullList_(site));
    }
    return out_({ ok: false, error: 'action غير معروف' });
  } catch (err) {
    return out_({ ok: false, error: String((err && err.message) || err) });
  }
}
