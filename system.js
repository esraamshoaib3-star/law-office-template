/* نظام طلبات الاستشارة — طبقة البيانات
   وضعان:
   1) متصل: SYSTEM.endpoint فيه رابط سكريبت جوجل → كل حاجة بتتحفظ في الشيت.
   2) محلي (افتراضي لحد ما السكريبت يترفع): نفس السلوك بالظبط، والتخزين في المتصفح.
*/
var SYSTEM = {
  endpoint: "",                       // ← رابط /exec بعد نشر Apps Script
  sheetId: "1NgFt_SpbnyvyHlZHckNvme4uZkqrbUKb_XkyII0tvMc",
  sheetUrl: "https://docs.google.com/spreadsheets/d/1NgFt_SpbnyvyHlZHckNvme4uZkqrbUKb_XkyII0tvMc/edit",
  vodafone: "01000000000",
  deposit: 200,
  statuses: ["جديد", "قيد المراجعة", "محدد له ميعاد", "مكتمل"],
  payStates: ["لا يوجد", "بانتظار تأكيد التحويل", "مؤكد"]
};

var Store = (function () {
  var KEY = "template_system_v1";

  function online() { return !!SYSTEM.endpoint; }

  function pad(n) { return (n < 10 ? "0" : "") + n; }

  function today() {
    var d = new Date();
    return d.getFullYear() + "-" + pad(d.getMonth() + 1) + "-" + pad(d.getDate());
  }

  function stamp() {
    var d = new Date();
    return today() + " " + pad(d.getHours()) + ":" + pad(d.getMinutes());
  }

  function seed() {
    var base = [
      ["AL-261220-1001", "2026-12-20", "عميل تجريبي 1", "01000000001", "عقارية أو إيجار", "نزاع إيجار منتهي — بيانات تجريبية", "جديد", "", "", "لا يوجد", ""],
      ["AL-261219-1002", "2026-12-19", "عميل تجريبي 2", "01000000002", "أسرة أو ميراث", "استفسار عن إجراءات النفقة — بيانات تجريبية", "قيد المراجعة", "", "", "لا يوجد", ""],
      ["AL-261218-1003", "2026-12-18", "عميل تجريبي 3", "01000000003", "عقود أو شركات", "مراجعة عقد شراكة — بيانات تجريبية", "محدد له ميعاد", "2026-12-23 11:00", "VF-000111", "بانتظار تأكيد التحويل", ""],
      ["AL-261217-1004", "2026-12-17", "عميل تجريبي 4", "01000000004", "تنفيذ أو تحصيل", "متابعة تنفيذ حكم — بيانات تجريبية", "مكتمل", "", "", "مؤكد", ""]
    ];
    var requests = base.map(function (r) {
      return {
        number: r[0], createdAt: r[1], name: r[2], phone: r[3], type: r[4], details: r[5],
        status: r[6], appointment: r[7], payRef: r[8], payStatus: r[9], note: r[10], updatedAt: r[1]
      };
    });
    var appointments = [
      { number: "AL-261218-1003", name: "عميل تجريبي 3", at: "2026-12-23 11:00", kind: "استشارة في المكتب", state: "مؤكد" },
      { number: "AL-261220-1001", name: "عميل تجريبي 1", at: "2026-12-24 12:30", kind: "مكالمة", state: "مؤقت" }
    ];
    return { requests: requests, appointments: appointments, seq: 1005 };
  }

  function read() {
    try {
      var raw = localStorage.getItem(KEY);
      if (!raw) { var s = seed(); localStorage.setItem(KEY, JSON.stringify(s)); return s; }
      var db = JSON.parse(raw);
      if (!db || !Array.isArray(db.requests)) throw new Error("bad");
      return db;
    } catch (e) {
      var fresh = seed();
      try { localStorage.setItem(KEY, JSON.stringify(fresh)); } catch (e2) {}
      return fresh;
    }
  }

  function write(db) {
    try { localStorage.setItem(KEY, JSON.stringify(db)); } catch (e) {}
  }

  function nextNumber(db) {
    db.seq = (db.seq || 1000) + 1;
    var d = new Date();
    return "AL-" + String(d.getFullYear()).slice(2) + pad(d.getMonth() + 1) + pad(d.getDate()) + "-" + db.seq;
  }

  function post(payload) {
    return fetch(SYSTEM.endpoint, {
      method: "POST",
      headers: { "Content-Type": "text/plain;charset=utf-8" },
      body: JSON.stringify(payload),
      redirect: "follow"
    }).then(function (r) { return r.json(); });
  }

  return {
    online: online,
    reset: function () { try { localStorage.removeItem(KEY); } catch (e) {} },

    create: function (data) {
      if (online()) { return post({ action: "create", data: data }); }
      var db = read();
      var number = nextNumber(db);
      var req = {
        number: number, createdAt: today(), name: data.name, phone: data.phone,
        type: data.type, details: data.details, status: "جديد",
        appointment: "", payRef: "", payStatus: "لا يوجد", note: "", updatedAt: stamp()
      };
      db.requests.unshift(req);
      write(db);
      return Promise.resolve({ ok: true, number: number, request: req });
    },

    track: function (number, phone) {
      if (online()) { return post({ action: "track", number: number, phone: phone }); }
      var db = read();
      var req = db.requests.filter(function (r) {
        return String(r.number).toUpperCase() === String(number).toUpperCase() && String(r.phone) === String(phone);
      })[0];
      return Promise.resolve(req ? { ok: true, request: req } : { ok: false, error: "مفيش طلب بالرقم والموبايل دول." });
    },

    pay: function (number, phone, ref) {
      if (online()) { return post({ action: "pay", number: number, phone: phone, ref: ref }); }
      var db = read();
      var req = db.requests.filter(function (r) {
        return String(r.number).toUpperCase() === String(number).toUpperCase() && String(r.phone) === String(phone);
      })[0];
      if (!req) return Promise.resolve({ ok: false, error: "مفيش طلب بالرقم والموبايل دول." });
      req.payRef = ref;
      req.payStatus = "بانتظار تأكيد التحويل";
      req.updatedAt = stamp();
      write(db);
      return Promise.resolve({ ok: true, request: req });
    },

    admin: function (payload) {
      if (online()) { return post(payload); }
      var db = read();
      if (payload.code !== "OFFICE-2026") return Promise.resolve({ ok: false, error: "رمز الدخول غلط." });
      var req;
      if (payload.op === "setStatus") {
        req = db.requests.filter(function (r) { return r.number === payload.number; })[0];
        if (req) { req.status = payload.status; req.updatedAt = stamp(); }
      } else if (payload.op === "setAppointment") {
        req = db.requests.filter(function (r) { return r.number === payload.number; })[0];
        if (req) {
          req.appointment = payload.at;
          if (payload.at && req.status === "جديد") req.status = "محدد له ميعاد";
          req.updatedAt = stamp();
          if (payload.at) {
            db.appointments.push({ number: req.number, name: req.name, at: payload.at, kind: payload.kind || "استشارة في المكتب", state: "مؤقت" });
          }
        }
      } else if (payload.op === "confirmPay") {
        req = db.requests.filter(function (r) { return r.number === payload.number; })[0];
        if (req) { req.payStatus = "مؤكد"; req.updatedAt = stamp(); }
      } else if (payload.op === "addNote") {
        req = db.requests.filter(function (r) { return r.number === payload.number; })[0];
        if (req) { req.note = payload.note; req.updatedAt = stamp(); }
      }
      write(db);
      return Promise.resolve({ ok: true, requests: db.requests, appointments: db.appointments });
    }
  };
})();
