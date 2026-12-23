/* نظام طلبات الاستشارة — طبقة البيانات
   وضعان:
   1) متصل: SYSTEM.endpoint فيه رابط سكريبت جوجل (/exec) → كل حاجة بتتحفظ في السجل المشترك،
      فبتفضل موجودة بعد ما تقفل الصفحة، وبتظهر من أي جهاز.
   2) محلي (افتراضي لحد ما السجل يترفع): نفس السلوك بالظبط، والتخزين في المتصفح.

   السجل المشترك: نشر واحد بيخدم كل نسخ القالب، وكل نسخة ليها «اسم موقع» (site)
   يُحدَّد من رابط الصفحة، فتبقى البيانات منفصلة.
*/
var SYSTEM = { officeEmail: "",
  endpoint: "",                       // ← رابط /exec بعد النشر (أو من office.json)
  siteId: "",                         // ← اسم النسخة في السجل المشترك (فاضي = من رابط الصفحة)
  adminCode: "OFFICE-2026",
  storageKey: "template_system_v1",   // ← مساحة التخزين المحلي في المتصفح
  sheetId: "1NgFt_SpbnyvyHlZHckNvme4uZkqrbUKb_XkyII0tvMc",
  sheetUrl: "https://docs.google.com/spreadsheets/d/1NgFt_SpbnyvyHlZHckNvme4uZkqrbUKb_XkyII0tvMc/edit",
  vodafone: "01000000000",
  phone: "",                          // ← رقم المكتب من office.json (فاضي = مايتعرضش)
  deposit: 200,
  statuses: ["جديد", "قيد المراجعة", "محدد له ميعاد", "مكتمل"],
  payStates: ["لا يوجد", "بانتظار تأكيد التحويل", "مؤكد"]
};

var Store = (function () {
  var TIMEOUT = 25000;
  var configPromise = null;

  function pad(n) { return (n < 10 ? "0" : "") + n; }

  function today() {
    var d = new Date();
    return d.getFullYear() + "-" + pad(d.getMonth() + 1) + "-" + pad(d.getDate());
  }

  function stamp() {
    var d = new Date();
    return today() + " " + pad(d.getHours()) + ":" + pad(d.getMinutes());
  }

  /* اسم النسخة في السجل المشترك: من office.json لو محدد، وإلا من رابط الصفحة.
     كده كل نسخة من القالب (لينك مختلف) ليها بيانات منفصلة لوحدها. */
  function siteName() {
    if (SYSTEM.siteId) return String(SYSTEM.siteId).trim();
    try {
      var host = location.host || "";
      var path = (location.pathname || "").replace(/\/[^\/]*$/, "").replace(/\/+$/, "");
      var raw = (host + path).toLowerCase();
      if (raw) return raw.replace(/[^a-z0-9.\-]+/g, "-").replace(/^-+|-+$/g, "").slice(0, 120);
    } catch (e) {}
    return SYSTEM.storageKey;
  }

  /* إعدادات المكتب بتتقرأ من office.json وقت التشغيل: تغيير واحد في الملف بيكفي. */
  function ready() {
    if (configPromise) return configPromise;
    configPromise = new Promise(function (resolve) {
      var done = false;
      var finish = function () { if (!done) { done = true; resolve(SYSTEM); } };
      if (typeof fetch !== "function") { finish(); return; }
      var timer = setTimeout(finish, 6000);
      fetch("office.json?t=" + Date.now(), { cache: "no-store" })
        .then(function (r) { return r.ok ? r.json() : null; })
        .then(function (cfg) {
          if (cfg) {
            if (typeof cfg.endpoint === "string") SYSTEM.endpoint = cfg.endpoint.trim();
            if (cfg.site_id) SYSTEM.siteId = String(cfg.site_id).trim();
            if (cfg.admin_code) SYSTEM.adminCode = String(cfg.admin_code);
            if (cfg.storage_key) SYSTEM.storageKey = String(cfg.storage_key);
            if (cfg.vodafone) SYSTEM.vodafone = String(cfg.vodafone);
            if (cfg.deposit != null && !isNaN(Number(cfg.deposit))) SYSTEM.deposit = Number(cfg.deposit);
            if (cfg.sheet_url) SYSTEM.sheetUrl = String(cfg.sheet_url);
            if (cfg.sheet_id) SYSTEM.sheetId = String(cfg.sheet_id);
            if (typeof cfg.office_email === "string") SYSTEM.officeEmail = cfg.office_email.trim();
            if (typeof cfg.whatsapp === "string") SYSTEM.whatsapp = cfg.whatsapp.trim();
            if (typeof cfg.phone === "string") SYSTEM.phone = cfg.phone.trim();
          }
          clearTimeout(timer);
          finish();
          try { document.dispatchEvent(new Event("system:config")); } catch (e) {}
        })
        .catch(function () { clearTimeout(timer); finish(); });
    });
    return configPromise;
  }

  function online() { return !!SYSTEM.endpoint; }

  /* ---------- التخزين المحلي (نفس السلوك القديم بالظبط) ---------- */
  function seed() {
    var base = [
      ["AL-261220-1001", "2026-12-20", "عميل تجريبي 1", "01000000001", "عقارية أو إيجار", "نزاع إيجار منتهٍ — بيانات تجريبية", "جديد", "", "", "لا يوجد", ""],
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
    return { requests: requests, appointments: appointments, cases: [], hearings: [], clients: [], seq: 1005 };
  }

  function read() {
    try {
      var raw = localStorage.getItem(SYSTEM.storageKey);
      if (!raw) { var s = seed(); localStorage.setItem(SYSTEM.storageKey, JSON.stringify(s)); return s; }
      var db = JSON.parse(raw);
      if (!db || !Array.isArray(db.requests)) throw new Error("bad");
      if (!Array.isArray(db.cases)) db.cases = [];
      if (!Array.isArray(db.hearings)) db.hearings = [];
      if (!Array.isArray(db.clients)) db.clients = [];
      if (!Array.isArray(db.deadlines)) db.deadlines = [];
      return db;
    } catch (e) {
      var fresh = seed();
      try { localStorage.setItem(SYSTEM.storageKey, JSON.stringify(fresh)); } catch (e2) {}
      return fresh;
    }
  }

  function write(db) {
    try { localStorage.setItem(SYSTEM.storageKey, JSON.stringify(db)); } catch (e) {}
  }

  function nextNumber(db) {
    db.seq = (db.seq || 1000) + 1;
    var d = new Date();
    return "AL-" + String(d.getFullYear()).slice(2) + pad(d.getMonth() + 1) + pad(d.getDate()) + "-" + db.seq;
  }

  function find(db, number, phone) {
    return db.requests.filter(function (r) {
      return String(r.number).toUpperCase() === String(number).toUpperCase() && String(r.phone) === String(phone);
    })[0];
  }

  /* ---------- المحلي ---------- */
  var local = {
    create: function (data) {
      var db = read();
      var number = nextNumber(db);
      var req = {
        number: number, createdAt: today(), name: data.name, phone: data.phone,
        type: data.type, details: data.details, status: "جديد",
        appointment: "", payRef: "", payStatus: "لا يوجد", note: "", updatedAt: stamp()
      };
      db.requests.unshift(req);
      write(db);
      return { ok: true, number: number, request: req };
    },
    track: function (number, phone) {
      var req = find(read(), number, phone);
      return req ? { ok: true, request: req } : { ok: false, error: "لا يوجد طلب بهذا الرقم والموبايل." };
    },
    pay: function (number, phone, ref) {
      var db = read();
      var req = find(db, number, phone);
      if (!req) return { ok: false, error: "لا يوجد طلب بهذا الرقم والموبايل." };
      req.payRef = ref;
      req.payStatus = "بانتظار تأكيد التحويل";
      req.updatedAt = stamp();
      write(db);
      return { ok: true, request: req };
    },
    admin: function (payload) {
      var db = read();
      if (payload.code !== SYSTEM.adminCode) return { ok: false, error: "رمز الدخول غير صحيح." };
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
      } else if (payload.op === "saveCase") {
        var cid = payload.id || ("C-" + Date.now());
        var existingCase = db.cases.filter(function (c) { return c.id === cid; })[0];
        if (!payload.phone || !payload.title) return { ok: false, error: "لازم رقم موبايل العميل وموضوع القضية." };
        var caseDoc = {
          id: cid, phone: String(payload.phone).replace(/[^\d]/g, ""), name: payload.name || "",
          title: payload.title, court: payload.court || "", caseNo: payload.caseNo || "",
          type: payload.type || "", status: payload.status || "قيد النظر", note: payload.note || "",
          createdAt: existingCase ? existingCase.createdAt : stamp(), updatedAt: stamp()
        };
        if (existingCase) db.cases[db.cases.indexOf(existingCase)] = caseDoc;
        else db.cases.push(caseDoc);
      } else if (payload.op === "deleteCase") {
        db.cases = db.cases.filter(function (c) { return c.id !== payload.id; });
        db.hearings = db.hearings.filter(function (h) { return h.caseId !== payload.id; });
        db.deadlines = (db.deadlines || []).filter(function (d) { return d.caseId !== payload.id; });
      } else if (payload.op === "saveHearing") {
        if (!payload.caseId || !payload.date) return { ok: false, error: "لازم القضية وتاريخ الجلسة." };
        if (!db.cases.some(function (c) { return c.id === payload.caseId; })) return { ok: false, error: "القضية غير موجودة." };
        var hid = payload.id || ("H-" + Date.now());
        var existingH = db.hearings.filter(function (h) { return h.id === hid; })[0];
        var hearingDoc = {
          id: hid, caseId: payload.caseId, date: payload.date, time: payload.time || "",
          court: payload.court || "", caseNo: payload.caseNo || "", type: payload.type || "جلسة",
          note: payload.note || "", createdAt: existingH ? existingH.createdAt : stamp(), updatedAt: stamp()
        };
        if (existingH) db.hearings[db.hearings.indexOf(existingH)] = hearingDoc;
        else db.hearings.push(hearingDoc);
      } else if (payload.op === "deleteHearing") {
        db.hearings = db.hearings.filter(function (h) { return h.id !== payload.id; });
      } else if (payload.op === "saveDeadline") {
        if (!payload.title) return { ok: false, error: "اكتب عنوان الميعاد." };
        if (!payload.date) return { ok: false, error: "لازم تاريخ الميعاد." };
        var did = payload.id || ("D-" + Date.now());
        var existingD = db.deadlines.filter(function (d) { return d.id === did; })[0];
        var dDoc = {
          id: did, caseId: payload.caseId || "", title: payload.title, kind: payload.kind || "ميعاد قانوني",
          date: payload.date, time: payload.time || "", note: payload.note || "",
          assignedTo: payload.assignedTo || "", done: existingD ? !!existingD.done : false,
          doneAt: existingD ? existingD.doneAt || "" : "",
          createdAt: existingD ? existingD.createdAt : stamp(), updatedAt: stamp()
        };
        if (existingD) db.deadlines[db.deadlines.indexOf(existingD)] = dDoc;
        else db.deadlines.push(dDoc);
      } else if (payload.op === "deleteDeadline") {
        db.deadlines = db.deadlines.filter(function (d) { return d.id !== payload.id; });
      } else if (payload.op === "deadlineDone") {
        var d2 = db.deadlines.filter(function (d) { return d.id === payload.id; })[0];
        if (d2) {
          d2.done = payload.done == null ? !d2.done : !!payload.done;
          d2.doneAt = d2.done ? stamp() : "";
          d2.updatedAt = stamp();
        }
      } else if (payload.op === "setClientPassword") {
        if (!payload.phone) return { ok: false, error: "رقم الموبايل مطلوب." };
        if (String(payload.password || "").length < 6) return { ok: false, error: "كلمة السر لازم 6 حروف أو أرقام على الأقل." };
        var phoneKey = String(payload.phone).replace(/[^\d]/g, "");
        var cl = db.clients.filter(function (c) { return c.phone === phoneKey; })[0];
        if (!cl) { cl = { phone: phoneKey, name: payload.name || "" }; db.clients.push(cl); }
        cl.hasPassword = true;   // الوضع المحلي لا يجري تحققًا حقيقيًا
      } else if (payload.op === "deleteRequest") {
        var at = -1;
        for (var i = 0; i < db.requests.length; i++) {
          if (String(db.requests[i].number).toUpperCase() === String(payload.number).toUpperCase()) { at = i; break; }
        }
        if (at < 0) return { ok: false, error: "الطلب غير موجود." };
        db.requests.splice(at, 1);
      }
      write(db);
      return { ok: true, requests: db.requests, appointments: db.appointments, cases: db.cases, hearings: db.hearings, deadlines: db.deadlines || [], clients: localClients_(db) };
    }
  };

  function localClients_(db) {
    var map = {};
    function touch(phone, name) {
      var p = String(phone || "").replace(/[^\d]/g, "");
      if (!p) return null;
      if (!map[p]) map[p] = { phone: p, name: "", cases: 0, requests: 0, hasPassword: false, nextHearing: "" };
      if (name && !map[p].name) map[p].name = name;
      return map[p];
    }
    db.requests.forEach(function (r) { var c = touch(r.phone, r.name); if (c) c.requests++; });
    db.cases.forEach(function (c) { var row = touch(c.phone, c.name); if (row) row.cases++; });
    db.clients.forEach(function (cl) { var row = touch(cl.phone, cl.name); if (row) row.hasPassword = !!cl.hasPassword; });
    db.hearings.forEach(function (h) {
      var parent = db.cases.filter(function (c) { return c.id === h.caseId; })[0];
      if (!parent) return;
      var row = map[String(parent.phone).replace(/[^\d]/g, "")];
      if (!row) return;
      var at = String(h.date + " " + (h.time || "00:00"));
      if (!row.nextHearing || at < row.nextHearing) row.nextHearing = at;
    });
    var out = [];
    for (var k in map) if (Object.prototype.hasOwnProperty.call(map, k)) out.push(map[k]);
    return out;
  }

  /* ---------- المتصل ---------- */
  function post(payload) {
    var ctrl = typeof AbortController !== "undefined" ? new AbortController() : null;
    var timer = ctrl ? setTimeout(function () { ctrl.abort(); }, TIMEOUT) : null;
    var body = {};
    for (var k in payload) if (Object.prototype.hasOwnProperty.call(payload, k)) body[k] = payload[k];
    body.site = siteName();
    return fetch(SYSTEM.endpoint, {
      method: "POST",
      mode: "cors",
      headers: { "Content-Type": "text/plain;charset=utf-8" },
      body: JSON.stringify(body),
      signal: ctrl ? ctrl.signal : undefined
    }).then(function (r) {
      if (timer) clearTimeout(timer);
      return r.text();
    }).then(function (txt) {
      var data = null;
      try { data = JSON.parse(txt); } catch (e) { data = null; }
      if (!data || typeof data.ok !== "boolean") throw new Error("رد غير مفهوم من السجل");
      return data;
    });
  }

  /* إذا انقطعت الشبكة أو كان السجل غير متاح: نكمل محليًا بدل تعطّل الصفحة. */
  function run(payload, fallback) {
    return ready().then(function () {
      if (!online()) return fallback();
      return post(payload).then(function (res) {
        return res;
      }, function () {
        var res = fallback();
        res.local = true;
        res.warning = "السجل غير متاح الآن — سُجِّلت البيانات في هذا المتصفح مؤقتًا.";
        return res;
      });
    });
  }

  return {
    ready: ready,
    online: online,
    siteName: siteName,
    mode: function () { return online() ? "online" : "local"; },
    reset: function () { try { localStorage.removeItem(SYSTEM.storageKey); } catch (e) {} },

    create: function (data) {
      return run({ action: "create", data: data }, function () { return local.create(data); });
    },
    track: function (number, phone) {
      return run({ action: "track", number: number, phone: phone }, function () { return local.track(number, phone); });
    },
    pay: function (number, phone, ref) {
      return run({ action: "pay", number: number, phone: phone, ref: ref }, function () { return local.pay(number, phone, ref); });
    },
    clientLogin: function (phone, password) {
      return ready().then(function () {
        if (!online()) return { ok: false, error: "تعمل بوابة العميل عند تشغيل السجل المشترك." };
        return post({ action: "clientLogin", phone: phone, password: password });
      });
    },
    clientData: function (token) {
      return ready().then(function () {
        if (!online()) return { ok: false, error: "تعمل بوابة العميل عند تشغيل السجل المشترك." };
        return post({ action: "clientData", token: token });
      });
    },
    ownerState: function () {
      return ready().then(function () {
        if (!online()) return { ok: false, error: "تعمل لوحة المكتب عند تشغيل السجل المشترك." };
        return post({ action: "ownerState" });
      });
    },
    ownerLogin: function (login, password) {
      return ready().then(function () {
        if (!online()) return { ok: false, error: "تعمل لوحة المكتب عند تشغيل السجل المشترك." };
        return post({ action: "ownerLogin", login: login, password: password });
      });
    },
    ownerSetup: function (login, password) {
      return ready().then(function () {
        if (!online()) return { ok: false, error: "تعمل لوحة المكتب عند تشغيل السجل المشترك." };
        return post({ action: "ownerSetup", login: login, password: password });
      });
    },
    ownerLogout: function (token) {
      return ready().then(function () {
        if (!online()) return { ok: true };
        return post({ action: "ownerLogout", token: token });
      });
    },
    ownerChange: function (token, payload) {
      var body = { action: "ownerChange", token: token };
      for (var k in payload) if (Object.prototype.hasOwnProperty.call(payload, k)) body[k] = payload[k];
      return ready().then(function () {
        if (!online()) return { ok: false, error: "تعمل لوحة المكتب عند تشغيل السجل المشترك." };
        return post(body);
      });
    },
    staffLogin: function (phone, password) {
      return ready().then(function () {
        if (!online()) return { ok: false, error: "تعمل صفحة الفريق عند تشغيل السجل المشترك." };
        return post({ action: "staffLogin", phone: phone, password: password });
      });
    },
    staffData: function (token) {
      return ready().then(function () {
        if (!online()) return { ok: false, error: "تعمل صفحة الفريق عند تشغيل السجل المشترك." };
        return post({ action: "staffData", token: token });
      });
    },
    staffLogout: function (token) {
      return ready().then(function () {
        if (!online()) return { ok: true };
        return post({ action: "staffLogout", token: token });
      });
    },
    staffAdd: function (payload) {
      var body = {};
      for (var k in payload) if (Object.prototype.hasOwnProperty.call(payload, k)) body[k] = payload[k];
      body.action = "staffAdd";
      return ready().then(function () {
        if (!online()) return { ok: false, error: "تعمل صفحة الفريق عند تشغيل السجل المشترك." };
        return post(body);
      });
    },
    clientLogout: function (token) {
      return ready().then(function () {
        if (!online()) return { ok: true };
        return post({ action: "clientLogout", token: token });
      });
    },
    admin: function (payload) {
      var body = {};
      for (var k in payload) if (Object.prototype.hasOwnProperty.call(payload, k)) body[k] = payload[k];
      body.action = "admin";
      return run(body, function () { return local.admin(payload); });
    }
  };
})();
