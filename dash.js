/* لوحة المكتب — واجهة برنامج فعلي (نسخة تجريبية).
   بتقرأ وتكتب من نفس طبقة البيانات في system.js. */
(function () {
  "use strict";

  var KEY = "template_owner_token";
  /* يُحفظ الرمز على الجهاز حتى يضغط صاحبه «خروج» */
  function rememberCode(v) {
    try { localStorage.setItem(KEY, v); } catch (e) {}
    try { sessionStorage.setItem(KEY, v); } catch (e2) {}
  }
  function savedCode() {
    var v = "";
    try { v = localStorage.getItem(KEY) || ""; } catch (e) {}
    if (!v) { try { v = sessionStorage.getItem(KEY) || ""; } catch (e2) {} }
    return v;
  }
  function forgetCode() {
    try { localStorage.removeItem(KEY); } catch (e) {}
    try { sessionStorage.removeItem(KEY); } catch (e2) {}
  }
  var $ = function (id) { return document.getElementById(id); };
  var esc = function (s) {
    return String(s == null ? "" : s).replace(/[&<>"']/g, function (c) {
      return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c];
    });
  };
  var STATUSES = (window.SYSTEM && SYSTEM.statuses) || ["جديد", "قيد المراجعة", "محدد له ميعاد", "مكتمل"];

  var state = { code: "", token: "", ownerLogin: "", staffActivity: [], requests: [], appointments: [], cases: [], hearings: [], deadlines: [], documents: [], expenses: [], expenseTotals: { total: 0, month: 0, count: 0 }, clients: [], accounts: [], staff: [], reqAssign: {}, reminder: null, reminderTrigger: null, notify: null, events: [], totals: { fee: 0, paid: 0, balance: 0 }, q: "", filter: "all" };

  function pillClass(status) {
    return { "جديد": "pill-new", "قيد المراجعة": "pill-review", "محدد له ميعاد": "pill-booked", "مكتمل": "pill-done" }[status] || "pill-none";
  }
  function payPill(s) {
    if (s === "مؤكد") return '<span class="pill pill-ok">مؤكد</span>';
    if (s === "بانتظار تأكيد التحويل") return '<span class="pill pill-wait">بانتظار التأكيد</span>';
    return '<span class="pill pill-none">لا يوجد</span>';
  }
  function toast(msg) {
    var t = $("toast");
    if (!t) return;
    t.textContent = msg;
    t.classList.add("show");
    clearTimeout(t._h);
    t._h = setTimeout(function () { t.classList.remove("show"); }, 2200);
  }

  function api(payload) {
    var body = {};
    for (var k in payload) if (Object.prototype.hasOwnProperty.call(payload, k)) body[k] = payload[k];
    if (state.token) body.token = state.token;
    if (state.code) body.code = state.code;
    return Store.admin(body);
  }

  function load() {
    return api({ op: "list" }).then(function (res) {
      if (!res || !res.ok) return res;
      state.requests = res.requests || [];
      state.appointments = res.appointments || [];
      state.cases = res.cases || [];
      state.hearings = res.hearings || [];
      state.deadlines = res.deadlines || [];
      state.documents = res.documents || [];
      state.expenses = res.expenses || [];
      state.expenseTotals = res.expenseTotals || state.expenseTotals;
      if (res.wiped) state.wiped = res.wiped;
      state.clients = res.clients || [];
      state.accounts = res.accounts || [];
      state.staff = res.staff || [];
      state.staffActivity = res.staffActivity || [];
      state.reqAssign = res.reqAssign || {};
      state.reminder = res.reminder || null;
      state.reminderTrigger = res.reminderTrigger;
      state.notify = res.notify || null;
      state.events = res.events || [];
      state.totals = res.totals || { fee: 0, paid: 0, balance: 0 };
      render();
      bootstrapOfficeEmail();
      return res;
    });
  }

  /* إيميل المكتب في office.json يكفي: في المرة الأولى يُضبط التذكير والتنبيهات عليه تلقائيًا */
  var officeEmailDone = false;
  function bootstrapOfficeEmail() {
    if (officeEmailDone) return;
    var email = (window.SYSTEM && SYSTEM.officeEmail) ? String(SYSTEM.officeEmail).trim() : "";
    if (!email) return;
    if (state.reminder && state.reminder.email) { officeEmailDone = true; return; }
    if (!Store.online()) return;
    officeEmailDone = true;
    var hour = Number($("remindHour") ? $("remindHour").value : (state.reminder && state.reminder.hour) || 7);
    reminderAction({ op: "reminderSave", email: email, enabled: true, hour: hour },
      "ضُبط التذكير اليومي على إيميل المكتب الموجود في office.json (" + email + ").");
    notifyAction({ op: "notifySave", channel: "email", email: email }, "");
  }

  function filtered() {
    var q = state.q.trim().toLowerCase();
    return state.requests.filter(function (r) {
      if (state.filter !== "all" && r.status !== state.filter) return false;
      if (!q) return true;
      return (r.number + " " + r.name + " " + r.phone + " " + r.type).toLowerCase().indexOf(q) >= 0;
    });
  }

  function render() {
    var rs = state.requests;
    var counts = {};
    STATUSES.forEach(function (s) { counts[s] = 0; });
    rs.forEach(function (r) { counts[r.status] = (counts[r.status] || 0) + 1; });
    var waiting = rs.filter(function (r) { return r.payStatus === "بانتظار تأكيد التحويل"; }).length;

    if ($("kpis")) {
      $("kpis").innerHTML =
        kpi("إجمالي الطلبات", rs.length, "كل الطلبات المسجلة") +
        kpi("جديد", counts["جديد"] || 0, "يحتاج مراجعة") +
        kpi("محدد له ميعاد", counts["محدد له ميعاد"] || 0, "له موعد") +
        kpi("بانتظار تأكيد التحويل", waiting, "دفع يحتاج تأكيد") +
        kpi("جلسات قادمة", upcomingHearings(), nextHearingLabel()) +
        kpi("مواعيد قانونية", (state.deadlines || []).filter(function (d) { return !d.done; }).length, nextDeadlineLabel());
    }

    if ($("reqBody")) {
      var rows = filtered().map(rowHTML).join("");
      $("reqBody").innerHTML = rows || '<tr><td colspan="8"><div class="empty">لا توجد طلبات مطابقة.</div></td></tr>';
      if ($("reqCount")) $("reqCount").textContent = filtered().length + " من " + rs.length;
    }

    renderHub();
    renderAgenda();
    renderClients();
    renderMoney();
    renderCases();
    renderCourt();
    renderDeadlines();
    renderDeadlineMini();
    renderExpenses();
    renderCaseFile();
    renderTeam();
    renderAssign();
    renderReminder();
    renderNotify();
    renderOwner();
    if ($("lastSync")) $("lastSync").textContent = "آخر تحديث: " + new Date().toLocaleTimeString("ar-EG", { hour: "2-digit", minute: "2-digit" });
  }

  function kpi(label, val, hint) {
    return '<div class="kpi"><u>' + label + '</u><b>' + val + '</b><i>' + hint + "</i></div>";
  }

  function rowHTML(r) {
    var opts = STATUSES.map(function (s) {
      return '<option value="' + esc(s) + '"' + (s === r.status ? " selected" : "") + ">" + esc(s) + "</option>";
    }).join("");
    var at = r.appointment ? r.appointment.replace(" ", "T") : "";
    var payActions = r.payStatus === "بانتظار تأكيد التحويل"
      ? '<button class="btn-mini ok" data-act="pay" data-num="' + esc(r.number) + '">تأكيد التحويل</button>'
      : "";
    return '<tr data-num="' + esc(r.number) + '">' +
      '<td><span class="ref">' + esc(r.number) + '</span><br><span class="small muted">' + esc(r.createdAt) + "</span></td>" +
      '<td class="client"><b>' + esc(r.name) + '</b><small dir="ltr">' + esc(r.phone) + "</small></td>" +
      '<td>' + esc(r.type) + '<br><span class="small muted">' + esc((r.details || "").slice(0, 46)) + (r.details && r.details.length > 46 ? "…" : "") + "</span></td>" +
      '<td><select class="p-in" data-act="status" data-num="' + esc(r.number) + '">' + opts + "</select></td>" +
      '<td><input class="p-in" type="datetime-local" value="' + esc(at) + '" data-act="at" data-num="' + esc(r.number) + '"><div class="row-actions" style="margin-top:6px"><button class="btn-mini" data-act="saveAt" data-num="' + esc(r.number) + '">حفظ الميعاد</button></div></td>' +
      '<td>' + payPill(r.payStatus) + '<div class="row-actions" style="margin-top:6px">' + payActions + "</div></td>" +
      '<td data-label="المسؤول"><select class="p-in" data-act="assign" data-num="' + esc(r.number) + '">' + staffOptions(state.reqAssign[String(r.number).toUpperCase()]) + "</select></td>" +
      '<td><button class="btn-mini danger" data-act="del" data-num="' + esc(r.number) + '" type="button">حذف</button></td>' +
      "</tr>";
  }


  /* ---------- تواريخ وجلسات ---------- */
  function pad2(n) { return (n < 10 ? "0" : "") + n; }
  function todayStr() {
    var d = new Date();
    return d.getFullYear() + "-" + pad2(d.getMonth() + 1) + "-" + pad2(d.getDate());
  }
  function dayDiff(dateStr) {
    if (!dateStr) return null;
    var a = new Date(String(dateStr) + "T00:00:00");
    var b = new Date(todayStr() + "T00:00:00");
    if (isNaN(a.getTime())) return null;
    return Math.round((a.getTime() - b.getTime()) / 86400000);
  }
  function daysWord(n) {
    n = Math.abs(n);
    if (n === 1) return "يوم";
    if (n === 2) return "يومين";
    if (n >= 3 && n <= 10) return n + " أيام";
    return n + " يومًا";
  }
  function dayLabel(dateStr) {
    var n = dayDiff(dateStr);
    if (n === null) return "";
    if (n === 0) return "اليوم";
    if (n === 1) return "غدًا";
    if (n > 1) return "بعد " + daysWord(n);
    if (n === -1) return "أمس";
    return "فاتت من " + daysWord(n);
  }
  function byDate(a, b) { return String(a.date + " " + (a.time || "")).localeCompare(String(b.date + " " + (b.time || ""))); }
  function caseById(id) {
    return (state.cases || []).filter(function (c) { return String(c.id) === String(id); })[0];
  }
  function hearingsOf(id) {
    return (state.hearings || []).filter(function (h) { return String(h.caseId) === String(id); }).sort(byDate);
  }
  function upcomingHearings() {
    var t = todayStr();
    return (state.hearings || []).filter(function (h) { return String(h.date) >= t; }).length;
  }
  function nextHearingLabel() {
    var t = todayStr();
    var list = (state.hearings || []).filter(function (h) { return String(h.date) >= t; }).sort(byDate);
    if (!list.length) return "لا توجد جلسات مسجلة";
    return dayLabel(list[0].date) + " · " + list[0].date;
  }
  function openDeadlines() {
    return (state.deadlines || []).filter(function (d) { return !d.done; }).sort(byDate);
  }
  function nextDeadlineLabel() {
    var nx = openDeadlines()[0];
    return nx ? nx.title + " · " + dayLabel(nx.date) : "لا توجد مواعيد مفتوحة";
  }

  /* قايمة مختصرة في صفحة الأجندة، عشان المواعيد القانونية تبان جنب الجلسات */
  function renderDeadlineMini() {
    var body = $("deadlineMini");
    if (!body) return;
    var list = openDeadlines();
    if ($("deadlineMiniCount")) $("deadlineMiniCount").textContent = list.length ? list.length + " ميعاد مفتوح" : "";
    if (!list.length) {
      body.innerHTML = '<tr><td colspan="6"><div class="empty">لا توجد مواعيد قانونية مفتوحة.</div></td></tr>';
      return;
    }
    body.innerHTML = list.slice(0, 6).map(function (d) {
      var c = d.caseId ? (caseById(d.caseId) || {}) : {};
      var n = dayDiff(d.date);
      return '<tr' + (n !== null && n < 0 ? ' class="late-row"' : '') + '>' +
        '<td class="client"><b>' + esc(d.title || "") + '</b></td>' +
        '<td>' + esc(d.kind || "ميعاد قانوني") + '</td>' +
        '<td dir="ltr">' + esc(d.date) + (d.time ? ' · ' + esc(d.time) : '') + '</td>' +
        '<td>' + (n !== null && n < 0 ? '<span class="pill pill-wait">فات</span>' : esc(dayLabel(d.date))) + '</td>' +
        '<td>' + esc(c.name || "—") + '</td>' +
        '<td>' + esc(staffName(d.assignedTo || c.assignedTo || "") || "—") + '</td></tr>';
    }).join("");
  }

  function waNumber(phone) {
    var d = String(phone || "").replace(/[^\d]/g, "");
    if (d.indexOf("0020") === 0) d = d.slice(4);
    if (d.indexOf("20") === 0 && d.length > 10) return d;
    if (d.charAt(0) === "0") return "20" + d.slice(1);
    return d;
  }
  function waReminder(h, c) {
    var text = "تذكير بجلسة يوم " + h.date + (h.time ? " الساعة " + h.time : "") +
      (h.court || (c && c.court) ? " في " + (h.court || c.court) : "") +
      (h.caseNo || (c && c.caseNo) ? "، قضية رقم " + (h.caseNo || c.caseNo) : "") +
      (c && c.title ? " (" + c.title + ")" : "") +
      ". مكتب المحاماة والاستشارات القانونية.";
    return "https://wa.me/" + waNumber(c ? c.phone : "") + "?text=" + encodeURIComponent(text);
  }


  /* ---------- الفريق والإسناد ---------- */
  function staffOptions(selected) {
    var opts = '<option value="">بدون إسناد</option>';
    var found = false;
    (state.staff || []).forEach(function (x) {
      var isSel = String(selected || '') === String(x.id);
      if (!x.active && !isSel) return;
      if (isSel) found = true;
      opts += '<option value="' + esc(x.id) + '"' + (isSel ? " selected" : "") + ">" + esc(x.name) + (x.active ? "" : " (غير مُفعَّل)") + "</option>";
    });
    if (selected && !found) {
      opts += '<option value="' + esc(selected) + '" selected>(ليس في الفريق)</option>';
    }
    return opts;
  }
  function staffName(id) {
    var s = (state.staff || []).filter(function (x) { return String(x.id) === String(id); })[0];
    return s ? s.name : "";
  }
  function roleLabel(r) { return r === "lawyer" ? "محامي" : "مساعد"; }
  function assignedCount(id) {
    var n = 0;
    (state.cases || []).forEach(function (c) { if (String(c.assignedTo || '') === String(id)) n++; });
    (state.hearings || []).forEach(function (h) { if (String(h.assignedTo || '') === String(id)) n++; });
    Object.keys(state.reqAssign || {}).forEach(function (k) { if (String(state.reqAssign[k]) === String(id)) n++; });
    return n;
  }

  function renderHub() {
    if (!$("hub")) return;
    var counts = {
      requests: (state.requests || []).length,
      clients: (state.clients || []).length,
      hearings: (state.hearings || []).length,
      deadlines: (state.deadlines || []).filter(function (d) { return !d.done; }).length,
      expenses: (state.expenses || []).length,
      accounts: (state.accounts || []).length,
      staff: (state.staff || []).length
    };
    Array.prototype.forEach.call(document.querySelectorAll("[data-count]"), function (el) {
      var k = el.getAttribute("data-count");
      el.textContent = counts[k] == null ? "—" : String(counts[k]);
    });
  }

  function lastActivityOf(id) {
    var list = (state.staffActivity || []).filter(function (a) { return String(a.staffId) === String(id); });
    return list.length ? list[0] : null;
  }

  function renderTeam() {
    if (!$("teamBody")) return;
    var list = state.staff || [];
    if ($("teamCount")) $("teamCount").textContent = list.length + " حساب";
    $("teamBody").innerHTML = list.length ? list.map(function (s2) {
      return '<tr data-staff="' + esc(s2.id) + '">' +
        '<td class="client"><b>' + esc(s2.name) + '</b></td>' +
        '<td dir="ltr" data-label="الموبايل">' + esc(s2.phone) + '</td>' +
        '<td data-label="الدور">' + roleLabel(s2.role) + (s2.canAssign ? ' <span class="pill pill-none">يسند</span>' : '') + '</td>' +
        '<td data-label="كلمة السر">' + (s2.hasPassword ? '<span class="pill pill-ok">مفعّلة</span>' : '<span class="pill pill-wait">غير محددة</span>') + '</td>' +
        '<td data-label="الملف المسند">' + assignedCount(s2.id) + '</td>' +
        '<td data-label="آخر نشاط">' + (function () {
          var la = lastActivityOf(s2.id);
          return la ? '<span class="small muted" dir="ltr">' + esc(la.at) + '</span><br><span class="small">' + esc(la.text.slice(0, 70)) + '</span>'
                    : '<span class="small muted">لا يوجد نشاط مسجل</span>';
        })() + '</td>' +
        '<td data-label="الحالة">' + (s2.active ? '<span class="pill pill-ok">مُفعَّل</span>' : '<span class="pill pill-none">موقوف</span>') + '</td>' +
        '<td data-label="إجراء"><div class="row-actions">' +
        '<button class="btn-mini" data-act="stedit" data-staff="' + esc(s2.id) + '" type="button">تعديل</button>' +
        '<button class="btn-mini" data-act="stpw" data-staff="' + esc(s2.id) + '" type="button">كلمة السر</button>' +
        '<button class="btn-mini danger" data-act="stdel" data-staff="' + esc(s2.id) + '" type="button">حذف</button>' +
        '</div></td></tr>';
    }).join("") : '<tr><td colspan="8"><div class="empty">لا توجد حسابات للفريق بعد. اضغط «محامي أو مساعد جديد».</div></td></tr>';
    renderActivity();
  }

  function renderActivity() {
    if (!$("activityBody")) return;
    var list = (state.staffActivity || []).slice(0, 60);
    $("activityBody").innerHTML = list.length ? list.map(function (a) {
      return '<tr><td data-label="الوقت" dir="ltr"><span class="small">' + esc(a.at) + '</span></td>' +
        '<td data-label="مين" class="client"><b>' + esc(a.staffName || '') + '</b></td>' +
        '<td data-label="ما تم">' + esc(a.text || '') + '</td></tr>';
    }).join("") : '<tr><td colspan="3"><div class="empty">لا يوجد نشاط مسجل بعد. أي ملاحظة أو جلسة أو تغيير حالة من الفريق يظهر هنا.</div></td></tr>';
  }

  function renderAssign() {
    if (!$("assignBody")) return;
    var rows = [];
    (state.cases || []).forEach(function (c) {
      if (!c.assignedTo) return;
      rows.push('<tr><td data-label="النوع">قضية</td><td class="client"><b>' + esc(c.title || "") + '</b><small>' + esc(c.name || "") + '</small></td><td data-label="المسؤول">' + esc(staffName(c.assignedTo)) + '</td></tr>');
    });
    (state.hearings || []).forEach(function (h) {
      if (!h.assignedTo) return;
      var c = caseById(h.caseId) || {};
      rows.push('<tr><td data-label="النوع">جلسة</td><td class="client"><b>' + esc((c.title || "جلسة") + " · " + (h.date || "")) + '</b><small>' + esc(h.time || "") + '</small></td><td data-label="المسؤول">' + esc(staffName(h.assignedTo)) + '</td></tr>');
    });
    Object.keys(state.reqAssign || {}).forEach(function (num) {
      if (!state.reqAssign[num]) return;
      var r = (state.requests || []).filter(function (x) { return String(x.number).toUpperCase() === String(num); })[0] || {};
      rows.push('<tr><td data-label="النوع">طلب</td><td class="client"><b dir="ltr">' + esc(num) + '</b><small>' + esc(r.name || "") + '</small></td><td data-label="المسؤول">' + esc(staffName(state.reqAssign[num])) + '</td></tr>');
    });
    $("assignBody").innerHTML = rows.length ? rows.join("") : '<tr><td colspan="3"><div class="empty">لا يوجد شيء مسند إلى أي شخص بعد. الإسناد من صفحة القضية أو الجلسة أو الطلب.</div></td></tr>';
  }

  /* ---------- الموكلون ---------- */
  function renderClients() {
    var list = state.clients || [];
    if ($("clientsCount")) $("clientsCount").textContent = list.length + " موكل";
    if (!$("clientsBody")) return;
    $("clientsBody").innerHTML = list.length ? list.map(function (c) {
      return '<tr data-phone="' + esc(c.phone) + '">' +
        '<td class="client"><b>' + esc(c.name || "بدون اسم") + '</b></td>' +
        '<td dir="ltr" data-label="الموبايل">' + esc(c.phone) + '</td>' +
        '<td data-label="قضايا">' + (c.cases || 0) + '</td>' +
        '<td data-label="طلبات">' + (c.requests || 0) + '</td>' +
        '<td data-label="البوابة">' + (c.hasPassword ? '<span class="pill pill-ok">مفعّلة</span>' : '<span class="pill pill-none">مقفولة</span>') +
        (c.nextHearing ? '<br><span class="small muted">أقرب جلسة ' + esc(c.nextHearing) + '</span>' : '') + '</td>' +
        '<td data-label="إجراء"><button class="btn-mini" data-act="pw" data-phone="' + esc(c.phone) + '" type="button">' +
        (c.hasPassword ? "تغيير كلمة السر" : "كلمة سر") + '</button></td>' +
        '</tr>';
    }).join("") : '<tr><td colspan="6"><div class="empty">لا يوجد موكلون بعد. أول طلب أو قضية يضيف العميل هنا.</div></td></tr>';
  }


  /* ---------- حسابات الموكلين: كل الحساب بالقروش ---------- */
  function fmtP(p) {
    var n = Math.abs(parseInt(p, 10) || 0);
    var egp = Math.floor(n / 100);
    var cents = n % 100;
    var s = String(egp).replace(/\B(?=(\d{3})+(?!\d))/g, ",");
    return (p < 0 ? "-" : "") + s + "." + (cents < 10 ? "0" : "") + cents + " ج.م";
  }
  function accountOf(phone) {
    return (state.accounts || []).filter(function (a) { return String(a.phone) === String(phone); })[0] || null;
  }
  function clientName(phone) {
    var c = (state.clients || []).filter(function (x) { return String(x.phone) === String(phone); })[0];
    return c && c.name ? c.name : phone;
  }

  function renderMoney() {
    if (!$("moneyBody")) return;
    var t = state.totals || { fee: 0, paid: 0, balance: 0 };
    $("moneyTotals").innerHTML =
      '<div class="mt"><u>إجمالي الرسوم</u><b>' + fmtP(t.fee) + '</b></div>' +
      '<div class="mt"><u>المحصّل</u><b>' + fmtP(t.paid) + '</b></div>' +
      '<div class="mt"><u>المتبقي</u><b>' + fmtP(t.balance) + '</b></div>';
    /* يظهر كل موكل هنا، حتى لو لم يكن له حساب بعد، لتحديد الرسوم من البداية */
    var phones = {};
    (state.clients || []).forEach(function (c) { phones[c.phone] = true; });
    (state.accounts || []).forEach(function (a) { phones[a.phone] = true; });
    var list = Object.keys(phones).map(function (ph) {
      return accountOf(ph) || { phone: ph, fee: 0, paid: 0, balance: 0, payments: [] };
    }).sort(function (a, b) {
      return String(clientName(a.phone)).localeCompare(String(clientName(b.phone)), "ar");
    });
    $("moneyBody").innerHTML = list.length ? list.map(function (a) {
      var state2 = (!a.fee && !a.paid) ? '<span class="pill pill-none">بدون رسوم</span>'
        : (a.balance > 0 ? '<span class="pill pill-wait">متبقي</span>'
          : (a.balance < 0 ? '<span class="pill pill-review">دفع زيادة</span>' : '<span class="pill pill-ok">مسدد</span>'));
      return '<tr data-phone="' + esc(a.phone) + '">' +
        '<td class="client"><b>' + esc(clientName(a.phone)) + '</b><small dir="ltr">' + esc(a.phone) + '</small></td>' +
        '<td class="num" data-label="الرسوم">' + fmtP(a.fee) + '</td>' +
        '<td class="num" data-label="المدفوع">' + fmtP(a.paid) + '</td>' +
        '<td class="num" data-label="المتبقي"><b>' + fmtP(a.balance) + '</b></td>' +
        '<td data-label="الحالة">' + state2 + '</td>' +
        '<td data-label="إجراء"><div class="row-actions">' +
        '<button class="btn-mini" data-act="pay2" data-phone="' + esc(a.phone) + '" type="button">دفعة</button>' +
        '<button class="btn-mini" data-act="fee" data-phone="' + esc(a.phone) + '" type="button">الرسوم</button>' +
        '<button class="btn-mini" data-act="stmt" data-phone="' + esc(a.phone) + '" type="button">كشف</button>' +
        '</div></td></tr>';
    }).join("") : '<tr><td colspan="6"><div class="empty">لا يوجد موكلون بعد. أول قضية أو طلب يضيف العميل هنا، ثم تُحدد الرسوم.</div></td></tr>';
  }

  var payPhone = "", feePhone = "", stmtPhone = "", revTarget = "";

  function openFee(phone) {
    var a = accountOf(phone);
    feePhone = phone;
    $("feeWho").textContent = clientName(phone) + " · " + phone;
    $("feeAmount").value = a && a.fee ? (a.fee / 100).toFixed(2) : "";
    $("feeModal").hidden = false;
    $("feeAmount").focus();
  }
  function saveFee() {
    var v = ($("feeAmount").value || "").trim();
    if (!v) { toast("اكتب مبلغ الرسوم."); return; }
    var phone = feePhone;
    $("feeModal").hidden = true;
    refreshAfter(api({ code: state.code, op: "setFee", phone: phone, feeEgp: v }));
  }

  function openPay(phone) {
    if ($("payClientWrap")) { $("payClientWrap").hidden = true; }
    payPhone = phone;
    $("payWho").textContent = clientName(phone) + " · " + phone;
    $("payAmount").value = "";
    $("payDate").value = todayStr();
    $("payMethod").value = "كاش";
    $("payNote").value = "";
    $("payModal").hidden = false;
    $("payAmount").focus();
  }
  function savePay() {
    var v = ($("payAmount").value || "").trim();
    if (!v) { toast("اكتب مبلغ الدفعة."); return; }
    var phoneForPay = payPhone;
    if ($("payClient") && $("payClientWrap") && !$("payClientWrap").hidden) phoneForPay = $("payClient").value;
    if (!phoneForPay) { toast("اختار الموكل."); return; }
    var body = {
      code: state.code, op: "addPayment", phone: phoneForPay, amountEgp: v,
      date: $("payDate").value || todayStr(), method: $("payMethod").value, note: $("payNote").value.trim()
    };
    $("payModal").hidden = true;
    refreshAfter(api(body));
  }

  function openStmt(phone) {
    var a = accountOf(phone);
    stmtPhone = phone;
    $("stmtWho").textContent = clientName(phone) + " · " + phone;
    if (!a) { $("stmtBody").innerHTML = '<div class="empty">لا يوجد حساب.</div>'; }
    else {
      var rows = (a.payments || []).map(function (p) {
        var isRev = p.kind === "reversal";
        return '<div class="stmt-row' + (isRev ? " rev" : "") + '">' +
          '<span dir="ltr" class="num">' + esc(p.date) + '</span>' +
          '<span>' + esc(p.method || "") + (p.note ? " · " + esc(p.note) : "") + (isRev ? " (عكس)" : "") + '</span>' +
          '<span class="num">' + fmtP(p.amount) + '</span>' +
          '<span class="small muted">' + esc(p.by || "") + '</span>' +
          '<span>' + (isRev ? "" : '<button class="btn-mini" data-act="rev" data-id="' + esc(p.id) + '" type="button">عكس</button>') + '</span>' +
          '</div>';
      }).join("");
      $("stmtBody").innerHTML =
        '<div class="stmt-sum"><span>الرسوم: <b>' + fmtP(a.fee) + '</b></span><span>المدفوع: <b>' + fmtP(a.paid) + '</b></span><span>المتبقي: <b>' + fmtP(a.balance) + '</b></span></div>' +
        (rows || '<div class="empty">لا توجد دفعات مسجلة.</div>');
    }
    $("stmtModal").hidden = false;
  }

  function askReverse(id) {
    var a = accountOf(stmtPhone);
    var p = a && (a.payments || []).filter(function (x) { return String(x.id) === String(id); })[0];
    if (!p) return;
    revTarget = id;
    $("revText").textContent = "هتعكس دفعة " + fmtP(p.amount) + " بتاريخ " + p.date + " للعميل " + clientName(stmtPhone) + "؟";
    $("revModal").hidden = false;
  }
  function doReverse() {
    var id = revTarget;
    $("revModal").hidden = true;
    refreshAfter(api({ code: state.code, op: "reversePayment", phone: stmtPhone, paymentId: id }));
    $("stmtModal").hidden = true;
  }

  /* ---------- القضايا ---------- */
  function renderCases() {
    if (!$("casesBody")) return;
    var list = (state.cases || []).slice().sort(function (a, b) { return String(b.updatedAt).localeCompare(String(a.updatedAt)); });
    $("casesBody").innerHTML = list.length ? list.map(function (c) {
      var hs = hearingsOf(c.id);
      var next = hs.filter(function (h) { return dayDiff(h.date) >= 0; })[0];
      return '<tr data-case="' + esc(c.id) + '">' +
        '<td><b>' + esc(c.title) + '</b><br><span class="small muted">' + esc(c.type || "") + '</span></td>' +
        '<td class="client"><b>' + esc(c.name || "") + '</b><small dir="ltr">' + esc(c.phone) + '</small></td>' +
        '<td>' + esc(c.court || "غير محدد") + '</td>' +
        '<td dir="ltr">' + esc(c.caseNo || "غير محدد") + '</td>' +
        '<td>' + esc(c.status || "") + '</td>' +
        '<td>' + hs.length + (next ? '<br><span class="small muted">' + esc(next.date + " " + (next.time || "")) + '</span>' : "") + '</td>' +
        '<td><div class="row-actions">' +
        '<button class="btn-mini primary" data-act="cfile" data-case="' + esc(c.id) + '" type="button">ملف القضية</button>' +
        '<button class="btn-mini" data-act="docs" data-case="' + esc(c.id) + '" type="button">مستندات (' + docsCount(c.id) + ')</button>' +
        '<button class="btn-mini" data-act="hnew" data-case="' + esc(c.id) + '" type="button">جلسة</button>' +
        '<button class="btn-mini" data-act="cedit" data-case="' + esc(c.id) + '" type="button">تعديل القضية</button>' +
        '<button class="btn-mini danger" data-act="cdel" data-case="' + esc(c.id) + '" type="button">حذف</button>' +
        '</div></td></tr>';
    }).join("") : '<tr><td colspan="7"><div class="empty">لا توجد قضايا مسجلة. اضغط «قضية جديدة».</div></td></tr>';
  }

  /* ---------- الأجندة القضائية ---------- */
  function dayName(dateStr) {
    try {
      var d = new Date(String(dateStr) + "T00:00:00");
      if (isNaN(d.getTime())) return "";
      return d.toLocaleDateString("ar-EG", { weekday: "long" });
    } catch (e) { return ""; }
  }

  function renderCourt() {
    var body = $("courtBody");
    if (!body) return;
    var list = (state.hearings || []).slice().sort(byDate);
    if ($("courtCount")) $("courtCount").textContent = list.length ? list.length + " جلسة" : "";
    if (!list.length) {
      body.innerHTML = '<tr><td colspan="9"><div class="empty">لا توجد جلسات مسجلة. اضغط «جلسة جديدة».</div></td></tr>';
      if ($("printRange")) $("printRange").textContent = "";
      return;
    }
    var t = todayStr();
    var upcoming = list.filter(function (h) { return String(h.date) >= t; });
    var nextH = upcoming[0] || {};
    body.innerHTML = list.map(function (h) {
      var c = caseById(h.caseId) || {};
      var isNext = String(h.id) === String(nextH.id);
      var isPast = String(h.date) < t;
      return '<tr class="' + (isNext ? "next-row" : "") + (isPast ? " past-row" : "") + '" data-h="' + esc(h.id) + '">' +
        '<td data-label="التاريخ" dir="ltr"><b>' + esc(h.date) + "</b>" +
          (isNext ? ' <span class="pill pill-booked">الجلسة التالية</span>' : "") + "</td>" +
        '<td data-label="اليوم">' + esc(dayName(h.date)) + "</td>" +
        '<td data-label="الوقت" dir="ltr">' + esc(h.time || "—") + "</td>" +
        '<td data-label="المحكمة">' + esc(h.court || c.court || "—") + "</td>" +
        '<td data-label="رقم القضية" dir="ltr">' + esc(h.caseNo || c.caseNo || "—") + "</td>" +
        '<td data-label="الموكل" class="client">' + esc(c.name || "") + '<small dir="ltr">' + esc(c.phone || "") + "</small></td>" +
        '<td data-label="نوع الجلسة">' + esc(h.type || "جلسة") + "</td>" +
        '<td data-label="ملاحظات">' + esc(h.note || "") + "</td>" +
        '<td data-label="إجراء" class="no-print"><div class="row-actions">' +
          '<a class="btn-mini" href="case.html?case=' + encodeURIComponent(h.caseId) + '&h=' + encodeURIComponent(h.id) + '">ملف القضية</a>' +
          '<a class="btn-mini" href="' + waReminder(h, c) + '" target="_blank" rel="noopener">تذكير واتساب</a>' +
          '<button class="btn-mini" data-act="hedit" data-h="' + esc(h.id) + '" type="button">تعديل</button>' +
          '<button class="btn-mini danger" data-act="hdel" data-h="' + esc(h.id) + '" type="button">حذف</button>' +
        "</div></td></tr>";
    }).join("");
    if ($("printRange")) {
      $("printRange").textContent = "من " + list[0].date + " إلى " + list[list.length - 1].date +
        " · " + list.length + " جلسة · مطبوعة " + todayStr();
    }
  }

  /* ---------- ملف القضية: جدول الجلسات والقرارات والمرفقات ---------- */
  var expandedHearing = "";

  function caseIdFromUrl() {
    var m = /[?&]case=([^&]+)/.exec(location.search || "");
    return m ? decodeURIComponent(m[1]) : "";
  }

  function caseDocsOf(caseId, hearingId) {
    return (state.documents || []).filter(function (d) {
      if (String(d.caseId) !== String(caseId)) return false;
      if (hearingId === undefined) return true;
      return String(d.hearingId || "") === String(hearingId);
    }).sort(function (a, b) { return String(b.at).localeCompare(String(a.at)); });
  }

  function docLine(d, canDelete) {
    return '<div class="ag-item"><span><b><bdi>' + esc(d.name || "") + '</bdi></b> ' +
      '<span class="small muted" dir="ltr"><bdi>' + esc(sizeLabel(d.size)) + '</bdi></span>' +
      (d.note ? ' <span class="small muted">· ' + esc(d.note) + '</span>' : "") + '</span>' +
      '<span class="sp"><span class="row-actions">' +
      '<button class="btn-mini" data-docact="get" data-doc="' + esc(d.id) + '" type="button">تنزيل</button>' +
      (canDelete ? '<button class="btn-mini danger" data-docact="del" data-doc="' + esc(d.id) + '" type="button">حذف</button>' : "") +
      '</span></span></div>';
  }

  function renderCaseFile() {
    if (!$("sessionsBody")) return;
    var cid = caseIdFromUrl();
    var c = caseById(cid);
    if (!c) {
      if ($("caseHeadTitle")) $("caseHeadTitle").textContent = "القضية غير موجودة";
      $("sessionsBody").innerHTML = '<tr><td colspan="11"><div class="empty">لا توجد قضية بهذا الرقم. عُد إلى صفحة «الموكلون والقضايا».</div></td></tr>';
      if ($("caseDocsList")) $("caseDocsList").innerHTML = "";
      return;
    }
    var list = hearingsOf(cid);
    var t = todayStr();
    var nextH = list.filter(function (h) { return String(h.date) >= t; })[0];
    var lastH = list.filter(function (h) { return String(h.date) < t; }).slice(-1)[0];

    if ($("caseHeadTitle")) $("caseHeadTitle").textContent = c.title || "ملف القضية";
    if ($("caseFileTitle")) $("caseFileTitle").textContent = "ملف القضية: " + (c.title || "");
    if ($("caseHeadState")) {
      $("caseHeadState").innerHTML = '<span class="pill pill-review">' + esc(c.status || "") + '</span>' +
        (nextH ? ' <span class="pill pill-booked">الجلسة التالية ' + esc(nextH.date) + '</span>' : "");
    }
    if ($("caseFacts")) {
      var facts = [
        ["الموكل", (c.name || "") + (c.phone ? " · " + c.phone : "")],
        ["الخصم", c.opponent || "—"],
        ["المحكمة", c.court || "—"],
        ["رقم الدعوى", c.caseNo || "—"],
        ["نوع القضية", c.type || "—"],
        ["تاريخ رفع الدعوى", c.filedAt || "—"],
        ["عدد الجلسات", String(list.length)],
        ["آخر جلسة", lastH ? lastH.date : "—"],
        ["الجلسة التالية", nextH ? nextH.date + (nextH.time ? " · " + nextH.time : "") : "—"],
        ["المسؤول", staffName(c.assignedTo) || "—"]
      ];
      $("caseFacts").innerHTML = facts.map(function (f) {
        return '<div class="fact"><u>' + esc(f[0]) + '</u><b>' + esc(f[1]) + '</b></div>';
      }).join("");
    }
    if ($("printCaseBtn")) $("printCaseBtn").href = "case-print.html?case=" + encodeURIComponent(cid) + "&auto=1";
    if ($("caseEditBtn")) $("caseEditBtn").setAttribute("data-case", cid);

    if ($("sessionsCount")) $("sessionsCount").textContent = list.length ? list.length + " جلسة" : "";
    if (!list.length) {
      $("sessionsBody").innerHTML = '<tr><td colspan="11"><div class="empty">لا توجد جلسات مسجلة على هذه القضية. اضغط «جلسة جديدة».</div></td></tr>';
    } else {
      $("sessionsBody").innerHTML = list.map(function (h, i) {
        var prev = i > 0 ? list[i - 1] : null;
        var next = i < list.length - 1 ? list[i + 1] : null;
        var isNext = String(h.id) === String((nextH || {}).id);
        var isLast = String(h.id) === String((lastH || {}).id);
        var docs = caseDocsOf(cid, h.id);
        var open = String(expandedHearing) === String(h.id);
        /* تاريخ الجلسة التالية: من الجلسة التي تليها في القضية نفسها، والكتابة اليدوية للجلسة الأخيرة فقط */
        var nextDate = next ? next.date : (h.nextDate || "");
        var manualNext = !next && !!h.nextDate;
        var main = '<tr class="' + (isNext ? "next-row" : "") + '" data-session="' + esc(h.id) + '">' +
          '<td data-label="تاريخ الجلسة" dir="ltr"><b>' + esc(h.date) + '</b>' + (h.time ? '<small dir="ltr">' + esc(h.time) + '</small>' : '') + '</td>' +
          '<td data-label="الجلسة السابقة" dir="ltr">' + esc(prev ? prev.date : (c.filedAt || "—")) + '</td>' +
          '<td data-label="رول الجلسة"><b>' + esc(h.roll || "—") + '</b>' +
            (isNext ? ' <span class="pill pill-booked">الجلسة التالية</span>' : "") +
            (isLast ? ' <span class="pill pill-warn">آخر جلسة</span>' : "") + '</td>' +
          '<td data-label="رقم الدعوى" dir="ltr">' + esc(h.caseNo || c.caseNo || "—") + '</td>' +
          '<td data-label="نوع القضية">' + esc(c.type || "—") + '</td>' +
          '<td data-label="الموكل" class="client"><b>' + esc(c.name || "") + '</b></td>' +
          '<td data-label="الخصم">' + esc(c.opponent || "—") + '</td>' +
          '<td data-label="الجلسة التالية" dir="ltr">' + esc(nextDate || "—") +
            (manualNext ? ' <span class="small muted">(مكتوبة)</span>' : "") + '</td>' +
          '<td data-label="ملاحظات">' + esc(h.note || "—") + '</td>' +
          '<td data-label="قرار الجلسة">' + esc(h.decision || "—") + '</td>' +
          '<td data-label="إجراء" class="no-print"><div class="row-actions">' +
          '<button class="btn-mini" data-act="hopen" data-h="' + esc(h.id) + '" type="button">' + (open ? "إخفاء" : "تفاصيل") + '</button>' +
          '<button class="btn-mini" data-act="hdocs" data-case="' + esc(cid) + '" data-h="' + esc(h.id) + '" type="button">مرفقات (' + docs.length + ')</button>' +
          '<button class="btn-mini" data-act="hedit" data-h="' + esc(h.id) + '" type="button">تعديل</button>' +
          '</div></td></tr>';
        if (!open) return main;
        var details = '<tr class="session-details"><td colspan="11">' +
          '<div class="sess-grid">' +
          '<div><u>تاريخ الجلسة</u><b dir="ltr">' + esc(h.date) + (h.time ? " · " + esc(h.time) : "") + '</b></div>' +
          '<div><u>نوع الجلسة</u><b>' + esc(h.type || "جلسة") + '</b></div>' +
          '<div><u>المحكمة</u><b>' + esc(h.court || c.court || "—") + '</b></div>' +
          '<div><u>المسؤول</u><b>' + esc(staffName(h.assignedTo || c.assignedTo) || "—") + '</b></div>' +
          '</div>' +
          '<p class="small" style="margin:10px 0 4px"><b>ما تم في الجلسة:</b> ' + esc(h.note || "لا توجد ملاحظات مسجلة.") + '</p>' +
          '<p class="small" style="margin:0 0 8px"><b>قرار الجلسة:</b> ' + esc(h.decision || "لا يوجد قرار مسجل.") + '</p>' +
          '<div class="small muted" style="margin-bottom:6px">مرفقات الجلسة دي:</div>' +
          (docs.length ? docs.map(function (d) { return docLine(d, true); }).join("") : '<div class="empty" style="padding:12px">لا توجد مرفقات على هذه الجلسة.</div>') +
          '<div class="row-actions no-print" style="margin-top:8px">' +
          '<button class="btn-mini primary" data-act="hdocs" data-case="' + esc(cid) + '" data-h="' + esc(h.id) + '" type="button">ارفع مرفق للجلسة</button>' +
          '</div></td></tr>';
        return main + details;
      }).join("");
    }

    if ($("caseDocsList")) {
      var all = caseDocsOf(cid);
      if ($("caseDocsCount")) $("caseDocsCount").textContent = all.length ? all.length + " مستند" : "";
      $("caseDocsList").innerHTML = all.length
        ? all.map(function (d) {
            var h = d.hearingId ? ((state.hearings || []).filter(function (x) { return String(x.id) === String(d.hearingId); })[0] || null) : null;
            return docLine(d, true) + (h ? '<div class="small muted" style="margin:-4px 0 8px">مرفق جلسة ' + esc(h.date) + '</div>' : "");
          }).join("")
        : '<div class="empty">لا توجد مرفقات على القضية بعد. اضغط «رفع مستند».</div>';
    }
  }

  /* ---------- مسح البيانات التجريبية ---------- */
  function ensureDemoModal() {
    if ($("demoModal")) return;
    var div = document.createElement("div");
    div.className = "modal";
    div.id = "demoModal";
    div.hidden = true;
    div.innerHTML = '<div class="modal-box wide" role="dialog" aria-modal="true" aria-labelledby="demoTitle">' +
      '<h3 id="demoTitle">مسح البيانات التجريبية</h3>' +
      '<p class="small muted" id="demoIntro" style="margin:0 0 10px"></p>' +
      '<div id="demoList"></div>' +
      '<p class="small muted" style="margin:10px 0 0">ما سيُحذف نهائيًا. لا يُمس حساب المكتب وإعدادات التذكير والتنبيهات.</p>' +
      '<div class="modal-actions"><button class="btn-mini danger" id="demoYes" type="button">امسح البيانات دي</button>' +
      '<button class="btn-mini" id="demoNo" type="button">إلغاء</button></div></div>';
    document.body.appendChild(div);
    div.addEventListener("click", function (e) { if (e.target === div) closeDemo(); });
    $("demoNo").addEventListener("click", closeDemo);
    $("demoYes").addEventListener("click", doDemoWipe);
  }

  function closeDemo() { if ($("demoModal")) $("demoModal").hidden = true; }

  var demoCounts = {};

  function openDemo() {
    ensureDemoModal();
    $("demoYes").disabled = true;
    $("demoList").innerHTML = '<div class="empty">بنجهز القايمة…</div>';
    $("demoModal").hidden = false;
    api({ code: state.code, op: "demoPreview" }).then(function (res) {
      if (!res || !res.ok) {
        $("demoList").innerHTML = '<div class="empty">' + esc((res && res.error) || "تعذّر جلب القائمة.") + '</div>';
        return;
      }
      demoCounts = res.counts || {};
      if (!res.total) {
        $("demoIntro").textContent = "لا توجد بيانات تجريبية متبقية.";
        $("demoList").innerHTML = '<div class="empty">لا يوجد شيء سيُحذف.</div>';
        return;
      }
      $("demoIntro").textContent = "سيُحذف " + res.total + " سجل اتسجل قبل حساب المكتب (قبل " + res.cutoff + ").";
      var it = res.items || {};
      var rows = [];
      function group(title, list, fmt) {
        if (!list || !list.length) return;
        rows.push('<tr><th colspan="2" style="background:#f8fafc">' + esc(title) + ' (' + list.length + ')</th></tr>' +
          list.map(function (x) { return '<tr><td>' + esc(fmt(x)) + '</td><td dir="ltr" style="width:150px">' + esc(x.phone || x.number || x.date || x.at || "") + '</td></tr>'; }).join(""));
      }
      group("موكلين", it.clients, function (x) { return x.name || x.phone; });
      group("قضايا", it.cases, function (x) { return x.title; });
      group("جلسات", it.hearings, function (x) { return (x.date || "") + " " + (x.time || ""); });
      group("مواعيد قانونية", it.deadlines, function (x) { return x.title; });
      group("مستندات", it.documents, function (x) { return x.name; });
      group("مصاريف", it.expenses, function (x) { return x.category + " — " + fmtP(x.amount); });
      group("دفعات", it.payments, function (x) { return fmtP(x.amount); });
      group("فريق المكتب", it.staff, function (x) { return x.name; });
      group("طلبات من الموقع", it.requests, function (x) { return x.name; });
      group("نشاط الفريق", it.activity, function (x) { return x.text; });
      group("تنبيهات مسجلة", it.events, function (x) { return x.title; });
      $("demoList").innerHTML = '<div class="tbl-wrap"><table class="tbl docs-tbl"><tbody>' + rows.join("") + '</tbody></table></div>';
      $("demoYes").disabled = false;
    });
  }

  function doDemoWipe() {
    $("demoYes").disabled = true;
    $("demoYes").textContent = "بيمسح…";
    refreshAfter(api({ code: state.code, op: "demoWipe" })).then(function () {
      $("demoYes").disabled = false;
      $("demoYes").textContent = "امسح البيانات دي";
      closeDemo();
      if ($("demoOut")) {
        var w = state.wiped || null;
        $("demoOut").textContent = "تم حذف البيانات التجريبية. حساب المكتب كما هو.";
      }
    });
  }

  /* ---------- مصاريف المكتب ---------- */
  function renderExpenses() {
    var body = $("expenseBody");
    if (!body) return;
    var list = state.expenses || [];
    var tot = state.expenseTotals || { total: 0, month: 0, count: 0 };
    if ($("expenseCount")) $("expenseCount").textContent = list.length ? list.length + " سطر" : "";
    if ($("expenseTotals")) {
      $("expenseTotals").innerHTML =
        '<div class="mt"><u>إجمالي المصاريف</u><b>' + fmtP(tot.total) + '</b></div>' +
        '<div class="mt"><u>مصاريف الشهر</u><b>' + fmtP(tot.month) + '</b></div>';
    }
    if (!list.length) {
      body.innerHTML = '<tr><td colspan="6"><div class="empty">لا توجد مصاريف مسجلة. اضغط «مصروف جديد».</div></td></tr>';
      return;
    }
    body.innerHTML = list.map(function (e) {
      return '<tr data-ex="' + esc(e.id) + '">' +
        '<td dir="ltr">' + esc(e.date) + '</td>' +
        '<td class="client"><b>' + esc(e.category) + '</b></td>' +
        '<td dir="ltr"><b>' + fmtP(e.amount) + '</b></td>' +
        '<td>' + esc(e.method || "—") + '</td>' +
        '<td>' + esc(e.note || "") + '</td>' +
        '<td><div class="row-actions"><button class="btn-mini danger" data-act="exdel" data-ex="' + esc(e.id) + '" type="button">حذف</button></div></td></tr>';
    }).join("");
  }

  function openExpense() {
    if (!$("expenseModal")) return;
    if ($("exAmount")) $("exAmount").value = "";
    if ($("exNote")) $("exNote").value = "";
    if ($("exDate")) $("exDate").value = todayStr();
    $("expenseModal").hidden = false;
  }

  function closeExpense() { if ($("expenseModal")) $("expenseModal").hidden = true; }

  function saveExpense() {
    var amount = ($("exAmount").value || "").trim();
    if (!amount) { toast("اكتب مبلغ المصروف."); return; }
    $("exSave").disabled = true;
    refreshAfter(api({
      code: state.code, op: "expenseSave", amountEgp: amount,
      category: $("exCategory").value, date: ($("exDate").value || todayStr()),
      method: $("exMethod").value, note: ($("exNote").value || "").trim(), by: "المكتب"
    })).then(function () { $("exSave").disabled = false; closeExpense(); });
  }

  function deleteExpense(id) {
    if (!window.confirm("حذف هذا المصروف؟ سيتغير الإجمالي.")) return;
    refreshAfter(api({ code: state.code, op: "expenseDelete", id: id }));
  }

  /* ---------- مستندات القضايا ---------- */
  function docsCount(caseId) {
    return (state.documents || []).filter(function (d) { return String(d.caseId) === String(caseId); }).length;
  }

  function ensureDocsModal() {
    if ($("docsModal")) return;
    var div = document.createElement("div");
    div.className = "modal";
    div.id = "docsModal";
    div.hidden = true;
    div.innerHTML = '<div class="modal-box wide" role="dialog" aria-modal="true" aria-labelledby="docsTitle">' +
      '<h3 id="docsTitle">مستندات القضية</h3>' +
      '<p class="small muted" id="docsCase" style="margin:0 0 10px"></p>' +
      '<div id="docsList"></div>' +
      '<div class="field" style="margin-top:12px"><label for="docsFile">ارفع مستند (أقصى 10 ميجا)</label>' +
        '<input class="p-in" id="docsFile" type="file"></div>' +
      '<div class="field"><label for="docsNote">ملاحظة على المستند</label>' +
        '<input class="p-in" id="docsNote" type="text" placeholder="اختياري"></div>' +
      '<p class="small muted" style="margin:6px 0 0">يُحفظ الملف في مجلد مستندات المكتب على درايف المكتب. في المرة الأولى ستطلب جوجل صلاحية درايف.</p>' +
      '<div class="modal-actions"><button class="btn-mini primary" id="docsUpload" type="button">ارفع المستند</button>' +
      '<button class="btn-mini" id="docsClose" type="button">إغلاق</button></div></div>';
    document.body.appendChild(div);
    div.addEventListener("click", function (e) { if (e.target === div) closeDocs(); });
    $("docsClose").addEventListener("click", closeDocs);
    $("docsUpload").addEventListener("click", uploadDoc);
    $("docsList").addEventListener("click", function (e) {
      var b = e.target.closest ? e.target.closest("[data-doc]") : null;
      if (!b) return;
      var id = b.getAttribute("data-doc");
      if (b.getAttribute("data-docact") === "del") deleteDoc(id);
      else downloadDoc(id);
    });
  }

  var docsCaseId = "";
  var docsHearingId = "";

  function renderDocsList() {
    var list = (state.documents || []).filter(function (d) {
      if (String(d.caseId) !== String(docsCaseId)) return false;
      if (docsHearingId && String(d.hearingId || "") !== String(docsHearingId)) return false;
      return true;
    })
      .sort(function (a, b) { return String(b.at).localeCompare(String(a.at)); });
    if (!list.length) {
      $("docsList").innerHTML = '<div class="empty">لا توجد مستندات على هذه القضية بعد.</div>';
      return;
    }
    $("docsList").innerHTML = '<div class="tbl-wrap"><table class="tbl docs-tbl"><thead><tr><th>الملف</th><th>الحجم</th><th>اترفع</th><th>إجراء</th></tr></thead><tbody>' +
      list.map(function (d) {
        return '<tr><td class="client"><b><bdi>' + esc(d.name) + '</bdi></b><small>' + esc(d.mime || "") + (d.note ? " · " + esc(d.note) : "") + '</small></td>' +
          '<td dir="ltr"><bdi>' + esc(sizeLabel(d.size)) + '</bdi></td>' +
          '<td dir="ltr"><span class="small">' + esc(d.at || "") + '</span></td>' +
          '<td><div class="row-actions">' +
          '<button class="btn-mini" data-docact="get" data-doc="' + esc(d.id) + '" type="button">تنزيل</button>' +
          '<button class="btn-mini danger" data-docact="del" data-doc="' + esc(d.id) + '" type="button">حذف</button>' +
          '</div></td></tr>';
      }).join("") + '</tbody></table></div>';
  }

  function sizeLabel(n) {
    var v = Number(n || 0);
    if (!v) return "—";
    if (v < 1024) return v + " بايت";
    if (v < 1024 * 1024) return (v / 1024).toFixed(0) + " ك.ب";
    return (v / (1024 * 1024)).toFixed(1) + " م.ب";
  }

  function openDocs(caseId, hearingId) {
    ensureDocsModal();
    var c = caseById(caseId) || {};
    docsCaseId = caseId;
    docsHearingId = hearingId || "";
    var h = docsHearingId ? ((state.hearings || []).filter(function (x) { return String(x.id) === String(docsHearingId); })[0] || {}) : null;
    if ($("docsTitle")) $("docsTitle").textContent = h ? "مرفقات جلسة " + (h.date || "") : "مستندات القضية";
    $("docsCase").textContent = (c.name ? c.name + " — " : "") + (c.title || "") +
      (h ? " · جلسة " + (h.date || "") + (h.time ? " " + h.time : "") : "");
    if ($("docsFile")) $("docsFile").value = "";
    if ($("docsNote")) $("docsNote").value = "";
    renderDocsList();
    $("docsModal").hidden = false;
  }

  function closeDocs() { if ($("docsModal")) $("docsModal").hidden = true; docsCaseId = ""; docsHearingId = ""; }

  function uploadDoc() {
    var input = $("docsFile");
    var f = input && input.files && input.files[0];
    if (!f) { toast("اختر الملف أولًا."); return; }
    if (f.size > 10 * 1024 * 1024) { toast("أقصى حجم للملف 10 ميجا."); return; }
    var btn = $("docsUpload");
    btn.disabled = true;
    btn.textContent = "بيرفع…";
    var reader = new FileReader();
    reader.onload = function () {
      var b64 = String(reader.result || "").split(",")[1] || "";
      refreshAfter(api({
        code: state.code, op: "docUpload", caseId: docsCaseId, hearingId: docsHearingId,
        name: f.name, mime: f.type || "application/octet-stream",
        data: b64, note: ($("docsNote").value || "").trim(), by: "المكتب"
      })).then(function () {
        btn.disabled = false; btn.textContent = "ارفع المستند";
        if ($("docsFile")) $("docsFile").value = "";
        if ($("docsNote")) $("docsNote").value = "";
        renderDocsList();
      });
    };
    reader.onerror = function () {
      btn.disabled = false; btn.textContent = "ارفع المستند";
      toast("تعذّر قراءة الملف.");
    };
    reader.readAsDataURL(f);
  }

  function downloadDoc(id) {
    var d = (state.documents || []).filter(function (x) { return String(x.id) === String(id); })[0] || {};
    api({ code: state.code, op: "docDownload", id: id }).then(function (res) {
      if (!res || !res.ok) { toast((res && res.error) || "تعذّر تنزيل الملف."); return; }
      try {
        var bin = atob(res.data);
        var bytes = new Uint8Array(bin.length);
        for (var i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
        var blob = new Blob([bytes], { type: res.mime || "application/octet-stream" });
        var url = URL.createObjectURL(blob);
        var a = document.createElement("a");
        a.href = url;
        a.download = res.name || d.name || "document";
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        setTimeout(function () { URL.revokeObjectURL(url); }, 4000);
      } catch (e) { toast("تم تحميل الملف لكن تعذّر تجهيزه للتنزيل."); }
    });
  }

  function deleteDoc(id) {
    if (!window.confirm("تحذف المستند ده؟ الملف بيروح سلة درايف.")) return;
    refreshAfter(api({ code: state.code, op: "docDelete", id: id })).then(renderDocsList);
  }

  /* ---------- المواعيد القانونية ---------- */
  function deadlinesSorted() {
    return (state.deadlines || []).slice().sort(function (a, b) {
      if (!!a.done !== !!b.done) return a.done ? 1 : -1;
      return byDate(a, b);
    });
  }

  function deadlineRow(d) {
    var c = d.caseId ? (caseById(d.caseId) || {}) : {};
    var n = dayDiff(d.date);
    var late = !d.done && n !== null && n < 0;
    var soon = !d.done && n !== null && n >= 0 && n <= 7;
    var cls = d.done ? "past-row" : (late ? "late-row" : (soon ? "next-row" : ""));
    return '<tr class="' + cls + '" data-dl="' + esc(d.id) + '">' +
      '<td data-label="الميعاد" class="client"><b>' + esc(d.title || "") + '</b>' +
        (d.done ? ' <span class="pill pill-done">تم</span>' : (late ? ' <span class="pill pill-wait">فات ميعاده</span>' : "")) +
        '<small>' + esc(d.kind || "ميعاد قانوني") + '</small></td>' +
      '<td data-label="التاريخ" dir="ltr"><b>' + esc(d.date) + '</b>' + (d.doneAt ? '<small>اتقفل ' + esc(String(d.doneAt).slice(0, 10)) + '</small>' : '') + '</td>' +
      '<td data-label="اليوم">' + esc(dayName(d.date)) + '<small>' + esc(dayLabel(d.date)) + '</small></td>' +
      '<td data-label="الوقت" dir="ltr">' + esc(d.time || "—") + '</td>' +
      '<td data-label="الموكل">' + (c.name ? esc(c.name) + '<small dir="ltr">' + esc(c.phone || "") + '</small>' : '<span class="small muted">ميعاد للمكتب</span>') + '</td>' +
      '<td data-label="القضية">' + (c.title ? esc(c.title) + (c.caseNo ? '<small dir="ltr">' + esc(c.caseNo) + '</small>' : '') : "—") + '</td>' +
      '<td data-label="المسؤول">' + esc(staffName(d.assignedTo || c.assignedTo || "") || "—") + '</td>' +
      '<td data-label="ملاحظات">' + esc(d.note || "") + '</td>' +
      '<td data-label="إجراء" class="no-print"><div class="row-actions">' +
        '<button class="btn-mini' + (d.done ? "" : " primary") + '" data-act="ddone" data-dl="' + esc(d.id) + '" type="button">' + (d.done ? "رجّع" : "تم") + '</button>' +
        '<button class="btn-mini" data-act="dedit" data-dl="' + esc(d.id) + '" type="button">تعديل</button>' +
        '<button class="btn-mini danger" data-act="ddel" data-dl="' + esc(d.id) + '" type="button">حذف</button>' +
      '</div></td></tr>';
  }

  function renderDeadlines() {
    var body = $("deadlineBody");
    if (!body) return;
    var list = deadlinesSorted();
    var open = list.filter(function (d) { return !d.done; });
    var late = open.filter(function (d) { var n = dayDiff(d.date); return n !== null && n < 0; });
    if ($("deadlineCount")) {
      $("deadlineCount").textContent = list.length
        ? open.length + " ميعاد مفتوح" + (late.length ? " · " + late.length + " فات ميعاده" : "")
        : "";
    }
    if ($("deadlineNext")) {
      var next = open.filter(function (d) { var n = dayDiff(d.date); return n !== null && n >= 0; })[0];
      $("deadlineNext").textContent = next ? "أقرب ميعاد: " + next.title + " — " + next.date + " (" + dayLabel(next.date) + ")" : "لا توجد مواعيد مفتوحة.";
    }
    if (!list.length) {
      body.innerHTML = '<tr><td colspan="9"><div class="empty">لا توجد مواعيد قانونية مسجلة. اضغط «ميعاد جديد».</div></td></tr>';
      return;
    }
    body.innerHTML = list.map(deadlineRow).join("");
  }

  /* النافذة بتتبني مرة واحدة وقت الحاجة، فمفيش صفحة بتنسى تحطها */
  function ensureDeadlineModal() {
    if ($("deadlineModal")) return;
    var kinds = ["استئناف", "طعن", "ميعاد قانوني", "تسليم مستندات", "ميعاد إداري", "أخرى"];
    var div = document.createElement("div");
    div.className = "modal";
    div.id = "deadlineModal";
    div.hidden = true;
    div.innerHTML = '<div class="modal-box" role="dialog" aria-modal="true" aria-labelledby="deadlineModalTitle">' +
      '<h3 id="deadlineModalTitle">ميعاد جديد</h3>' +
      '<div class="field"><label for="dlTitle">عنوان الميعاد</label><input class="p-in" id="dlTitle" type="text" placeholder="مثال: آخر يوم للاستئناف"></div>' +
      '<div class="field"><label for="dlKind">النوع</label><select class="p-in" id="dlKind">' +
        kinds.map(function (k) { return '<option>' + k + '</option>'; }).join("") + '</select></div>' +
      '<div class="field"><label for="dlDate">التاريخ</label><input class="p-in" id="dlDate" type="date" dir="ltr"></div>' +
      '<div class="field"><label for="dlTime">الوقت</label><input class="p-in" id="dlTime" type="time" dir="ltr"></div>' +
      '<div class="field"><label for="dlCase">القضية</label><select class="p-in" id="dlCase"></select></div>' +
      '<div class="field"><label for="dlAssign">المسؤول</label><select class="p-in" id="dlAssign"></select></div>' +
      '<div class="field"><label for="dlNote">ملاحظات</label><input class="p-in" id="dlNote" type="text" placeholder="اختياري"></div>' +
      '<p class="small muted" style="margin:6px 0 0">يظهر الميعاد في الأجندة وفي ملخص البريد الصباحي، ويُغلق بزر «تم» عند الانتهاء.</p>' +
      '<div class="modal-actions"><button class="btn-mini primary" id="dlSave" type="button">حفظ الميعاد</button>' +
      '<button class="btn-mini" id="dlCancel" type="button">إلغاء</button></div></div>';
    document.body.appendChild(div);
    div.addEventListener("click", function (e) { if (e.target === div) closeDeadline(); });
    $("dlSave").addEventListener("click", saveDeadline);
    $("dlCancel").addEventListener("click", closeDeadline);
  }

  var editingDeadline = "";

  function openDeadline(id, caseId) {
    ensureDeadlineModal();
    var d = id ? ((state.deadlines || []).filter(function (x) { return String(x.id) === String(id); })[0] || {}) : {};
    editingDeadline = id || "";
    $("deadlineModalTitle").textContent = id ? "تعديل الميعاد" : "ميعاد جديد";
    $("dlTitle").value = d.title || "";
    $("dlKind").value = d.kind || "ميعاد قانوني";
    $("dlDate").value = d.date || todayStr();
    $("dlTime").value = d.time || "";
    $("dlNote").value = d.note || "";
    $("dlCase").innerHTML = '<option value="">ميعاد للمكتب (من غير قضية)</option>' +
      (state.cases || []).map(function (c) {
        return '<option value="' + esc(c.id) + '">' + esc((c.name ? c.name + " — " : "") + (c.title || "")) + '</option>';
      }).join("");
    $("dlCase").value = d.caseId || caseId || "";
    $("dlAssign").innerHTML = staffOptions(d.assignedTo || "");
    $("deadlineModal").hidden = false;
  }

  function closeDeadline() { if ($("deadlineModal")) $("deadlineModal").hidden = true; editingDeadline = ""; }

  function saveDeadline() {
    var title = ($("dlTitle").value || "").trim();
    var date = ($("dlDate").value || "").trim();
    if (!title) { toast("اكتب عنوان الميعاد."); return; }
    if (!date) { toast("اختار تاريخ الميعاد."); return; }
    var payload = {
      code: state.code, op: "saveDeadline", id: editingDeadline,
      title: title, kind: $("dlKind").value, date: date,
      time: ($("dlTime").value || "").trim(),
      caseId: $("dlCase").value, assignedTo: $("dlAssign").value,
      note: ($("dlNote").value || "").trim()
    };
    $("dlSave").disabled = true;
    refreshAfter(api(payload)).then(function () { $("dlSave").disabled = false; closeDeadline(); });
  }

  function toggleDeadline(id) {
    var d = (state.deadlines || []).filter(function (x) { return String(x.id) === String(id); })[0] || {};
    refreshAfter(api({ code: state.code, op: "deadlineDone", id: id, done: !d.done }));
  }

  function askDeleteDeadline(id) {
    var d = (state.deadlines || []).filter(function (x) { return String(x.id) === String(id); })[0] || {};
    if (!d.id) return;
    pendingKind = "deadline"; pendingId = id;
    if (!$("delModal")) {
      if (window.confirm("تحذف الميعاد «" + (d.title || "") + "»؟")) {
        refreshAfter(api({ code: state.code, op: "deleteDeadline", id: id }));
      }
      return;
    }
    $("delNum").textContent = d.title || id;
    $("delName").textContent = d.date || "";
    $("delModal").hidden = false;
  }

  /* ---------- نوافذ القضايا والجلسات وكلمة السر ---------- */
  var editingCase = "", editingHearing = "", pwPhone = "";

  function openCase(id) {
    var c = id ? (caseById(id) || {}) : {};
    editingCase = id || "";
    $("caseModalTitle").textContent = id ? "تعديل القضية" : "قضية جديدة";
    $("caseSubject").value = c.title || "";
    $("casePhone").value = c.phone || "";
    $("caseName").value = c.name || "";
    $("caseCourt").value = c.court || "";
    $("caseNo").value = c.caseNo || "";
    if ($("caseOpponent")) $("caseOpponent").value = c.opponent || "";
    if ($("caseFiledAt")) $("caseFiledAt").value = c.filedAt || "";
    $("caseType").value = c.type || "";
    $("caseStatus").value = c.status || "قيد النظر";
    $("caseNote").value = c.note || "";
    if ($("caseAssign")) {
      $("caseAssign").innerHTML = staffOptions(c.assignedTo);
      $("caseAssign").value = String(c.assignedTo || "");
    }
    if ($("caseLog")) {
      var log = c.log || [];
      $("caseLog").innerHTML = log.length
        ? log.map(function (l) {
            return '<li><span class="small muted" dir="ltr">' + esc(l.at) + "</span> · <b>" + esc(l.by || "") + "</b> · " + esc(l.text) + "</li>";
          }).join("")
        : '<li class="small muted">لا توجد ملاحظات من الفريق على هذه القضية.</li>';
    }
    $("caseModal").hidden = false;
    $("caseSubject").focus();
  }
  function closeCase() { $("caseModal").hidden = true; editingCase = ""; }
  function saveCase() {
    var body = {
      code: state.code, op: "saveCase", id: editingCase,
      title: $("caseSubject").value.trim(), phone: $("casePhone").value.trim(),
      name: $("caseName").value.trim(), court: $("caseCourt").value.trim(),
      caseNo: $("caseNo").value.trim(), type: $("caseType").value.trim(),
      opponent: $("caseOpponent") ? $("caseOpponent").value.trim() : "",
      filedAt: $("caseFiledAt") ? $("caseFiledAt").value : "",
      status: $("caseStatus").value, note: $("caseNote").value.trim(),
      assignedTo: $("caseAssign") ? $("caseAssign").value : ""
    };
    if (!body.title || !body.phone) { toast("اكتب موضوع القضية وموبايل العميل."); return; }
    closeCase();
    refreshAfter(api(body));
  }

  function fillCaseSelect(selected) {
    var sel = $("hCase");
    if (!sel) return;
    sel.innerHTML = (state.cases || []).map(function (c) {
      return '<option value="' + esc(c.id) + '">' + esc(c.title + " · " + (c.name || c.phone)) + '</option>';
    }).join("");
    if (selected) sel.value = selected;
  }
  function openHearing(id, caseId) {
    if (!(state.cases || []).length) { toast("أنشئ قضية أولًا."); return; }
    var h = id ? ((state.hearings || []).filter(function (x) { return String(x.id) === String(id); })[0] || {}) : {};
    editingHearing = id || "";
    $("hearingModalTitle").textContent = id ? "تعديل الجلسة" : "جلسة جديدة";
    fillCaseSelect(h.caseId || caseId);
    var c = caseById(h.caseId || caseId) || {};
    $("hDate").value = h.date || todayStr();
    $("hTime").value = h.time || "";
    $("hCourt").value = h.court || c.court || "";
    $("hNo").value = h.caseNo || c.caseNo || "";
    $("hType").value = h.type || "مرافعة";
    $("hNote").value = h.note || "";
    if ($("hRoll")) $("hRoll").value = h.roll || "";
    if ($("hNext")) $("hNext").value = h.nextDate || "";
    if ($("hDecision")) $("hDecision").value = h.decision || "";
    if ($("hAssign")) {
      $("hAssign").innerHTML = staffOptions(h.assignedTo || c.assignedTo);
      $("hAssign").value = String(h.assignedTo || "");
    }
    $("hearingModal").hidden = false;
  }
  function closeHearing() { $("hearingModal").hidden = true; editingHearing = ""; }
  function saveHearing() {
    var caseId = $("hCase").value;
    var c = caseById(caseId) || {};
    var body = {
      code: state.code, op: "saveHearing", id: editingHearing, caseId: caseId,
      date: $("hDate").value, time: $("hTime").value,
      court: $("hCourt").value.trim() || c.court || "",
      caseNo: $("hNo").value.trim() || c.caseNo || "",
      type: $("hType").value.trim(), note: $("hNote").value.trim(),
      roll: $("hRoll") ? ($("hRoll").value || "").replace(/[^0-9]/g, "") : "",
      nextDate: $("hNext") ? ($("hNext").value || "") : "",
      decision: $("hDecision") ? $("hDecision").value.trim() : "",
      assignedTo: $("hAssign") ? $("hAssign").value : ""
    };
    if (!body.caseId || !body.date) { toast("اختر القضية والتاريخ."); return; }
    closeHearing();
    refreshAfter(api(body));
  }

  function openClient() {
    if (!$("clientModal")) return;
    $("clName").value = "";
    $("clPhone").value = "";
    $("clPass").value = "";
    $("clientModal").hidden = false;
    $("clName").focus();
  }
  function closeClient() { if ($("clientModal")) $("clientModal").hidden = true; }
  function saveClient() {
    var name = $("clName").value.trim();
    var phone = $("clPhone").value.trim();
    var pass = $("clPass").value.trim();
    if (!name) { toast("اكتب اسم الموكل."); return; }
    if (!phone) { toast("اكتب رقم موبايل الموكل."); return; }
    if (pass && pass.length < 6) { toast("كلمة السر لازم 6 حروف أو أرقام على الأقل."); return; }
    closeClient();
    if (!pass) {
      /* موكل من غير كلمة سر: بنفتح قضية فاضية على رقمه عشان يظهر في القايمة */
      refreshAfter(api({ code: state.code, op: "saveCase", title: "ملف جديد — " + name, phone: phone, name: name, status: "قيد النظر" }));
      return;
    }
    refreshAfter(api({ code: state.code, op: "setClientPassword", phone: phone, name: name, password: pass }));
  }

  /* دفعة جديدة من أول الصفحة: بنختار الموكل الأول */
  function openPayTop() {
    var list = state.clients || [];
    if (!list.length) { toast("لا يوجد موكلون بعد. أنشئ موكلًا جديدًا أولًا."); return; }
    if (!$("payClient")) { openPay(list[0].phone); return; }
    if ($("payClientWrap")) $("payClientWrap").hidden = false;
    $("payClient").innerHTML = list.map(function (c) {
      return '<option value="' + esc(c.phone) + '">' + esc((c.name || "بدون اسم") + " · " + c.phone) + "</option>";
    }).join("");
    $("payWho").textContent = "اختر الموكل ثم المبلغ.";
    $("payAmount").value = "";
    $("payDate").value = todayStr();
    $("payNote").value = "";
    $("payModal").hidden = false;
    $("payClient").focus();
  }

  function openPw(phone) {
    var c = (state.clients || []).filter(function (x) { return String(x.phone) === String(phone); })[0] || {};
    pwPhone = phone;
    $("pwWho").textContent = (c.name ? c.name + " · " : "") + phone;
    $("pwValue").value = "";
    $("pwModal").hidden = false;
    $("pwValue").focus();
  }
  function closePw() { $("pwModal").hidden = true; pwPhone = ""; if ($("pwValue")) $("pwValue").value = ""; }
  function savePw() {
    var v = $("pwValue").value.trim();
    if (v.length < 6) { toast("كلمة السر لازم 6 حروف أو أرقام على الأقل."); return; }
    var phone = pwPhone;
    closePw();
    refreshAfter(api({ code: state.code, op: "setClientPassword", phone: phone, password: v }));
  }


  /* ---------- نوافذ الفريق ---------- */
  var editingStaff = "", spwStaff = "";

  function openStaff(id) {
    var st = id ? (state.staff || []).filter(function (x) { return String(x.id) === String(id); })[0] : null;
    editingStaff = id || "";
    $("staffModalTitle").textContent = id ? "تعديل حساب" : "محامي أو مساعد جديد";
    $("stName").value = st ? (st.name || "") : "";
    $("stPhone").value = st ? (st.phone || "") : "";
    $("stRole").value = st ? (st.role || "assistant") : "assistant";
    $("stCanAssign").checked = st ? !!st.canAssign : false;
    $("stActive").checked = st ? st.active !== false : true;
    $("staffModal").hidden = false;
    $("stName").focus();
  }
  function closeStaff() { if ($("staffModal")) $("staffModal").hidden = true; editingStaff = ""; }
  function saveStaff() {
    var body = {
      code: state.code, op: "staffSave", id: editingStaff,
      name: $("stName").value.trim(), phone: $("stPhone").value.trim(),
      role: $("stRole").value, canAssign: $("stCanAssign").checked, active: $("stActive").checked
    };
    if (!body.name || !body.phone) { toast("اكتب الاسم والموبايل."); return; }
    closeStaff();
    refreshAfter(api(body));
  }
  function openSpw(id) {
    var st = (state.staff || []).filter(function (x) { return String(x.id) === String(id); })[0] || {};
    spwStaff = id;
    $("spwWho").textContent = st.name ? st.name + " · " + (st.phone || "") : "";
    $("spwValue").value = "";
    $("spwModal").hidden = false;
    $("spwValue").focus();
  }
  function closeSpw() { if ($("spwModal")) $("spwModal").hidden = true; spwStaff = ""; }
  function saveSpw() {
    var v = $("spwValue").value.trim();
    if (v.length < 6) { toast("كلمة السر لازم 6 حروف أو أرقام على الأقل."); return; }
    var id = spwStaff;
    closeSpw();
    refreshAfter(api({ code: state.code, op: "staffPassword", id: id, password: v }));
  }

  /* ---------- تذكير الجلسات بالإيميل ---------- */
  function renderReminder() {
    if (!$("remindState")) return;
    var r = state.reminder || { email: "", enabled: false, lastSent: "" };
    if ($("remindEmail") && !$("remindEmail").value) $("remindEmail").value = r.email || "";
    if ($("remindHour") && !$("remindHour").dataset.touched) $("remindHour").value = (r.hour == null ? 7 : r.hour);
    var parts = [];
    parts.push(r.enabled ? '<span class="pill pill-ok">مُفعَّل</span>' : '<span class="pill pill-none">مقفول</span>');
    if (r.email) parts.push(r.email);
    if (state.reminderTrigger === false && r.enabled) parts.push("المؤقت اليومي لم يُضبط بعد");
    if (r.lastSent) parts.push("آخر إرسال " + r.lastSent);
    $("remindState").innerHTML = parts.join(" · ");
  }

  function reminderAction(payload, okMsg) {
    var body = { code: state.code };
    for (var k in payload) if (Object.prototype.hasOwnProperty.call(payload, k)) body[k] = payload[k];
    return api(body).then(function (res) {
      if (!res || !res.ok) {
        if ($("remindOut")) $("remindOut").textContent = (res && res.error) || "تعذّر تنفيذ الطلب.";
        return res;
      }
      state.reminder = res.reminder || state.reminder;
      state.reminderTrigger = res.reminderTrigger === undefined ? state.reminderTrigger : res.reminderTrigger;
      state.notify = res.notify || state.notify;
      state.events = res.events || state.events;
      state.requests = res.requests || state.requests;
      state.cases = res.cases || state.cases;
      state.hearings = res.hearings || state.hearings;
      state.deadlines = res.deadlines || state.deadlines;
      state.documents = res.documents || state.documents;
      state.expenses = res.expenses || state.expenses;
      state.expenseTotals = res.expenseTotals || state.expenseTotals;
      state.clients = res.clients || state.clients;
      state.staff = res.staff || state.staff;
      state.staffActivity = res.staffActivity || state.staffActivity;
      state.reqAssign = res.reqAssign || state.reqAssign;
      render();
      var msg = okMsg || "";
      if (res.trigger && res.trigger.ok === false) msg = res.trigger.error || "المؤقت اليومي غير مضبوط.";
      if (res.trigger && res.trigger.ok && res.trigger.created) msg = "التذكير اتشغّل، والمؤقت اليومي اتظبط على الساعة ٧ الصبح.";
      if (res.send) {
        if (res.send.ok && res.send.sent) msg = "اتبعت إيميل تجربة فيه " + res.send.count + " جلسة على " + res.send.to + ".";
        else if (res.send.ok && !res.send.sent) msg = res.send.reason || "لا توجد جلسات للإرسال.";
        else msg = res.send.error || "الإرسال غير ناجح.";
      }
      if ($("remindOut")) $("remindOut").textContent = msg;
      return res;
    });
  }

  /* ---------- التنبيهات: القناة والأحداث ---------- */
  var EVENT_LABEL = {
    "request.created": "طلب جديد",
    "client.created": "عميل جديد",
    "hearing.tomorrow": "جلسة غدًا",
    "deadline.tomorrow": "ميعاد قانوني غدًا",
    "deadline.final": "تنبيه أخير — الميعاد اليوم",
    "deadline.today": "ميعاد اليوم",
    "test": "تنبيه تجربة"
  };

  function renderNotify() {
    if (!$("notifyState")) return;
    var n = state.notify || { channel: "" };
    var label = n.channel === "email" ? "إيميل" : (n.channel === "telegram" ? "تيليجرام" : "غير محددة");
    $("notifyState").innerHTML = (n.channel ? '<span class="pill pill-ok">' + label + "</span>" : '<span class="pill pill-none">غير محددة</span>') +
      (n.hasTelegram ? ' · تيليجرام متسجل' : "");
    if ($("notifyChannel") && !$("notifyChannel").dataset.touched) $("notifyChannel").value = n.channel || "";
    if ($("notifyEmail") && !$("notifyEmail").value) $("notifyEmail").value = n.email || "";
    if ($("notifyTgChat") && !$("notifyTgChat").value) $("notifyTgChat").value = n.telegramChat || "";
    var list = state.events || [];
    $("eventsList").innerHTML = list.length ? list.map(function (e) {
      return "<li><span class=\"small muted\" dir=\"ltr\">" + esc(e.at) + "</span> · <b>" + esc(EVENT_LABEL[e.type] || e.type) + "</b> · " + esc(e.title) +
        ' · <span class="pill ' + (e.delivered ? "pill-ok" : "pill-none") + '">' + (e.delivered ? "اتوصل" : "مسجل، بلا قناة") + "</span></li>";
    }).join("") : '<li class="small muted">لا توجد أحداث مسجلة بعد.</li>';
  }

  function notifyAction(payload, okMsg) {
    var body = { code: state.code };
    for (var k in payload) if (Object.prototype.hasOwnProperty.call(payload, k)) body[k] = payload[k];
    return api(body).then(function (res) {
      if (!res || !res.ok) {
        if ($("notifyOut")) $("notifyOut").textContent = (res && res.error) || "تعذّر الحفظ.";
        return res;
      }
      state.notify = res.notify || state.notify;
      state.events = res.events || state.events;
      render();
      var msg = okMsg || "";
      if (res.delivery) {
        if (res.delivery.delivered) msg = "التنبيه التجريبي اتوصل عن طريق " + (res.delivery.via === "telegram" ? "تيليجرام" : "الإيميل") + ".";
        else msg = res.delivery.error || res.delivery.reason || "التنبيه ماتوصلش.";
      }
      if ($("notifyOut")) $("notifyOut").textContent = msg;
      return res;
    });
  }

  function renderOwner() {
    if (!$("ownerState")) return;
    $("ownerState").textContent = state.ownerLogin ? "اسم الدخول: " + state.ownerLogin : "—";
  }

  function saveOwner() {
    var cur = $("ownPassCurrent").value;
    var nw = $("ownPassNew").value;
    var lg = ($("ownLoginNew").value || "").trim();
    if (!cur) { $("ownOut").textContent = "اكتب كلمة السر الحالية."; return; }
    if (!nw && !lg) { $("ownOut").textContent = "اكتب اسم دخول جديد أو كلمة سر جديدة."; return; }
    var payload = { password: cur };
    if (nw) payload.newPassword = nw;
    if (lg) payload.newLogin = lg;
    Store.ownerChange(state.token, payload).then(function (res) {
      if (!res || !res.ok) { $("ownOut").textContent = (res && res.error) || "تعذّر الحفظ."; return; }
      state.ownerLogin = res.login || state.ownerLogin;
      $("ownOut").textContent = "تم الحفظ. أصبح الدخول باسم " + (res.login || "") + (nw ? " وكلمة السر الجديدة." : ".");
      $("ownPassCurrent").value = "";
      $("ownPassNew").value = "";
      $("ownLoginNew").value = "";
      render();
    });
  }

  function renderAgenda() {
    if (!$("agenda")) return;
    var list = (state.appointments || []).slice().sort(function (a, b) { return String(a.at).localeCompare(String(b.at)); });
    if (!list.length) {
      $("agenda").innerHTML = '<div class="empty">لا توجد مواعيد محددة.</div>';
      return;
    }
    var byDay = {};
    list.forEach(function (a) {
      var day = String(a.at || "").split(" ")[0] || "بدون تاريخ";
      (byDay[day] = byDay[day] || []).push(a);
    });
    var html = Object.keys(byDay).sort().map(function (day) {
      var items = byDay[day].map(function (a) {
        var time = String(a.at || "").split(" ")[1] || "";
        return '<div class="ag-item"><time dir="ltr">' + esc(time) + "</time><span>" + esc(a.name || "") +
          ' <span class="small muted" dir="ltr">' + esc(a.number || "") + "</span></span>" +
          '<span class="small muted">' + esc(a.kind || "استشارة في المكتب") + "</span>" +
          '<span class="sp"><span class="pill ' + (a.state === "مؤكد" ? "pill-ok" : "pill-review") + '">' + esc(a.state || "مؤقت") + "</span></span></div>";
      }).join("");
      return '<div class="ag-day"><h4>' + esc(day) + "</h4>" + items + "</div>";
    }).join("");
    $("agenda").innerHTML = html;
  }

  var pendingDelete = "", pendingKind = "request", pendingId = "";

  function askDeleteCase(id) {
    var c = caseById(id) || {};
    if (!c.id) return;
    pendingKind = "case"; pendingId = id;
    $("delNum").textContent = c.caseNo || c.title || id;
    $("delName").textContent = c.name || "";
    $("delModal").hidden = false;
  }

  function askDeleteHearing(id) {
    var h = (state.hearings || []).filter(function (x) { return String(x.id) === String(id); })[0] || {};
    var c = caseById(h.caseId) || {};
    pendingKind = "hearing"; pendingId = id;
    $("delNum").textContent = (h.date || "") + " " + (h.time || "");
    $("delName").textContent = c.title || "";
    $("delModal").hidden = false;
  }

  function askDelete(num) {
    pendingKind = "request"; pendingId = num;
    var modal = $("delModal");
    if (!modal) return;
    var req = state.requests.filter(function (r) { return r.number === num; })[0] || {};
    pendingDelete = num;
    $("delNum").textContent = num;
    $("delName").textContent = req.name || "";
    modal.hidden = false;
    var yes = $("delYes");
    if (yes) yes.focus({ preventScroll: true });
  }

  function closeDelete() {
    var modal = $("delModal");
    if (modal) modal.hidden = true;
    pendingDelete = "";
  }

  function refreshAfter(promise) {
    return promise.then(function (res) {
      if (!res || !res.ok) { toast((res && res.error) || "تعذّر حفظ التعديل."); return; }
      state.requests = res.requests || state.requests;
      state.appointments = res.appointments || state.appointments;
      state.cases = res.cases || state.cases;
      state.hearings = res.hearings || state.hearings;
      state.clients = res.clients || state.clients;
      state.accounts = res.accounts || state.accounts;
      state.staff = res.staff || state.staff;
      state.reqAssign = res.reqAssign || state.reqAssign;
      state.reminder = res.reminder || state.reminder;
      state.reminderTrigger = res.reminderTrigger === undefined ? state.reminderTrigger : res.reminderTrigger;
      state.totals = res.totals || state.totals;
      render();
      toast("اتحفظ التعديل.");
    });
  }

  function ensureNavToggle() {
    var side = document.querySelector(".dash-side");
    var top = document.querySelector(".dash-top");
    if (!side || !top || document.getElementById("navToggle")) return;
    var b = document.createElement("button");
    b.type = "button";
    b.id = "navToggle";
    b.className = "nav-toggle";
    b.setAttribute("aria-expanded", "false");
    b.setAttribute("aria-controls", side.id || "dashSide");
    if (!side.id) side.id = "dashSide";
    b.innerHTML = '<span class="nav-toggle-bars" aria-hidden="true"><i></i><i></i><i></i></span><span>القائمة</span>';
    top.insertBefore(b, top.firstChild);
    function close() { side.classList.remove("open"); b.setAttribute("aria-expanded", "false"); }
    function open() {
      var r = top.getBoundingClientRect();
      side.style.top = Math.max(0, Math.round(r.bottom)) + "px";
      side.classList.add("open");
      b.setAttribute("aria-expanded", "true");
    }
    b.addEventListener("click", function (e) {
      e.stopPropagation();
      if (side.classList.contains("open")) close(); else open();
    });
    side.addEventListener("click", function (e) {
      var a = e.target && e.target.closest ? e.target.closest("a") : null;
      if (a) close();
    });
    document.addEventListener("click", function (e) {
      if (!side.classList.contains("open")) return;
      if (side.contains(e.target) || b.contains(e.target)) return;
      close();
    });
    window.addEventListener("resize", function () { if (window.innerWidth > 820) close(); });
  }

  function bind() {
    ensureNavToggle();
    if ($("reqBody")) $("reqBody").addEventListener("change", function (e) {
      if (e.target.getAttribute("data-act") === "assign") {
        refreshAfter(api({ code: state.code, op: "assign", kind: "request", number: e.target.getAttribute("data-num"), staffId: e.target.value }));
        return;
      }
      var t = e.target;
      if (t.getAttribute("data-act") !== "status") return;
      var num = t.getAttribute("data-num");
      refreshAfter(api({ code: state.code, op: "setStatus", number: num, status: t.value }));
    });
    if ($("reqBody")) $("reqBody").addEventListener("click", function (e) {
      var b = e.target.closest("[data-act]");
      if (!b) return;
      var act = b.getAttribute("data-act");
      var num = b.getAttribute("data-num");
      if (act === "pay") {
        b.disabled = true;
        refreshAfter(api({ code: state.code, op: "confirmPay", number: num }));
      } else if (act === "del") {
        askDelete(num);
      } else if (act === "saveAt") {
        var input = $("reqBody").querySelector('[data-act="at"][data-num="' + num + '"]');
        var val = input && input.value ? input.value.replace("T", " ") : "";
        if (!val) { toast("اختر التاريخ والوقت أولًا."); return; }
        b.disabled = true;
        refreshAfter(api({ code: state.code, op: "setAppointment", number: num, at: val, kind: "استشارة في المكتب" }));
      }
    });
    if ($("q")) $("q").addEventListener("input", function (e) { state.q = e.target.value; render(); });
    Array.prototype.forEach.call(document.querySelectorAll("[data-filter]"), function (chip) {
      chip.addEventListener("click", function () {
        state.filter = chip.getAttribute("data-filter");
        Array.prototype.forEach.call(document.querySelectorAll("[data-filter]"), function (c) { c.classList.toggle("on", c === chip); });
        render();
      });
    });
    if ($("delYes")) {
      $("delYes").addEventListener("click", function () {
        var num = pendingDelete;
        var kind = pendingKind, id = pendingId;
        if (kind === "request" && !num) return;
        closeDelete();
        if (kind === "case") refreshAfter(api({ code: state.code, op: "deleteCase", id: id }));
        else if (kind === "hearing") refreshAfter(api({ code: state.code, op: "deleteHearing", id: id }));
        else if (kind === "deadline") refreshAfter(api({ code: state.code, op: "deleteDeadline", id: id }));
        else refreshAfter(api({ code: state.code, op: "deleteRequest", number: num }));
      });
    }
    if ($("delNo")) $("delNo").addEventListener("click", closeDelete);
    if ($("delModal")) {
      $("delModal").addEventListener("click", function (e) {
        if (e.target === $("delModal")) closeDelete();
      });
    }
    document.addEventListener("keydown", function (e) {
      if (e.key === "Escape" && $("delModal") && !$("delModal").hidden) closeDelete();
    });

    /* قضايا، جلسات، كلمة سر، تبويبات */
    document.addEventListener("click", function (e) {
      var b = e.target.closest ? e.target.closest("[data-act],[data-ctab]") : null;
      if (!b) return;
      var act = b.getAttribute("data-act");
      if (b.getAttribute("data-ctab")) {
        var tab = b.getAttribute("data-ctab");
        Array.prototype.forEach.call(document.querySelectorAll("[data-ctab]"), function (x) { x.classList.toggle("on", x === b); });
        if ($("clientsWrap")) $("clientsWrap").style.display = tab === "clients" ? "" : "none";
        if ($("casesWrap")) $("casesWrap").style.display = tab === "cases" ? "" : "none";
        return;
      }
      if (act === "pw") openPw(b.getAttribute("data-phone"));
      else if (act === "pay2") openPay(b.getAttribute("data-phone"));
      else if (act === "fee") openFee(b.getAttribute("data-phone"));
      else if (act === "stmt") openStmt(b.getAttribute("data-phone"));
      else if (act === "rev") askReverse(b.getAttribute("data-id"));
      else if (act === "cedit") openCase(b.getAttribute("data-case"));
      else if (act === "cdel") askDeleteCase(b.getAttribute("data-case"));
      else if (act === "hnew") openHearing("", b.getAttribute("data-case"));
      else if (act === "hedit") openHearing(b.getAttribute("data-h"));
      else if (act === "hdel") askDeleteHearing(b.getAttribute("data-h"));
      else if (act === "ddone") toggleDeadline(b.getAttribute("data-dl"));
      else if (act === "dedit") openDeadline(b.getAttribute("data-dl"));
      else if (act === "ddel") askDeleteDeadline(b.getAttribute("data-dl"));
      else if (act === "docs") openDocs(b.getAttribute("data-case"));
      else if (act === "exdel") deleteExpense(b.getAttribute("data-ex"));
      else if (act === "hopen") { expandedHearing = String(expandedHearing) === String(b.getAttribute("data-h")) ? "" : b.getAttribute("data-h"); renderCaseFile(); }
      else if (act === "hdocs") openDocs(b.getAttribute("data-case"), b.getAttribute("data-h"));
      else if (act === "cfile") location.href = "case.html?case=" + encodeURIComponent(b.getAttribute("data-case"));
      else if (act === "stedit") openStaff(b.getAttribute("data-staff"));
      else if (act === "stpw") openSpw(b.getAttribute("data-staff"));
      else if (act === "stdel") {
        var st = (state.staff || []).filter(function (x) { return String(x.id) === String(b.getAttribute("data-staff")); })[0] || {};
        if (window.confirm("تحذف حساب " + (st.name || "") + "؟ الملفات المسندة إليه ستبقى كما هي.")) {
          refreshAfter(api({ code: state.code, op: "staffDelete", id: b.getAttribute("data-staff") }));
        }
      }
    });
    if ($("newCaseBtn")) $("newCaseBtn").addEventListener("click", function () { openCase(""); });
    if ($("caseEditBtn")) $("caseEditBtn").addEventListener("click", function () { openCase(caseIdFromUrl()); });
    if ($("newHearingBtn")) $("newHearingBtn").addEventListener("click", function () {
      openHearing("", $("sessionsBody") ? caseIdFromUrl() : "");
    });
    if ($("caseDocsBtn")) $("caseDocsBtn").addEventListener("click", function () { openDocs(caseIdFromUrl()); });

  /* ---------- تصدير نسخة من بيانات المكتب (JSON كامل + CSV لكل جدول في ملف ZIP) ---------- */
  var EXPORT_TABLES = ["clients", "cases", "hearings", "deadlines", "documents", "expenses", "requests", "staff", "staffActivity", "accounts", "events"];
  function exportData(res) {
    if (res && res.ok && res.data) return { exportedAt: res.exportedAt || "", office: res.office || {}, data: res.data };
    /* بدون السجل المشترك: بنصدّر اللي في الصفحة نفسها */
    var data = {};
    EXPORT_TABLES.forEach(function (k) { data[k] = state[k] || []; });
    data.totals = state.totals || {};
    data.expenseTotals = state.expenseTotals || {};
    return { exportedAt: new Date().toISOString().slice(0, 16).replace("T", " "), office: {}, data: data };
  }
  function stampName() {
    var d = new Date(), p = function (n) { return (n < 10 ? "0" : "") + n; };
    return d.getFullYear() + "-" + p(d.getMonth() + 1) + "-" + p(d.getDate()) + "-" + p(d.getHours()) + p(d.getMinutes());
  }
  function runExport() {
    var btn = $("exportBtn"), out = $("exportOut");
    if (btn) { btn.disabled = true; btn.textContent = "جاري التجهيز…"; }
    if (out) out.textContent = "";
    api({ op: "export" }).then(function (res) {
      var payload = exportData(res);
      var files = [{ name: "office-backup.json", text: JSON.stringify(payload, null, 2) }];
      var counts = [];
      EXPORT_TABLES.forEach(function (k) {
        var rows = (payload.data && payload.data[k]) || [];
        files.push({ name: "csv/" + k + ".csv", text: window.OfficeExport.csvOf(rows) });
        counts.push(k + ": " + rows.length);
      });
      var blob = window.OfficeExport.zipBlob(files);
      var url = URL.createObjectURL(blob);
      var a = document.createElement("a");
      a.href = url;
      a.download = "office-backup-" + stampName() + ".zip";
      document.body.appendChild(a);
      a.click();
      setTimeout(function () { URL.revokeObjectURL(url); if (a.parentNode) a.parentNode.removeChild(a); }, 5000);
      if (out) out.textContent = "تم تنزيل الملف: " + a.download + " (" + Math.max(1, Math.round(blob.size / 1024)) + " كيلوبايت) — " + counts.join(" · ");
      if (btn) { btn.disabled = false; btn.textContent = "تنزيل نسخة من البيانات"; }
    }, function () {
      if (out) out.textContent = "تعذّر تجهيز الملف. جرّب مرة أخرى.";
      if (btn) { btn.disabled = false; btn.textContent = "تنزيل نسخة من البيانات"; }
    });
  }

    if ($("demoWipeBtn")) $("demoWipeBtn").addEventListener("click", openDemo);
    if ($("exportBtn")) $("exportBtn").addEventListener("click", runExport);
    if ($("newExpenseBtn")) $("newExpenseBtn").addEventListener("click", openExpense);
    if ($("exSave")) $("exSave").addEventListener("click", saveExpense);
    if ($("exCancel")) $("exCancel").addEventListener("click", closeExpense);
    if ($("expenseModal")) $("expenseModal").addEventListener("click", function (e) { if (e.target === $("expenseModal")) closeExpense(); });
    ["newDeadlineBtn", "newDeadlineTopBtn"].forEach(function (id) {
      if ($(id)) $(id).addEventListener("click", function () { openDeadline(""); });
    });
    if ($("remindHour")) $("remindHour").addEventListener("input", function () { $("remindHour").dataset.touched = "1"; });
    if ($("notifyChannel")) $("notifyChannel").addEventListener("change", function () { $("notifyChannel").dataset.touched = "1"; });
    if ($("notifySaveBtn")) $("notifySaveBtn").addEventListener("click", function () {
      notifyAction({
        op: "notifySave",
        channel: $("notifyChannel").value,
        email: ($("notifyEmail").value || "").trim(),
        telegramToken: ($("notifyTgToken").value || "").trim(),
        telegramChat: ($("notifyTgChat").value || "").trim()
      }, "اتحفظت القناة.");
      if ($("notifyTgToken")) $("notifyTgToken").value = "";
    });
    if ($("notifyTestBtn")) $("notifyTestBtn").addEventListener("click", function () {
      notifyAction({ op: "notifyTest" }, "بنبعت تجربة…");
    });
    if ($("remindOn")) $("remindOn").addEventListener("click", function () {
      var email = ($("remindEmail").value || "").trim();
      if (!email) { toast("اكتب إيميل المكتب أولًا."); return; }
      reminderAction({ op: "reminderSave", email: email, enabled: true, hour: Number($("remindHour") ? $("remindHour").value : 7) }, "التذكير اتشغّل.");
    });
    if ($("remindOff")) $("remindOff").addEventListener("click", function () {
      var email = ($("remindEmail").value || "").trim();
      reminderAction({ op: "reminderSave", email: email, enabled: false, hour: Number($("remindHour") ? $("remindHour").value : 7) }, "التذكير اتوقف.");
    });
    if ($("remindNow")) $("remindNow").addEventListener("click", function () {
      var email = ($("remindEmail").value || "").trim();
      reminderAction({ op: "reminderNow", email: email }, "بنبعت تجربة…");
    });
    if ($("newStaffBtn")) $("newStaffBtn").addEventListener("click", function () { openStaff(""); });
    if ($("ownSave")) $("ownSave").addEventListener("click", saveOwner);
    if ($("newClientBtn")) $("newClientBtn").addEventListener("click", function () { openClient(); });
    if ($("newCaseTopBtn")) $("newCaseTopBtn").addEventListener("click", function () { openCase(""); });
    if ($("newPaymentTopBtn")) $("newPaymentTopBtn").addEventListener("click", function () { openPayTop(); });
    if ($("clSave")) $("clSave").addEventListener("click", saveClient);
    if ($("clCancel")) $("clCancel").addEventListener("click", closeClient);
    if ($("payClient")) $("payClient").addEventListener("change", function () {
      var ph = $("payClient").value;
      var c = (state.clients || []).filter(function (x) { return String(x.phone) === String(ph); })[0] || {};
      $("payWho").textContent = (c.name ? c.name + " · " : "") + ph;
    });
    if ($("stSave")) $("stSave").addEventListener("click", saveStaff);
    if ($("stCancel")) $("stCancel").addEventListener("click", closeStaff);
    if ($("spwSave")) $("spwSave").addEventListener("click", saveSpw);
    if ($("spwCancel")) $("spwCancel").addEventListener("click", closeSpw);
    if ($("paySave")) $("paySave").addEventListener("click", savePay);
    if ($("payCancel")) $("payCancel").addEventListener("click", function () { $("payModal").hidden = true; });
    if ($("feeSave")) $("feeSave").addEventListener("click", saveFee);
    if ($("feeCancel")) $("feeCancel").addEventListener("click", function () { $("feeModal").hidden = true; });
    if ($("stmtClose")) $("stmtClose").addEventListener("click", function () { $("stmtModal").hidden = true; });
    if ($("revYes")) $("revYes").addEventListener("click", doReverse);
    if ($("revNo")) $("revNo").addEventListener("click", function () { $("revModal").hidden = true; });
    if ($("caseSave")) $("caseSave").addEventListener("click", saveCase);
    if ($("caseCancel")) $("caseCancel").addEventListener("click", closeCase);
    if ($("hSave")) $("hSave").addEventListener("click", saveHearing);
    if ($("hCancel")) $("hCancel").addEventListener("click", closeHearing);
    if ($("pwSave")) $("pwSave").addEventListener("click", savePw);
    if ($("pwCancel")) $("pwCancel").addEventListener("click", closePw);
    ["caseModal", "hearingModal", "pwModal", "payModal", "feeModal", "stmtModal", "revModal", "staffModal", "spwModal", "clientModal", "deadlineModal", "docsModal", "demoModal"].forEach(function (id) {
      var m = $(id);
      if (m) m.addEventListener("click", function (e) { if (e.target === m) m.hidden = true; });
    });

    if ($("logoutBtn")) $("logoutBtn").addEventListener("click", function () {
      var t = state.token;
      forgetCode();
      try { Store.ownerLogout(t); } catch (e) {}
      location.reload();
    });
  }

  function showDash() {
    $("gate").style.display = "none";
    $("dash").style.display = "grid";
    bind();
    load();
  }

  function applyModeNote() {
    var el = $("modeNote");
    if (!el) return;
    el.innerHTML = Store.online()
      ? '<strong>متصل بالسجل المشترك:</strong> كل طلب وموكل وقضية ودفعة تُسجَّل في سجل المكتب، وتبقى محفوظة بعد إغلاق الصفحة ومن أي جهاز. الدخول بحساب المكتب، والمحامون والمساعدون لهم حساباتهم على <a href="staff.html" style="text-decoration:underline">صفحة الفريق</a> ولا يرون الحسابات.'
      : '<strong>وضع محلي:</strong> السجل المشترك غير مُشغَّل، فالبيانات تُخزَّن في هذا المتصفح فقط. شغّله من <a href="setup.html" style="text-decoration:underline">صفحة التشغيل</a>.';
  }

  function startGate() {
    applyModeNote();
    Store.ready().then(applyModeNote);
    $("dash").style.display = "none";
    /* البوابة مش بتظهر غير لما نتأكد إن مفيش جلسة محفوظة شغالة */
    $("gate").style.display = "none";
    var mode = "login";
    function setMode(next) {
      mode = next;
      if ($("gateTitle")) $("gateTitle").textContent = next === "setup" ? "إنشاء حساب المكتب" : "دخول لوحة المكتب";
      if ($("gateSub")) $("gateSub").textContent = next === "setup"
        ? "في المرة الأولى فقط: اختر اسم دخول وكلمة سر للمكتب."
        : "اسم الدخول وكلمة السر التي حددتهما.";
      if ($("setupFields")) $("setupFields").hidden = next !== "setup";
      if ($("gateBtn")) $("gateBtn").textContent = next === "setup" ? "إنشاء حساب المكتب" : "دخول";
      if ($("gateHint")) $("gateHint").innerHTML = next === "setup"
        ? "كلمة السر 8 حروف أو أرقام على الأقل، وتُحفظ مشفّرة. لن تظهر مرة أخرى على الشاشة."
        : "الدخول لصاحب المكتب بس. المحامون والمساعدون بيدخلوا من <a href=\"staff.html\" style=\"text-decoration:underline\">صفحة الفريق</a> بحسابهم.";
    }
    Store.ownerState().then(function (res) {
      if (res && res.ok && res.hasOwner) state.ownerLogin = res.login || "";
      if (res && res.ok && res.hasOwner === false) setMode("setup");
      else setMode("login");
    }, function () { setMode("login"); });

    /* الدخول بضغطة صريحة على «دخول» أو Enter في خانة كلمة السر بس.
       مش بنستخدم submit الفورم عشان ملء كلمة السر المحفوظة في المتصفح ما يدخّلش لوحده. */
    var form = $("gateForm");
    if (form) form.addEventListener("submit", function (e) { e.preventDefault(); });
    function doLogin() {
      var login = ($("ownLogin").value || "").trim();
      var pass = $("ownPass").value || "";
      if (!login || !pass) { $("gateErr").textContent = "اكتب اسم الدخول وكلمة السر."; return; }
      $("gateErr").textContent = "";
      var work;
      if (mode === "setup") {
        if (pass.length < 8) { $("gateErr").textContent = "كلمة السر لازم 8 حروف أو أرقام على الأقل."; return; }
        if ($("ownPass2") && $("ownPass2").value !== pass) { $("gateErr").textContent = "تأكيد كلمة السر غير مطابق."; return; }
        work = Store.ownerSetup(login, pass);
      } else {
        work = Store.ownerLogin(login, pass);
      }
      work.then(function (res) {
        if (!res || !res.ok) {
          if (res && res.needsSetup) { setMode("setup"); return; }
          $("gateErr").textContent = (res && res.error) || "تعذّر تسجيل دخولك الآن.";
          return;
        }
        state.token = res.token;
        state.code = "";
        try { localStorage.setItem(KEY, res.token); } catch (e2) {}
        if ($("ownPass")) $("ownPass").value = "";
        if ($("ownPass2")) $("ownPass2").value = "";
        showDash();
      });
    }
    if ($("gateBtn")) $("gateBtn").addEventListener("click", function (e) { e.preventDefault(); doLogin(); });
    ["ownLogin", "ownPass", "ownPass2"].forEach(function (id) {
      var el = $(id);
      if (!el) return;
      el.addEventListener("keydown", function (e) {
        if (e.key === "Enter" || e.keyCode === 13) { e.preventDefault(); doLogin(); }
      });
    });

    var saved = "";
    try { saved = localStorage.getItem(KEY) || ""; } catch (e) {}
    if (!saved) { $("gate").style.display = "grid"; return; }
    state.token = saved;
    Store.ownerState().then(function (res) {
      if (!res || !res.ok || !res.hasOwner) { $("gate").style.display = "grid"; return; }
      api({ op: "list" }).then(function (r2) {
        if (r2 && r2.ok) { showDash(); return; }
        if (r2 && r2.code === "AUTH") {
          /* الجلسة انتهت فعلاً: نمسح التوكن ونطلب دخول */
          state.token = "";
          try { localStorage.removeItem(KEY); } catch (e3) {}
        } else if ($("gateErr")) {
          $("gateErr").textContent = "تعذّر الاتصال بالسجل. جرّب مرة أخرى.";
        }
        $("gate").style.display = "grid";
      }, function () {
        if ($("gateErr")) $("gateErr").textContent = "تعذّر الاتصال بالسجل. جرّب مرة أخرى.";
        $("gate").style.display = "grid";
      });
    }, function () { $("gate").style.display = "grid"; });
  }

  document.addEventListener("DOMContentLoaded", startGate);
})();
