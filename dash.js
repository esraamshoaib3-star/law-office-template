/* لوحة المكتب — واجهة برنامج فعلي (نسخة تجريبية).
   بتقرأ وتكتب من نفس طبقة البيانات في system.js. */
(function () {
  "use strict";

  var KEY = "template_admin_code";
  var $ = function (id) { return document.getElementById(id); };
  var esc = function (s) {
    return String(s == null ? "" : s).replace(/[&<>"']/g, function (c) {
      return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c];
    });
  };
  var STATUSES = (window.SYSTEM && SYSTEM.statuses) || ["جديد", "قيد المراجعة", "محدد له ميعاد", "مكتمل"];

  var state = { code: "", requests: [], appointments: [], q: "", filter: "all" };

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

  function load() {
    return Store.admin({ code: state.code, op: "list" }).then(function (res) {
      if (!res || !res.ok) return res;
      state.requests = res.requests || [];
      state.appointments = res.appointments || [];
      render();
      return res;
    });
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

    $("kpis").innerHTML =
      kpi("إجمالي الطلبات", rs.length, "كل الطلبات المسجلة") +
      kpi("جديد", counts["جديد"] || 0, "محتاج مراجعة") +
      kpi("محدد له ميعاد", counts["محدد له ميعاد"] || 0, "عليه موعد") +
      kpi("بانتظار تأكيد التحويل", waiting, "دفع محتاج تأكيد");

    var rows = filtered().map(rowHTML).join("");
    $("reqBody").innerHTML = rows || '<tr><td colspan="7"><div class="empty">مفيش طلبات مطابقة.</div></td></tr>';
    $("reqCount").textContent = filtered().length + " من " + rs.length;

    renderAgenda();
    $("lastSync").textContent = "آخر تحديث: " + new Date().toLocaleTimeString("ar-EG", { hour: "2-digit", minute: "2-digit" });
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
      '<td><button class="btn-mini danger" data-act="del" data-num="' + esc(r.number) + '" type="button">حذف</button></td>' +
      "</tr>";
  }

  function renderAgenda() {
    var list = (state.appointments || []).slice().sort(function (a, b) { return String(a.at).localeCompare(String(b.at)); });
    if (!list.length) {
      $("agenda").innerHTML = '<div class="empty">مفيش مواعيد محددة.</div>';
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

  var pendingDelete = "";

  function askDelete(num) {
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
      if (!res || !res.ok) { toast((res && res.error) || "مش قادرين نحفظ التعديل."); return; }
      state.requests = res.requests || state.requests;
      state.appointments = res.appointments || state.appointments;
      render();
      toast("اتحفظ التعديل.");
    });
  }

  function bind() {
    $("reqBody").addEventListener("change", function (e) {
      var t = e.target;
      if (t.getAttribute("data-act") !== "status") return;
      var num = t.getAttribute("data-num");
      refreshAfter(Store.admin({ code: state.code, op: "setStatus", number: num, status: t.value }));
    });
    $("reqBody").addEventListener("click", function (e) {
      var b = e.target.closest("[data-act]");
      if (!b) return;
      var act = b.getAttribute("data-act");
      var num = b.getAttribute("data-num");
      if (act === "pay") {
        b.disabled = true;
        refreshAfter(Store.admin({ code: state.code, op: "confirmPay", number: num }));
      } else if (act === "del") {
        askDelete(num);
      } else if (act === "saveAt") {
        var input = $("reqBody").querySelector('[data-act="at"][data-num="' + num + '"]');
        var val = input && input.value ? input.value.replace("T", " ") : "";
        if (!val) { toast("اختار تاريخ ووقت الأول."); return; }
        b.disabled = true;
        refreshAfter(Store.admin({ code: state.code, op: "setAppointment", number: num, at: val, kind: "استشارة في المكتب" }));
      }
    });
    $("q").addEventListener("input", function (e) { state.q = e.target.value; render(); });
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
        if (!num) return;
        closeDelete();
        refreshAfter(Store.admin({ code: state.code, op: "deleteRequest", number: num }));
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

    $("logoutBtn").addEventListener("click", function () {
      try { sessionStorage.removeItem(KEY); } catch (e) {}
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
      ? '<strong>متصل بالسجل المشترك:</strong> كل طلب بيتسجل من صفحة العميل بيظهر هنا، وبيفضل محفوظ بعد قفل الصفحة ومن أي جهاز. البيانات تجريبية، ومتقدرش تعتمد عليها كسجل مكتب حقيقي. رمز العرض: <strong dir="ltr">OFFICE-2026</strong>.'
      : '<strong>وضع تجريبي محلي:</strong> البيانات هنا وهمية (عميل تجريبي 1، 2، 3…) وبتتخزن في المتصفح ده بس. الحماية برمز دخول بسيط للعرض، مش حماية حقيقية، وأي حد يعرف الرابط والرمز يقدر يدخل. رمز العرض: <strong dir="ltr">OFFICE-2026</strong>.';
  }

  function startGate() {
    applyModeNote();
    Store.ready().then(applyModeNote);
    $("dash").style.display = "none";
    $("gate").style.display = "grid";
    var form = $("gateForm");
    form.addEventListener("submit", function (e) {
      e.preventDefault();
      var code = $("code").value.trim();
      if (!code) { $("gateErr").textContent = "اكتب رمز الدخول."; return; }
      Store.admin({ code: code, op: "list" }).then(function (res) {
        if (!res || !res.ok) { $("gateErr").textContent = (res && res.error) || "رمز الدخول غلط."; return; }
        state.code = code;
        try { sessionStorage.setItem(KEY, code); } catch (e2) {}
        showDash();
      });
    });
    var saved = "";
    try { saved = sessionStorage.getItem(KEY) || ""; } catch (e) {}
    if (saved) { $("code").value = saved; form.dispatchEvent(new Event("submit", { cancelable: true })); }
  }

  document.addEventListener("DOMContentLoaded", startGate);
})();
