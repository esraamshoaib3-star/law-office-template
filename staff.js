/* صفحة المحامين والمساعدين: كل واحد بيشوف الملفات المسندة له بس.
   مفيش أي بيانات حسابات أو فلوس في الرد أصلاً — السجل مش بيبعتها. */
(function () {
  "use strict";
  var KEY = "template_staff_token";
  var $ = function (id) { return document.getElementById(id); };
  var esc = function (s) {
    return String(s == null ? "" : s).replace(/[&<>"']/g, function (c) {
      return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c];
    });
  };
  var state = { token: "", me: null, cases: [], hearings: [], requests: [], team: [] , deadlines: [], documents: []};

  function toast(msg) {
    var t = $("toast");
    if (!t) return;
    t.textContent = msg;
    t.classList.add("show");
    clearTimeout(t._h);
    t._h = setTimeout(function () { t.classList.remove("show"); }, 2400);
  }
  function pad2(n) { return (n < 10 ? "0" : "") + n; }
  function todayStr() {
    var d = new Date();
    return d.getFullYear() + "-" + pad2(d.getMonth() + 1) + "-" + pad2(d.getDate());
  }
  function dayLabel(dateStr) {
    if (!dateStr) return "";
    var a = new Date(String(dateStr) + "T00:00:00");
    var b = new Date(todayStr() + "T00:00:00");
    if (isNaN(a.getTime())) return "";
    var n = Math.round((a.getTime() - b.getTime()) / 86400000);
    if (n === 0) return "اليوم";
    if (n === 1) return "غدًا";
    if (n > 1) return "بعد " + daysWord(n);
    if (n === -1) return "أمس";
    return "فاتت من " + daysWord(n);
  }
  function daysWord(n) {
    n = Math.abs(n);
    if (n === 1) return "يوم";
    if (n === 2) return "يومين";
    if (n >= 3 && n <= 10) return n + " أيام";
    return n + " يومًا";
  }
  function roleLabel(r) { return r === "lawyer" ? "محامي" : "مساعد"; }

  function kpi(label, val, hint) {
    return '<div class="kpi"><u>' + label + '</u><b>' + val + '</b><i>' + hint + "</i></div>";
  }

  function load() {
    return Store.staffData(state.token).then(function (res) {
      if (!res || !res.ok) { logout(true); return res; }
      state.me = res.me;
      state.cases = res.cases || [];
      state.hearings = res.hearings || [];
      state.requests = res.requests || [];
      state.deadlines = res.deadlines || [];
      state.documents = res.documents || [];
      state.team = res.team || [];
      render();
      return res;
    });
  }

  function render() {
    var me = state.me || {};
    $("whoName").textContent = (me.name || "") + " · " + roleLabel(me.role);
    $("whoAvatar").textContent = (me.name || "م").trim().charAt(0);
    var nextHearing = null;
    state.cases.forEach(function (c) {
      (c.hearings || []).forEach(function (h) {
        if (String(h.date) >= todayStr() && (!nextHearing || String(h.date) < String(nextHearing.date))) nextHearing = h;
      });
    });
    state.hearings.forEach(function (h) {
      if (String(h.date) >= todayStr() && (!nextHearing || String(h.date) < String(nextHearing.date))) nextHearing = h;
    });
    $("staffKpis").innerHTML =
      kpi("ملفات مسندة لك", state.cases.length, "قضايا") +
      kpi("جلسات قادمة", (state.cases.reduce(function (n, c) { return n + (c.hearings || []).filter(function (h) { return String(h.date) >= todayStr(); }).length; }, 0)) + state.hearings.filter(function (h) { return String(h.date) >= todayStr(); }).length, nextHearing ? dayLabel(nextHearing.date) + " · " + nextHearing.date : "مفيش جلسات") +
      kpi("طلبات مسندة", state.requests.length, "من الموقع") +
      kpi("مواعيد قانونية", (state.deadlines || []).filter(function (d) { return !d.done; }).length, (function () {
        var nx = (state.deadlines || []).filter(function (d) { return !d.done; })[0];
        return nx ? dayLabel(nx.date) + " · " + nx.date : "مفيش مواعيد";
      })());
    $("lastSync").textContent = "آخر تحديث: " + new Date().toLocaleTimeString("ar-EG", { hour: "2-digit", minute: "2-digit" });

    var html = "";
    if (!state.cases.length && !state.hearings.length && !state.requests.length && !(state.deadlines || []).length) {
      html = '<div class="panel"><div class="empty" style="padding:26px">لا يوجد شيء مسند إليك بعد. المكتب يسند الملفات من لوحة المكتب.</div></div>';
    }

    if (state.cases.length) {
      html += '<div class="panel"><div class="panel-head"><h2>قضاياي</h2><span class="small muted">' + state.cases.length + "</span></div><div class=\"staff-list\">";
      html += state.cases.map(caseCard).join("");
      html += "</div></div>";
    }
    if (state.hearings.length) {
      html += '<div class="panel"><div class="panel-head"><h2>جلسات مسندة لي</h2></div><div class="staff-list">';
      html += state.hearings.map(function (h) {
        return '<div class="staff-card">' +
          '<div class="staff-card-head"><b>' + esc(h.caseTitle || "جلسة") + '</b><span class="pill pill-booked">' + esc(h.date) + (h.time ? " · " + esc(h.time) : "") + "</span></div>" +
          '<p class="small muted">' + esc(h.court || "") + (h.caseNo ? " · قضية " + esc(h.caseNo) : "") + (h.clientName ? " · " + esc(h.clientName) : "") + "</p>" +
          '<p class="small muted">' + esc(h.type || "جلسة") + (h.note ? " · " + esc(h.note) : "") + "</p>" +
          "</div>";
      }).join("");
      html += "</div></div>";
    }
    if ((state.deadlines || []).length) {
      html += '<div class="panel"><div class="panel-head"><h2>مواعيد قانونية</h2><span class="small muted">' + state.deadlines.filter(function (d) { return !d.done; }).length + " مفتوح</span></div><div class=\"staff-list\">";
      html += state.deadlines.map(function (d) {
        var late = !d.done && String(d.date) < todayStr();
        return '<div class="staff-card">' +
          '<div class="staff-card-head"><b>' + esc(d.title || "") + '</b>' +
          '<span class="pill ' + (d.done ? "pill-done" : (late ? "pill-wait" : "pill-booked")) + '">' + esc(d.date) + (d.time ? " · " + esc(d.time) : "") + (d.done ? " · تم" : (late ? " · فات" : "")) + "</span></div>" +
          '<p class="small muted">' + esc(d.kind || "ميعاد قانوني") + (d.caseTitle ? " · " + esc(d.caseTitle) : "") + (d.clientName ? " · " + esc(d.clientName) : "") + "</p>" +
          (d.note ? '<p class="small muted">' + esc(d.note) + "</p>" : "") +
          '<div class="row-actions"><button class="btn-mini' + (d.done ? "" : " primary") + '" data-act="ddone" data-dl="' + esc(d.id) + '" type="button">' + (d.done ? "رجّع الميعاد" : "تم") + "</button></div>" +
          "</div>";
      }).join("");
      html += "</div></div>";
    }
    if (state.requests.length) {
      html += '<div class="panel"><div class="panel-head"><h2>طلبات مسندة لي</h2></div><div class="tbl-wrap"><table class="tbl"><thead><tr><th>الطلب</th><th>العميل</th><th>النوع</th><th>الحالة</th></tr></thead><tbody>';
      html += state.requests.map(function (r) {
        var opts = ["جديد", "قيد المراجعة", "محدد له ميعاد", "مكتمل"].map(function (s) {
          return '<option value="' + esc(s) + '"' + (s === r.status ? " selected" : "") + ">" + esc(s) + "</option>";
        }).join("");
        return '<tr><td><span class="ref">' + esc(r.number) + '</span><br><span class="small muted">' + esc(r.createdAt || "") + "</span></td>" +
          '<td class="client"><b>' + esc(r.name || "") + '</b><small dir="ltr">' + esc(r.phone || "") + "</small></td>" +
          "<td>" + esc(r.type || "") + '<br><span class="small muted">' + esc((r.details || "").slice(0, 60)) + "</span></td>" +
          '<td><select class="p-in" data-act="status" data-num="' + esc(r.number) + '">' + opts + "</select></td></tr>";
      }).join("");
      html += "</tbody></table></div></div>";
    }
    $("work").innerHTML = html;
  }

  function docsBlock(caseId) {
    var list = (state.documents || []).filter(function (d) { return String(d.caseId) === String(caseId); });
    if (!list.length) return "";
    return '<div class="staff-hearings" style="margin-top:8px"><p class="small muted" style="margin:0 0 6px">مستندات الملف</p>' +
      list.map(function (d) {
        return '<div class="ag-item"><span><b><bdi>' + esc(d.name || "") + "</bdi></b> " +
          '<span class="small muted" dir="ltr"><bdi>' + esc(sizeLabel(d.size)) + "</bdi></span></span>" +
          '<span class="sp"><button class="btn-mini" data-act="docget" data-doc="' + esc(d.id) + '" type="button">تنزيل</button></span></div>';
      }).join("") + "</div>";
  }

  function sizeLabel(n) {
    var v = Number(n || 0);
    if (!v) return "";
    if (v < 1024) return v + " بايت";
    if (v < 1024 * 1024) return (v / 1024).toFixed(0) + " ك.ب";
    return (v / (1024 * 1024)).toFixed(1) + " م.ب";
  }

  function downloadDoc(id, btn) {
    if (btn) { btn.disabled = true; btn.textContent = "بينزّل…"; }
    Store.staffAdd({ token: state.token, op: "docDownload", id: id }).then(function (res) {
      if (btn) { btn.disabled = false; btn.textContent = "تنزيل"; }
      if (!res || !res.ok) { toast((res && res.error) || "تعذّر تنزيل الملف."); return; }
      try {
        var bin = atob(res.data);
        var bytes = new Uint8Array(bin.length);
        for (var i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
        var blob = new Blob([bytes], { type: res.mime || "application/octet-stream" });
        var url = URL.createObjectURL(blob);
        var a = document.createElement("a");
        a.href = url; a.download = res.name || "document";
        document.body.appendChild(a); a.click(); document.body.removeChild(a);
        setTimeout(function () { URL.revokeObjectURL(url); }, 4000);
      } catch (e) { toast("تم تحميل الملف لكن تعذّر تجهيزه للتنزيل."); }
    });
  }

  function caseCard(c) {
    var hearings = (c.hearings || []).map(function (h) {
      return '<div class="ag-item court"><time dir="ltr">' + esc(h.time || "") + "</time><span><b>" + esc(h.date) + "</b> " +
        '<span class="small muted">' + esc(h.type || "جلسة") + (h.court ? " · " + esc(h.court) : "") + "</span></span></div>";
    }).join("");
    var log = (c.log || []).map(function (l) {
      return '<li><span class="small muted" dir="ltr">' + esc(l.at) + "</span> · <b>" + esc(l.by || "") + "</b> · " + esc(l.text) + "</li>";
    }).join("");
    var assign = "";
    if (state.me && state.me.canAssign && state.team.length) {
      assign = '<div class="row-actions" style="margin-top:8px">' +
        '<select class="p-in" data-assign-target="' + esc(c.id) + '">' + state.team.map(function (t) {
          return '<option value="' + esc(t.id) + '">' + esc(t.name + " · " + roleLabel(t.role)) + "</option>";
        }).join("") + "</select>" +
        '<button class="btn-mini" data-act="handover" data-case="' + esc(c.id) + '" type="button">أسند لغيري</button></div>';
    }
    return '<div class="staff-card">' +
      '<div class="staff-card-head"><b>' + esc(c.title || "قضية") + '</b><span class="pill pill-review">' + esc(c.status || "") + "</span></div>" +
      '<p class="small muted">' + esc(c.name || "") + (c.phone ? " · " + esc(c.phone) : "") +
      (c.court ? " · " + esc(c.court) : "") + (c.caseNo ? " · قضية " + esc(c.caseNo) : "") + "</p>" +
      (hearings ? '<div class="staff-hearings">' + hearings + "</div>" : '<p class="small muted">لا توجد جلسات مسجلة.</p>') +
      (log ? '<ul class="log-list">' + log + "</ul>" : "") +
      docsBlock(c.id) +
      '<div class="note-form">' +
      '<textarea class="p-in" rows="2" data-note="' + esc(c.id) + '" placeholder="أضف ملاحظة على الملف (تظهر للمكتب)"></textarea>' +
      '<div class="row-actions" style="margin-top:8px">' +
      '<button class="btn-mini primary" data-act="note" data-case="' + esc(c.id) + '" type="button">أضف ملاحظة</button>' +
      '<input class="p-in" type="date" data-hdate="' + esc(c.id) + '" style="max-width:150px">' +
      '<input class="p-in" type="time" data-htime="' + esc(c.id) + '" style="max-width:120px">' +
      '<button class="btn-mini" data-act="hearing" data-case="' + esc(c.id) + '" type="button">أضف جلسة</button>' +
      "</div></div>" + assign +
      "</div>";
  }

  function addNote(caseId, btn) {
    var box = document.querySelector('[data-note="' + caseId + '"]');
    var text = box ? box.value.trim() : "";
    if (text.length < 2) { toast("اكتب الملاحظة أولًا."); return; }
    btn.disabled = true;
    Store.staffAdd({ token: state.token, op: "note", caseId: caseId, text: text }).then(function (res) {
      btn.disabled = false;
      if (!res || !res.ok) { toast((res && res.error) || "تعذّر حفظ الملاحظة."); return; }
      toast("اتحفظت الملاحظة.");
      load();
    });
  }

  function addHearing(caseId, btn) {
    var d = document.querySelector('[data-hdate="' + caseId + '"]');
    var t = document.querySelector('[data-htime="' + caseId + '"]');
    var date = d ? d.value : "";
    if (!date) { toast("اختار تاريخ الجلسة."); return; }
    btn.disabled = true;
    Store.staffAdd({ token: state.token, op: "hearing", caseId: caseId, date: date, time: t ? t.value : "", type: "جلسة" }).then(function (res) {
      btn.disabled = false;
      if (!res || !res.ok) { toast((res && res.error) || "تعذّر إضافة الجلسة."); return; }
      toast("اتضافت الجلسة.");
      load();
    });
  }

  function handover(caseId, btn) {
    var sel = document.querySelector('[data-assign-target="' + caseId + '"]');
    if (!sel || !sel.value) return;
    btn.disabled = true;
    Store.staffAdd({ token: state.token, op: "assign", kind: "case", id: caseId, staffId: sel.value }).then(function (res) {
      btn.disabled = false;
      if (!res || !res.ok) { toast((res && res.error) || "الإسناد للمكتب بس."); return; }
      toast("اتحوّل الملف.");
      load();
    });
  }

  function showWork() {
    $("gate").style.display = "none";
    $("dash").style.display = "grid";
    bind();
    load();
  }

  function logout(silent) {
    var token = state.token;
    state.token = "";
    state.me = null;
    try { localStorage.removeItem(KEY); } catch (e) {}
    if (token) Store.staffLogout(token);
    $("dash").style.display = "none";
    $("gate").style.display = "grid";
    if (!silent) $("gateErr").textContent = "";
  }

  var bound = false;
  function bind() {
    if (bound) return;
    bound = true;
    document.addEventListener("click", function (e) {
      var b = e.target.closest ? e.target.closest("[data-act]") : null;
      if (!b) return;
      var act = b.getAttribute("data-act");
      if (act === "note") addNote(b.getAttribute("data-case"), b);
      else if (act === "hearing") addHearing(b.getAttribute("data-case"), b);
      else if (act === "handover") handover(b.getAttribute("data-case"), b);
      else if (act === "docget") downloadDoc(b.getAttribute("data-doc"), b);
      else if (act === "ddone") {
        var dl = (state.deadlines || []).filter(function (x) { return String(x.id) === String(b.getAttribute("data-dl")); })[0] || {};
        b.disabled = true;
        Store.staffAdd({ token: state.token, op: "deadlineDone", id: dl.id, done: !dl.done }).then(function (res) {
          if (!res || !res.ok) { b.disabled = false; toast((res && res.error) || "تعذّر تحديث الميعاد."); return; }
          toast(dl.done ? "الميعاد رجع مفتوح." : "الميعاد اتقفل.");
          load();
        });
      }
    });
    document.addEventListener("change", function (e) {
      var t = e.target;
      if (!t || t.getAttribute("data-act") !== "status") return;
      var num = t.getAttribute("data-num");
      Store.staffAdd({ token: state.token, op: "status", number: num, status: t.value }).then(function (res) {
        if (!res || !res.ok) { toast((res && res.error) || "تعذّر تغيير الحالة."); return; }
        toast("اتغيّرت الحالة.");
        load();
      });
    });
    $("logoutBtn").addEventListener("click", function () { logout(false); });
  }

  function applyNote() {
    var online = Store.online && Store.online();
    $("modeNote").innerHTML = online
      ? "<strong>السجل المشترك يعمل:</strong> ما تضيفه هنا يُحفظ في ملف المكتب ويظهر للمكتب فورًا. الحسابات والمبالغ المالية لا تظهر في هذه الصفحة."
      : "<strong>السجل المشترك غير مُشغَّل:</strong> تعمل صفحة المحامين والمساعدين عند تشغيل السجل المشترك من لوحة المكتب.";
  }

  function start() {
    applyNote();
    if (Store.ready) Store.ready().then(applyNote);
    $("dash").style.display = "none";
    $("gate").style.display = "none";
    function doStaffLogin() {
      var phone = ($("stPhoneLogin").value || "").trim();
      var pass = $("stPassLogin").value || "";
      if (!phone || !pass) { $("gateErr").textContent = "اكتب رقم الموبايل وكلمة السر."; return; }
      $("gateErr").textContent = "";
      Store.staffLogin(phone, pass).then(function (res) {
        if (!res || !res.ok) { $("gateErr").textContent = (res && res.error) || "تعذّر تسجيل دخولك الآن."; return; }
        state.token = res.token;
        try { localStorage.setItem(KEY, res.token); } catch (e2) {}
        $("stPassLogin").value = "";
        showWork();
      });
    }
    var sform = $("gateForm");
    if (sform) sform.addEventListener("submit", function (e) { e.preventDefault(); });
    var sbtn = sform ? sform.querySelector("button[type=submit]") : null;
    if (sbtn) sbtn.addEventListener("click", function (e) { e.preventDefault(); doStaffLogin(); });
    ["stPhoneLogin", "stPassLogin"].forEach(function (id) {
      var el = $(id);
      if (!el) return;
      el.addEventListener("keydown", function (e) {
        if (e.key === "Enter" || e.keyCode === 13) { e.preventDefault(); doStaffLogin(); }
      });
    });
    var saved = "";
    try { saved = localStorage.getItem(KEY) || ""; } catch (e) {}
    if (!saved) { $("gate").style.display = "grid"; return; }
    $("gate").style.display = "none";
    state.token = saved;
    Store.staffData(saved).then(function (res) {
      if (res && res.ok) { showWork(); return; }
      if (res && res.code === "AUTH") {
        try { localStorage.removeItem(KEY); } catch (e3) {}
        state.token = "";
      }
      $("gate").style.display = "grid";
    }, function () { $("gate").style.display = "grid"; });
  }

  document.addEventListener("DOMContentLoaded", start);
})();
