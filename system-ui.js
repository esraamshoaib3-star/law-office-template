/* واجهات النظام: طلب استشارة، تتبع، دفع، لوحة المكتب */
(function () {
  "use strict";

  var $ = function (id) { return document.getElementById(id); };
  var esc = function (s) {
    return String(s == null ? "" : s).replace(/[&<>"']/g, function (c) {
      return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c];
    });
  };

  var STATUS_CLASS = {
    "جديد": "st-new",
    "قيد المراجعة": "st-review",
    "محدد له ميعاد": "st-booked",
    "مكتمل": "st-done"
  };

  function modeBanner() {
    var els = document.querySelectorAll("[data-mode]");
    if (!els.length) return;
    var text = Store.online()
      ? "متصل بالسجل المشترك: الطلبات بتتحفظ في سجل المكتب، وبتفضل موجودة من أي جهاز."
      : "وضع تجريبي محلي: البيانات بتتحفظ في المتصفح ده بس. لما السجل المشترك يتشغّل، الطلبات بتفضل موجودة من أي جهاز.";
    for (var i = 0; i < els.length; i++) els[i].textContent = text;
  }

  function pill(status) {
    return '<span class="status-pill ' + (STATUS_CLASS[status] || "st-new") + '">' + esc(status) + "</span>";
  }

  /* ---------- 1) طلب استشارة ---------- */
  var consult = $("consultForm");
  if (consult) {
    var status = $("formStatus");
    var result = $("requestResult");
    var fName = $("fName"), fPhone = $("fPhone"), fType = $("fType"), fDetails = $("fDetails");
    var errName = $("errName"), errPhone = $("errPhone");

    var setErr = function (input, node, on) {
      if (!input || !node) return;
      node.classList.toggle("show", !!on);
      input.classList.toggle("invalid", !!on);
    };

    consult.addEventListener("submit", function (e) {
      e.preventDefault();
      var name = (fName.value || "").trim();
      var phone = (fPhone.value || "").trim().replace(/[\s-]/g, "");
      var type = (fType.value || "").trim() || "غير محدد";
      var details = (fDetails.value || "").trim();

      var badName = name.length < 3;
      var badPhone = !/^(\+?20)?0?1[0-9]{9}$/.test(phone);
      setErr(fName, errName, badName);
      setErr(fPhone, errPhone, badPhone);
      if (badName || badPhone) {
        if (status) {
          status.className = "form-status show";
          status.textContent = "اكتب الاسم ورقم موبايل صحيح قبل الإرسال.";
        }
        (badName ? fName : fPhone).focus();
        return;
      }

      var btn = consult.querySelector("button[type=submit]");
      if (btn) { btn.disabled = true; btn.textContent = "جارٍ تسجيل الطلب…"; }
      if (status) { status.className = "form-status"; status.textContent = ""; }

      Store.create({ name: name, phone: phone, type: type, details: details })
        .then(function (res) {
          if (btn) { btn.disabled = false; btn.textContent = "إرسال الطلب"; }
          if (!res || !res.ok) {
            if (status) {
              status.className = "form-status show";
              status.textContent = (res && res.error) || "مش قادرين نسجل الطلب دلوقتي. اتصل بالمكتب على 01000000000.";
            }
            return;
          }
          var n = res.number;
          consult.reset();

          /* رسالة واتساب المكتب: الاسم والموبايل والموضوع كل واحد في سطر.
             لو رقم واتساب المكتب مش متسجل، مابنفتحش أي رقم غلط — الطلب اتسجل والمكتب بيتواصل. */
          var waNumber = String((window.SYSTEM && SYSTEM.whatsapp) || "").replace(/[^\d]/g, "");
          var waText = [
            "طلب استشارة — مكتب المحاماة والاستشارات القانونية",
            "رقم الطلب: " + n,
            "الاسم: " + name,
            "الهاتف: " + phone,
            "نوع الملف: " + type,
            "ملخص الموضوع: " + (details || "—")
          ].join("\n");
          var waUrl = waNumber ? ("https://wa.me/" + waNumber + "?text=" + encodeURIComponent(waText)) : "";
          var opened = null;
          if (waUrl) {
            try { opened = window.open(waUrl, "_blank"); } catch (err) { opened = null; }
            if (opened) { try { opened.opener = null; } catch (err2) {} }
          }

          if (result) {
            result.classList.add("show");
            result.innerHTML =
              '<h3>تم تسجيل طلبك</h3>' +
              '<p class="req-number" dir="ltr">' + esc(n) + "</p>" +
              '<p>احتفظ بالرقم ده، هتحتاجه في تتبع الطلب. لو حبيت تدفع حجز الاستشارة، ادفع من صفحة الدفع بنفس الرقم.</p>' +
              (waUrl
                ? '<p class="small muted">رسالة واتساب المكتب جاهزة بالاسم والموبايل والموضوع — ابعت الرسالة من عندك عشان توصل للمكتب.</p>'
                : '<p class="small muted">المكتب هيتواصل معاك على الرقم اللي كتبته.</p>') +
              '<div class="fallback-actions">' +
              '<a class="btn btn-gold" href="track.html?n=' + encodeURIComponent(n) + '">تتبع الطلب</a>' +
              '<a class="btn btn-navy" href="pay.html?n=' + encodeURIComponent(n) + '&p=' + encodeURIComponent(phone) + '">دفع الحجز</a>' +
              (waUrl ? '<a class="btn btn-outline" href="' + waUrl + '" target="_blank" rel="noopener">افتح واتساب المكتب</a>' : "") +
              "</div>";
            result.scrollIntoView({ block: "center" });
          }
          if (status) {
            status.className = "form-status show ok";
            status.textContent = "اتسجل الطلب برقم " + n + "." +
              (waUrl
                ? (opened ? " فتحنا واتساب المكتب برسالتك جاهزة — ابعت الرسالة من عندك." : " اضغط «افتح واتساب المكتب» تحت عشان تبعته.")
                : " المكتب هيتواصل معاك على الرقم اللي كتبته.") +
              (res.warning ? " " + res.warning : "");
          }
        })
        .catch(function () {
          if (btn) { btn.disabled = false; btn.textContent = "إرسال الطلب"; }
          if (status) {
            status.className = "form-status show";
            status.textContent = "حصلت مشكلة في الاتصال. اتصل بالمكتب على 01000000000.";
          }
        });
    });
  }

  function dayLabel(dateStr) {
    if (!dateStr) return "";
    var a = new Date(String(dateStr) + "T00:00:00");
    var now = new Date();
    var b = new Date(now.getFullYear() + "-" + (now.getMonth() < 9 ? "0" : "") + (now.getMonth() + 1) + "-" + (now.getDate() < 10 ? "0" : "") + now.getDate() + "T00:00:00");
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

  function hearingsBlock(list) {
    var rows = (list || []).filter(function (h) { return String(h.date) >= todayISO(); }).slice(0, 3);
    if (!rows.length) return "";
    return '<div class="hear-block"><span class="label">جلساتك القادمة</span>' +
      rows.map(function (h) {
        return '<div class="hear-row"><span class="when" dir="ltr">' + esc(h.date + (h.time ? " · " + h.time : "")) + '</span>' +
          '<span>' + esc(h.title || "") + (h.court ? " · " + esc(h.court) : "") + '</span>' +
          '<span class="badge">' + esc(dayLabel(h.date)) + '</span></div>';
      }).join("") + "</div>";
  }

  function todayISO() {
    var d = new Date();
    var p = function (n) { return (n < 10 ? "0" : "") + n; };
    return d.getFullYear() + "-" + p(d.getMonth() + 1) + "-" + p(d.getDate());
  }

  /* ---------- 2) تتبع الطلب ---------- */
  var trackForm = $("trackForm");
  if (trackForm) {
    var tNumber = $("tNumber"), tPhone = $("tPhone");
    var tOut = $("trackResult");
    var tStatus = $("trackStatus");
    var qs = new URLSearchParams(location.search);
    if (qs.get("n")) tNumber.value = qs.get("n");
    if (qs.get("p")) tPhone.value = qs.get("p");

    trackForm.addEventListener("submit", function (e) {
      e.preventDefault();
      var n = (tNumber.value || "").trim();
      var p = (tPhone.value || "").trim().replace(/[\s-]/g, "");
      if (!n || !p) {
        if (tStatus) { tStatus.className = "form-status show"; tStatus.textContent = "اكتب رقم الطلب ورقم الموبايل."; }
        return;
      }
      if (tStatus) { tStatus.className = "form-status"; tStatus.textContent = ""; }
      Store.track(n, p).then(function (res) {
        if (!res || !res.ok) {
          if (tOut) tOut.classList.remove("show");
          if (tStatus) { tStatus.className = "form-status show"; tStatus.textContent = (res && res.error) || "مفيش طلب بالبيانات دي."; }
          return;
        }
        var r = res.request;
        var idx = SYSTEM.statuses.indexOf(r.status);
        var steps = SYSTEM.statuses.map(function (s, i) {
          return '<li class="' + (i <= idx ? "done" : "") + '"><span class="dot"></span><span>' + esc(s) + "</span></li>";
        }).join("");
        if (tOut) {
          tOut.classList.add("show");
          tOut.innerHTML =
            '<div class="track-head"><div><span class="label">رقم الطلب</span><strong dir="ltr">' + esc(r.number) + "</strong></div>" +
            "<div>" + pill(r.status) + "</div></div>" +
            '<p class="small muted">آخر تحديث: ' + esc(r.updatedAt || r.createdAt) + "</p>" +
            '<ol class="timeline">' + steps + "</ol>" +
            '<div class="track-grid">' +
            '<div><span class="label">نوع الملف</span><p>' + esc(r.type) + "</p></div>" +
            '<div><span class="label">الميعاد</span><p>' + (r.appointment ? esc(r.appointment) : "لسه ماتحددش") + "</p></div>" +
            '<div><span class="label">حالة دفع الحجز</span><p>' + esc(r.payStatus || "لا يوجد") + "</p></div>" +
            (r.note ? '<div class="wide"><span class="label">ملاحظة المكتب</span><p>' + esc(r.note) + "</p></div>" : "") +
            "</div>" +
            hearingsBlock(res.hearings) +
            '<div class="fallback-actions" style="margin-top:14px">' +
            '<a class="btn btn-navy" href="pay.html?n=' + encodeURIComponent(r.number) + "&p=" + encodeURIComponent(r.phone) + '">دفع حجز الاستشارة</a>' +
            '<a class="btn btn-outline" href="portal.html">بوابة العميل</a>' +
            "</div>";
        }
      });
    });
  }

  /* ---------- 3) دفع الحجز ---------- */
  var payForm = $("payForm");
  if (payForm) {
    var pNumber = $("pNumber"), pPhone = $("pPhone"), pRef = $("pRef");
    var pStatus = $("payStatus");
    var pOut = $("payResult");
    var qs2 = new URLSearchParams(location.search);
    if (qs2.get("n")) pNumber.value = qs2.get("n");
    if (qs2.get("p")) pPhone.value = qs2.get("p");
    var dep = document.querySelectorAll("[data-deposit]");
    var vf = document.querySelectorAll("[data-vodafone]");
    var applyPayConfig = function () {
      for (var i = 0; i < dep.length; i++) dep[i].textContent = SYSTEM.deposit + " ج.م";
      for (var j = 0; j < vf.length; j++) vf[j].textContent = SYSTEM.vodafone;
    };
    applyPayConfig();
    Store.ready().then(applyPayConfig);

    payForm.addEventListener("submit", function (e) {
      e.preventDefault();
      var n = (pNumber.value || "").trim();
      var p = (pPhone.value || "").trim().replace(/[\s-]/g, "");
      var ref = (pRef.value || "").trim();
      if (!n || !p || ref.length < 4) {
        if (pStatus) { pStatus.className = "form-status show"; pStatus.textContent = "اكتب رقم الطلب والموبايل ومرجع التحويل."; }
        return;
      }
      Store.pay(n, p, ref).then(function (res) {
        if (!res || !res.ok) {
          if (pStatus) { pStatus.className = "form-status show"; pStatus.textContent = (res && res.error) || "مفيش طلب بالبيانات دي."; }
          return;
        }
        payForm.reset();
        if (pOut) {
          pOut.classList.add("show");
          pOut.innerHTML =
            '<h3>اتسجل مرجع التحويل</h3>' +
            "<p>طلبك دلوقتي <strong>بانتظار تأكيد التحويل</strong>. المكتب هيراجع المرجع ويأكد الحجز، وبعدها حالة الطلب هتتغير في صفحة التتبع.</p>" +
            '<div class="fallback-actions" style="margin-top:12px">' +
            '<a class="btn btn-navy" href="track.html?n=' + encodeURIComponent(n) + "&p=" + encodeURIComponent(p) + '">تتبع الطلب</a>' +
            "</div>";
          pOut.scrollIntoView({ block: "center" });
        }
        if (pStatus) { pStatus.className = "form-status"; pStatus.textContent = ""; }
      });
    });
  }

  /* ---------- 4) لوحة المكتب ---------- */
  var gate = $("adminGate");
  if (gate) {
    var CODE_KEY = "ali_admin_code";
    var board = $("adminBoard");
    var listEl = $("reqList");
    var agendaEl = $("agendaList");
    var statsEl = $("adminStats");
    var codeInput = $("adminCode");
    var gateStatus = $("gateStatus");
    var code = sessionStorage.getItem(CODE_KEY) || "";

    function render(data) {
      var reqs = data.requests || [];
      var appts = (data.appointments || []).slice().sort(function (a, b) { return String(a.at).localeCompare(String(b.at)); });
      if (statsEl) {
        var counts = {};
        reqs.forEach(function (r) { counts[r.status] = (counts[r.status] || 0) + 1; });
        statsEl.innerHTML = SYSTEM.statuses.map(function (s) {
          return '<div class="stat"><span class="stat-num">' + (counts[s] || 0) + '</span><span class="stat-lbl">' + esc(s) + "</span></div>";
        }).join("") + '<div class="stat"><span class="stat-num">' + appts.length + '</span><span class="stat-lbl">مواعيد</span></div>';
      }
      if (listEl) {
        if (!reqs.length) {
          listEl.innerHTML = '<p class="muted small">مفيش طلبات لسه.</p>';
        } else {
          listEl.innerHTML = reqs.map(function (r) {
            var opts = SYSTEM.statuses.map(function (s) {
              return '<option value="' + esc(s) + '"' + (s === r.status ? " selected" : "") + ">" + esc(s) + "</option>";
            }).join("");
            return '<article class="req-card" data-num="' + esc(r.number) + '">' +
              '<div class="req-top"><div><strong dir="ltr">' + esc(r.number) + "</strong> " + pill(r.status) + "</div>" +
              '<span class="small muted">' + esc(r.createdAt) + "</span></div>" +
              '<div class="req-body"><div><span class="label">العميل</span><p>' + esc(r.name) + " — " + '<span dir="ltr">' + esc(r.phone) + "</span></p></div>" +
              '<div><span class="label">نوع الملف</span><p>' + esc(r.type) + "</p></div>" +
              '<div class="wide"><span class="label">الملخص</span><p>' + esc(r.details) + "</p></div>" +
              '<div><span class="label">الميعاد</span><p>' + (r.appointment ? esc(r.appointment) : "—") + "</p></div>" +
              '<div><span class="label">التحويل</span><p>' + esc(r.payStatus || "لا يوجد") + (r.payRef ? " · " + esc(r.payRef) : "") + "</p></div></div>" +
              '<div class="req-actions">' +
              '<label class="inline">الحالة<select class="input input-sm" data-act="status">' + opts + "</select></label>" +
              '<label class="inline">ميعاد جديد<input class="input input-sm" type="text" placeholder="2026-12-25 11:00" value="' + esc(r.appointment) + '" data-act="at"></label>' +
              '<button class="btn btn-outline btn-sm" data-act="save" type="button">حفظ التعديل</button>' +
              (r.payStatus === "بانتظار تأكيد التحويل" ? '<button class="btn btn-gold btn-sm" data-act="pay" type="button">تأكيد التحويل</button>' : "") +
              "</div></article>";
          }).join("");
        }
      }
      if (agendaEl) {
        if (!appts.length) {
          agendaEl.innerHTML = '<p class="muted small">مفيش مواعيد محجوزة.</p>';
        } else {
          var byDay = {};
          appts.forEach(function (a) {
            var day = String(a.at).slice(0, 10) || "بدون تاريخ";
            (byDay[day] = byDay[day] || []).push(a);
          });
          agendaEl.innerHTML = Object.keys(byDay).sort().map(function (day) {
            return '<div class="agenda-day"><h4>' + esc(day) + "</h4>" + byDay[day].map(function (a) {
              return '<div class="agenda-row"><span dir="ltr">' + esc(String(a.at).slice(11)) + "</span>" +
                "<span>" + esc(a.name) + "</span><span class=\"small muted\" dir=\"ltr\">" + esc(a.number) + "</span>" +
                '<span class="small muted">' + esc(a.kind || "") + "</span></div>";
            }).join("") + "</div>";
          }).join("");
        }
      }
    }

    function load(withCode) {
      Store.admin({ code: withCode, op: "list" }).then(function (res) {
        if (!res || !res.ok) {
          if (gateStatus) { gateStatus.className = "form-status show"; gateStatus.textContent = (res && res.error) || "رمز الدخول غلط."; }
          gate.style.display = "";
          if (board) board.style.display = "none";
          sessionStorage.removeItem(CODE_KEY);
          return;
        }
        code = withCode;
        sessionStorage.setItem(CODE_KEY, code);
        gate.style.display = "none";
        if (board) board.style.display = "";
        render(res);
      });
    }

    $("gateForm").addEventListener("submit", function (e) {
      e.preventDefault();
      var v = (codeInput.value || "").trim();
      if (!v) return;
      load(v);
    });

    if (listEl) {
      listEl.addEventListener("click", function (e) {
        var btn = e.target.closest("[data-act]");
        if (!btn) return;
        var card = btn.closest(".req-card");
        var num = card.getAttribute("data-num");
        var act = btn.getAttribute("data-act");
        var statusSel = card.querySelector('[data-act="status"]');
        var atInput = card.querySelector('[data-act="at"]');

        if (act === "save") {
          Store.admin({ code: code, op: "setStatus", number: num, status: statusSel.value })
            .then(function (res) {
              if (!res || !res.ok) return;
              var at = (atInput.value || "").trim();
              if (at) {
                return Store.admin({ code: code, op: "setAppointment", number: num, at: at });
              }
              return res;
            })
            .then(function (res) { if (res && res.ok) render(res); });
        } else if (act === "pay") {
          Store.admin({ code: code, op: "confirmPay", number: num })
            .then(function (res) { if (res && res.ok) render(res); });
        }
      });
    }

    if ($("logoutBtn")) {
      $("logoutBtn").addEventListener("click", function () {
        sessionStorage.removeItem(CODE_KEY);
        location.reload();
      });
    }

    if (code) load(code); else { gate.style.display = ""; if (board) board.style.display = "none"; }
  }

  Store.ready().then(modeBanner);
})();
