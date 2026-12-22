(function () {
  "use strict";

  // قائمة الموبايل
  var toggle = document.getElementById("navToggle");
  var nav = document.getElementById("siteNav");
  if (toggle && nav) {
    toggle.addEventListener("click", function () {
      var open = nav.classList.toggle("open");
      toggle.setAttribute("aria-expanded", open ? "true" : "false");
    });
    nav.addEventListener("click", function (e) {
      if (e.target.tagName === "A") {
        nav.classList.remove("open");
        toggle.setAttribute("aria-expanded", "false");
      }
    });
  }

  // نموذج طلب الاستشارة: يفتح واتساب برسالة جاهزة على رقم المكتب
  var WA_NUMBER = "201000000000";
  var WA_DISPLAY = "01000000000";

  var form = document.getElementById("consultForm");
  if (form) {
    var status = document.getElementById("formStatus");
    var fallback = document.getElementById("formFallback");
    var preview = document.getElementById("fallbackText");
    var fName = document.getElementById("fName");
    var fPhone = document.getElementById("fPhone");
    var fType = document.getElementById("fType");
    var fDetails = document.getElementById("fDetails");
    var errName = document.getElementById("errName");
    var errPhone = document.getElementById("errPhone");

    var setError = function (input, node, show) {
      if (!input || !node) return;
      node.classList.toggle("show", !!show);
      input.classList.toggle("invalid", !!show);
      input.setAttribute("aria-invalid", show ? "true" : "false");
    };

    var buildText = function (name, phone, type, details) {
      return [
        "طلب استشارة — مكتب المحاماة والاستشارات القانونية",
        "",
        "الاسم: " + name,
        "الهاتف: " + phone,
        "نوع الملف: " + type,
        "ملخص الموضوع: " + (details || "—")
      ].join("\n");
    };

    form.addEventListener("submit", function (e) {
      e.preventDefault();

      var name = (fName.value || "").trim();
      var phone = (fPhone.value || "").trim().replace(/[\s-]/g, "");
      var type = (fType.value || "").trim() || "غير محدد";
      var details = (fDetails.value || "").trim();

      var badName = name.length < 3;
      var badPhone = !/^(\+?20)?0?1[0-9]{9}$/.test(phone);
      setError(fName, errName, badName);
      setError(fPhone, errPhone, badPhone);

      if (badName || badPhone) {
        if (status) {
          status.className = "form-status show";
          status.setAttribute("role", "alert");
          status.textContent = "اكتب الاسم ورقم موبايل صحيح قبل الإرسال.";
        }
        if (fallback) fallback.classList.remove("show");
        (badName ? fName : fPhone).focus();
        return;
      }

      var text = buildText(name, phone, type, details);
      var url = "https://wa.me/" + WA_NUMBER + "?text=" + encodeURIComponent(text);
      var isMobile = /Android|iPhone|iPad|iPod|Windows Phone|Mobile/i.test(navigator.userAgent);

      // رسالتك جاهزة: نجهّز زر «افتح واتساب» ونحاول نفتحه في تاب جديد
      var openWaBtn = document.getElementById("openWaBtn");
      if (openWaBtn) openWaBtn.href = url;
      if (preview) preview.textContent = text;
      if (fallback) fallback.classList.add("show");

      var opened = null;
      try { opened = window.open(url, "_blank"); } catch (err) { opened = null; }
      if (opened) { try { opened.opener = null; } catch (err2) {} }

      if (status) {
        status.className = "form-status show ok";
        status.setAttribute("role", "status");
        status.textContent = opened
          ? "اتفتح واتساب في تاب جديد برسالتك جاهزة — ابعت الرسالة من عندك."
          : "رسالتك جاهزة. اضغط «افتح واتساب» تحت، أو اتصل بالمكتب مباشرة.";
      }

      if (!opened && fallback) {
        fallback.scrollIntoView({ block: "center" });
        if (openWaBtn) openWaBtn.focus({ preventScroll: true });
      }
    });

    var copyBtn = document.getElementById("copyMsgBtn");
    if (copyBtn) {
      copyBtn.addEventListener("click", function () {
        var txt = preview ? preview.textContent : "";
        var done = function () {
          copyBtn.textContent = "اتنسخت ✓";
          setTimeout(function () { copyBtn.textContent = "انسخ الرسالة"; }, 2500);
        };
        if (navigator.clipboard && navigator.clipboard.writeText) {
          navigator.clipboard.writeText(txt).then(done, function () {});
        } else if (preview) {
          var range = document.createRange();
          range.selectNodeContents(preview);
          var sel = window.getSelection();
          sel.removeAllRanges();
          sel.addRange(range);
          try { document.execCommand("copy"); done(); } catch (err) {}
        }
      });
    }
  }

  // سنة التذييل
  var y = document.getElementById("year");
  if (y) {
    y.textContent = String(new Date().getFullYear());
  }

  // بيانات المحامي: صورة واسم ونبذة، من office.json
  var lawyerName = document.getElementById("lawyerName");
  if (lawyerName && typeof fetch === "function") {
    fetch("office.json?t=" + Date.now(), { cache: "no-store" })
      .then(function (r) { return r.ok ? r.json() : null; })
      .then(function (cfg) {
        var lw = (cfg && cfg.lawyer) || {};
        if (lw.name) lawyerName.textContent = lw.name;
        var t = document.getElementById("lawyerTitle");
        if (t && lw.title) t.textContent = lw.title;
        var b = document.getElementById("lawyerBio");
        if (b && lw.bio) b.textContent = lw.bio;
        var photo = document.getElementById("lawyerPhoto");
        var note = document.getElementById("lawyerPhotoNote");
        if (photo && lw.photo) {
          var img = new Image();
          img.alt = lw.name || "المحامي";
          img.onload = function () { photo.innerHTML = ""; photo.appendChild(img); };
          img.onerror = function () { if (note) note.hidden = false; };
          img.src = lw.photo;
        }
      })
      .catch(function () {});
  }
})();
