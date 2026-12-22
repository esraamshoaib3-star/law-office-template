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

  /* نموذج طلب الاستشارة بيتعامل معاه system-ui.js: بيسجل الطلب في السجل المشترك
     وبعدين بيفتح واتساب المكتب برسالة جاهزة لو رقم المكتب متسجل في office.json. */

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
