/* قيم المكتب من office.json: الرقم والعنوان والمواعيد.
   تغيير office.json يغيّرها في كل الصفحات، ولو الرقم لسه القيمة الافتراضية مايظهرش خالص. */
(function () {
  var OLD_PHONE = "01000000000";
  var OLD_ADDRESS = "شارع الجمهورية – القاهرة";
  var OLD_HOURS = "السبت – الخميس، 10 ص – 6 م";
  var SEP = /^[\s·،,|\-–]+|[\s·،,|\-–]+$/g;

  function digits(v) { return String(v == null ? "" : v).replace(/\D/g, ""); }
  /* نفس قاعدة بوابة الموكلين: رقم حقيقي = 8 أرقام على الأقل وفيه 3 أرقام غير الصفر.
     كده القيمة الافتراضية 01000000000 ما بتتعرضش خالص. */
  function realPhone(v) {
    var d = digits(v);
    return (d.length >= 8 && d.replace(/0/g, "").length >= 3) ? d : "";
  }
  function telHref(d) {
    if (!d) return "";
    if (d.indexOf("00") === 0) return "tel:+" + d.slice(2);
    if (d.charAt(0) === "0") return "tel:+20" + d.slice(1);
    return "tel:+" + d;
  }
  function hideWithParents(el) {
    if (!el) return;
    el.style.display = "none";
    var p = el.parentElement;
    while (p && p !== document.body) {
      if ((p.textContent || "").replace(/[\s\u00a0]/g, "") !== (el.textContent || "").replace(/[\s\u00a0]/g, "")) break;
      p.style.display = "none";
      el = p;
      p = p.parentElement;
    }
  }
  function nodes() {
    var out = [], w = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT, null), n;
    while ((n = w.nextNode())) if (n.nodeValue && n.nodeValue.trim()) out.push(n);
    return out;
  }

  function apply(phone, address, hours) {
    var display = phone ? String(phone).trim() : "";
    var phoneHosts = [];
    nodes().forEach(function (node) {
      var v = node.nodeValue;
      if (v.indexOf(OLD_PHONE) >= 0) {
        node.nodeValue = phone ? v.split(OLD_PHONE).join(display) : v.split(OLD_PHONE).join("").replace(SEP, "");
        phoneHosts.push(node.parentElement);
      }
      v = node.nodeValue;
      if (!v) return;
      if (v.indexOf(OLD_ADDRESS) >= 0) {
        node.nodeValue = address ? v.split(OLD_ADDRESS).join(address) : v.split(OLD_ADDRESS).join("").replace(SEP, "");
      }
      v = node.nodeValue;
      if (!v) return;
      if (v.indexOf(OLD_HOURS) >= 0) {
        node.nodeValue = hours ? v.split(OLD_HOURS).join(hours) : v.split(OLD_HOURS).join("").replace(SEP, "");
      }
    });
    if (!phone) {
      phoneHosts.forEach(function (el) {
        if (!el) return;
        if (!(el.textContent || "").trim()) hideWithParents(el);
      });
    }
    if (!phone) {
      Array.prototype.forEach.call(document.querySelectorAll('[data-office-phone-block]'), function (el) { el.style.display = "none"; });
    }
    Array.prototype.forEach.call(document.querySelectorAll('a[href^="tel:"]'), function (a) {
      if (phone) a.setAttribute("href", telHref(phone));
      else hideWithParents(a);
    });
    Array.prototype.forEach.call(document.querySelectorAll('meta[name="description"], meta[property="og:description"], meta[name="twitter:description"]'), function (m) {
      var c = m.getAttribute("content") || "";
      if (!c) return;
      if (c.indexOf(OLD_PHONE) >= 0) c = phone ? c.split(OLD_PHONE).join(display) : c.replace(/هاتف[^،.]*[،.]\s*/g, "").split(OLD_PHONE).join("");
      if (address) c = c.split(OLD_ADDRESS).join(address);
      if (hours) c = c.split(OLD_HOURS).join(hours);
      m.setAttribute("content", c);
    });
  }

  function run() {
    if (typeof fetch !== "function") return;
    fetch("office.json?t=" + Date.now(), { cache: "no-store" })
      .then(function (r) { return r.ok ? r.json() : null; })
      .then(function (cfg) {
        cfg = cfg || {};
        apply(realPhone(cfg.phone),
              String(cfg.address == null ? "" : cfg.address).trim(),
              String(cfg.hours == null ? "" : cfg.hours).trim());
      })
      .catch(function () {});
  }
  if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", run);
  else run();
})();
