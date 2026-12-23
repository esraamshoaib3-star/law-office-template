/* بناء ملف ZIP (من غير ضغط) وملفات CSV — يستخدمه زر تصدير البيانات.
   بيشتغل في المتصفح (window.OfficeExport) وفي الاختبارات (module.exports). */
(function (root) {
  var CRC_TABLE = (function () {
    var t = [], c, n, k;
    for (n = 0; n < 256; n++) { c = n; for (k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1); t[n] = c >>> 0; }
    return t;
  })();
  function crc32(bytes) {
    var c = 0xFFFFFFFF;
    for (var i = 0; i < bytes.length; i++) c = CRC_TABLE[(c ^ bytes[i]) & 0xFF] ^ (c >>> 8);
    return (c ^ 0xFFFFFFFF) >>> 0;
  }
  function utf8(str) {
    if (typeof TextEncoder !== "undefined") return new TextEncoder().encode(str);
    var out = [], i, code;
    for (i = 0; i < str.length; i++) {
      code = str.charCodeAt(i);
      if (code < 0x80) out.push(code);
      else if (code < 0x800) out.push(0xC0 | (code >> 6), 0x80 | (code & 63));
      else out.push(0xE0 | (code >> 12), 0x80 | ((code >> 6) & 63), 0x80 | (code & 63));
    }
    return new Uint8Array(out);
  }
  function u16(v) { return [v & 255, (v >> 8) & 255]; }
  function u32(v) { return [v & 255, (v >>> 8) & 255, (v >>> 16) & 255, (v >>> 24) & 255]; }

  /* files: [{ name: "x.csv", text: "..." }] */
  function zipBytes(files) {
    var parts = [], central = [], offset = 0;
    files.forEach(function (f) {
      var data = utf8(f.text), name = utf8(f.name), crc = crc32(data), size = data.length;
      var head = [0x50, 0x4b, 0x03, 0x04].concat(u16(20), u16(0x0800), u16(0), u16(0), u16(0), u32(crc), u32(size), u32(size), u16(name.length), u16(0));
      parts.push(new Uint8Array(head), name, data);
      central.push({ name: name, crc: crc, size: size, offset: offset });
      offset += head.length + name.length + size;
    });
    var cdStart = offset, cdSize = 0;
    central.forEach(function (c) {
      var rec = [0x50, 0x4b, 0x01, 0x02].concat(u16(20), u16(20), u16(0x0800), u16(0), u16(0), u16(0), u32(c.crc), u32(c.size), u32(c.size), u16(c.name.length), u16(0), u16(0), u16(0), u16(0), u32(0), u32(c.offset));
      parts.push(new Uint8Array(rec), c.name);
      cdSize += rec.length + c.name.length;
    });
    parts.push(new Uint8Array([0x50, 0x4b, 0x05, 0x06].concat(u16(0), u16(0), u16(files.length), u16(files.length), u32(cdSize), u32(cdStart), u16(0))));
    var total = 0;
    parts.forEach(function (p) { total += p.length; });
    var out = new Uint8Array(total), at = 0;
    parts.forEach(function (p) { out.set(p, at); at += p.length; });
    return out;
  }
  function zipBlob(files) {
    return new Blob([zipBytes(files)], { type: "application/zip" });
  }
  function csvCell(v) {
    if (v == null) return "";
    var s = typeof v === "object" ? JSON.stringify(v) : String(v);
    if (/[",\n\r;]/.test(s)) s = '"' + s.replace(/"/g, '""') + '"';
    return s;
  }
  function csvOf(rows) {
    if (!rows || !rows.length) return "\uFEFF";
    var cols = [];
    rows.forEach(function (r) {
      Object.keys(r || {}).forEach(function (k) { if (cols.indexOf(k) < 0) cols.push(k); });
    });
    var lines = [cols.map(csvCell).join(",")];
    rows.forEach(function (r) { lines.push(cols.map(function (c) { return csvCell((r || {})[c]); }).join(",")); });
    return "\uFEFF" + lines.join("\r\n") + "\r\n";
  }
  var api = { zipBytes: zipBytes, zipBlob: zipBlob, csvOf: csvOf, crc32: crc32 };
  if (typeof module === "object" && module.exports) module.exports = api;
  root.OfficeExport = api;
})(typeof self !== "undefined" ? self : this);
