/* Builds a real, selectable-text Arabic PDF from the AI result, in the browser.
   pdf-lib embeds a subset of a font that carries both Arabic and Latin, and
   fontkit does the Arabic shaping, so the text stays copyable in the PDF.
   Each line is split into Arabic and Latin runs and laid out right to left, so
   English words and numbers inside an Arabic line keep their own direction. */
(function () {
  var A4W = 595.28, A4H = 841.89, MARGIN = 48;
  var INK = [0.078, 0.078, 0.086], ACCENT = [0.760, 0.094, 0.106], MUTED = [0.396, 0.388, 0.416], LINE = [0.902, 0.882, 0.878];
  var readyP = null;

  function loadScript(src) {
    return new Promise(function (resolve, reject) {
      var s = document.createElement("script");
      s.src = src;
      s.onload = function () { resolve(); };
      s.onerror = function () { reject(new Error("lib_failed")); };
      document.head.appendChild(s);
    });
  }

  function ready() {
    if (readyP) return readyP;
    readyP = Promise.resolve()
      .then(function () { return window.PDFLib ? null : loadScript("./pdf-lib.min.js?v=1"); })
      .then(function () { return window.fontkit ? null : loadScript("./fontkit.umd.min.js?v=1"); })
      .then(function () {
        if (!window.PDFLib) throw new Error("lib_failed");
        return fetch("./arabic-sans.ttf?v=1").then(function (r) {
          if (!r.ok) throw new Error("font_failed");
          return r.arrayBuffer();
        });
      });
    return readyP;
  }

  function classify(ch) {
    var c = ch.charCodeAt(0);
    if ((c >= 0x0600 && c <= 0x06FF) || (c >= 0x0750 && c <= 0x077F) || (c >= 0x08A0 && c <= 0x08FF) ||
        (c >= 0xFB50 && c <= 0xFDFF) || (c >= 0xFE70 && c <= 0xFEFF)) return "rtl";
    if (/[A-Za-z0-9]/.test(ch)) return "ltr";
    return "neutral";
  }

  /* split one line into runs, so Arabic and English each keep their direction */
  function segmentsOf(text) {
    var segs = [], cur = null;
    for (var i = 0; i < text.length; i++) {
      var ch = text.charAt(i), cls = classify(ch);
      if (cls === "neutral") {
        if (!cur) { segs.push({ dir: "rtl", text: "" }); cur = segs[segs.length - 1]; }
        cur.text += ch;
        continue;
      }
      if (cur && cur.dir === cls) cur.text += ch;
      else { segs.push({ dir: cls, text: ch }); cur = segs[segs.length - 1]; }
    }
    var merged = [];
    segs.forEach(function (s) {
      var last = merged[merged.length - 1];
      if (last && last.dir === s.dir) last.text += s.text;
      else merged.push({ dir: s.dir, text: s.text });
    });
    return merged.filter(function (s) { return s.text.length; });
  }

  function blocksFromHtml(html) {
    var host = document.createElement("div");
    host.innerHTML = html || "";
    var out = [];
    function push(text, kind) {
      text = (text || "").replace(/\s+/g, " ").trim();
      if (text) out.push({ text: text, kind: kind });
    }
    function walk(node) {
      Array.prototype.forEach.call(node.children, function (el) {
        var tag = el.tagName.toLowerCase();
        if (tag === "hr") { out.push({ kind: "hr" }); return; }
        if (tag === "h1" || tag === "h2" || tag === "h3" || tag === "h4") { push(el.textContent, "h"); return; }
        if (tag === "li") { push(el.textContent, "li"); return; }
        if (tag === "p") {
          var cls = el.className || "";
          if (/(^|\s)q(\s|$)/.test(cls)) { push(el.textContent, "q"); return; }
          if (/(^|\s)a(\s|$)/.test(cls)) { push(el.textContent, "a"); return; }
          push(el.textContent, "p");
          return;
        }
        if (el.children.length) { walk(el); return; }
        push(el.textContent, "p");
      });
    }
    walk(host);
    if (!out.length) push(host.textContent, "p");
    return out;
  }

  function build(opts) {
    return ready().then(function (fontBytes) {
      var PDFLib = window.PDFLib;
      return PDFLib.PDFDocument.create().then(function (doc) {
        doc.registerFontkit(window.fontkit);
        return doc.embedFont(fontBytes, { subset: true }).then(function (font) {
          var pages = [], page = null, y = 0;

          function rgb(c) { return PDFLib.rgb(c[0], c[1], c[2]); }
          function width(text, size) { return font.widthOfTextAtSize(text, size); }
          function newPage() { page = doc.addPage([A4W, A4H]); pages.push(page); y = A4H - MARGIN; }
          function need(space) { if (y - space < MARGIN + 26) newPage(); }

          function wrap(text, size, maxWidth) {
            var words = text.split(" "), lines = [], line = "";
            for (var i = 0; i < words.length; i++) {
              var next = line ? line + " " + words[i] : words[i];
              if (width(next, size) <= maxWidth || !line) line = next;
              else { lines.push(line); line = words[i]; }
            }
            if (line) lines.push(line);
            return lines;
          }

          /* draw one line, right to left, keeping Latin runs in their own order */
          function drawLine(text, size, color, opts) {
            opts = opts || {};
            var segs = segmentsOf(text);
            if (!segs.length) return;
            var widths = segs.map(function (s) { return width(s.text, size); });
            var total = widths.reduce(function (a, b) { return a + b; }, 0);
            var x;
            if (opts.center) x = (A4W - total) / 2;
            else x = A4W - MARGIN - (opts.indent || 0) - total;
            if (x < MARGIN) x = MARGIN;
            for (var i = segs.length - 1; i >= 0; i--) {
              page.drawText(segs[i].text, { x: x, y: y, size: size, font: font, color: rgb(color) });
              x += widths[i];
            }
          }

          newPage();

          wrap(opts.title || "ملخص", 17, A4W - 2 * MARGIN).forEach(function (t) {
            drawLine(t, 17, ACCENT);
            y -= 22;
          });
          if (opts.sub) {
            wrap(opts.sub, 9.5, A4W - 2 * MARGIN).forEach(function (t) {
              drawLine(t, 9.5, MUTED);
              y -= 13;
            });
          }
          y -= 6;
          page.drawLine({ start: { x: MARGIN, y: y }, end: { x: A4W - MARGIN, y: y }, thickness: 1.4, color: rgb(ACCENT) });
          y -= 20;

          blocksFromHtml(opts.html).forEach(function (b) {
            if (b.kind === "hr") {
              need(18);
              y -= 6;
              page.drawLine({ start: { x: MARGIN, y: y }, end: { x: A4W - MARGIN, y: y }, thickness: 0.7, color: rgb(LINE) });
              y -= 14;
              return;
            }
            var size = 11.5, color = INK, indent = 0, lead = 18, gap = 6;
            if (b.kind === "h") { size = 13.5; color = ACCENT; lead = 20; gap = 9; }
            else if (b.kind === "q") { size = 11.5; lead = 18; gap = 2; }
            else if (b.kind === "a") { size = 11; color = MUTED; lead = 17; gap = 10; }
            else if (b.kind === "li") { indent = 10; lead = 18; gap = 4; }
            var text = b.kind === "li" ? "• " + b.text : b.text;
            var lines = wrap(text, size, A4W - 2 * MARGIN - indent);
            need(lead * Math.min(lines.length, 3) + gap);
            lines.forEach(function (line) {
              need(lead);
              drawLine(line, size, color, { indent: indent });
              y -= lead;
            });
            y -= gap;
          });

          var total = pages.length;
          pages.forEach(function (p, i) {
            var saved = page;
            page = p;
            var savedY = y;
            y = MARGIN - 24;
            drawLine("صفحة " + (i + 1) + " من " + total + " · pEdf", 8.5, MUTED, { center: true });
            page = saved;
            y = savedY;
          });

          return doc.save().then(function (bytes) {
            return new Blob([bytes], { type: "application/pdf" });
          });
        });
      });
    });
  }

  function download(opts, filename) {
    return build(opts).then(function (blob) {
      var url = URL.createObjectURL(blob);
      var a = document.createElement("a");
      a.href = url;
      a.download = filename || "pEdf.pdf";
      document.body.appendChild(a);
      a.click();
      a.remove();
      setTimeout(function () { URL.revokeObjectURL(url); }, 20000);
      return blob.size;
    });
  }

  window.AIpdf = { build: build, download: download };
})();
