/* Word (.docx) -> PDF in the browser with a real, selectable Arabic text layer.
   JSZip reads the document, fontkit + pdf-lib shape and draw it, so the text
   stays copyable (lam-alef joined, 120/80 and SpO2 in their own direction). */
(function () {
  var A4W = 595.28, A4H = 841.89, MARGIN = 56;
  var INK = [0.078, 0.078, 0.086], ACCENT = [0.760, 0.094, 0.106];
  var readyP = null, fontBytes = null;

  function loadScript(src) {
    return new Promise(function (resolve, reject) {
      var el = document.createElement("script");
      el.src = src;
      el.onload = function () { resolve(); };
      el.onerror = function () { reject(new Error("lib_failed")); };
      document.head.appendChild(el);
    });
  }

  function ready() {
    if (readyP) return readyP;
    readyP = Promise.resolve()
      .then(function () { return window.JSZip ? null : loadScript("./jszip.min.js?v=1"); })
      .then(function () { return window.PDFLib ? null : loadScript("./pdf-lib.min.js?v=1"); })
      .then(function () { return window.fontkit ? null : loadScript("./fontkit.umd.min.js?v=1"); })
      .then(function () {
        if (!window.JSZip || !window.PDFLib || !window.fontkit) throw new Error("lib_failed");
        return fetch("./arabic-sans.ttf?v=1").then(function (r) {
          if (!r.ok) throw new Error("font_failed");
          return r.arrayBuffer();
        });
      })
      .then(function (b) { fontBytes = b; return b; });
    return readyP;
  }

  function readBytes(file) {
    return new Promise(function (resolve, reject) {
      var fr = new FileReader();
      fr.onload = function () { resolve(new Uint8Array(fr.result)); };
      fr.onerror = function () { reject(new Error("bad_file")); };
      fr.readAsArrayBuffer(file);
    });
  }

  /* ---------- reading the document ---------- */
  function xmlDoc(str) { return new DOMParser().parseFromString(str, "application/xml"); }
  function child(el, name) {
    if (!el) return null;
    for (var c = el.firstElementChild; c; c = c.nextElementSibling) if (c.localName === name) return c;
    return null;
  }
  function attr(el, name) {
    if (!el) return null;
    return el.getAttribute("w:" + name) || el.getAttribute(name);
  }

  function paraRuns(p) {
    var runs = [], all = p.getElementsByTagName("*");
    for (var i = 0; i < all.length; i++) {
      var n = all[i];
      if (n.localName === "t") {
        var rPr = n.parentNode && n.parentNode.localName === "r" ? child(n.parentNode, "rPr") : null;
        var bold = !!(rPr && child(rPr, "b"));
        var szEl = rPr ? child(rPr, "sz") : null;
        var sz = szEl ? parseInt(attr(szEl, "val"), 10) : 0;
        runs.push({ text: n.textContent, bold: bold, size: sz ? sz / 2 : 0 });
      } else if (n.localName === "tab") runs.push({ text: " ", bold: false, size: 0 });
      else if (n.localName === "br") runs.push({ text: " ", bold: false, size: 0 });
    }
    return runs;
  }

  function readPara(p) {
    var pPr = child(p, "pPr"), align = "right", level = 0, isList = false;
    if (pPr) {
      var jc = child(pPr, "jc");
      if (jc && attr(jc, "val") === "center") align = "center";
      if (child(pPr, "numPr")) isList = true;
      var ps = child(pPr, "pStyle");
      if (ps) {
        var st = (attr(ps, "val") || "").toLowerCase();
        if (/^heading([1-6])$/.test(st)) level = parseInt(st.replace("heading", ""), 10);
        else if (st === "title") level = 1;
      }
    }
    var runs = paraRuns(p), text = "";
    runs.forEach(function (r) { text += r.text; });
    text = text.replace(/[ \t]+/g, " ").trim();
    if (!text) return null;
    var bold = false, size = 0;
    runs.forEach(function (r) { if (r.bold) bold = true; if (r.size && !size) size = r.size; });
    return { type: "p", text: text, bold: bold, align: align, level: level, list: isList, size: size };
  }

  function readTable(tbl) {
    var grid = [], gridEl = child(tbl, "tblGrid");
    if (gridEl) {
      for (var g = gridEl.firstElementChild; g; g = g.nextElementSibling) {
        if (g.localName === "gridCol") grid.push(parseInt(attr(g, "w"), 10) || 0);
      }
    }
    var rows = [], trs = tbl.children;
    for (var i = 0; i < trs.length; i++) {
      if (trs[i].localName !== "tr") continue;
      var cells = [], tcs = trs[i].children;
      for (var j = 0; j < tcs.length; j++) {
        if (tcs[j].localName !== "tc") continue;
        var txt = "";
        var ts = tcs[j].getElementsByTagName("*");
        for (var k = 0; k < ts.length; k++) if (ts[k].localName === "t") txt += ts[k].textContent + " ";
        cells.push(txt.replace(/\s+/g, " ").trim());
      }
      if (cells.length) rows.push(cells);
    }
    return { type: "table", rows: rows, grid: grid };
  }

  function parseDocx(bytes) {
    return window.JSZip.loadAsync(bytes).then(function (zip) {
      var f = zip.file("word/document.xml");
      if (!f) throw new Error("bad_file");
      return f.async("string");
    }).then(function (xml) {
      var doc = xmlDoc(xml);
      var body = doc.getElementsByTagName("w:body")[0] || doc.getElementsByTagName("body")[0];
      var blocks = [];
      if (!body) return blocks;
      for (var c = body.firstElementChild; c; c = c.nextElementSibling) {
        if (c.localName === "p") { var b = readPara(c); if (b) blocks.push(b); }
        else if (c.localName === "tbl") blocks.push(readTable(c));
      }
      return blocks;
    });
  }

  /* ---------- drawing ---------- */
  function classify(ch) {
    var c = ch.charCodeAt(0);
    if ((c >= 0x0600 && c <= 0x06FF) || (c >= 0x0750 && c <= 0x077F) || (c >= 0xFB50 && c <= 0xFDFF) || (c >= 0xFE70 && c <= 0xFEFF)) return "rtl";
    if (/[A-Za-z0-9\u0660-\u0669\u06F0-\u06F9]/.test(ch)) return "ltr";
    return "neutral";
  }
  function segmentsOf(text) {
    var segs = [], cur = null;
    for (var i = 0; i < text.length; i++) {
      var ch = text.charAt(i), cls = classify(ch);
      if (ch === " ") {
        segs.push({ dir: "space", text: " " });
        cur = null;
        continue;
      }
      if (cls === "neutral") {
        if (!cur) { segs.push({ dir: "rtl", text: "" }); cur = segs[segs.length - 1]; }
        cur.text += ch;
        continue;
      }
      if (cur && cur.dir === cls) cur.text += ch;
      else { segs.push({ dir: cls, text: ch }); cur = segs[segs.length - 1]; }
    }
    /* merge same-direction neighbours, and swallow the space between two runs of
       the same direction, so "SpO2 92%" is drawn (and extracted) as one run */
    var merged = [];
    segs.forEach(function (s) {
      var last = merged[merged.length - 1];
      if (last && last.dir === s.dir) last.text += s.text;
      else merged.push({ dir: s.dir, text: s.text });
    });
    var out = [];
    for (var i = 0; i < merged.length; i++) {
      var cur = merged[i];
      if (cur.dir === "space") {
        var prev = out[out.length - 1], next = merged[i + 1];
        if (prev && next && prev.dir === next.dir) { prev.text += " "; continue; }
        if (!prev && next) { next.text = " " + next.text; continue; }
        if (prev && !next) { prev.text += " "; continue; }
      }
      out.push({ dir: cur.dir, text: cur.text });
    }
    return out.filter(function (s) { return s.text.length; });
  }

  function toPdf(file) {
    return Promise.all([ready(), readBytes(file)]).then(function (r) {
      var PDFLib = window.PDFLib;
      return parseDocx(r[1]).then(function (blocks) {
        if (!blocks.length) throw new Error("empty_file");
        return PDFLib.PDFDocument.create().then(function (doc) {
          doc.registerFontkit(window.fontkit);
          return doc.embedFont(fontBytes, { subset: true }).then(function (font) {
            var page = null, y = 0;
            function rgb(c) { return PDFLib.rgb(c[0], c[1], c[2]); }
            function width(t, s) { return font.widthOfTextAtSize(t, s); }
            function newPage() { page = doc.addPage([A4W, A4H]); y = A4H - MARGIN; }
            function need(h) { if (y - h < MARGIN) newPage(); }
            function wrap(text, size, maxW) {
              var words = text.split(" "), lines = [], line = "";
              for (var i = 0; i < words.length; i++) {
                var next = line ? line + " " + words[i] : words[i];
                if (width(next, size) <= maxW || !line) line = next;
                else { lines.push(line); line = words[i]; }
              }
              if (line) lines.push(line);
              return lines;
            }
            var SPACE = width(" ", 11) / 11;
            function drawLine(text, size, color, opts) {
              opts = opts || {};
              var segs = segmentsOf(text);
              if (!segs.length) return;
              var ws = segs.map(function (s) {
                return s.dir === "space" ? SPACE * size : width(s.text, size);
              });
              var total = ws.reduce(function (a, b) { return a + b; }, 0);
              var left = opts.center ? (A4W - total) / 2 : A4W - MARGIN - total;
              if (left < MARGIN) left = MARGIN;
              /* positions are fixed, but the runs are written in reading order so
                 the extractor sees an Arabic line as right to left */
              var xs = [], acc = left + total;
              for (var si = 0; si < segs.length; si++) { acc -= ws[si]; xs.push(acc); }
              /* inside a Latin run the words keep their own left-to-right order,
                 so the run's first word sits at the run's left edge */
              var gi = 0;
              while (gi < segs.length) {
                if (segs[gi].dir !== "ltr") { gi++; continue; }
                var gj = gi, gspan = 0;
                while (gj < segs.length && (segs[gj].dir === "ltr" ||
                       (segs[gj].dir === "space" && gj + 1 < segs.length && segs[gj + 1].dir === "ltr"))) {
                  gspan += ws[gj];
                  gj++;
                }
                var gx = xs[gj - 1];
                for (var gk = gi; gk < gj; gk++) { xs[gk] = gx; gx += ws[gk]; }
                gi = gj;
              }
              for (var i = 0; i < segs.length; i++) {
                var x = xs[i];
                if (segs[i].dir === "ltr") {
                  /* one glyph at a time so the run keeps its own order both on
                     the page and when the PDF text is extracted */
                  var cx = x;
                  for (var ci = 0; ci < segs[i].text.length; ci++) {
                    var ch = segs[i].text.charAt(ci);
                    if (ch !== " ") {
                      page.drawText(ch, { x: cx, y: y, size: size, font: font, color: rgb(color) });
                      if (opts.bold) page.drawText(ch, { x: cx + 0.3, y: y, size: size, font: font, color: rgb(color) });
                    }
                    cx += width(ch, size);
                  }
                } else if (segs[i].dir !== "space") {
                  page.drawText(segs[i].text, { x: x, y: y, size: size, font: font, color: rgb(color) });
                  if (opts.bold) page.drawText(segs[i].text, { x: x + 0.3, y: y, size: size, font: font, color: rgb(color) });
                }
              }
            }

            var PAGE_W = A4W - 2 * MARGIN;
            function drawTable(b) {
              var cols = 0, i, j;
              b.rows.forEach(function (r) { if (r.length > cols) cols = r.length; });
              if (!cols) return;
              var grid = (b.grid || []).slice(0, cols);
              while (grid.length < cols) grid.push(0);
              var sum = grid.reduce(function (a, c) { return a + c; }, 0);
              var ws = grid.map(function (c) { return sum > 0 ? Math.max(40, (c / sum) * PAGE_W) : PAGE_W / cols; });
              var k = PAGE_W / ws.reduce(function (a, c) { return a + c; }, 0);
              ws = ws.map(function (c) { return c * k; });

              var size = 9.5, pad = 4, lh = size * 1.45;
              b.rows.forEach(function (row) {
                var cells = row.map(function (txt, ci) {
                  var w = ws[ci] - pad * 2;
                  return wrap(txt || "", size, w > 20 ? w : 20);
                });
                var lines = 1;
                cells.forEach(function (c) { if (c.length > lines) lines = c.length; });
                var h = lines * lh + pad * 2;
                if (y - h < MARGIN) newPage();
                var top = y, xRight = A4W - MARGIN;
                for (i = 0; i < cols; i++) {
                  var xLeft = xRight - ws[i];
                  var cy = top - pad - size;
                  for (j = 0; j < cells[i].length; j++) {
                    var tw = width(cells[i][j], size);
                    page.drawText(cells[i][j], { x: xLeft + ws[i] - pad - tw, y: cy, size: size, font: font, color: rgb(INK) });
                    cy -= lh;
                  }
                  page.drawRectangle({
                    x: xLeft, y: top - h, width: ws[i], height: h,
                    borderColor: rgb([0.75, 0.75, 0.75]), borderWidth: 0.6
                  });
                  xRight = xLeft;
                }
                y = top - h;
              });
              y -= 10;
            }

            newPage();
            blocks.forEach(function (b) {
              if (b.type === "table") { drawTable(b); return; }
              var size = b.level === 1 ? 17 : b.level === 2 ? 14.5 : b.level === 3 ? 12.5 : (b.size || 11);
              var color = b.level ? ACCENT : INK;
              var text = b.list ? "•  " + b.text : b.text;
              wrap(text, size, A4W - 2 * MARGIN).forEach(function (ln) {
                need(size * 1.7);
                drawLine(ln, size, color, { bold: b.bold || !!b.level, center: b.align === "center" });
                y -= size * 1.55;
              });
              y -= size * 0.35;
            });

            return doc.save().then(function (bytes) {
              return [{ blob: new Blob([bytes], { type: "application/pdf" }), name: (file.name || "file").replace(/\.[^.]+$/, "") + ".pdf" }];
            });
          });
        });
      });
    });
  }

  window.DocxText = { toPdf: toPdf, ready: ready };
})();
