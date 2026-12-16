/* Office -> PDF in the browser. Word (.docx), Excel (.xlsx), PowerPoint (.pptx).
   Arabic text is laid out by the browser itself (canvas), so shaping and RTL are correct,
   and the result is embedded as page images inside a real PDF. No server round-trip. */
(function () {
  var A4W = 595.28, A4H = 841.89;
  var MARGIN = 56;
  var SCALE = 2;
  var FONT_URL = "./amiri-arabic.ttf";
  var FONT_NAME = "PdfArabic";
  var fontReady = null;

  function loadFont() {
    if (fontReady) return fontReady;
    fontReady = new Promise(function (resolve) {
      if (!window.FontFace || !document.fonts) return resolve();
      var ff = new FontFace(FONT_NAME, "url(" + FONT_URL + ")");
      ff.load().then(function (f) {
        document.fonts.add(f);
        return document.fonts.load('400 20px ' + FONT_NAME).then(function () { resolve(); });
      }).catch(function () { resolve(); });
    });
    return fontReady;
  }

  function loadScript(src) {
    return new Promise(function (resolve, reject) {
      var el = document.createElement("script");
      el.src = src;
      el.onload = function () { resolve(); };
      el.onerror = function () { reject(new Error("conv_failed")); };
      document.head.appendChild(el);
    });
  }

  function ensureLibs() {
    var jobs = [];
    if (!window.JSZip) jobs.push(loadScript("./jszip.min.js?v=1"));
    if (!window.PDFLib) jobs.push(loadScript("./pdf-lib.min.js?v=1"));
    return Promise.all(jobs);
  }

  function isRtlPara(str) {
    var s = String(str);
    for (var i = 0; i < s.length; i++) {
      var c = s.charCodeAt(i);
      if ((c >= 0x0600 && c <= 0x06FF) || (c >= 0x0750 && c <= 0x077F) || (c >= 0xFB50 && c <= 0xFDFF) || (c >= 0xFE70 && c <= 0xFEFF)) return true;
      if ((c >= 0x41 && c <= 0x5A) || (c >= 0x61 && c <= 0x7A)) return false;
    }
    return false;
  }

  function xmlDoc(str) { return new DOMParser().parseFromString(str, "application/xml"); }
  function byLocal(root, name) {
    var out = [], all = root.getElementsByTagName("*");
    for (var i = 0; i < all.length; i++) if (all[i].localName === name) out.push(all[i]);
    return out;
  }
  function child(el, name) {
    if (!el) return null;
    for (var c = el.firstElementChild; c; c = c.nextElementSibling) if (c.localName === name) return c;
    return null;
  }
  function attr(el, name) {
    if (!el) return null;
    return el.getAttribute("w:" + name) || el.getAttribute(name);
  }

  /* ---------- Word ---------- */
  function docxBlocks(zip) {
    return zip.file("word/document.xml").async("string").then(function (xml) {
      var doc = xmlDoc(xml);
      var body = byLocal(doc, "body")[0];
      var blocks = [];
      if (!body) return blocks;
      for (var c = body.firstElementChild; c; c = c.nextElementSibling) {
        if (c.localName === "p") blocks.push(readPara(c));
        else if (c.localName === "tbl") blocks.push(readTable(c));
      }
      return blocks;
    });
  }

  function readPara(p) {
    var pPr = child(p, "pPr");
    var style = "", center = false, isList = false;
    if (pPr) {
      var ps = child(pPr, "pStyle");
      if (ps) style = (attr(ps, "val") || "").toLowerCase();
      var jc = child(pPr, "jc");
      if (jc && (attr(jc, "val") === "center")) center = true;
      if (child(pPr, "numPr")) isList = true;
    }
    var text = "", bold = false;
    var all = p.getElementsByTagName("*");
    for (var i = 0; i < all.length; i++) {
      var n = all[i].localName;
      if (n === "t") text += all[i].textContent;
      else if (n === "tab") text += " ";
      else if (n === "br") text += "\n";
      else if (n === "b") bold = true;
    }
    text = text.replace(/[ \t]+/g, " ").trim();
    var level = 0;
    if (/^heading([1-6])$/.test(style)) level = parseInt(style.replace("heading", ""), 10);
    else if (style === "title") level = 1;
    if (isList && text) text = "•  " + text;
    return { type: "p", text: text, level: level, bold: bold, center: center };
  }

  function readTable(tbl) {
    var rows = [], trs = tbl.children;
    for (var i = 0; i < trs.length; i++) {
      if (trs[i].localName !== "tr") continue;
      var cells = [], tcs = trs[i].children;
      for (var j = 0; j < tcs.length; j++) {
        if (tcs[j].localName !== "tc") continue;
        var txt = "";
        var ts = byLocal(tcs[j], "t");
        for (var k = 0; k < ts.length; k++) txt += ts[k].textContent + " ";
        cells.push(txt.replace(/\s+/g, " ").trim());
      }
      if (cells.length) rows.push(cells);
    }
    return { type: "table", rows: rows };
  }

  /* ---------- Excel ---------- */
  function colIndex(ref) {
    var m = /^([A-Z]+)/.exec(ref || "");
    if (!m) return 0;
    var s = m[1], n = 0;
    for (var i = 0; i < s.length; i++) n = n * 26 + (s.charCodeAt(i) - 64);
    return n - 1;
  }

  function xlsxBlocks(zip) {
    var shared = [];
    var p1 = zip.file("xl/sharedStrings.xml")
      ? zip.file("xl/sharedStrings.xml").async("string").then(function (xml) {
          var doc = xmlDoc(xml);
          shared = byLocal(doc, "si").map(function (si) {
            var ts = byLocal(si, "t"), s = "";
            for (var i = 0; i < ts.length; i++) s += ts[i].textContent;
            return s;
          });
        })
      : Promise.resolve();
    return p1.then(function () {
      var sheets = [];
      zip.forEach(function (path) {
        var m = /^xl\/worksheets\/sheet(\d+)\.xml$/.exec(path);
        if (m) sheets.push({ n: parseInt(m[1], 10), path: path });
      });
      sheets.sort(function (a, b) { return a.n - b.n; });
      if (!sheets.length) return [];
      return zip.file(sheets[0].path).async("string").then(function (xml) {
        var doc = xmlDoc(xml);
        var rows = [];
        byLocal(doc, "row").forEach(function (row) {
          var cells = [];
          var cs = row.children;
          for (var i = 0; i < cs.length; i++) {
            var c = cs[i];
            if (c.localName !== "c") continue;
            var idx = colIndex(attr(c, "r"));
            var t = attr(c, "t");
            var vEl = child(c, "v"), isEl = child(c, "is");
            var val = "";
            if (t === "s" && vEl) val = shared[parseInt(vEl.textContent, 10)] || "";
            else if (t === "inlineStr" && isEl) val = isEl.textContent || "";
            else if (vEl) val = vEl.textContent || "";
            cells[idx] = String(val).trim();
          }
          for (var k = 0; k < cells.length; k++) if (cells[k] === undefined) cells[k] = "";
          if (cells.join("").trim()) rows.push(cells);
        });
        return rows.length ? [{ type: "table", rows: rows, sheet: true }] : [];
      });
    });
  }

  /* ---------- PowerPoint ---------- */
  function pptxBlocks(zip) {
    var slides = [];
    zip.forEach(function (path) {
      var m = /^ppt\/slides\/slide(\d+)\.xml$/.exec(path);
      if (m) slides.push({ n: parseInt(m[1], 10), path: path });
    });
    slides.sort(function (a, b) { return a.n - b.n; });
    var out = [];
    return slides.reduce(function (p, s) {
      return p.then(function () {
        return zip.file(s.path).async("string").then(function (xml) {
          var doc = xmlDoc(xml);
          var ts = byLocal(doc, "t").map(function (t) { return t.textContent.trim(); }).filter(Boolean);
          if (ts.length) out.push({ type: "slide", lines: ts });
        });
      });
    }, Promise.resolve()).then(function () { return out; });
  }

  /* ---------- page renderer ---------- */
  function Renderer() {
    this.pages = [];
    this.newPage();
  }
  Renderer.prototype.newPage = function () {
    var cv = document.createElement("canvas");
    cv.width = Math.round(A4W * SCALE);
    cv.height = Math.round(A4H * SCALE);
    var ctx = cv.getContext("2d");
    ctx.fillStyle = "#ffffff";
    ctx.fillRect(0, 0, cv.width, cv.height);
    ctx.textBaseline = "top";
    this.pages.push(cv);
    this.ctx = ctx;
    this.y = MARGIN * SCALE;
    return ctx;
  };
  Renderer.prototype.setFont = function (sizePt, bold) {
    var ctx = this.ctx;
    ctx.font = (bold ? "700 " : "400 ") + (sizePt * SCALE) + "px " + FONT_NAME + ', "Noto Naskh Arabic", Amiri, "Segoe UI", Tahoma, serif';
    return ctx;
  };
  Renderer.prototype.measure = function (str) { return this.ctx.measureText(str).width; };
  Renderer.prototype.wrap = function (str, maxW) {
    var out = [];
    var paras = String(str).split("\n");
    for (var pi = 0; pi < paras.length; pi++) {
      var words = paras[pi].split(/\s+/).filter(function (w) { return w.length; });
      if (!words.length) { out.push(""); continue; }
      var line = words[0];
      for (var i = 1; i < words.length; i++) {
        var test = line + " " + words[i];
        if (this.measure(test) > maxW) { out.push(line); line = words[i]; }
        else line = test;
      }
      out.push(line);
    }
    return out;
  };
  Renderer.prototype.text = function (str, opt) {
    opt = opt || {};
    var sizePt = opt.size || 11;
    var bold = !!opt.bold;
    var maxW = (A4W - 2 * MARGIN) * SCALE;
    var rtl = isRtlPara(str);
    var ctx = this.setFont(sizePt, bold);
    var lines = this.wrap(str, maxW);
    var lh = sizePt * SCALE * (opt.lineHeight || 1.75);
    var bottom = (A4H - MARGIN) * SCALE;
    for (var i = 0; i < lines.length; i++) {
      if (this.y + lh > bottom) { ctx = this.newPage(); this.setFont(sizePt, bold); }
      ctx = this.ctx;
      ctx.direction = rtl ? "rtl" : "ltr";
      ctx.textAlign = opt.center ? "center" : (rtl ? "right" : "left");
      var x = opt.center ? (A4W * SCALE) / 2 : (rtl ? (A4W - MARGIN) * SCALE : MARGIN * SCALE);
      ctx.fillStyle = "#111111";
      ctx.fillText(lines[i], x, this.y);
      this.y += lh;
    }
    this.y += (opt.gapAfter || 0) * SCALE;
  };
  Renderer.prototype.table = function (rows) {
    if (!rows.length) return;
    var cols = 0;
    rows.forEach(function (r) { cols = Math.max(cols, r.length); });
    cols = Math.min(cols, 8);
    var usable = (A4W - 2 * MARGIN) * SCALE;
    var colW = usable / cols;
    var sizePt = cols > 5 ? 8 : 9;
    var lh = sizePt * SCALE * 1.7;
    var bottom = (A4H - MARGIN) * SCALE;
    var rtlTable = rows.some(function (r) {
      return r.some(function (c) { return /[\u0600-\u06FF]/.test(c || ""); });
    });
    var left = MARGIN * SCALE, right = (A4W - MARGIN) * SCALE;
    for (var r = 0; r < rows.length; r++) {
      if (this.y + lh > bottom) { this.newPage(); }
      var ctx = this.setFont(sizePt, r === 0);
      ctx.fillStyle = r === 0 ? "#111111" : "#222222";
      var row = rows[r];
      for (var c = 0; c < cols; c++) {
        var txt = row[c] || "";
        var maxChars = Math.max(3, Math.floor(colW / (sizePt * SCALE * 0.5)));
        if (txt.length > maxChars) txt = txt.slice(0, maxChars - 1) + "\u2026";
        var rtlCell = /[\u0600-\u06FF]/.test(txt);
        ctx.direction = rtlCell ? "rtl" : "ltr";
        ctx.textAlign = rtlCell ? "right" : "left";
        var colLeft = rtlTable ? right - (c + 1) * colW : left + c * colW;
        var cx = rtlCell ? colLeft + colW - 6 : colLeft + 6;
        ctx.fillText(txt, cx, this.y);
      }
      ctx.strokeStyle = "#dddddd";
      ctx.beginPath();
      ctx.moveTo(left, this.y + lh - 3);
      ctx.lineTo(right, this.y + lh - 3);
      ctx.stroke();
      this.y += lh;
    }
    this.y += 8 * SCALE;
  };

  /* ---------- assemble ---------- */
  function canvasesToPdf(canvases) {
    var PDFLib = window.PDFLib;
    return PDFLib.PDFDocument.create().then(function (doc) {
      return canvases.reduce(function (p, cv) {
        return p.then(function () {
          return new Promise(function (resolve) {
            cv.toBlob(function (blob) {
              blob.arrayBuffer().then(function (ab) {
                doc.embedPng(new Uint8Array(ab)).then(function (img) {
                  var page = doc.addPage([A4W, A4H]);
                  page.drawImage(img, { x: 0, y: 0, width: A4W, height: A4H });
                  resolve();
                });
              });
            }, "image/png");
          });
        });
      }, Promise.resolve()).then(function () { return doc.save(); });
    });
  }

  function build(blocks) {
    var r = new Renderer();
    blocks.forEach(function (b) {
      if (b.type === "p") {
        if (!b.text) { r.y += 6 * SCALE; return; }
        var size = 11, gap = 6;
        if (b.level === 1) { size = 20; gap = 10; }
        else if (b.level === 2) { size = 15; gap = 8; }
        else if (b.level === 3) { size = 12.5; gap = 7; }
        r.text(b.text, { size: size, bold: b.bold || b.level > 0, center: b.center, gapAfter: gap });
      } else if (b.type === "table") {
        r.table(b.rows);
      } else if (b.type === "slide") {
        if (r.y > MARGIN * SCALE + 4) r.newPage();
        b.lines.forEach(function (line, i) {
          r.text(line, { size: i === 0 ? 20 : 12, bold: i === 0, gapAfter: i === 0 ? 12 : 6 });
        });
      }
    });
    return r.pages;
  }

  function toPdf(file) {
    return Promise.all([loadFont(), ensureLibs()]).then(function () {
      var r = [null, window.JSZip];
      var JSZip = r[1];
      return JSZip.loadAsync(file).then(function (zip) {
        var name = (file.name || "").toLowerCase();
        var job;
        if (/\.docx$/.test(name)) job = docxBlocks(zip);
        else if (/\.xlsx$/.test(name)) job = xlsxBlocks(zip);
        else if (/\.pptx$/.test(name)) job = pptxBlocks(zip);
        else return Promise.reject(new Error("unsupported_type"));
        return job.then(function (blocks) {
          if (!blocks.length) return Promise.reject(new Error("empty_file"));
          return canvasesToPdf(build(blocks));
        });
      });
    }).then(function (bytes) {
      return [{ blob: new Blob([bytes], { type: "application/pdf" }), name: (file.name || "file").replace(/\.[^.]+$/, "") + ".pdf" }];
    });
  }

  window.OfficePdf = { toPdf: toPdf };
})();
