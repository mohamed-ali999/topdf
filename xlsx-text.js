/* Excel (.xlsx) -> PDF in the browser with a real, selectable Arabic text layer.
   The first sheet is drawn as a grid of real cells: right-aligned Arabic, column
   widths from the file, numbers and Latin left in their own direction. */
(function () {
  var PW = 841.89, PH = 595.28, MARGIN = 36; /* A4 landscape */
  var INK = [0.078, 0.078, 0.086], LINE = [0.82, 0.82, 0.82];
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
  function xmlDoc(str) { return new DOMParser().parseFromString(str, "application/xml"); }

  function colIndex(ref) {
    var m = /^([A-Z]+)/.exec(ref || "");
    if (!m) return -1;
    var s = m[1], n = 0;
    for (var i = 0; i < s.length; i++) n = n * 26 + (s.charCodeAt(i) - 64);
    return n - 1;
  }

  function parseXlsx(bytes) {
    return window.JSZip.loadAsync(bytes).then(function (zip) {
      var shared = [];
      var sstF = zip.file("xl/sharedStrings.xml");
      var sstP = sstF ? sstF.async("string").then(function (xml) {
        var d = xmlDoc(xml), sis = d.getElementsByTagName("si");
        for (var i = 0; i < sis.length; i++) {
          var txt = "", ts = sis[i].getElementsByTagName("t");
          for (var j = 0; j < ts.length; j++) txt += ts[j].textContent;
          shared.push(txt);
        }
      }) : Promise.resolve();

      return sstP.then(function () {
        var wbF = zip.file("xl/workbook.xml");
        if (!wbF) throw new Error("bad_file");
        return wbF.async("string");
      }).then(function (wbXml) {
        var relsF = zip.file("xl/_rels/workbook.xml.rels");
        return (relsF ? relsF.async("string") : Promise.resolve("")).then(function (relsXml) {
          var rels = {};
          if (relsXml) {
            var rd = xmlDoc(relsXml), rs = rd.getElementsByTagName("Relationship");
            for (var i = 0; i < rs.length; i++) rels[rs[i].getAttribute("Id")] = rs[i].getAttribute("Target");
          }
          var wd = xmlDoc(wbXml), shs = wd.getElementsByTagName("sheet"), list = [];
          for (var s = 0; s < shs.length; s++) {
            var rid = shs[s].getAttribute("r:id") || shs[s].getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id") || shs[s].getAttribute("id");
            var target = rels[rid] || ("worksheets/sheet" + (s + 1) + ".xml");
            if (target.charAt(0) === "/") target = target.slice(1);
            else target = "xl/" + target.replace(/^\.\//, "");
            list.push({ name: shs[s].getAttribute("name") || ("Sheet" + (s + 1)), path: target });
          }
          return list;
        });
      }).then(function (list) {
        var sheets = [], chain = Promise.resolve();
        list.forEach(function (info) {
          chain = chain.then(function () {
            var f = zip.file(info.path);
            if (!f) return;
            return f.async("string").then(function (xml) {
              var d = xmlDoc(xml);
              var sv = d.getElementsByTagName("sheetView")[0];
              var rtl = !!(sv && sv.getAttribute("rightToLeft") === "1");
              var cols = [], colEls = d.getElementsByTagName("col");
              for (var c = 0; c < colEls.length; c++) {
                var mn = parseInt(colEls[c].getAttribute("min"), 10) || 1;
                var mx = parseInt(colEls[c].getAttribute("max"), 10) || mn;
                var w = parseFloat(colEls[c].getAttribute("width")) || 9;
                for (var q = mn; q <= mx && q <= 60; q++) cols[q - 1] = w;
              }
              var rows = [], trs = d.getElementsByTagName("row");
              for (var r = 0; r < trs.length; r++) {
                var cells = [], cs = trs[r].getElementsByTagName("c");
                for (var k = 0; k < cs.length; k++) {
                  var ref = cs[k].getAttribute("r"), t = cs[k].getAttribute("t");
                  var idx = colIndex(ref);
                  if (idx < 0 || idx > 40) continue;
                  var val = "";
                  if (t === "s") {
                    var vEl = cs[k].getElementsByTagName("v")[0];
                    val = shared[parseInt(vEl ? vEl.textContent : "", 10)] || "";
                  } else if (t === "inlineStr") {
                    var its = cs[k].getElementsByTagName("t");
                    for (var z = 0; z < its.length; z++) val += its[z].textContent;
                  } else {
                    var v2 = cs[k].getElementsByTagName("v")[0];
                    val = v2 ? v2.textContent : "";
                  }
                  cells[idx] = val;
                }
                rows.push(cells);
              }
              sheets.push({ name: info.name, rows: rows, cols: cols, rtl: rtl });
            });
          });
        });
        return chain.then(function () { return sheets; });
      });
    });
  }

  function classify(ch) {
    var c = ch.charCodeAt(0);
    if ((c >= 0x0600 && c <= 0x06FF) || (c >= 0x0750 && c <= 0x077F) || (c >= 0xFB50 && c <= 0xFDFF) || (c >= 0xFE70 && c <= 0xFEFF)) return "rtl";
    if (/[A-Za-z0-9]/.test(ch)) return "ltr";
    return "neutral";
  }
  function segmentsOf(text) {
    var segs = [], cur = null;
    for (var i = 0; i < text.length; i++) {
      var ch = text.charAt(i), cls = classify(ch);
      if (ch === " ") { segs.push({ dir: "space", text: " " }); cur = null; continue; }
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
    var out = [];
    for (var i = 0; i < merged.length; i++) {
      var c2 = merged[i];
      if (c2.dir === "space") {
        var prev = out[out.length - 1], next = merged[i + 1];
        if (prev && next && prev.dir === next.dir) { prev.text += " "; continue; }
        if (!prev && next) { next.text = " " + next.text; continue; }
        if (prev && !next) { prev.text += " "; continue; }
      }
      out.push({ dir: c2.dir, text: c2.text });
    }
    return out.filter(function (s) { return s.text.length; });
  }

  function toPdf(file) {
    return Promise.all([ready(), readBytes(file)]).then(function (r) {
      var PDFLib = window.PDFLib;
      return parseXlsx(r[1]).then(function (sheets) {
        if (!sheets.length) throw new Error("empty_file");
        return PDFLib.PDFDocument.create().then(function (doc) {
          doc.registerFontkit(window.fontkit);
          return doc.embedFont(fontBytes, { subset: true }).then(function (font) {
            var page = null, y = 0, size = 9, lh = size * 1.5, pad = 3;
            function rgb(c) { return PDFLib.rgb(c[0], c[1], c[2]); }
            function width(t, s) { return font.widthOfTextAtSize(t, s); }
            var SPACE = width(" ", 10) / 10;
            function newPage() { page = doc.addPage([PW, PH]); y = PH - MARGIN; }

            function drawCellText(text, xLeft, w, cy) {
              var segs = segmentsOf(text);
              if (!segs.length) return;
              var ws = segs.map(function (s) { return s.dir === "space" ? SPACE * size : width(s.text, size); });
              var total = ws.reduce(function (a, b) { return a + b; }, 0);
              var left = xLeft + w - pad - total;
              if (left < xLeft + pad) left = xLeft + pad;
              var xs = [], acc = left + total;
              for (var si = 0; si < segs.length; si++) { acc -= ws[si]; xs.push(acc); }
              var gi = 0;
              while (gi < segs.length) {
                if (segs[gi].dir !== "ltr") { gi++; continue; }
                var gj = gi;
                while (gj < segs.length && (segs[gj].dir === "ltr" ||
                       (segs[gj].dir === "space" && gj + 1 < segs.length && segs[gj + 1].dir === "ltr"))) gj++;
                var gx = xs[gj - 1];
                for (var gk = gi; gk < gj; gk++) { xs[gk] = gx; gx += ws[gk]; }
                gi = gj;
              }
              for (var i = 0; i < segs.length; i++) {
                if (segs[i].dir === "ltr") {
                  var cx = xs[i], t = segs[i].text;
                  for (var ci = 0; ci < t.length; ci++) {
                    var ch = t.charAt(ci);
                    if (ch !== " ") page.drawText(ch, { x: cx, y: cy, size: size, font: font, color: rgb(INK) });
                    cx += width(ch, size);
                  }
                } else if (segs[i].dir !== "space") {
                  page.drawText(segs[i].text, { x: xs[i], y: cy, size: size, font: font, color: rgb(INK) });
                }
              }
            }

            sheets.slice(0, 5).forEach(function (sheet) {
              var rows = sheet.rows || [], cols = 0;
              rows.forEach(function (r) { if (r.length > cols) cols = r.length; });
              if (!cols) return;
              var ws = [];
              for (var c = 0; c < cols; c++) {
                var cw = (sheet.cols && sheet.cols[c]) || 10;
                ws.push(Math.max(28, cw * 5.2));
              }
              var avail = PW - 2 * MARGIN;
              var sum = ws.reduce(function (a, b) { return a + b; }, 0);
              var k = sum > avail ? avail / sum : 1;
              ws = ws.map(function (w) { return w * k; });
              var rtl = sheet.rtl !== false;

              newPage();
              if (sheets.length > 1) {
                page.drawText(sheet.name, { x: PW - MARGIN - width(sheet.name, 11), y: y - 11, size: 11, font: font, color: rgb(INK) });
                y -= 22;
              }
              var x0 = rtl ? PW - MARGIN : MARGIN;
              rows.forEach(function (row) {
                var lines = 1;
                row.forEach(function (v, ci) {
                  if (!v) return;
                  var n = Math.ceil(width(v, size) / Math.max(20, ws[ci] - pad * 2));
                  if (n > lines) lines = n;
                });
                var h = lines * lh + pad * 2;
                if (y - h < MARGIN) { newPage(); x0 = rtl ? PW - MARGIN : MARGIN; }
                var top = y, edge = x0;
                for (var ci = 0; ci < cols; ci++) {
                  var xLeft = rtl ? edge - ws[ci] : edge;
                  var val = row[ci] || "";
                  if (val) drawCellText(val, xLeft, ws[ci], top - pad - size);
                  page.drawRectangle({ x: xLeft, y: top - h, width: ws[ci], height: h, borderColor: rgb(LINE), borderWidth: 0.5 });
                  edge = rtl ? xLeft : edge + ws[ci];
                }
                y = top - h;
              });
              y -= 12;
            });

            return doc.save().then(function (bytes) {
              return [{ blob: new Blob([bytes], { type: "application/pdf" }), name: (file.name || "file").replace(/\.[^.]+$/, "") + ".pdf" }];
            });
          });
        });
      });
    });
  }

  window.XlsxText = { toPdf: toPdf, ready: ready };
})();
