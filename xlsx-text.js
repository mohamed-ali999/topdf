/* Excel (.xlsx) -> PDF in the browser with a real, selectable Arabic text layer.
   Sheets are drawn as real cells: dates and numbers follow the file's own number
   formats, merged cells keep their span, Arabic stays right-aligned and Latin
   runs keep their own order. */
(function () {
  var PW = 841.89, PH = 595.28, MARGIN = 36; /* A4 landscape */
  var INK = [0.078, 0.078, 0.086], LINE = [0.82, 0.82, 0.82];
  var readyP = null, fontBytes = null;
  var MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
  var DAYS = ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"];
  var DATE_BUILTIN = { 14: "mm-dd-yy", 15: "d-mmm-yy", 16: "d-mmm", 17: "mmm-yy", 18: "h:mm AM/PM",
    19: "h:mm:ss AM/PM", 20: "h:mm", 21: "h:mm:ss", 22: "m/d/yy h:mm", 45: "mm:ss", 46: "h:mm:ss", 47: "mm:ss.0" };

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

  /* ---------- number and date formatting ---------- */

  function pad(n, w) { var s = String(n); while (s.length < w) s = "0" + s; return s; }

  function fmtGeneral(v) {
    if (!isFinite(v)) return String(v);
    if (Math.floor(v) === v && Math.abs(v) < 1e15) return String(v);
    var s = String(Math.round(v * 1e10) / 1e10);
    return s;
  }

  function fmtNumber(v, code) {
    if (!code || /^general$/i.test(String(code).trim())) return fmtGeneral(v);
    var secs = String(code).split(";");
    var neg = v < 0;
    var sec = neg && secs[1] ? secs[1] : secs[0];
    var plain = sec.replace(/\[[^\]]*\]/g, "");
    var pct = plain.indexOf("%") >= 0;
    var m = /[#0][#0,]*(?:\.[#0]+)?/.exec(plain);
    if (!m) return fmtGeneral(v);
    var pat = m[0];
    var dec = (pat.split(".")[1] || "").length;
    var comma = pat.indexOf(",") >= 0;
    var abs = Math.abs(pct ? v * 100 : v);
    var num = abs.toFixed(dec);
    if (comma) {
      var p = num.split(".");
      p[0] = p[0].replace(/\B(?=(\d{3})+(?!\d))/g, ",");
      num = p.join(".");
    }
    var before = plain.slice(0, m.index).replace(/["\\]/g, "");
    var after = plain.slice(m.index + pat.length).replace(/["\\]/g, "");
    var out = before + num + after;
    if (neg && !secs[1]) out = "-" + out;
    return out;
  }

  function fmtDate(serial, code) {
    var ms = Math.round((serial - 25569) * 86400000);
    var dt = new Date(ms);
    if (isNaN(dt.getTime())) return fmtGeneral(serial);
    var d = dt.getUTCDate(), mo = dt.getUTCMonth() + 1, y = dt.getUTCFullYear();
    var h = dt.getUTCHours(), mi = dt.getUTCMinutes(), s = dt.getUTCSeconds();
    var toks = [], c = String(code), i = 0;
    while (i < c.length) {
      if (c[i] === '"') {
        var j = c.indexOf('"', i + 1);
        if (j < 0) j = c.length;
        toks.push({ t: "lit", v: c.slice(i + 1, j) });
        i = j + 1;
        continue;
      }
      if (c[i] === "[") {
        var k = c.indexOf("]", i);
        if (k < 0) k = c.length;
        var inside = c.slice(i + 1, k);
        if (/^h+$/i.test(inside)) toks.push({ t: "elapsed", v: inside });
        i = k + 1;
        continue;
      }
      var mm = /^(AM\/PM|A\/P|yyyy|yy|mmmmm|mmmm|mmm|mm|m|dddd|ddd|dd|d|hh|h|ss|s)/i.exec(c.slice(i));
      if (mm) { toks.push({ t: mm[1].toLowerCase(), v: mm[1] }); i += mm[1].length; continue; }
      toks.push({ t: "lit", v: c[i] });
      i++;
    }
    var ampm = toks.some(function (tk) { return tk.t === "am/pm" || tk.t === "a/p"; });
    var out = "";
    for (var ti = 0; ti < toks.length; ti++) {
      var tk = toks[ti], low = tk.t;
      if (low === "lit") { out += tk.v; continue; }
      if (low === "am/pm" || low === "a/p") {
        var isPm = h >= 12;
        var label = low === "a/p" ? (isPm ? "P" : "A") : (isPm ? "PM" : "AM");
        out += label;
        continue;
      }
      if (low === "elapsed") { out += pad(Math.floor(serial * 24), tk.v.length); continue; }
      if (low[0] === "y") out += low.length <= 2 ? pad(y % 100, 2) : pad(y, 4);
      else if (low[0] === "d") {
        if (low.length === 4) out += DAYS[dt.getUTCDay()];
        else if (low.length === 3) out += DAYS[dt.getUTCDay()];
        else out += pad(d, low.length === 2 ? 2 : 1);
      } else if (low[0] === "h") {
        var hv = ampm ? (h % 12 === 0 ? 12 : h % 12) : h;
        out += pad(hv, low.length === 2 ? 2 : 1);
      } else if (low[0] === "s") {
        out += pad(s, low.length === 2 ? 2 : 1);
      } else if (low[0] === "m") {
        var prev = null, next = null;
        for (var pj = ti - 1; pj >= 0; pj--) { if (toks[pj].t !== "lit") { prev = toks[pj].t; break; } }
        for (var nj = ti + 1; nj < toks.length; nj++) { if (toks[nj].t !== "lit") { next = toks[nj].t; break; } }
        var isMinute = prev === "h" || prev === "hh" || next === "s" || next === "ss" || prev === "elapsed";
        if (isMinute) out += pad(mi, low.length >= 2 ? 2 : 1);
        else if (low.length >= 4) out += MONTHS[mo - 1];
        else if (low.length === 3) out += MONTHS[mo - 1];
        else out += pad(mo, low.length === 2 ? 2 : 1);
      }
    }
    return out;
  }

  function fmtInfo(numFmtId, code) {
    if (code === undefined || code === null || code === "") {
      if (DATE_BUILTIN[numFmtId]) return { kind: "date", code: DATE_BUILTIN[numFmtId] };
      if (numFmtId === 9) return { kind: "num", code: "0%" };
      if (numFmtId === 10) return { kind: "num", code: "0.00%" };
      if (numFmtId === 2) return { kind: "num", code: "0.00" };
      if (numFmtId === 3) return { kind: "num", code: "#,##0" };
      if (numFmtId === 4) return { kind: "num", code: "#,##0.00" };
      return { kind: "num", code: "" };
    }
    var plain = String(code).replace(/\[[^\]]*\]/g, "").replace(/"[^"]*"/g, "");
    var hasDateChar = /[ydhs]/i.test(plain);
    var looksTime = /\bm{1,2}\s*:\s*m{1,2}\b/i.test(plain) || /h{1,2}\s*:/i.test(plain);
    if (!/%/.test(plain) && (hasDateChar || looksTime)) return { kind: "date", code: code };
    return { kind: "num", code: code };
  }

  /* ---------- parsing ---------- */

  function parseStyles(zip) {
    var f = zip.file("xl/styles.xml");
    if (!f) return Promise.resolve({ fmts: {}, xfs: [] });
    return f.async("string").then(function (xml) {
      var d = xmlDoc(xml), fmts = {}, xfs = [];
      var nf = d.getElementsByTagName("numFmt");
      for (var i = 0; i < nf.length; i++) fmts[nf[i].getAttribute("numFmtId")] = nf[i].getAttribute("formatCode");
      var cx = d.getElementsByTagName("cellXfs")[0];
      if (cx) {
        var xf = cx.getElementsByTagName("xf");
        for (var j = 0; j < xf.length; j++) xfs.push(parseInt(xf[j].getAttribute("numFmtId") || "0", 10));
      }
      return { fmts: fmts, xfs: xfs };
    });
  }

  function parseXlsx(bytes) {
    return window.JSZip.loadAsync(bytes).then(function (zip) {
      var shared = [];
      return parseStyles(zip).then(function (styles) {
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
              var rid = shs[s].getAttribute("r:id") ||
                shs[s].getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id") ||
                shs[s].getAttribute("id");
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
                    var sIdx = parseInt(cs[k].getAttribute("s") || "-1", 10);
                    var numFmtId = sIdx >= 0 && styles.xfs[sIdx] !== undefined ? styles.xfs[sIdx] : 0;
                    var info = fmtInfo(numFmtId, styles.fmts[numFmtId]);
                    var raw = "", val = "";
                    if (t === "s") {
                      var vEl = cs[k].getElementsByTagName("v")[0];
                      raw = shared[parseInt(vEl ? vEl.textContent : "", 10)] || "";
                      val = raw;
                    } else if (t === "inlineStr") {
                      var its = cs[k].getElementsByTagName("t");
                      for (var z = 0; z < its.length; z++) raw += its[z].textContent;
                      val = raw;
                    } else if (t === "b") {
                      var bEl = cs[k].getElementsByTagName("v")[0];
                      raw = bEl && bEl.textContent === "1" ? "TRUE" : "FALSE";
                      val = raw;
                    } else if (t === "str") {
                      var sEl = cs[k].getElementsByTagName("v")[0];
                      raw = sEl ? sEl.textContent : "";
                      val = raw;
                    } else {
                      var v2 = cs[k].getElementsByTagName("v")[0];
                      raw = v2 ? v2.textContent : "";
                      if (raw !== "" && isFinite(parseFloat(raw))) {
                        var nv = parseFloat(raw);
                        val = info.kind === "date" ? fmtDate(nv, info.code) : fmtNumber(nv, info.code);
                      } else {
                        val = raw;
                      }
                    }
                    cells[idx] = { text: val };
                  }
                  rows.push(cells);
                }
                /* merged ranges: the top-left cell takes the span, the rest are dropped */
                var merges = [], mc = d.getElementsByTagName("mergeCell");
                for (var mi2 = 0; mi2 < mc.length; mi2++) {
                  var parts = (mc[mi2].getAttribute("ref") || "").split(":");
                  if (parts.length !== 2) continue;
                  var r1 = parseInt((parts[0].match(/\d+/) || [0])[0], 10) - 1;
                  var c1 = colIndex(parts[0]);
                  var r2 = parseInt((parts[1].match(/\d+/) || [0])[0], 10) - 1;
                  var c2 = colIndex(parts[1]);
                  if (r1 < 0 || c1 < 0 || r2 < r1 || c2 < c1) continue;
                  merges.push({ r1: r1, c1: c1, r2: r2, c2: c2 });
                  if (rows[r1] && rows[r1][c1]) { rows[r1][c1].cs = c2 - c1 + 1; rows[r1][c1].rs = r2 - r1 + 1; }
                  for (var rr = r1; rr <= r2; rr++) {
                    for (var cc = c1; cc <= c2; cc++) {
                      if (rr === r1 && cc === c1) continue;
                      if (rows[rr] && rows[rr][cc]) rows[rr][cc].covered = true;
                    }
                  }
                }
                sheets.push({ name: info.name, rows: rows, cols: cols, rtl: rtl, merges: merges });
              });
            });
          });
          return chain.then(function () { return sheets; });
        });
      });
    });
  }

  /* ---------- bidi segmentation ---------- */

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
    for (var j = 0; j < merged.length; j++) {
      var c2 = merged[j];
      if (c2.dir === "space") {
        var prev = out[out.length - 1], next = merged[j + 1];
        if (prev && next && prev.dir === next.dir) { prev.text += " "; continue; }
        if (!prev && next) { next.text = " " + next.text; continue; }
        if (prev && !next) { prev.text += " "; continue; }
      }
      out.push({ dir: c2.dir, text: c2.text });
    }
    return out.filter(function (s) { return s.text.length; });
  }

  /* ---------- rendering ---------- */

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

            function wrapText(text, maxW) {
              var words = String(text).split(" "), lines = [], cur = "";
              for (var i = 0; i < words.length; i++) {
                var t = cur ? cur + " " + words[i] : words[i];
                if (!cur || width(t, size) * 1.04 <= maxW) cur = t;
                else { lines.push(cur); cur = words[i]; }
              }
              if (cur) lines.push(cur);
              return lines.length ? lines : [""];
            }

            function drawCellText(text, xLeft, w, top, spanH, center, vcenter) {
              var lines = wrapText(text, Math.max(12, w - pad * 2));
              var blockH = lines.length * lh;
              var contentTop = vcenter ? top - (spanH - blockH) / 2 : top - pad;
              for (var li = 0; li < lines.length; li++) {
                var cy = contentTop - size - li * lh;
                if (cy < top - spanH) break;
                drawLine(lines[li], xLeft, w, cy, center);
              }
            }

            function drawLine(text, xLeft, w, cy, center) {
              var segs = segmentsOf(text);
              if (!segs.length) return;
              var sz = size, avail = Math.max(10, w - pad * 2);
              var ws = segs.map(function (s) { return s.dir === "space" ? SPACE * sz : width(s.text, sz); });
              var total = ws.reduce(function (a, b) { return a + b; }, 0);
              if (total > avail) {
                sz = size * avail / total;
                ws = segs.map(function (s) { return s.dir === "space" ? SPACE * sz : width(s.text, sz); });
                total = ws.reduce(function (a, b) { return a + b; }, 0);
              }
              var left = center ? xLeft + (w - total) / 2 : xLeft + w - pad - total;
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
                    if (ch !== " ") page.drawText(ch, { x: cx, y: cy, size: sz, font: font, color: rgb(INK) });
                    cx += width(ch, sz);
                  }
                } else if (segs[i].dir !== "space") {
                  page.drawText(segs[i].text, { x: xs[i], y: cy, size: sz, font: font, color: rgb(INK) });
                }
              }
            }

            sheets.slice(0, 5).forEach(function (sheet) {
              var rows = sheet.rows || [], cols = 0;
              rows.forEach(function (row) { if (row.length > cols) cols = row.length; });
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

              function spanWidth(row, ci) {
                var cell = row && row[ci];
                var n = cell && cell.cs ? cell.cs : 1;
                var w = 0;
                for (var q = 0; q < n && ci + q < cols; q++) w += ws[ci + q];
                return w;
              }

              /* row heights first, so merged cells can span them */
              var heights = rows.map(function (row) {
                var lines = 1;
                for (var ci = 0; ci < cols; ci++) {
                  var cell = row[ci];
                  if (!cell || cell.covered || !cell.text) continue;
                  var w = spanWidth(row, ci);
                  var n = Math.ceil(width(cell.text, size) / Math.max(20, w - pad * 2));
                  if (n > lines) lines = n;
                }
                return lines * lh + pad * 2;
              });

              newPage();
              if (sheets.length > 1) {
                page.drawText(sheet.name, { x: PW - MARGIN - width(sheet.name, 11), y: y - 11, size: 11, font: font, color: rgb(INK) });
                y -= 22;
              }
              var x0 = rtl ? PW - MARGIN : MARGIN;

              function drawRow(ri) {
                var row = rows[ri] || [], h = heights[ri], top = y;
                var edge = x0;
                for (var ci = 0; ci < cols; ci++) {
                  var cell = row[ci];
                  var w = ws[ci];
                  var xLeft = rtl ? edge - w : edge;
                  if (cell && cell.covered) { edge = rtl ? xLeft : edge + w; continue; }
                  if (cell && cell.cs) { w = spanWidth(row, ci); xLeft = rtl ? edge - w : edge; }
                  var spanH = h;
                  if (cell && cell.rs && cell.rs > 1) {
                    spanH = 0;
                    for (var q = ri; q < ri + cell.rs && q < rows.length; q++) spanH += heights[q];
                  }
                  if (cell && cell.text) {
                    var vc = !!(cell.cs && cell.rs) || !!(cell.rs && cell.rs > 1);
                    drawCellText(cell.text, xLeft, w, top, spanH, !!(cell.cs || cell.rs), vc);
                  }
                  page.drawRectangle({ x: xLeft, y: top - spanH, width: w, height: spanH, borderColor: rgb(LINE), borderWidth: 0.5 });
                  edge = rtl ? xLeft : xLeft + w;
                  if (cell && cell.cs) ci += cell.cs - 1;
                }
                y = top - h;
              }

              var headerRow = 0;
              for (var ri = 0; ri < rows.length; ri++) {
                var h = heights[ri];
                if (y - h < MARGIN) {
                  newPage();
                  if (ri > 0) drawRow(headerRow);
                }
                drawRow(ri);
              }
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
