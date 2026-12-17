/* Word (.docx) -> PDF in the browser with a real, selectable Arabic text layer.
   JSZip reads the document, fontkit + pdf-lib shape and draw it, so the text
   stays copyable (lam-alef joined, 120/80 and SpO2 in their own direction).
   Images, the document's own margins and a footer with page numbers are kept. */
(function () {
  var A4W = 595.28, A4H = 841.89, DEFAULT_MARGIN = 56;
  var INK = [0.078, 0.078, 0.086], ACCENT = [0.760, 0.094, 0.106];
  var readyP = null, sansBytes = null, naskhBytes = null, fkSans = null, fkNaskh = null;
  var SERIF_ARABIC = /naskh|amiri|traditional|simplified|times|serif|andalus|sakkal|diwani/i;

  function loadScript(src) {
    return new Promise(function (resolve, reject) {
      var el = document.createElement("script");
      el.src = src;
      el.onload = function () { resolve(); };
      el.onerror = function () { reject(new Error("lib_failed")); };
      document.head.appendChild(el);
    });
  }
  function fetchFont(url) {
    return fetch(url).then(function (r) {
      if (!r.ok) throw new Error("font_failed");
      return r.arrayBuffer();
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
        return Promise.all([
          fetchFont("./arabic-sans.ttf?v=1"),
          fetchFont("./arabic-naskh.ttf?v=1").catch(function () { return null; })
        ]);
      })
      .then(function (b) {
        sansBytes = b[0];
        naskhBytes = b[1] || b[0];
        try {
          fkSans = window.fontkit.create(new Uint8Array(sansBytes));
          fkNaskh = window.fontkit.create(new Uint8Array(naskhBytes));
        } catch (e) { fkSans = fkNaskh = null; }
        return b[0];
      });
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
  function runFontName(rPr) {
    var rf = child(rPr, "rFonts");
    if (!rf) return "";
    return (rf.getAttribute("w:cs") || rf.getAttribute("cs") || rf.getAttribute("w:ascii") ||
      rf.getAttribute("ascii") || rf.getAttribute("w:hAnsi") || rf.getAttribute("hAnsi") || "");
  }
  function emuToPt(v) { return v ? v / 12700 : 0; }
  function descendants(el, localName) {
    var out = [], all = el.getElementsByTagName("*");
    for (var i = 0; i < all.length; i++) if (all[i].localName === localName) out.push(all[i]);
    return out;
  }

  function runItems(p) {
    var items = [], all = p.getElementsByTagName("*");
    for (var i = 0; i < all.length; i++) {
      var n = all[i];
      if (n.localName === "t") {
        var r = n.parentNode && n.parentNode.localName === "r" ? n.parentNode : null;
        var rPr = r ? child(r, "rPr") : null;
        var szEl = rPr ? child(rPr, "sz") : null;
        var sz = szEl ? parseInt(attr(szEl, "val"), 10) : 0;
        items.push({
          type: "text", text: n.textContent, bold: !!(rPr && child(rPr, "b")),
          size: sz ? sz / 2 : 0, font: runFontName(rPr)
        });
      } else if (n.localName === "tab") items.push({ type: "text", text: " ", bold: false, size: 0, font: "" });
      else if (n.localName === "br") items.push({ type: "text", text: " ", bold: false, size: 0, font: "" });
      else if (n.localName === "drawing" || n.localName === "pict") {
        var blips = descendants(n, "blip");
        var exts = descendants(n, "extent");
        for (var b = 0; b < blips.length; b++) {
          var rid = blips[b].getAttribute("r:embed") || blips[b].getAttribute("embed") ||
            blips[b].getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "embed");
          if (!rid) continue;
          var ext = exts[b] || exts[0];
          var w = ext ? emuToPt(parseFloat(ext.getAttribute("cx"))) : 0;
          var h = ext ? emuToPt(parseFloat(ext.getAttribute("cy"))) : 0;
          items.push({ type: "img", rid: rid, w: w, h: h });
        }
      }
    }
    return items;
  }

  function readPara(p) {
    var pPr = child(p, "pPr"), align = "right", level = 0, isList = false;
    if (pPr) {
      var jc = child(pPr, "jc");
      if (jc && attr(jc, "val") === "center") align = "center";
      if (jc && (attr(jc, "val") === "left" || attr(jc, "val") === "start")) align = "left";
      if (child(pPr, "numPr")) isList = true;
      var ps = child(pPr, "pStyle");
      if (ps) {
        var st = (attr(ps, "val") || "").toLowerCase();
        if (/^heading([1-6])$/.test(st)) level = parseInt(st.replace("heading", ""), 10);
        else if (st === "title") level = 1;
      }
    }
    var items = runItems(p);
    var text = "", bold = false, size = 0, font = "";
    items.forEach(function (it) {
      if (it.type !== "text") return;
      text += it.text;
      if (it.bold) bold = true;
      if (it.size && !size) size = it.size;
      if (it.font && !font) font = it.font;
    });
    text = text.replace(/[ \t]+/g, " ").trim();
    var hasImg = items.some(function (it) { return it.type === "img"; });
    if (!text && !hasImg) return null;
    var content = [];
    items.forEach(function (it) {
      if (it.type === "text") {
        if (!it.text) return;
        var last = content[content.length - 1];
        if (last && last.type === "text") last.text += it.text;
        else content.push({ type: "text", text: it.text });
      } else content.push(it);
    });
    content.forEach(function (c) { if (c.type === "text") c.text = c.text.replace(/[ \t]+/g, " "); });
    return { type: "p", text: text, content: content, bold: bold, align: align, level: level, list: isList, size: size, font: font };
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
        var txt = "", imgs = [];
        var ps = descendants(tcs[j], "p");
        for (var pi = 0; pi < ps.length; pi++) {
          runItems(ps[pi]).forEach(function (it) {
            if (it.type === "text") txt += it.text + " ";
            else imgs.push(it);
          });
        }
        cells.push({ text: txt.replace(/\s+/g, " ").trim(), imgs: imgs });
      }
      if (cells.length) rows.push(cells);
    }
    return { type: "table", rows: rows, grid: grid };
  }

  function readSect(body) {
    var sect = child(body, "sectPr");
    var out = { w: A4W, h: A4H, m: { t: DEFAULT_MARGIN, r: DEFAULT_MARGIN, b: DEFAULT_MARGIN, l: DEFAULT_MARGIN }, footerRid: "" };
    if (!sect) return out;
    var sz = child(sect, "pgSz");
    if (sz) {
      var w = parseFloat(attr(sz, "w")) / 20, h = parseFloat(attr(sz, "h")) / 20;
      if (w > 100 && h > 100) { out.w = w; out.h = h; }
    }
    var mar = child(sect, "pgMar");
    if (mar) {
      var map = { top: "t", right: "r", bottom: "b", left: "l" };
      Object.keys(map).forEach(function (k) {
        var v = parseFloat(attr(mar, k));
        if (!isNaN(v) && Math.abs(v) < 5000) out.m[map[k]] = v / 20;
      });
    }
    var fr = sect.getElementsByTagName("footerReference");
    if (fr.length) out.footerRid = fr[0].getAttribute("r:id") || fr[0].getAttribute("id") || "";
    return out;
  }

  function parseDocx(bytes) {
    var zipRef = null;
    return window.JSZip.loadAsync(bytes).then(function (zip) {
      zipRef = zip;
      var f = zip.file("word/document.xml");
      if (!f) throw new Error("bad_file");
      return f.async("string");
    }).then(function (xml) {
      var doc = xmlDoc(xml);
      var body = doc.getElementsByTagName("w:body")[0] || doc.getElementsByTagName("body")[0];
      var blocks = [];
      var sect = readSect(body);
      if (!body) return { blocks: blocks, sect: sect };
      for (var c = body.firstElementChild; c; c = c.nextElementSibling) {
        if (c.localName === "p") { var b = readPara(c); if (b) blocks.push(b); }
        else if (c.localName === "tbl") blocks.push(readTable(c));
      }
      return { blocks: blocks, sect: sect };
    }).then(function (res) {
      var relsF = zipRef.file("word/_rels/document.xml.rels");
      var relsP = relsF ? relsF.async("string") : Promise.resolve("");
      return relsP.then(function (relsXml) {
        var rels = {};
        if (relsXml) {
          var rd = xmlDoc(relsXml), rs = rd.getElementsByTagName("Relationship");
          for (var i = 0; i < rs.length; i++) rels[rs[i].getAttribute("Id")] = rs[i].getAttribute("Target");
        }
        var wanted = {};
        res.blocks.forEach(function (b) {
          if (b.type === "p") b.content.forEach(function (c) { if (c.type === "img") wanted[c.rid] = 1; });
          else if (b.type === "table") b.rows.forEach(function (r) {
            r.forEach(function (c) { (c.imgs || []).forEach(function (im) { wanted[im.rid] = 1; }); });
          });
        });
        var media = {}, chain = Promise.resolve();
        Object.keys(wanted).forEach(function (rid) {
          chain = chain.then(function () {
            var target = rels[rid];
            if (!target) return;
            var path = target.charAt(0) === "/" ? target.slice(1) : "word/" + target.replace(/^\.\//, "");
            var f = zipRef.file(path);
            if (!f) return;
            var ext = (path.split(".").pop() || "").toLowerCase();
            if (ext !== "png" && ext !== "jpg" && ext !== "jpeg") return;
            return f.async("uint8array").then(function (u8) {
              media[rid] = { bytes: u8, kind: ext === "png" ? "png" : "jpg" };
            });
          });
        });
        return chain.then(function () { return { blocks: res.blocks, sect: res.sect, rels: rels, media: media, zip: zipRef }; });
      });
    }).then(function (res) {
      if (!res.sect.footerRid || !res.rels[res.sect.footerRid]) return res;
      var target = res.rels[res.sect.footerRid];
      var path = target.charAt(0) === "/" ? target.slice(1) : "word/" + target.replace(/^\.\//, "");
      var f = res.zip.file(path);
      if (!f) return res;
      return f.async("string").then(function (xml) {
        var d = xmlDoc(xml), out = "";
        var nodes = d.getElementsByTagName("*");
        for (var i = 0; i < nodes.length; i++) {
          var n = nodes[i];
          if (n.localName === "t") out += n.textContent;
          else if (n.localName === "instrText") {
            var code = n.textContent.toUpperCase();
            if (code.indexOf("NUMPAGES") >= 0) out += "{PAGES}";
            else if (code.indexOf("PAGE") >= 0) out += "{PAGE}";
          }
        }
        res.footer = out.replace(/\s+/g, " ").trim();
        return res;
      });
    });
  }

  /* ---------- drawing ---------- */
  function classify(ch) {
    var c = ch.charCodeAt(0);
    /* digits first: Arabic-Indic digits live inside the Arabic block but they
       still run left to right, otherwise ١٩ comes out ٩١ */
    if ((c >= 0x0660 && c <= 0x0669) || (c >= 0x06F0 && c <= 0x06F9)) return "ltr";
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

  function hasGlyph(fk, ch) {
    if (!fk || !fk.hasGlyphForCodePoint) return true;
    try { return !!fk.hasGlyphForCodePoint(ch.codePointAt(0)); } catch (e) { return true; }
  }
  /* a serif Arabic run keeps its shaping, but punctuation it cannot draw (a
     hyphen, a dot) falls back to the sans face instead of a missing glyph */
  function drawUnits(segs, serif) {
    var out = [];
    segs.forEach(function (s) {
      if (s.dir !== "rtl" || !serif) { out.push({ dir: s.dir, text: s.text, serif: false }); return; }
      var cur = "", covered = null;
      for (var i = 0; i < s.text.length; i++) {
        var ch = s.text.charAt(i), ok = hasGlyph(fkNaskh, ch);
        if (covered === null || ok === covered) { cur += ch; covered = ok; }
        else { out.push({ dir: "rtl", text: cur, serif: covered }); cur = ch; covered = ok; }
      }
      if (cur) out.push({ dir: "rtl", text: cur, serif: covered });
    });
    return out;
  }

  function toPdf(file) {
    return Promise.all([ready(), readBytes(file)]).then(function (r) {
      var PDFLib = window.PDFLib;
      return parseDocx(r[1]).then(function (parsed) {
        var blocks = parsed.blocks;
        if (!blocks.length) throw new Error("empty_file");
        return PDFLib.PDFDocument.create().then(function (doc) {
          doc.registerFontkit(window.fontkit);
          return Promise.all([
            doc.embedFont(sansBytes, { subset: true }),
            doc.embedFont(naskhBytes, { subset: true })
          ]).then(function (fonts) {
            var fontSans = fonts[0], fontNaskh = fonts[1];
            var sect = parsed.sect;
            var PAGE_W_DOC = sect.w, PAGE_H_DOC = sect.h;
            var ML = sect.m.l, MR = sect.m.r, MT = sect.m.t, MB = sect.m.b;
            var contentW = PAGE_W_DOC - ML - MR;
            var page = null, y = 0, pages = [], images = {};

            function rgb(c) { return PDFLib.rgb(c[0], c[1], c[2]); }
            function fFor(seg, serif) { return seg.dir === "rtl" && serif ? fontNaskh : fontSans; }
            function width(t, s, font) { return (font || fontSans).widthOfTextAtSize(t, s); }
            function newPage() { page = doc.addPage([PAGE_W_DOC, PAGE_H_DOC]); pages.push(page); y = PAGE_H_DOC - MT; }
            function need(h) { if (y - h < MB) newPage(); }

            function wrap(text, size, maxW, serif) {
              var words = text.split(" "), lines = [], line = "";
              for (var i = 0; i < words.length; i++) {
                var next = line ? line + " " + words[i] : words[i];
                if (width(next, size, serif ? fontNaskh : fontSans) <= maxW || !line) line = next;
                else { lines.push(line); line = words[i]; }
              }
              if (line) lines.push(line);
              return lines;
            }

            function drawLine(text, size, color, opts) {
              opts = opts || {};
              var pg = opts.page || page, baseY = opts.y === undefined ? y : opts.y;
              var leftLimit = opts.left !== undefined ? opts.left : ML;
              var rightLimit = opts.right !== undefined ? opts.right : PAGE_W_DOC - MR;
              var segs = drawUnits(segmentsOf(text), opts.serif);
              if (!segs.length) return;
              var ws = segs.map(function (s) {
                return s.dir === "space" ? width(" ", size, fontSans) : width(s.text, size, fFor(s, s.serif));
              });
              var total = ws.reduce(function (a, b) { return a + b; }, 0);
              var avail = rightLimit - leftLimit, sz = size;
              if (total > avail && avail > 0) {
                sz = size * avail / total;
                ws = segs.map(function (s) {
                  return s.dir === "space" ? width(" ", sz, fontSans) : width(s.text, sz, fFor(s, s.serif));
                });
                total = ws.reduce(function (a, b) { return a + b; }, 0);
              }
              var left = opts.center ? leftLimit + (avail - total) / 2
                : opts.align === "left" ? leftLimit : rightLimit - total;
              if (left < leftLimit) left = leftLimit;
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
                var x = xs[i], f = fFor(segs[i], segs[i].serif);
                if (segs[i].dir === "ltr") {
                  var cx = x;
                  for (var ci = 0; ci < segs[i].text.length; ci++) {
                    var ch = segs[i].text.charAt(ci);
                    if (ch !== " ") {
                      pg.drawText(ch, { x: cx, y: baseY, size: sz, font: f, color: rgb(color) });
                      if (opts.bold) pg.drawText(ch, { x: cx + 0.3, y: baseY, size: sz, font: f, color: rgb(color) });
                    }
                    cx += width(ch, sz, f);
                  }
                } else if (segs[i].dir !== "space") {
                  pg.drawText(segs[i].text, { x: x, y: baseY, size: sz, font: f, color: rgb(color) });
                  if (opts.bold) pg.drawText(segs[i].text, { x: x + 0.3, y: baseY, size: sz, font: f, color: rgb(color) });
                }
              }
            }

            function embedImage(rid) {
              if (images[rid] !== undefined) return Promise.resolve(images[rid]);
              var m = parsed.media[rid];
              if (!m) { images[rid] = null; return Promise.resolve(null); }
              var p = m.kind === "png" ? doc.embedPng(m.bytes) : doc.embedJpg(m.bytes);
              return p.then(function (img) { images[rid] = img; return img; })
                .catch(function () { images[rid] = null; return null; });
            }

            function drawImage(it, maxW, align) {
              return embedImage(it.rid).then(function (img) {
                if (!img) return;
                var w = it.w || img.width * 0.75, h = it.h || img.height * 0.75;
                if (w > maxW) { h = h * maxW / w; w = maxW; }
                var maxH = PAGE_H_DOC - MT - MB;
                if (h > maxH) { w = w * maxH / h; h = maxH; }
                need(h + 8);
                var x = align === "center" ? ML + (contentW - w) / 2 : ML + contentW - w;
                page.drawImage(img, { x: x, y: y - h, width: w, height: h });
                y -= h + 8;
              });
            }

            var PAGE_W = contentW;
            function drawTable(b) {
              var cols = 0;
              b.rows.forEach(function (r) { if (r.length > cols) cols = r.length; });
              if (!cols) return Promise.resolve();
              var grid = (b.grid || []).slice(0, cols);
              while (grid.length < cols) grid.push(0);
              var sum = grid.reduce(function (a, c) { return a + c; }, 0);
              var ws = grid.map(function (c) { return sum > 0 ? Math.max(40, (c / sum) * PAGE_W) : PAGE_W / cols; });
              var k = PAGE_W / ws.reduce(function (a, c) { return a + c; }, 0);
              ws = ws.map(function (c) { return c * k; });

              var size = 9.5, pad = 4, lh = size * 1.45;
              var chain = Promise.resolve();
              b.rows.forEach(function (row) {
                chain = chain.then(function () {
                  var cells = row.map(function (cell, ci) {
                    var w = ws[ci] - pad * 2;
                    return wrap(cell.text || "", size, w > 20 ? w : 20);
                  });
                  var imgRow = row.map(function (cell) { return (cell.imgs || [])[0] || null; });
                  var lines = 1;
                  cells.forEach(function (c) { if (c.length > lines) lines = c.length; });
                  var h = lines * lh + pad * 2, imgMaxH = 0;
                  row.forEach(function (cell, ci) {
                    var im = imgRow[ci];
                    if (!im) return;
                    var mw = ws[ci] - pad * 2, iw = im.w || 60, ih = im.h || 40;
                    if (iw > mw) { ih = ih * mw / iw; iw = mw; }
                    imgMaxH = Math.max(imgMaxH, ih + pad * 2);
                  });
                  if (imgMaxH > h) h = imgMaxH;
                  if (y - h < MB) newPage();
                  var top = y, xRight = PAGE_W_DOC - MR, draws = [];
                  for (var i = 0; i < cols; i++) {
                    var xLeft = xRight - ws[i], cy = top - pad - size;
                    for (var j = 0; j < cells[i].length; j++) {
                      drawLine(cells[i][j], size, INK, { page: page, y: cy, left: xLeft + pad, right: xLeft + ws[i] - pad });
                      cy -= lh;
                    }
                    if (imgRow[i]) {
                      var im2 = imgRow[i], mw2 = ws[i] - pad * 2;
                      var iw2 = im2.w || 60, ih2 = im2.h || 40;
                      if (iw2 > mw2) { ih2 = ih2 * mw2 / iw2; iw2 = mw2; }
                      draws.push({ rid: im2.rid, x: xLeft + pad, y: top - h + pad, w: iw2, h: ih2 });
                    }
                    page.drawRectangle({
                      x: xLeft, y: top - h, width: ws[i], height: h,
                      borderColor: rgb([0.75, 0.75, 0.75]), borderWidth: 0.6
                    });
                    xRight = xLeft;
                  }
                  y = top - h;
                  var dchain = Promise.resolve();
                  draws.forEach(function (d) {
                    dchain = dchain.then(function () {
                      return embedImage(d.rid).then(function (img) {
                        if (img) page.drawImage(img, { x: d.x, y: d.y, width: d.w, height: d.h });
                      });
                    });
                  });
                  return dchain;
                });
              });
              return chain.then(function () { y -= 10; });
            }

            newPage();
            var chain = Promise.resolve();
            blocks.forEach(function (b) {
              chain = chain.then(function () {
                if (b.type === "table") return drawTable(b);
                var size = b.level === 1 ? 17 : b.level === 2 ? 14.5 : b.level === 3 ? 12.5 : (b.size || 11);
                var color = b.level ? ACCENT : INK;
                var serif = SERIF_ARABIC.test(b.font || "");
                var sub = Promise.resolve(), first = true;
                (b.content || [{ type: "text", text: b.text }]).forEach(function (item) {
                  sub = sub.then(function () {
                    if (item.type === "img") return drawImage(item, contentW, b.align);
                    var txt = item.text.replace(/^\s+|\s+$/g, "");
                    if (!txt) return;
                    if (first && b.list) txt = "•  " + txt;
                    first = false;
                    wrap(txt, size, contentW, serif).forEach(function (ln) {
                      need(size * 1.7);
                      drawLine(ln, size, color, {
                        bold: b.bold || !!b.level, center: b.align === "center",
                        align: b.align, serif: serif
                      });
                      y -= size * 1.55;
                    });
                    y -= size * 0.35;
                  });
                });
                return sub;
              });
            });

            return chain.then(function () {
              var total = pages.length, template = parsed.footer || "";
              pages.forEach(function (pg, idx) {
                var txt = template
                  ? template.replace(/\{PAGE\}/g, String(idx + 1)).replace(/\{PAGES\}/g, String(total))
                  : "صفحة " + (idx + 1) + " من " + total;
                drawLine(txt, 9, [0.35, 0.35, 0.38], {
                  page: pg, y: Math.max(12, MB / 2), center: true, left: ML, right: PAGE_W_DOC - MR
                });
              });
              return doc.save().then(function (bytes) {
                return [{ blob: new Blob([bytes], { type: "application/pdf" }), name: (file.name || "file").replace(/\.[^.]+$/, "") + ".pdf" }];
              });
            });
          });
        });
      });
    });
  }

  window.DocxText = { toPdf: toPdf, ready: ready };
})();
