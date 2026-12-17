/* PowerPoint (.pptx) -> PDF in the browser with a real, selectable text layer.
   Slides keep their size, every text box keeps its place, size and colour, and
   Arabic is shaped and drawn right to left. Falls back to the image renderer. */
(function () {
  var INK = [0.078, 0.078, 0.086];
  var readyP = null, sansBytes = null, naskhBytes = null, fkSans = null, fkNaskh = null;
  var SERIF_ARABIC = /naskh|amiri|traditional|simplified|times|serif|andalus|sakkal|diwani/i;
  var EMU = 12700; /* per point */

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
  function xmlDoc(str) { return new DOMParser().parseFromString(str, "application/xml"); }
  function descendants(el, name) {
    var out = [], all = el.getElementsByTagName("*");
    for (var i = 0; i < all.length; i++) if (all[i].localName === name) out.push(all[i]);
    return out;
  }
  function child(el, name) {
    if (!el) return null;
    for (var c = el.firstElementChild; c; c = c.nextElementSibling) if (c.localName === name) return c;
    return null;
  }
  function hexColor(el) {
    if (!el) return null;
    var srgb = descendants(el, "srgbClr")[0];
    if (!srgb) return null;
    var v = srgb.getAttribute("val") || "";
    if (!/^[0-9a-f]{6}$/i.test(v)) return null;
    return [parseInt(v.slice(0, 2), 16) / 255, parseInt(v.slice(2, 4), 16) / 255, parseInt(v.slice(4, 6), 16) / 255];
  }
  function normPath(base, target) {
    if (target.charAt(0) === "/") return target.slice(1);
    var parts = (base + "/" + target).split("/"), out = [];
    for (var i = 0; i < parts.length; i++) {
      var seg = parts[i];
      if (seg === "..") out.pop();
      else if (seg !== "." && seg !== "") out.push(seg);
    }
    return out.join("/");
  }

  function pt(emu) { return (parseFloat(emu) || 0) / EMU; }

  function readShape(sp, layoutBoxes) {
    var spPr = child(sp, "spPr");
    var xfrm = child(spPr, "xfrm");
    var off = xfrm ? child(xfrm, "off") : null, ext = xfrm ? child(xfrm, "ext") : null;
    var box = {
      x: off ? pt(off.getAttribute("x")) : 0,
      y: off ? pt(off.getAttribute("y")) : 0,
      w: ext ? pt(ext.getAttribute("cx")) : 0,
      h: ext ? pt(ext.getAttribute("cy")) : 0
    };
    if ((!box.w || !box.h) && layoutBoxes) {
      var phm = descendants(sp, "ph")[0];
      if (phm) {
        var key = phm.getAttribute("idx");
        var tkey = phm.getAttribute("type");
        var inherited = (key !== null && layoutBoxes.byIdx[key]) || (tkey && layoutBoxes.byType[tkey]) || null;
        if (inherited) { box.x = inherited.x; box.y = inherited.y; box.w = inherited.w; box.h = inherited.h; }
      }
    }
    if (!box.w || !box.h) {
      /* a placeholder inherits its place from the layout; without the xfrm in
         the slide we give it the usual title or body box of a slide */
      var ph = descendants(sp, "ph")[0];
      var kind = ph ? (ph.getAttribute("type") || "") : "";
      var isTitle = /title/i.test(kind) || (ph && ph.getAttribute("idx") === "0");
      if (isTitle) { box.x = pt(457200); box.y = pt(274320); box.w = pt(11277600); box.h = pt(1143000); }
      else { box.x = pt(457200); box.y = pt(1600200); box.w = pt(11277600); box.h = pt(4800600); }
    }
    var fillEl = child(spPr, "solidFill");
    var fill = fillEl ? hexColor(fillEl) : null;
    var tx = child(sp, "txBody");
    var paras = [], anchor = "t", lIns = 7.2, tIns = 3.6;
    if (tx) {
      var bodyPr = child(tx, "bodyPr");
      if (bodyPr) {
        anchor = bodyPr.getAttribute("anchor") || "t";
        if (bodyPr.getAttribute("lIns")) lIns = pt(bodyPr.getAttribute("lIns"));
        if (bodyPr.getAttribute("tIns")) tIns = pt(bodyPr.getAttribute("tIns"));
      }
      var ps = [], kids = tx.children;
      for (var i = 0; i < kids.length; i++) if (kids[i].localName === "p") ps.push(kids[i]);
      ps.forEach(function (p) {
        var pPr = child(p, "pPr");
        var algn = pPr ? (pPr.getAttribute("algn") || "") : "";
        var text = "", size = 0, bold = false, color = null, font = "";
        var nodes = p.children;
        for (var qi = 0; qi < nodes.length; qi++) {
          var node = nodes[qi];
          if (node.localName === "br") { text += "\n"; continue; }
          if (node.localName === "fld") { var ft = child(node, "t"); if (ft) text += ft.textContent; continue; }
          if (node.localName !== "r") continue;
          var rPr = child(node, "rPr"), t = child(node, "t");
          if (!t) continue;
          text += t.textContent;
          if (rPr) {
            var sz = parseInt(rPr.getAttribute("sz") || "0", 10);
            if (sz && !size) size = sz / 100;
            if (rPr.getAttribute("b") === "1") bold = true;
            if (!color) color = hexColor(child(rPr, "solidFill"));
            var latin = child(rPr, "latin");
            if (latin && !font) font = latin.getAttribute("typeface") || "";
          }
        }
        paras.push({ text: text.replace(/\s+$/, ""), size: size, bold: bold, color: color, align: algn, font: font });
      });
    }
    return { box: box, fill: fill, paras: paras, anchor: anchor, lIns: lIns, tIns: tIns };
  }

  function readPic(pic) {
    var blips = descendants(pic, "blip");
    if (!blips.length) return null;
    var rid = blips[0].getAttribute("r:embed") ||
      blips[0].getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "embed");
    var spPr = child(pic, "spPr"), xfrm = child(spPr, "xfrm");
    var off = xfrm ? child(xfrm, "off") : null, ext = xfrm ? child(xfrm, "ext") : null;
    return {
      rid: rid,
      x: off ? pt(off.getAttribute("x")) : 0,
      y: off ? pt(off.getAttribute("y")) : 0,
      w: ext ? pt(ext.getAttribute("cx")) : 0,
      h: ext ? pt(ext.getAttribute("cy")) : 0
    };
  }

  function readTableFrame(frame) {
    var tbl = descendants(frame, "tbl")[0];
    if (!tbl) return null;
    var xfrm = child(child(frame, "xfrm") || frame, "xfrm");
    var grid = [], gridCols = descendants(tbl, "gridCol");
    gridCols.forEach(function (g) { grid.push(pt(g.getAttribute("w"))); });
    var rows = [], trs = [];
    var all = tbl.children;
    for (var i = 0; i < all.length; i++) if (all[i].localName === "tr") trs.push(all[i]);
    trs.forEach(function (tr) {
      var cells = [];
      var kids = tr.children;
      for (var j = 0; j < kids.length; j++) {
        if (kids[j].localName !== "tc") continue;
        var txt = "";
        descendants(kids[j], "t").forEach(function (t) { txt += t.textContent; });
        cells.push(txt.replace(/\s+/g, " ").trim());
      }
      rows.push(cells);
    });
    return { grid: grid, rows: rows, xfrm: xfrm };
  }

  function layoutPlaceholders(xml) {
    var out = { byIdx: {}, byType: {} };
    var d = xmlDoc(xml);
    var sps = d.getElementsByTagName("*"), i;
    for (i = 0; i < sps.length; i++) {
      var sp = sps[i];
      if (sp.localName !== "sp") continue;
      var ph = descendants(sp, "ph")[0];
      if (!ph) continue;
      var xfrm = descendants(sp, "xfrm")[0];
      if (!xfrm) continue;
      var off = child(xfrm, "off"), ext = child(xfrm, "ext");
      if (!off || !ext) continue;
      var box = { x: pt(off.getAttribute("x")), y: pt(off.getAttribute("y")),
        w: pt(ext.getAttribute("cx")), h: pt(ext.getAttribute("cy")) };
      var idx = ph.getAttribute("idx"), type = ph.getAttribute("type");
      if (idx !== null) out.byIdx[idx] = box;
      if (type) out.byType[type] = box;
    }
    return out;
  }

  function parsePptx(bytes) {
    var zipRef = null;
    return window.JSZip.loadAsync(bytes).then(function (zip) {
      zipRef = zip;
      var presF = zip.file("ppt/presentation.xml");
      if (!presF) throw new Error("bad_file");
      return Promise.all([
        presF.async("string"),
        (zip.file("ppt/_rels/presentation.xml.rels") ? zip.file("ppt/_rels/presentation.xml.rels").async("string") : Promise.resolve(""))
      ]);
    }).then(function (pair) {
      var pd = xmlDoc(pair[0]), rels = {};
      if (pair[1]) {
        var rd = xmlDoc(pair[1]), rs = rd.getElementsByTagName("Relationship");
        for (var i = 0; i < rs.length; i++) rels[rs[i].getAttribute("Id")] = rs[i].getAttribute("Target");
      }
      var sz = descendants(pd, "sldSz")[0];
      var W = sz ? pt(sz.getAttribute("cx")) : 960, H = sz ? pt(sz.getAttribute("cy")) : 540;
      var order = [], ids = descendants(pd, "sldId");
      for (var j = 0; j < ids.length; j++) {
        var rid = ids[j].getAttribute("r:id") || ids[j].getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id");
        var target = rels[rid];
        if (!target) continue;
        order.push(target.charAt(0) === "/" ? target.slice(1) : "ppt/" + target.replace(/^\.\//, ""));
      }
      if (!order.length) {
        /* no slide list in presentation.xml: fall back to the slide files themselves */
        var names = [];
        Object.keys(zipRef.files).forEach(function (n) {
          var m = /^ppt\/slides\/slide(\d+)\.xml$/.exec(n);
          if (m) names.push({ n: n, i: parseInt(m[1], 10) });
        });
        names.sort(function (a, b) { return a.i - b.i; });
        order = names.map(function (x) { return x.n; });
      }
      return { W: W, H: H, slides: order, zip: zipRef };
    }).then(function (pres) {
      var chain = Promise.resolve(), out = [];
      pres.slides.forEach(function (path) {
        chain = chain.then(function () {
          var f = pres.zip.file(path);
          if (!f) return;
          return f.async("string").then(function (xml) {
            var relsPath = path.replace(/slides\//, "slides/_rels/") + ".rels";
            var relsF = pres.zip.file(relsPath);
            var layoutP = relsF ? relsF.async("string").then(function (rx) {
              var rd = xmlDoc(rx), rs = rd.getElementsByTagName("Relationship"), target = null;
              for (var i = 0; i < rs.length; i++) {
                if (/slideLayout/.test(rs[i].getAttribute("Type") || "")) target = rs[i].getAttribute("Target");
              }
              if (!target) return null;
              var lf = pres.zip.file(normPath("ppt/slides", target));
              return lf ? lf.async("string").then(layoutPlaceholders) : null;
            }) : Promise.resolve(null);
            return layoutP.then(function (layoutBoxes) {
            var d = xmlDoc(xml), tree = descendants(d, "spTree")[0];
            var items = [];
            function collect(node, xf) {
              var kids = node.children;
              for (var i = 0; i < kids.length; i++) {
                var k = kids[i];
                if (k.localName === "sp") {
                  var sh = readShape(k, layoutBoxes);
                  sh.box = xf(sh.box);
                  items.push({ type: "text", shape: sh });
                } else if (k.localName === "pic") {
                  var pic = readPic(k);
                  if (pic) { if (pic.box) pic.box = xf(pic.box); items.push({ type: "img", pic: pic }); }
                } else if (k.localName === "graphicFrame") {
                  var tb = readTableFrame(k);
                  if (tb) items.push({ type: "table", table: tb, frame: k, xf: xf });
                } else if (k.localName === "grpSp") {
                  /* shapes inside a group are positioned in the group's own
                     coordinate space: map chOff/chExt onto off/ext */
                  var gPr = child(k, "grpSpPr"), gx = gPr ? child(gPr, "xfrm") : null;
                  var goff = gx ? child(gx, "off") : null, gext = gx ? child(gx, "ext") : null;
                  var choff = gx ? child(gx, "chOff") : null, chext = gx ? child(gx, "chExt") : null;
                  var nxf = xf;
                  if (goff && gext && chext) {
                    var ox = pt(goff.getAttribute("x")), oy = pt(goff.getAttribute("y"));
                    var ew = pt(gext.getAttribute("cx")), eh = pt(gext.getAttribute("cy"));
                    var cx0 = choff ? pt(choff.getAttribute("x")) : 0, cy0 = choff ? pt(choff.getAttribute("y")) : 0;
                    var cw = pt(chext.getAttribute("cx")) || ew, ch = pt(chext.getAttribute("cy")) || eh;
                    var sx = cw ? ew / cw : 1, sy = ch ? eh / ch : 1;
                    nxf = function (b) {
                      var m = { x: ox + (b.x - cx0) * sx, y: oy + (b.y - cy0) * sy, w: b.w * sx, h: b.h * sy };
                      return xf(m);
                    };
                  }
                  collect(k, nxf);
                }
              }
            }
            if (tree) collect(tree, function (b) { return b; });
            out.push({ items: items, relsPath: relsPath });
            });
          });
        });
      });
      return chain.then(function () { return { W: pres.W, H: pres.H, slides: out, zip: pres.zip }; });
    });
  }

  /* ---------- bidi ---------- */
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
      return parsePptx(r[1]).then(function (pres) {
        if (!pres.slides.length) throw new Error("empty_file");
        return PDFLib.PDFDocument.create().then(function (doc) {
          doc.registerFontkit(window.fontkit);
          return Promise.all([
            doc.embedFont(sansBytes, { subset: true }),
            doc.embedFont(naskhBytes, { subset: true })
          ]).then(function (fonts) {
            var fontSans = fonts[0], fontNaskh = fonts[1];
            var W = pres.W, H = pres.H;
            var imgCache = {};
            function rgb(c) { return PDFLib.rgb(c[0], c[1], c[2]); }
            function width(t, s, font) { return (font || fontSans).widthOfTextAtSize(t, s); }
            function fFor(seg, serif) { return seg.dir === "rtl" && serif ? fontNaskh : fontSans; }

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

            function drawLine(page, text, size, color, opts) {
              var segs = drawUnits(segmentsOf(text), opts.serif);
              if (!segs.length) return;
              var ws = segs.map(function (s) {
                return s.dir === "space" ? width(" ", size, fontSans) : width(s.text, size, fFor(s, s.serif));
              });
              var total = ws.reduce(function (a, b) { return a + b; }, 0);
              var avail = opts.right - opts.left, sz = size;
              if (total > avail && avail > 0) {
                sz = size * avail / total;
                ws = segs.map(function (s) {
                  return s.dir === "space" ? width(" ", sz, fontSans) : width(s.text, sz, fFor(s, s.serif));
                });
                total = ws.reduce(function (a, b) { return a + b; }, 0);
              }
              var left = opts.align === "ctr" || opts.align === "center" ? opts.left + (avail - total) / 2
                : opts.align === "l" || opts.align === "left" ? opts.left : opts.right - total;
              if (left < opts.left) left = opts.left;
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
                      page.drawText(ch, { x: cx, y: opts.y, size: sz, font: f, color: rgb(color) });
                      if (opts.bold) page.drawText(ch, { x: cx + 0.35, y: opts.y, size: sz, font: f, color: rgb(color) });
                    }
                    cx += width(ch, sz, f);
                  }
                } else if (segs[i].dir !== "space") {
                  page.drawText(segs[i].text, { x: x, y: opts.y, size: sz, font: f, color: rgb(color) });
                  if (opts.bold) page.drawText(segs[i].text, { x: x + 0.35, y: opts.y, size: sz, font: f, color: rgb(color) });
                }
              }
            }

            var chain = Promise.resolve();
            pres.slides.forEach(function (slide) {
              chain = chain.then(function () {
                var page = doc.addPage([W, H]);
                /* slide background */
                page.drawRectangle({ x: 0, y: 0, width: W, height: H, color: rgb([1, 1, 1]) });
                var sub = Promise.resolve();
                slide.items.forEach(function (item) {
                  sub = sub.then(function () {
                    if (item.type === "img") {
                      var pic = item.pic;
                      if (imgCache[pic.rid] === undefined) {
                        var relsF = pres.zip.file(slide.relsPath);
                        return (relsF ? relsF.async("string") : Promise.resolve("")).then(function (xml) {
                          var rels = {};
                          if (xml) {
                            var rd = xmlDoc(xml), rs = rd.getElementsByTagName("Relationship");
                            for (var i = 0; i < rs.length; i++) rels[rs[i].getAttribute("Id")] = rs[i].getAttribute("Target");
                          }
                          var target = rels[pic.rid];
                          if (!target) { imgCache[pic.rid] = null; return null; }
                          var path = normPath("ppt/slides", target);
                          var f = pres.zip.file(path);
                          if (!f) { imgCache[pic.rid] = null; return null; }
                          var ext = (path.split(".").pop() || "").toLowerCase();
                          if (ext !== "png" && ext !== "jpg" && ext !== "jpeg") { imgCache[pic.rid] = null; return null; }
                          return f.async("uint8array").then(function (u8) {
                            var p = ext === "png" ? doc.embedPng(u8) : doc.embedJpg(u8);
                            return p.then(function (img) { imgCache[pic.rid] = img; return img; })
                              .catch(function () { imgCache[pic.rid] = null; return null; });
                          });
                        }).then(function (img) {
                          if (img) page.drawImage(img, { x: pic.x, y: H - pic.y - pic.h, width: pic.w, height: pic.h });
                        });
                      }
                      var cached = imgCache[pic.rid];
                      if (cached) page.drawImage(cached, { x: pic.x, y: H - pic.y - pic.h, width: pic.w, height: pic.h });
                      return;
                    }
                    if (item.type === "table") {
                      var t = item.table, gx = t.xfrm ? pt(child(t.xfrm, "off").getAttribute("x")) : 0;
                      var gy = t.xfrm ? pt(child(t.xfrm, "off").getAttribute("y")) : 0;
                      var rowsH = [];
                      var size = 12, pad = 4, lh = size * 1.4;
                      t.rows.forEach(function (row, ri) {
                        var h = lh + pad * 2;
                        rowsH.push(h);
                        var top = H - gy - rowsH.slice(0, ri).reduce(function (a, b) { return a + b; }, 0);
                        var x = gx;
                        row.forEach(function (cell, ci) {
                          var w = t.grid[ci] || (W - gx) / row.length;
                          drawLine(page, cell, size, INK, {
                            y: top - pad - size, left: x + pad, right: x + w - pad, serif: false
                          });
                          page.drawRectangle({ x: x, y: top - h, width: w, height: h, borderColor: rgb([0.7, 0.7, 0.7]), borderWidth: 0.6 });
                          x += w;
                        });
                      });
                      return;
                    }
                    var sh = item.shape, b = sh.box;
                    /* keep a box inside the slide even when the file gives it a
                       width the page cannot hold */
                    b.x = Math.max(0, Math.min(b.x, W - 60));
                    b.w = Math.max(60, Math.min(b.w, W - b.x - 18));
                    if (sh.fill) {
                      page.drawRectangle({ x: b.x, y: H - b.y - b.h, width: b.w, height: b.h, color: rgb(sh.fill) });
                    }
                    var lines = [];
                    sh.paras.forEach(function (p) {
                      var size = p.size || 18;
                      var serif = SERIF_ARABIC.test(p.font || "");
                      var text = p.text;
                      if (!text) { lines.push({ text: "", size: size, color: p.color, align: p.align, serif: serif, blank: true }); return; }
                      text.split("\n").forEach(function (seg2) {
                        if (!seg2) { lines.push({ text: "", size: size, color: p.color, align: p.align, serif: serif, blank: true }); return; }
                        wrap(seg2, size, Math.max(20, b.w - sh.lIns * 2), serif).forEach(function (ln) {
                          lines.push({ text: ln, size: size, color: p.color, align: p.align, serif: serif, bold: p.bold });
                        });
                      });
                    });
                    var totalH = lines.reduce(function (a, l) { return a + (l.blank ? l.size * 0.6 : l.size * 1.35); }, 0);
                    var startY = b.y + sh.tIns;
                    if (sh.anchor === "ctr") startY = b.y + (b.h - totalH) / 2;
                    else if (sh.anchor === "b") startY = b.y + b.h - totalH - sh.tIns;
                    var curY = H - startY;
                    lines.forEach(function (l) {
                      if (l.blank) { curY -= l.size * 0.6; return; }
                      drawLine(page, l.text, l.size, l.color || INK, {
                        y: curY - l.size, left: b.x + sh.lIns, right: b.x + b.w - sh.lIns,
                        align: l.align, serif: l.serif, bold: l.bold
                      });
                      curY -= l.size * 1.35;
                    });
                  });
                });
                return sub;
              });
            });

            return chain.then(function () {
              return doc.save().then(function (bytes) {
                return [{ blob: new Blob([bytes], { type: "application/pdf" }), name: (file.name || "file").replace(/\.[^.]+$/, "") + ".pdf" }];
              });
            });
          });
        });
      });
    });
  }

  window.PptxText = { toPdf: toPdf, ready: ready };
})();
