/* PDF -> Word / Excel in the browser. The text goes into the Office file as plain
   logical Arabic (no shaping), so Word and Excel render it correctly. */
(function () {
  var pdfjsP = null;

  function pdfjs() {
    if (!pdfjsP) pdfjsP = import("./pdf.min.js").then(function (m) {
      m.GlobalWorkerOptions.workerSrc = "./pdf.worker.min.js";
      return m;
    });
    return pdfjsP;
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

  function zipLib() {
    if (window.JSZip) return Promise.resolve(window.JSZip);
    return loadScript("./jszip.min.js?v=1").then(function () { return window.JSZip; });
  }

  function readBytes(file) {
    return new Promise(function (resolve, reject) {
      var fr = new FileReader();
      fr.onload = function () { resolve(new Uint8Array(fr.result)); };
      fr.onerror = function () { reject(new Error("bad_file")); };
      fr.readAsArrayBuffer(file);
    });
  }

  /* The colour each piece of text was drawn in: walk the operator list, keep
     the current fill colour, and record it for every showText, in the same
     order the text content lists its items. */
  function textColors(pg, lib) {
    var OPS = lib.OPS;
    return pg.getOperatorList().then(function (ops) {
      var cur = null, out = [], cs = "", ctmNow = [1, 0, 0, 1, 0, 0], stack = [];
      function mul(m, t) {
        return [m[0] * t[0] + m[2] * t[1], m[1] * t[0] + m[3] * t[1],
          m[0] * t[2] + m[2] * t[3], m[1] * t[2] + m[3] * t[3],
          m[0] * t[4] + m[2] * t[5] + m[4], m[1] * t[4] + m[3] * t[5] + m[5]];
      }
      for (var k = 0; k < ops.fnArray.length; k++) {
        var fn = ops.fnArray[k], args = ops.argsArray[k];
        if (fn === OPS.save) { stack.push(ctmNow.slice()); continue; }
        if (fn === OPS.restore) { ctmNow = stack.pop() || [1, 0, 0, 1, 0, 0]; continue; }
        if (fn === OPS.transform) { ctmNow = mul(ctmNow, args); continue; }
        if (fn === OPS.setFillRGBColor) {
          var comp = Array.isArray(args[0]) ? args[0] : args;
          var hex = null;
          if (comp.length >= 3) {
            hex = [0, 1, 2].map(function (i) {
              var n = Math.max(0, Math.min(255, Math.round(Number(comp[i]))));
              return (n < 16 ? "0" : "") + n.toString(16);
            }).join("");
          } else if (typeof comp[0] === "string") {
            hex = comp[0].length >= 6 ? comp[0].slice(0, 6) : null;
          } else if (typeof comp[0] === "number") {
            hex = ("000000" + (comp[0] >>> 0).toString(16)).slice(-6);
          }
          cur = hex || null;
        } else if (fn === OPS.setFillGray) {
          var g = Math.round(Math.max(0, Math.min(1, args[0])) * 255);
          cur = [g, g, g].map(function (n) { return (n < 16 ? "0" : "") + n.toString(16); }).join("");
        } else if (fn === OPS.setFillColorSpace) {
          cs = String(args[0] || "").toLowerCase();
        } else if (fn === OPS.setFillColorN || fn === OPS.setFillColor) {
          var comps = Array.isArray(args[0]) ? args[0] : args;
          var rgb = null;
          if (/rgb/.test(cs) || comps.length === 3) {
            rgb = comps.slice(0, 3).map(function (v) { return Math.max(0, Math.min(255, Math.round(Number(v) * 255))); });
          } else if (comps.length === 1) {
            var gv = Math.max(0, Math.min(255, Math.round(Number(comps[0]) * 255)));
            rgb = [gv, gv, gv];
          } else if (comps.length === 4) {
            var c0 = comps.map(Number);
            rgb = [Math.round(255 * (1 - c0[0]) * (1 - c0[3])), Math.round(255 * (1 - c0[1]) * (1 - c0[3])),
              Math.round(255 * (1 - c0[2]) * (1 - c0[3]))];
          }
          if (rgb) cur = rgb.map(function (n) { return (n < 16 ? "0" : "") + n.toString(16); }).join("");
        } else if (fn === OPS.showText || fn === OPS.showSpacedText) {
          /* keep the drawn string too: it is what lets each text item find the
             colour of the run it came from, instead of guessing by order */
          var gs = args[0], str = "";
          if (typeof gs === "string") str = gs;
          else if (gs && gs.length) {
            for (var gi = 0; gi < gs.length; gi++) {
              var gl = gs[gi];
              if (gl === null || gl === undefined) continue;
              if (typeof gl === "string") str += gl;
              else if (gl.unicode !== undefined) str += gl.unicode;
              else if (gl.code !== undefined) str += String.fromCharCode(gl.code);
            }
          }
          out.push({ x: ctmNow[4], y: ctmNow[5], color: cur, s: str });
        }
      }
      return out;
    });
  }

  function extractPages(file) {
    return Promise.all([pdfjs(), readBytes(file)]).then(function (r) {
      var lib = r[0];
      return lib.getDocument({ data: r[1] }).promise.then(function (doc) {
        var pages = [], chain = Promise.resolve(), total = Math.min(doc.numPages, 200);
        for (var i = 1; i <= total; i++) (function (n) {
          chain = chain.then(function () {
            return doc.getPage(n).then(function (pg) {
              var vp = pg.getViewport({ scale: 1 });
              return Promise.all([pg.getTextContent(), textColors(pg, lib).catch(function () { return []; }), pageDots(pg, vp, lib.OPS)]).then(function (res) {
                var tc = res[0], marks = res[1] || [];
                var drawn = tc.items.filter(function (x) { return x.str && x.str.length; });
                if (marks.length) {
                  /* follow the drawn strings: an item takes the colour of the
                     run whose text it belongs to, which keeps red, blue and
                     black apart even when the two lists differ in length */
                  /* the drawn string comes back in visual order and in
                     presentation forms, so compare the letters themselves
                     rather than the order they are written in */
                  function sig(t) {
                    return String(t || "").normalize("NFKC").replace(/[\s\u200B-\u200F]/g, "")
                      .split("").sort().join("");
                  }
                  marks.forEach(function (m) { m.sig = sig(m.s); });
                  var mp = 0, lastColor = null;
                  drawn.forEach(function (it) {
                    var target = sig(it.str);
                    if (!target) { if (lastColor) it.color = lastColor; return; }
                    for (var w = 0; w < 8 && mp + w < marks.length; w++) {
                      var mk = marks[mp + w];
                      if (!mk || !mk.sig) continue;
                      if (mk.sig === target) {
                        if (mk.color) { it.color = mk.color; lastColor = mk.color; }
                        mp = mp + w + 1;
                        return;
                      }
                    }
                  });
                }
                pages.push(buildPage(tc.items, vp.width, res[2] || []));
              });
            });
          });
        })(i);
        return chain.then(function () { return pages; });
      });
    });
  }

  /* A list bullet is often painted as a small filled circle instead of a
     character, so no amount of text reading finds it. These are the dots. */
  function pageDots(pg, vp, OPS) {
    OPS = OPS || {};
    return pg.getOperatorList().then(function (ol) {
      var fn = ol.fnArray, args = ol.argsArray, boxes = [], cur = null, maxY = 0;
      for (var i = 0; i < fn.length; i++) {
        var f = fn[i];
        if (f === OPS.constructPath) {
          var ops = args[i][0] || [], coords = args[i][1] || [], k = 0, sub = null, subs = [];
          for (var oi = 0; oi < ops.length; oi++) {
            var op = ops[oi];
            if (op === OPS.moveTo) {
              if (sub) subs.push(sub);
              sub = { xs: [], ys: [] };
              if (k + 1 < coords.length) { sub.xs.push(coords[k]); sub.ys.push(coords[k + 1]); }
              k += 2;
            } else if (op === OPS.lineTo) {
              if (!sub) sub = { xs: [], ys: [] };
              if (k + 1 < coords.length) { sub.xs.push(coords[k]); sub.ys.push(coords[k + 1]); }
              k += 2;
            } else if (op === OPS.curveTo) {
              if (!sub) sub = { xs: [], ys: [] };
              for (var c6 = 0; c6 < 6 && k + 1 < coords.length; c6 += 2) { sub.xs.push(coords[k + c6]); sub.ys.push(coords[k + c6 + 1]); }
              k += 6;
            } else if (op === OPS.curveTo2 || op === OPS.curveTo3) {
              if (!sub) sub = { xs: [], ys: [] };
              for (var c4 = 0; c4 < 4 && k + 1 < coords.length; c4 += 2) { sub.xs.push(coords[k + c4]); sub.ys.push(coords[k + c4 + 1]); }
              k += 4;
            } else if (op === OPS.rectangle) {
              if (!sub) sub = { xs: [], ys: [] };
              if (k + 3 < coords.length) {
                sub.xs.push(coords[k], coords[k] + coords[k + 2]);
                sub.ys.push(coords[k + 1], coords[k + 1] + coords[k + 3]);
              }
              k += 4;
            }
          }
          if (sub) subs.push(sub);
          cur = [];
          subs.forEach(function (sb) {
            if (sb.xs.length < 2) return;
            var bx0 = Math.min.apply(null, sb.xs), bx1 = Math.max.apply(null, sb.xs);
            var by0 = Math.min.apply(null, sb.ys), by1 = Math.max.apply(null, sb.ys);
            if (by1 > maxY) maxY = by1;
            cur.push({ w: bx1 - bx0, h: by1 - by0, cx: (bx0 + bx1) / 2, cy: (by0 + by1) / 2 });
          });
        } else if (f === OPS.fill || f === OPS.eoFill) {
          if (cur) boxes = boxes.concat(cur);
          cur = null;
        } else if (f === OPS.stroke || f === OPS.endPath) {
          cur = null;
        }
      }
      /* the path coordinates carry the page's own scale, which differs from
         one PDF to the next: measure it against the page height before
         deciding what counts as a dot */
      var scale = maxY > 0 ? maxY / (vp.height || 842) : 1;
      if (!isFinite(scale) || scale <= 0) scale = 1;
      var dots = [];
      boxes.forEach(function (b) {
        var w = b.w / scale, h = b.h / scale;
        if (w >= 1.2 && w <= 9 && h >= 1.2 && h <= 9 && Math.abs(w - h) <= Math.max(w, h) * 0.45) {
          /* keep the dot's y in the same space the text uses: the page is
             measured from the bottom, not the top */
          dots.push({ w: w, h: h, x: b.cx / scale, y: b.cy / scale, yTop: vp.height - b.cy / scale, scale: scale });
        }
      });
      return dots;
    }).catch(function () { return []; });
  }

  /* A page comes back as lines; a line that sits on table columns also carries
     its cells, which is what lets a table in the PDF stay a table. */
  function rightEdge(l) {
    var x1 = -1e9;
    (l.items || []).forEach(function (o) { if (o.x1 > x1) x1 = o.x1; });
    return x1;
  }

  function buildPage(items, pageWidth, dots) {
    var all = [], i;
    for (i = 0; i < items.length; i++) {
      var it = items[i];
      if (!it.str) continue;
      var x = it.transform[4], w = it.width || 0;
      var tr = it.transform || [1, 0, 0, 1, 0, 0];
      var fname = String(it.fontName || "");
      all.push({ x: x, x1: x + w, y: tr[5], h: it.height || 10, s: it.str,
        fs: (it.height ? it.height / 1.35 : Math.abs(tr[3]) || 10),
        color: it.color || null,
        b: /bold|black|heavy|semibold|demibold/i.test(fname),
        it: /italic|oblique/i.test(fname),
        ff: fname });
    }
    /* one line may hold runs that sit a little higher or lower: group by baseline */
    all.sort(function (a, b) { return b.y - a.y; });
    var rows = [];
    for (i = 0; i < all.length; i++) {
      var o = all[i], last = rows.length ? rows[rows.length - 1] : null;
      if (last && last.y - o.y <= Math.max(3, Math.max(last.h, o.h) * 0.45)) last.items.push(o);
      else rows.push({ y: o.y, h: o.h, items: [o] });
    }

    var placed = [];
    rows.forEach(function (r) {
      r.items.forEach(function (o) { if (o.s.replace(/\s+/g, "").length) placed.push(o); });
    });

    var gutters = pageGutters(rows, pageWidth);
    if (gutters.length === 1 && isTwoColumn(rows, gutters[0])) {
      var mid = (gutters[0].x0 + gutters[0].x1) / 2;
      var right = [], left = [];
      rows.forEach(function (r) {
        var rIts = [], lIts = [];
        r.items.forEach(function (o) {
          if (o.x + (o.x1 - o.x) / 2 >= mid) rIts.push(o); else lIts.push(o);
        });
        var rt = rIts.length ? lineText(rIts).replace(/\s+/g, " ").trim() : "";
        var lt = lIts.length ? lineText(lIts).replace(/\s+/g, " ").trim() : "";
        if (rt) right.push({ text: rt, cells: null, runs: [] });
        if (lt) left.push({ text: lt, cells: null, runs: [] });
      });
      if (right.length >= 4 && left.length >= 4) {
        return { width: pageWidth, bands: [], lines: right.concat(left) };
      }
    }

    var tables = findTables(rows, pageWidth, gutters);
    var lines = [];
    var dotDistRef = [];
    rows.forEach(function (r, idx) {
      var text = lineText(r.items).replace(/\s+/g, " ").trim();
      if (!text.length) return;
      var edges = null;
      for (var t = 0; t < tables.length; t++) {
        if (idx >= tables[t].from && idx <= tables[t].to) edges = tables[t].edges;
      }
      /* the bullet of a list is often drawn as its own item and lost while the
         line text is assembled: remember it here so the paragraph can carry a
         real "•" the reader will see */
      var BULONE = /^[\u2022\u25CF\u25AA\u00B7\u25E6\uF0B7\uF0A7\uF0D8\uF0FC]$/;
      var bulletItem = (r.items || []).some(function (o) { return BULONE.test(String(o.s || "").trim()); });
      if (!bulletItem && dots && dots.length) {
        var bestD = 1e9;
        for (var di = 0; di < dots.length; di++) {
          var dd = Math.abs(dots[di].y - r.y);
          if (dd < bestD) bestD = dd;
        }
        dotDistRef.push({ line: lines.length, d: bestD });
      }
      lines.push({
        text: text,
        cells: edges ? cellsFor(r.items, edges) : null,
        items: r.items,
        bullet: bulletItem
      });
    });
    /* a single dot proves nothing about which line it belongs to; a run of
       them does, so only mark lines when at least two dots land on lines */
    var hits = dotDistRef.filter(function (h) { return h.d <= 12; });
    if (hits.length >= 2) hits.forEach(function (h) { if (lines[h.line]) lines[h.line].bullet = true; });

    /* a list is also recognisable by its shape: several lines in a row that
       start further in than the body text of the page */
    var edges = {}, best = 0, modeEdge = 0;
    lines.forEach(function (l) {
      var e = rightEdge(l);
      if (e < -1e8) return;
      var k = Math.round(e);
      edges[k] = (edges[k] || 0) + 1;
    });
    Object.keys(edges).forEach(function (k) { if (edges[k] > best) { best = edges[k]; modeEdge = Number(k); } });
    var run = [];
    function closeRun() {
      if (run.length >= 2) run.forEach(function (idx) { lines[idx].bullet = true; });
      run = [];
    }
    lines.forEach(function (l, li) {
      var e = rightEdge(l);
      var ind = modeEdge - e;
      if (ind >= 8 && ind <= 60 && !l.bullet) {
        if (run.length && Math.abs(rightEdge(lines[run[run.length - 1]]) - e) > 3) closeRun();
        run.push(li);
      } else closeRun();
    });
    closeRun();
    return { width: pageWidth, bands: [], lines: lines };
  }

  /* Table regions: a run of lines whose text keeps starting at the same x on
     several lines, or whose columns are separated by a wide empty strip. */
  function findTables(rows, pageWidth, gutters) {
    var hits = {}, i, j, o, k;
    for (i = 0; i < rows.length; i++) {
      var seen = {};
      for (j = 0; j < rows[i].items.length; j++) {
        o = rows[i].items[j];
        if (!o.s.replace(/\s+/g, "").length) continue;
        k = Math.round(o.x);
        if (seen[k]) continue;
        seen[k] = 1;
        hits[k] = (hits[k] || 0) + 1;
      }
    }
    var cand = {};
    for (var k2 in hits) if (hits[k2] >= 3) cand[k2] = 1;

    /* a row also counts as tabular when a wide empty strip already splits it */
    var pageEdges = null;
    if (gutters && gutters.length) {
      var mn = 1e9;
      rows.forEach(function (r) {
        r.items.forEach(function (it) { if (it.s.replace(/\s+/g, "").length && it.x < mn) mn = it.x; });
      });
      pageEdges = [mn - 1].concat(gutters.map(function (g) { return g.x1; }));
    }

    var regions = [], cur = null, gap = 0;
    for (i = 0; i < rows.length; i++) {
      var marks = [];
      for (j = 0; j < rows[i].items.length; j++) {
        o = rows[i].items[j];
        if (!o.s.replace(/\s+/g, "").length) continue;
        k = Math.round(o.x);
        if (cand[k] && marks.indexOf(k) < 0) marks.push(k);
      }
      var tabular = marks.length >= 2;
      if (!tabular && marks.length >= 1 && pageEdges) {
        var f = 0;
        cellsFor(rows[i].items, pageEdges).forEach(function (c) { if (c && c.t) f++; });
        if (f >= 2) tabular = true;
      }
      if (tabular) {
        if (!cur) { cur = { from: i, to: i, marks: {}, items: [], rows: [] }; regions.push(cur); }
        cur.to = i;
        cur.gap = 0;
        for (var m = 0; m < marks.length; m++) cur.marks[marks[m]] = (cur.marks[marks[m]] || 0) + 1;
        for (j = 0; j < rows[i].items.length; j++) cur.items.push(rows[i].items[j]);
        cur.rows.push(rows[i]);
      } else if (cur) {
        cur.gap = (cur.gap || 0) + 1;
        if (cur.gap > 1) cur = null;
      }
    }

    var out = [];
    regions.forEach(function (r) {
      var xs = [], x;
      for (x in r.marks) if (r.marks[x] >= 2) xs.push(Number(x));
      var gut = pageGutters(r.rows, pageWidth);
      for (var q = 0; q < gut.length; q++) xs.push(gut[q].x1);
      xs.sort(function (a, b) { return a - b; });
      var edges = [];
      xs.forEach(function (v) {
        if (!edges.length || v - edges[edges.length - 1] >= 8) edges.push(v);
      });
      if (edges.length < 2 || edges.length > 9) return;
      var minX = 1e9;
      r.items.forEach(function (it) { if (it.x < minX) minX = it.x; });
      while (edges.length > 1 && edges[0] <= minX + 3) edges.shift();
      var full = [minX - 1].concat(edges);
      /* a header line often has no repeated start of its own: take it in when
         it already splits into the same columns */
      var from = r.from, to = r.to;
      function fits(idx) {
        if (idx < 0 || idx >= rows.length) return false;
        var f = 0, chars = 0;
        cellsFor(rows[idx].items, full).forEach(function (c) { if (c && c.t) { f++; chars += c.t.length; } });
        /* headers are short; a full sentence that happens to line up is not one */
        return f >= 2 && chars <= 60;
      }
      while (from > 0 && fits(from - 1)) from--;
      while (to < rows.length - 1 && fits(to + 1)) to++;
      out.push({ from: from, to: to, edges: full });
    });
    return out;
  }

  /* Empty vertical strips: the gaps between table columns. A strip counts when
     almost every line leaves it empty, so one long header cell cannot hide it. */
  function pageGutters(rows, pageWidth) {
    if (!rows.length) return [];
    var items = [], i, k;
    rows.forEach(function (r) {
      r.items.forEach(function (o) { if (o.s.replace(/\s+/g, "").length) items.push(o); });
    });
    if (items.length < 12) return [];
    var minX = 1e9, maxX = -1e9;
    items.forEach(function (o) { if (o.x < minX) minX = o.x; if (o.x1 > maxX) maxX = o.x1; });
    var span = maxX - minX;
    if (span < 30) return [];
    var bins = Math.max(60, Math.round(span / 2)), cov = [], marked = [];
    for (k = 0; k < bins; k++) { cov.push(0); marked.push(false); }
    rows.forEach(function (r) {
      for (k = 0; k < bins; k++) marked[k] = false;
      r.items.forEach(function (o) {
        if (!o.s.replace(/\s+/g, "").length) return;
        var a = Math.floor((o.x - minX) / span * bins), b = Math.floor((o.x1 - minX) / span * bins);
        if (b < a) b = a;
        for (var q = a; q <= b && q < bins; q++) marked[q] = true;
      });
      for (k = 0; k < bins; k++) if (marked[k]) cov[k]++;
    });
    var limit = Math.max(1, Math.round(rows.length * 0.25));
    var minW = Math.max(9, pageWidth * 0.018), gutters = [], run = 0, start = 0;
    for (k = 0; k < bins; k++) {
      if (cov[k] <= limit) { if (!run) start = k; run++; }
      else if (run) {
        if (span * run / bins >= minW) {
          gutters.push({ x0: minX + span * start / bins, x1: minX + span * (start + run) / bins });
        }
        run = 0;
      }
    }
    return gutters;
  }

  function isTwoColumn(rows, gutter) {
    var mid = (gutter.x0 + gutter.x1) / 2, rl = 0, ll = 0, rc = 0, lc = 0;
    rows.forEach(function (r) {
      var rr = 0, l = 0, rn = 0, ln = 0;
      r.items.forEach(function (o) {
        if (!o.s.replace(/\s+/g, "").length) return;
        if (o.x + (o.x1 - o.x) / 2 >= mid) { rr++; rn += o.s.length; }
        else { l++; ln += o.s.length; }
      });
      if (rr) { rl++; rc += rn; }
      if (l) { ll++; lc += ln; }
    });
    return rl >= 6 && ll >= 6 && rc / rl >= 30 && lc / ll >= 30;
  }

  function cellsFor(items, edges) {
    var n = edges.length, buckets = [], i;
    for (i = 0; i < n; i++) buckets.push([]);
    items.forEach(function (it) {
      var c = it.x + (it.x1 - it.x) / 2, k = 0;
      for (var j = n - 1; j >= 0; j--) if (c >= edges[j]) { k = j; break; }
      buckets[k].push(it);
    });
    var cells = buckets.map(function (b) {
      if (!b.length) return null;
      var x0 = 1e9, x1 = -1e9;
      b.forEach(function (o) { if (o.x < x0) x0 = o.x; if (o.x1 > x1) x1 = o.x1; });
      var t = lineText(b).replace(/\s+/g, " ").trim();
      return t ? { t: t, x0: x0, x1: x1 } : null;
    });
    while (cells.length && !cells[cells.length - 1]) cells.pop();
    return cells.length ? cells : null;
  }

  /* Rebuild the reading order of one line of text.
     Two kinds of PDF show up in practice: ones that store one glyph per text item
     in visual (left to right) order, and ones that store whole phrases per item
     already in reading order. Tell them apart by how many items hold a single
     glyph, then walk the items in the matching direction. */
  var ARABIC_RE = /[\u0600-\u06FF\u0750-\u077F\uFB50-\uFDFF\uFE70-\uFEFF]/;
  /* Arabic-Indic digits are numbers, not letters: they must not be reversed */
  var ARABIC_LETTER_RE = /[\u0621-\u065F\u066A-\u06D3\u06D6-\u06FF\u0750-\u077F\uFB50-\uFDFF\uFE70-\uFEFF]/;
  var LATIN_RE = /[A-Za-z0-9\u0660-\u0669\u06F0-\u06F9@._+%:\/()\[\]-]/;

  var DIGIT_CH = /[0-9\u0660-\u0669\u06F0-\u06F9]/;
  var PUNCT_CH = /[.,:;!?()\[\]{}«»"'\/\\%\u066A-]/;
  /* a run that starts or ends with a digit must not be glued to the word next to it */
  function spaceNeeded(sofar, next) {
    if (!sofar || !next) return false;
    var a = sofar.charAt(sofar.length - 1), b = next.charAt(0);
    if (/\s/.test(a) || /\s/.test(b)) return false;
    if (DIGIT_CH.test(a) && DIGIT_CH.test(b)) return false;
    if ((a === "%" || a === "\u066A") && ARABIC_LETTER_RE.test(b)) return true;
    if (PUNCT_CH.test(a) || PUNCT_CH.test(b)) return false;
    if (/[A-Za-z0-9]/.test(a) && /[A-Za-z0-9]/.test(b)) return false;
    if (DIGIT_CH.test(a) || DIGIT_CH.test(b)) return true;
    /* Arabic next to Latin is always two words, never one split word */
    return (ARABIC_LETTER_RE.test(a) && /[A-Za-z]/.test(b)) || (/[A-Za-z]/.test(a) && ARABIC_LETTER_RE.test(b));
  }

  /* A full stop, a colon or a slash is often its own item sitting inside the
     span of the run it belongs to: put it back where it was drawn. */
  function mergeMarks(list, rtlLine) {
    list.forEach(function (o) {
      if (o.consumed) return;
      var mark = o.s.trim();
      if (!mark || !/^[.,;:!?\u061F\u060C\u061B%\u066A\/]+$/.test(mark)) return;
      var host = null, i2;
      for (i2 = 0; i2 < list.length; i2++) {
        var h = list[i2];
        if (h === o || h.consumed) continue;
        if (h.s.replace(/\s+/g, "").length < 3) continue;
        if (o.x >= h.x - 0.5 && o.x <= h.x1 + 0.5 && (h.x1 - h.x) > 4) { host = h; break; }
      }
      if (!host) return;
      if (!ARABIC_LETTER_RE.test(host.s)) {
        var frac = (o.x - host.x) / (host.x1 - host.x);
        var idx = Math.round(frac * host.s.length);
        if (idx < 0) idx = 0;
        if (idx > host.s.length) idx = host.s.length;
        if (host.s.charAt(idx) === " " || host.s.charAt(idx - 1) === " ") {
          var at = host.s.charAt(idx) === " " ? idx : idx - 1;
          host.s = host.s.slice(0, at) + mark + host.s.slice(at + 1);
        } else {
          host.s = host.s.slice(0, idx) + mark + host.s.slice(idx);
        }
      } else {
        host.s = rtlLine ? host.s + mark : mark + host.s;
      }
      o.consumed = true;
    });
    return list;
  }

  function lineText(items) {
    /* work on copies: the same items are read again for each table cell */
    items = items.map(function (o) { return { x: o.x, x1: o.x1, s: o.s }; });
    /* a zero-width space item is an artifact of the shaping, not a word gap:
       it used to cut a word in half ("م لاحظة") */
    items = items.filter(function (o) {
      return !/^[\s\u200B-\u200F]+$/.test(o.s) || Math.abs((o.x1 || o.x) - o.x) >= 1;
    });
    var i, arabicItems = [];
    for (i = 0; i < items.length; i++) if (ARABIC_LETTER_RE.test(items[i].s)) arabicItems.push(items[i]);

    if (!arabicItems.length) {
      mergeMarks(items, false);
      return items.filter(function (o) { return !o.consumed; })
        .sort(function (a, b) { return a.x - b.x; })
        .map(function (o) { return o.s; }).join("").normalize("NFKC");
    }

    var singles = 0, runs = 0;
    for (i = 0; i < arabicItems.length; i++) {
      if (arabicItems[i].s.replace(/\s+/g, "").length <= 1) singles++; else runs++;
    }
    var glyphPerItem = singles > runs && arabicItems.length >= 4;

    /* right-to-left text runs right to left, so the rightmost run is the first
       word; left-to-right text runs the other way */
    var joined = items.map(function (o) { return o.s; }).join(""), ar = 0, la = 0;
    for (var ci = 0; ci < joined.length; ci++) {
      var cc = joined.charAt(ci);
      if (ARABIC_LETTER_RE.test(cc)) ar++;
      else if (/[A-Za-z]/.test(cc)) la++;
    }
    var rtlLine = ar > la;
    var sorted = items.slice().sort(function (a, b) {
      return (glyphPerItem || rtlLine) ? b.x - a.x : a.x - b.x;
    });

    if (glyphPerItem) {
      /* glyphs that share a position (a lam-alef piece and its hamza, say) keep
         the order they were written in, which is the reverse of the line order */
      var g = 0;
      while (g < sorted.length) {
        var h = g + 1;
        while (h < sorted.length && Math.abs(sorted[h].x - sorted[g].x) < 0.6) h++;
        if (h - g > 1) {
          var chunk = sorted.slice(g, h).reverse();
          for (var q = 0; q < chunk.length; q++) sorted[g + q] = chunk[q];
        }
        g = h;
      }
    }

    /* a combining mark has no width of its own: it belongs to the letter whose
       box it sits on, and placing it by coordinates puts the tanween after the
       wrong letter ("صباًحا" instead of "صباحًا") */
    (function attachMarks(list) {
      var MARKCH = /^[\u064B-\u065F\u0670\u06D6-\u06ED]$/;
      list.forEach(function (o) {
        if (o.consumed || !o.s || !MARKCH.test(o.s.trim())) return;
        var cx = (o.x + (o.x1 === undefined ? o.x : o.x1)) / 2, best = null, bd = 1e9;
        list.forEach(function (b) {
          if (b === o || b.consumed || !b.s || MARKCH.test(b.s.trim())) return;
          var lo = Math.min(b.x, b.x1 === undefined ? b.x : b.x1) - 1;
          var hi = Math.max(b.x, b.x1 === undefined ? b.x : b.x1) + 1;
          var d = cx < lo ? lo - cx : (cx > hi ? cx - hi : 0);
          if (d < bd) { bd = d; best = b; }
        });
        if (best && bd <= 4) { best.s = best.s + o.s.trim(); o.consumed = true; }
      });
    })(sorted);

    /* a full stop, a colon or a slash is often its own item sitting inside the
       span of the run it belongs to; put it back where it was drawn */
    mergeMarks(sorted, rtlLine);

    var parts = sorted.filter(function (o) { return !o.consumed; }).map(function (o) { return o.s; });

    if (glyphPerItem || rtlLine) {
      /* Latin words and numbers inside a right-to-left line were walked
         backwards: "SpO2" arrives as "2" then "SpO" */
      var j = 0;
      while (j < parts.length) {
        if (!ARABIC_LETTER_RE.test(parts[j]) && LATIN_RE.test(parts[j])) {
          var k = j;
          while (k < parts.length && !ARABIC_LETTER_RE.test(parts[k]) && LATIN_RE.test(parts[k])) k++;
          var seg = parts.slice(j, k).reverse();
          for (var m = 0; m < seg.length; m++) parts[j + m] = seg[m];
          j = k;
        } else j++;
      }
    }

    var out;
    var wordLevel = runs > singles;
    /* the gap that matters is the empty space between two glyph boxes, not the
       distance between their origins: a wide letter pushes its origin far from
       the next one and used to be cut in half with a space */
    var live = sorted.filter(function (o) { return !o.consumed; });
    var ws = [];
    for (var wi = 0; wi < live.length; wi++) ws.push(Math.abs(live[wi].x1 - live[wi].x));
    ws.sort(function (a, b) { return a - b; });
    var medW = ws.length ? ws[Math.floor(ws.length / 2)] : 0;
    var hs = [];
    for (var hi = 0; hi < live.length; hi++) if (live[hi].h) hs.push(live[hi].h);
    hs.sort(function (a, b) { return a - b; });
    var medH = hs.length ? hs[Math.floor(hs.length / 2)] : 11;
    /* in glyph mode a word gap shows up as a gap of a few points, so the
       threshold follows the glyph width; when the items are whole words their
       own width says nothing about the space, so it follows the font height */
    var hasSpaceItems = false;
    for (var si = 0; si < live.length; si++) if (/^[\s\u200B-\u200F]+$/.test(live[si].s)) hasSpaceItems = true;
    /* a word gap in glyph mode is a few points wide, and so is the kerning
       between two shaped glyphs: only a strip as wide as a cell border may
       become a space there, and when the line draws its spaces as items even
       that is not needed */
    var boxThr = wordLevel ? Math.max(1.4, medH * 0.13)
      : (hasSpaceItems ? Infinity : Math.max(8.0, medW * 2.0));
    var MARKS = /[\u064B-\u065F\u0670\u0653-\u0656\u06D6-\u06ED]/;
    function boxSpace(prev, cur) {
      if (!prev || !cur) return false;
      if (MARKS.test(cur.s.charAt(0)) || MARKS.test(prev.s.slice(-1))) return false;
      var g = rtlLine ? (prev.x - cur.x1) : (cur.x - prev.x1);
      return g > boxThr;
    }
    if (glyphPerItem && wordLevel) {
      /* items are whole words drawn one after another with no space between
         them: put the space back where the boxes leave a real gap */
      var accW = live[0] ? live[0].s : "";
      for (var qw = 1; qw < live.length; qw++) {
        var needW = boxSpace(live[qw - 1], live[qw]) || spaceNeeded(accW, live[qw].s);
        accW += (needW ? " " : "") + live[qw].s;
      }
      out = accW;
    } else if (glyphPerItem) {
      /* one item per glyph: the space between words is the gap between the
         last glyph of one word and the first of the next */
      var acc = "";
      for (var t2 = 0; t2 < live.length; t2++) {
        var cur2 = live[t2], prev2 = t2 ? live[t2 - 1] : null;
        if (prev2) {
          var g2 = rtlLine ? (prev2.x - cur2.x1) : (cur2.x - prev2.x1);
          /* two numbers side by side ("٩٢ ١٤٥") are two readings, and the
             space between them is often just a gap: keep it even when the
             line draws its other spaces as items */
          var twoNums = /[0-9\u0660-\u0669\u06F0-\u06F9]$/.test(prev2.s) &&
            /^[0-9\u0660-\u0669\u06F0-\u06F9]/.test(cur2.s);
          var gapOk = hasSpaceItems ? (twoNums && g2 > 1.8) : (g2 > boxThr);
          if (gapOk && !/\s$/.test(acc)) acc += " ";
        }
        acc += cur2.s;
      }
      out = acc;
    }
    else {
      var accP = "";
      for (var q = 0; q < live.length; q++) {
        var piece = live[q].s;
        if (!q) { accP = piece; continue; }
        var need = spaceNeeded(accP, piece);
        if (!need && boxSpace(live[q - 1], live[q])) need = true;
        accP += (need ? " " : "") + piece;
      }
      out = accP || parts.join("");
    }
    out = out.normalize("NFKC");
    /* some fonts map a glyph to a control character; it is not a space and
       makes the text read letter by letter */
    out = out.replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/g, "");
    out = out.replace(/([^\s])\u2014/g, "$1 \u2014").replace(/\u2014([^\s])/g, "\u2014 $1");
    /* the percent sign is drawn before the full stop in right-to-left text */
    out = out.replace(/([0-9\u0660-\u0669])\.([\u066A%])/g, "$1$2.");
    /* two readings joined by a slash ("١٤٥/٩٢") are drawn with the second one
       first; put the pair back in the order it is read */
    out = out.replace(/([0-9\u0660-\u0669]+)\s+([0-9\u0660-\u0669]+)\s*\//g, "$2/$1");

    /* a lam-alef ligature is stored as two pieces with a space between them.
       Join only where the alef ends the word or the lam starts one, so a real
       word break like "كل ساعة" or "معدل التنفس" is left alone. */
    out = out.replace(/\u0644\s+([\u0627\u0623\u0625\u0622])(?=[\s\u060C\u061B.:\u061F!?()«»]|$)/g, "\u0644$1");
    out = out.replace(/(^|[\s\u060C\u061B.:\u061F!?()«»])\u0644\s+([\u0627\u0623\u0625\u0622])/g, "$1\u0644$2");
    out = out.replace(/(^|\s)\u0627\u0644\s+([\u0623\u0625\u0622])/g, "$1\u0627\u0644$2");
    out = out.replace(/\u0627([\u0623\u0625\u0622])\u0644/g, "\u0627\u0644$1");
    /* a bold heading sometimes arrives one glyph at a time, each carrying its
       own trailing space: "ت ق ر ي ر" is one word, not eight */
    var toks = out.split(/\s+/).filter(Boolean), merged = [], run = "";
    toks.forEach(function (t) {
      if (t.length === 1 && /[\u0621-\u064A]/.test(t)) { run += t; return; }
      if (run) { merged.push(run); run = ""; }
      merged.push(t);
    });
    if (run) merged.push(run);
    out = merged.join(" ");
    return out;
  }

  function esc(s) {
    return String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  }
  function isRtl(s) {
    var t = String(s);
    for (var i = 0; i < t.length; i++) {
      var c = t.charCodeAt(i);
      if ((c >= 0x0600 && c <= 0x06FF) || (c >= 0x0750 && c <= 0x077F) || (c >= 0xFB50 && c <= 0xFDFF) || (c >= 0xFE70 && c <= 0xFEFF)) return true;
      if ((c >= 0x41 && c <= 0x5A) || (c >= 0x61 && c <= 0x7A)) return false;
    }
    return false;
  }

  var CONTENT_TYPES_DOCX = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
    '</Types>';

  var RELS_DOCX = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
    '</Relationships>';

  /* Split a line into runs by direction: Arabic letters get a right-to-left
     run, Latin letters and digits a left-to-right one, so "120/80" and "SpO2"
     keep their order inside an Arabic sentence. Neutral characters stay with
     whatever run they are in. */
  function runSegments(text) {
    var segs = [], cur = "", curRtl = null, i;
    for (i = 0; i < text.length; i++) {
      var ch = text.charAt(i), r;
      if (ARABIC_LETTER_RE.test(ch)) r = true;
      else if (/[A-Za-z0-9\u0660-\u0669\u06F0-\u06F9]/.test(ch)) r = false;
      else r = curRtl;
      if (curRtl === null) curRtl = r;
      if (r !== null && r !== curRtl && cur) { segs.push({ t: cur, rtl: curRtl }); cur = ""; curRtl = r; }
      if (curRtl === null) curRtl = false;
      cur += ch;
    }
    if (cur) segs.push({ t: cur, rtl: !!curRtl });
    return segs.length ? segs : [{ t: text, rtl: false }];
  }

  function fontFor(arabic) {
    /* the memo PDFs use Noto Naskh Arabic; a Latin-only family in the docx is
       what made the words fall back to a different face */
    return arabic
      ? { latin: "Noto Naskh Arabic", cs: "Noto Naskh Arabic" }
      : { latin: "Times New Roman", cs: "Traditional Arabic" };
  }

  function runXml(t, st) {
    var rtl = isRtl(t);
    var f = fontFor(rtl || ARABIC_LETTER_RE.test(t));
    var rPr = '<w:rPr>' +
      (st.color && !/^0{6}$/i.test(st.color) ? '<w:color w:val="' + st.color + '"/>' : '') +
      (st.bold ? '<w:b/><w:bCs/>' : '') +
      (st.italic ? '<w:i/><w:iCs/>' : '') +
      (st.size ? '<w:sz w:val="' + st.size + '"/><w:szCs w:val="' + st.size + '"/>' : '') +
      (rtl ? '<w:rtl/>' : '<w:rtl w:val="0"/>') +
      '<w:rFonts w:ascii="' + f.latin + '" w:hAnsi="' + f.latin + '" w:cs="' + f.cs + '"/></w:rPr>';
    return '<w:r>' + rPr + '<w:t xml:space="preserve">' + esc(t) + '</w:t></w:r>';
  }

  function docxRuns(text, opts) {
    opts = opts || {};
    return runSegments(text).map(function (seg) {
      return runXml(seg.t, { bold: opts.bold, italic: opts.italic, size: opts.size, color: opts.color });
    }).join("");
  }

  /* The look of one line as the PDF drew it: the size and the weight of most
     of its characters. */
  function pageBodySize(pg) {
    var sizes = [];
    (pg.lines || []).forEach(function (l) {
      (l.items || []).forEach(function (o) { if (o.fs && o.s && o.s.trim()) sizes.push(o.fs); });
    });
    if (!sizes.length) return 11;
    sizes.sort(function (a, b) { return a - b; });
    return sizes[Math.floor(sizes.length / 2)];
  }

  function lineStyle(items, pageW, bodySize) {
    var sizes = [], bold = 0, ital = 0, n = 0, colors = {};
    (items || []).forEach(function (o) {
      if (!o.s || !o.s.replace(/\s+/g, "").length) return;
      n++;
      if (o.fs) sizes.push(o.fs);
      if (o.b) bold++;
      if (o.it) ital++;
      if (o.color && !/^0{6}$/.test(o.color)) colors[o.color] = (colors[o.color] || 0) + 1;
    });
    sizes.sort(function (a, b) { return a - b; });
    var size = sizes.length ? sizes[Math.floor(sizes.length / 2)] : 11;
    var big = bodySize && size > bodySize * 1.12;
    var best = null, bestN = 0;
    Object.keys(colors).forEach(function (c) { if (colors[c] > bestN) { best = c; bestN = colors[c]; } });
    return { size: Math.max(12, Math.min(96, Math.round(size * 2))), bold: big || (n && bold * 2 > n),
      italic: n && ital * 2 > n, color: best };
  }

  /* Runs inside one line: the text comes from the line builder, which knows
     where the spaces are, and each item's characters are located in that text
     so the run keeps the size, weight and colour it was drawn with. */
  function lineRuns(l, bodySize) {
    var text = l.text || "";
    /* a mark that was folded into its host item is not a separate piece of the
       line: counting it made the pieces miss the text and the whole line
       collapsed to one run, losing every colour inside it */
    var items = (l.items || []).filter(function (o) { return o.s && o.s.length && !o.consumed; });
    function one() {
      /* the pieces did not line up with the text, but the colours are still
         known per item: keep them rather than painting the whole line with the
         colour most of it happens to use */
      var live = (l.items || []).filter(function (o) { return o.s && o.s.length && !o.consumed; });
      var seen = {};
      live.forEach(function (o) { if (o.color) seen[o.color] = 1; });
      /* only worth it for a line built from a handful of runs: a line that
         arrives glyph by glyph already gets its text right elsewhere */
      var avgLen = 0;
      live.forEach(function (o) { avgLen += o.s.length; });
      avgLen = live.length ? avgLen / live.length : 0;
      if (Object.keys(seen).length >= 2 && live.length <= 14 && avgLen >= 1.6) {
        var ord = live.slice().sort(function (a, b) { return rtl ? b.x - a.x : a.x - b.x; });
        /* a full stop is drawn as its own piece at the other end of the line;
           it belongs at the end of the text, not at the front */
        var punct = [], body = [];
        ord.forEach(function (o) {
          if (/^[.,;:!?\u060C\u061B\u061F]+$/.test(o.s.trim())) punct.push(o); else body.push(o);
        });
        ord = body.concat(punct);
        var runs = [], cur = null;
        ord.forEach(function (o, oi) {
          var size = Math.max(12, Math.min(96, Math.round((o.fs || bodySize || 11) * 2)));
          var col = o.color || null;
          var prev = oi ? ord[oi - 1] : null;
          var gap = prev ? (rtl ? (prev.x - o.x1) : (o.x - prev.x1)) : 0;
          var piece = o.s.normalize("NFKC");
          if (prev && gap > 1.5 && !/\s$/.test(cur ? cur.t : "")) piece = " " + piece;
          if (cur && cur.color === col && cur.bold === !!o.b && Math.abs(cur.size - size) <= 1) cur.t += piece;
          else { cur = { t: piece, bold: !!o.b, italic: !!o.it, size: size, color: col }; runs.push(cur); }
        });
        if (runs.length >= 2) return runs;
      }
      var st = lineStyle(l.items, 0, bodySize);
      return [{ t: text, bold: st.bold, italic: st.italic, size: st.size, color: st.color }];
    }
    if (!items.length || !text.length) return one();
    var rtl = isRtl(text);
    var ordered = items.slice().sort(function (a, b) { return rtl ? b.x - a.x : a.x - b.x; });
    var joined = ordered.map(function (o) { return o.s; }).join("");
    var pos = [], ti = 0, ci = 0, miss = 0;
    while (ti < joined.length && ci < text.length) {
      if (text.charAt(ci) === joined.charAt(ti)) { pos[ti] = ci; ti++; ci++; }
      else if (/\s/.test(text.charAt(ci))) ci++;
      else { miss++; ci++; if (miss > 4) break; }
    }
    if (miss > 4 || ti < joined.length) return one();
    var out = [], cur = null, at = 0, prevTo = -1;
    ordered.forEach(function (o) {
      var len = o.s.length;
      var from = pos[at], to = pos[at + len - 1];
      at += len;
      if (from === undefined || to === undefined) return;
      /* the characters between the previous item and this one belong to no
         item at all: they are the spaces, and slicing each item on its own
         dropped them, gluing the words together */
      var between = prevTo >= 0 && from > prevTo + 1 ? text.slice(prevTo + 1, from) : "";
      prevTo = to;
      var piece = between + text.slice(from, to + 1);
      if (!piece) return;
      var size = Math.max(12, Math.min(96, Math.round((o.fs || bodySize || 11) * 2)));
      var bold = !!o.b, ital = !!o.it;
      if (cur && cur.bold === bold && cur.italic === ital && cur.color === o.color && Math.abs(cur.size - size) <= 1) {
        cur.t += piece;
      } else {
        cur = { t: piece, bold: bold, italic: ital, size: size, color: o.color };
        out.push(cur);
      }
    });
    if (!out.length) return one();
    var rebuilt = out.map(function (r) { return r.t; }).join("");
    if (rebuilt.replace(/\s+/g, "") !== text.replace(/\s+/g, "")) return one();
    return out;
  }

  function lineAlign(l, pageW, widest) {
    var rtl = isRtl(l.text);
    if (!l.items || !l.items.length) return rtl ? "right" : "left";
    var x0 = 1e9, x1 = -1e9;
    l.items.forEach(function (o) { if (o.x < x0) x0 = o.x; if (o.x1 > x1) x1 = o.x1; });
    var w = x1 - x0, page = pageW || 595;
    var off = Math.abs((x0 + x1) / 2 - page / 2);
    if (w < page * 0.65 && off < 22) return "center";
    if (widest && w > widest * 0.92) return "both";
    return rtl ? "right" : "left";
  }

  function docxParagraph(l, bodySize, align) {
    var text = l.text;
    var rtl = isRtl(text);
    /* a bullet can arrive as a normal bullet glyph or as the symbol font's
       private-use character (OpenSymbol and Wingdings do that) */
    /* the bullet can sit at either end: in right-to-left text the marker is
       drawn on the right, which the line builder reads last */
    var BUL = "[\\u2022\\u25CF\\u25AA\\u00B7\\u25E6\\uF0B7\\uF0A7\\uF0D8\\uF0FC]";
    var bullet = new RegExp("^" + BUL + "\\s*|\\s*" + BUL + "$").test(text);
    if (bullet) {
      text = text.replace(new RegExp("^[\\s\\u200E\\u200F]*" + BUL + "+[\\s\\u200E\\u200F]*"), "")
        .replace(new RegExp("[\\s\\u200E\\u200F]*" + BUL + "+[\\s\\u200E\\u200F]*$"), "");
    }
    /* the marker is written as a plain "•" instead of a numbered list: a list
       marker depends on numbering parts that some readers drop, and the PDF
       itself draws a literal bullet, so the text keeps it */
    if (!bullet && l.bullet) { bullet = true; }
    var pPr = '<w:pPr>' + (rtl ? '<w:bidi/>' : '') +
      '<w:spacing w:after="120" w:line="300" w:lineRule="auto"/>' +
      (align ? '<w:jc w:val="' + align + '"/>' : "") +
      '</w:pPr>';
    var runs = lineRuns(l, bodySize).map(function (r) {
      if (bullet) r = { t: r.t.replace(new RegExp(BUL, "g"), "").replace(/^[\s\u200E\u200F]+|[\s\u200E\u200F]+$/g, ""), bold: r.bold, italic: r.italic, size: r.size, color: r.color };
      return r.t ? runXml(r.t, r) : "";
    }).join("");
    /* the marker goes in as its own run, so it survives even when the line's
       own runs are rebuilt from the PDF text */
    var mark = bullet ? runXml("\u2022  ", { size: Math.round(bodySize * 2) }) : "";
    return '<w:p>' + pPr + mark + (runs || runXml(text, {})) + '</w:p>';
  }

  /* Where the lines of a page really are a table: three lines or more in a row
     whose cells start at the same right edges. A paragraph never does that. */
  function chunkEdges(l) {
    var items = dropWideSpaces((l.items || []).filter(function (o) { return o.s && o.s.length; }));
    if (!items.length) return [];
    var step = letterStep(items);
    /* the letter step says nothing once the items are whole words: the median
       gap is then the cell gap itself, which would raise the limit past every
       real border. A cell gap is a fixed strip of empty space, so cap it. */
    var limit = Math.max(9, Math.min(step * 3.2, 16));
    return lineChunks(items, limit).map(function (c) {
      return { x: c[0].x, x1: c[c.length - 1].x1, t: chunkText(c) };
    });
  }

  function tableGroups(pg) {
    var groups = [], cur = null;
    (pg.lines || []).forEach(function (l) {
      var e = chunkEdges(l);
      if (e.length < 2) { if (cur) { groups.push(cur); cur = null; } return; }
      /* cells line up on either edge: a header cell may be centred over a
         column whose body cells sit against the column's other side */
      var same = cur && cur.edges.length === e.length && e.every(function (c, k) {
        return Math.abs(c.x1 - cur.edges[k]) <= 10 || Math.abs(c.x - cur.lefts[k]) <= 10;
      });
      if (same) {
        cur.lines.push({ line: l, cells: e });
      } else {
        if (cur) groups.push(cur);
        cur = { edges: e.map(function (c) { return c.x1; }),
                lefts: e.map(function (c) { return c.x; }),
                lines: [{ line: l, cells: e }] };
      }
    });
    if (cur) groups.push(cur);
    return groups.filter(function (g) {
      if (g.lines.length < 3) return false;
      var n = g.edges.length;
      var allCellsOk = g.lines.every(function (x) {
        return x.cells.length === n && x.cells.every(function (c) {
          /* a numeric cell is often only two characters wide ("88"), so the
             cells are not required to be long: the column shapes and the
             numeric column below are what tell a table from a paragraph */
          return c.t && c.t.replace(/\s+/g, "").length >= 1;
        });
      });
      if (!allCellsOk) return false;
      /* a real table has a numeric column: a paragraph never does */
      var numericCols = 0;
      for (var k = 0; k < n; k++) {
        var nums = 0, tot = 0;
        g.lines.forEach(function (x) {
          var c = x.cells[k];
          if (!c || !c.t) return;
          tot++;
          if (/^[\d\u0660-\u0669\u06F0-\u06F9\s\/.%\u066A:-]+$/.test(c.t)) nums++;
        });
        if (tot && nums / tot >= 0.6) numericCols++;
      }
      return numericCols >= 1 && n >= 3;
    });
  }

  var TBL_PR = '<w:tblPr><w:tblW w:w="5000" w:type="pct"/>' +
    '<w:tblBorders><w:top w:val="single" w:sz="4" w:color="BFBFBF"/><w:left w:val="single" w:sz="4" w:color="BFBFBF"/>' +
    '<w:bottom w:val="single" w:sz="4" w:color="BFBFBF"/><w:right w:val="single" w:sz="4" w:color="BFBFBF"/>' +
    '<w:insideH w:val="single" w:sz="4" w:color="BFBFBF"/><w:insideV w:val="single" w:sz="4" w:color="BFBFBF"/></w:tblBorders>' +
    '<w:tblLayout w:type="fixed"/><w:tblCellMar><w:top w:w="40" w:type="dxa"/><w:bottom w:w="40" w:type="dxa"/>' +
    '<w:left w:w="90" w:type="dxa"/><w:right w:w="90" w:type="dxa"/></w:tblCellMar></w:tblPr>';

  function docxCell(text, w, st) {
    var rtl = isRtl(text);
    var pPr = '<w:pPr>' + (rtl ? '<w:bidi/>' : '') +
      '<w:spacing w:after="0" w:line="260" w:lineRule="auto"/>' +
      '<w:jc w:val="' + (rtl ? "right" : "left") + '"/></w:pPr>';
    var run = text ? docxRuns(text, { size: st.size, bold: st.bold, italic: st.italic, color: st.color }) : '';
    return '<w:tc><w:tcPr><w:tcW w:w="' + w + '" w:type="dxa"/></w:tcPr><w:p>' + pPr + run + '</w:p></w:tc>';
  }

  function docxTable(group, bodySize) {
    var n = group.edges.length;
    var each = Math.round(9638 / n);
    var widths = [], k;
    for (k = 0; k < n; k++) widths.push(each);
    var rtlTable = isRtl((group.lines[0].line.text || ""));
    var rows = group.lines.map(function (row) {
      var tds = "";
      var st = lineStyle(row.line.items, 0, bodySize);
      var cells = row.cells.slice();
      if (rtlTable) cells.reverse();
      for (var j = 0; j < n; j++) {
        tds += docxCell(cells[j] ? cells[j].t : "", widths[j], st);
      }
      return '<w:tr>' + tds + '</w:tr>';
    }).join("");
    var grid = widths.map(function (w) { return '<w:gridCol w:w="' + w + '"/>'; }).join("");
    return '<w:tbl>' + TBL_PR + '<w:tblGrid>' + grid + '</w:tblGrid>' + rows + '</w:tbl>' +
      '<w:p><w:pPr><w:spacing w:after="120"/></w:pPr></w:p>';
  }

  function docxSignatures(l, bodySize) {
    var e = chunkEdges(l);
    if (e.length !== 2) return null;
    if (!e.every(function (c) { return c.t && c.t.length > 2 && c.t.length < 60; })) return null;
    var gap = Math.abs(e[0].x1 - e[1].x1);
    if (gap < 60) return null;
    var st = lineStyle(l.items, 0, bodySize);
    var order = e.slice().sort(function (a, b) { return b.x1 - a.x1; });
    var cells = order.map(function (c) {
      return '<w:tc><w:tcPr><w:tcW w:w="4819" w:type="dxa"/></w:tcPr>' +
        '<w:p><w:pPr><w:bidi/><w:jc w:val="center"/></w:pPr>' +
        docxRuns(c.t, { size: st.size, bold: st.bold }) + '</w:p></w:tc>';
    }).join("");
    return '<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/><w:tblLayout w:type="fixed"/></w:tblPr>' +
      '<w:tblGrid><w:gridCol w:w="4819"/><w:gridCol w:w="4819"/></w:tblGrid>' +
      '<w:tr>' + cells + '</w:tr></w:tbl><w:p><w:pPr><w:spacing w:after="120"/></w:pPr></w:p>';
  }

  function docxBlocks(pg, images, ridFor) {
    var blocks = [];
    var bodySize = pageBodySize(pg);
    var widest = 0;
    (pg.lines || []).forEach(function (l) {
      var x0 = 1e9, x1 = -1e9;
      (l.items || []).forEach(function (o) { if (o.x < x0) x0 = o.x; if (o.x1 > x1) x1 = o.x1; });
      if (x1 > x0) widest = Math.max(widest, x1 - x0);
    });
    var groups = tableGroups(pg);
    var inTable = {};
    groups.forEach(function (g) {
      g.lines.forEach(function (row) {
        for (var i = 0; i < pg.lines.length; i++) if (pg.lines[i] === row.line) inTable[i] = true;
      });
    });
    var pending = (images || []).slice().sort(function (a, b) { return a.y - b.y; });
    var imgId = 1;
    var gi = 0;
    pg.lines.forEach(function (l, i) {
      if (groups[gi] && groups[gi].lines[0].line === l) {
        blocks.push(docxTable(groups[gi], bodySize));
        gi++;
        return;
      }
      if (inTable[i]) return;
      var sig = docxSignatures(l, bodySize);
      if (sig) { blocks.push(sig); return; }
      while (pending.length && l.items && l.items.length && l.items[0].y <= pending[0].y) {
        var im = pending.shift();
        blocks.push(docxImage(im, ridFor(im), imgId++, imageAlign(im, pg.width)));
      }
      blocks.push(docxParagraph(l, bodySize, lineAlign(l, pg.width, widest)));
    });
    while (pending.length) {
      var rest = pending.shift();
      blocks.push(docxImage(rest, ridFor(rest), imgId++, imageAlign(rest, pg.width)));
    }
    return blocks;
  }

  /* Images on a page, with the place the PDF drew them: the operator list
     carries a transform around every painted image, and the image data comes
     from the page's object store. */
  function extractImages(file, maxPages) {
    return Promise.all([pdfjs(), readBytes(file)]).then(function (r) {
      var lib = r[0], OPS = lib.OPS;
      return lib.getDocument({ data: r[1] }).promise.then(function (doc) {
        var out = [], chain = Promise.resolve(), total = Math.min(doc.numPages, maxPages || 60);
        for (var i = 1; i <= total; i++) (function (n) {
          chain = chain.then(function () {
            return doc.getPage(n).then(function (pg) {
              var vp = pg.getViewport({ scale: 1 });
              return pg.getOperatorList().then(function (ops) {
                var found = [], waits = [];
                var stack = [], ctm = [1, 0, 0, 1, 0, 0];
                function mul(m, t) {
                  return [m[0] * t[0] + m[2] * t[1], m[1] * t[0] + m[3] * t[1],
                    m[0] * t[2] + m[2] * t[3], m[1] * t[2] + m[3] * t[3],
                    m[0] * t[4] + m[2] * t[5] + m[4], m[1] * t[4] + m[3] * t[5] + m[5]];
                }
                for (var k = 0; k < ops.fnArray.length; k++) {
                  var fn = ops.fnArray[k], args = ops.argsArray[k];
                  if (fn === OPS.save) stack.push(ctm.slice());
                  else if (fn === OPS.restore) ctm = stack.pop() || [1, 0, 0, 1, 0, 0];
                  else if (fn === OPS.transform) ctm = mul(ctm, args);
                  else if (fn === OPS.paintImageXObject || fn === OPS.paintJpegXObject) {
                    var name = args[0];
                    var m = ctm.slice();
                    var w = Math.hypot(m[0], m[1]), h = Math.hypot(m[2], m[3]);
                    /* line positions are measured from the bottom of the page */
                    var x = m[4], y = m[5] + h;
                    if (w < 6 || h < 6) continue;
                    found.push({ name: name, x: x, y: y, w: w, h: h, page: n });
                  }
                }
                found.forEach(function (im) {
                  waits.push(new Promise(function (resolve) {
                    var done = false;
                    function take(img) {
                      if (done || !img || !img.width) return resolve();
                      done = true;
                      try {
                        var cv = document.createElement("canvas");
                        cv.width = img.width; cv.height = img.height;
                        var ctx = cv.getContext("2d");
                        if (img.bitmap) {
                          ctx.drawImage(img.bitmap, 0, 0);
                        } else if (img.data && img.data.length) {
                          var id = ctx.createImageData(img.width, img.height);
                          id.data.set(img.data);
                          ctx.putImageData(id, 0, 0);
                        } else return resolve();
                        im.dataUrl = cv.toDataURL("image/png");
                      } catch (e) { return resolve(); }
                      resolve();
                    }
                    try {
                      var got = pg.objs.get(im.name);
                      if (got) return take(got);
                      pg.objs.get(im.name, take);
                      setTimeout(function () { if (!done) resolve(); }, 3000);
                    } catch (e) { resolve(); }
                  }));
                });
                return Promise.all(waits).then(function () {
                  out.push({ page: n, images: found.filter(function (im) { return im.dataUrl; }) });
                });
              });
            });
          });
        })(i);
        return chain.then(function () { return out; });
      });
    });
  }

  var IMG_NS = ' xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"' +
    ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"' +
    ' xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"';

  /* the picture keeps the side of the page it was drawn on */
  function imageAlign(im, pageW) {
    var page = pageW || 595;
    if (im.x + im.w / 2 < page * 0.4) return "left";
    if (im.x + im.w / 2 > page * 0.6) return "right";
    return "center";
  }

  function docxImage(im, rid, id, align) {
    var cx = Math.round(im.w * 12700), cy = Math.round(im.h * 12700);
    return '<w:p><w:pPr><w:jc w:val="' + (align || "center") + '"/></w:pPr><w:r><w:drawing>' +
      '<wp:inline distT="0" distB="0" distL="0" distR="0"' + IMG_NS + '>' +
      '<wp:extent cx="' + cx + '" cy="' + cy + '"/><wp:docPr id="' + id + '" name="صورة' + id + '"/>' +
      '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
      '<pic:pic><pic:nvPicPr><pic:cNvPr id="' + id + '" name="صورة' + id + '"/><pic:cNvPicPr/></pic:nvPicPr>' +
      '<pic:blipFill><a:blip r:embed="' + rid + '"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
      '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + cx + '" cy="' + cy + '"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>' +
      '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';
  }

  function toDocx(file) {
    return Promise.all([extractPages(file), zipLib(), extractImages(file).catch(function () { return []; })]).then(function (r) {
      var pages = r[0].filter(function (pg) {
        return pg.lines.some(function (l) { return l.text.replace(/\s+/g, "").length; });
      }), JSZip = r[1], images = r[2] || [];
      if (!pages.length) return Promise.reject(new Error("empty_file"));
      /* the page number belongs in the footer, not as a line of the page */
      var media = [], rels = [], imgSeq = 0;
      function ridFor(im) {
        imgSeq++;
        var name = "image" + imgSeq + ".png";
        media.push({ name: name, dataUrl: im.dataUrl });
        var rid = "rIdImg" + imgSeq;
        rels.push('<Relationship Id="' + rid + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/' + name + '"/>');
        return rid;
      }
      var body = pages.map(function (pg, pi) {
        var imgs = (images[pi] && images[pi].images) || [];
        return docxBlocks(pg, imgs, ridFor).join("");
      }).join('<w:p><w:r><w:br w:type="page"/></w:r></w:p>');
      var xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"' +
        ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>' +
        body + '<w:sectPr>' +
        '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134"/>' +
        '</w:sectPr></w:body></w:document>';
      var zip = new JSZip();
      zip.file("[Content_Types].xml", CONTENT_TYPES_DOCX.replace('</Types>',
        '<Default Extension="png" ContentType="image/png"/>' +
        '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>' +
        '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/></Types>'));
      zip.file("_rels/.rels", RELS_DOCX);
      zip.file("word/_rels/document.xml.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rIdFooter1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>' +
        '<Relationship Id="rIdNum1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>' +
        rels.join("") +
        '</Relationships>');
      media.forEach(function (m) {
        zip.file("word/media/" + m.name, m.dataUrl.split(",")[1], { base64: true });
      });
      zip.file("word/numbering.xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
        '<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="hybridMultilevel"/>' +
        '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="\u2022"/>' +
        '<w:lvlJc w:val="right"/><w:pPr><w:ind w:right="360" w:hanging="360"/></w:pPr>' +
        '<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/></w:rPr></w:lvl>' +
        '</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>');
      zip.file("word/footer1.xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
        '<w:p><w:pPr><w:bidi/><w:jc w:val="center"/></w:pPr>' +
        '<w:r><w:rPr><w:sz w:val="18"/><w:rFonts w:ascii="Noto Naskh Arabic" w:hAnsi="Noto Naskh Arabic" w:cs="Noto Naskh Arabic"/></w:rPr>' +
        '<w:t xml:space="preserve">صفحة </w:t></w:r>' +
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
        '<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>' +
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
        '<w:r><w:t>1</w:t></w:r>' +
        '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:ftr>');
      zip.file("word/document.xml", xml);
      return zip.generateAsync({ type: "blob", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" });
    }).then(function (blob) {
      return [{ blob: blob, name: (file.name || "file").replace(/\.[^.]+$/, "") + ".docx" }];
    });
  }

  var CONTENT_TYPES_XLSX = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
    '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
    '</Types>';

  var RELS_XLSX = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
    '</Relationships>';

  var WB_XLSX = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    '<sheets><sheet name="ورقة1" sheetId="1" r:id="rId1"/></sheets></workbook>';

  var WB_RELS = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
    '</Relationships>';

  var STYLES_XLSX = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
    '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
    '<borders count="2"><border/>' +
    '<border><left style="thin"><color rgb="FFBFBFBF"/></left><right style="thin"><color rgb="FFBFBFBF"/></right>' +
    '<top style="thin"><color rgb="FFBFBFBF"/></top><bottom style="thin"><color rgb="FFBFBFBF"/></bottom></border></borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    '<cellXfs count="6">' +
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1">' +
    '<alignment horizontal="right" wrapText="1" vertical="top" readingOrder="2"/></xf>' +
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1">' +
    '<alignment horizontal="left" wrapText="1" vertical="top" readingOrder="1"/></xf>' +
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyAlignment="1" applyBorder="1">' +
    '<alignment horizontal="right" wrapText="1" vertical="center" readingOrder="2"/></xf>' +
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyAlignment="1" applyBorder="1">' +
    '<alignment horizontal="left" wrapText="1" vertical="center" readingOrder="1"/></xf>' +
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyAlignment="1" applyBorder="1">' +
    '<alignment horizontal="right" vertical="center"/></xf>' +
    '</cellXfs>' +
    '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
    '</styleSheet>';

  function colName(i) {
    var s = "", n = i + 1;
    while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
    return s;
  }

  /* numbers and percent signs inside an Arabic cell need a direction mark on
     each side, otherwise the cell renderer flips them */
  function markNumbers(text) {
    if (!ARABIC_LETTER_RE.test(text)) return text;
    return text.replace(/([0-9][0-9.,\/:]*[%]?)/g, "\u200E$1\u200E");
  }

  /* Columns for a sheet: where word groups keep starting on several lines.
     Runs are first merged into groups by their gaps, so a PDF that hands back
     one glyph at a time still produces words and columns, not letters. */
  function lineSegments(items) {
    var sorted = items.slice().sort(function (a, b) { return a.x - b.x; });
    var segs = [], cur = null;
    sorted.forEach(function (o) {
      if (!o.s.length) return;
      if (!cur) { cur = [o]; return; }
      var prev = cur[cur.length - 1];
      var gap = o.x - prev.x1;
      var limit = Math.max(1.6, Math.min(6, (prev.h || 10) * 0.28));
      if (gap <= limit) cur.push(o);
      else { segs.push(cur); cur = [o]; }
    });
    if (cur) segs.push(cur);
    return segs;
  }

  function pageColumns(lines) {
    var starts = [];
    lines.forEach(function (l) {
      lineSegments(l.items || []).forEach(function (seg) {
        if (!lineText(seg).replace(/\s+/g, "").length) return;
        starts.push(seg[0].x);
      });
    });
    if (starts.length < 3) return [];
    starts.sort(function (a, b) { return a - b; });
    var clusters = [];
    starts.forEach(function (x) {
      var last = clusters[clusters.length - 1];
      if (last && x - last.sum / last.n < 22) { last.sum += x; last.n++; }
      else clusters.push({ sum: x, n: 1 });
    });
    var need = Math.max(2, Math.round(lines.length * 0.3));
    return clusters.filter(function (c) { return c.n >= need; }).map(function (c) { return c.sum / c.n; });
  }

  /* A cell border is often drawn as one very wide space item, not as an empty
     strip: the space bridges the gap, so the box gap reads as zero and the
     whole row looks like one long word. Drop those bridges before measuring. */
  function dropWideSpaces(items) {
    return items.filter(function (o) {
      if (!o || !o.s) return false;
      if (o.s.replace(/[\s\u200B-\u200F\uFEFF]/g, "").length) return true;
      return Math.abs((o.x1 || o.x) - o.x) <= 5;
    });
  }

  /* merge neighbouring glyph runs into words, then into cells */
  function lineChunks(items, limit) {
    items = dropWideSpaces(items);
    var sorted = items.slice().sort(function (a, b) { return a.x - b.x; });
    var chunks = [], cur = [];
    sorted.forEach(function (o) {
      if (!cur.length) { cur.push(o); return; }
      if (o.x - cur[cur.length - 1].x1 >= limit) { chunks.push(cur); cur = [o]; } else cur.push(o);
    });
    if (cur.length) chunks.push(cur);
    return chunks;
  }

  function chunkText(c) {
    return lineText(c).replace(/\s+/g, " ").trim();
  }

  function letterStep(items) {
    var xs = items.map(function (o) { return o.x; }).sort(function (a, b) { return a - b; });
    var gaps = [];
    for (var i = 1; i < xs.length; i++) { var g = xs[i] - xs[i - 1]; if (g > 0.5) gaps.push(g); }
    if (!gaps.length) return 0;
    gaps.sort(function (a, b) { return a - b; });
    return gaps[Math.floor(gaps.length / 2)];
  }

  function cellLike(t) {
    if (!t) return false;
    if (t.length >= 4 || /\s/.test(t)) return true;
    return /^[\d\u0660-\u0669\u06F0-\u06F9\/.%\u066A-]+$/.test(t);
  }

  function colIndexFor(x, cols) {
    var idx = 0;
    for (var c = 0; c < cols.length; c++) {
      var lo = c === 0 ? cols[0] - 14 : (cols[c - 1] + cols[c]) / 2;
      if (x >= lo) idx = c;
    }
    return idx;
  }

  function rowFromItems(line, cols, rtl) {
    /* a row is split at the gaps a reader would call cell borders: a wide
       empty strip inside the line. A normal paragraph has no such strip, so
       it stays one cell instead of leaking into the other columns. */
    var items = dropWideSpaces(line.items || []).sort(function (a, b) { return a.x - b.x; });
    var chunks = [], cur = [];
    items.forEach(function (o) {
      if (!o.s.length) return;
      if (!cur.length) { cur.push(o); return; }
      var prev = cur[cur.length - 1];
      var gap = o.x - prev.x1;
      var startsDigit = /^[0-9\u0660-\u0669\u06F0-\u06F9%]/.test(o.s.trim());
      if (gap >= 12 || (gap >= 5.5 && startsDigit)) { chunks.push(cur); cur = [o]; }
      else cur.push(o);
    });
    if (cur.length) chunks.push(cur);
    if (chunks.length < 2) return null;
    /* every piece has to look like a cell a reader would recognise: a word of
       four letters or more, a short phrase, or a number. Two-letter halves of
       one word mean the line is ordinary text, not a table row. */
    var texts = chunks.map(function (c) {
      return lineText(c).replace(/\s+/g, " ").trim();
    });
    if (!texts.every(cellLike)) return null;
    var cells = [];
    for (var i = 0; i < cols.length; i++) cells.push("");
    /* a row that splits into exactly as many pieces as the table has columns
       lines up with them one for one, even when a header cell starts a little
       to the left of the body cells under it */
    /* pieces line up with the columns in order: a row with fewer pieces than
       the table has columns leaves the last ones empty instead of pushing its
       text into a column further along */
    var inOrder = chunks.length <= cols.length;
    chunks.forEach(function (ch, ci) {
      var txt = lineText(ch).replace(/\s+/g, " ").trim();
      if (!txt) return;
      var idx = 0, best = Infinity;
      if (inOrder) idx = ci;
      else {
        for (var c = 0; c < cols.length; c++) {
          var d = Math.abs(ch[0].x - cols[c]);
          if (d < best) { best = d; idx = c; }
        }
      }
      cells[idx] = cells[idx] ? cells[idx] + " " + txt : txt;
    });
    var filled = 0;
    cells.forEach(function (c) { if (c) filled++; });
    if (filled < 2) return null;
    if (rtl) cells.reverse();
    return cells;
  }

  function toXlsx(file) {
    return Promise.all([extractPages(file), zipLib()]).then(function (r) {
      var pages = r[0].filter(function (pg) {
        return pg.lines.some(function (l) { return l.text.replace(/\s+/g, "").length; });
      }), JSZip = r[1];
      if (!pages.length) return Promise.reject(new Error("empty_file"));
      var rows = [], maxCol = 1, rowTable = [], colPts = [];
      var allText = pages.map(function (pg) {
        return pg.lines.map(function (l) { return l.text; }).join(" ");
      }).join(" ");
      var arabicCount = (allText.match(/[\u0600-\u06FF]/g) || []).length;
      var latinCount = (allText.match(/[A-Za-z]/g) || []).length;
      var rtlPage = arabicCount > latinCount;
      pages.forEach(function (pg, i) {
        /* no page-number row: the sheet mirrors the page, it does not label it */
        var cols = pageColumns(pg.lines);
        /* the column boundaries the PDF draws give the real column widths,
           which is what makes the sheet look like the original */
        for (var cw = 0; cw < cols.length; cw++) {
          var right = cw + 1 < cols.length ? cols[cw + 1] : (pg.width - 40);
          var span = Math.abs(right - cols[cw]);
          if (span > 6) colPts.push(span);
        }
        pg.lines.forEach(function (l) {
          var cells = cols.length >= 2 ? rowFromItems(l, cols, rtlPage) : null;
          var fromTable = !!cells;
          if (!cells) {
            var filled = 0;
            if (l.cells) l.cells.forEach(function (c) { if (c && c.t) filled++; });
            if (l.cells && filled >= 2) {
              fromTable = true;
              var mapped = l.cells.map(function (c) { return c ? c.t : ""; });
              var real = mapped.filter(Boolean).every(cellLike);
              if (real) {
                cells = mapped;
                while (cells.length && cells[cells.length - 1] === "") cells.pop();
              } else {
                cells = [l.text];
              }
            } else {
              cells = [l.text];
            }
          }
          if (cells.length > maxCol) maxCol = cells.length;
          rows.push(cells);
          rowTable.push(fromTable);
        });
      });

      /* a row that starts with empty cells is a table row whose columns were
         counted from a wider line: move it back to the first column */
      rows = rows.map(function (row) {
        var first = -1;
        for (var i2 = 0; i2 < row.length; i2++) if (row[i2] && String(row[i2]).trim()) { first = i2; break; }
        if (first > 0) return row.slice(first);
        return row;
      });

      /* a column no row ever fills is a stray gap, not a column */
      var colUsed = [];
      rows.forEach(function (row) {
        row.forEach(function (t, i) { if (t && String(t).trim()) colUsed[i] = true; });
      });
      if (colUsed.filter(Boolean).length > 1) {
        var keep = [];
        for (var ci = 0; ci < maxCol; ci++) if (colUsed[ci]) keep.push(ci);
        rows = rows.map(function (row) {
          return keep.map(function (ci) { return row[ci] || ""; });
        });
        maxCol = keep.length;
      }

      var widths = [];
      for (var c = 0; c < maxCol; c++) {
        var w = 9;
        rows.forEach(function (row) {
          var t = row[c];
          if (t && t.length + 2 > w) w = t.length + 2;
        });
        widths.push(Math.min(44, w));
      }
      var arabicChars = 0, latinChars = 0;
      rows.forEach(function (row) {
        row.forEach(function (t) {
          if (!t) return;
          for (var q = 0; q < t.length; q++) {
            if (ARABIC_LETTER_RE.test(t.charAt(q))) arabicChars++;
            else if (/[A-Za-z]/.test(t.charAt(q))) latinChars++;
          }
        });
      });
      var rtlSheet = arabicChars > latinChars;

      /* when the page told us how wide each column really is, use that: an
         Excel width unit is about 5.25 points of the printed page */
      if (colPts.length >= widths.length) {
        for (var wq = 0; wq < widths.length; wq++) {
          var pt = colPts[wq] || 60;
          widths[wq] = Math.max(8, Math.min(60, Math.round(pt / 5.25)));
        }
      }
      var colsXml = widths.map(function (w, i) {
        return '<col min="' + (i + 1) + '" max="' + (i + 1) + '" width="' + w + '" customWidth="1"/>';
      }).join("");

      var merges = [];
      rows.forEach(function (cells, ri) {
        var filled = cells.filter(function (c) { return c && String(c).trim(); }).length;
        var nextTable = !!rowTable[ri + 1];
        /* a line of ordinary text is one cell in the sheet: let it run across
           the whole width so the sheet reads like the page it came from */
        if (filled === 1 && maxCol > 1) {
          merges.push('<mergeCell ref="A' + (ri + 1) + ':' + colName(maxCol - 1) + (ri + 1) + '"/>');
        }
      });
      var rowsXml = rows.map(function (cells, ri) {
        var inTable = !!rowTable[ri];
        var cs = cells.map(function (c, ci) {
          if (!c) return "";
          var arabic = ARABIC_LETTER_RE.test(c);
          var digits = String(c).replace(/[\u0660-\u0669]/g, function (d) { return String(d.charCodeAt(0) - 0x0660); })
            .replace(/[\u06F0-\u06F9]/g, function (d) { return String(d.charCodeAt(0) - 0x06F0); });
          var num = /^-?[0-9]+(\.[0-9]+)?$/.test(digits.replace(/\s+/g, ""));
          if (num && inTable) {
            return '<c r="' + colName(ci) + (ri + 1) + '" s="5"><v>' + digits.replace(/\s+/g, "") + '</v></c>';
          }
          var st = arabic ? (inTable ? "3" : "1") : (inTable ? "4" : "2");
          return '<c r="' + colName(ci) + (ri + 1) + '" s="' + st + '" t="inlineStr"><is><t xml:space="preserve">' + esc(markNumbers(c)) + '</t></is></c>';
        }).join("");
        var lines = 1;
        cells.forEach(function (c, ci) {
          if (!c) return;
          var w = widths[ci] || 10;
          var per = Math.max(8, Math.floor((w - 2) * 1.05));
          var n = Math.ceil(c.length / per);
          if (n > lines) lines = n;
        });
        var ht = Math.min(409, Math.max(18, lines * 15 + 5));
        return '<row r="' + (ri + 1) + '" ht="' + ht + '" customHeight="1">' + cs + '</row>';
      }).join("");

      var sheet = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
        '<sheetViews><sheetView' + (rtlSheet ? ' rightToLeft="1"' : '') + ' workbookViewId="0"/></sheetViews>' +
        '<sheetFormatPr defaultRowHeight="18"/>' +
        '<cols>' + colsXml + '</cols>' +
        '<sheetData>' + rowsXml + '</sheetData>' +
        (merges.length ? '<mergeCells count="' + merges.length + '">' + merges.join("") + '</mergeCells>' : '') +
        '</worksheet>';
      var zip = new JSZip();
      zip.file("[Content_Types].xml", CONTENT_TYPES_XLSX);
      zip.file("_rels/.rels", RELS_XLSX);
      zip.file("xl/workbook.xml", WB_XLSX);
      zip.file("xl/_rels/workbook.xml.rels", WB_RELS);
      zip.file("xl/styles.xml", STYLES_XLSX);
      zip.file("xl/worksheets/sheet1.xml", sheet);
      return zip.generateAsync({ type: "blob", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
    }).then(function (blob) {
      return [{ blob: blob, name: (file.name || "file").replace(/\.[^.]+$/, "") + ".xlsx" }];
    });
  }


  /* ---------- PowerPoint: each PDF page becomes a slide image ---------- */
  var EMU = 12700; /* one point in EMU */

  var CT_PPTX_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Default Extension="jpg" ContentType="image/jpeg"/>' +
    '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>' +
    '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>' +
    '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>' +
    '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>';

  function slideOverrides(n) {
    var out = "";
    for (var i = 1; i <= n; i++) {
      out += '<Override PartName="/ppt/slides/slide' + i + '.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>';
    }
    return out;
  }

  var THEME_PPTX = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="pEdf">' +
    '<a:themeElements>' +
    '<a:clrScheme name="pEdf"><a:dk1><a:srgbClr val="141416"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>' +
    '<a:dk2><a:srgbClr val="96100F"/></a:dk2><a:lt2><a:srgbClr val="FBECEB"/></a:lt2>' +
    '<a:accent1><a:srgbClr val="C2181B"/></a:accent1><a:accent2><a:srgbClr val="141416"/></a:accent2>' +
    '<a:accent3><a:srgbClr val="65636A"/></a:accent3><a:accent4><a:srgbClr val="96100F"/></a:accent4>' +
    '<a:accent5><a:srgbClr val="E6E1E0"/></a:accent5><a:accent6><a:srgbClr val="C2181B"/></a:accent6>' +
    '<a:hlink><a:srgbClr val="C2181B"/></a:hlink><a:folHlink><a:srgbClr val="96100F"/></a:folHlink></a:clrScheme>' +
    '<a:fontScheme name="pEdf"><a:majorFont><a:latin typeface="Calibri"/><a:cs typeface="Arial"/></a:majorFont>' +
    '<a:minorFont><a:latin typeface="Calibri"/><a:cs typeface="Arial"/></a:minorFont></a:fontScheme>' +
    '<a:fmtScheme name="pEdf"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>' +
    '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>' +
    '<a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>' +
    '<a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>' +
    '<a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>' +
    '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle>' +
    '<a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>' +
    '<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>' +
    '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>' +
    '</a:fmtScheme></a:themeElements></a:theme>';

  function picSlide(cx, cy, ox, oy) {
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">' +
      '<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
      '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>' +
      '<p:pic><p:nvPicPr><p:cNvPr id="2" name="page"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>' +
      '<p:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>' +
      '<p:spPr><a:xfrm><a:off x="' + ox + '" y="' + oy + '"/><a:ext cx="' + cx + '" cy="' + cy + '"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>' +
      '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>';
  }

  function renderPageImages(file) {
    return Promise.all([pdfjs(), readBytes(file), extractImages(file, 60).catch(function () { return []; })]).then(function (r) {
      var lib = r[0], bytes = r[1], pageImgs = r[2] || [];
      return lib.getDocument({ data: bytes }).promise.then(function (doc) {
        var total = Math.min(doc.numPages, 200);
        var out = [], chain = Promise.resolve();
        for (var i = 1; i <= total; i++) (function (n) {
          chain = chain.then(function () {
            return doc.getPage(n).then(function (pg) {
              var base = pg.getViewport({ scale: 1 });
              var scale = Math.min(2, Math.max(1, 1700 / Math.max(base.width, base.height)));
              var vp = pg.getViewport({ scale: scale });
              var canvas = document.createElement("canvas");
              canvas.width = Math.round(vp.width); canvas.height = Math.round(vp.height);
              var ctx = canvas.getContext("2d");
              ctx.fillStyle = "#fff"; ctx.fillRect(0, 0, canvas.width, canvas.height);
              return pg.render({ canvasContext: ctx, viewport: vp }).promise.then(function () {
                /* the page render drops some embedded pictures; draw the ones
                   the PDF really carries back on top at their own place */
                var mine = (pageImgs.filter(function (p) { return p.page === n; })[0] || {}).images || [];
                mine.forEach(function (im) {
                  try {
                    var img2 = new Image();
                    img2.src = im.dataUrl;
                    ctx.drawImage(img2, im.x * scale, (base.height - (im.y + im.h)) * scale, im.w * scale, im.h * scale);
                  } catch (e) {}
                });
                out.push({ data: canvas.toDataURL("image/jpeg", 0.86).split(",")[1], w: base.width, h: base.height });
              });
            });
          });
        })(i);
        return chain.then(function () { return out; });
      });
    });
  }

  function toPptx(file) {
    return Promise.all([renderPageImages(file), zipLib()]).then(function (r) {
      var pages = r[0], JSZip = r[1];
      if (!pages.length) return Promise.reject(new Error("empty_file"));
      var n = pages.length;

      /* slide size follows the first page; anything that is not roughly A4
         portrait becomes a 16:9 slide with the page fitted inside */
      var pw = pages[0].w, ph = pages[0].h;
      /* the slide takes the page's own size, whatever its shape: a 16:9 slide
         with the page fitted inside leaves bars on both sides and the deck no
         longer matches the document it came from */
      var SW = pw > 40 ? Math.round(pw * EMU) : 12192000;
      var SH = ph > 40 ? Math.round(ph * EMU) : 6858000;

      var zip = new JSZip();
      zip.file("[Content_Types].xml", CT_PPTX_HEAD + slideOverrides(n) + '</Types>');
      zip.file("_rels/.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>' +
        '</Relationships>');

      var presRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>' +
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>';
      var sldIds = "";
      for (var i = 1; i <= n; i++) {
        presRels += '<Relationship Id="rId' + (i + 2) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide' + i + '.xml"/>';
        sldIds += '<p:sldId id="' + (255 + i) + '" r:id="rId' + (i + 2) + '"/>';
      }
      presRels += '</Relationships>';
      zip.file("ppt/_rels/presentation.xml.rels", presRels);

      zip.file("ppt/presentation.xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">' +
        '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>' +
        '<p:sldIdLst>' + sldIds + '</p:sldIdLst>' +
        '<p:sldSz cx="' + SW + '" cy="' + SH + '"/><p:notesSz cx="6858000" cy="9144000"/>' +
        '</p:presentation>');

      zip.file("ppt/slideMasters/slideMaster1.xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">' +
        '<p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>' +
        '<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>' +
        '</p:spTree></p:cSld>' +
        '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>' +
        '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>' +
        '</p:sldMaster>');
      zip.file("ppt/slideMasters/_rels/slideMaster1.xml.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>' +
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>' +
        '</Relationships>');

      zip.file("ppt/slideLayouts/slideLayout1.xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1">' +
        '<p:cSld name="Blank"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>' +
        '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>');
      zip.file("ppt/slideLayouts/_rels/slideLayout1.xml.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>' +
        '</Relationships>');
      zip.file("ppt/theme/theme1.xml", THEME_PPTX);

      pages.forEach(function (pg, i) {
        var k = Math.min(SW / pg.w, SH / pg.h);
        var w = Math.round(pg.w * k), h = Math.round(pg.h * k);
        var ox = Math.round((SW - w) / 2), oy = Math.round((SH - h) / 2);
        zip.file("ppt/media/image" + (i + 1) + ".jpg", pg.data, { base64: true });
        zip.file("ppt/slides/slide" + (i + 1) + ".xml", picSlide(w, h, ox, oy));
        zip.file("ppt/slides/_rels/slide" + (i + 1) + ".xml.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
          '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
          '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>' +
          '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image' + (i + 1) + '.jpg"/>' +
          '</Relationships>');
      });

      return zip.generateAsync({ type: "blob", mimeType: "application/vnd.openxmlformats-officedocument.presentationml.presentation" });
    }).then(function (blob) {
      return [{ blob: blob, name: (file.name || "file").replace(/\.[^.]+$/, "") + ".pptx" }];
    });
  }


  /* ---------- scanned PDF (page image + OCR text) ---------- */

  var EMU_PT = 12700;
  var CONTENT_TYPES_DOCX_IMG = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Default Extension="jpg" ContentType="image/jpeg"/>' +
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
    '</Types>';

  function docxImageParagraph(rid, cxEmu, cyEmu, id, label) {
    return '<w:p><w:pPr><w:jc w:val="center"/><w:spacing w:after="120"/></w:pPr><w:r><w:drawing>' +
      '<wp:inline distT="0" distB="0" distL="0" distR="0">' +
      '<wp:extent cx="' + cxEmu + '" cy="' + cyEmu + '"/>' +
      '<wp:docPr id="' + id + '" name="' + (label || "page") + '"/>' +
      '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
      '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
      '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
      '<pic:nvPicPr><pic:cNvPr id="' + id + '" name="' + (label || "page") + '.jpg"/><pic:cNvPicPr/></pic:nvPicPr>' +
      '<pic:blipFill><a:blip r:embed="' + rid + '"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
      '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + cxEmu + '" cy="' + cyEmu + '"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>' +
      '</wp:inline></w:drawing></w:r></w:p>';
  }

  /* texts: one string per page (may contain \n line breaks) */
  function toDocxScanned(file, texts, withImages) {
    return Promise.all([withImages ? renderPageImages(file) : Promise.resolve([]), zipLib()]).then(function (r) {
      var pages = r[0], JSZip = r[1];
      if (!texts || !texts.length) return Promise.reject(new Error("empty_file"));
      var CONTENT_W = 9638, CONTENT_H = 14570; /* twips between the margins */
      var body = [], rels = "", imgIdx = 0;
      texts.forEach(function (txt, i) {
        var blocks = [];
        if (withImages && pages[i]) {
          var pg = pages[i];
          var maxW = CONTENT_W / 20 * EMU_PT;            /* points -> EMU */
          var maxH = (CONTENT_H / 20) * 0.46 * EMU_PT;   /* leave room for the text */
          var k = Math.min(maxW / pg.w, maxH / pg.h);
          var cx = Math.round(pg.w * k), cy = Math.round(pg.h * k);
          imgIdx++;
          rels += '<Relationship Id="rIdImg' + imgIdx + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/page' + imgIdx + '.jpg"/>';
          blocks.push(docxImageParagraph("rIdImg" + imgIdx, cx, cy, 100 + imgIdx, "صفحة " + (i + 1)));
        }
        var lines = String(txt || "").split(/\n+/).map(function (l) { return l.trim(); }).filter(Boolean);
        if (!lines.length) lines = [""];
        lines.forEach(function (l) { blocks.push(docxParagraph(l, {})); });
        body.push(blocks.join(""));
      });
      var xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"' +
        ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"' +
        ' xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">' +
        '<w:body>' + body.join('<w:p><w:r><w:br w:type="page"/></w:r></w:p>') +
        '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>' +
        '<w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134"/></w:sectPr>' +
        '</w:body></w:document>';
      var zip = new JSZip();
      zip.file("[Content_Types].xml", withImages ? CONTENT_TYPES_DOCX_IMG : CONTENT_TYPES_DOCX);
      zip.file("_rels/.rels", RELS_DOCX);
      zip.file("word/document.xml", xml);
      if (rels) {
        zip.file("word/_rels/document.xml.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
          '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + rels + '</Relationships>');
      }
      if (withImages) {
        for (var i = 0; i < pages.length && i < texts.length; i++) {
          if (pages[i]) zip.file("word/media/page" + (i + 1) + ".jpg", pages[i].data, { base64: true });
        }
      }
      return zip.generateAsync({ type: "blob", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" });
    }).then(function (blob) {
      return [{ blob: blob, name: (file.name || "file").replace(/\.[^.]+$/, "") + ".docx" }];
    });
  }

  function textBoxShape(id, x, y, cx, cy, text, size) {
    var paras = String(text || "").split(/\n+/).map(function (l) { return l.trim(); }).filter(Boolean);
    if (!paras.length) paras = [""];
    var body = paras.map(function (l) {
      return '<a:p><a:pPr algn="r" rtl="1"/><a:r><a:rPr lang="ar-EG" sz="' + Math.round(size * 100) + '"><a:cs typeface="Arial"/></a:rPr>' +
        '<a:t>' + escapeXml(l) + '</a:t></a:r></a:p>';
    }).join("");
    return '<p:sp><p:nvSpPr><p:cNvPr id="' + id + '" name="text' + id + '"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>' +
      '<p:spPr><a:xfrm><a:off x="' + x + '" y="' + y + '"/><a:ext cx="' + cx + '" cy="' + cy + '"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>' +
      '<p:txBody><a:bodyPr wrap="square" rtlCol="1"><a:normAutofit/></a:bodyPr><a:lstStyle/>' + body + '</p:txBody></p:sp>';
  }

  function escapeXml(t) {
    return String(t).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  }

  function toPptxScanned(file, texts, withImages) {
    return Promise.all([withImages ? renderPageImages(file) : Promise.resolve([]), zipLib()]).then(function (r) {
      var pages = r[0], JSZip = r[1];
      if (!texts || !texts.length) return Promise.reject(new Error("empty_file"));
      var n = texts.length;
      var SW = 12192000, SH = 6858000; /* 16:9 */
      var zip = new JSZip();
      zip.file("[Content_Types].xml", CT_PPTX_HEAD + slideOverrides(n) + '</Types>');
      zip.file("_rels/.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>' +
        '</Relationships>');
      var presRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>' +
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>';
      var sldIds = "";
      for (var i = 1; i <= n; i++) {
        presRels += '<Relationship Id="rId' + (i + 2) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide' + i + '.xml"/>';
        sldIds += '<p:sldId id="' + (255 + i) + '" r:id="rId' + (i + 2) + '"/>';
      }
      presRels += '</Relationships>';
      zip.file("ppt/_rels/presentation.xml.rels", presRels);
      zip.file("ppt/presentation.xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">' +
        '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>' +
        '<p:sldIdLst>' + sldIds + '</p:sldIdLst>' +
        '<p:sldSz cx="' + SW + '" cy="' + SH + '"/><p:notesSz cx="6858000" cy="9144000"/>' +
        '</p:presentation>');
      zip.file("ppt/slideMasters/slideMaster1.xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">' +
        '<p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>' +
        '<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>' +
        '</p:spTree></p:cSld>' +
        '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>' +
        '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>' +
        '</p:sldMaster>');
      zip.file("ppt/slideMasters/_rels/slideMaster1.xml.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>' +
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>' +
        '</Relationships>');
      zip.file("ppt/slideLayouts/slideLayout1.xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1">' +
        '<p:cSld name="Blank"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>' +
        '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>');
      zip.file("ppt/slideLayouts/_rels/slideLayout1.xml.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>' +
        '</Relationships>');
      zip.file("ppt/theme/theme1.xml", THEME_PPTX);

      texts.forEach(function (txt, i) {
        var slideRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
          '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
          '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>';
        var shapes = "";
        var pg = pages[i];
        if (withImages && pg) {
          /* page image on the right, its text on the left */
          var boxW = Math.round(SW * 0.46), boxH = SH - 2 * 457200;
          var k = Math.min(boxW / pg.w, boxH / pg.h);
          var cx = Math.round(pg.w * k), cy = Math.round(pg.h * k);
          var ox = SW - 457200 - cx, oy = Math.round((SH - cy) / 2);
          zip.file("ppt/media/image" + (i + 1) + ".jpg", pg.data, { base64: true });
          slideRels += '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image' + (i + 1) + '.jpg"/>';
          shapes += '<p:pic><p:nvPicPr><p:cNvPr id="2" name="page"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>' +
            '<p:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>' +
            '<p:spPr><a:xfrm><a:off x="' + ox + '" y="' + oy + '"/><a:ext cx="' + cx + '" cy="' + cy + '"/></a:xfrm>' +
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>';
          shapes += textBoxShape(3, 457200, 457200, SW - cx - 3 * 457200, SH - 2 * 457200, txt, 16);
        } else {
          shapes += textBoxShape(3, 457200, 457200, SW - 2 * 457200, SH - 2 * 457200, txt, 18);
        }
        slideRels += '</Relationships>';
        zip.file("ppt/slides/slide" + (i + 1) + ".xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
          '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">' +
          '<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
          '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>' +
          shapes + '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>');
        zip.file("ppt/slides/_rels/slide" + (i + 1) + ".xml.rels", slideRels);
      });

      return zip.generateAsync({ type: "blob", mimeType: "application/vnd.openxmlformats-officedocument.presentationml.presentation" });
    }).then(function (blob) {
      return [{ blob: blob, name: (file.name || "file").replace(/\.[^.]+$/, "") + ".pptx" }];
    });
  }

  window.OfficeWrite = { toDocx: toDocx, toXlsx: toXlsx, toPptx: toPptx,
    toDocxScanned: toDocxScanned, toPptxScanned: toPptxScanned,
    renderPageImages: renderPageImages, extractPages: extractPages, lineText: lineText,
    __dbg: { chunkEdges: chunkEdges, tableGroups: tableGroups, letterStep: letterStep } };
})();
