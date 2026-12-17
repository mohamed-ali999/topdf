(function () {
  "use strict";
  var WORKER = "https://topdf.max62076207.workers.dev";
  var MAX_LOCAL = 100 * 1024 * 1024, MAX_ONE = 25 * 1024 * 1024;

  var SERVER = {
    "word-to-pdf": { ext: [".docx"], to: "pdf" },
    "powerpoint-to-pdf": { ext: [".pptx"], to: "pdf" },
    "excel-to-pdf": { ext: [".xlsx"], to: "pdf" },
    "pdf-to-word": { ext: [".pdf"], to: "docx" },
    "pdf-to-excel": { ext: [".pdf"], to: "xlsx" },
    "pdf-to-powerpoint": { ext: [".pdf"], to: "pptx" }
  };

  var ERRORS = {
    file_too_large: "الملف أكبر من الحد المسموح (25 ميجا). صغّره وحاول تاني.",
    unsupported_type: "نوع الملف ده مش مدعوم في الأداة دي.",
    rate_limited: "جربت كتير في وقت قصير. استنى شوية وحاول تاني.",
    quota_exhausted: "الحد الشهري للتحويلات خلص. جرب تاني الشهر الجاي.",
    daily_limit_reached: "خلص عدد تحويلات Office المجانية النهاردة (٥ ملفات في اليوم). جرّب بكرة أو حوّل ملف تاني.",
    file_too_large_free: "الملف أكبر من الحد المسموح في المحوّل المجاني (٣.٥ ميجا). صغّره وحاول تاني.",
    monthly_limit_reached: "خلص عدد تحويلات Office المجانية الشهر ده. هيرجع أول الشهر الجاي.",
    plan_upgrade_required: "الأداة دي محتاجة خطة أعلى على سيرفر التحويل.",
    timeout: "التحويل خد وقت أطول من المسموح. جرب ملف أصغر أو أبسط.",
    upstream_error: "سيرفر التحويل رجع خطأ. جرب تاني بعد شوية.",
    service_not_configured: "خدمة تحويل Office لسه مش مفعّلة. جرب التحويلات اللي في المتصفح دلوقتي.",
    network: "مفيش اتصال بسيرفر التحويل. اتأكد من النت وحاول تاني.",
    bad_file: "الملف تالف أو مش قابل للقراءة.",
    empty: "اختار ملف الأول.",
    empty_file: "الملف مفيهوش نص نقدر نحوّله. لو الملف صور ممسوحة، ارفعه في استوديو الذكاء الاصطناعي.",
    cancelled: "اتلغى التحويل.",
    ocr_lib_failed: "مقدرناش نحمّل محرك قراءة النص. اتأكد من النت وحاول تاني.",
    conv_failed: "مقدرناش نقرا الملف ده. اتأكد إنه ملف Office سليم (مش نسخة قديمة .doc أو .xls)."
  };

  var main = document.querySelector("main.tool");
  if (!main) return;
  var slug = main.dataset.tool, mode = main.dataset.mode;
  var input = document.getElementById("fileInput"),
      drop = document.getElementById("dropZone"),
      list = document.getElementById("fileList"),
      btn = document.getElementById("actionBtn"),
      statusEl = document.getElementById("status"),
      resultEl = document.getElementById("result");
  var files = [];
  var lastOuts = null;
  var defaultLabel = btn ? btn.textContent : "تحويل";
  var multiple = input.hasAttribute("multiple");
  var maxCount = slug === "merge-pdf" ? 20 : slug === "jpg-to-pdf" ? 20 : 1;

  /* a scanned PDF can carry its page pictures into the result or not */
  if (slug === "pdf-to-word" || slug === "pdf-to-powerpoint") {
    var optsEl = document.getElementById("toolOptions");
    if (optsEl) {
      optsEl.innerHTML = '<span style="margin-inline-end:8px;color:#65636a">لو الملف صور ممسوحة:</span>' +
        '<label style="margin-inline-end:14px"><input type="radio" name="scanMode" value="images" checked> مع صور الصفحات</label>' +
        '<label><input type="radio" name="scanMode" value="text"> نص بس</label>';
      optsEl.style.cssText = "display:flex;flex-wrap:wrap;gap:6px;align-items:center;margin:12px 0;font-size:14px";
    }
  }

  function say(msg, kind) { statusEl.textContent = msg || ""; statusEl.className = "status" + (kind ? " " + kind : ""); }
  function fmt(b) { if (b < 1024) return b + " بايت"; if (b < 1048576) return (b / 1024).toFixed(0) + " كيلو"; return (b / 1048576).toFixed(1) + " ميجا"; }
  function extOf(name) { var i = name.lastIndexOf("."); return i < 0 ? "" : name.slice(i).toLowerCase(); }
  function baseName(name) { var i = name.lastIndexOf("."); return i < 0 ? name : name.slice(0, i); }

  function allowed(name) {
    var e = extOf(name);
    if (slug === "jpg-to-pdf") return e === ".jpg" || e === ".jpeg" || e === ".png";
    return input.accept.split(",").some(function (a) { return a.trim().toLowerCase() === e; });
  }

  function renderFiles() {
    list.innerHTML = "";
    list.hidden = files.length === 0;
    files.forEach(function (f, i) {
      var li = document.createElement("li");
      var name = document.createElement("span"); name.className = "fname"; name.textContent = f.name;
      var size = document.createElement("span"); size.className = "fsize"; size.textContent = fmt(f.size);
      li.appendChild(name); li.appendChild(size);
      if (multiple && files.length > 1) {
        var up = document.createElement("button"); up.className = "ico-btn"; up.type = "button"; up.textContent = "▲"; up.title = "فوق";
        up.onclick = function () { if (i > 0) { var t = files[i - 1]; files[i - 1] = files[i]; files[i] = t; renderFiles(); } };
        var dn = document.createElement("button"); dn.className = "ico-btn"; dn.type = "button"; dn.textContent = "▼"; dn.title = "تحت";
        dn.onclick = function () { if (i < files.length - 1) { var t = files[i + 1]; files[i + 1] = files[i]; files[i] = t; renderFiles(); } };
        li.appendChild(up); li.appendChild(dn);
      }
      var del = document.createElement("button"); del.className = "ico-btn"; del.type = "button"; del.textContent = "✕"; del.title = "شيل";
      del.onclick = function () { files.splice(i, 1); renderFiles(); };
      li.appendChild(del);
      list.appendChild(li);
    });
    btn.disabled = files.length === 0;
    if (btn.dataset.state === "download") { btn.textContent = defaultLabel; btn.dataset.state = ""; lastOuts = null; }
    if (files.length === 0) { resultEl.hidden = true; resultEl.innerHTML = ""; say(""); }
  }

  function addFiles(incoming) {
    var arr = Array.prototype.slice.call(incoming);
    for (var i = 0; i < arr.length; i++) {
      var f = arr[i];
      if (!allowed(f.name)) { say("الملف «" + f.name + "» مش من النوع المطلوب.", "err"); continue; }
      if (f.size > MAX_ONE) { say("الملف «" + f.name + "» أكبر من 25 ميجا.", "err"); continue; }
      if (multiple) { if (files.length >= maxCount) { say("الحد الأقصى " + maxCount + " ملف.", "err"); break; } files.push(f); }
      else { files = [f]; }
    }
    var total = files.reduce(function (s, f) { return s + f.size; }, 0);
    if (total > MAX_LOCAL) { say("الحجم الكلي أكبر من 100 ميجا.", "err"); }
    renderFiles();
  }

  drop.addEventListener("click", function () { input.click(); });
  drop.addEventListener("keydown", function (e) { if (e.key === "Enter" || e.key === " ") { e.preventDefault(); input.click(); } });
  ["dragenter", "dragover"].forEach(function (ev) { drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.add("over"); }); });
  ["dragleave", "drop"].forEach(function (ev) { drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.remove("over"); }); });
  drop.addEventListener("drop", function (e) { if (e.dataTransfer && e.dataTransfer.files) addFiles(e.dataTransfer.files); });
  input.addEventListener("change", function () { if (input.files) addFiles(input.files); input.value = ""; });

  // file handed over from the home page drop zone
  (function () {
    try {
      var open = indexedDB.open("topdf-pending", 1);
      open.onupgradeneeded = function () { if (!open.result.objectStoreNames.contains("files")) open.result.createObjectStore("files"); };
      open.onsuccess = function () {
        var d = open.result;
        if (!d.objectStoreNames.contains("files")) return;
        var tx = d.transaction("files", "readwrite"), st = tx.objectStore("files"), g = st.get("pending");
        g.onsuccess = function () {
          var rec = g.result; if (!rec || !rec.blob) return;
          st.delete("pending");
          try {
            addFiles([new File([rec.blob], rec.name, { type: rec.type || "" })]);
            say("الملف جاهز — اضغط " + defaultLabel + ".", "ok");
          } catch (e) {}
        };
      };
    } catch (e) {}
  })();

  var optMode = document.getElementById("optMode"), rangesWrap = document.getElementById("rangesWrap");
  if (optMode) optMode.addEventListener("change", function () { rangesWrap.hidden = optMode.value !== "ranges"; });

  function loadScript(src) {
    return new Promise(function (res, rej) {
      var s = document.createElement("script"); s.src = src; s.onload = res; s.onerror = function () { rej(new Error("load")); };
      document.head.appendChild(s);
    });
  }
  var pdfjsP = null;
  function pdfjs() {
    if (!pdfjsP) pdfjsP = import("./pdf.min.js").then(function (m) {
      m.GlobalWorkerOptions.workerSrc = "./pdf.worker.min.js"; return m;
    });
    return pdfjsP;
  }
  function pdfLib() { return window.PDFLib ? Promise.resolve(window.PDFLib) : loadScript("./pdf-lib.min.js").then(function () { return window.PDFLib; }); }
  function zipLib() { return window.JSZip ? Promise.resolve(window.JSZip) : loadScript("./jszip.min.js").then(function () { return window.JSZip; }); }

  function save(blob, name) {
    var a = document.createElement("a"); a.href = URL.createObjectURL(blob); a.download = name;
    document.body.appendChild(a); a.click();
    setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 4000);
  }
  function extLabel(name) {
    var e = extOf(name).replace(".", "");
    if (e === "jpeg") e = "jpg";
    return e ? e.toUpperCase() : "الملف";
  }
  function downloadAll(outs) {
    if (!outs || !outs.length) return;
    if (outs.length === 1) { save(outs[0].blob, outs[0].name); return; }
    zipLib().then(function (JSZip) {
      var z = new JSZip();
      outs.forEach(function (o) { z.file(o.name, o.blob); });
      return z.generateAsync({ type: "blob" }).then(function (b) { save(b, "top-pdf-files.zip"); });
    }).catch(function () { outs.forEach(function (o) { save(o.blob, o.name); }); });
  }
  function link(blob, name, label) {
    var a = document.createElement("a"); a.className = "dl"; a.href = URL.createObjectURL(blob); a.download = name;
    a.innerHTML = "<span>" + label + "</span><span>⤓</span>"; return a;
  }
  function readBytes(f) { return f.arrayBuffer().then(function (b) { return new Uint8Array(b); }); }

  function jpgToPdf(items) {
    return pdfLib().then(function (PDFLib) {
      return PDFLib.PDFDocument.create().then(function (doc) {
      return items.reduce(function (p, f) {
        return p.then(function () {
          return readBytes(f).then(function (bytes) {
            var isPng = extOf(f.name) === ".png";
            return (isPng ? doc.embedPng(bytes) : doc.embedJpg(bytes)).then(function (img) {
              /* every page is A4, with the photo fitted inside the margins */
              var A4W = 595.28, A4H = 841.89, pad = 18;
              var page = doc.addPage([A4W, A4H]);
              var maxW = A4W - pad * 2, maxH = A4H - pad * 2;
              var k = Math.min(maxW / img.width, maxH / img.height, 1);
              var w = img.width * k, h = img.height * k;
              page.drawImage(img, { x: (A4W - w) / 2, y: (A4H - h) / 2, width: w, height: h });
            });
          });
        });
      }, Promise.resolve()).then(function () { return doc.save(); }).then(function (out) {
        return [{ blob: new Blob([out], { type: "application/pdf" }), name: baseName(items[0].name) + (items.length > 1 ? "-صور" : "") + ".pdf" }];
      });
      });
    });
  }

  function renderPdf(file, opts) {
    return Promise.all([pdfjs(), readBytes(file)]).then(function (r) {
      var lib = r[0], bytes = r[1];
      return lib.getDocument({ data: bytes }).promise.then(function (doc) {
        var pages = Math.min(doc.numPages, opts.maxPages || 100);
        var out = [];
        var chain = Promise.resolve();
        for (var i = 1; i <= pages; i++) (function (n) {
          chain = chain.then(function () {
            return doc.getPage(n).then(function (page) {
              var vp = page.getViewport({ scale: opts.scale });
              var canvas = document.createElement("canvas");
              canvas.width = Math.round(vp.width); canvas.height = Math.round(vp.height);
              var ctx = canvas.getContext("2d");
              ctx.fillStyle = "#fff"; ctx.fillRect(0, 0, canvas.width, canvas.height);
              return page.render({ canvasContext: ctx, viewport: vp }).promise.then(function () {
                return new Promise(function (res) { canvas.toBlob(function (b) { out.push(b); res(); }, "image/jpeg", opts.quality); });
              });
            });
          });
          if (i % 5 === 0) say("بتحوّل صفحة " + i + " من " + pages + "…", "busy");
        })(i);
        return chain.then(function () { return { blobs: out, pageCount: doc.numPages, pages: pages }; });
      });
    });
  }

  function pdfToJpg(file, quality) {
    var q = quality === "high" ? { scale: 2, quality: 0.92 } : quality === "low" ? { scale: 1, quality: 0.68 } : { scale: 1.5, quality: 0.82 };
    q.maxPages = 100;
    return renderPdf(file, q).then(function (r) {
      if (r.blobs.length === 1) return [{ blob: r.blobs[0], name: baseName(file.name) + "-صفحة1.jpg" }];
      return zipLib().then(function (JSZip) {
        var zip = new JSZip();
        r.blobs.forEach(function (b, i) { zip.file(baseName(file.name) + "-صفحة" + (i + 1) + ".jpg", b); });
        return zip.generateAsync({ type: "blob" }).then(function (z) {
          return [{ blob: z, name: baseName(file.name) + "-صور.zip", meta: r.blobs.length + " صورة" }];
        });
      });
    });
  }

  function pdfToHtml(file) {
    return pdfLogicalPages(file).then(function (pages) {
      var esc = function (t) { return t.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;"); };
      var pagesHtml = pages.map(function (lines, i) {
        var body = lines.map(function (l) { return "<p>" + esc(l) + "</p>"; }).join("\n");
        return '<section class="pdf-page" dir="auto"><h2>صفحة ' + (i + 1) + "</h2>\n" + body + "</section>";
      }).join("\n");
      var doc2 = "<!doctype html>\n<html lang=\"ar\" dir=\"rtl\">\n<head>\n<meta charset=\"utf-8\">\n<meta name=\"viewport\" content=\"width=device-width, initial-scale=1\">\n<title>" +
        baseName(file.name) + "</title>\n<style>body{font-family:system-ui,Tahoma,Arial,sans-serif;max-width:820px;margin:2rem auto;padding:0 1rem;line-height:1.9;color:#111}" +
        ".pdf-page{border-bottom:1px solid #e5e7eb;padding-bottom:1rem;margin-bottom:1.4rem}.pdf-page h2{font-size:.8rem;color:#6b7280;font-weight:600}</style>\n</head>\n<body>\n<h1>" +
        baseName(file.name) + "</h1>\n" + pagesHtml + "\n</body>\n</html>";
      return [{ blob: new Blob([doc2], { type: "text/html;charset=utf-8" }), name: baseName(file.name) + ".html", meta: pages.length + " صفحة" }];
    });
  }

  function mergePdf(items) {
    return Promise.all([pdfLib()].concat(items.map(readBytes))).then(function (r) {
      var PDFLib = r[0], bufs = r.slice(1);
      return PDFLib.PDFDocument.create().then(function (out) {
        return bufs.reduce(function (p, bytes) {
          return p.then(function () {
            return PDFLib.PDFDocument.load(bytes).then(function (src) {
              return out.copyPages(src, src.getPageIndices()).then(function (pages) { pages.forEach(function (pg) { out.addPage(pg); }); });
            });
          });
        }, Promise.resolve()).then(function () { return out.save(); }).then(function (b) {
          return [{ blob: new Blob([b], { type: "application/pdf" }), name: "مدموج.pdf" }];
        });
      });
    });
  }

  function parseRanges(txt, total) {
    var out = [];
    txt.split(/[،,]/).forEach(function (part) {
      part = part.trim(); if (!part) return;
      var m = part.match(/^(\d+)\s*-\s*(\d+)$/);
      if (m) { var a = +m[1], b = +m[2]; if (a > b) { var t = a; a = b; b = t; } out.push([Math.max(1, a), Math.min(total, b)]); }
      else if (/^\d+$/.test(part)) out.push([+part, +part]);
    });
    return out.filter(function (r) { return r[0] <= total && r[1] >= 1; });
  }

  function splitPdf(file, mode, rangesTxt) {
    return Promise.all([pdfLib(), readBytes(file)]).then(function (r) {
      var PDFLib = r[0], bytes = r[1];
      return PDFLib.PDFDocument.load(bytes).then(function (src) {
        var total = src.getPageCount();
        var groups;
        if (mode === "ranges") {
          groups = parseRanges(rangesTxt || "", total);
          if (!groups.length) throw new Error("ranges");
        } else {
          groups = []; for (var i = 1; i <= total; i++) groups.push([i, i]);
        }
        var outs = [];
        return groups.reduce(function (p, g) {
          return p.then(function () {
            return PDFLib.PDFDocument.create().then(function (doc) {
              var idx = []; for (var n = g[0]; n <= g[1]; n++) idx.push(n - 1);
              return doc.copyPages(src, idx).then(function (pages) {
                pages.forEach(function (pg) { doc.addPage(pg); });
                return doc.save().then(function (b) {
                  outs.push({ blob: new Blob([b], { type: "application/pdf" }), name: baseName(file.name) + "-" + (g[0] === g[1] ? "صفحة" + g[0] : g[0] + "-" + g[1]) + ".pdf" });
                });
              });
            });
          });
        }, Promise.resolve()).then(function () { return outs; });
      });
    });
  }

  function compressPdf(file, level) {
    return Promise.all([pdfLib(), readBytes(file)]).then(function (r) {
      var PDFLib = r[0], bytes = r[1];
      if (level === "light") {
        return PDFLib.PDFDocument.load(bytes).then(function (doc) {
          return doc.save({ useObjectStreams: true }).then(function (out) {
            if (out.byteLength < bytes.byteLength * 0.97) {
              return [{ blob: new Blob([out], { type: "application/pdf" }), name: baseName(file.name) + "-مضغوط.pdf", meta: "من " + fmt(bytes.byteLength) + " لـ " + fmt(out.byteLength) }];
            }
            return [{ blob: new Blob([bytes], { type: "application/pdf" }), name: file.name, meta: "الملف أصغر بالفعل — نزّلناه زي ما هو (" + fmt(bytes.byteLength) + ")" }];
          });
        });
      }
      var scale = level === "strong" ? 0.95 : 1.35, quality = level === "strong" ? 0.45 : 0.62;
      return renderPdf(file, { scale: scale, quality: quality, maxPages: 100 }).then(function (r2) {
        return PDFLib.PDFDocument.create().then(function (doc) {
          return r2.blobs.reduce(function (p, b) {
            return p.then(function () { return b.arrayBuffer().then(function (ab) { return doc.embedJpg(new Uint8Array(ab)); }).then(function (img) { var pg = doc.addPage([img.width, img.height]); pg.drawImage(img, { x: 0, y: 0, width: img.width, height: img.height }); }); });
          }, Promise.resolve()).then(function () { return doc.save(); }).then(function (out) {
            if (out.byteLength >= bytes.byteLength) {
              return [{ blob: new Blob([bytes], { type: "application/pdf" }), name: file.name, meta: "مقدرناش نصغّر أكتر — نزّلنا الملف الأصلي (" + fmt(bytes.byteLength) + ")" }];
            }
            return [{ blob: new Blob([out], { type: "application/pdf" }), name: baseName(file.name) + "-مضغوط.pdf", meta: "من " + fmt(bytes.byteLength) + " لـ " + fmt(out.byteLength) }];
          });
        });
      });
    });
  }

  /* Word -> PDF with a real text layer. It falls back to the image renderer if
     anything in the new path fails, so a visitor never sees a dead end. */
  function convertDocxRich(file) {
    return loadScript("./docx-text.js?v=5").then(function () {
      if (!window.DocxText) throw new Error("lib_failed");
      return window.DocxText.toPdf(file);
    }).catch(function () {
      return convertOfficeLocal(file);
    });
  }

  /* Excel -> PDF with a real text layer: the sheet is drawn as a grid of real
     cells, right to left. Falls back to the image renderer if it fails. */
  function convertXlsxRich(file) {
    return loadScript("./xlsx-text.js?v=2").then(function () {
      if (!window.XlsxText) throw new Error("lib_failed");
      return window.XlsxText.toPdf(file);
    }).catch(function () {
      return convertOfficeLocal(file);
    });
  }

  /* PowerPoint -> PDF with a real text layer: slides keep their size and every
     text box keeps its place. Falls back to the image renderer if it fails. */
  function convertPptxRich(file) {
    return loadScript("./pptx-text.js?v=5").then(function () {
      if (!window.PptxText) throw new Error("lib_failed");
      return window.PptxText.toPdf(file);
    }).catch(function () {
      return convertOfficeLocal(file);
    });
  }

  function convertOfficeLocal(file) {
    return loadScript("./office.js?v=1").then(function () {
      if (!window.OfficePdf) throw new Error("conv_failed");
      return window.OfficePdf.toPdf(file);
    }).catch(function (e) {
      var code = (e && e.message) || "conv_failed";
      if (code === "empty_file" || code === "unsupported_type" || code === "conv_failed") throw new Error(code);
      throw new Error("conv_failed");
    });
  }

  /* ---------- scanned PDFs: OCR in the browser ---------- */
  var OCR_MIN_CHARS = 20;      /* fewer characters than this per page means a scan */
  var OCR_TIMEOUT_MS = 10 * 60 * 1000;
  var ocrTimer = null, cancelEl = null;

  function scanWithImages() {
    var el = document.querySelector('input[name="scanMode"]:checked');
    return !el || el.value === "images";
  }

  function pdfTextStats(file) {
    return Promise.all([pdfjs(), readBytes(file)]).then(function (r) {
      return r[0].getDocument({ data: r[1] }).promise.then(function (doc) {
        var total = Math.min(doc.numPages, 20), chars = 0, texts = [];
        var chain = Promise.resolve();
        for (var i = 1; i <= total; i++) (function (n) {
          chain = chain.then(function () {
            return doc.getPage(n).then(function (pg) { return pg.getTextContent(); }).then(function (tc) {
              var t = tc.items.map(function (it) { return it.str; }).join(" ");
              texts.push(t);
              chars += t.replace(/\s+/g, "").length;
            });
          });
        })(i);
        return chain.then(function () {
          return { pageCount: doc.numPages, sampled: total, chars: chars, perPage: chars / Math.max(1, total), texts: texts };
        });
      });
    });
  }

  function showCancel(handler) {
    hideCancel();
    cancelEl = document.createElement("button");
    cancelEl.type = "button";
    cancelEl.textContent = "إلغاء";
    cancelEl.style.cssText = "margin:10px auto 0;display:block;padding:8px 16px;border:1px solid #c2181b;" +
      "background:#fff;color:#c2181b;border-radius:8px;cursor:pointer;font:inherit";
    cancelEl.onclick = function () { if (handler) handler(); };
    statusEl.parentNode.insertBefore(cancelEl, statusEl.nextSibling);
  }
  function hideCancel() {
    if (cancelEl && cancelEl.parentNode) cancelEl.parentNode.removeChild(cancelEl);
    cancelEl = null;
  }

  function ocrPdf(file, kind, withImages) {
    var stopped = false;
    say("الملف صور — بنقرأ النص، وممكن ياخد وقت. راجع الأرقام والنسب بعد التحويل.", "busy");
    showCancel(function () {
      stopped = true;
      if (window.OcrText) window.OcrText.cancel();
      hideCancel();
      say("اتلغى التحويل.", "err");
    });
    ocrTimer = setTimeout(function () {
      stopped = true;
      if (window.OcrText) window.OcrText.cancel();
    }, OCR_TIMEOUT_MS);
    return loadScript("./ocr.js?v=1").then(function () {
      return window.OcrText.recognize(file, {
        scale: 3,
        onPage: function (n, t) { if (!stopped) say("بنقرأ صفحة " + n + " من " + t + "…", "busy"); },
        onProgress: function (pr) { if (!stopped) say("بنقرأ الصفحة… " + Math.round(pr * 100) + "%", "busy"); }
      });
    }).then(function (res) {
      clearTimeout(ocrTimer); ocrTimer = null;
      if (stopped) throw new Error("cancelled");
      var any = res.pages.some(function (t) { return t && t.trim(); });
      if (!any) throw new Error("empty_file");
      say("بنكتب الملف…", "busy");
      return loadScript("./office-write.js?v=12").then(function () {
        if (kind === "docx") return window.OfficeWrite.toDocxScanned(file, res.pages, withImages);
        if (kind === "pptx") return window.OfficeWrite.toPptxScanned(file, res.pages, withImages);
        var txt = res.pages.map(function (t, i) { return "صفحة " + (i + 1) + "\n\n" + (t || ""); }).join("\n\n\n");
        return [{ blob: new Blob([txt], { type: "text/plain;charset=utf-8" }), name: baseName(file.name) + ".txt", meta: res.pages.length + " صفحة" }];
      });
    }).then(function (outs) {
      hideCancel();
      return outs;
    }).catch(function (e) {
      clearTimeout(ocrTimer); ocrTimer = null; hideCancel();
      throw e;
    });
  }

  function convertPdfToOfficeSmart(file, kind) {
    return pdfTextStats(file).then(function (st) {
      if (st.perPage >= OCR_MIN_CHARS) return convertPdfToOffice(file, kind);
      return ocrPdf(file, kind, scanWithImages());
    });
  }

  /* the same line assembly the Word path uses: it keeps Arabic in its logical
     order, unlike the raw glyph strings pdf.js hands back */
  /* Split a line into pieces only where the page really has columns: the same
     x positions have to start a piece on three separate lines. A line that
     merely happens to have a wide gap (a wrapped paragraph, a justified line)
     stays one piece, and a separator never lands inside a word. */
  function pageCols(lines, rtl) {
    var starts = [];
    (lines || []).forEach(function (l) {
      var items = (l.items || []).filter(function (o) { return o.s && o.s.length; })
        .sort(function (a, b) { return a.x - b.x; });
      if (items.length < 2) return;
      var chunks = [], cur = [];
      items.forEach(function (o) {
        if (!cur.length) { cur.push(o); return; }
        if (o.x - cur[cur.length - 1].x1 >= 12) { chunks.push(cur); cur = [o]; } else cur.push(o);
      });
      if (cur.length) chunks.push(cur);
      if (chunks.length < 2) return;
      chunks.forEach(function (c) { starts.push(rtl ? c[c.length - 1].x1 : c[0].x); });
    });
    if (starts.length < 3) return [];
    starts.sort(function (a, b) { return a - b; });
    var clusters = [];
    starts.forEach(function (x) {
      var last = clusters[clusters.length - 1];
      if (last && Math.abs(x - last.sum / last.n) <= 8) { last.sum += x; last.n++; }
      else clusters.push({ sum: x, n: 1 });
    });
    var need = Math.max(3, Math.round((lines || []).length * 0.25));
    return clusters.filter(function (c) { return c.n >= need; }).map(function (c) { return c.sum / c.n; });
  }

  function pdfLineText(l, cols, rtl) {
    var cells = (l.cells || []).filter(Boolean);
    if (cells.length > 1) {
      var ar0 = /[\u0600-\u06FF]/.test(cells.map(function (c) { return c.t; }).join(" "));
      cells.sort(function (a, b) { return ar0 ? b.x0 - a.x0 : a.x0 - b.x0; });
      return cells.map(function (c) { return c.t; }).join(" | ");
    }
    if (!cols || cols.length < 2) return (l.text || "").trim();
    var items = (l.items || []).filter(function (o) { return o.s && o.s.length; })
      .sort(function (a, b) { return a.x - b.x; });
    var chunks = [], cur = [];
    items.forEach(function (o) {
      if (!cur.length) { cur.push(o); return; }
      if (o.x - cur[cur.length - 1].x1 >= 12) { chunks.push(cur); cur = [o]; } else cur.push(o);
    });
    if (cur.length) chunks.push(cur);
    if (chunks.length !== cols.length) {
      /* a table whose cells touch still splits at the narrower gap between them */
      chunks = []; cur = [];
      items.forEach(function (o) {
        if (!cur.length) { cur.push(o); return; }
        if (o.x - cur[cur.length - 1].x1 >= 5.5) { chunks.push(cur); cur = [o]; } else cur.push(o);
      });
      if (cur.length) chunks.push(cur);
    }
    if (chunks.length !== cols.length) {
      /* cells that touch: only when the line has no space at all in it, which a
         paragraph always has. Otherwise the line stays whole. */
      if (/\s/.test(String(l.text || "").trim())) return (l.text || "").trim();
      /* give every glyph to the nearest column boundary */
      var sortedCols = cols.slice().sort(function (a, b) { return a - b; });
      var buckets = sortedCols.map(function () { return []; });
      items.forEach(function (o) {
        var mid = rtl ? o.x1 : o.x;
        var k = 0, best = Infinity;
        for (var c2 = 0; c2 < sortedCols.length; c2++) {
          var d2 = Math.abs(mid - sortedCols[c2]);
          if (d2 < best) { best = d2; k = c2; }
        }
        buckets[k].push(o);
      });
      var bparts = [];
      for (var b2 = 0; b2 < buckets.length; b2++) {
        if (!buckets[b2].length) continue;
        var bt = (window.OfficeWrite && window.OfficeWrite.lineText)
          ? window.OfficeWrite.lineText(buckets[b2]) : buckets[b2].map(function (o) { return o.s; }).join("");
        bt = String(bt).replace(/\s+/g, " ").trim();
        if (bt) bparts.push({ t: bt, x0: sortedCols[b2] });
      }
      if (bparts.length < 2) return (l.text || "").trim();
      bparts.sort(function (a, b) { return rtl ? b.x0 - a.x0 : a.x0 - b.x0; });
      return bparts.map(function (c) { return c.t; }).join(" | ");
    }
    var parts = [];
    for (var i = 0; i < chunks.length; i++) {
      var c0 = chunks[i], x0 = rtl ? c0[c0.length - 1].x1 : c0[0].x;
      var hit = -1;
      for (var k = 0; k < cols.length; k++) if (Math.abs(x0 - cols[k]) <= 10) { hit = k; break; }
      if (hit < 0) return (l.text || "").trim();
      var t = (window.OfficeWrite && window.OfficeWrite.lineText)
        ? window.OfficeWrite.lineText(c0) : c0.map(function (o) { return o.s; }).join("");
      t = String(t).replace(/\s+/g, " ").trim();
      if (!t) return (l.text || "").trim();
      parts.push({ t: t, x0: x0 });
    }
    var ar = /[\u0600-\u06FF]/.test(parts.map(function (c) { return c.t; }).join(" "));
    parts.sort(function (a, b) { return ar ? b.x0 - a.x0 : a.x0 - b.x0; });
    return parts.map(function (c) { return c.t; }).join(" | ");
  }

  function pdfLogicalPages(file) {
    return loadScript("./office-write.js?v=12").then(function () {
      if (!window.OfficeWrite || !window.OfficeWrite.extractPages) throw new Error("conv_failed");
      return window.OfficeWrite.extractPages(file);
    }).then(function (pages) {
      return pages.map(function (pg) {
        var arPage = /[\u0600-\u06FF]/.test((pg.lines || []).map(function (l) { return l.text; }).join(" "));
        var cols = pageCols(pg.lines, arPage);
        return (pg.lines || []).map(function (l) { return pdfLineText(l, cols, arPage); }).filter(Boolean);
      });
    });
  }

  function convertPdfToText(file) {
    return pdfTextStats(file).then(function (st) {
      if (st.perPage < OCR_MIN_CHARS) return ocrPdf(file, "txt", false);
      return pdfLogicalPages(file).then(function (pages) {
        var out = pages.map(function (lines, i) {
          return "صفحة " + (i + 1) + "\n\n" + lines.join("\n");
        }).join("\n\n\n");
        return [{ blob: new Blob([out], { type: "text/plain;charset=utf-8" }), name: baseName(file.name) + ".txt", meta: pages.length + " صفحة" }];
      });
    });
  }

  function convertPdfToOffice(file, kind) {
    return loadScript("./office-write.js?v=12").then(function () {
      if (!window.OfficeWrite) throw new Error("conv_failed");
      if (kind === "docx") return window.OfficeWrite.toDocx(file);
      if (kind === "xlsx") return window.OfficeWrite.toXlsx(file);
      return window.OfficeWrite.toPptx(file);
    }).catch(function (e) {
      var code = (e && e.message) || "conv_failed";
      if (code === "empty_file" || code === "bad_file") throw new Error(code);
      throw new Error("conv_failed");
    });
  }

  function convertOnServer(file) {
    var cfg = SERVER[slug];
    var fd = new FormData();
    fd.append("file", file, file.name);
    fd.append("to", cfg.to);
    var ctrl = new AbortController();
    var timer = setTimeout(function () { ctrl.abort(); }, 90000);
    return fetch(WORKER + "/convert", { method: "POST", body: fd, signal: ctrl.signal })
      .then(function (res) {
        clearTimeout(timer);
        var ct = res.headers.get("content-type") || "";
        if (!res.ok || ct.indexOf("application/json") >= 0) {
          return res.json().catch(function () { return { error: { code: "upstream_error" } }; }).then(function (j) {
            var code = (j && j.error && j.error.code) || "upstream_error";
            if (res.status === 429) code = "rate_limited";
            if (res.status === 503) code = code === "service_not_configured" ? code : "service_not_configured";
            throw new Error(code);
          });
        }
        return res.blob().then(function (blob) {
          return [{ blob: blob, name: baseName(file.name) + "." + cfg.to }];
        });
      })
      .catch(function (e) {
        clearTimeout(timer);
        if (e.name === "AbortError") throw new Error("timeout");
        if (e instanceof TypeError) throw new Error("network");
        throw e;
      });
  }

  function run() {
    if (!files.length) { say(ERRORS.empty, "err"); return; }
    btn.disabled = true;
    resultEl.hidden = true; resultEl.innerHTML = "";
    say("بنشتغل على الملف…", "busy");
    var job;
    try {
      if (mode === "server") {
        var nm = (files[0].name || "").toLowerCase();
        if (/\.(docx|xlsx|pptx)$/.test(nm) && SERVER[slug] && SERVER[slug].to === "pdf") {
          job = convertOnServer(files[0]).catch(function (e) {
            // The browser renders Word and Excel itself, so any server failure here
            // becomes a real conversion instead of a blank page or an error message.
            // PowerPoint keeps its old behaviour.
            var code = (e && e.message) || "";
            var nm3 = (files[0].name || "").toLowerCase();
            var deck = /\.(pptx|ppt)$/.test(nm3);
            if (!deck && /\.docx$/.test(nm3)) return convertDocxRich(files[0]);
            if (!deck && /\.xlsx$/.test(nm3)) return convertXlsxRich(files[0]);
            if (!deck) return convertOfficeLocal(files[0]);
            return convertPptxRich(files[0]);
          });
        }
        else if (slug === "pdf-to-word") job = convertPdfToOfficeSmart(files[0], "docx");
        else if (slug === "pdf-to-excel") job = convertPdfToOffice(files[0], "xlsx");
        else if (slug === "pdf-to-powerpoint") job = convertPdfToOfficeSmart(files[0], "pptx");
        else job = convertOnServer(files[0]);
      }
      else if (slug === "jpg-to-pdf") job = jpgToPdf(files);
      else if (slug === "pdf-to-jpg") job = pdfToJpg(files[0], (document.getElementById("optQuality") || {}).value);
      else if (slug === "pdf-to-html") job = pdfToHtml(files[0]);
      else if (slug === "pdf-to-text") job = convertPdfToText(files[0]);
      else if (slug === "merge-pdf") job = mergePdf(files);
      else if (slug === "split-pdf") job = splitPdf(files[0], (document.getElementById("optMode") || {}).value, (document.getElementById("optRanges") || {}).value);
      else if (slug === "compress-pdf") job = compressPdf(files[0], (document.getElementById("optLevel") || {}).value);
    } catch (e) { job = Promise.reject(e); }
    job.then(function (outs) {
      say("خلص التحويل ✔", "ok");
      lastOuts = outs || [];
      resultEl.hidden = false;
      resultEl.innerHTML = "";
      var p = document.createElement("p");
      p.className = "done-line";
      var names = lastOuts.map(function (o) { return o.name + (o.meta ? " (" + o.meta + ")" : ""); }).join("، ");
      p.textContent = (lastOuts.length > 1 ? lastOuts.length + " ملفات جاهزة: " : "الملف جاهز: ") + names;
      resultEl.appendChild(p);
      var hint = document.createElement("p");
      hint.className = "done-hint";
      hint.textContent = "اضغط زرار التحميل تحت عشان تنزّل الملف.";
      resultEl.appendChild(hint);
      var label = lastOuts.length > 1 ? "تحميل الملفات (ZIP)" : "تحميل " + extLabel(lastOuts[0].name);
      btn.textContent = label;
      btn.dataset.state = "download";
      btn.disabled = false;
    }).catch(function (e) {
      var code = (e && e.message) || "upstream_error";
      say(ERRORS[code] || ("حصلت مشكلة: " + code), "err");
      btn.textContent = defaultLabel;
      btn.dataset.state = "";
    }).then(function () { if (btn.dataset.state !== "download") btn.disabled = false; });
  }

  btn.addEventListener("click", function () {
    if (btn.dataset.state === "download" && lastOuts && lastOuts.length) { downloadAll(lastOuts); return; }
    run();
  });
  renderFiles();
})();
