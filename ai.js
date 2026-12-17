(function () {
  "use strict";
  var WORKER = "https://topdf.max62076207.workers.dev";
  var MAX_ONE = 25 * 1024 * 1024;
  var MAX_CHARS = 16000;
  var OCR_PAGES = 3;

  var ERRORS = {
    file_too_large: "الملف أكبر من 25 ميجا. صغّره وحاول تاني.",
    ai_not_configured: "خدمة الذكاء الاصطناعي لسه مش مفعّلة. جرب تاني بعد شوية.",
    ai_rate_limited: "استخدمت الأداة كتير في وقت قصير. استنى شوية وحاول تاني.",
    ai_bad_request: "مش قادرين نقرا الملف ده. جرب ملف تاني.",
    ai_too_long: "المصادر طويلة على التحليل مرة واحدة. اقفل مصدر أو اتنين وجرب تاني.",
    ai_empty_text: "مفيش نص مقروء في الملف. لو الملف صور ممسوحة، ارفع الصفحات كصور.",
    ai_quota: "الحد المجاني اليومي خلص. جرب تاني بعد منتصف الليل بتوقيت UTC.",
    ai_upstream: "الموديل رجع خطأ. جرب تاني بعد شوية.",
    network: "مفيش اتصال بالسيرفر. اتأكد من النت وحاول تاني.",
    bad_file: "الملف تالف أو مش قابل للقراءة.",
    no_source: "ضيف مصدر الأول (PDF أو صورة)."
  };

  var main = document.querySelector("main.tool");
  if (!main) return;
  var input = document.getElementById("fileInput"),
      addBtn = document.getElementById("addBtn"),
      srcList = document.getElementById("srcList"),
      srcCount = document.getElementById("srcCount"),
      srcEmpty = document.getElementById("srcEmpty"),
      statusEl = document.getElementById("status"),
      resultEl = document.getElementById("result"),
      planLine = document.getElementById("planLine"),
      btnSummary = document.getElementById("btnSummary"),
      btnQuiz = document.getElementById("btnQuiz"),
      btnCards = document.getElementById("btnCards"),
      btnExplain = document.getElementById("btnExplain");
  var sources = [];
  var busy = false;
  var seq = 0;

  function loadScript(src) {
    return new Promise(function (resolve, reject) {
      var el = document.createElement("script");
      el.src = src;
      el.onload = function () { resolve(); };
      el.onerror = function () { reject(new Error("lib_failed")); };
      document.head.appendChild(el);
    });
  }

  function say(msg, kind) { statusEl.textContent = msg || ""; statusEl.className = "status" + (kind ? " " + kind : ""); }
  function fmt(b) { if (b < 1024) return b + " بايت"; if (b < 1048576) return (b / 1024).toFixed(0) + " كيلو"; return (b / 1048576).toFixed(1) + " ميجا"; }
  function extOf(name) { var i = name.lastIndexOf("."); return i < 0 ? "" : name.slice(i).toLowerCase(); }
  function esc(s) { return String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;"); }
  function setBusy(v) { busy = v; [btnSummary, btnQuiz, btnCards, btnExplain].forEach(function (b) { b.disabled = v; }); }

  /* ---------------- sources panel ---------------- */
  function renderSources() {
    srcList.innerHTML = "";
    srcCount.textContent = String(sources.length);
    srcEmpty.hidden = sources.length > 0;
    sources.forEach(function (s) {
      var li = document.createElement("li");
      li.className = "src-item" + (s.enabled ? "" : " off") + (s.state === "busy" ? " busy" : "");

      var cb = document.createElement("input");
      cb.type = "checkbox"; cb.checked = s.enabled; cb.className = "src-cb";
      cb.disabled = s.state !== "ready";
      cb.title = "استخدم المصدر ده";
      cb.onchange = function () { s.enabled = cb.checked; renderSources(); };
      li.appendChild(cb);

      var ic = document.createElement("span"); ic.className = "src-ic";
      ic.textContent = ({ pdf: "PDF", image: "صورة", docx: "DOCX", xlsx: "XLSX", pptx: "PPTX", text: "TXT" })[s.kind] || "ملف";
      li.appendChild(ic);

      var body = document.createElement("span"); body.className = "src-body";
      var nm = document.createElement("span"); nm.className = "src-name"; nm.textContent = s.name;
      var meta = document.createElement("span"); meta.className = "src-meta";
      if (s.state === "busy") meta.textContent = s.note || "بقرا…";
      else if (s.state === "error") meta.textContent = s.note || "مقدرناش نقراه";
      else meta.textContent = s.meta;
      body.appendChild(nm); body.appendChild(meta);
      li.appendChild(body);

      if (s.state === "ready" && s.text) {
        var eye = document.createElement("button");
        eye.type = "button"; eye.className = "ico-btn"; eye.textContent = "👁"; eye.title = "اعرض النص اللي اتقرأ";
        eye.onclick = function () {
          var pre = li.querySelector(".src-text");
          if (pre) { pre.remove(); return; }
          pre = document.createElement("pre");
          pre.className = "src-text";
          pre.textContent = s.text.slice(0, 4000);
          li.appendChild(pre);
        };
        li.appendChild(eye);
      }
      var del = document.createElement("button");
      del.type = "button"; del.className = "ico-btn"; del.textContent = "✕"; del.title = "شيل المصدر";
      del.onclick = function () { sources = sources.filter(function (x) { return x.id !== s.id; }); renderSources(); };
      li.appendChild(del);

      srcList.appendChild(li);
    });
  }

  var _renderSources = renderSources;
  renderSources = function () { _renderSources(); updatePlan(); };

  var TEXT_EXT = [".txt", ".csv", ".md", ".json", ".tsv"];
  var LEGACY = { ".doc": "Word قديم", ".xls": "Excel قديم", ".ppt": "PowerPoint قديم" };

  function addSource(file) {
    var ext = extOf(file.name);
    var isPdf = ext === ".pdf";
    var isImg = ext === ".jpg" || ext === ".jpeg" || ext === ".png" || ext === ".webp";
    var isDocx = ext === ".docx", isXlsx = ext === ".xlsx", isPptx = ext === ".pptx";
    var isText = TEXT_EXT.indexOf(ext) >= 0;
    if (!isPdf && !isImg && !isDocx && !isXlsx && !isPptx && !isText) {
      if (LEGACY[ext]) {
        say("ملف " + LEGACY[ext] + " («" + file.name + "») مش مدعوم. احفظه بصيغة " +
            (ext === ".doc" ? ".docx" : ext === ".xls" ? ".xlsx" : ".pptx") + " وجرّبه تاني.", "err");
      } else {
        say("نوع الملف «" + file.name + "» مش مدعوم. المدعوم: PDF، صور JPG/PNG، Word (.docx)، Excel (.xlsx)، PowerPoint (.pptx)، وملفات نصية (.txt أو .csv أو .md).", "err");
      }
      return Promise.resolve();
    }
    if (file.size > MAX_ONE) { say("الملف «" + file.name + "» أكبر من 25 ميجا.", "err"); return Promise.resolve(); }

    var kind = isPdf ? "pdf" : isImg ? "image" : isDocx ? "docx" : isXlsx ? "xlsx" : isPptx ? "pptx" : "text";
    var src = { id: "s" + (++seq), name: file.name, kind: kind, size: file.size, text: "", enabled: true, state: "busy", note: "بقرا…", meta: "" };
    sources.push(src);
    renderSources();
    var job = isPdf ? readPdfSource(file, src) : isImg ? readImageSource(file, src) : readOfficeSource(file, src);
    return job.then(function () {
      if (src.state !== "error") { src.state = "ready"; src.enabled = true; }
      renderSources();
      if (window.PDFC_AUTH && PDFC_AUTH.signedIn() && src.text) {
        PDFC_AUTH.saveSource({ name: src.name, kind: src.kind, chars: src.text.length, text: src.text.slice(0, 20000) });
      }
    }).catch(function () {
      src.state = "error"; src.note = "مقدرناش نقرا الملف";
      renderSources();
    });
  }

  function readImageSource(file, src) {
    return downscaleImage(file).then(function (dataUrl) {
      src.note = "بنقرا النص من الصورة…";
      renderSources();
      return ocrImage(dataUrl).then(function (text) {
        text = normalizeArabicText(text);
        if (!text || text.replace(/\s/g, "").length < 15) {
          src.state = "error"; src.note = "مفيش نص واضح في الصورة";
          return;
        }
        src.text = text;
        src.meta = "صورة — " + text.length.toLocaleString("ar-EG") + " حرف";
      });
    });
  }

  function readPdfSource(file, src) {
    return pdfjs().then(function (pdfjsLib) {
      return readFileBytes(file).then(function (bytes) {
        return pdfjsLib.getDocument({ data: bytes }).promise;
      }).then(function (doc) {
        src.pages = doc.numPages;
        return extractPdfText(doc, src).then(function (text) {
          if (text.replace(/\s/g, "").length >= 60) {
            src.text = text;
            src.meta = doc.numPages + " صفحة — " + text.length.toLocaleString("ar-EG") + " حرف";
            return;
          }
          // scanned PDF: try OCR on the first pages
          src.note = "ملف ممسوح — بنقرا أول " + OCR_PAGES + " صفحات كصور…";
          renderSources();
          return ocrPdfPages(doc, Math.min(OCR_PAGES, doc.numPages)).then(function (ocrText) {
            if (!ocrText || ocrText.replace(/\s/g, "").length < 40) {
              src.state = "error"; src.note = "مفيش نص مقروء — ارفع الصفحات كصور";
              return;
            }
            src.text = ocrText;
            src.meta = "ممسوح — اتقرأ أول " + Math.min(OCR_PAGES, doc.numPages) + " صفحات كصور";
          });
        });
      });
    });
  }

  var zipP = null;
  function zipLib() {
    if (!zipP) zipP = import("./jszip.min.js").then(function (m) {
      var cands = [window.JSZip, m && m.default, m, m && m.default && m.default.default];
      for (var i = 0; i < cands.length; i++) {
        if (cands[i] && typeof cands[i].loadAsync === "function") return cands[i];
      }
      throw new Error("jszip");
    });
    return zipP;
  }
  function readTextFile(file) {
    return new Promise(function (res, rej) {
      var r = new FileReader();
      r.onload = function () { res(String(r.result || "")); };
      r.onerror = function () { rej(new Error("read")); };
      r.readAsText(file);
    });
  }
  function unxml(s) {
    return String(s).replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, "&");
  }
  function xmlText(xml) {
    var s = String(xml);
    s = s.replace(/<w:tab\/>/g, "\t");
    s = s.replace(/<w:br[^>]*\/>/g, "\n");
    s = s.replace(/<\/w:p>/g, "\n");
    s = s.replace(/<\/a:p>/g, "\n");
    s = s.replace(/<[^>]+>/g, "");
    s = unxml(s);
    return s.replace(/[ \t]+\n/g, "\n").replace(/\n{3,}/g, "\n\n").trim();
  }
  function readDocx(file) {
    return zipLib().then(function (JSZip) { return JSZip.loadAsync(file); }).then(function (zip) {
      var f = zip.file("word/document.xml");
      if (!f) throw new Error("docx");
      return f.async("string");
    }).then(xmlText);
  }
  function readPptx(file) {
    return zipLib().then(function (JSZip) { return JSZip.loadAsync(file); }).then(function (zip) {
      var names = Object.keys(zip.files).filter(function (n) { return /^ppt\/slides\/slide\d+\.xml$/.test(n); });
      names.sort(function (a, b) { return parseInt(a.replace(/\D/g, ""), 10) - parseInt(b.replace(/\D/g, ""), 10); });
      var chain = Promise.resolve(), out = [];
      names.forEach(function (n) {
        chain = chain.then(function () { return zip.file(n).async("string"); }).then(function (xml) {
          var t = xmlText(xml);
          if (t) out.push(t);
        });
      });
      return chain.then(function () { return out.join("\n\n"); });
    });
  }
  function readXlsx(file) {
    return zipLib().then(function (JSZip) { return JSZip.loadAsync(file); }).then(function (zip) {
      var shared = [];
      var sst = zip.file("xl/sharedStrings.xml");
      var chain = sst ? sst.async("string").then(function (xml) {
        var items = xml.match(/<si>[\s\S]*?<\/si>/g) || [];
        items.forEach(function (si) {
          var ts = si.match(/<t[^>]*>[\s\S]*?<\/t>/g) || [];
          shared.push(unxml(ts.map(function (t) { return t.replace(/<[^>]+>/g, ""); }).join("")));
        });
      }) : Promise.resolve();
      return chain.then(function () {
        var sheets = Object.keys(zip.files).filter(function (n) { return /^xl\/worksheets\/sheet\d+\.xml$/.test(n); });
        sheets.sort(function (a, b) { return parseInt(a.replace(/\D/g, ""), 10) - parseInt(b.replace(/\D/g, ""), 10); });
        var c2 = Promise.resolve(), out = [];
        sheets.forEach(function (n, i) {
          c2 = c2.then(function () { return zip.file(n).async("string"); }).then(function (xml) {
            var rows = xml.match(/<row[\s\S]*?<\/row>/g) || [];
            var lines = [];
            rows.forEach(function (row) {
              var cells = row.match(/<c[^>]*>[\s\S]*?<\/c>/g) || [];
              var vals = [];
              cells.forEach(function (c) {
                var v = c.match(/<v>([\s\S]*?)<\/v>/);
                if (/t="s"/.test(c) && v) { vals.push(shared[parseInt(v[1], 10)] || ""); return; }
                var is = c.match(/<is>[\s\S]*?<\/is>/);
                if (is) {
                  var ts = is[0].match(/<t[^>]*>[\s\S]*?<\/t>/g) || [];
                  vals.push(unxml(ts.map(function (t) { return t.replace(/<[^>]+>/g, ""); }).join("")));
                  return;
                }
                if (v) vals.push(unxml(v[1]));
              });
              var line = vals.join(" | ").trim();
              if (line) lines.push(line);
            });
            if (lines.length) out.push((sheets.length > 1 ? "ورقة " + (i + 1) + "\n" : "") + lines.join("\n"));
          });
        });
        return c2.then(function () { return out.join("\n\n"); });
      });
    });
  }
  function readOfficeSource(file, src) {
    var label = { docx: "Word", xlsx: "Excel", pptx: "PowerPoint", text: "ملف نصي" }[src.kind] || "ملف";
    var job = src.kind === "docx" ? readDocx(file) : src.kind === "xlsx" ? readXlsx(file) : src.kind === "pptx" ? readPptx(file) : readTextFile(file);
    return job.then(function (text) {
      text = normalizeArabicText(text);
      if (!text || text.replace(/\s/g, "").length < 20) {
        src.state = "error"; src.note = "مفيش نص مقروء في الملف";
        return;
      }
      src.text = text;
      src.meta = label + " — " + text.length.toLocaleString("ar-EG") + " حرف";
    });
  }

  /* ---------------- extraction helpers ---------------- */
  var pdfjsP = null;
  function pdfjs() {
    if (!pdfjsP) pdfjsP = import("./pdf.min.js").then(function (m) {
      m.GlobalWorkerOptions.workerSrc = "./pdf.worker.min.js"; return m;
    });
    return pdfjsP;
  }
  function readFileBytes(file) {
    return new Promise(function (res, rej) {
      var r = new FileReader();
      r.onload = function () { res(new Uint8Array(r.result)); };
      r.onerror = function () { rej(new Error("read")); };
      r.readAsArrayBuffer(file);
    });
  }
  function normalizeArabicText(t) {
    var s = String(t || "");
    try { s = s.normalize("NFKC"); } catch (e) {}
    return s.replace(/[\u200e\u200f\u202a-\u202e\u2066-\u2069\u061c]/g, "")
            .replace(/[\u00a0\u2007\u202f]/g, " ")
            .replace(/[ \t]+\n/g, "\n")
            .replace(/\n{3,}/g, "\n\n");
  }
  function isArabicLine(s) {
    var ar = (s.match(/[\u0600-\u06FF\u0750-\u077F\uFB50-\uFEFF]/g) || []).length;
    var la = (s.match(/[A-Za-z]/g) || []).length;
    return ar > la;
  }
  function joinLine(parts, rtl) {
    // Arabic PDFs often store glyph runs in visual order: walk the line in the
    // line's reading direction, and insert a space only where there is a real gap.
    parts.sort(function (a, b) { return rtl ? b.x - a.x : a.x - b.x; });
    var out = "";
    for (var i = 0; i < parts.length; i++) {
      var p = parts[i], prev = parts[i - 1];
      if (prev) {
        var gap = rtl ? (prev.x - (p.x + p.w)) : (p.x - (prev.x + prev.w));
        var bothLatin = /[A-Za-z0-9]$/.test(prev.s) && /^[A-Za-z0-9]/.test(p.s);
        var arPair = /[\u0600-\u06FF]$/.test(prev.s) && /^[\u0600-\u06FF]/.test(p.s);
        var needSpace = gap > (arPair ? 4.2 : 1.5) || bothLatin || /\s$/.test(prev.s) || /^\s/.test(p.s);
        if (needSpace) out += " ";
      }
      out += p.s;
    }
    return out.replace(/[ \t]+/g, " ").trim();
  }
  function extractPdfText(doc, src) {
    var total = doc.numPages, out = [], chars = 0, chain = Promise.resolve();
    for (var n = 1; n <= total && chars < MAX_CHARS + 2000; n++) {
      (function (pageNo) {
        chain = chain.then(function () {
          if (src) { src.note = "بقرا صفحة " + pageNo + " من " + total + "…"; renderSources(); }
          return doc.getPage(pageNo).then(function (page) { return page.getTextContent(); }).then(function (tc) {
            var lines = {}, order = [];
            tc.items.forEach(function (it) {
              if (!it.str || !it.str.length) return;
              var y = Math.round(it.transform[5] / 3) * 3;
              if (!lines[y]) { lines[y] = []; order.push(y); }
              lines[y].push({ x: it.transform[4], w: it.width || 0, s: it.str });
            });
            order.sort(function (a, b) { return b - a; });
            var body = order.map(function (y) {
              var parts = lines[y];
              var probe = parts.map(function (p) { return p.s; }).join("");
              return joinLine(parts, isArabicLine(probe));
            }).filter(Boolean).join("\n");
            if (body) { out.push(body); chars += body.length; }
          });
        });
      })(n);
    }
    return chain.then(function () { return normalizeArabicText(out.join("\n\n")); });
  }
  function ocrPdfPages(doc, maxPages) {
    var out = [], chain = Promise.resolve();
    for (var n = 1; n <= maxPages; n++) {
      (function (pageNo) {
        chain = chain.then(function () {
          return doc.getPage(pageNo).then(function (page) {
            var vp = page.getViewport({ scale: 1.7 });
            var c = document.createElement("canvas");
            c.width = Math.min(1600, Math.round(vp.width));
            c.height = Math.round(vp.height * (c.width / vp.width));
            var ctx = c.getContext("2d");
            ctx.fillStyle = "#fff"; ctx.fillRect(0, 0, c.width, c.height);
            return page.render({ canvasContext: ctx, viewport: page.getViewport({ scale: c.width / vp.width }) }).promise.then(function () {
              return ocrImage(c.toDataURL("image/jpeg", 0.85));
            });
          }).then(function (t) { if (t) out.push(t); });
        });
      })(n);
    }
    return chain.then(function () { return normalizeArabicText(out.join("\n\n")); });
  }
  function downscaleImage(file) {
    return new Promise(function (res, rej) {
      var url = URL.createObjectURL(file);
      var img = new Image();
      img.onload = function () {
        var maxSide = 1600, w = img.naturalWidth, h = img.naturalHeight;
        var scale = Math.min(1, maxSide / Math.max(w, h));
        var cw = Math.max(1, Math.round(w * scale)), ch = Math.max(1, Math.round(h * scale));
        var c = document.createElement("canvas"); c.width = cw; c.height = ch;
        var ctx = c.getContext("2d");
        ctx.fillStyle = "#fff"; ctx.fillRect(0, 0, cw, ch);
        ctx.drawImage(img, 0, 0, cw, ch);
        var data = c.toDataURL("image/jpeg", 0.86);
        URL.revokeObjectURL(url);
        res(data);
      };
      img.onerror = function () { URL.revokeObjectURL(url); rej(new Error("img")); };
      img.src = url;
    });
  }

  /* ---------------- network ---------------- */
  function postJSON(path, body) {
    return fetch(WORKER + path, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(body)
    }).then(function (r) {
      return r.text().then(function (t) {
        var j = null;
        try { j = JSON.parse(t); } catch (e) {}
        if (!r.ok) throw new Error((j && j.error && j.error.code) || "ai_upstream");
        if (!j) throw new Error("ai_upstream");
        return j;
      });
    });
  }
  function ocrImage(dataUrl) {
    return postJSON("/ocr", { image: dataUrl }).then(function (j) { return j.text || ""; });
  }

  /* ---------------- plan: how many questions/cards ---------------- */
  var HEAD_RE = /^(?:[\(\[]?\d{1,2}[\)\].\-–]\s+|(?:الفصل|الباب|المبحث|المحاضرة|الوحدة|القسم|الجزء|المقدمة|الخاتمة|المراجع|التمارين|أسئلة)(?=[\s:：]|$)|[IVXLC]{1,5}[\.\)]\s+|#{1,6}\s+)/;
  var PUNCT_END = /[.،:؛!؟]$/;

  function splitSections(text) {
    var lines = String(text || "").replace(/\r/g, "").split("\n");
    var marks = [], i, l;
    for (i = 0; i < lines.length; i++) {
      l = lines[i].trim();
      if (!l || l.length > 90) continue;
      var next = lines[i + 1] ? lines[i + 1].trim() : "";
      var prev = lines[i - 1] ? lines[i - 1].trim() : "";
      var head = false;
      if (HEAD_RE.test(l)) head = true;
      else if (l.length <= 60 && !/[.،؛!؟]/.test(l) && l.split(/\s+/).length >= 2) {
        if (next.length >= 60) head = true;
        else if (l.length <= 48 && prev === "") head = true;
      }
      if (head) marks.push(i);
    }
    var secs = [];
    if (marks.length >= 2) {
      for (i = 0; i < marks.length; i++) {
        var start = marks[i], end = i + 1 < marks.length ? marks[i + 1] : lines.length;
        var title = lines[start].trim().replace(/\s+/g, " ").slice(0, 70);
        var body = lines.slice(start + 1, end).join("\n").trim();
        if (body.length < 80) continue;
        secs.push({ title: title, text: body });
      }
    }
    if (secs.length < 2) {
      var blocks = String(text || "").split(/\n{2,}/).map(function (b) { return b.trim(); }).filter(Boolean);
      var buf = "", n = 0;
      secs = [];
      var flush = function () {
        if (buf.trim().length > 0) { secs.push({ title: "جزء " + (n + 1), text: buf.trim() }); n++; buf = ""; }
      };
      for (i = 0; i < blocks.length; i++) {
        buf += (buf ? "\n\n" : "") + blocks[i];
        if (buf.length >= Math.max(650, Math.min(1300, String(text || "").length / 4))) flush();
      }
      flush();
      if (secs.length < 2) secs = [{ title: "الملف كله", text: String(text || "").trim() }];
    }
    if (secs.length > 24) {
      var merged = [], groupSize = Math.ceil(secs.length / 24);
      for (i = 0; i < secs.length; i += groupSize) {
        var chunk = secs.slice(i, i + groupSize);
        merged.push({
          title: chunk[0].title,
          text: chunk.map(function (c) { return c.text; }).join("\n\n")
        });
      }
      secs = merged;
    }
    secs.forEach(function (sc, idx) {
      if (!/[\u0621-\u064Aa-zA-Z]/.test(sc.title || "")) sc.title = "جزء " + (idx + 1);
      sc.chars = sc.text.length;
    });
    return secs;
  }

  function clamp(n, lo, hi) { return Math.max(lo, Math.min(hi, Math.round(n))); }

  function makePlan(text) {
    var secs = splitSections(text);
    var total = 0;
    secs.forEach(function (s) { total += s.chars; });
    var ns = secs.length;
    var q = clamp(ns * 1.5 + total / 1800, 6, 30);
    var c = clamp(ns * 2 + total / 2400, 8, 40);
    if (q < ns) q = Math.min(30, ns);
    if (c < ns * 2) c = Math.min(40, ns * 2);
    return { sections: secs, questions: q, cards: c, chars: total };
  }

  function arPlural(n, one, two, few, many) {
    if (n === 1) return one;
    if (n === 2) return two;
    if (n >= 3 && n <= 10) return n + " " + few;
    return n + " " + many;
  }
  function qLabel(n) { return arPlural(n, "سؤال واحد", "سؤالين", "أسئلة", "سؤال"); }
  function cLabel(n) { return arPlural(n, "بطاقة واحدة", "بطاقتين", "بطاقات", "بطاقة"); }
  function sLabel(n) { return arPlural(n, "قسم واحد", "قسمين", "أقسام", "قسم"); }

  var currentPlan = null;

  function updatePlan() {
    var on = sources.filter(function (s) { return s.enabled && s.text; });
    if (!on.length) {
      currentPlan = null;
      if (planLine) { planLine.hidden = true; planLine.textContent = ""; }
      var q0 = btnQuiz && btnQuiz.querySelector(".ai-sub"); if (q0) q0.textContent = "";
      var c0 = btnCards && btnCards.querySelector(".ai-sub"); if (c0) c0.textContent = "";
      return;
    }
    var text = on.map(function (s) { return s.text; }).join("\n\n");
    currentPlan = makePlan(text);
    if (planLine) {
      planLine.hidden = false;
      planLine.textContent = "هعمل " + qLabel(currentPlan.questions) + " و" + cLabel(currentPlan.cards) +
        "، موزّعين على " + sLabel(currentPlan.sections.length) + " في الملف.";
    }
    var qs = btnQuiz && btnQuiz.querySelector(".ai-sub");
    if (qs) qs.textContent = qLabel(currentPlan.questions) + " من ملفك";
    var cs = btnCards && btnCards.querySelector(".ai-sub");
    if (cs) cs.textContent = cLabel(currentPlan.cards) + " من ملفك";
  }

  /* ---------------- generate ---------------- */
  function buildText() {
    var on = sources.filter(function (s) { return s.enabled && s.text; });
    if (!on.length) return null;
    var parts = [], total = 0, truncated = false;
    for (var i = 0; i < on.length; i++) {
      var head = (i ? "\n\n" : "") + "=== المصدر " + (i + 1) + ": " + on[i].name + " ===\n";
      var remain = MAX_CHARS - total - head.length;
      if (remain < 300) { truncated = true; break; }
      var t = on[i].text;
      if (t.length > remain) { t = t.slice(0, remain); truncated = true; }
      parts.push(head + t); total += head.length + t.length;
    }
    return { text: parts.join(""), truncated: truncated, count: on.length };
  }

  function generate(mode) {
    if (busy) return;
    var built = buildText();
    if (!built) { say(ERRORS.no_source, "err"); return; }
    var plan = currentPlan || makePlan(built.text);
    var labels = { summary: "بكتب الملخص…", quiz: "بجهّز " + qLabel(plan.questions) + "…", flashcards: "بجهّز " + cLabel(plan.cards) + "…", explain: "بكتب الشرح…" };
    var payload = { mode: mode, text: built.text };
    if (mode === "quiz" || mode === "flashcards") {
      payload.count = mode === "quiz" ? plan.questions : plan.cards;
      payload.sections = plan.sections.map(function (s) {
        return { title: s.title, chars: s.chars, text: s.text.slice(0, 2400) };
      });
    }
    setBusy(true);
    resultEl.hidden = true; resultEl.innerHTML = "";
    say(labels[mode] + " (" + built.count + " مصدر)", "busy");
    var started = Date.now();
    postJSON("/ai", payload)
      .then(function (j) {
        say("خلص في " + Math.round((Date.now() - started) / 1000) + " ثانية.", "ok");
        showResult(j);
        if (window.PDFC_AUTH && PDFC_AUTH.signedIn()) {
          PDFC_AUTH.saveResult({
            mode: mode,
            text: (j.text || "").slice(0, 20000),
            sources: sources.filter(function (s) { return s.enabled && s.text; }).map(function (s) { return s.name; })
          }).then(refreshSaved);
        }
      })
      .catch(function (e) {
        var code = (e && e.message && ERRORS[e.message]) ? e.message : "ai_upstream";
        if (e && e.message === "Failed to fetch") code = "network";
        say(ERRORS[code] || ERRORS.ai_upstream, "err");
      })
      .then(function () { setBusy(false); });
  }

  /* ---------------- rendering ---------------- */
  function inline(s) {
    return s.replace(/\*\*([^*]+)\*\*/g, "<strong>$1</strong>").replace(/`([^`]+)`/g, "<code>$1</code>");
  }
  function md(src) {
    var lines = esc(src).split(/\r?\n/);
    var html = [], para = [], listType = null, listItems = [];
    function flushPara() { if (para.length) { html.push("<p>" + inline(para.join(" ")) + "</p>"); para = []; } }
    function flushList() {
      if (listType) { html.push("<" + listType + ">" + listItems.map(function (x) { return "<li>" + inline(x) + "</li>"; }).join("") + "</" + listType + ">"); listType = null; listItems = []; }
    }
    lines.forEach(function (raw) {
      var t = raw.trim();
      if (!t) { flushPara(); flushList(); return; }
      var h = t.match(/^(#{1,6})\s+(.*)$/);
      if (h) { flushPara(); flushList(); var lv = Math.min(4, h[1].length + 1); html.push("<h" + lv + ">" + inline(h[2]) + "</h" + lv + ">"); return; }
      if (/^---+$/.test(t)) { flushPara(); flushList(); html.push("<hr>"); return; }
      var ul = t.match(/^[-*•]\s+(.*)$/);
      if (ul) { flushPara(); if (listType !== "ul") { flushList(); listType = "ul"; } listItems.push(ul[1]); return; }
      var ol = t.match(/^\d+[.)]\s+(.*)$/);
      if (ol) { flushPara(); if (listType !== "ol") { flushList(); listType = "ol"; } listItems.push(ol[1]); return; }
      flushList(); para.push(t);
    });
    flushPara(); flushList();
    return html.join("\n");
  }

  function copyBtn(text) {
    var b = document.createElement("button");
    b.className = "ai-copy"; b.type = "button"; b.textContent = "انسخ النص";
    b.onclick = function () {
      var done = function () { b.textContent = "اتنسخ ✓"; setTimeout(function () { b.textContent = "انسخ النص"; }, 1800); };
      if (navigator.clipboard && navigator.clipboard.writeText) navigator.clipboard.writeText(text).then(done, function () {});
      else {
        var ta = document.createElement("textarea"); ta.value = text; document.body.appendChild(ta); ta.select();
        try { document.execCommand("copy"); done(); } catch (e) {}
        ta.remove();
      }
    };
    return b;
  }

  function pdfButton(kind, j) {
    var b = document.createElement("button");
    b.className = "ai-copy ai-pdf"; b.type = "button"; b.textContent = "نزّل PDF";
    b.onclick = function () {
      var html = "", title = "ملخص من ToPdf", sub = "";
      var stamp = new Date().toLocaleDateString("ar-EG", { year: "numeric", month: "long", day: "numeric" });
      var names = sources.filter(function (s) { return s.enabled && s.text; }).map(function (s) { return s.name; });
      var srcLine = names.length ? "المصادر: " + names.join("، ") : "";
      if (kind === "quiz" && j.quiz && j.quiz.questions) {
        title = "كويز مراجعة (" + j.quiz.questions.length + " سؤال)";
        html = j.quiz.questions.map(function (q, i) {
          return '<div class="qa"><p class="q">' + (i + 1) + ". " + esc(q.q) + '</p><p class="a">' + esc(q.a || "—") + "</p></div>";
        }).join("");
      } else if (kind === "cards" && j.cards) {
        title = "بطاقات مذاكرة (" + j.cards.length + " بطاقة)";
        html = j.cards.map(function (c, i) {
          return '<div class="qa"><p class="q">' + (i + 1) + ". " + esc(c.front) + '</p><p class="a">' + esc(c.back || "—") + "</p></div>";
        }).join("");
      } else {
        title = kind === "explain" ? "شرح مبسّط" : "ملخص";
        html = md(j.text || "");
      }
      sub = [srcLine, stamp].filter(Boolean).join(" — ");
      var name = (title || "pEdf").replace(/[\\/:*?"<>|\s]+/g, "-").slice(0, 60) + ".pdf";
      b.disabled = true;
      say("بنجهز ملف الـ PDF…", "busy");
      loadScript("./ai-pdf.js?v=1").then(function () {
        if (!window.AIpdf) throw new Error("lib_failed");
        return window.AIpdf.download({ title: title, sub: sub, html: html }, name);
      }).then(function () {
        say("ملف الـ PDF نزل على جهازك ✔", "ok");
      }).catch(function () {
        say("مش قادر أجهز ملف الـ PDF دلوقتي. جرب تاني.", "err");
      }).then(function () { b.disabled = false; });
    };
    return b;
  }

  function actionRow(kind, j, plainText) {
    var row = document.createElement("div");
    row.className = "result-actions";
    row.appendChild(copyBtn(plainText));
    row.appendChild(pdfButton(kind, j));
    return row;
  }

  function showResult(j) {
    resultEl.innerHTML = "";
    resultEl.hidden = false;
    var meta = document.createElement("p");
    meta.className = "meta";
    var bits = [];
    if (j.chars_in) bits.push(j.chars_in.toLocaleString("ar-EG") + " حرف من المصادر");
    if (j.truncated) bits.push("المصادر طويلة، اتحلل الجزء الأول");
    meta.textContent = bits.join(" — ");

    if (j.mode === "quiz" && j.quiz && j.quiz.questions && j.quiz.questions.length) {
      var wrap = document.createElement("div");
      wrap.className = "quiz";
      var allBtn = document.createElement("button");
      allBtn.type = "button"; allBtn.className = "ai-copy"; allBtn.textContent = "اعرض كل الإجابات";
      var shown = false;
      j.quiz.questions.forEach(function (q, i) {
        var card = document.createElement("div"); card.className = "quiz-card";
        if (q.sec) {
          var secTxt = String(q.sec).replace(/\*\*/g, "").replace(/^[#\s*]+|[#\s*]+$/g, "").trim();
          if (secTxt) { var sc = document.createElement("span"); sc.className = "quiz-sec"; sc.textContent = secTxt; card.appendChild(sc); }
        }
        var qt = document.createElement("p"); qt.className = "quiz-q";
        qt.innerHTML = "<span class='quiz-n'>" + (i + 1) + "</span> " + inline(esc(q.q));
        var ab = document.createElement("button"); ab.type = "button"; ab.className = "quiz-reveal"; ab.textContent = "اعرض الإجابة";
        var at = document.createElement("p"); at.className = "quiz-a"; at.hidden = true; at.innerHTML = inline(esc(q.a || "—"));
        ab.onclick = function () { at.hidden = !at.hidden; ab.textContent = at.hidden ? "اعرض الإجابة" : "اخفي الإجابة"; };
        card.appendChild(qt); card.appendChild(ab); card.appendChild(at);
        wrap.appendChild(card);
      });
      allBtn.onclick = function () {
        shown = !shown;
        Array.prototype.forEach.call(wrap.querySelectorAll(".quiz-a"), function (a) { a.hidden = !shown; });
        Array.prototype.forEach.call(wrap.querySelectorAll(".quiz-reveal"), function (b) { b.textContent = shown ? "اخفي الإجابة" : "اعرض الإجابة"; });
        allBtn.textContent = shown ? "اخفي كل الإجابات" : "اعرض كل الإجابات";
      };
      wrap.appendChild(allBtn);
      resultEl.appendChild(meta);
      resultEl.appendChild(wrap);
      resultEl.appendChild(actionRow("quiz", j, j.quiz.questions.map(function (q, i) { return (q.sec ? "[" + q.sec + "] " : "") + (i + 1) + ". " + q.q + "\nالإجابة: " + q.a; }).join("\n\n")));
      return;
    }

    if (j.mode === "flashcards" && j.cards && j.cards.length) {
      resultEl.appendChild(meta);
      resultEl.appendChild(flashcards(j.cards));
      resultEl.appendChild(actionRow("cards", j, j.cards.map(function (c, i) { return (i + 1) + ". " + c.front + "\n" + c.back; }).join("\n\n")));
      return;
    }

    var body = document.createElement("div");
    body.className = "ai-out";
    body.innerHTML = md(j.text || "");
    resultEl.appendChild(meta);
    resultEl.appendChild(body);
    resultEl.appendChild(actionRow(j.mode === "explain" ? "explain" : "summary", j, j.text || ""));
  }

  function flashcards(cards) {
    var wrap = document.createElement("div");
    wrap.className = "fc-wrap";
    var idx = 0, flipped = false;
    var prog = document.createElement("div"); prog.className = "fc-progress";
    var card = document.createElement("button"); card.type = "button"; card.className = "fc-card";
    var face = document.createElement("span"); face.className = "fc-face";
    var hint = document.createElement("span"); hint.className = "fc-hint";
    card.appendChild(face); card.appendChild(hint);
    var nav = document.createElement("div"); nav.className = "fc-nav";
    var prev = document.createElement("button"); prev.type = "button"; prev.className = "fc-btn"; prev.textContent = "→ السابق";
    var next = document.createElement("button"); next.type = "button"; next.className = "fc-btn fc-next"; next.textContent = "التالي ←";
    nav.appendChild(prev); nav.appendChild(next);

    function paint() {
      var c = cards[idx];
      prog.textContent = "بطاقة " + (idx + 1) + " من " + cards.length;
      face.textContent = flipped ? (c.back || "—") : (c.front || "—");
      card.className = "fc-card" + (flipped ? " flipped" : "");
      hint.textContent = flipped ? "الإجابة — دوس ترجع للسؤال" : "دوس على البطاقة تعرض الإجابة";
      prev.disabled = idx === 0; next.disabled = idx === cards.length - 1;
    }
    card.onclick = function () { flipped = !flipped; paint(); };
    prev.onclick = function () { if (idx > 0) { idx--; flipped = false; paint(); } };
    next.onclick = function () { if (idx < cards.length - 1) { idx++; flipped = false; paint(); } };
    wrap.appendChild(prog); wrap.appendChild(card); wrap.appendChild(nav);
    paint();
    return wrap;
  }

  /* ---------------- events ---------------- */
  addBtn.addEventListener("click", function () { if (!busy) input.click(); });
  input.addEventListener("change", function () {
    var files = Array.prototype.slice.call(input.files || []);
    input.value = "";
    if (!files.length) return;
    say("بضيف " + files.length + " مصدر…", "busy");
    setBusy(true);
    var chain = Promise.resolve();
    files.forEach(function (f) { chain = chain.then(function () { return addSource(f); }); });
    chain.then(function () {
      setBusy(false);
      var ready = sources.filter(function (s) { return s.state === "ready"; }).length;
      var bad = sources.filter(function (s) { return s.state === "error"; }).length;
      if (ready) say("المصادر جاهزة (" + ready + "). اختار ملخص أو كويز أو بطاقات أو شرح.", "ok");
      else if (bad) say("مقدرناش نقرا المصادر دي. جرب ملف تاني أو صور أوضح.", "err");
      else say("");
    });
  });

  btnSummary.addEventListener("click", function () { generate("summary"); });
  btnQuiz.addEventListener("click", function () { generate("quiz"); });
  btnCards.addEventListener("click", function () { generate("flashcards"); });
  btnExplain.addEventListener("click", function () { generate("explain"); });

  var savedWrap = document.getElementById("savedWrap"), savedList = document.getElementById("savedList");
  var MODE_LABEL = { summary: "ملخص", quiz: "كويز", flashcards: "بطاقات", explain: "شرح" };

  function refreshSaved() {
    if (!savedWrap || !window.PDFC_AUTH || !PDFC_AUTH.signedIn()) {
      if (savedWrap) savedWrap.hidden = true;
      return;
    }
    PDFC_AUTH.listResults(6).then(function (rows) {
      savedList.innerHTML = "";
      if (!rows.length) { savedWrap.hidden = true; return; }
      rows.forEach(function (r) {
        var li = document.createElement("li");
        li.className = "saved-item";
        var t = document.createElement("span");
        t.textContent = (MODE_LABEL[r.mode] || r.mode) + (r.sources && r.sources.length ? " — " + r.sources.join("، ") : "");
        var m = document.createElement("span");
        m.className = "meta";
        try { m.textContent = new Date(r.createdAt && r.createdAt.seconds ? r.createdAt.seconds * 1000 : Date.now()).toLocaleDateString("ar-EG"); } catch (e) { m.textContent = ""; }
        li.appendChild(t); li.appendChild(m);
        li.onclick = function () { showResult({ mode: r.mode, text: r.text, chars_in: (r.text || "").length }); };
        savedList.appendChild(li);
      });
      savedWrap.hidden = false;
    });
  }

  if (window.PDFC_AUTH) { PDFC_AUTH.onChange(refreshSaved); refreshSaved(); }
  else {
    // auth.js may load after this file; retry once the DOM is idle
    window.addEventListener("load", function () { if (window.PDFC_AUTH) { PDFC_AUTH.onChange(refreshSaved); refreshSaved(); } });
  }

  renderSources();
})();
