/* Scanned PDF -> text, in the browser, with Arabic OCR (tesseract.js).
   Pages are rendered to a canvas, cleaned up (greyscale, contrast, a small
   deskew) and read with the Arabic + English models. Nothing is uploaded. */
(function () {
  var CDN = "https://cdn.jsdelivr.net/npm/tesseract.js@5.1.1/dist/";
  var CORE = "https://cdn.jsdelivr.net/npm/tesseract.js-core@5.1.1/";
  var LANG = "https://tessdata.projectnaptha.com/4.0.0";
  var LANG_BEST = "https://cdn.jsdelivr.net/gh/tesseract-ocr/tessdata_best@main";
  var workerP = null, workerModel = "", cancelled = false;

  function loadScript(src) {
    return new Promise(function (resolve, reject) {
      var el = document.createElement("script");
      el.src = src;
      el.onload = function () { resolve(); };
      el.onerror = function () { reject(new Error("ocr_lib_failed")); };
      document.head.appendChild(el);
    });
  }
  function pdfjs() {
    var p = window.pdfjsLib ? Promise.resolve(window.pdfjsLib)
      : import("./pdf.min.js").then(function (m) { return m; });
    return p.then(function (lib) {
      if (lib && lib.GlobalWorkerOptions && !lib.GlobalWorkerOptions.workerSrc) {
        lib.GlobalWorkerOptions.workerSrc = "./pdf.worker.min.js";
      }
      return lib;
    });
  }
  function readBytes(file) {
    return new Promise(function (resolve, reject) {
      var fr = new FileReader();
      fr.onload = function () { resolve(new Uint8Array(fr.result)); };
      fr.onerror = function () { reject(new Error("bad_file")); };
      fr.readAsArrayBuffer(file);
    });
  }

  /* greyscale + contrast stretch, and a rough skew estimate by testing a few
     angles on a downscaled copy */
  function cleanCanvas(canvas, angle) {
    var ctx = canvas.getContext("2d");
    var img = ctx.getImageData(0, 0, canvas.width, canvas.height);
    var d = img.data, min = 255, max = 0, i;
    var grey = new Uint8ClampedArray(canvas.width * canvas.height);
    for (i = 0, j = 0; i < d.length; i += 4, j++) {
      var g = (d[i] * 0.299 + d[i + 1] * 0.587 + d[i + 2] * 0.114) | 0;
      grey[j] = g;
      if (g < min) min = g;
      if (g > max) max = g;
    }
    var range = Math.max(1, max - min);
    for (i = 0, j = 0; i < d.length; i += 4, j++) {
      var v = ((grey[j] - min) * 255 / range);
      v = v < 128 ? Math.max(0, v - 25) : Math.min(255, v + 25); /* push towards black and white */
      d[i] = d[i + 1] = d[i + 2] = v;
      d[i + 3] = 255;
    }
    ctx.putImageData(img, 0, 0);
    if (angle) {
      var copy = document.createElement("canvas");
      copy.width = canvas.width; copy.height = canvas.height;
      copy.getContext("2d").drawImage(canvas, 0, 0);
      ctx.fillStyle = "#fff";
      ctx.fillRect(0, 0, canvas.width, canvas.height);
      ctx.save();
      ctx.translate(canvas.width / 2, canvas.height / 2);
      ctx.rotate(angle * Math.PI / 180);
      ctx.drawImage(copy, -canvas.width / 2, -canvas.height / 2);
      ctx.restore();
    }
  }

  /* a cheap skew guess: the angle whose projection of dark pixels has the
     sharpest peaks, tested between -3 and +3 degrees */
  function estimateSkew(canvas) {
    var ctx = canvas.getContext("2d");
    var w = canvas.width, h = canvas.height;
    var small = document.createElement("canvas");
    var k = Math.min(1, 700 / w);
    small.width = Math.max(1, Math.round(w * k)); small.height = Math.max(1, Math.round(h * k));
    var sctx = small.getContext("2d");
    sctx.drawImage(canvas, 0, 0, small.width, small.height);
    var data = sctx.getImageData(0, 0, small.width, small.height).data;
    var best = 0, bestScore = -1;
    for (var a = -3; a <= 3; a += 0.5) {
      var rad = a * Math.PI / 180, sums = new Float64Array(small.height);
      for (var y = 0; y < small.height; y++) {
        for (var x = 0; x < small.width; x++) {
          var idx = (y * small.width + x) * 4;
          if (data[idx] < 128) {
            var yy = Math.round(y + (x - small.width / 2) * Math.tan(rad));
            if (yy >= 0 && yy < small.height) sums[yy] += 1;
          }
        }
      }
      var mean = 0, n = 0;
      for (var s = 0; s < sums.length; s++) { mean += sums[s]; n++; }
      mean /= n;
      var varr = 0;
      for (var s2 = 0; s2 < sums.length; s2++) varr += (sums[s2] - mean) * (sums[s2] - mean);
      varr /= n;
      if (varr > bestScore) { bestScore = varr; best = a; }
    }
    return Math.abs(best) <= 0.5 ? 0 : best;
  }

  function getWorker(onProgress, model) {
    var best = model === "best";
    if (workerP && workerModel === (best ? "best" : "fast")) return workerP;
    workerModel = best ? "best" : "fast";
    workerP = (window.Tesseract ? Promise.resolve() : loadScript(CDN + "tesseract.min.js"))
      .then(function () {
        var opts = {
          workerPath: CDN + "worker.min.js",
          corePath: CORE,
          langPath: best ? LANG_BEST : LANG,
          logger: function (m) { if (onProgress && m.status === "recognizing text") onProgress(m.progress); }
        };
        if (best) opts.gzip = false;
        return window.Tesseract.createWorker("ara+eng", 1, opts);
      });
    return workerP;
  }

  function cancel() { cancelled = true; }

  function recognize(file, opts) {
    opts = opts || {};
    cancelled = false;
    var t0 = Date.now();
    var pagesText = [], pageMs = [];
    return Promise.all([pdfjs(), readBytes(file), getWorker(opts.onProgress, opts.model)]).then(function (r) {
      var lib = r[0], bytes = r[1], worker = r[2];
      return lib.getDocument({ data: bytes }).promise.then(function (doc) {
        var total = Math.min(doc.numPages, opts.maxPages || 20);
        var chain = Promise.resolve();
        for (var i = 1; i <= total; i++) (function (n) {
          chain = chain.then(function () {
            if (cancelled) throw new Error("cancelled");
            if (opts.onPage) opts.onPage(n, total);
            var started = Date.now();
            return doc.getPage(n).then(function (page) {
              var vp = page.getViewport({ scale: opts.scale || 3.0 });
              var canvas = document.createElement("canvas");
              canvas.width = Math.round(vp.width); canvas.height = Math.round(vp.height);
              var ctx = canvas.getContext("2d");
              ctx.fillStyle = "#fff"; ctx.fillRect(0, 0, canvas.width, canvas.height);
              return page.render({ canvasContext: ctx, viewport: vp }).promise.then(function () {
                if (opts.clean !== false) {
                  /* skew correction is opt-in: the estimator mis-read a clean page once */
                  var angle = opts.deskew === true ? estimateSkew(canvas) : 0;
                  cleanCanvas(canvas, angle);
                }
                return worker.recognize(canvas);
              });
            }).then(function (res) {
              pagesText.push((res && res.data && res.data.text || "").replace(/[ \t]+\n/g, "\n").trim());
              pageMs.push(Date.now() - started);
            });
          });
        })(i);
        return chain.then(function () {
          return { pages: pagesText, pageMs: pageMs, totalMs: Date.now() - t0, pageCount: doc.numPages, done: total };
        });
      });
    });
  }

  function terminate() {
    var w = workerP;
    workerP = null;
    return w ? w.then(function (worker) { return worker.terminate(); }).catch(function () {}) : Promise.resolve();
  }

  window.OcrText = { recognize: recognize, cancel: cancel, terminate: terminate };
})();
