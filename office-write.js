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

  function extractLines(file) {
    return Promise.all([pdfjs(), readBytes(file)]).then(function (r) {
      var lib = r[0];
      return lib.getDocument({ data: r[1] }).promise.then(function (doc) {
        var pages = [], chain = Promise.resolve(), total = Math.min(doc.numPages, 200);
        for (var i = 1; i <= total; i++) (function (n) {
          chain = chain.then(function () {
            return doc.getPage(n).then(function (pg) { return pg.getTextContent(); }).then(function (tc) {
              var rows = {}, order = [];
              tc.items.forEach(function (it) {
                var y = Math.round(it.transform[5] / 3) * 3;
                if (!rows[y]) { rows[y] = []; order.push(y); }
                rows[y].push({ x: it.transform[4], s: it.str });
              });
              order.sort(function (a, b) { return b - a; });
              var lines = order.map(function (y) {
                return lineText(rows[y]).replace(/\s+/g, " ").trim();
              }).filter(function (t) { return t.length; });
              pages.push(lines);
            });
          });
        })(i);
        return chain.then(function () { return pages; });
      });
    });
  }

  /* Rebuild the reading order of one line of text.
     Two kinds of PDF show up in practice: ones that store one glyph per text item
     in visual (left to right) order, and ones that store whole phrases per item
     already in reading order. Tell them apart by how many items hold a single
     glyph, then walk the items in the matching direction. */
  var ARABIC_RE = /[\u0600-\u06FF\u0750-\u077F\uFB50-\uFDFF\uFE70-\uFEFF]/;
  var LATIN_RE = /[A-Za-z0-9@._+%:\/()\[\]-]/;

  function lineText(items) {
    var i, arabicItems = [];
    for (i = 0; i < items.length; i++) if (ARABIC_RE.test(items[i].s)) arabicItems.push(items[i]);

    if (!arabicItems.length) {
      return items.slice().sort(function (a, b) { return a.x - b.x; })
        .map(function (o) { return o.s; }).join("").normalize("NFKC");
    }

    var singles = 0, runs = 0;
    for (i = 0; i < arabicItems.length; i++) {
      if (arabicItems[i].s.replace(/\s+/g, "").length <= 1) singles++; else runs++;
    }
    var glyphPerItem = singles > runs;

    var sorted = items.slice().sort(function (a, b) {
      return glyphPerItem ? b.x - a.x : a.x - b.x;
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

    var parts = sorted.map(function (o) { return o.s; });

    if (glyphPerItem) {
      /* Latin words inside a right-to-left line were walked backwards */
      var j = 0;
      while (j < parts.length) {
        if (!ARABIC_RE.test(parts[j]) && LATIN_RE.test(parts[j])) {
          var k = j;
          while (k < parts.length && !ARABIC_RE.test(parts[k]) && LATIN_RE.test(parts[k])) k++;
          var seg = parts.slice(j, k).reverse();
          for (var m = 0; m < seg.length; m++) parts[j + m] = seg[m];
          j = k;
        } else j++;
      }
    }

    var out = parts.join("").normalize("NFKC");

    if (glyphPerItem) {
      /* a lam-alef ligature comes back as two pieces with a space between them */
      out = out.replace(/(^|\s)\u0627\u0644\s+([\u0623\u0625\u0622])/g, "$1\u0627\u0644$2");
    }
    /* a lam-alef-hamza ligature comes back with the hamza in front of the lam */
    out = out.replace(/\u0627([\u0623\u0625\u0622])\u0644/g, "\u0627\u0644$1");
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

  function docxParagraph(text, opts) {
    opts = opts || {};
    var rtl = isRtl(text);
    var pPr = '<w:pPr><w:spacing w:after="120" w:line="300" w:lineRule="auto"/>' +
      (rtl ? '<w:bidi/><w:jc w:val="right"/>' : '') +
      '</w:pPr>';
    var rPr = '<w:rPr>' +
      (opts.bold ? '<w:b/><w:bCs/>' : '') +
      (opts.size ? '<w:sz w:val="' + opts.size + '"/><w:szCs w:val="' + opts.size + '"/>' : '') +
      (rtl ? '<w:rtl/>' : '') +
      '<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Traditional Arabic"/></w:rPr>';
    return '<w:p>' + pPr + '<w:r>' + rPr + '<w:t xml:space="preserve">' + esc(text) + '</w:t></w:r></w:p>';
  }

  function toDocx(file) {
    return Promise.all([extractLines(file), zipLib()]).then(function (r) {
      var pages = r[0], JSZip = r[1];
      if (!pages.length) return Promise.reject(new Error("empty_file"));
      var body = pages.map(function (lines, i) {
        var out = [];
        if (pages.length > 1) out.push(docxParagraph("صفحة " + (i + 1), { size: 28, bold: true }));
        lines.forEach(function (t) { out.push(docxParagraph(t, {})); });
        return out.join("");
      }).join('<w:p><w:r><w:br w:type="page"/></w:r></w:p>');
      var xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>' +
        body + '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134"/></w:sectPr>' +
        '</w:body></w:document>';
      var zip = new JSZip();
      zip.file("[Content_Types].xml", CONTENT_TYPES_DOCX);
      zip.file("_rels/.rels", RELS_DOCX);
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
    '</Relationships>';

  function colName(i) {
    var s = "", n = i + 1;
    while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
    return s;
  }

  function toXlsx(file) {
    return Promise.all([extractLines(file), zipLib()]).then(function (r) {
      var pages = r[0], JSZip = r[1];
      if (!pages.length) return Promise.reject(new Error("empty_file"));
      var lines = [];
      pages.forEach(function (p, i) {
        if (pages.length > 1) lines.push(["صفحة " + (i + 1)]);
        p.forEach(function (t) {
          /* one extracted line per row, whole, so nothing is chopped into
             narrow columns that would overlap when the sheet opens */
          lines.push([t]);
        });
      });
      var rowsXml = lines.map(function (cells, ri) {
        var cs = cells.map(function (c, ci) {
          return '<c r="' + colName(ci) + (ri + 1) + '" t="inlineStr"><is><t xml:space="preserve">' + esc(c) + '</t></is></c>';
        }).join("");
        return '<row r="' + (ri + 1) + '">' + cs + '</row>';
      }).join("");
      var sheet = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
        '<sheetViews><sheetView rightToLeft="1" workbookViewId="0"/></sheetViews>' +
        '<sheetFormatPr defaultRowHeight="18"/>' +
        '<cols><col min="1" max="1" width="110" customWidth="1"/></cols>' +
        '<sheetData>' + rowsXml + '</sheetData></worksheet>';
      var zip = new JSZip();
      zip.file("[Content_Types].xml", CONTENT_TYPES_XLSX);
      zip.file("_rels/.rels", RELS_XLSX);
      zip.file("xl/workbook.xml", WB_XLSX);
      zip.file("xl/_rels/workbook.xml.rels", WB_RELS);
      zip.file("xl/worksheets/sheet1.xml", sheet);
      return zip.generateAsync({ type: "blob", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
    }).then(function (blob) {
      return [{ blob: blob, name: (file.name || "file").replace(/\.[^.]+$/, "") + ".xlsx" }];
    });
  }

  window.OfficeWrite = { toDocx: toDocx, toXlsx: toXlsx };
})();
