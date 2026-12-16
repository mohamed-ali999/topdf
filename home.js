(function () {
  "use strict";
  var drop = document.getElementById("quickDrop");
  if (!drop) return;
  var input = document.getElementById("quickInput"),
      pick = document.getElementById("quickPick"),
      qname = document.getElementById("qname"),
      chips = pick ? pick.querySelector(".chips") : null;
  var chipsHTML = chips ? chips.innerHTML : "";
  var pending = null, DB = "topdf-pending", STORE = "files", KEY = "pending";

  function db(cb) {
    try {
      var r = indexedDB.open(DB, 1);
      r.onupgradeneeded = function () { if (!r.result.objectStoreNames.contains(STORE)) r.result.createObjectStore(STORE); };
      r.onsuccess = function () { cb(r.result); };
      r.onerror = function () { cb(null); };
    } catch (e) { cb(null); }
  }
  function stash(file, cb) {
    db(function (d) {
      if (!d) return cb();
      try {
        var tx = d.transaction(STORE, "readwrite");
        tx.objectStore(STORE).put({ name: file.name, type: file.type || "", blob: file }, KEY);
        tx.oncomplete = function () { cb(); };
        tx.onerror = function () { cb(); };
      } catch (e) { cb(); }
    });
  }
  function route(name) {
    var i = name.lastIndexOf("."), e = i < 0 ? "" : name.slice(i + 1).toLowerCase();
    if (e === "pdf") return "pick";
    if (e === "jpg" || e === "jpeg" || e === "png") return "jpg-to-pdf.html";
    if (e === "docx") return "word-to-pdf.html";
    if (e === "xlsx") return "excel-to-pdf.html";
    if (e === "pptx") return "powerpoint-to-pdf.html";
    return "";
  }
  function handle(list) {
    var file = list && list[0];
    if (!file) return;
    var target = route(file.name);
    if (!target) {
      if (pick && chips) { chips.innerHTML = '<span class="hint">الصيغة دي مش مدعومة. جرّب صورة أو PDF أو ملف Word/Excel/PowerPoint.</span>'; pick.hidden = false; qname.textContent = file.name; }
      return;
    }
    if (target === "pick") {
      if (!pick) return;
      pending = file; chips.innerHTML = chipsHTML;
      qname.textContent = file.name; pick.hidden = false;
      pick.scrollIntoView({ block: "nearest", behavior: "smooth" });
      return;
    }
    stash(file, function () { location.href = target; });
  }

  drop.addEventListener("click", function (e) { if (e.target !== input) input.click(); });
  drop.addEventListener("keydown", function (e) { if (e.key === "Enter" || e.key === " ") { e.preventDefault(); input.click(); } });
  ["dragenter", "dragover"].forEach(function (ev) { drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.add("over"); }); });
  ["dragleave", "drop"].forEach(function (ev) { drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.remove("over"); }); });
  drop.addEventListener("drop", function (e) { if (e.dataTransfer && e.dataTransfer.files) handle(e.dataTransfer.files); });
  input.addEventListener("change", function () { if (input.files) handle(input.files); input.value = ""; });

  if (pick && chips) {
    chips.addEventListener("click", function (e) {
      var b = e.target.closest ? e.target.closest(".chip") : null;
      if (!b) return;
      var go = b.getAttribute("data-go");
      if (pending) stash(pending, function () { location.href = go; });
      else location.href = go;
    });
  }
})();
