(function () {
  "use strict";
  // Optional Google sign-in. Everything on the site works with no account;
  // this file only adds a small sign-in control and saves work when signed in.
  var CFG = window.PDFC_FIREBASE;
  if (!CFG || !CFG.apiKey) return;

  var SDK = "https://www.gstatic.com/firebasejs/10.12.5/";
  var state = { user: null, app: null, auth: null, db: null, mods: null };

  function head() { return document.querySelector(".site-head"); }

  function buttonEl() {
    var b = document.createElement("button");
    b.type = "button";
    b.className = "auth-btn";
    b.textContent = "تسجيل الدخول";
    return b;
  }

  function mount() {
    var h = head();
    if (!h || h.querySelector(".auth-btn")) return;
    var b = buttonEl();
    b.onclick = function () { state.user ? doSignOut() : doSignIn(); };
    h.appendChild(b);
  }

  async function loadSDK() {
    if (state.mods) return state.mods;
    var appMod = await import(SDK + "firebase-app.js");
    var authMod = await import(SDK + "firebase-auth.js");
    var dbMod = await import(SDK + "firebase-firestore.js");
    var app = appMod.initializeApp(CFG);
    var auth = authMod.getAuth(app);
    var db = dbMod.getFirestore(app);
    state.app = app; state.auth = auth; state.db = db;
    state.mods = { authMod: authMod, dbMod: dbMod };
    return state.mods;
  }

  async function doSignIn() {
    var b = document.querySelector(".auth-btn");
    try {
      var m = await loadSDK();
      var provider = new m.authMod.GoogleAuthProvider();
      if (b) { b.disabled = true; b.textContent = "بنسجل…"; }
      await m.authMod.signInWithPopup(state.auth, provider);
    } catch (e) {
      if (b) { b.disabled = false; b.textContent = "تسجيل الدخول"; }
      // Stay quiet in the UI: the site works with no account. Keep the code for diagnostics.
      state.lastError = (e && (e.code || e.message)) || "unknown";
    }
  }

  async function doSignOut() {
    try { await state.mods.authMod.signOut(state.auth); } catch (e) {}
  }

  function paintUser() {
    var b = document.querySelector(".auth-btn");
    if (!b) return;
    b.disabled = false;
    if (state.user) {
      var name = (state.user.displayName || "").split(" ")[0] || "حسابي";
      b.textContent = "خروج (" + name + ")";
      b.classList.add("on");
    } else {
      b.textContent = "تسجيل الدخول";
      b.classList.remove("on");
    }
    document.documentElement.classList.toggle("has-user", !!state.user);
  }

  /* ---------------- saving work ---------------- */
  async function saveResult(payload) {
    if (!state.user) return null;
    try {
      var d = state.mods.dbMod;
      var ref = d.doc(d.collection(state.db, "users", state.user.uid, "results"));
      await d.setDoc(ref, Object.assign({ createdAt: d.serverTimestamp() }, payload));
      return ref.id;
    } catch (e) { return null; }
  }

  async function saveSource(payload) {
    if (!state.user) return null;
    try {
      var d = state.mods.dbMod;
      var ref = d.doc(d.collection(state.db, "users", state.user.uid, "sources"));
      await d.setDoc(ref, Object.assign({ createdAt: d.serverTimestamp() }, payload));
      return ref.id;
    } catch (e) { return null; }
  }

  async function listResults(max) {
    if (!state.user) return [];
    try {
      var d = state.mods.dbMod;
      var q = d.query(d.collection(state.db, "users", state.user.uid, "results"), d.orderBy("createdAt", "desc"), d.limit(max || 10));
      var snap = await d.getDocs(q);
      var out = [];
      snap.forEach(function (doc) { out.push(Object.assign({ id: doc.id }, doc.data())); });
      return out;
    } catch (e) { return []; }
  }

  async function listSources(max) {
    if (!state.user) return [];
    try {
      var d = state.mods.dbMod;
      var q = d.query(d.collection(state.db, "users", state.user.uid, "sources"), d.orderBy("createdAt", "desc"), d.limit(max || 20));
      var snap = await d.getDocs(q);
      var out = [];
      snap.forEach(function (doc) { out.push(Object.assign({ id: doc.id }, doc.data())); });
      return out;
    } catch (e) { return []; }
  }

  window.PDFC_AUTH = {
    ready: true,
    signedIn: function () { return !!state.user; },
    saveResult: saveResult,
    saveSource: saveSource,
    listResults: listResults,
    listSources: listSources,
    onChange: function (fn) { state.onChange = fn; },
    lastError: function () { return state.lastError || null; }
  };

  mount();

  loadSDK().then(function (m) {
    m.authMod.onAuthStateChanged(state.auth, function (u) {
      state.user = u;
      paintUser();
      if (typeof state.onChange === "function") { try { state.onChange(u); } catch (e) {} }
    });
  }).catch(function () {
    var b = document.querySelector(".auth-btn");
    if (b) b.remove();
  });
})();
