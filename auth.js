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

  function authNote(text) {
    var b = document.querySelector(".auth-btn");
    if (!b) return;
    b.disabled = false;
    b.textContent = text;
    clearTimeout(state.noteTimer);
    state.noteTimer = setTimeout(function () {
      if (!state.user && b) b.textContent = "تسجيل الدخول";
    }, 7000);
  }

  async function doSignIn() {
    var b = document.querySelector(".auth-btn");
    var settled = false;
    var guard = null;
    try {
      var m = await loadSDK();
      var provider = new m.authMod.GoogleAuthProvider();
      if (b) { b.disabled = true; b.textContent = "بنسجل…"; }
      /* a blocked popup can leave the sign-in promise hanging forever, so never
         let the button sit on "بنسجل…": give up after 25s with a way back */
      guard = setTimeout(function () {
        if (settled) return;
        settled = true;
        authNote("جوجل مفتحش — دوس تاني");
      }, 25000);
      try {
        await m.authMod.signInWithPopup(state.auth, provider);
        settled = true;
      } catch (e) {
        var code = (e && (e.code || "")) || "";
        settled = true;
        if (/popup-blocked|popup-closed-by-user|cancelled-popup-request|operation-not-supported|web-storage-unsupported/.test(code)) {
          /* the browser refused the popup: go through a full-page redirect instead */
          try {
            await m.authMod.signInWithRedirect(state.auth, provider);
            return;
          } catch (e2) { code = (e2 && (e2.code || "")) || code; }
        }
        state.lastError = code || "unknown";
        authNote(/popup-blocked|popup-closed-by-user|cancelled/.test(code) ? "جوجل اتحجب — دوس تاني" : "تعذر تسجيل الدخول — جرب تاني");
        return;
      } finally {
        clearTimeout(guard);
      }
      markSignedIn(true);
      if (!state.user) authNote("تم الدخول");
    } catch (e) {
      clearTimeout(guard);
      state.lastError = (e && (e.code || e.message)) || "unknown";
      authNote("تعذر تسجيل الدخول — جرب تاني");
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

  /* The Firebase SDK is three files of a few hundred KB. A visitor who never
     signed in does not need them, so the page only fetches them once this
     browser has actually signed in before. */
  var SEEN = "pedf-auth-seen";
  function seenSignedIn() { try { return localStorage.getItem(SEEN) === "1"; } catch (e) { return false; } }
  function markSignedIn(on) { try { on ? localStorage.setItem(SEEN, "1") : localStorage.removeItem(SEEN); } catch (e) {} }

  function restoreSession() {
    loadSDK().then(function (m) {
      try {
        if (m.authMod && typeof m.authMod.getRedirectResult === "function") {
          m.authMod.getRedirectResult(state.auth).catch(function () {});
        }
      } catch (e) {}
      m.authMod.onAuthStateChanged(state.auth, function (u) {
        state.user = u;
        markSignedIn(!!u);
        paintUser();
        if (typeof state.onChange === "function") { try { state.onChange(u); } catch (e) {} }
      });
    }).catch(function () {
      var b = document.querySelector(".auth-btn");
      if (b) b.remove();
    });
  }

  if (seenSignedIn()) restoreSession();
})();
