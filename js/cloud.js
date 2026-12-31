/*
 * Nube: inicio de sesión con Google y Firestore.
 *   acceso/equipo        { emails[], admins[] }           quién puede entrar
 *   config/general       vendedores, tasas, excluirCancelados (solo administradores)
 *   config/decisiones    { aprox{}, fecha{}, persona{}, asignaciones{} } (todo el equipo)
 *   historial/{AAAA-Qn}  resumen del trimestre + partes/{i} con el resultado completo (gzip)
 *   compartido/{slot}    último archivo cargado de cada tipo (ya leído, gzip) + partes/{version-i}
 *   compartido/periodo   último año y trimestre calculado
 * Así todo el equipo ve los mismos archivos y el mismo cálculo sin volver a subirlos.
 */
(function () {
  'use strict';
  const CFG = window.IB_FIREBASE_CONFIG;
  const BASE = 'https://www.gstatic.com/firebasejs/13.5.1/';
  const PART = 900 * 1024; // bytes por documento (Firestore admite hasta 1 MiB)

  let A, F, app, auth, db, unsub = [];
  const C = {
    enabled: !!(CFG && CFG.projectId),
    user: null,
    role: null, // 'admin' | 'miembro' | 'sin-acceso'
    ready: false
  };

  const email = () => (C.user && C.user.email ? C.user.email.toLowerCase() : '');

  C.start = async function (h) {
    [, A, F] = await Promise.all([
      import(BASE + 'firebase-app.js').then(m => { app = m.initializeApp(CFG); return m; }),
      import(BASE + 'firebase-auth.js'),
      import(BASE + 'firebase-firestore.js')
    ]);
    auth = A.getAuth(app);
    db = F.getFirestore(app);
    C.ready = true;
    await finishLink(h);
    A.onAuthStateChanged(auth, async u => {
      unsub.forEach(f => f()); unsub = [];
      C.user = u; C.role = null;
      if (!u) { h.onAuth(C); return; }
      try {
        const snap = await F.getDoc(F.doc(db, 'acceso', 'equipo'));
        const d = snap.data() || {};
        C.role = (d.admins || []).includes(email()) ? 'admin' : 'miembro';
      } catch (e) {
        C.role = 'sin-acceso';
      }
      h.onAuth(C);
      if (C.role === 'sin-acceso') return;
      unsub.push(F.onSnapshot(F.doc(db, 'config', 'general'), s => h.onGeneral(s.exists() ? s.data() : null), e => h.onError(e)));
      unsub.push(F.onSnapshot(F.doc(db, 'config', 'decisiones'), s => h.onDecisiones(s.exists() ? s.data() : {}), e => h.onError(e)));
      if (h.onShared) unsub.push(F.onSnapshot(F.collection(db, 'compartido'), s => {
        const docs = {}; s.docs.forEach(d => { docs[d.id] = d.data(); });
        h.onShared(docs);
      }, e => h.onError(e)));
    });
  };

  C.signIn = async function () {
    const p = new A.GoogleAuthProvider();
    p.setCustomParameters({ prompt: 'select_account' });
    await A.signInWithPopup(auth, p);
  };
  C.signOut = () => A.signOut(auth);

  // Entrada con enlace por correo (sirve para Microsoft/Outlook y cualquier otro correo).
  const LINK_KEY = 'ibCorreoEnlace';
  C.sendLink = async function (mail) {
    await A.sendSignInLinkToEmail(auth, mail, { url: location.origin + location.pathname, handleCodeInApp: true });
    try { localStorage.setItem(LINK_KEY, mail); } catch (e) { /* ignorar */ }
  };
  async function finishLink(h) {
    const href = location.href;
    if (!A.isSignInWithEmailLink(auth, href)) return;
    history.replaceState(null, '', location.pathname + location.hash);
    let mail = '';
    try { mail = localStorage.getItem(LINK_KEY) || ''; } catch (e) { /* ignorar */ }
    if (!mail) mail = (window.prompt('Para terminar de entrar, escribe el correo al que te llegó el enlace:') || '').trim();
    if (!mail) return;
    try {
      await A.signInWithEmailLink(auth, mail, href);
      try { localStorage.removeItem(LINK_KEY); } catch (e) { /* ignorar */ }
    } catch (e) {
      const code = e.code || '';
      h.onError({ message: /invalid-action-code|expired/.test(code) ? 'el enlace ya se usó o caducó; pide uno nuevo.'
        : /invalid-email/.test(code) ? 'ese correo no es al que se mandó el enlace.' : e.message });
    }
  }

  // Primera vez: quien entra se registra como administrador (las reglas solo lo permiten si no hay equipo).
  C.createTeam = async function () {
    await F.setDoc(F.doc(db, 'acceso', 'equipo'), { admins: [email()], emails: [email()], owner: email(), nombres: {} });
  };
  C.getTeam = async function () {
    const s = await F.getDoc(F.doc(db, 'acceso', 'equipo'));
    const d = s.data() || {};
    return { emails: d.emails || [], admins: d.admins || [], nombres: d.nombres || {}, owner: d.owner || '' };
  };
  C.saveTeam = function (t) {
    const data = { emails: t.emails, admins: t.admins, nombres: t.nombres || {} };
    if (t.owner) data.owner = t.owner;
    return F.setDoc(F.doc(db, 'acceso', 'equipo'), data);
  };

  C.saveGeneral = function (g) {
    return F.setDoc(F.doc(db, 'config', 'general'), Object.assign({}, g, { actualizadoPor: email(), actualizado: F.serverTimestamp() }));
  };

  // cambios: { aprox: {clave: 'aceptar'|'rechazar'|null}, fecha: {...}, persona: {...}, asignaciones: {clave: {...}|null} }
  C.saveDecisiones = function (cambios) {
    const data = {};
    for (const [grupo, m] of Object.entries(cambios)) {
      data[grupo] = {};
      for (const [k, v] of Object.entries(m)) data[grupo][k] = v == null ? F.deleteField() : v;
    }
    return F.setDoc(F.doc(db, 'config', 'decisiones'), data, { merge: true });
  };

  // ── archivos compartidos con el equipo ──
  // Las partes llevan la versión en su id: quien esté leyendo nunca mezcla un archivo viejo con uno nuevo.
  C.newVersion = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
  C.shareFile = async function (slot, wbk, version) {
    const bytes = await gzip(JSON.stringify({ name: wbk.name, size: wbk.size, sheets: wbk.sheets }));
    version = version || C.newVersion();
    const n = Math.ceil(bytes.length / PART);
    const col = F.collection(db, 'compartido', slot, 'partes');
    for (let i = 0; i < n; i++) {
      await F.setDoc(F.doc(col, version + '-' + i), { i, n, datos: F.Bytes.fromUint8Array(bytes.subarray(i * PART, (i + 1) * PART)) });
    }
    const meta = { nombre: wbk.name, tamano: wbk.size || 0, version, partes: n, kb: Math.round(bytes.length / 1024), subidoPor: email(), subido: F.serverTimestamp() };
    if (wbk.trimestre) meta.trimestre = wbk.trimestre;
    await F.setDoc(F.doc(db, 'compartido', slot), meta);
    // Borra las partes de versiones anteriores.
    const old = await F.getDocs(col);
    await Promise.all(old.docs.filter(d => !d.id.startsWith(version + '-')).map(d => F.deleteDoc(d.ref)));
    return meta;
  };
  // De qué trimestre es el archivo de otras empresas ('AAAA-Qn', o '' si no es de un solo trimestre).
  C.setFileQuarter = (slot, trimestre) => F.updateDoc(F.doc(db, 'compartido', slot), { trimestre });
  C.loadFile = async function (slot, meta) {
    const parts = [];
    for (let i = 0; i < meta.partes; i++) {
      const d = await F.getDoc(F.doc(db, 'compartido', slot, 'partes', meta.version + '-' + i));
      if (!d.exists()) throw new Error('el archivo compartido está incompleto; pide que lo vuelvan a subir');
      parts.push(d.data().datos.toUint8Array());
    }
    const all = new Uint8Array(parts.reduce((a, p) => a + p.length, 0));
    let o = 0; for (const p of parts) { all.set(p, o); o += p.length; }
    return JSON.parse(await gunzip(all));
  };
  C.unshareFile = async function (slot) {
    await F.deleteDoc(F.doc(db, 'compartido', slot));
    const old = await F.getDocs(F.collection(db, 'compartido', slot, 'partes'));
    await Promise.all(old.docs.map(d => F.deleteDoc(d.ref)));
  };
  C.savePeriodo = function (year, quarter) {
    return F.setDoc(F.doc(db, 'compartido', 'periodo'), { year, quarter, por: email(), fecha: F.serverTimestamp() });
  };

  // ── historial ──
  async function gzip(text) {
    const s = new Blob([text]).stream().pipeThrough(new CompressionStream('gzip'));
    return new Uint8Array(await new Response(s).arrayBuffer());
  }
  async function gunzip(bytes) {
    const s = new Blob([bytes]).stream().pipeThrough(new DecompressionStream('gzip'));
    return new Response(s).text();
  }

  C.listHistory = async function () {
    const q = F.query(F.collection(db, 'historial'), F.orderBy('guardado', 'desc'));
    const s = await F.getDocs(q);
    return s.docs.map(d => Object.assign({ id: d.id }, d.data()));
  };
  C.historyExists = async function (id) {
    return (await F.getDoc(F.doc(db, 'historial', id))).exists();
  };
  C.saveHistory = async function (id, resumen, texto) {
    const bytes = await gzip(texto);
    const n = Math.ceil(bytes.length / PART);
    for (let i = 0; i < n; i++) {
      await F.setDoc(F.doc(db, 'historial', id, 'partes', String(i)), { i, n, datos: F.Bytes.fromUint8Array(bytes.subarray(i * PART, (i + 1) * PART)) });
    }
    await F.setDoc(F.doc(db, 'historial', id), Object.assign({}, resumen, { partes: n, kb: Math.round(bytes.length / 1024), guardadoPor: email(), guardado: F.serverTimestamp() }));
    return bytes.length;
  };
  C.loadHistory = async function (id) {
    const main = await F.getDoc(F.doc(db, 'historial', id));
    if (!main.exists()) throw new Error('ya no existe en el historial');
    const n = main.data().partes || 1;
    const parts = [];
    for (let i = 0; i < n; i++) {
      const p = await F.getDoc(F.doc(db, 'historial', id, 'partes', String(i)));
      parts.push(p.data().datos.toUint8Array());
    }
    const all = new Uint8Array(parts.reduce((s, p) => s + p.length, 0));
    let off = 0; for (const p of parts) { all.set(p, off); off += p.length; }
    return { meta: Object.assign({ id }, main.data()), texto: await gunzip(all) };
  };
  C.deleteHistory = async function (id) {
    const parts = await F.getDocs(F.collection(db, 'historial', id, 'partes'));
    for (const p of parts.docs) await F.deleteDoc(p.ref);
    await F.deleteDoc(F.doc(db, 'historial', id));
  };

  C.email = email;
  window.IBCloud = C;
})();
