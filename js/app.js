/* Interfaz de la app: carga de archivos, configuración, revisión y descarga. */
(function () {
  'use strict';
  const E = window.IBEngine;
  const $ = s => document.querySelector(s);
  const STORE = 'ibReporteTrimestral.v1';
  // Correo válido: sin espacios, una @, dominio con punto y sin puntos repetidos ni en los extremos.
  const okMail = m => /^[^\s@.]+(\.[^\s@.]+)*@[^\s@.]+(\.[^\s@.]+)+$/.test(m) && /\.[a-z]{2,}$/i.test(m);

  // Si la hoja de estilos no cargó (p. ej. justo durante una publicación), se reintenta una vez.
  if (!getComputedStyle(document.documentElement).getPropertyValue('--accent').trim()) {
    const l = document.querySelector('link[rel="stylesheet"]');
    if (l) { const n = l.cloneNode(); n.href = l.href.split('?')[0] + '?r=' + Date.now(); document.head.appendChild(n); }
  }

  const LIBS = [
    { global: 'XLSX', local: 'lib/xlsx.full.min.js', cdn: 'https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js' },
    { global: 'ExcelJS', local: 'lib/exceljs.min.js', cdn: 'https://cdn.jsdelivr.net/npm/exceljs@4.4.0/dist/exceljs.min.js' }
  ];
  const SLOTS = [
    { id: 'mensual', titulo: 'Reporte mensual IBL', desc: 'Viajes con ingreso, costo y utilidad (Indiana Brokers).', req: true },
    { id: 'altas', titulo: 'Altas de clientes Indiana Brokers', desc: 'Libro con hojas ALTAS 2022 … 2026. Define de quién es cada cliente.', req: true },
    { id: 'resumen', titulo: 'Resumen de altas de vendedores', desc: 'Opcional. Altas confirmadas por vendedor; gana en empates.', req: false },
    { id: 'otras', titulo: 'Facturación otras empresas', desc: 'Opcional. Transport / Logis / Transfer, solo del trimestre. Cuenta para el bono.', req: false }
  ];

  const deep = o => JSON.parse(JSON.stringify(o));
  const state = {
    files: {}, cfg: loadCfg(), result: null, tab: 'aprox', soloImportantes: true, filtroSin: '', calcTimer: null,
    cloud: false, admin: false,      // sesión en la nube con acceso / con rol de administrador
    lastGeneral: null, decInit: false,
    view: null, live: null,          // trimestre del historial que se está viendo / cálculo actual guardado
    historial: [], team: null,
    sec: 'calcular',                 // sección visible
    cfgTab: 'vendedores',            // pestaña dentro de Configuración
    fileVer: {}                      // versión compartida de cada archivo cargado (nube del equipo)
  };
  const Cloud = window.IBCloud;
  // Lo que usa el recorrido guiado (js/tour.js).
  window.IBApp = {
    state, go: (s, n) => go(s, n),
    firstName: () => {
      const me = Cloud && Cloud.ready && Cloud.email ? Cloud.email() : '';
      const n = state.team && state.team.nombres && state.team.nombres[me];
      return n ? n.trim().split(/\s+/)[0] : '';
    }
  };
  const canEditGeneral = () => !state.cloud || state.admin;

  // ───────── utilidades ─────────
  const money = n => (n < 0 ? '-$' : '$') + Math.abs(n || 0).toLocaleString('es-MX', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  const money0 = n => (n < 0 ? '-$' : '$') + Math.abs(n || 0).toLocaleString('es-MX', { maximumFractionDigits: 0 });
  const int = n => (n || 0).toLocaleString('es-MX');
  const pct = n => ((n || 0) * 100).toLocaleString('es-MX', { maximumFractionDigits: 1 }) + '%';
  const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

  function loadCfg() {
    try {
      const s = JSON.parse(localStorage.getItem(STORE) || 'null');
      if (s && s.vendedores) return Object.assign(deep(E.DEFAULT_CONFIG), s);
    } catch (e) { /* ignorar */ }
    return deep(E.DEFAULT_CONFIG);
  }
  function saveCfg() { try { localStorage.setItem(STORE, JSON.stringify(state.cfg)); } catch (e) { /* ignorar */ } }

  function toast(msg, err) {
    const t = $('#toast');
    t.textContent = msg; t.className = 'toast' + (err ? ' err' : ''); t.hidden = false;
    clearTimeout(toast._t); toast._t = setTimeout(() => { t.hidden = true; }, err ? 6000 : 3200);
  }
  function busy(msg) { $('#busyMsg').textContent = msg || 'Procesando…'; $('#busy').hidden = !msg; }
  const tick = () => new Promise(r => setTimeout(r, 30));

  // ───────── librerías (local primero, si no, CDN) ─────────
  function loadScript(src) {
    return new Promise((res, rej) => { const s = document.createElement('script'); s.src = src; s.onload = res; s.onerror = rej; document.head.appendChild(s); });
  }
  async function loadLibs() {
    for (const L of LIBS) {
      if (window[L.global]) continue;
      try { await loadScript(L.local); } catch (e) { /* no está local */ }
      if (!window[L.global]) { try { await loadScript(L.cdn); } catch (e) { /* sin internet */ } }
    }
    const missing = LIBS.filter(L => !window[L.global]);
    if (missing.length) {
      const n = $('#libStatus');
      n.hidden = false; n.className = 'notice err';
      n.innerHTML = 'No se pudieron cargar las librerías para leer/escribir Excel (' + missing.map(m => m.global).join(', ') + '). Conéctate a internet y recarga la página, o copia los archivos a la carpeta <code>lib/</code>.';
    }
  }

  // ───────── lectura de Excel ─────────
  async function readWorkbook(file) {
    const buf = await file.arrayBuffer();
    const wb = XLSX.read(buf, { type: 'array', cellDates: false, dense: true, cellHTML: false, cellStyles: false });
    const sheets = wb.SheetNames.map(name => {
      const ws = wb.Sheets[name];
      if (!ws || !ws['!ref']) return { name, rows: [] };
      const range = XLSX.utils.decode_range(ws['!ref']);
      let rows = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null, blankrows: true });
      if (range.s.c > 0) rows = rows.map(r => new Array(range.s.c).fill(null).concat(r));
      const pad = []; for (let i = 0; i < range.s.r; i++) pad.push([]);
      return { name, rows: pad.concat(rows) };
    });
    return { name: file.name, size: file.size, sheets };
  }

  async function addFiles(fileList, forced) {
    if (!window.XLSX) { toast('Aún no carga la librería de Excel. Revisa tu conexión y recarga.', true); return; }
    const files = [...fileList];
    const nuevos = [];
    for (const file of files) {
      busy('Leyendo ' + file.name + '…'); await tick();
      try {
        const wbk = await readWorkbook(file);
        const type = forced || E.detectType(wbk.sheets);
        if (type === 'desconocido') { toast('No reconocí «' + file.name + '». Súbelo en la casilla que corresponda.', true); continue; }
        wbk.type = type;
        state.files[type] = wbk;
        if (!nuevos.includes(type)) nuevos.push(type);
        if (type === 'mensual') suggestPeriod(wbk);
      } catch (e) {
        console.error(e);
        toast('No se pudo leer «' + file.name + '»: ' + e.message, true);
      }
    }
    busy(null);
    renderSlots();
    if (state.result) scheduleCalc(0);
    if (state.cloud) for (const t of nuevos) await shareFile(t);
  }

  // ───────── archivos compartidos con el equipo ─────────
  async function shareFile(type) {
    const f = state.files[type]; if (!f) return;
    const version = Cloud.newVersion();
    state.fileVer[type] = version;              // así el aviso de la nube no lo vuelve a descargar
    f.compartiendo = true; renderSlots();
    try {
      await Cloud.shareFile(type, f, version);
      f.compartido = { por: Cloud.email(), fecha: new Date() };
    } catch (e) {
      console.error(e); delete state.fileVer[type];
      toast('No se pudo compartir «' + f.name + '» con el equipo: ' + e.message, true);
    }
    f.compartiendo = false; renderSlots();
  }
  // Llega cada vez que alguien del equipo sube, cambia o quita un archivo, o calcula otro periodo.
  let sharedQueue = Promise.resolve();
  function onShared(docs) { sharedQueue = sharedQueue.then(() => applyShared(docs)).catch(e => console.error(e)); }
  async function applyShared(docs) {
    let changed = false;
    for (const s of SLOTS) {
      const m = docs[s.id];
      if (state.files[s.id] && state.files[s.id].compartiendo) continue;   // se está subiendo desde aquí: no lo pisa un aviso anterior
      if (m && m.version && m.version !== state.fileVer[s.id]) {
        busy('Cargando «' + m.nombre + '», que compartió ' + nameOf(m.subidoPor) + '…'); await tick();
        try {
          const d = await Cloud.loadFile(s.id, m);
          d.type = s.id; state.files[s.id] = d; state.fileVer[s.id] = m.version; changed = true;
        } catch (e) { toast('No se pudo cargar el archivo compartido: ' + e.message, true); }
        busy(null);
      } else if (!m && state.fileVer[s.id]) {
        delete state.files[s.id]; delete state.fileVer[s.id]; changed = true;
      }
      if (m && state.files[s.id] && state.fileVer[s.id] === m.version) {
        if ((state.files[s.id].trimestre || '') !== (m.trimestre || '')) { state.files[s.id].trimestre = m.trimestre || ''; changed = true; }
        state.files[s.id].compartido = { por: m.subidoPor, fecha: m.subido && m.subido.toDate ? m.subido.toDate() : new Date() };
      }
    }
    const p = docs.periodo;
    if (p && (+p.year !== +state.cfg.year || +p.quarter !== +state.cfg.quarter)) {
      state.cfg.year = +p.year; state.cfg.quarter = +p.quarter; state.cfg.periodoElegido = true;
      saveCfg(); renderConfig(); changed = changed || !!state.result || !!(state.files.mensual && state.files.altas);
    }
    renderSlots();
    if (changed && state.files.mensual && state.files.altas && !state.view) {
      const primera = !state.result;
      await calc();
      const touring = window.IBTour && window.IBTour.active();
      if (primera && state.result && p && state.sec === 'calcular' && !touring) {
        go('resultados');
        toast('Este es el último cálculo del equipo (' + 'Q' + p.quarter + ' ' + p.year + (p.por ? ', de ' + nameOf(p.por) : '') + ').');
      }
    }
  }

  // Si nunca se eligió periodo, propone el último trimestre completo del reporte mensual.
  function suggestPeriod(wbk) {
    if (state.cfg.periodoElegido) return;
    try {
      const { ops } = { ops: E.build({ mensual: wbk.sheets, altas: [] }, Object.assign({}, state.cfg)).ops };
      let max = null;
      for (const o of ops) if (o.fecha && (!max || o.fecha > max)) max = o.fecha;
      if (!max) return;
      const y = max.getUTCFullYear(), m = max.getUTCMonth() + 1;
      let q = Math.ceil(m / 3);
      const lastDay = new Date(Date.UTC(y, q * 3, 0)).getUTCDate();
      const complete = m === q * 3 && max.getUTCDate() >= lastDay - 3;
      let yy = y;
      if (!complete) { q -= 1; if (q === 0) { q = 4; yy -= 1; } }
      state.cfg.year = yy; state.cfg.quarter = q;
      renderConfig();
    } catch (e) { /* ignorar */ }
  }

  // El archivo de otras empresas no trae fechas por factura: hay que decir de qué trimestre es para que cuente.
  function trimSelect(f) {
    const y = +state.cfg.year, ops = [];
    for (let q = 1; q <= 4; q++) ops.push(y + '-Q' + q);
    if (f.trimestre && !ops.includes(f.trimestre)) ops.unshift(f.trimestre);
    return '<label class="trim' + (f.trimestre ? '' : ' falta') + '">¿De qué trimestre es?<select id="otrasTrim"' + (f.compartiendo ? ' disabled' : '') + '><option value="">Sin indicar o varios trimestres (no cuenta)</option>' +
      ops.map(o => '<option value="' + o + '"' + (o === f.trimestre ? ' selected' : '') + '>Solo ' + o.slice(5) + ' ' + o.slice(0, 4) + '</option>').join('') + '</select></label>';
  }
  function renderSlots() {
    $('#slots').innerHTML = SLOTS.map(s => {
      const f = state.files[s.id];
      const fmtF = d => d ? d.toLocaleString('es-MX', { day: 'numeric', month: 'short', hour: '2-digit', minute: '2-digit' }) : '';
      const info = (f ? esc(f.name) + ' · ' + f.sheets.length + ' hoja(s)' : 'Sin archivo') +
        (f && f.compartiendo ? '<div class="shared-tag wait">Compartiendo con el equipo…</div>'
          : f && f.compartido ? '<div class="shared-tag">Compartido · ' + esc(nameOf(f.compartido.por)) + (f.compartido.fecha ? ', ' + esc(fmtF(f.compartido.fecha)) : '') + '</div>' : '');
      return '<div class="slot' + (f ? ' ok' : '') + '">' +
        '<div class="slot-head"><span class="slot-title">' + esc(s.titulo) + '</span>' +
        '<span class="tag ' + (f ? 'ok' : s.req ? 'req' : '') + '">' + (f ? 'Listo' : s.req ? 'Requerido' : 'Opcional') + '</span></div>' +
        '<div class="hint">' + esc(s.desc) + '</div>' +
        '<div class="slot-file' + (f ? '' : ' none') + '">' + info + '</div>' +
        (f && s.id === 'otras' ? trimSelect(f) : '') +
        '<label class="pick">' + (f ? 'Cambiar archivo' : 'Elegir archivo') + '<input type="file" data-slot="' + s.id + '" accept=".xlsx,.xlsm,.xls,.csv"></label>' +
        (f && !s.req ? ' <button class="ghost mini" data-quitar="' + s.id + '">Quitar</button>' : '') +
        '</div>';
    }).join('');
    $('#calc').disabled = !(state.files.mensual && state.files.altas);
    $('#calcStatus').textContent = $('#calc').disabled ? 'Faltan los archivos requeridos.' : '';
  }

  // ───────── configuración ─────────
  function renderConfig() {
    const cfg = state.cfg;
    const ySel = $('#year');
    const now = new Date().getFullYear();
    const years = []; for (let y = now + 1; y >= now - 4; y--) years.push(y);
    if (!years.includes(+cfg.year)) years.push(+cfg.year);
    ySel.innerHTML = years.sort((a, b) => b - a).map(y => '<option' + (y === +cfg.year ? ' selected' : '') + '>' + y + '</option>').join('');
    document.querySelectorAll('#quarter button').forEach(b => b.classList.toggle('on', +b.dataset.q === +cfg.quarter));
    $('#tasa1').value = +(cfg.tasaAnio1 * 100).toFixed(4);
    $('#tasa2').value = +(cfg.tasaAnio2 * 100).toFixed(4);
    $('#excluirCanc').checked = !!cfg.excluirCancelados;
    for (const [id, k] of OTRAS_TASAS) $(id).value = +(cfg[k] * 100).toFixed(4);
    $('#tcLabel').textContent = 'Tipo de cambio de ' + E.MES_LARGO[(cfg.quarter - 1) * 3].toLowerCase() + ' ' + cfg.year;
    $('#tipoCambio').value = (cfg.tiposCambio || {})[trimKey()] || '';
    const ro = !canEditGeneral(), dis = ro ? ' disabled' : '';
    $('#vendTable tbody').innerHTML = cfg.vendedores.map((v, i) =>
      '<tr data-i="' + i + '">' +
      '<td><input type="text" data-k="nombre" value="' + esc(v.nombre) + '"' + dis + '></td>' +
      '<td><select data-k="nivel"' + dis + '><option' + (v.nivel === 'Junior' ? ' selected' : '') + '>Junior</option><option' + (v.nivel === 'Senior' ? ' selected' : '') + '>Senior</option></select></td>' +
      '<td><div class="suffix"><span>$</span><input type="number" data-k="meta" step="500" min="0" value="' + (+v.meta) + '"' + dis + '></div></td>' +
      '<td><select data-k="modoAnio1"' + dis + '><option value="excedente"' + (v.modoAnio1 !== 'flat' ? ' selected' : '') + '>Excedente sobre meta</option><option value="flat"' + (v.modoAnio1 === 'flat' ? ' selected' : '') + '>Flat (toda la utilidad)</option></select></td>' +
      '<td>' + (ro ? '' : '<button class="x" title="Quitar" data-del="' + i + '">×</button>') + '</td></tr>').join('');
    $('#vendEmpty').hidden = cfg.vendedores.length > 0;
    $('#vendEmpty').textContent = ro ? 'Todavía no hay vendedores: un administrador debe capturarlos.' : 'Todavía no hay vendedores. Agrégalos o importa el archivo de configuración que te compartieron.';
    ['#tasa1', '#tasa2', '#tasaTransport', '#tasaLogis', '#tasaTransfer', '#tipoCambio', '#excluirCanc', '#addVend', '#resetCfg', '#importCfg'].forEach(sel => { $(sel).disabled = ro; });
    $('#addVend').hidden = ro; $('#resetCfg').hidden = ro; $('#importCfg').parentElement.hidden = ro;
    $('#soloAdmin').hidden = !(state.cloud && ro);
    const nv = cfg.vendedores.filter(v => v.nombre && v.nombre.trim()).length;
    $('#cfgSummary').innerHTML = (nv ? 'Se miden <b>' + nv + ' vendedor(es)</b>' : '<b>Todavía no hay vendedores</b>') +
      ' · tasas ' + pct(cfg.tasaAnio1) + ' Año 1 y ' + pct(cfg.tasaAnio2) + ' Año 2 · ' + (cfg.excluirCancelados ? 'sin' : 'con') + ' facturas canceladas. ' +
      '<button class="link" data-go="config">' + (ro ? 'Ver' : 'Cambiar') + ' en Configuración</button>';
  }

  const OTRAS_TASAS = [['#tasaTransport', 'tasaTransport'], ['#tasaLogis', 'tasaLogis'], ['#tasaTransfer', 'tasaTransfer']];
  const trimKey = () => state.cfg.year + '-Q' + state.cfg.quarter;
  function onConfigChange() { saveCfg(); pushGeneral(); if (state.result) scheduleCalc(350); }

  // ───────── cálculo ─────────
  function scheduleCalc(ms) {
    clearTimeout(state.calcTimer);
    state.calcTimer = setTimeout(calc, ms);
  }
  async function calc() {
    if (!(state.files.mensual && state.files.altas)) return;
    busy('Calculando ' + 'Q' + state.cfg.quarter + ' ' + state.cfg.year + '…'); await tick();
    try {
      const input = {
        mensual: state.files.mensual.sheets,
        altas: state.files.altas.sheets,
        resumen: state.files.resumen ? state.files.resumen.sheets : [],
        otras: state.files.otras ? state.files.otras.sheets : [],
        otrasTrimestre: state.files.otras ? state.files.otras.trimestre || '' : ''
      };
      const R = E.build(input, state.cfg);
      if (state.view) state.live = R; else { state.result = R; renderResults(); }
      migrarDec(R);
    } catch (e) {
      console.error(e);
      toast('Error al calcular: ' + e.message, true);
    }
    busy(null);
  }

  // ───────── resultados ─────────
  function renderResults() {
    const R = state.result, P = R.period, K = R.kpis;
    document.body.classList.toggle('viewing', !!state.view);
    $('#revTitle').textContent = 'Revisión ' + P.label;
    const hb = $('#histBanner');
    if (state.view) {
      const v = state.view;
      hb.hidden = false;
      hb.innerHTML = '<span>Estás viendo el <b>historial de ' + esc(v.label || v.id) + '</b>, guardado por ' + esc(nameOf(v.guardadoPor)) + ' el ' + esc(fmtTs(v.guardado)) + '. Aquí no se cambian decisiones.</span><button class="ghost mini" id="histBack">' + (state.live ? 'Volver al cálculo actual' : 'Cerrar historial') + '</button>';
    } else hb.hidden = true;
    $('#saveHist').hidden = !(state.cloud && !state.view);
    $('#resTitle').textContent = 'Resultados ' + P.label + ' · ' + P.mesesLabel;
    $('#resSub').textContent = 'Reporte mensual: ' + int(R.rangoDatos.operaciones) + ' operaciones del ' + E.fmtDate(R.rangoDatos.desde) + ' al ' + E.fmtDate(R.rangoDatos.hasta) + '.';
    const av = R.avisos.filter(a => a !== R.avisoFechas);
    $('#avisos').innerHTML = av.length ? '<ul class="avisos-list">' + av.map(a => '<li>' + esc(a) + '</li>').join('') + '</ul>' : '';
    const kp = [
      ['Altas del trimestre', int(K.altas), int(K.iniciaron) + ' iniciaron · ' + pct(K.conversion)],
      ['Operaciones', int(K.ops), 'por fecha de factura'],
      ['Facturación', money0(K.facturacion), 'Indiana Brokers'],
      ['Utilidad', money0(K.utilidad), pct(K.facturacion ? K.utilidad / K.facturacion : 0) + ' margen'],
      ['Bonos a pagar', money(K.bonos), R.vendedores.filter(v => v.bonoTotal > 0).length + ' de ' + R.vendedores.length + ' vendedores']
    ];
    $('#kpis').innerHTML = kp.map(k => '<div class="kpi"><div class="k">' + k[0] + '</div><div class="v">' + k[1] + '</div><div class="s">' + k[2] + '</div></div>').join('');

    if (!R.vendedores.length) {
      $('#vendCards').innerHTML = '<div class="card empty-vend"><h3>Todavía no hay vendedores para medir</h3><p>' +
        (canEditGeneral()
          ? 'Por eso no salen tarjetas ni bonos. Ve a <b>Vendedores y bonos</b> y presiona <b>Importar configuración</b> para cargar el archivo de configuración (vendedores, niveles y metas), o agrégalos uno por uno con <b>+ Agregar vendedor</b>. El reporte se recalcula solo.'
          : 'Por eso no salen tarjetas ni bonos. Pídele a un administrador que capture los vendedores en el engrane → Configuración → Vendedores y bonos; el reporte se recalcula solo.') +
        '</p>' + (canEditGeneral() ? '<button class="primary" data-go="config-vendedores">Ir a Vendedores y bonos</button>' : '') + '</div>';
    } else
    $('#vendCards').innerHTML = R.vendedores.map(v => {
      const p = v.meta ? Math.min(v.utilidadAnio1 / v.meta, 1) : 0;
      const miniTable = (rows, label) => rows.length
        ? '<div class="sub-h">' + label + '</div><table class="mini"><thead><tr><th>Cliente</th><th class="num-r">Ops</th><th class="num-r">Utilidad</th></tr></thead><tbody>' +
          rows.map(g => '<tr><td>' + esc(g.cliente) + '</td><td class="num-r">' + int(g.ops) + '</td><td class="num-r">' + money(g.utilidad) + '</td></tr>').join('') + '</tbody></table>'
        : '<div class="sub-h">' + label + '</div><div class="hint">Sin clientes</div>';
      const otrasTot = {};
      v.otras.forEach(o => { if (!o.facturado) return; const m = o.moneda || 'sin moneda'; otrasTot[m] = (otrasTot[m] || 0) + o.facturado; });
      const otrasTxt = Object.keys(otrasTot).length ? Object.entries(otrasTot).map(([m, t]) => money0(t) + ' ' + m).join(' · ') : (v.otras.length ? v.otras.length + ' clientes, $0 facturado' : '—');
      return '<div class="vcard">' +
        '<div class="vcard-head"><div><div class="vname">' + esc(v.nombre) + '</div><div class="vcanon">' + esc(v.canon) + '</div></div>' +
        '<div class="row gap" style="gap:6px"><span class="badge lvl">' + esc(v.nivel || '—') + '</span><span class="badge ' + (v.cumple === 'SI' ? 'si">Cumple' : 'no">No cumple') + '</span></div></div>' +
        '<div><div class="meta-line"><span class="big">' + money(v.utilidadAnio1) + '</span><span class="hint">meta ' + money0(v.meta) + ' · ' + pct(v.meta ? v.utilidadAnio1 / v.meta : 0) + '</span></div>' +
        '<div class="bar' + (p >= 1 ? ' full' : '') + '"><div style="width:' + (p * 100).toFixed(1) + '%"></div></div><div class="hint">Utilidad de clientes Año 1' + (v.utilidadOtras1 ? ': Brokers ' + money(v.utilidadBrokers1) + ' + otras empresas ' + money(v.utilidadOtras1) : '') + '</div></div>' +
        '<div class="vstats">' +
        '<span>Utilidad Año 2</span><span>' + money(v.utilidadAnio2) + '</span>' +
        (v.utilidadOtras2 ? '<span>· de otras empresas</span><span>' + money(v.utilidadOtras2) + '</span>' : '') +
        '<span>Bono Año 1' + (v.modoAnio1 === 'flat' ? ' (flat)' : '') + '</span><span>' + money(v.bonoAnio1) + '</span>' +
        '<span>Bono Año 2</span><span>' + money(v.bonoAnio2) + '</span>' +
        '<span class="tot">Bono total</span><span class="tot">' + money(v.bonoTotal) + '</span>' +
        '<span>Altas del trimestre</span><span>' + v.altasQ.length + '</span>' +
        '<span>Facturado otras empresas' + (R.otrasInfo && R.otrasInfo.delTrimestre ? '' : ' (no cuenta)') + '</span><span>' + otrasTxt + '</span>' +
        '</div>' +
        '<details class="vdet"><summary>Ver clientes (' + (v.anio1.length + v.anio2.length) + ' cuentan para bono · ' + v.cartera.length + ' otros)</summary>' +
        miniTable(v.anio1, 'Año 1') + miniTable(v.anio2, 'Año 2') + miniTable(v.cartera, 'Otros del trimestre (no cuentan)') + '</details>' +
        '</div>';
    }).join('');

    renderTabs();
    updateNav();
    $('#dlName').textContent = fileName();
    $('#dlInfo').textContent = 'Dashboard, bonificación, hoja por vendedor, revisión de datos y detalle de operaciones';
  }

  function fileName() { const P = state.result.period; return 'REPORTE_TRIMESTRAL_VENTAS_Q' + P.quarter + '_' + P.year + '.xlsx'; }

  // Clientes asignados a mano cuya fecha de alta los deja sin bono y conviene confirmar.
  const porConfirmar = R => (R.asignados || []).filter(a => a.porConfirmar);
  const PENDIENTES = { sin: () => 0 };   // «sin alta» es informativo: no enciende el botón rojo
  const pendDe = (t, R) => (!t.warn ? 0 : (PENDIENTES[t.id] || t.count)(R));
  const TABS = [
    { id: 'aprox', label: 'Empates por confirmar', count: R => R.revision.aproximados.filter(a => !a.decision).length, warn: true },
    { id: 'altas', label: 'Fechas de alta', count: R => porConfirmar(R).length, warn: true },
    { id: 'sin', label: 'Clientes sin alta', count: R => R.sinAlta.filter(s => s.opsQ > 0).length, warn: true },
    { id: 'fechas', label: 'Fechas corregidas', count: R => R.revision.fechas.filter(f => f.tipo !== 'texto' && !f.decision).length, warn: true },
    { id: 'ejec', label: 'Todos los ejecutivos', count: R => R.porEjecutivo.length },
    { id: 'personas', label: 'Nombres unificados', count: R => R.revision.personas.filter(p => !p.decision).length, warn: true }
  ];

  // Decisiones de revisión: dónde se guarda cada tipo dentro de la configuración.
  const DEC_STORE = { aprox: 'decisiones', fecha: 'decisionesFecha', persona: 'decisionesPersona' };
  const PEND_HINT = ' Lo pendiente se calcula con la propuesta del sistema, como si estuviera aceptado. Lo que ya revisaste queda guardado para todo el equipo: al subir otro archivo solo se pregunta lo nuevo.';

  function decCell(kind, key, dec, conAlternativa) {
    const k = esc(key);
    const st = dec === 'aceptar' ? '<span class="st acc">Aceptado</span>' : dec === 'rechazar' ? '<span class="st rec">Rechazado</span>' : '<span class="st pend">Pendiente</span>';
    const b = (val, cls, txt) => '<button class="' + cls + (dec === val ? ' on' : '') + '" data-decide="' + kind + '" data-key="' + k + '" data-val="' + val + '" title="' + (dec === val ? 'Clic otra vez para dejarlo pendiente' : '') + '">' + txt + '</button>';
    return '<div class="dec">' + st + (conAlternativa === false ? b('aceptar', 'ok', 'Enterado') : b('aceptar', 'ok', 'Aceptar') + b('rechazar', 'no', 'Rechazar')) + '</div>';
  }

  // Barra con conteo y «aceptar todos los pendientes» de la lista visible.
  function decBar(kind, rows, keyOf) {
    const pend = rows.filter(r => !r.decision), acc = rows.filter(r => r.decision === 'aceptar').length, rec = rows.filter(r => r.decision === 'rechazar').length;
    state.bulk = state.bulk || {};
    state.bulk[kind] = pend.map(keyOf);
    return '<div class="toolbar decbar"><span class="hint"><b>' + pend.length + '</b> por revisar · ' + acc + ' aceptado(s) · ' + rec + ' rechazado(s)</span>' +
      (pend.length ? '<button class="ghost mini" data-bulk="' + kind + '">Aceptar los ' + pend.length + ' pendientes</button>' : '') + '</div>';
  }

  // Primero lo que falta por revisar; lo ya decidido (hoy o con archivos anteriores) queda plegado abajo.
  function decTables(kind, rows, head, rowHtml) {
    const pend = rows.filter(r => !r.decision), done = rows.filter(r => r.decision);
    const tabla = L => '<table class="data"><thead><tr>' + head + '</tr></thead><tbody>' + L.map(rowHtml).join('') + '</tbody></table>';
    return (pend.length ? '<div class="dec-pend">' + tabla(pend) + '</div>' : '<div class="all-done">✓ Ya está todo revisado aquí. No hay nada nuevo por confirmar.</div>') +
      (done.length ? '<details class="dec-done" data-done="' + kind + '"' + (state.verRevisados && state.verRevisados[kind] ? ' open' : '') + '><summary>Ya revisados (' + done.length + ') · ábrelo si quieres cambiar alguno</summary>' + tabla(done) + '</details>' : '');
  }

  function renderTabs() {
    const R = state.result;
    const pend = TABS.reduce((n, t) => n + pendDe(t, R), 0);
    $('#navPend').hidden = !pend; $('#navPend').textContent = pend;
    // Botón de Resultados: rojo mientras haya detalles por revisar; verde cuando ya no.
    const gr = $('#goRev');
    gr.className = pend ? 'danger' : 'ghost ok-done';
    gr.innerHTML = pend ? '⚠ Revisar ' + pend + ' detalle' + (pend === 1 ? '' : 's') : '✓ Revisión al día';
    gr.title = pend ? 'Hay correcciones del sistema que alguien debe aceptar o rechazar' : 'No hay nada pendiente por confirmar';
    $('#tabs').innerHTML = TABS.map(t => {
      const n = t.count(R);
      return '<button data-tab="' + t.id + '" class="' + (state.tab === t.id ? 'on' : '') + '">' + t.label + ' <span class="cnt' + (t.warn && n ? ' warn' : '') + '">' + n + '</span></button>';
    }).join('');
    renderTabBody();
  }

  const fmtIso = t => { const d = /^\d{4}-\d{2}-\d{2}$/.test(t) ? new Date(t + 'T00:00:00Z') : null; return d && !isNaN(d) ? E.fmtDate(d) : t; };
  const abierto = k => (state.verRevisados && state.verRevisados[k] ? ' open' : '');
  function renderTabBody() {
    const R = state.result, b = $('#tabBody');
    if (state.tab === 'aprox') {
      const rows = R.revision.aproximados;
      b.innerHTML = '<p class="hint">Nombres de cliente que no son idénticos al reporte de altas pero se parecen. <b>Aceptar</b>: el cliente cuenta para el vendedor de altas. <b>Rechazar</b>: no es el mismo cliente y se queda con el ejecutivo de la operación.' + PEND_HINT + '</p>' +
        (rows.length ? decBar('aprox', rows, a => a.clave) + decTables('aprox', rows, '<th>Cliente en operación</th><th>Cliente en altas</th><th>Vendedor</th><th>Motivo</th><th class="num-r">Ops</th><th>Decisión</th>',
          a => '<tr class="' + (a.aceptado ? '' : 'rej') + '"><td>' + esc(a.cliente) + '</td><td>' + esc(a.alta) + '</td><td>' + esc(a.vendedor) + '</td><td><span class="pill">' + esc(a.motivo) + '</span></td><td class="num-r">' + int(a.ops) + '</td>' +
            '<td class="ns">' + decCell('aprox', a.clave, a.decision) + '</td></tr>')
          : '<div class="empty">No hay empates aproximados.</div>');
    } else if (state.tab === 'altas') {
      const duda = porConfirmar(R), talVez = (R.asignados || []).filter(a => a.talVez);
      const tabla = l => '<table class="data altas"><thead><tr><th>Cliente</th><th class="num-r">Utilidad ' + R.period.label + '</th><th>¿Cuándo se dio de alta?</th></tr></thead><tbody>' +
        l.map(a => '<tr><td>' + esc(a.cliente) + '<div class="hint">' + esc(a.vendedor) + ' · 1er viaje ' + esc(E.fmtDate(a.primerViaje)) + '</div></td><td class="num-r">' + money(a.utilidadQ) + '</td>' +
          '<td><div class="assign" data-clave="' + esc(a.clave) + '"><input type="date" title="Fecha de alta real"><button class="ghost mini" data-asigfecha>Guardar</button><button class="ghost mini" data-asigviejo title="Es cliente de antes: no cuenta para bono">Es anterior</button></div></td></tr>').join('') + '</tbody></table>';
      b.innerHTML = '<p class="hint">Clientes que hoy <b>no cuentan para el bono</b> por su fecha de alta, pero parecen nuevos. Pon la fecha real, o marca «Es anterior» si es cliente de antes.</p>' +
        (duda.length ? tabla(duda) : '<div class="empty">Nada que confirmar.</div>') +
        (talVez.length ? '<details class="dec-done" data-done="talvez"' + abierto('talvez') + '><summary>Ya viajaban al empezar ' + R.period.year + ' (' + talVez.length + ')</summary><p class="hint">Parecen clientes de antes. Si alguno se dio de alta hace menos de dos años, pon su fecha para que cuente.</p>' + tabla(talVez) + '</details>' : '');
    } else if (state.tab === 'sin') {
      const f = E.clean(state.filtroSin);
      let rows = R.sinAlta.filter(s => !f || E.clean(s.cliente).includes(f));
      rows.sort((a, b) => b.utilidadQ - a.utilidadQ || b.utilidad - a.utilidad);
      const total = rows.length;
      rows = rows.slice(0, 80);
      const opts = ['<option value="">— Asignar a… —</option>'].concat(R.personas.map(p => '<option>' + esc(p) + '</option>')).join('');
      const LA = R.asignados || [];
      b.innerHTML = '<p class="hint">Clientes con operaciones en ' + R.period.year + ' que no aparecen en el reporte de altas. Por ahora cuentan para el ejecutivo de cada operación. Si sabes de quién es, asígnalo aquí; pon también su <b>fecha de alta real</b>: sin ella, o con una de hace más de dos años, el cliente no cuenta para el bono.</p>' +
        (LA.length ? '<details class="dec-done" data-done="asig"' + abierto('asig') + '><summary>Asignaciones guardadas (' + LA.length + ') · ' + LA.filter(x => x.cuenta).length + ' cuentan para bono</summary>' +
          '<table class="data"><thead><tr><th>Cliente</th><th>Vendedor</th><th>¿Cuenta para bono?</th><th>Fecha de alta</th></tr></thead><tbody>' +
          LA.map(a => '<tr><td>' + esc(a.cliente) + '</td><td>' + esc(a.vendedor) + '</td><td class="fd">' + (a.cuenta ? 'Sí, ' + esc(a.cohorte) : 'No') + '</td>' +
            '<td><div class="assign" data-clave="' + esc(a.clave) + '"><input type="date" value="' + esc(a.fecha) + '" title="Fecha de alta real"><button class="ghost mini" data-asigfecha>Guardar fecha</button><button class="ghost mini" data-unassign="' + esc(a.clave) + '">Quitar</button></div></td></tr>').join('') + '</tbody></table></details><br>' : '') +
        '<div class="toolbar"><input type="text" id="filtroSin" placeholder="Buscar cliente…" value="' + esc(state.filtroSin) + '"><span class="hint">' + total + ' cliente(s)' + (total > 80 ? ' · se muestran los 80 con más utilidad en el trimestre' : '') + '</span></div>' +
        '<table class="data"><thead><tr><th>Cliente</th><th class="num-r">Ops ' + R.period.label + '</th><th class="num-r">Utilidad ' + R.period.label + '</th><th class="num-r">Utilidad ' + R.period.year + '</th><th>1er viaje</th><th>Ejecutivo más frecuente</th><th>Asignar</th></tr></thead><tbody>' +
        rows.map(s => '<tr><td>' + esc(s.cliente) + '</td><td class="num-r">' + int(s.opsQ) + '</td><td class="num-r">' + money(s.utilidadQ) + '</td><td class="num-r">' + money(s.utilidad) + '</td><td class="fd">' + esc(s.primerViaje ? E.fmtDate(s.primerViaje) : '—') + '</td><td>' + esc(s.ejecutivoFrecuente) + (s.opsSinEjecutivo ? ' <span class="pill">' + s.opsSinEjecutivo + ' sin ejecutivo</span>' : '') + '</td>' +
          '<td><div class="assign" data-clave="' + esc(s.clave) + '" data-cliente="' + esc(s.cliente) + '"><select>' + opts + '</select><input type="date" title="Fecha de alta real; sin ella no cuenta para bono"><button class="ghost mini" data-assign>Guardar</button></div></td></tr>').join('') +
        '</tbody></table>';
    } else if (state.tab === 'fechas') {
      const all = R.revision.fechas;
      const rows = state.soloImportantes ? all.filter(x => x.tipo !== 'texto') : all;
      b.innerHTML = '<p class="hint">Fechas del reporte de altas que venían como texto («11-Enero-23», «7/Marzo/2024», «10-2-26») se convierten solas; aquí también salen las que el sistema corrigió o que conviene revisar. <b>Aceptar</b>: se usa la fecha propuesta. <b>Rechazar</b>: se hace lo que dice la columna «Si rechazas».' + PEND_HINT + '</p>' +
        '<div class="toolbar"><label class="check" style="margin:0"><input type="checkbox" id="soloImp"' + (state.soloImportantes ? ' checked' : '') + '> Solo correcciones y alertas (' + all.filter(x => x.tipo !== 'texto').length + ')</label><span class="hint">Total de fechas convertidas de texto: ' + all.filter(x => x.tipo === 'texto').length + '</span></div>' +
        (rows.length ? decBar('fecha', rows, x => x.id) + decTables('fecha', rows, '<th>Cliente</th><th>Campo</th><th>Valor original</th><th>Fecha propuesta</th><th>Nota</th><th>Si rechazas</th><th>Decisión</th>',
          x => '<tr class="' + (x.decision === 'rechazar' ? 'rej' : '') + '"><td>' + esc(x.cliente) + '<div class="hint">' + esc(x.where) + '</div></td><td>' + esc(x.campo) + '</td><td>' + esc(x.original) + '</td><td>' + esc(x.interpretada) + '</td><td>' + (x.tipo === 'texto' ? esc(x.nota) : '<span class="pill">' + esc(x.nota) + '</span>') + '</td>' +
            '<td class="ns hint">' + esc(x.siRechaza || 'No hay otra fecha que usar') + '</td><td class="ns">' + decCell('fecha', x.id, x.decision, !!x.siRechaza) + '</td></tr>')
          : '<div class="empty">Nada que revisar.</div>');
    } else if (state.tab === 'ejec') {
      b.innerHTML = '<table class="data"><thead><tr><th>Ejecutivo</th><th class="num-r">Altas</th><th class="num-r">Iniciaron</th><th class="num-r">Ops</th><th class="num-r">Facturación</th><th class="num-r">Utilidad</th><th class="num-r">% Util.</th><th class="num-r">Ticket prom.</th></tr></thead><tbody>' +
        R.porEjecutivo.map(d => '<tr><td>' + esc(d.ejecutivo) + '</td><td class="num-r">' + d.altas + '</td><td class="num-r">' + d.iniciaron + '</td><td class="num-r">' + int(d.ops) + '</td><td class="num-r">' + money(d.facturacion) + '</td><td class="num-r">' + money(d.utilidad) + '</td><td class="num-r">' + pct(d.pctUtilidad) + '</td><td class="num-r">' + money(d.ticket) + '</td></tr>').join('') + '</tbody></table>';
    } else if (state.tab === 'personas') {
      const rows = R.revision.personas;
      b.innerHTML = '<p class="hint">El mismo vendedor viene escrito distinto en cada archivo y el sistema lo unificó. <b>Aceptar</b>: es la misma persona. <b>Rechazar</b>: es otra persona y sus altas se reportan con el nombre como viene.' + PEND_HINT + '</p>' +
        (rows.length ? decBar('persona', rows, p => p.clave) + decTables('persona', rows, '<th>Como venía en altas</th><th>Se reporta como</th><th>Si rechazas</th><th>Decisión</th>',
          p => '<tr class="' + (p.aceptado ? '' : 'rej') + '"><td>' + esc(p.original) + '</td><td>' + esc(p.asignado) + '</td><td class="ns hint">' + esc(p.siRechaza) + '</td><td class="ns">' + decCell('persona', p.clave, p.decision) + '</td></tr>')
          : '<div class="empty">No hubo nombres que unificar.</div>');
    }
  }

  async function download() {
    if (!state.result) return;
    if (!window.ExcelJS) { toast('No cargó la librería para generar Excel. Revisa tu conexión y recarga.', true); return; }
    busy('Generando Excel…'); await tick();
    try {
      const blob = await window.IBExport.exportWorkbook(state.result);
      const a = document.createElement('a');
      a.href = URL.createObjectURL(blob); a.download = fileName();
      document.body.appendChild(a); a.click(); a.remove();
      setTimeout(() => URL.revokeObjectURL(a.href), 4000);
      toast('Listo: ' + fileName());
    } catch (e) {
      console.error(e);
      toast('No se pudo generar el Excel: ' + e.message, true);
    }
    busy(null);
  }

  // ───────── eventos ─────────
  function bind() {
    const drop = $('#drop');
    ['dragenter', 'dragover'].forEach(ev => drop.addEventListener(ev, e => { e.preventDefault(); drop.classList.add('over'); }));
    ['dragleave', 'drop'].forEach(ev => drop.addEventListener(ev, e => { e.preventDefault(); drop.classList.remove('over'); }));
    drop.addEventListener('drop', e => addFiles(e.dataTransfer.files));
    $('#fileAll').addEventListener('change', e => { addFiles(e.target.files); e.target.value = ''; });
    $('#slots').addEventListener('change', e => {
      const slot = e.target.dataset.slot;
      if (slot && e.target.files.length) { addFiles(e.target.files, slot); e.target.value = ''; }
    });
    $('#slots').addEventListener('click', e => {
      const q = e.target.dataset.quitar;
      if (q) {
        e.preventDefault();
        if (state.cloud && state.fileVer[q]) {
          if (!arm(e.target, '¿Quitar para todos? Clic otra vez', 'Quitar')) return;
          delete state.fileVer[q];
          Cloud.unshareFile(q).catch(err => toast('No se pudo quitar de la nube: ' + err.message, true));
        }
        delete state.files[q]; renderSlots(); if (state.result) scheduleCalc(0);
      }
    });

    $('#year').addEventListener('change', e => { state.cfg.year = +e.target.value; state.cfg.periodoElegido = true; renderConfig(); renderSlots(); onConfigChange(); });
    $('#quarter').addEventListener('click', e => {
      const b = e.target.closest('button'); if (!b) return;
      state.cfg.quarter = +b.dataset.q; state.cfg.periodoElegido = true;
      document.querySelectorAll('#quarter button').forEach(x => x.classList.toggle('on', x === b));
      renderConfig(); onConfigChange();
    });
    $('#tasa1').addEventListener('change', e => { state.cfg.tasaAnio1 = (+e.target.value || 0) / 100; onConfigChange(); });
    $('#tasa2').addEventListener('change', e => { state.cfg.tasaAnio2 = (+e.target.value || 0) / 100; onConfigChange(); });
    for (const [id, k] of OTRAS_TASAS) $(id).addEventListener('change', e => { state.cfg[k] = (+e.target.value || 0) / 100; onConfigChange(); });
    $('#tipoCambio').addEventListener('change', e => {
      const t = Object.assign({}, state.cfg.tiposCambio), v = +e.target.value;
      if (v > 0) t[trimKey()] = v; else delete t[trimKey()];
      state.cfg.tiposCambio = t; onConfigChange();
    });
    $('#slots').addEventListener('change', e => {
      if (e.target.id !== 'otrasTrim' || !state.files.otras) return;
      const f = state.files.otras, antes = f.trimestre || '';
      f.trimestre = e.target.value; renderSlots();
      if (state.result) scheduleCalc(0);
      if (state.cloud) Cloud.setFileQuarter('otras', f.trimestre).catch(err => {
        f.trimestre = antes; renderSlots(); if (state.result) scheduleCalc(0);
        toast('No se guardó el trimestre del archivo: ' + err.message, true);
      });
    });
    $('#excluirCanc').addEventListener('change', e => { state.cfg.excluirCancelados = e.target.checked; onConfigChange(); });

    const vt = $('#vendTable tbody');
    vt.addEventListener('change', e => {
      const tr = e.target.closest('tr'); const k = e.target.dataset.k; if (!tr || !k) return;
      const v = state.cfg.vendedores[+tr.dataset.i];
      if (k === 'meta') v.meta = +e.target.value || 0;
      else v[k] = e.target.value;
      if (k === 'nivel') { v.meta = v.nivel === 'Senior' ? 30000 : 15000; renderConfig(); }
      onConfigChange();
    });
    vt.addEventListener('click', e => {
      const d = e.target.dataset.del; if (d === undefined) return;
      state.cfg.vendedores.splice(+d, 1); renderConfig(); onConfigChange();
    });
    $('#addVend').addEventListener('click', () => {
      state.cfg.vendedores.push({ nombre: '', nivel: 'Junior', meta: 15000, modoAnio1: 'excedente' });
      renderConfig();
      const inputs = document.querySelectorAll('#vendTable input[data-k=nombre]');
      inputs[inputs.length - 1].focus();
    });
    $('#exportCfg').addEventListener('click', () => {
      const data = Object.assign({ tipo: 'reporte-trimestral-config', version: 1 }, state.cfg);
      const blob = new Blob([JSON.stringify(data, null, 2)], { type: 'application/json' });
      const a = document.createElement('a');
      a.href = URL.createObjectURL(blob); a.download = 'configuracion-reporte-trimestral.json';
      document.body.appendChild(a); a.click(); a.remove();
      setTimeout(() => URL.revokeObjectURL(a.href), 4000);
      toast('Configuración exportada. Compártela solo con tu equipo.');
    });
    $('#importCfg').addEventListener('change', async e => {
      const file = e.target.files[0]; e.target.value = '';
      if (!file) return;
      try {
        const data = JSON.parse(await file.text());
        if (!data || !Array.isArray(data.vendedores)) throw new Error('no tiene la lista de vendedores');
        const pick = {};
        for (const k of ['vendedores', 'tasaAnio1', 'tasaAnio2', 'tasaTransport', 'tasaLogis', 'tasaTransfer', 'tiposCambio', 'excluirCancelados', 'decisiones', 'decisionesFecha', 'decisionesPersona', 'asignaciones']) if (k in data) pick[k] = data[k];
        for (const k of ['decisiones', 'decisionesFecha', 'decisionesPersona']) {
          if (!(k in pick)) continue;
          const src = pick[k] && typeof pick[k] === 'object' ? pick[k] : {}, out = {};
          for (const [kk, vv] of Object.entries(src)) if (vv === 'aceptar' || vv === 'rechazar') out[kk] = vv;
          pick[k] = out;
        }
        pick.vendedores = pick.vendedores.filter(x => x && x.nombre).map(x => ({
          nombre: String(x.nombre), nivel: x.nivel === 'Senior' ? 'Senior' : 'Junior',
          meta: +x.meta || 0, modoAnio1: x.modoAnio1 === 'flat' ? 'flat' : 'excedente'
        }));
        Object.assign(state.cfg, pick);
        renderConfig(); onConfigChange();
        if (state.cloud) for (const st of Object.keys(DEC_GRUPO)) if (pick[st]) pushDec(st, pick[st]);
        toast('Configuración importada: ' + state.cfg.vendedores.length + ' vendedor(es).');
      } catch (err) {
        toast('No se pudo importar el archivo: ' + err.message, true);
      }
    });
    $('#resetCfg').addEventListener('click', () => {
      const b = $('#resetCfg');
      if (!b.dataset.armed) {
        b.dataset.armed = '1'; b.textContent = '¿Seguro? Clic otra vez';
        setTimeout(() => { delete b.dataset.armed; b.textContent = 'Restablecer'; }, 4000);
        return;
      }
      delete b.dataset.armed; b.textContent = 'Restablecer';
      const keep = { tiposCambio: state.cfg.tiposCambio, decisiones: state.cfg.decisiones, decisionesFecha: state.cfg.decisionesFecha, decisionesPersona: state.cfg.decisionesPersona, asignaciones: state.cfg.asignaciones };
      state.cfg = Object.assign(deep(E.DEFAULT_CONFIG), keep);
      renderConfig(); onConfigChange();
    });

    $('#calc').addEventListener('click', () => { if (canEditGeneral()) state.cfg.vendedores = state.cfg.vendedores.filter(v => v.nombre.trim()); renderConfig(); saveCfg(); pushGeneral();
      if (state.cloud) Cloud.savePeriodo(+state.cfg.year, +state.cfg.quarter).catch(e => console.error(e));
      calc().then(() => { if (state.result) go('resultados'); }); });
    $('#download').addEventListener('click', download);

    $('#tabs').addEventListener('click', e => { const b = e.target.closest('button'); if (!b) return; state.tab = b.dataset.tab; renderTabs(); });
    $('#tabBody').addEventListener('click', e => {
      const t = e.target;
      if (state.view && (t.dataset.decide || t.dataset.bulk || t.dataset.assign !== undefined || t.dataset.unassign !== undefined || t.dataset.asigfecha !== undefined || t.dataset.asigviejo !== undefined)) return;
      if (t.dataset.decide) {
        const store = DEC_STORE[t.dataset.decide];
        const m = state.cfg[store] = state.cfg[store] || {};
        const k = t.dataset.key, v = t.dataset.val;
        if (m[k] === v) delete m[k]; else m[k] = v;   // clic sobre la opción activa la deja pendiente
        pushDec(store, { [k]: m[k] || null });
        saveCfg(); scheduleCalc(0);
      } else if (t.dataset.bulk) {
        const store = DEC_STORE[t.dataset.bulk];
        const m = state.cfg[store] = state.cfg[store] || {};
        const keys = (state.bulk && state.bulk[t.dataset.bulk]) || [];
        const cambios = {};
        for (const k of keys) { m[k] = 'aceptar'; cambios[k] = 'aceptar'; }
        pushDec(store, cambios);
        saveCfg(); toast(keys.length + ' aceptado(s).'); scheduleCalc(0);
      } else if (t.dataset.assign !== undefined) {
        const box = t.closest('.assign');
        const vend = box.querySelector('select').value;
        if (!vend) { toast('Elige a qué vendedor asignarlo.', true); return; }
        state.cfg.asignaciones = state.cfg.asignaciones || {};
        const asig = { vendedor: vend, fecha: box.querySelector('input').value || '', cliente: box.dataset.cliente };
        state.cfg.asignaciones[box.dataset.clave] = asig;
        pushDec('asignaciones', { [box.dataset.clave]: asig });
        saveCfg(); toast('Asignado a ' + vend + (asig.fecha ? '.' : '. Sin fecha de alta no cuenta para el bono.')); scheduleCalc(0);
      } else if (t.dataset.asigfecha !== undefined || t.dataset.asigviejo !== undefined) {
        const box = t.closest('.assign'), k = box.dataset.clave, viejo = t.dataset.asigviejo !== undefined, f = box.querySelector('input').value;
        const act = (state.cfg.asignaciones || {})[k];
        if (!act) { toast('Esa asignación ya no existe; alguien la quitó.', true); return; }
        if (!viejo && !f) { toast('Captura la fecha de alta.', true); return; }
        const asig = Object.assign({}, act, { confirmada: true }, viejo ? {} : { fecha: f });
        state.cfg.asignaciones[k] = asig;
        pushDec('asignaciones', { [k]: asig });
        saveCfg(); toast(viejo ? 'Confirmado como cliente anterior.' : 'Fecha guardada: ' + fmtIso(f) + '.'); scheduleCalc(0);
      } else if (t.dataset.unassign !== undefined) {
        delete state.cfg.asignaciones[t.dataset.unassign]; pushDec('asignaciones', { [t.dataset.unassign]: null }); saveCfg(); scheduleCalc(0);
      }
    });
    $('#tabBody').addEventListener('toggle', e => {   // recuerda si «Ya revisados» está abierto al redibujar
      const k = e.target.dataset && e.target.dataset.done;
      if (k) (state.verRevisados = state.verRevisados || {})[k] = e.target.open;
    }, true);
    $('#tabBody').addEventListener('input', e => {
      if (e.target.id === 'filtroSin') {
        state.filtroSin = e.target.value;
        clearTimeout(state._ft); state._ft = setTimeout(() => { renderTabBody(); const i = $('#filtroSin'); i.focus(); i.setSelectionRange(i.value.length, i.value.length); }, 250);
      }
    });
    $('#tabBody').addEventListener('change', e => { if (e.target.id === 'soloImp') { state.soloImportantes = e.target.checked; renderTabBody(); } });
  }

  // ───────── secciones ─────────
  const SECS = ['calcular', 'resultados', 'revision', 'config', 'guia'];
  const CFG_TABS = ['vendedores', 'usuarios', 'historial'];
  const NEEDS_RESULT = { resultados: true, revision: true };
  // Direcciones: #calcular, #resultados, #revision, #config-vendedores, #config-usuarios, #config-historial
  function go(sec, noHash) {
    sec = sec || 'calcular';
    let sub = null;
    if (CFG_TABS.includes(sec)) { sub = sec; sec = 'config'; }
    else if (sec.startsWith('config-')) { sub = sec.slice(7); sec = 'config'; }
    if (!SECS.includes(sec)) sec = 'calcular';
    if (NEEDS_RESULT[sec] && !state.result) sec = 'calcular';
    state.sec = sec;
    SECS.forEach(x => { $('#sec-' + x).hidden = x !== sec; });
    if (sec === 'config') showCfgTab(sub || state.cfgTab);
    updateNav();
    const h = '#' + (sec === 'config' ? 'config-' + state.cfgTab : sec);
    if (!noHash && location.hash !== h) history.replaceState(null, '', h);
    window.scrollTo(0, 0);
  }
  function showCfgTab(t) {
    if (!CFG_TABS.includes(t) || (t !== 'vendedores' && !state.cloud)) t = 'vendedores';
    state.cfgTab = t;
    CFG_TABS.forEach(x => { $('#ct-' + x).hidden = x !== t; });
    document.querySelectorAll('#cfgTabs button').forEach(b => {
      b.classList.toggle('on', b.dataset.ct === t);
      if (b.classList.contains('cloud-only')) b.hidden = !state.cloud;
    });
    if (t === 'historial') loadHistoryList();
    if (t === 'usuarios') loadTeam();
  }
  // El recorrido guiado arranca solo la primera vez que se usa el sistema en este navegador.
  function firstGuide() { if (window.IBTour) window.IBTour.first(); }
  document.addEventListener('click', e => {
    if (e.target.closest('[data-tour-start]') && window.IBTour) { e.preventDefault(); window.IBTour.start(); }
  });
  // Menú del engrane (arriba a la derecha): Configuración, Guía y Salir.
  function gearOpen(open) {
    $('#gearMenu').hidden = !open; $('#gearBtn').setAttribute('aria-expanded', open ? 'true' : 'false');
  }
  $('#gearBtn').addEventListener('click', e => { e.stopPropagation(); gearOpen($('#gearMenu').hidden); });
  document.addEventListener('click', e => { if (!e.target.closest('#gear')) gearOpen(false); });
  $('#gearMenu').addEventListener('click', e => { if (e.target.closest('button')) gearOpen(false); });
  document.addEventListener('keydown', e => { if (e.key === 'Escape') gearOpen(false); });

  function updateNav() {
    $('#gearBtn').classList.toggle('on', state.sec === 'config' || state.sec === 'guia');
    document.querySelectorAll('#gearMenu [data-go]').forEach(b => b.classList.toggle('on', b.dataset.go === state.sec));
    document.querySelectorAll('#nav [data-go]').forEach(b => {
      b.classList.toggle('on', b.dataset.go === state.sec);
      const off = NEEDS_RESULT[b.dataset.go] && !state.result;
      b.disabled = !!off;
      b.title = off ? 'Primero calcula un trimestre (o abre uno del historial)' : '';
    });
    $('#dlbar').hidden = !(state.result && NEEDS_RESULT[state.sec] && !$('#app').hidden);
  }
  document.addEventListener('click', e => {
    const b = e.target.closest('[data-go]');
    if (b && !b.disabled) {
      e.preventDefault();
      if (b.id === 'goRev' && state.result) {   // abre directo la pestaña que tiene algo pendiente
        const t = TABS.find(x => pendDe(x, state.result));
        if (t) { state.tab = t.id; renderTabs(); }
      }
      go(b.dataset.go);
    }
  });
  window.addEventListener('hashchange', () => go(location.hash.slice(1), true));
  $('#cfgTabs').addEventListener('click', e => {
    const b = e.target.closest('[data-ct]'); if (!b) return;
    showCfgTab(b.dataset.ct);
    history.replaceState(null, '', '#config-' + state.cfgTab);
  });

  // ───────── nube (Firestore) ─────────
  const DEC_GRUPO = { decisiones: 'aprox', decisionesFecha: 'fecha', decisionesPersona: 'persona', asignaciones: 'asignaciones' };
  const fmtTs = t => {
    const d = t && t.toDate ? t.toDate() : (t instanceof Date ? t : null);
    return d ? d.toLocaleString('es-MX', { day: 'numeric', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit' }) : '—';
  };
  function normGeneral(src) {
    const tasa = k => (src[k] === undefined || src[k] === null ? E.DEFAULT_CONFIG[k] : +src[k] || 0);
    const tc = {};
    for (const k of Object.keys(src.tiposCambio || {}).sort()) if (+src.tiposCambio[k] > 0) tc[k] = +src.tiposCambio[k];
    return {
      vendedores: (src.vendedores || []).filter(v => v && v.nombre && String(v.nombre).trim()).map(v => ({
        nombre: String(v.nombre).trim(), nivel: v.nivel === 'Senior' ? 'Senior' : 'Junior', meta: +v.meta || 0, modoAnio1: v.modoAnio1 === 'flat' ? 'flat' : 'excedente'
      })),
      tasaAnio1: +src.tasaAnio1 || 0, tasaAnio2: +src.tasaAnio2 || 0,
      tasaTransport: tasa('tasaTransport'), tasaLogis: tasa('tasaLogis'), tasaTransfer: tasa('tasaTransfer'), tiposCambio: tc, excluirCancelados: src.excluirCancelados !== false
    };
  }
  function pushGeneral() {
    if (!state.cloud || !state.admin) return;
    clearTimeout(state._pg);
    state._pg = setTimeout(() => {
      const g = normGeneral(state.cfg), j = JSON.stringify(g);
      if (j === state.lastGeneral) return;
      state.lastGeneral = j;
      Cloud.saveGeneral(g).catch(err => toast('No se guardó la configuración en la nube: ' + err.message, true));
    }, 600);
  }
  function pushDec(store, cambios) {
    if (!state.cloud) return;
    Cloud.saveDecisiones({ [DEC_GRUPO[store]]: cambios }).catch(err => toast('No se guardó la decisión en la nube: ' + err.message, true));
  }
  // Las decisiones hechas antes de la v15 dependían de la fila del Excel. En cuanto se calcula con el
  // archivo en que se tomaron, se vuelven a guardar con su clave nueva, que sirve para cualquier archivo.
  function migrarDec(R) {
    if (!R || (state.cloud && !state.decInit)) return;
    const pasar = (store, rows, clave) => {
      const cambios = {}, vistos = {};
      for (const r of rows) {
        if (!r.legado) continue;
        const k = clave(r), m = state.cfg[store], v = m[r.legado];
        if (!v) continue;
        // Si dos filas iguales tenían respuestas distintas, se deja pendiente para que alguien decida.
        cambios[k] = k in vistos && vistos[k] !== v ? null : v;
        vistos[k] = v; cambios[r.legado] = null;
      }
      if (!Object.keys(cambios).length) return;
      for (const r of rows) r.legado = '';
      const m = state.cfg[store];
      for (const [k, v] of Object.entries(cambios)) if (v) m[k] = v; else delete m[k];
      saveCfg(); pushDec(store, cambios);
    };
    pasar('decisiones', R.revision.aproximados, a => a.clave);
    pasar('decisionesFecha', R.revision.fechas, x => x.id);
  }
  function onGeneral(g) {
    if (!g) {
      // Primera vez: el administrador sube lo que tiene en este navegador.
      if (state.admin && state.cfg.vendedores.some(v => v.nombre && v.nombre.trim())) {
        state.lastGeneral = null; pushGeneral(); toast('Se subió tu configuración de vendedores a la nube.');
      } else if (!state.admin) {
        state.cfg.vendedores = []; saveCfg(); renderConfig();
      }
      return;
    }
    const n = normGeneral(g), j = JSON.stringify(n);
    if (j === state.lastGeneral) return;   // eco de nuestro propio cambio
    state.lastGeneral = j;
    Object.assign(state.cfg, n);
    saveCfg(); renderConfig();
    if (state.result && !state.view) scheduleCalc(300);
  }
  function onDecisiones(d) {
    const remoto = { decisiones: d.aprox || {}, decisionesFecha: d.fecha || {}, decisionesPersona: d.persona || {}, asignaciones: d.asignaciones || {} };
    const local = {}; for (const k of Object.keys(DEC_GRUPO)) local[k] = state.cfg[k] || {};
    const vacio = o => Object.values(o).every(m => !Object.keys(m).length);
    if (!state.decInit) {
      state.decInit = true;
      if (vacio(remoto) && !vacio(local)) {   // primera vez: se suben las decisiones de este navegador
        Cloud.saveDecisiones({ aprox: local.decisiones, fecha: local.decisionesFecha, persona: local.decisionesPersona, asignaciones: local.asignaciones })
          .then(() => toast('Se subieron tus decisiones de revisión a la nube.')).catch(err => toast(err.message, true));
        return;
      }
    }
    if (JSON.stringify(remoto) === JSON.stringify(local)) { migrarDec(state.view ? state.live : state.result); return; }
    Object.assign(state.cfg, remoto);
    saveCfg();
    if (state.result && !state.view) scheduleCalc(300);
  }

  function showGate(msg, buttons) {
    $('#gate').hidden = false; $('#app').hidden = true; $('#nav').hidden = true; $('#dlbar').hidden = true; $('#gear').hidden = true;
    $('#gateMsg').innerHTML = msg;
    ['#signIn', '#createTeam', '#signOut2', '#offline', '#mailBox'].forEach(s => { $(s).hidden = !buttons.includes(s); });
    // «Crear el equipo» solo se ofrece abriendo la página con #crear-equipo (el equipo ya existe).
    if (location.hash === '#crear-equipo' && buttons.includes('#signOut2')) $('#createTeam').hidden = false;
  }
  function onAuth(C) {
    state.cloud = false; state.admin = false; state.decInit = false; state.lastGeneral = null;
    const box = $('#cloudBox');
    box.hidden = !C.user; $('#signOut').hidden = !C.user;
    if (!C.user) {
      showGate('Entra con el correo que tu administrador dio de alta. Los archivos y el reporte se guardan en la nube privada del equipo.', ['#signIn', '#mailBox']);
      return;
    }
    if (C.role === 'sin-acceso') {
      $('#cloudUser').innerHTML = '<span class="dot off"></span>' + esc(C.user.email);
      showGate('Entraste como <b>' + esc(C.user.email) + '</b>, pero ese correo todavía no está dado de alta. Pídele a un administrador que lo agregue en <b>⚙ → Configuración → Usuarios</b>, exactamente así, y luego recarga esta página.', ['#signOut2']);
      return;
    }
    state.cloud = true; state.admin = C.role === 'admin';
    renderWho();
    $('#gate').hidden = true; $('#app').hidden = false; $('#nav').hidden = false; $('#gear').hidden = false;
    firstGuide();
    go(location.hash.slice(1) || state.sec, true);
    renderConfig();
    if (state.result) renderResults();
    loadHistoryList();
    loadTeam();
  }
  function roleOf(m) {
    const T = state.team;
    if (T && T.owner === m) return 'Propietario';
    if (T ? T.admins.includes(m) : (m === Cloud.email() && state.admin)) return 'Administrador';
    return 'Miembro';
  }
  function nameOf(m) {
    if (!m) return '—';
    const n = state.team && state.team.nombres && state.team.nombres[m];
    return n || m;
  }
  function renderWho() {
    if (!state.cloud) return;
    const me = Cloud.email(), n = state.team && state.team.nombres && state.team.nombres[me];
    $('#cloudUser').innerHTML = '<span class="dot"></span>' + esc(n || me) + ' · ' + roleOf(me);
    $('#cloudUser').title = me;
  }

  // ── historial ──
  async function loadHistoryList() {
    try { state.historial = await Cloud.listHistory(); } catch (e) { toast('No se pudo leer el historial: ' + e.message, true); state.historial = []; }
    renderHistory();
  }
  function renderHistory() {
    const L = state.historial;
    $('#histList').innerHTML = L.length
      ? '<table class="data"><thead><tr><th>Trimestre</th><th class="num-r">Utilidad</th><th class="num-r">Bonos</th><th>Guardado por</th><th>Fecha</th><th></th></tr></thead><tbody>' +
        L.map(h => '<tr><td><b>' + esc(h.label || h.id) + '</b> <span class="hint">' + esc(h.mesesLabel || '') + '</span></td>' +
          '<td class="num-r">' + money0(h.kpis ? h.kpis.utilidad : 0) + '</td><td class="num-r">' + money(h.kpis ? h.kpis.bonos : 0) + '</td>' +
          '<td>' + esc(nameOf(h.guardadoPor)) + '</td><td>' + esc(fmtTs(h.guardado)) + '</td>' +
          '<td><div class="hist-actions"><button class="ghost mini" data-hopen="' + esc(h.id) + '">Abrir</button>' +
          (state.admin ? '<button class="ghost mini" data-hdel="' + esc(h.id) + '">Borrar</button>' : '') + '</div></td></tr>').join('') + '</tbody></table>'
      : '<div class="empty">Todavía no hay trimestres guardados. Calcula uno y presiona «Guardar en historial».</div>';
  }
  function arm(btn, texto, original) {
    if (btn.dataset.armed) { delete btn.dataset.armed; btn.textContent = original; return true; }
    btn.dataset.armed = '1'; btn.textContent = texto;
    setTimeout(() => { if (btn.dataset.armed) { delete btn.dataset.armed; btn.textContent = original; } }, 5000);
    return false;
  }
  async function saveHistory() {
    const R = state.result; if (!R || state.view) return;
    const btn = $('#saveHist'), id = R.period.year + '-Q' + R.period.quarter;
    if (!btn.dataset.armed) {
      const existe = state.historial.some(h => h.id === id);
      const incompleto = R.avisos.some(a => /incompleto/.test(a));
      if (existe || incompleto) { arm(btn, (existe ? 'Ya existe ' + R.period.label + '. ' : 'El trimestre está incompleto. ') + 'Clic otra vez para guardar', 'Guardar en historial'); return; }
    } else { delete btn.dataset.armed; btn.textContent = 'Guardar en historial'; }
    busy('Guardando ' + R.period.label + ' en el historial…'); await tick();
    try {
      const resumen = JSON.parse(JSON.stringify({
        year: R.period.year, quarter: R.period.quarter, label: R.period.label, mesesLabel: R.period.mesesLabel,
        kpis: R.kpis,
        vendedores: R.vendedores.map(v => ({ nombre: v.nombre, nivel: v.nivel || '', meta: v.meta, utilidadAnio1: v.utilidadAnio1, utilidadAnio2: v.utilidadAnio2, cumple: v.cumple, bonoTotal: v.bonoTotal })),
        archivos: Object.values(state.files).map(f => f.name),
        datosHasta: E.fmtDate(R.rangoDatos.hasta)
      }));
      const bytes = await Cloud.saveHistory(id, resumen, E.serializeResult(R));
      toast(R.period.label + ' guardado en el historial (' + Math.round(bytes / 1024) + ' KB).');
      await loadHistoryList();
    } catch (e) {
      console.error(e); toast('No se pudo guardar en el historial: ' + e.message, true);
    }
    busy(null);
  }
  async function openHistory(id) {
    busy('Abriendo ' + id + '…'); await tick();
    try {
      const { meta, texto } = await Cloud.loadHistory(id);
      const R = E.reviveResult(texto);
      if (!state.view) state.live = state.result;
      state.view = meta; state.result = R; state.tab = 'aprox';
      renderResults();
      busy(null);
      go('resultados');
    } catch (e) {
      console.error(e); busy(null); toast('No se pudo abrir: ' + e.message, true);
    }
  }
  $('#recalcBtn').addEventListener('click', () => {
    if (state.view) closeHistory();
    go('calcular');
    toast('Cambia los archivos o el periodo y presiona Calcular reporte.');
  });
  function closeHistory() {
    state.view = null; state.result = state.live; state.live = null;
    if (state.result) { renderResults(); scheduleCalc(0); }
    else { document.body.classList.remove('viewing'); $('#histBanner').hidden = true; go('calcular'); }
  }

  // ── equipo ──
  async function loadTeam() {
    if (!state.cloud) return;
    try { state.team = await Cloud.getTeam(); } catch (e) { toast('No se pudo leer los usuarios: ' + e.message, true); return; }
    // El equipo creado antes de existir «propietario»: lo toma quien lo creó (primer administrador).
    const me = Cloud.email();
    if (!state.team.owner && state.admin && state.team.admins[0] === me) {
      const T = deep(state.team); T.owner = me;
      try { await Cloud.saveTeam(T); state.team = T; } catch (e) { /* lo intentará la próxima vez */ }
    }
    renderTeam(); renderWho(); renderHistory();
  }
  function renderTeam() {
    const T = state.team; if (!T) return;
    const me = Cloud.email(), adm = state.admin;
    const orden = m => (m === T.owner ? 0 : T.admins.includes(m) ? 1 : 2);
    const todos = [...new Set(T.admins.concat(T.emails))]
      .sort((a, b) => orden(a) - orden(b) || nameOf(a).localeCompare(nameOf(b)));
    $('#teamTable tbody').innerHTML = todos.map(m => {
      const rol = roleOf(m), nombre = (T.nombres || {})[m] || '';
      const fijo = m === T.owner || m === me;   // al propietario nadie lo cambia; uno mismo tampoco se quita
      return '<tr><td>' + (adm ? '<input type="text" class="tname" data-tname="' + esc(m) + '" value="' + esc(nombre) + '" placeholder="Agregar nombre">' : esc(nombre || '—')) + '</td>' +
        '<td>' + esc(m) + (m === me ? ' <span class="hint">(tú)</span>' : '') + '</td>' +
        '<td><span class="badge ' + (rol === 'Propietario' ? 'own' : 'lvl') + '">' + rol + '</span></td><td><div class="hist-actions">' +
        (adm && !fijo ? '<button class="ghost mini" data-tadmin="' + esc(m) + '">' + (rol === 'Administrador' ? 'Quitar administrador' : 'Hacer administrador') + '</button><button class="ghost mini" data-tdel="' + esc(m) + '">Quitar acceso</button>' : '') +
        '</div></td></tr>';
    }).join('');
    $('#teamAddRow').hidden = !adm;
  }
  async function saveTeam(T, msg) {
    try { await Cloud.saveTeam(T); state.team = T; renderTeam(); renderWho(); renderHistory(); toast(msg); }
    catch (e) { toast('No se pudo guardar: ' + e.message, true); loadTeam(); }
  }

  function bindCloud() {
    $('#signIn').addEventListener('click', () => Cloud.signIn().catch(e => { if (!/popup-closed|cancelled/.test(e.code || '')) toast('No se pudo entrar: ' + e.message, true); }));
    const out = () => {
      // En computadoras compartidas no se dejan vendedores ni decisiones guardados.
      try { localStorage.removeItem(STORE); } catch (e) { /* ignorar */ }
      state.cfg = deep(E.DEFAULT_CONFIG); state.result = null; state.view = null; state.live = null;
      state.files = {}; state.fileVer = {}; renderSlots();
      $('#histBanner').hidden = true; document.body.classList.remove('viewing'); go('calcular'); renderConfig();
      Cloud.signOut();
    };
    $('#signOut').addEventListener('click', out);
    $('#signOut2').addEventListener('click', out);
    $('#createTeam').addEventListener('click', async () => {
      try { await Cloud.createTeam(); toast('Equipo creado. Eres el propietario.'); location.reload(); }
      catch (e) { toast('Ya existe un equipo: pide a un administrador que agregue tu correo.', true); }
    });
    $('#mailForm').addEventListener('submit', async e => {
      e.preventDefault();
      const m = $('#mailAddr').value.trim().toLowerCase();
      const msg = $('#mailMsg');
      if (!okMail(m)) { toast('Escribe un correo válido.', true); return; }
      $('#mailSend').disabled = true;
      try {
        await Cloud.sendLink(m);
        msg.className = 'mail-msg ok';
        msg.innerHTML = 'Listo: te mandamos un enlace a <b>' + esc(m) + '</b>. Ábrelo en <b>esta misma computadora y navegador</b>. Si no lo ves en unos minutos, revisa Correo no deseado.';
      } catch (err) {
        const c = err.code || '';
        msg.className = 'mail-msg err';
        msg.textContent = /operation-not-allowed/.test(c) ? 'La entrada por correo todavía no está activada. Avísale al administrador.'
          : /quota|too-many/.test(c) ? 'Se mandaron demasiados enlaces hoy. Intenta más tarde o entra con Google.'
          : 'No se pudo mandar el enlace: ' + err.message;
      }
      msg.hidden = false; $('#mailSend').disabled = false;
    });
    $('#offline').addEventListener('click', () => { $('#gate').hidden = true; $('#app').hidden = false; $('#nav').hidden = false; $('#gear').hidden = false; $('#cloudBox').hidden = true; firstGuide(); updateNav(); });
    $('#saveHist').addEventListener('click', saveHistory);
    $('#histRefresh').addEventListener('click', loadHistoryList);
    $('#histList').addEventListener('click', async e => {
      const t = e.target;
      if (t.dataset.hopen) openHistory(t.dataset.hopen);
      else if (t.dataset.hdel) {
        if (!arm(t, '¿Borrar? Clic otra vez', 'Borrar')) return;
        busy('Borrando ' + t.dataset.hdel + '…');
        try { await Cloud.deleteHistory(t.dataset.hdel); if (state.view && state.view.id === t.dataset.hdel) closeHistory(); toast('Borrado del historial.'); }
        catch (err) { toast('No se pudo borrar: ' + err.message, true); }
        busy(null); loadHistoryList();
      }
    });
    $('#histBanner').addEventListener('click', e => { if (e.target.id === 'histBack') closeHistory(); });
    $('#teamAdd').addEventListener('click', () => {
      const m = $('#teamEmail').value.trim().toLowerCase(), nombre = $('#teamName').value.trim();
      if (!okMail(m)) { toast('Escribe un correo válido.', true); return; }
      const T = deep(state.team);
      if (T.emails.includes(m) || T.admins.includes(m)) { toast('Ese correo ya tiene acceso.'); return; }
      T.emails.push(m); T.nombres = T.nombres || {}; if (nombre) T.nombres[m] = nombre;
      $('#teamEmail').value = ''; $('#teamName').value = '';
      saveTeam(T, (nombre || m) + ' ya puede entrar.');
    });
    $('#teamTable').addEventListener('change', e => {
      const t = e.target; if (!t.dataset.tname) return;
      const T = deep(state.team); T.nombres = T.nombres || {};
      const v = t.value.trim();
      if (v) T.nombres[t.dataset.tname] = v; else delete T.nombres[t.dataset.tname];
      saveTeam(T, 'Nombre guardado.');
    });
    $('#teamTable').addEventListener('click', e => {
      const t = e.target, T = deep(state.team);
      if ((t.dataset.tadmin || t.dataset.tdel) && (t.dataset.tadmin || t.dataset.tdel) === T.owner) return;
      if (t.dataset.tadmin) {
        const m = t.dataset.tadmin;
        if (T.admins.includes(m)) T.admins = T.admins.filter(x => x !== m); else { T.admins.push(m); if (!T.emails.includes(m)) T.emails.push(m); }
        saveTeam(T, 'Rol actualizado.');
      } else if (t.dataset.tdel) {
        if (!arm(t, '¿Quitar? Clic otra vez', 'Quitar acceso')) return;
        const m = t.dataset.tdel;
        T.admins = T.admins.filter(x => x !== m); T.emails = T.emails.filter(x => x !== m);
        if (T.nombres) delete T.nombres[m];
        saveTeam(T, nameOf(m) + ' ya no tiene acceso.');
      }
    });
  }

  function startCloud() {
    $('#privacy').textContent = 'Los archivos que cargas se comparten con tu equipo: todos ven lo mismo sin volver a subirlos.';
    showGate('Conectando…', []);
    bindCloud();
    Cloud.start({ onAuth, onGeneral, onDecisiones, onShared, onError: e => toast('Error de la nube: ' + e.message, true) })
      .catch(e => { console.error(e); showGate('No se pudo conectar con la nube (' + esc(e.message) + '). Revisa tu internet y recarga, o trabaja sin conexión con lo guardado en este navegador.', ['#offline']); });
  }

  renderSlots();
  renderConfig();
  bind();
  go(location.hash.slice(1), true);
  loadLibs();
  if (Cloud && Cloud.enabled) startCloud();
})();
