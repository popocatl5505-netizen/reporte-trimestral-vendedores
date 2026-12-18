/* Interfaz de la app: carga de archivos, configuración, revisión y descarga. */
(function () {
  'use strict';
  const E = window.IBEngine;
  const $ = s => document.querySelector(s);
  const STORE = 'ibReporteTrimestral.v1';

  const LIBS = [
    { global: 'XLSX', local: 'lib/xlsx.full.min.js', cdn: 'https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js' },
    { global: 'ExcelJS', local: 'lib/exceljs.min.js', cdn: 'https://cdn.jsdelivr.net/npm/exceljs@4.4.0/dist/exceljs.min.js' }
  ];
  const SLOTS = [
    { id: 'mensual', titulo: 'Reporte mensual IBL', desc: 'Viajes con ingreso, costo y utilidad (Indiana Brokers).', req: true },
    { id: 'altas', titulo: 'Altas de clientes Indiana Brokers', desc: 'Libro con hojas ALTAS 2022 … 2026. Define de quién es cada cliente.', req: true },
    { id: 'resumen', titulo: 'Resumen de altas de vendedores', desc: 'Opcional. Altas confirmadas por vendedor; gana en empates.', req: false },
    { id: 'otras', titulo: 'Facturación otras empresas', desc: 'Opcional. Transport / Logis / Transfer (solo facturado).', req: false }
  ];

  const deep = o => JSON.parse(JSON.stringify(o));
  const state = { files: {}, cfg: loadCfg(), result: null, tab: 'aprox', soloImportantes: true, filtroSin: '', calcTimer: null };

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
    for (const file of files) {
      busy('Leyendo ' + file.name + '…'); await tick();
      try {
        const wbk = await readWorkbook(file);
        const type = forced || E.detectType(wbk.sheets);
        if (type === 'desconocido') { toast('No reconocí «' + file.name + '». Súbelo en la casilla que corresponda.', true); continue; }
        wbk.type = type;
        state.files[type] = wbk;
        if (type === 'mensual') suggestPeriod(wbk);
      } catch (e) {
        console.error(e);
        toast('No se pudo leer «' + file.name + '»: ' + e.message, true);
      }
    }
    busy(null);
    renderSlots();
    if (state.result) scheduleCalc(0);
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

  function renderSlots() {
    $('#slots').innerHTML = SLOTS.map(s => {
      const f = state.files[s.id];
      const info = f ? esc(f.name) + ' · ' + f.sheets.length + ' hoja(s)' : 'Sin archivo';
      return '<div class="slot' + (f ? ' ok' : '') + '">' +
        '<div class="slot-head"><span class="slot-title">' + esc(s.titulo) + '</span>' +
        '<span class="tag ' + (f ? 'ok' : s.req ? 'req' : '') + '">' + (f ? 'Listo' : s.req ? 'Requerido' : 'Opcional') + '</span></div>' +
        '<div class="hint">' + esc(s.desc) + '</div>' +
        '<div class="slot-file' + (f ? '' : ' none') + '">' + info + '</div>' +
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
    $('#vendTable tbody').innerHTML = cfg.vendedores.map((v, i) =>
      '<tr data-i="' + i + '">' +
      '<td><input type="text" data-k="nombre" value="' + esc(v.nombre) + '"></td>' +
      '<td><select data-k="nivel"><option' + (v.nivel === 'Junior' ? ' selected' : '') + '>Junior</option><option' + (v.nivel === 'Senior' ? ' selected' : '') + '>Senior</option></select></td>' +
      '<td><div class="suffix"><span>$</span><input type="number" data-k="meta" step="500" min="0" value="' + (+v.meta) + '"></div></td>' +
      '<td><select data-k="modoAnio1"><option value="excedente"' + (v.modoAnio1 !== 'flat' ? ' selected' : '') + '>Excedente sobre meta</option><option value="flat"' + (v.modoAnio1 === 'flat' ? ' selected' : '') + '>Flat (toda la utilidad)</option></select></td>' +
      '<td><button class="x" title="Quitar" data-del="' + i + '">×</button></td></tr>').join('');
    $('#vendEmpty').hidden = cfg.vendedores.length > 0;
  }

  function onConfigChange() { saveCfg(); if (state.result) scheduleCalc(350); }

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
        otras: state.files.otras ? state.files.otras.sheets : []
      };
      state.result = E.build(input, state.cfg);
      renderResults();
    } catch (e) {
      console.error(e);
      toast('Error al calcular: ' + e.message, true);
    }
    busy(null);
  }

  // ───────── resultados ─────────
  function renderResults() {
    const R = state.result, P = R.period, K = R.kpis;
    $('#resultados').hidden = false;
    $('#resTitle').textContent = 'Resultados ' + P.label + ' · ' + P.mesesLabel;
    $('#resSub').textContent = 'Reporte mensual: ' + int(R.rangoDatos.operaciones) + ' operaciones del ' + E.fmtDate(R.rangoDatos.desde) + ' al ' + E.fmtDate(R.rangoDatos.hasta) + '.';
    $('#avisos').innerHTML = R.avisos.length ? '<ul class="avisos-list">' + R.avisos.map(a => '<li>' + esc(a) + '</li>').join('') + '</ul>' : '';
    const kp = [
      ['Altas del trimestre', int(K.altas), int(K.iniciaron) + ' iniciaron · ' + pct(K.conversion)],
      ['Operaciones', int(K.ops), 'por fecha de factura'],
      ['Facturación', money0(K.facturacion), 'Indiana Brokers'],
      ['Utilidad', money0(K.utilidad), pct(K.facturacion ? K.utilidad / K.facturacion : 0) + ' margen'],
      ['Bonos a pagar', money(K.bonos), R.vendedores.filter(v => v.bonoTotal > 0).length + ' de ' + R.vendedores.length + ' vendedores']
    ];
    $('#kpis').innerHTML = kp.map(k => '<div class="kpi"><div class="k">' + k[0] + '</div><div class="v">' + k[1] + '</div><div class="s">' + k[2] + '</div></div>').join('');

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
        '<div class="bar' + (p >= 1 ? ' full' : '') + '"><div style="width:' + (p * 100).toFixed(1) + '%"></div></div><div class="hint">Utilidad de clientes Año 1</div></div>' +
        '<div class="vstats">' +
        '<span>Utilidad Año 2</span><span>' + money(v.utilidadAnio2) + '</span>' +
        '<span>Bono Año 1' + (v.modoAnio1 === 'flat' ? ' (flat)' : '') + '</span><span>' + money(v.bonoAnio1) + '</span>' +
        '<span>Bono Año 2</span><span>' + money(v.bonoAnio2) + '</span>' +
        '<span class="tot">Bono total</span><span class="tot">' + money(v.bonoTotal) + '</span>' +
        '<span>Altas del trimestre</span><span>' + v.altasQ.length + '</span>' +
        '<span>Otras empresas (archivo)</span><span>' + otrasTxt + '</span>' +
        '</div>' +
        '<details class="vdet"><summary>Ver clientes (' + (v.anio1.length + v.anio2.length) + ' cuentan para bono · ' + v.cartera.length + ' otros)</summary>' +
        miniTable(v.anio1, 'Año 1') + miniTable(v.anio2, 'Año 2') + miniTable(v.cartera, 'Otros del trimestre (no cuentan)') + '</details>' +
        '</div>';
    }).join('');

    renderTabs();
    $('#dlbar').hidden = false;
    $('#dlName').textContent = fileName();
    $('#dlInfo').textContent = 'Dashboard, bonificación, hoja por vendedor, revisión de datos y detalle de operaciones';
  }

  function fileName() { const P = state.result.period; return 'REPORTE_TRIMESTRAL_VENTAS_Q' + P.quarter + '_' + P.year + '.xlsx'; }

  const TABS = [
    { id: 'aprox', label: 'Empates por confirmar', count: R => R.revision.aproximados.filter(a => !a.decision).length, warn: true },
    { id: 'sin', label: 'Clientes sin alta', count: R => R.sinAlta.filter(s => s.opsQ > 0).length, warn: true },
    { id: 'fechas', label: 'Fechas corregidas', count: R => R.revision.fechas.filter(f => f.tipo !== 'texto' && !f.decision).length, warn: true },
    { id: 'ejec', label: 'Todos los ejecutivos', count: R => R.porEjecutivo.length },
    { id: 'personas', label: 'Nombres unificados', count: R => R.revision.personas.filter(p => !p.decision).length, warn: true }
  ];

  // Decisiones de revisión: dónde se guarda cada tipo dentro de la configuración.
  const DEC_STORE = { aprox: 'decisiones', fecha: 'decisionesFecha', persona: 'decisionesPersona' };
  const PEND_HINT = ' Lo pendiente se calcula con la propuesta del sistema, como si estuviera aceptado. Las decisiones se recuerdan para el siguiente trimestre.';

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
    return '<div class="toolbar decbar"><span class="hint"><b>' + pend.length + '</b> pendiente(s) · ' + acc + ' aceptado(s) · ' + rec + ' rechazado(s)</span>' +
      (pend.length ? '<button class="ghost mini" data-bulk="' + kind + '">Aceptar los ' + pend.length + ' pendientes</button>' : '') + '</div>';
  }

  function renderTabs() {
    const R = state.result;
    $('#tabs').innerHTML = TABS.map(t => {
      const n = t.count(R);
      return '<button data-tab="' + t.id + '" class="' + (state.tab === t.id ? 'on' : '') + '">' + t.label + ' <span class="cnt' + (t.warn && n ? ' warn' : '') + '">' + n + '</span></button>';
    }).join('');
    renderTabBody();
  }

  function renderTabBody() {
    const R = state.result, b = $('#tabBody');
    if (state.tab === 'aprox') {
      const rows = R.revision.aproximados;
      b.innerHTML = '<p class="hint">Nombres de cliente que no son idénticos al reporte de altas pero se parecen. <b>Aceptar</b>: el cliente cuenta para el vendedor de altas. <b>Rechazar</b>: no es el mismo cliente y se queda con el ejecutivo de la operación.' + PEND_HINT + '</p>' +
        (rows.length ? decBar('aprox', rows, a => a.clave) + '<table class="data"><thead><tr><th>Cliente en operación</th><th>Cliente en altas</th><th>Vendedor</th><th>Motivo</th><th class="num-r">Ops</th><th>Decisión</th></tr></thead><tbody>' +
          rows.map(a => '<tr class="' + (a.aceptado ? '' : 'rej') + '"><td>' + esc(a.cliente) + '</td><td>' + esc(a.alta) + '</td><td>' + esc(a.vendedor) + '</td><td><span class="pill">' + esc(a.motivo) + '</span></td><td class="num-r">' + int(a.ops) + '</td>' +
            '<td class="ns">' + decCell('aprox', a.clave, a.decision) + '</td></tr>').join('') + '</tbody></table>'
          : '<div class="empty">No hay empates aproximados.</div>');
    } else if (state.tab === 'sin') {
      const f = E.clean(state.filtroSin);
      let rows = R.sinAlta.filter(s => !f || E.clean(s.cliente).includes(f));
      rows.sort((a, b) => b.utilidadQ - a.utilidadQ || b.utilidad - a.utilidad);
      const total = rows.length;
      rows = rows.slice(0, 80);
      const opts = ['<option value="">— Asignar a… —</option>'].concat(R.personas.map(p => '<option>' + esc(p) + '</option>')).join('');
      const asig = state.cfg.asignaciones || {};
      const asignados = Object.entries(asig);
      b.innerHTML = '<p class="hint">Clientes con operaciones en ' + R.period.year + ' que no aparecen en el reporte de altas. Por ahora cuentan para el ejecutivo de cada operación. Si sabes de quién es, asígnalo aquí; con fecha de alta también se calcula su cohorte (Año 1 / Año 2).</p>' +
        (asignados.length ? '<div class="sub-h">Asignaciones manuales guardadas (' + asignados.length + ')</div><table class="data"><tbody>' +
          asignados.map(([k, a]) => '<tr><td>' + esc(a.cliente || k) + '</td><td>' + esc(a.vendedor) + '</td><td>' + esc(a.fecha || 'sin fecha') + '</td><td><button class="ghost mini" data-unassign="' + esc(k) + '">Quitar</button></td></tr>').join('') + '</tbody></table><br>' : '') +
        '<div class="toolbar"><input type="text" id="filtroSin" placeholder="Buscar cliente…" value="' + esc(state.filtroSin) + '"><span class="hint">' + total + ' cliente(s)' + (total > 80 ? ' · se muestran los 80 con más utilidad en el trimestre' : '') + '</span></div>' +
        '<table class="data"><thead><tr><th>Cliente</th><th class="num-r">Ops ' + R.period.label + '</th><th class="num-r">Utilidad ' + R.period.label + '</th><th class="num-r">Utilidad ' + R.period.year + '</th><th>Ejecutivo más frecuente</th><th>Asignar</th></tr></thead><tbody>' +
        rows.map(s => '<tr><td>' + esc(s.cliente) + '</td><td class="num-r">' + int(s.opsQ) + '</td><td class="num-r">' + money(s.utilidadQ) + '</td><td class="num-r">' + money(s.utilidad) + '</td><td>' + esc(s.ejecutivoFrecuente) + (s.opsSinEjecutivo ? ' <span class="pill">' + s.opsSinEjecutivo + ' sin ejecutivo</span>' : '') + '</td>' +
          '<td><div class="assign" data-clave="' + esc(s.clave) + '" data-cliente="' + esc(s.cliente) + '"><select>' + opts + '</select><input type="date" title="Fecha de alta (opcional)"><button class="ghost mini" data-assign>Guardar</button></div></td></tr>').join('') +
        '</tbody></table>';
    } else if (state.tab === 'fechas') {
      const all = R.revision.fechas;
      const rows = state.soloImportantes ? all.filter(x => x.tipo !== 'texto') : all;
      b.innerHTML = '<p class="hint">Fechas del reporte de altas que venían como texto («11-Enero-23», «7/Marzo/2024», «10-2-26») se convierten solas; aquí también salen las que el sistema corrigió o que conviene revisar. <b>Aceptar</b>: se usa la fecha propuesta. <b>Rechazar</b>: se hace lo que dice la columna «Si rechazas».' + PEND_HINT + '</p>' +
        '<div class="toolbar"><label class="check" style="margin:0"><input type="checkbox" id="soloImp"' + (state.soloImportantes ? ' checked' : '') + '> Solo correcciones y alertas (' + all.filter(x => x.tipo !== 'texto').length + ')</label><span class="hint">Total de fechas convertidas de texto: ' + all.filter(x => x.tipo === 'texto').length + '</span></div>' +
        (rows.length ? decBar('fecha', rows, x => x.id) + '<table class="data"><thead><tr><th>Cliente</th><th>Campo</th><th>Valor original</th><th>Fecha propuesta</th><th>Nota</th><th>Si rechazas</th><th>Decisión</th></tr></thead><tbody>' +
          rows.map(x => '<tr class="' + (x.decision === 'rechazar' ? 'rej' : '') + '"><td>' + esc(x.cliente) + '<div class="hint">' + esc(x.where) + '</div></td><td>' + esc(x.campo) + '</td><td>' + esc(x.original) + '</td><td>' + esc(x.interpretada) + '</td><td>' + (x.tipo === 'texto' ? esc(x.nota) : '<span class="pill">' + esc(x.nota) + '</span>') + '</td>' +
            '<td class="ns hint">' + esc(x.siRechaza || 'No hay otra fecha que usar') + '</td><td class="ns">' + decCell('fecha', x.id, x.decision, !!x.siRechaza) + '</td></tr>').join('') + '</tbody></table>'
          : '<div class="empty">Nada que revisar.</div>');
    } else if (state.tab === 'ejec') {
      b.innerHTML = '<table class="data"><thead><tr><th>Ejecutivo</th><th class="num-r">Altas</th><th class="num-r">Iniciaron</th><th class="num-r">Ops</th><th class="num-r">Facturación</th><th class="num-r">Utilidad</th><th class="num-r">% Util.</th><th class="num-r">Ticket prom.</th></tr></thead><tbody>' +
        R.porEjecutivo.map(d => '<tr><td>' + esc(d.ejecutivo) + '</td><td class="num-r">' + d.altas + '</td><td class="num-r">' + d.iniciaron + '</td><td class="num-r">' + int(d.ops) + '</td><td class="num-r">' + money(d.facturacion) + '</td><td class="num-r">' + money(d.utilidad) + '</td><td class="num-r">' + pct(d.pctUtilidad) + '</td><td class="num-r">' + money(d.ticket) + '</td></tr>').join('') + '</tbody></table>';
    } else if (state.tab === 'personas') {
      const rows = R.revision.personas;
      b.innerHTML = '<p class="hint">El mismo vendedor viene escrito distinto en cada archivo y el sistema lo unificó. <b>Aceptar</b>: es la misma persona. <b>Rechazar</b>: es otra persona y sus altas se reportan con el nombre como viene.' + PEND_HINT + '</p>' +
        (rows.length ? decBar('persona', rows, p => p.clave) + '<table class="data"><thead><tr><th>Como venía en altas</th><th>Se reporta como</th><th>Si rechazas</th><th>Decisión</th></tr></thead><tbody>' +
          rows.map(p => '<tr class="' + (p.aceptado ? '' : 'rej') + '"><td>' + esc(p.original) + '</td><td>' + esc(p.asignado) + '</td><td class="ns hint">' + esc(p.siRechaza) + '</td><td class="ns">' + decCell('persona', p.clave, p.decision) + '</td></tr>').join('') + '</tbody></table>'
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
      if (q) { e.preventDefault(); delete state.files[q]; renderSlots(); if (state.result) scheduleCalc(0); }
    });

    $('#year').addEventListener('change', e => { state.cfg.year = +e.target.value; state.cfg.periodoElegido = true; onConfigChange(); });
    $('#quarter').addEventListener('click', e => {
      const b = e.target.closest('button'); if (!b) return;
      state.cfg.quarter = +b.dataset.q; state.cfg.periodoElegido = true;
      document.querySelectorAll('#quarter button').forEach(x => x.classList.toggle('on', x === b));
      onConfigChange();
    });
    $('#tasa1').addEventListener('change', e => { state.cfg.tasaAnio1 = (+e.target.value || 0) / 100; onConfigChange(); });
    $('#tasa2').addEventListener('change', e => { state.cfg.tasaAnio2 = (+e.target.value || 0) / 100; onConfigChange(); });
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
        for (const k of ['vendedores', 'tasaAnio1', 'tasaAnio2', 'excluirCancelados', 'decisiones', 'decisionesFecha', 'decisionesPersona', 'asignaciones']) if (k in data) pick[k] = data[k];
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
      const keep = { decisiones: state.cfg.decisiones, decisionesFecha: state.cfg.decisionesFecha, decisionesPersona: state.cfg.decisionesPersona, asignaciones: state.cfg.asignaciones };
      state.cfg = Object.assign(deep(E.DEFAULT_CONFIG), keep);
      renderConfig(); onConfigChange();
    });

    $('#calc').addEventListener('click', () => { state.cfg.vendedores = state.cfg.vendedores.filter(v => v.nombre.trim()); renderConfig(); saveCfg(); calc().then(() => $('#resultados').scrollIntoView({ behavior: 'smooth' })); });
    $('#download').addEventListener('click', download);

    $('#tabs').addEventListener('click', e => { const b = e.target.closest('button'); if (!b) return; state.tab = b.dataset.tab; renderTabs(); });
    $('#tabBody').addEventListener('click', e => {
      const t = e.target;
      if (t.dataset.decide) {
        const store = DEC_STORE[t.dataset.decide];
        const m = state.cfg[store] = state.cfg[store] || {};
        const k = t.dataset.key, v = t.dataset.val;
        if (m[k] === v) delete m[k]; else m[k] = v;   // clic sobre la opción activa la deja pendiente
        saveCfg(); scheduleCalc(0);
      } else if (t.dataset.bulk) {
        const store = DEC_STORE[t.dataset.bulk];
        const m = state.cfg[store] = state.cfg[store] || {};
        const keys = (state.bulk && state.bulk[t.dataset.bulk]) || [];
        for (const k of keys) m[k] = 'aceptar';
        saveCfg(); toast(keys.length + ' aceptado(s).'); scheduleCalc(0);
      } else if (t.dataset.assign !== undefined) {
        const box = t.closest('.assign');
        const vend = box.querySelector('select').value;
        if (!vend) { toast('Elige a qué vendedor asignarlo.', true); return; }
        state.cfg.asignaciones = state.cfg.asignaciones || {};
        state.cfg.asignaciones[box.dataset.clave] = { vendedor: vend, fecha: box.querySelector('input').value || '', cliente: box.dataset.cliente };
        saveCfg(); toast('Asignado a ' + vend); scheduleCalc(0);
      } else if (t.dataset.unassign !== undefined) {
        delete state.cfg.asignaciones[t.dataset.unassign]; saveCfg(); scheduleCalc(0);
      }
    });
    $('#tabBody').addEventListener('input', e => {
      if (e.target.id === 'filtroSin') {
        state.filtroSin = e.target.value;
        clearTimeout(state._ft); state._ft = setTimeout(() => { renderTabBody(); const i = $('#filtroSin'); i.focus(); i.setSelectionRange(i.value.length, i.value.length); }, 250);
      }
    });
    $('#tabBody').addEventListener('change', e => { if (e.target.id === 'soloImp') { state.soloImportantes = e.target.checked; renderTabBody(); } });
  }

  renderSlots();
  renderConfig();
  bind();
  loadLibs();
})();
