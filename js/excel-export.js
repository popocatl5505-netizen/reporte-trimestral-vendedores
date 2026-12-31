/*
 * Genera el Excel del reporte trimestral con ExcelJS (estilos + fórmulas vivas).
 * Las fórmulas de Dashboard, Bonificación y hojas por vendedor se recalculan en Excel
 * si alguien cambia una meta o una tasa (celdas en azul).
 */
(function (root) {
  'use strict';

  // Colores de la marca Indiana Brokers & Logistic: índigo (navy) y dorado.
  const C = {
    navy: 'FF342D79', navySoft: 'FFE6E4F2', band: 'FFF6F5FA', white: 'FFFFFFFF', gray: 'FF6B6979',
    gold: 'FFBAA94F', goldSoft: 'FFF6F2E2',
    line: 'FFD6D4E0', blue: 'FF0000FF', input: 'FFFFF8DC', green: 'FF1E7B3A', greenSoft: 'FFE3F4E8',
    red: 'FFB42318', redSoft: 'FFFDECEA', amberSoft: 'FFFFF4D6'
  };
  const LOGO = { src: 'img/indiana-logo.png', w: 623, h: 180 };
  let LOGOS = [];   // hojas con título, para poner el logo al final (cuando ya hay anchos de columna)
  const FMT = { money: '$#,##0.00', int: '#,##0', pct: '0.0%', date: 'dd/mm/yyyy', datetime: 'dd/mm/yyyy hh:mm' };
  const thin = { style: 'thin', color: { argb: C.line } };
  const BORDER = { top: thin, left: thin, bottom: thin, right: thin };

  function q(name) { return "'" + name.replace(/'/g, "''") + "'"; }
  function colL(n) { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }
  function esc(s) { return String(s).replace(/"/g, '""'); }

  function sheet(wb, name, opts) {
    const ws = wb.addWorksheet(name, { views: [{ showGridLines: false }], properties: { tabColor: opts && opts.tab ? { argb: opts.tab } : undefined } });
    ws.getColumn(1).width = 2.5;
    return ws;
  }
  function title(ws, text, sub, lastCol) {
    const c = ws.getCell('B1');
    c.value = text; c.font = { bold: true, size: 16, color: { argb: C.navy } };
    c.alignment = { vertical: 'middle' };
    ws.getRow(1).height = 30;
    if (lastCol) LOGOS.push({ ws, lastCol });
    if (sub) {
      const s = ws.getCell('B2');
      s.value = sub; s.font = { italic: true, size: 10, color: { argb: C.gray } };
      s.alignment = { wrapText: true, vertical: 'top' };
      if (lastCol) { ws.mergeCells(2, 2, 2, lastCol); ws.getRow(2).height = sub.length > 140 ? 42 : 18; }
    }
  }
  function header(ws, row, col, labels) {
    labels.forEach((l, i) => {
      const c = ws.getCell(row, col + i);
      c.value = l;
      c.font = { bold: true, color: { argb: C.white }, size: 10 };
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: C.navy } };
      c.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
      c.border = BORDER;
    });
    ws.getRow(row).height = 30;
  }
  function section(ws, row, text, span) {
    const c = ws.getCell(row, 2);
    c.value = text; c.font = { bold: true, size: 12, color: { argb: C.navy } };
    c.border = { bottom: { style: 'medium', color: { argb: C.gold } } };
    for (let i = 3; i < 2 + (span || 6); i++) ws.getCell(row, i).border = { bottom: { style: 'medium', color: { argb: C.gold } } };
  }
  function put(ws, row, col, value, fmt, extra) {
    const c = ws.getCell(row, col);
    c.value = value === undefined ? null : value;
    if (fmt) c.numFmt = fmt;
    c.border = BORDER;
    c.font = { size: 10 };
    c.alignment = { vertical: 'middle' };
    if (extra) Object.assign(c, extra);
    return c;
  }
  function f(formula, result) { return { formula, result: (result === undefined || result === null || (typeof result === 'number' && !isFinite(result))) ? 0 : result }; }
  function totalRow(ws, row, fromCol, toCol) {
    for (let i = fromCol; i <= toCol; i++) {
      const c = ws.getCell(row, i);
      c.font = { bold: true, size: 10 };
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: C.navySoft } };
      c.border = BORDER;
    }
  }
  function editable(c) {
    c.font = { color: { argb: C.blue }, bold: true, size: 10 };
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: C.input } };
  }
  function widths(ws, arr) { arr.forEach((w, i) => { ws.getColumn(i + 2).width = w; }); }
  function jsDate(d) { return d ? new Date(d.getTime()) : null; }
  function decTxt(d) { return d === 'aceptar' ? 'Aceptado' : d === 'rechazar' ? 'Rechazado' : 'Pendiente'; }
  function decTag(c, d) {
    if (d === 'aceptar' || d === 'rechazar') return siNo(c, d === 'aceptar' ? 'SI' : 'NO');
    c.font = { bold: true, size: 10, color: { argb: C.gray } };
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF1F0F5' } };
    c.alignment = { horizontal: 'center', vertical: 'middle' };
  }
  function siNo(c, v) {
    c.font = { bold: true, size: 10, color: { argb: v === 'SI' ? C.green : C.red } };
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: v === 'SI' ? C.greenSoft : C.redSoft } };
    c.alignment = { horizontal: 'center', vertical: 'middle' };
  }

  // Logo arriba a la derecha de cada hoja, alineado al final de su tabla.
  async function logoDataUrl() {
    try {
      const r = await fetch(LOGO.src);
      if (!r.ok) return null;
      const b = new Uint8Array(await r.arrayBuffer());
      let bin = ''; for (let i = 0; i < b.length; i += 0x8000) bin += String.fromCharCode.apply(null, b.subarray(i, i + 0x8000));
      return 'data:image/png;base64,' + btoa(bin);
    } catch (e) { return null; }
  }
  function placeLogos(wb, dataUrl) {
    const id = wb.addImage({ base64: dataUrl, extension: 'png' });
    const H = 34, W = Math.round(H * LOGO.w / LOGO.h);
    for (const { ws, lastCol } of LOGOS) {
      const px = c => Math.round((ws.getColumn(c).width || 8.43) * 7 + 5);
      let right = 0; for (let c = 1; c <= lastCol; c++) right += px(c);
      const left = Math.max(right - W, 0);
      let col = 1, acc = 0;
      while (acc + px(col) <= left) { acc += px(col); col++; }
      ws.addImage(id, { tl: { col: (col - 1) + (left - acc) / px(col), row: 0.08 }, ext: { width: W, height: H }, editAs: 'oneCell' });
    }
  }

  function sheetNameFor(v, used) {
    let base = (v.nombre || v.canon).trim().split(/\s+/)[0] || 'Vendedor';
    base = base.charAt(0).toUpperCase() + base.slice(1).toLowerCase();
    base = base.replace(/[\\\/\?\*\[\]:]/g, '').slice(0, 28);
    let n = base, i = 2;
    while (used.has(n.toLowerCase())) n = base + ' ' + (i++);
    used.add(n.toLowerCase());
    return n;
  }

  async function exportWorkbook(R) {
    const E = root.IBEngine;
    const P = R.period;
    const wb = new root.ExcelJS.Workbook();
    LOGOS = [];
    const logo = await logoDataUrl();
    wb.creator = 'Sistema Reporte Trimestral';
    wb.created = new Date();
    wb.calcProperties = Object.assign(wb.calcProperties || {}, { fullCalcOnLoad: true });

    const S = {
      dash: 'Dashboard Dirección', bono: 'Bonificación', altas: 'Altas del Periodo', cpe: 'Clientes por Ejecutivo',
      otras: 'Otras Empresas', sin: 'Clientes sin Alta', rev: 'Revisión de Datos', um: 'Utilidad Mensual', datos: 'Datos Reasignados'
    };
    // Las hojas se crean en orden; las referencias se calculan antes.
    const wsDash = sheet(wb, S.dash, { tab: C.navy });
    const wsBono = sheet(wb, S.bono, { tab: C.gold });
    const wsAltas = sheet(wb, S.altas);
    const wsCpe = sheet(wb, S.cpe);
    const used = new Set(Object.values(S).map(s => s.toLowerCase()));
    const vendSheets = R.vendedores.map(v => ({ v, ws: sheet(wb, sheetNameFor(v, used), { tab: 'FF7A73B8' }) }));
    const wsOtras = sheet(wb, S.otras);
    const wsSin = sheet(wb, S.sin);
    const wsRev = sheet(wb, S.rev, { tab: 'FFE0A100' });
    const wsUm = sheet(wb, S.um);
    const wsDatos = sheet(wb, S.datos);

    // ── Clientes por Ejecutivo ──
    const cpe = R.clientesPorEjecutivo;
    const CPE0 = 5, CPEn = Math.max(CPE0 + cpe.length - 1, CPE0);
    const rng = col => q(S.cpe) + '!$' + col + '$' + CPE0 + ':$' + col + '$' + CPEn;
    title(wsCpe, 'Clientes por Ejecutivo — Auditoría ' + P.label + ' (' + P.mesesLabel + ')',
      'Ejecutivo asignado según reporte de ALTAS; si el cliente no está en altas se usa el ejecutivo de la operación. Cohorte: Año 1 = 1ra operación (o alta) en los 12 meses previos al ' + E.fmtDate(P.last) + '; Año 2 = de 12 a 24 meses. "Método" indica cómo se empató el nombre del cliente.', 12);
    header(wsCpe, 4, 2, ['Ejecutivo', 'Cliente (operación)', 'Cliente en altas', 'Cohorte', 'Fecha Ref. (1ra op./alta)', 'Fuente del ejecutivo', '# Ops', 'Facturación', 'Utilidad', '% Utilidad', 'Método de empate']);
    cpe.forEach((g, i) => {
      const r = CPE0 + i;
      put(wsCpe, r, 2, g.ejecutivo); put(wsCpe, r, 3, g.cliente); put(wsCpe, r, 4, g.clienteAlta);
      const ch = put(wsCpe, r, 5, g.cohorte);
      if (g.cohorte === 'Año 1') ch.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: C.greenSoft } };
      else if (g.cohorte === 'Año 2') ch.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: C.navySoft } };
      put(wsCpe, r, 6, jsDate(g.fechaRef), FMT.date); put(wsCpe, r, 7, g.fuente);
      put(wsCpe, r, 8, g.ops, FMT.int); put(wsCpe, r, 9, g.facturacion, FMT.money); put(wsCpe, r, 10, g.utilidad, FMT.money);
      put(wsCpe, r, 11, f('IF(I' + r + '=0,0,J' + r + '/I' + r + ')', g.pctUtilidad), FMT.pct);
      const m = put(wsCpe, r, 12, g.metodo || '—');
      if (g.metodo === 'aproximado') m.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: C.amberSoft } };
    });
    widths(wsCpe, [28, 44, 44, 16, 14, 22, 8, 15, 14, 10, 14]);
    wsCpe.views = [{ state: 'frozen', ySplit: 4, xSplit: 2, showGridLines: false }];
    if (cpe.length) wsCpe.autoFilter = { from: { row: 4, column: 2 }, to: { row: CPEn, column: 12 } };

    // ── Altas del Periodo ──
    const al = R.altasPeriodo;
    const AL0 = 5, ALn = Math.max(AL0 + al.length - 1, AL0);
    const arng = col => q(S.altas) + '!$' + col + '$' + AL0 + ':$' + col + '$' + ALn;
    title(wsAltas, 'Altas de clientes — ' + P.label + ' (' + P.mesesLabel + ')',
      '"¿Inició operación?" = tiene 1ra operación registrada o aparece con operaciones en el reporte mensual. "# Ops" cuenta todo el reporte mensual cargado.', 9);
    header(wsAltas, 4, 2, ['Cliente', 'Vendedor (ejecutivo)', 'Fecha de alta', '1ra operación', '# Ops en reporte mensual', '¿Inició operación?', 'Empresa', 'Origen']);
    al.forEach((a, i) => {
      const r = AL0 + i;
      put(wsAltas, r, 2, a.cliente); put(wsAltas, r, 3, a.vendedor); put(wsAltas, r, 4, jsDate(a.fechaAlta), FMT.date);
      put(wsAltas, r, 5, jsDate(a.primeraOp), FMT.date); put(wsAltas, r, 6, a.ops, FMT.int);
      siNo(put(wsAltas, r, 7, a.inicio), a.inicio); put(wsAltas, r, 8, a.empresa); put(wsAltas, r, 9, a.where);
    });
    if (!al.length) put(wsAltas, AL0, 2, 'Sin altas en el periodo');
    widths(wsAltas, [46, 28, 13, 13, 12, 12, 30, 34]);
    wsAltas.views = [{ state: 'frozen', ySplit: 4, showGridLines: false }];

    // ── Bonificación ──
    title(wsBono, 'Bonificación Trimestral — ' + P.label,
      'Celdas en azul = editables (metas, modo y tasas); todo se recalcula. Año 1 "Excedente": tasa Año 1 sobre (utilidad Año 1 − meta), mínimo $0. Año 1 "Flat": tasa Año 1 sobre toda la utilidad Año 1. Año 2: tasa Año 2 sobre la utilidad Año 2 completa si cumplió la meta de Año 1; si no, sobre (utilidad Año 2 − meta), mínimo $0. La utilidad incluye Indiana Brokers + otras empresas (facturado × su porcentaje; pesos ÷ tipo de cambio).', 14);
    put(wsBono, 4, 2, 'Tasa Año 1').font = { bold: true, size: 10 };
    editable(put(wsBono, 4, 3, +R.config.tasaAnio1, FMT.pct));
    put(wsBono, 5, 2, 'Tasa Año 2').font = { bold: true, size: 10 };
    editable(put(wsBono, 5, 3, +R.config.tasaAnio2, FMT.pct));
    const OI = R.otrasInfo || { delTrimestre: false, tipoCambio: 0, mes: '' };
    const tasaDe = k => (R.config[k] === undefined ? E.DEFAULT_CONFIG[k] : +R.config[k]);
    [[4, 5, 'Transport', 6, tasaDe('tasaTransport')], [5, 5, 'Logis', 6, tasaDe('tasaLogis')], [4, 8, 'Transfer', 9, tasaDe('tasaTransfer')]].forEach(x => {
      put(wsBono, x[0], x[1], '% ' + x[2]).font = { bold: true, size: 10 };
      editable(put(wsBono, x[0], x[3], x[4], FMT.pct));
    });
    put(wsBono, 5, 8, 'T. cambio').font = { bold: true, size: 10 };
    editable(put(wsBono, 5, 9, OI.tipoCambio || null, '0.0000'));
    if (OI.mes) put(wsBono, 5, 10, 'pesos por dólar, ' + OI.mes);
    const TASA_CELDA = { Transport: '$F$4', Logis: '$F$5', Transfer: '$I$4' };
    const OT0 = 5, OTn = Math.max(OT0 + R.otras.length - 1, OT0);
    const orng = col => q(S.otras) + '!$' + col + '$' + OT0 + ':$' + col + '$' + OTn;
    // Utilidad aproximada de un renglón de otras empresas; colF = facturado, colM = moneda, colT = porcentaje.
    const utilOtra = (o, r, colF, colM, colT) => (o.cuenta ? f(colF + r + '*' + colT + r + (o.monedaTipo === 'MXP' ? '/' + q(S.bono) + '!$I$5' : ''), o.utilidad) : 0);
    const tasaOtra = o => (o.empresaGrupo ? f(q(S.bono) + '!' + TASA_CELDA[o.empresaGrupo], o.tasa) : '—');
    header(wsBono, 7, 2, ['Ejecutivo', 'Nivel', 'Meta trimestral', 'Modo Año 1', 'Utilidad Año 1', 'Excedente', 'Bono Año 1', '¿Cumple?', 'Utilidad Año 2', 'Bono Año 2', 'Bono TOTAL', 'De otras empresas Año 1', 'De otras empresas Año 2']);
    const B0 = 8;
    const bonoRow = new Map();
    R.vendedores.forEach((v, i) => {
      const r = B0 + i; bonoRow.set(v, r);
      put(wsBono, r, 2, v.canon).font = { bold: true, size: 10 };
      const nv = put(wsBono, r, 3, v.nivel); editable(nv);
      nv.dataValidation = { type: 'list', allowBlank: true, formulae: ['"Junior,Senior"'] };
      editable(put(wsBono, r, 4, v.meta, FMT.money));
      const md = put(wsBono, r, 5, v.modoAnio1 === 'flat' ? 'Flat' : 'Excedente'); editable(md);
      md.dataValidation = { type: 'list', allowBlank: false, formulae: ['"Excedente,Flat"'] };
      const name = 'B' + r;
      put(wsBono, r, 6, f('SUMIFS(' + rng('J') + ',' + rng('B') + ',' + name + ',' + rng('E') + ',"Año 1")+M' + r, v.utilidadAnio1), FMT.money);
      put(wsBono, r, 7, f('F' + r + '-D' + r, v.excedente), FMT.money);
      put(wsBono, r, 8, f('IF(E' + r + '="Flat",MAX(F' + r + '*$C$4,0),MAX(G' + r + '*$C$4,0))', v.bonoAnio1), FMT.money);
      siNo(put(wsBono, r, 9, f('IF(F' + r + '>=D' + r + ',"SI","NO")', v.cumple)), v.cumple);
      put(wsBono, r, 10, f('SUMIFS(' + rng('J') + ',' + rng('B') + ',' + name + ',' + rng('E') + ',"Año 2")+N' + r, v.utilidadAnio2), FMT.money);
      put(wsBono, r, 11, f('MAX(IF(I' + r + '="SI",J' + r + '*$C$5,(J' + r + '-D' + r + ')*$C$5),0)', v.bonoAnio2), FMT.money);
      put(wsBono, r, 12, f('H' + r + '+K' + r, v.bonoTotal), FMT.money).font = { bold: true, size: 10 };
      [['M', 13, 'Año 1', v.utilidadOtras1], ['N', 14, 'Año 2', v.utilidadOtras2]].forEach(x =>
        put(wsBono, r, x[1], f('SUMIFS(' + orng('L') + ',' + orng('B') + ',' + name + ',' + orng('J') + ',"' + x[2] + '")', x[3]), FMT.money));
    });
    const BT = B0 + R.vendedores.length;
    const sumV = k => R.vendedores.reduce((s, v) => s + v[k], 0);
    put(wsBono, BT, 2, 'TOTAL');
    put(wsBono, BT, 6, f('SUM(F' + B0 + ':F' + (BT - 1) + ')', sumV('utilidadAnio1')), FMT.money);
    put(wsBono, BT, 8, f('SUM(H' + B0 + ':H' + (BT - 1) + ')', sumV('bonoAnio1')), FMT.money);
    put(wsBono, BT, 10, f('SUM(J' + B0 + ':J' + (BT - 1) + ')', sumV('utilidadAnio2')), FMT.money);
    put(wsBono, BT, 11, f('SUM(K' + B0 + ':K' + (BT - 1) + ')', sumV('bonoAnio2')), FMT.money);
    put(wsBono, BT, 12, f('SUM(L' + B0 + ':L' + (BT - 1) + ')', sumV('bonoTotal')), FMT.money);
    [['M', 13, 'utilidadOtras1'], ['N', 14, 'utilidadOtras2']].forEach(x =>
      put(wsBono, BT, x[1], f('SUM(' + x[0] + B0 + ':' + x[0] + (BT - 1) + ')', R.vendedores.reduce((s, v) => s + (v[x[2]] || 0), 0)), FMT.money));
    totalRow(wsBono, BT, 2, 14);
    widths(wsBono, [30, 10, 14, 12, 15, 14, 13, 10, 15, 13, 14, 16, 16]);

    // ── Dashboard ──
    title(wsDash, 'DASHBOARD EJECUTIVO ' + P.label,
      'Periodo: ' + P.rango + ' · Utilidad y facturación por Fecha Factura · Ejecutivo según reporte de altas · Datos del reporte mensual: ' + E.fmtDate(R.rangoDatos.desde) + ' a ' + E.fmtDate(R.rangoDatos.hasta), 14);
    const K = R.kpis;
    const kp = [
      ['TOTAL ALTAS', f('COUNTA(' + arng('B') + ')', K.altas), FMT.int],
      ['INICIARON OPERACIÓN', f('COUNTIF(' + arng('G') + ',"SI")', K.iniciaron), FMT.int],
      ['% CONVERSIÓN', f('IF(B5=0,0,D5/B5)', K.conversion), FMT.pct],
      ['OPERACIONES', f('SUM(' + rng('H') + ')', K.ops), FMT.int],
      ['FACTURACIÓN', f('SUM(' + rng('I') + ')', K.facturacion), FMT.money],
      ['UTILIDAD', f('SUM(' + rng('J') + ')', K.utilidad), FMT.money],
      ['BONOS A PAGAR', f(q(S.bono) + '!L' + BT, K.bonos), FMT.money]
    ];
    if (!al.length) { kp[0][1] = 0; kp[1][1] = 0; }
    kp.forEach((k, i) => {
      const col = 2 + i * 2;
      wsDash.mergeCells(4, col, 4, col + 1); wsDash.mergeCells(5, col, 5, col + 1);
      const l = wsDash.getCell(4, col); l.value = k[0];
      l.font = { bold: true, size: 9, color: { argb: C.white } }; l.alignment = { horizontal: 'center', vertical: 'middle' };
      l.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: C.navy } };
      const v = wsDash.getCell(5, col); v.value = k[1]; v.numFmt = k[2];
      v.font = { bold: true, size: 15, color: { argb: C.navy } }; v.alignment = { horizontal: 'center', vertical: 'middle' };
      v.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: C.band } };
    });
    wsDash.getRow(4).height = 22; wsDash.getRow(5).height = 34;
    section(wsDash, 7, 'DESEMPEÑO POR EJECUTIVO', 10);
    header(wsDash, 8, 2, ['Ejecutivo', 'Altas', 'Iniciaron op.', '% Conversión', '# Ops', 'Facturación', 'Utilidad', '% Utilidad', 'Ticket prom.']);
    const D0 = 9;
    R.porEjecutivo.forEach((d, i) => {
      const r = D0 + i, n = 'B' + r;
      put(wsDash, r, 2, d.ejecutivo);
      put(wsDash, r, 3, al.length ? f('COUNTIF(' + arng('C') + ',' + n + ')', d.altas) : 0, FMT.int);
      put(wsDash, r, 4, al.length ? f('COUNTIFS(' + arng('C') + ',' + n + ',' + arng('G') + ',"SI")', d.iniciaron) : 0, FMT.int);
      put(wsDash, r, 5, f('IF(C' + r + '=0,0,D' + r + '/C' + r + ')', d.conversion), FMT.pct);
      put(wsDash, r, 6, f('SUMIF(' + rng('B') + ',' + n + ',' + rng('H') + ')', d.ops), FMT.int);
      put(wsDash, r, 7, f('SUMIF(' + rng('B') + ',' + n + ',' + rng('I') + ')', d.facturacion), FMT.money);
      put(wsDash, r, 8, f('SUMIF(' + rng('B') + ',' + n + ',' + rng('J') + ')', d.utilidad), FMT.money);
      put(wsDash, r, 9, f('IF(G' + r + '=0,0,H' + r + '/G' + r + ')', d.pctUtilidad), FMT.pct);
      put(wsDash, r, 10, f('IF(F' + r + '=0,0,G' + r + '/F' + r + ')', d.ticket), FMT.money);
      if (R.vendedores.some(v => v.canon === d.ejecutivo)) wsDash.getCell(r, 2).font = { bold: true, size: 10, color: { argb: C.navy } };
    });
    const DT = D0 + R.porEjecutivo.length;
    const sumD = k => R.porEjecutivo.reduce((s, d) => s + d[k], 0);
    put(wsDash, DT, 2, 'TOTAL');
    ['C', 'D', 'F', 'G', 'H'].forEach((c, j) => {
      const key = ['altas', 'iniciaron', 'ops', 'facturacion', 'utilidad'][j];
      const col = c.charCodeAt(0) - 64;
      put(wsDash, DT, col, f('SUM(' + c + D0 + ':' + c + (DT - 1) + ')', sumD(key)), j >= 3 ? FMT.money : FMT.int);
    });
    const ratio = (a, b) => (b ? a / b : 0);
    put(wsDash, DT, 5, f('IF(C' + DT + '=0,0,D' + DT + '/C' + DT + ')', ratio(sumD('iniciaron'), sumD('altas'))), FMT.pct);
    put(wsDash, DT, 9, f('IF(G' + DT + '=0,0,H' + DT + '/G' + DT + ')', ratio(sumD('utilidad'), sumD('facturacion'))), FMT.pct);
    put(wsDash, DT, 10, f('IF(F' + DT + '=0,0,G' + DT + '/F' + DT + ')', ratio(sumD('facturacion'), sumD('ops'))), FMT.money);
    totalRow(wsDash, DT, 2, 10);
    // Resumen de bono de vendedores medidos
    let r0 = DT + 3;
    section(wsDash, r0, 'VENDEDORES MEDIDOS — META Y BONO', 10);
    header(wsDash, r0 + 1, 2, ['Vendedor', 'Nivel', 'Meta', 'Utilidad Año 1', '% de meta', '¿Cumple?', 'Utilidad Año 2', 'Bono TOTAL']);
    R.vendedores.forEach((v, i) => {
      const r = r0 + 2 + i, br = bonoRow.get(v);
      put(wsDash, r, 2, v.canon);
      put(wsDash, r, 3, f(q(S.bono) + '!C' + br, v.nivel));
      put(wsDash, r, 4, f(q(S.bono) + '!D' + br, v.meta), FMT.money);
      put(wsDash, r, 5, f(q(S.bono) + '!F' + br, v.utilidadAnio1), FMT.money);
      put(wsDash, r, 6, f('IF(D' + r + '=0,0,E' + r + '/D' + r + ')', v.meta ? v.utilidadAnio1 / v.meta : 0), FMT.pct);
      siNo(put(wsDash, r, 7, f(q(S.bono) + '!I' + br, v.cumple)), v.cumple);
      put(wsDash, r, 8, f(q(S.bono) + '!J' + br, v.utilidadAnio2), FMT.money);
      put(wsDash, r, 9, f(q(S.bono) + '!L' + br, v.bonoTotal), FMT.money).font = { bold: true, size: 10 };
    });
    if (R.avisos.length) {
      let ra = r0 + 3 + R.vendedores.length;
      section(wsDash, ra, 'AVISOS', 10);
      R.avisos.forEach((a, i) => { const c = wsDash.getCell(ra + 1 + i, 2); c.value = '• ' + a; c.font = { size: 10, color: { argb: C.gray } }; });
    }
    widths(wsDash, [30, 10, 11, 12, 10, 15, 14, 10, 12, 4, 12, 12, 12, 12]);

    // ── Hojas por vendedor ──
    for (const { v, ws } of vendSheets) {
      const br = bonoRow.get(v);
      title(ws, 'Reporte ' + P.label + ' · ' + v.nombre,
        'Periodo: ' + P.mesesLabel + ' · Nivel ' + (v.nivel || '—') + ' · Cohorte Año 1 + Año 2 · Bono calculado en hoja "Bonificación"', 8);
      header(ws, 4, 2, ['Utilidad Año 1', 'Meta trimestral', '¿Cumple?', 'Bono Año 1', 'Utilidad Año 2', 'Bono Año 2', 'Bono TOTAL']);
      const refs = [['F', v.utilidadAnio1, FMT.money], ['D', v.meta, FMT.money], ['I', v.cumple], ['H', v.bonoAnio1, FMT.money], ['J', v.utilidadAnio2, FMT.money], ['K', v.bonoAnio2, FMT.money], ['L', v.bonoTotal, FMT.money]];
      refs.forEach((x, i) => {
        const c = put(ws, 5, 2 + i, f(q(S.bono) + '!' + x[0] + br, x[1]), x[2]);
        c.font = { bold: true, size: 12, color: { argb: C.navy } }; c.alignment = { horizontal: 'center', vertical: 'middle' };
        if (i === 2) siNo(c, v.cumple);
      });
      ws.getRow(5).height = 26;
      if (v.utilidadOtras1 || v.utilidadOtras2) {
        const c = ws.getCell(6, 2), B = q(S.bono) + '!';
        const t = (a, x) => 'TEXT(' + a + ',"$#,##0.00")' + (x ? '&"' + x + '"' : '');
        c.value = f('"Incluye otras empresas: "&' + t(B + 'M' + br, ' en Año 1 y ') + '&' + t(B + 'N' + br, ' en Año 2'), 'Incluye otras empresas: $' + v.utilidadOtras1.toFixed(2) + ' en Año 1 y $' + v.utilidadOtras2.toFixed(2) + ' en Año 2');
        c.font = { italic: true, size: 10, color: { argb: C.gray } };
      }
      let r = 8;
      const clientTable = (label, rows, withCohort) => {
        section(ws, r, label, 7); r++;
        header(ws, r, 2, withCohort ? ['Cliente', 'Cohorte', '# Ops', 'Facturación', 'Utilidad', '% Utilidad'] : ['Cliente', 'Fecha Ref.', '# Ops', 'Facturación', 'Utilidad', '% Utilidad']);
        r++;
        const first = r;
        for (const g of rows) {
          put(ws, r, 2, g.cliente);
          if (withCohort) put(ws, r, 3, g.cohorte); else put(ws, r, 3, jsDate(g.fechaRef), FMT.date);
          put(ws, r, 4, g.ops, FMT.int); put(ws, r, 5, g.facturacion, FMT.money); put(ws, r, 6, g.utilidad, FMT.money);
          put(ws, r, 7, f('IF(E' + r + '=0,0,F' + r + '/E' + r + ')', g.pctUtilidad), FMT.pct);
          r++;
        }
        if (!rows.length) { put(ws, r, 2, 'Sin clientes en este grupo').font = { italic: true, size: 10, color: { argb: C.gray } }; r++; }
        const t = rows.reduce((a, g) => ({ o: a.o + g.ops, fa: a.fa + g.facturacion, u: a.u + g.utilidad }), { o: 0, fa: 0, u: 0 });
        put(ws, r, 2, 'TOTAL');
        const last = Math.max(r - 1, first);
        put(ws, r, 4, rows.length ? f('SUM(D' + first + ':D' + last + ')', t.o) : 0, FMT.int);
        put(ws, r, 5, rows.length ? f('SUM(E' + first + ':E' + last + ')', t.fa) : 0, FMT.money);
        put(ws, r, 6, rows.length ? f('SUM(F' + first + ':F' + last + ')', t.u) : 0, FMT.money);
        put(ws, r, 7, f('IF(E' + r + '=0,0,F' + r + '/E' + r + ')', t.fa ? t.u / t.fa : 0), FMT.pct);
        totalRow(ws, r, 2, 7);
        r += 3;
      };
      clientTable('TABLA A — CLIENTES NUEVOS (Año 1) · cuentan para la meta', v.anio1);
      clientTable('TABLA B — CLIENTES AÑO 2', v.anio2);
      clientTable('TABLA C — OTROS CLIENTES DEL TRIMESTRE (cartera anterior / sin alta · no cuentan para bono)', v.cartera, true);
      // Altas del trimestre
      section(ws, r, 'ALTAS DEL TRIMESTRE', 7); r++;
      header(ws, r, 2, ['Cliente', 'Fecha de alta', '1ra operación', '# Ops', '¿Inició?', 'Empresa']); r++;
      for (const a of v.altasQ) {
        put(ws, r, 2, a.cliente); put(ws, r, 3, jsDate(a.fechaAlta), FMT.date); put(ws, r, 4, jsDate(a.primeraOp), FMT.date);
        put(ws, r, 5, a.ops, FMT.int); siNo(put(ws, r, 6, a.inicio), a.inicio); put(ws, r, 7, a.empresa); r++;
      }
      if (!v.altasQ.length) { put(ws, r, 2, 'Sin altas en el trimestre').font = { italic: true, size: 10, color: { argb: C.gray } }; r++; }
      r += 2;
      // Otras empresas
      section(ws, r, 'FACTURACIÓN EN OTRAS EMPRESAS (Transport / Logis / Transfer) · ' + (OI.delTrimestre ? 'cuenta para el bono' : 'NO se sumó al bono: el archivo no es solo de ' + P.label), 10); r++;
      header(ws, r, 2, ['Cliente', 'Empresa', 'Fecha de alta', '1ra operación', 'Facturado', 'Moneda', 'Cohorte', '% utilidad', 'Utilidad aprox. USD']); r++;
      const ofirst = r;
      for (const o of v.otras) {
        put(ws, r, 2, o.cliente); put(ws, r, 3, o.empresa); put(ws, r, 4, jsDate(o.fechaAlta), FMT.date); put(ws, r, 5, jsDate(o.primeraOp), FMT.date);
        put(ws, r, 6, o.facturado, FMT.money); put(ws, r, 7, o.moneda || '—');
        put(ws, r, 8, o.cohorte || '—'); put(ws, r, 9, tasaOtra(o), FMT.pct); put(ws, r, 10, utilOtra(o, r, 'F', 'G', 'I'), FMT.money); r++;
      }
      if (!v.otras.length) { put(ws, r, 2, 'Sin registros en el archivo de otras empresas').font = { italic: true, size: 10, color: { argb: C.gray } }; r++; }
      else {
        const monedas = [...new Set(v.otras.map(o => o.moneda || '—'))];
        for (const m of monedas) {
          put(ws, r, 2, 'TOTAL ' + m);
          put(ws, r, 6, f('SUMIF(G' + ofirst + ':G' + (ofirst + v.otras.length - 1) + ',"' + esc(m) + '",F' + ofirst + ':F' + (ofirst + v.otras.length - 1) + ')', v.otras.filter(o => (o.moneda || '—') === m).reduce((s, o) => s + o.facturado, 0)), FMT.money);
          put(ws, r, 7, m); totalRow(ws, r, 2, 7); r++;
        }
        const on = ofirst + v.otras.length - 1;
        for (const c of ['Año 1', 'Año 2']) {
          put(ws, r, 2, 'UTILIDAD QUE CUENTA · ' + c);
          put(ws, r, 10, f('SUMIF(H' + ofirst + ':H' + on + ',"' + c + '",J' + ofirst + ':J' + on + ')', v.otras.reduce((s, o) => s + (o.cuenta && o.cohorte === c ? o.utilidad : 0), 0)), FMT.money);
          totalRow(ws, r, 2, 10); r++;
        }
      }
      widths(ws, [48, 28, 14, 14, 14, 14, 26, 12, 18]);
    }

    // ── Otras Empresas ──
    title(wsOtras, 'Facturación en otras empresas (Transport / Logis / Transfer)',
      OI.delTrimestre ? 'Utilidad aproximada = facturado × porcentaje de la empresa (celdas azules de "Bonificación"); lo facturado en pesos se divide entre el tipo de cambio. Solo Año 1 y Año 2 cuentan para el bono.'
        : 'Informativo: NO se sumó al bono porque el archivo no está marcado como solo de ' + P.label + '.', 12);
    header(wsOtras, 4, 2, ['Vendedor', 'Cliente', 'Tipo cliente', 'Empresa', 'Fecha de alta', '1ra operación', 'Facturado', 'Moneda', 'Cohorte', '% utilidad', 'Utilidad aprox. USD']);
    R.otras.forEach((o, i) => {
      const r = 5 + i;
      put(wsOtras, r, 2, o.vendedor); put(wsOtras, r, 3, o.cliente); put(wsOtras, r, 4, o.tipo || ''); put(wsOtras, r, 5, o.empresa);
      put(wsOtras, r, 6, jsDate(o.fechaAlta), FMT.date); put(wsOtras, r, 7, jsDate(o.primeraOp), FMT.date);
      put(wsOtras, r, 8, o.facturado, FMT.money); put(wsOtras, r, 9, o.moneda || '—');
      put(wsOtras, r, 10, o.cohorte || '—'); put(wsOtras, r, 11, tasaOtra(o), FMT.pct); put(wsOtras, r, 12, utilOtra(o, r, 'H', 'I', 'K'), FMT.money);
    });
    if (!R.otras.length) put(wsOtras, 5, 2, 'No se cargó el archivo de otras empresas');
    widths(wsOtras, [28, 46, 12, 30, 13, 13, 15, 9, 16, 11, 18]);
    wsOtras.views = [{ state: 'frozen', ySplit: 4, showGridLines: false }];
    if (R.otras.length) wsOtras.autoFilter = { from: { row: 4, column: 2 }, to: { row: 4 + R.otras.length, column: 12 } };

    // ── Clientes sin alta ──
    title(wsSin, 'Clientes con operaciones que NO aparecen en el reporte de altas (' + P.year + ')',
      'Se les dejó el ejecutivo que traía cada operación. Revisar y, si corresponde, darlos de alta o asignarlos en la app (pestaña "Clientes sin alta").', 9);
    header(wsSin, 4, 2, ['Cliente (operación)', '# Ops ' + P.year, 'Facturación', 'Utilidad', '# Ops ' + P.label, 'Utilidad ' + P.label, 'Ejecutivo en operación (más frecuente)', 'Ops sin ejecutivo']);
    R.sinAlta.forEach((s, i) => {
      const r = 5 + i;
      put(wsSin, r, 2, s.cliente); put(wsSin, r, 3, s.ops, FMT.int); put(wsSin, r, 4, s.facturacion, FMT.money); put(wsSin, r, 5, s.utilidad, FMT.money);
      put(wsSin, r, 6, s.opsQ, FMT.int); put(wsSin, r, 7, s.utilidadQ, FMT.money); put(wsSin, r, 8, s.ejecutivoFrecuente); put(wsSin, r, 9, s.opsSinEjecutivo, FMT.int);
    });
    widths(wsSin, [50, 10, 15, 14, 10, 14, 30, 10]);
    wsSin.views = [{ state: 'frozen', ySplit: 4, showGridLines: false }];
    if (R.sinAlta.length) wsSin.autoFilter = { from: { row: 4, column: 2 }, to: { row: 4 + R.sinAlta.length, column: 9 } };

    // ── Revisión de datos ──
    title(wsRev, 'Revisión de datos — lo que el sistema corrigió o necesita confirmación',
      'Empates aproximados de nombres de cliente, fechas convertidas o corregidas, y nombres de vendedor unificados. Las decisiones se toman en la app y se recuerdan para el siguiente trimestre.', 8);
    let rr = 4;
    section(wsRev, rr, 'EMPATES APROXIMADOS DE CLIENTES (' + R.revision.aproximados.length + ')', 7); rr++;
    header(wsRev, rr, 2, ['Cliente (operación)', 'Cliente en altas', 'Vendedor', 'Motivo', '# Ops', 'Decisión']); rr++;
    for (const a of R.revision.aproximados) {
      put(wsRev, rr, 2, a.cliente); put(wsRev, rr, 3, a.alta); put(wsRev, rr, 4, a.vendedor); put(wsRev, rr, 5, a.motivo);
      put(wsRev, rr, 6, a.ops, FMT.int); decTag(put(wsRev, rr, 7, decTxt(a.decision)), a.decision); rr++;
    }
    rr += 2;
    const fechas = R.revision.fechas.slice().sort((a, b) => (a.tipo === 'texto' ? 1 : 0) - (b.tipo === 'texto' ? 1 : 0));
    section(wsRev, rr, 'FECHAS CONVERTIDAS O CORREGIDAS (' + fechas.length + ')', 8); rr++;
    header(wsRev, rr, 2, ['Origen', 'Cliente', 'Campo', 'Valor original', 'Fecha propuesta', 'Nota', 'Decisión']); rr++;
    for (const x of fechas) {
      put(wsRev, rr, 2, x.where); put(wsRev, rr, 3, x.cliente); put(wsRev, rr, 4, x.campo); put(wsRev, rr, 5, x.original);
      put(wsRev, rr, 6, x.interpretada); const n = put(wsRev, rr, 7, x.nota + (x.decision === 'rechazar' && x.siRechaza ? ' → Rechazada: ' + x.siRechaza : ''));
      if (x.tipo !== 'texto') n.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: C.amberSoft } };
      decTag(put(wsRev, rr, 8, decTxt(x.decision)), x.decision);
      rr++;
    }
    rr += 2;
    section(wsRev, rr, 'NOMBRES DE VENDEDOR UNIFICADOS (' + R.revision.personas.length + ')', 7); rr++;
    header(wsRev, rr, 2, ['Como venía en altas', 'Se reporta como', 'Decisión']); rr++;
    for (const p of R.revision.personas) {
      put(wsRev, rr, 2, p.original); put(wsRev, rr, 3, p.aceptado ? p.asignado : p.siRechaza.split('. Ojo')[0].replace(/^Se reporta como /, ''));
      decTag(put(wsRev, rr, 4, decTxt(p.decision)), p.decision); rr++;
    }
    if (R.avisos.length) {
      rr += 2; section(wsRev, rr, 'AVISOS', 7); rr++;
      for (const a of R.avisos) { wsRev.getCell(rr, 2).value = '• ' + a; wsRev.getCell(rr, 2).font = { size: 10 }; rr++; }
    }
    widths(wsRev, [40, 44, 28, 30, 16, 60, 13]);

    // ── Utilidad mensual ──
    const UM = R.utilidadMensual;
    title(wsUm, 'Utilidad por ejecutivo y mes — ' + P.year + ' (ejecutivo según altas)', 'Para consultar otros periodos.', 3 + UM.meses.length);
    header(wsUm, 4, 2, ['Ejecutivo'].concat(UM.meses, ['Total']));
    UM.filas.forEach((x, i) => {
      const r = 5 + i;
      put(wsUm, r, 2, x.ejecutivo);
      x.valores.forEach((val, j) => put(wsUm, r, 3 + j, val, FMT.money));
      put(wsUm, r, 3 + UM.meses.length, f('SUM(C' + r + ':' + colL(2 + UM.meses.length) + r + ')', x.total), FMT.money).font = { bold: true, size: 10 };
    });
    const UT = 5 + UM.filas.length;
    put(wsUm, UT, 2, 'TOTAL');
    for (let j = 0; j <= UM.meses.length; j++) {
      const L = colL(3 + j);
      put(wsUm, UT, 3 + j, f('SUM(' + L + '5:' + L + (UT - 1) + ')', UM.filas.reduce((s, x) => s + (j < UM.meses.length ? x.valores[j] : x.total), 0)), FMT.money);
    }
    totalRow(wsUm, UT, 2, 3 + UM.meses.length);
    wsUm.getColumn(2).width = 30;
    for (let j = 0; j <= UM.meses.length; j++) wsUm.getColumn(3 + j).width = 12.5;
    wsUm.views = [{ state: 'frozen', ySplit: 4, xSplit: 2, showGridLines: false }];

    // ── Datos reasignados ──
    title(wsDatos, 'Operaciones con ejecutivo reasignado (todo el reporte mensual cargado)',
      'Ejecutivo asignado = vendedor del reporte de altas; si el cliente no está en altas, el ejecutivo de la operación.', 11);
    header(wsDatos, 4, 2, ['Viaje', 'Fecha Factura', 'Cliente', 'Cliente Operación', 'Ejecutivo original', 'Ejecutivo asignado', 'Fuente', 'Ingreso', 'Utilidad', 'Cliente en altas']);
    const plain = { size: 9 };
    R.ops.forEach((o, i) => {
      const row = wsDatos.getRow(5 + i);
      row.values = [null, o.viaje, jsDate(o.fecha), o.cliente, o.clienteOp, o.ejecutivoOriginal || '', o.ejecutivo, o.fuente, o.ingreso, o.utilidad, o.match ? o.match.alta.cliente : ''];
      row.font = plain;
      row.getCell(3).numFmt = FMT.datetime; row.getCell(9).numFmt = FMT.money; row.getCell(10).numFmt = FMT.money;
    });
    widths(wsDatos, [14, 16, 36, 40, 28, 28, 22, 12, 12, 40]);
    wsDatos.views = [{ state: 'frozen', ySplit: 4, showGridLines: false }];
    if (R.ops.length) wsDatos.autoFilter = { from: { row: 4, column: 2 }, to: { row: 4 + R.ops.length, column: 11 } };

    if (logo) placeLogos(wb, logo);
    const buf = await wb.xlsx.writeBuffer();
    return new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  }

  root.IBExport = { exportWorkbook };
})(typeof self !== 'undefined' ? self : this);
