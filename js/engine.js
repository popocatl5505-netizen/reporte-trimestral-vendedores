/*
 * Motor de cálculo — Reporte Trimestral de Vendedores (Indiana Brokers)
 * Funciona en el navegador (window.IBEngine) y en Node (module.exports).
 * Recibe las hojas de los Excel como arreglos de filas (header:1, valores crudos,
 * fechas de Excel como número de serie) y devuelve todo lo necesario para
 * la pantalla de revisión y para generar el Excel final.
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.IBEngine = factory();
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  const DAY = 86400000;

  // ───────────────────────── utilidades de texto ─────────────────────────
  function stripAccents(s) {
    return s.normalize('NFD').replace(/[̀-ͯ]/g, '');
  }
  function clean(v) {
    if (v === null || v === undefined) return '';
    return stripAccents(String(v)).replace(/[   \t\r\n]/g, ' ')
      .toUpperCase().replace(/\s+/g, ' ').trim();
  }
  // Nombre para mostrar: mayúsculas, sin espacios dobles, conserva acentos.
  function display(v) {
    if (v === null || v === undefined) return '';
    return String(v).replace(/[   \t\r\n]/g, ' ').replace(/\s+/g, ' ').trim().toUpperCase();
  }
  function levenshtein(a, b) {
    if (a === b) return 0;
    const m = a.length, n = b.length;
    if (!m) return n;
    if (!n) return m;
    let prev = new Array(n + 1), cur = new Array(n + 1);
    for (let j = 0; j <= n; j++) prev[j] = j;
    for (let i = 1; i <= m; i++) {
      cur[0] = i;
      const ca = a.charCodeAt(i - 1);
      for (let j = 1; j <= n; j++) {
        const cost = ca === b.charCodeAt(j - 1) ? 0 : 1;
        cur[j] = Math.min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + cost);
      }
      const t = prev; prev = cur; cur = t;
    }
    return prev[n];
  }

  // ───────────────────────── fechas ─────────────────────────
  const MONTH3 = {
    ENE: 1, JAN: 1, FEB: 2, MAR: 3, ABR: 4, APR: 4, MAY: 5, JUN: 6, JUL: 7,
    AGO: 8, AUG: 8, SEP: 9, SET: 9, OCT: 10, NOV: 11, DIC: 12, DEC: 12
  };
  const MES_CORTO = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'];
  const MES_LARGO = ['Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio', 'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre'];

  function utc(y, m, d) { return new Date(Date.UTC(y, m - 1, d)); }
  function validYMD(y, m, d) {
    if (!(y >= 1990 && y <= 2100 && m >= 1 && m <= 12 && d >= 1)) return false;
    return d <= new Date(Date.UTC(y, m, 0)).getUTCDate();
  }
  function serialToDate(n, keepTime) {
    const ms = Math.round((n - 25569) * DAY);
    const d = new Date(ms);
    if (keepTime) return d;
    return utc(d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate());
  }
  function fmtDate(d) {
    if (!d) return '';
    return String(d.getUTCDate()).padStart(2, '0') + '-' + MES_CORTO[d.getUTCMonth()] + '-' + d.getUTCFullYear();
  }
  function addMonths(d, n) {
    return utc(d.getUTCFullYear(), d.getUTCMonth() + 1 + n, d.getUTCDate());
  }

  /**
   * Convierte cualquier valor de fecha a Date (UTC, sin hora).
   * Acepta: número de serie de Excel, Date, "2026-01-27", "11-Enero-23",
   * "27- Enero -2024", "7/Marzo/2024", "2/Mayo-2024", "14-01-2025", "10-2-26",
   * "5 de junio de 2025". Los formatos numéricos se leen día-mes-año.
   * Devuelve { date, kind } con kind = 'fecha' | 'texto' | 'vacio' | 'invalida'.
   */
  function parseDate(v, keepTime) {
    if (v === null || v === undefined || v === '') return { date: null, kind: 'vacio', raw: v };
    if (v instanceof Date) {
      if (isNaN(v)) return { date: null, kind: 'invalida', raw: v };
      return { date: keepTime ? v : utc(v.getUTCFullYear(), v.getUTCMonth() + 1, v.getUTCDate()), kind: 'fecha', raw: v };
    }
    if (typeof v === 'number') {
      if (v > 20000 && v < 80000) return { date: serialToDate(v, keepTime), kind: 'fecha', raw: v };
      return { date: null, kind: 'invalida', raw: v };
    }
    let s = clean(v);
    if (!s || s === '-' || s === 'N/A' || s === 'NA') return { date: null, kind: 'vacio', raw: v };
    // ISO: 2026-01-27 o 2026-01-27 09:51:27
    let m = s.match(/^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?/);
    if (m) {
      const y = +m[1], mo = +m[2], d = +m[3];
      if (!validYMD(y, mo, d)) return { date: null, kind: 'invalida', raw: v };
      let date = utc(y, mo, d);
      if (keepTime && m[4]) date = new Date(date.getTime() + ((+m[4]) * 3600 + (+m[5]) * 60 + (+(m[6] || 0))) * 1000);
      return { date, kind: 'texto', raw: v };
    }
    // "5 de junio de 2025" → "5 junio 2025"
    s = s.replace(/\bDEL?\b/g, ' ').replace(/\s+/g, ' ').trim();
    m = s.match(/^(\d{1,2})\s*[-\/.\s]\s*([A-Z]+|\d{1,2})\.?\s*[-\/.\s]\s*(\d{2,4})$/);
    if (m) {
      const d = +m[1];
      let mo;
      if (/^\d+$/.test(m[2])) mo = +m[2];
      else mo = MONTH3[m[2].slice(0, 3)];
      let y = +m[3];
      if (m[3].length === 2) y += 2000;
      if (mo && validYMD(y, mo, d)) return { date: utc(y, mo, d), kind: 'texto', raw: v };
    }
    // "Enero 27 2024"
    m = s.match(/^([A-Z]+)\.?\s*[-\/.\s]\s*(\d{1,2})\s*[-\/.,\s]\s*(\d{2,4})$/);
    if (m && MONTH3[m[1].slice(0, 3)]) {
      let y = +m[3]; if (m[3].length === 2) y += 2000;
      const mo = MONTH3[m[1].slice(0, 3)], d = +m[2];
      if (validYMD(y, mo, d)) return { date: utc(y, mo, d), kind: 'texto', raw: v };
    }
    return { date: null, kind: 'invalida', raw: v };
  }

  function rawToText(v) {
    if (v === null || v === undefined) return '';
    if (typeof v === 'number') {
      const d = parseDate(v).date;
      return d ? fmtDate(d) + ' (celda fecha)' : String(v);
    }
    return String(v).trim();
  }

  function parseMoney(v) {
    if (v === null || v === undefined || v === '') return 0;
    if (typeof v === 'number') return v;
    let s = String(v).replace(/[ \s$]/g, '');
    if (!s || s === '-' || s === '--') return 0;
    let neg = false;
    if (/^\(.*\)$/.test(s)) { neg = true; s = s.slice(1, -1); }
    s = s.replace(/,/g, '');
    const n = parseFloat(s);
    if (isNaN(n)) return 0;
    return neg ? -n : n;
  }

  // ───────────────────────── normalización de clientes ─────────────────────────
  const LEGAL_MID = [
    'S DE PR DE RL DE CV', 'SPR DE RL DE CV', 'S DE RL DE CV', 'SAPI DE CV', 'SAB DE CV',
    'SA DE CV', 'SC DE RL DE CV', 'SAS DE CV', 'S EN C DE CV', 'S DE RL MI'
  ];
  const LEGAL_TAIL = new Set(['S', 'SA', 'DE', 'RL', 'CV', 'C', 'R', 'L', 'V', 'SAPI', 'SAB', 'SC', 'SPR', 'PR',
    'MI', 'LLC', 'INC', 'CORP', 'CORPORATION', 'LTD', 'LIMITED', 'CO', 'COMPANY', 'INCORPORATED',
    'INCORPORTARED', 'LP', 'LLP', 'PLC', 'GMBH', 'SRL', 'SL', 'BV', 'AG', 'SAS', 'Y', 'EN', 'P']);
  const STOP = new Set(['DE', 'DEL', 'LA', 'LAS', 'LOS', 'EL', 'Y', 'THE', 'OF', 'AND', 'E']);
  const GENERIC = new Set(['MEXICO', 'MEXICANA', 'MEXICANO', 'MX', 'USA', 'US', 'AMERICA', 'AMERICAS', 'NORTH',
    'GROUP', 'GRUPO', 'LOGISTICS', 'LOGISTICA', 'LOGISTIC', 'TRANSPORTES', 'TRANSPORTE', 'TRANSPORT',
    'TRANSPORTATION', 'INTERNATIONAL', 'INTERNACIONAL', 'SERVICES', 'SERVICIOS', 'INDUSTRIES', 'INDUSTRIAL',
    'INDUSTRIAS', 'SYSTEMS', 'SISTEMAS', 'MANUFACTURING', 'MANUFACTURAS', 'COMERCIALIZADORA', 'SOLUTIONS',
    'TECHNOLOGIES', 'TECHNOLOGY', 'AUTOMOTIVE', 'CORPORATIVO', 'CORPORATIVA', 'GLOBAL', 'FREIGHT', 'CARGO',
    'TRUCKING', 'EXPRESS', 'COMPANY', 'PARTS', 'PRODUCTS', 'PRODUCTOS']);

  function joinSingles(toks) {
    const out = [];
    let run = '';
    for (const t of toks) {
      if (t.length === 1 && /[A-Z]/.test(t)) { run += t; continue; }
      if (run) { out.push(run); run = ''; }
      out.push(t);
    }
    if (run) out.push(run);
    return out;
  }
  function baseTokens(name) {
    let s = clean(name).replace(/&/g, ' ').replace(/[.,;:'"`´()\[\]\/\\\-_*#+]/g, ' ');
    let toks = joinSingles(s.split(' ').filter(Boolean));
    // corta en la primera forma jurídica mexicana completa (lo que sigue suele ser basura)
    const str = ' ' + toks.join(' ') + ' ';
    for (const lf of LEGAL_MID) {
      const i = str.indexOf(' ' + lf + ' ');
      if (i > 0) { toks = str.slice(0, i).trim().split(' ').filter(Boolean); break; }
    }
    while (toks.length > 1 && LEGAL_TAIL.has(toks[toks.length - 1])) toks.pop();
    return toks;
  }
  function clientKeys(name) {
    const toks = baseTokens(name);
    const key = toks.join(' ');
    const compact = toks.filter(t => !STOP.has(t)).join('');
    const out = { key, compact, sig: toks.filter(t => !STOP.has(t) && !GENERIC.has(t) && !LEGAL_TAIL.has(t)), alt: [] };
    const di = toks.indexOf('DBA');
    if (di > 0) {
      const before = toks.slice(0, di);
      while (before.length > 1 && LEGAL_TAIL.has(before[before.length - 1])) before.pop();
      const after = toks.slice(di + 1);
      if (before.length) out.alt.push(before.join(' '));
      if (after.length) out.alt.push(after.join(' '));
    }
    return out;
  }

  // ───────────────────────── nombres de personas ─────────────────────────
  const PERSON_ALIAS = { CATA: 'CATALINA', LETTY: 'LETICIA', LETY: 'LETICIA', PACO: 'FRANCISCO', MELISA: 'MELISSA' };
  const PERSON_DROP = new Set(['LIC', 'ING', 'SR', 'SRA', 'BAJA', 'DR', 'C']);
  function personTokens(n) {
    // se ignoran iniciales sueltas ("LUIS M VILLALOBOS") y títulos
    return clean(n).replace(/[.,()\-]/g, ' ').split(' ').filter(t => t.length > 1 && !PERSON_DROP.has(t)).map(t => PERSON_ALIAS[t] || t);
  }
  function tokEq(a, b) {
    if (a === b) return true;
    if (a.length >= 5 && b.length >= 5 && levenshtein(a, b) <= 1) return true;
    return false;
  }
  function tokensIn(small, big) {
    return small.every(t => big.some(b => tokEq(t, b)));
  }

  /** Construye el directorio de personas a partir de los ejecutivos del reporte mensual. */
  function PersonDirectory(canonNames) {
    this.canon = [];
    this.cache = new Map();
    for (const n of canonNames) this.add(n, true);
  }
  PersonDirectory.prototype.add = function (name, primary) {
    const c = clean(name);
    if (!c || this.canon.some(x => x.name === c)) return;
    this.canon.push({ name: c, toks: personTokens(c), primary: !!primary });
    this.cache.clear();
  };
  PersonDirectory.prototype.find = function (raw) {
    const toks = personTokens(raw);
    if (!toks.length) return null;
    const cands = [];
    for (const c of this.canon) {
      if (tokensIn(toks, c.toks) || (c.toks.length >= 2 && tokensIn(c.toks, toks))) {
        const overlap = toks.filter(t => c.toks.some(b => tokEq(t, b))).length;
        cands.push({ c, overlap });
      }
    }
    if (!cands.length) return null;
    cands.sort((a, b) => b.overlap - a.overlap);
    if (cands.length > 1 && cands[0].overlap === cands[1].overlap) {
      // empate: si uno coincide exactamente en número de palabras, ése gana
      const top = cands.filter(x => x.overlap === cands[0].overlap);
      const exact = top.filter(x => x.c.toks.length === toks.length);
      if (exact.length === 1) return exact[0].c.name;
      const prim = top.filter(x => x.c.primary);
      if (prim.length === 1) return prim[0].c.name;
      return null;
    }
    return cands[0].c.name;
  };
  PersonDirectory.prototype.map = function (raw) {
    const c = clean(raw);
    if (!c) return '';
    if (this.cache.has(c)) return this.cache.get(c);
    const found = this.find(c) || personTokens(c).join(' ');
    this.cache.set(c, found);
    return found;
  };

  // ───────────────────────── lectura de archivos ─────────────────────────
  function headerIndex(row) {
    const ix = {};
    (row || []).forEach((h, i) => { const k = clean(h); if (k && !(k in ix)) ix[k] = i; });
    return ix;
  }
  function findCol(ix, patterns) {
    for (const p of patterns) {
      for (const k of Object.keys(ix)) { if (p instanceof RegExp ? p.test(k) : k === p) return ix[k]; }
    }
    return -1;
  }

  /** Detecta qué archivo es por sus hojas y encabezados. */
  function detectType(sheets) {
    if (sheets.some(s => /ALTAS\s*20\d\d/i.test(s.name))) return 'altas';
    for (const s of sheets) {
      for (let r = 0; r < Math.min(10, s.rows.length); r++) {
        const ix = headerIndex(s.rows[r]);
        const keys = Object.keys(ix);
        if (keys.includes('NUMERO DE VIAJE') && keys.some(k => k.includes('UTILIDAD'))) return 'mensual';
        if (keys.some(k => /^CLIENTES?$/.test(k)) && keys.includes('VENDEDOR')) {
          if (keys.includes('FACTURADO')) return 'otras';
          return 'resumen';
        }
      }
    }
    return 'desconocido';
  }

  function parseMensual(sheets) {
    const sh = sheets.find(s => s.rows.length && headerIndex(s.rows[0])['NUMERO DE VIAJE'] !== undefined) || sheets[0];
    const ix = headerIndex(sh.rows[0]);
    const col = {
      viaje: findCol(ix, ['NUMERO DE VIAJE']),
      folio: findCol(ix, ['FOLIO FACTURA']),
      estado: findCol(ix, ['ESTADO FACTURA']),
      fecha: findCol(ix, ['FECHA FACTURA']),
      cliente: findCol(ix, ['CLIENTE']),
      clienteOp: findCol(ix, ['CLIENTE OPERACION']),
      ejecutivo: findCol(ix, ['EJECUTIVO DE CUENTA']),
      vendedor: findCol(ix, ['VENDEDOR']),
      moneda: findCol(ix, ['MONEDA']),
      ingreso: findCol(ix, ['IMPORTE INGRESO']),
      costo: findCol(ix, ['IMPORTE COSTO']),
      utilidad: findCol(ix, ['IMPORTE UTILIDAD'])
    };
    const missing = ['viaje', 'fecha', 'ingreso', 'utilidad'].filter(k => col[k] < 0);
    if (col.cliente < 0 && col.clienteOp < 0) missing.push('cliente');
    if (missing.length) throw new Error('Al reporte mensual le faltan columnas: ' + missing.join(', '));
    const ops = [];
    const bad = [];
    for (let r = 1; r < sh.rows.length; r++) {
      const row = sh.rows[r];
      if (!row) continue;
      const viaje = row[col.viaje];
      const fRaw = row[col.fecha];
      if ((viaje === null || viaje === undefined || viaje === '') && (fRaw === null || fRaw === undefined || fRaw === '')) continue;
      const f = parseDate(fRaw, true);
      const cliente = display(col.cliente >= 0 ? row[col.cliente] : '');
      let clienteOp = display(col.clienteOp >= 0 ? row[col.clienteOp] : '');
      if (!clienteOp) clienteOp = cliente;
      const op = {
        fila: r + 1,
        viaje: viaje == null ? '' : String(viaje),
        folio: col.folio >= 0 && row[col.folio] != null ? String(row[col.folio]) : '',
        estado: clean(col.estado >= 0 ? row[col.estado] : ''),
        fecha: f.date,
        cliente, clienteOp,
        ejecutivoRaw: display(col.ejecutivo >= 0 ? row[col.ejecutivo] : ''),
        vendedorRaw: display(col.vendedor >= 0 ? row[col.vendedor] : ''),
        moneda: col.moneda >= 0 ? clean(row[col.moneda]) : '',
        ingreso: parseMoney(row[col.ingreso]),
        costo: col.costo >= 0 ? parseMoney(row[col.costo]) : 0,
        utilidad: parseMoney(row[col.utilidad])
      };
      if (!op.fecha) bad.push(op);
      ops.push(op);
    }
    return { ops, sinFecha: bad };
  }

  function parseAltasSheets(sheets, fuente, fechaIssues, decF) {
    decF = decF || {};
    const out = [];
    for (const sh of sheets) {
      let h = -1, ix = null;
      for (let r = 0; r < Math.min(10, sh.rows.length); r++) {
        const t = headerIndex(sh.rows[r]);
        const keys = Object.keys(t);
        if (keys.some(k => /^CLIENTES?$/.test(k)) && keys.includes('VENDEDOR')) { h = r; ix = t; break; }
      }
      if (h < 0) continue;
      const ym = sh.name.match(/(20\d\d)/);
      const sheetYear = ym ? +ym[1] : null;
      const col = {
        cliente: findCol(ix, [/^CLIENTES?$/]),
        vendedor: findCol(ix, ['VENDEDOR']),
        alta: findCol(ix, [/FECHA DE ALTA/, /FECHA ALTA/]),
        primera: findCol(ix, [/1RA OPERACION/, /PRIMERA OPERACION/, /FECHA 1 OPERACION/, /1RA OP/]),
        empresa: findCol(ix, [/^EMPRESA/]),
        reingreso: findCol(ix, [/REINGRESO/]),
        tipo: findCol(ix, [/TIPO CLIENTE/]),
        facturado: findCol(ix, ['FACTURADO']),
        moneda: findCol(ix, ['MONEDA'])
      };
      const empresaCols = Object.keys(ix).filter(k => /^EMPRESA/.test(k) || /^COLUMNA1$/.test(k)).map(k => ix[k]);
      for (let r = h + 1; r < sh.rows.length; r++) {
        const row = sh.rows[r];
        if (!row) continue;
        const cliente = display(row[col.cliente]);
        if (!cliente || /^\d+$/.test(cliente)) continue;
        const where = (fuente === 'altas' ? 'Altas · ' + sh.name.trim() : fuente === 'resumen' ? 'Resumen altas vendedores' : 'Facturación otras empresas') + ' · fila ' + (r + 1);
        const a = parseDate(col.alta >= 0 ? row[col.alta] : null);
        const p = parseDate(col.primera >= 0 ? row[col.primera] : null);
        const e = {
          fuente, hoja: sh.name.trim(), fila: r + 1, where, sheetYear,
          cliente,
          keys: clientKeys(cliente),
          vendedorRaw: display(row[col.vendedor]),
          fechaAlta: a.date, primeraOp: p.date,
          empresa: empresaCols.map(c => display(row[c])).filter(Boolean).join(' / '),
          reingreso: col.reingreso >= 0 ? display(row[col.reingreso]) : '',
          tipo: col.tipo >= 0 ? display(row[col.tipo]) : '',
          facturado: col.facturado >= 0 ? parseMoney(row[col.facturado]) : 0,
          moneda: col.moneda >= 0 ? clean(row[col.moneda]) : ''
        };
        // Cada aviso de fecha lleva un id estable (cliente + campo + tipo + valor original) para recordar
        // la decisión aunque en el siguiente archivo el cliente esté en otra fila u hoja. `legado` es el
        // id anterior, que incluía la fila: la app lo convierte al nuevo. Aceptar = se usa la fecha propuesta; Rechazar = se usa la alternativa
        // descrita en siRechaza. note() devuelve true si el aviso está rechazado.
        const note = (tipo, campo, raw, date, nota, siRechaza) => {
          const original = rawToText(raw);
          const id = [e.keys.key || clean(cliente), campo, tipo === 'anio' ? tipo + sheetYear : tipo, original].join('|');
          const viejo = [where, campo, tipo, original].join('|');
          const legado = !decF[id] && decF[viejo] ? viejo : '';
          const guardada = decF[id] || decF[viejo] || '';
          const decision = siRechaza ? guardada : (guardada === 'aceptar' ? 'aceptar' : '');
          fechaIssues.push({ id, legado, tipo, where, cliente, campo, original, interpretada: date ? fmtDate(date) : '', nota, siRechaza: siRechaza || '', decision });
          return decision === 'rechazar';
        };
        if (a.kind === 'texto' && note('texto', 'Fecha de alta', a.raw, a.date, 'Venía como texto; se convirtió a fecha', 'La fecha de alta queda vacía')) e.fechaAlta = null;
        if (a.kind === 'invalida') note('invalida', 'Fecha de alta', a.raw, null, 'No se pudo leer la fecha', '');
        if (p.kind === 'texto' && note('texto', '1ra operación', p.raw, p.date, 'Venía como texto; se convirtió a fecha', 'La 1ra operación queda vacía (se usa la fecha de alta)')) e.primeraOp = null;
        if (p.kind === 'invalida') note('invalida', '1ra operación', p.raw, null, 'No se pudo leer la fecha', '');
        if (sheetYear && e.fechaAlta && e.fechaAlta.getUTCFullYear() !== sheetYear) {
          const fix = utc(sheetYear, e.fechaAlta.getUTCMonth() + 1, e.fechaAlta.getUTCDate());
          if (note('anio', 'Fecha de alta', col.alta >= 0 ? row[col.alta] : null, e.fechaAlta, 'El año no coincide con la hoja ' + sh.name.trim() + ' (se dejó tal cual; revisar)', 'Se usa ' + fmtDate(fix) + ' (año de la hoja)')) e.fechaAlta = fix;
        }
        // Excel a veces voltea día/mes al capturar "07-04-2025" (lo guarda como 4-jul).
        if (p.kind === 'fecha' && e.primeraOp && e.fechaAlta) {
          const d = e.primeraOp.getUTCDate(), m = e.primeraOp.getUTCMonth() + 1;
          if (d <= 12 && d !== m) {
            const sw = utc(e.primeraOp.getUTCFullYear(), d, m);
            const score = x => { const diff = (x - e.fechaAlta) / DAY; return diff >= -7 ? diff : 1000 - diff; };
            if (score(sw) < score(e.primeraOp) && Math.abs((sw - e.fechaAlta) / DAY) <= 120) {
              const orig = e.primeraOp;
              if (!note('volteada', '1ra operación', p.raw, sw, 'Día y mes parecían volteados (' + fmtDate(orig) + '); se usó ' + fmtDate(sw) + ' por cercanía con la fecha de alta', 'Se usa ' + fmtDate(orig) + ' como viene en el archivo')) e.primeraOp = sw;
            }
          }
        }
        if (e.primeraOp && e.fechaAlta && (e.fechaAlta - e.primeraOp) / DAY > 60) {
          if (note('anterior', '1ra operación', p.raw, e.primeraOp, 'La 1ra operación es más de 60 días anterior al alta (' + fmtDate(e.fechaAlta) + ')', 'Se ignora la 1ra operación y se usa la fecha de alta ' + fmtDate(e.fechaAlta))) e.primeraOp = null;
        }
        e.fechaRef = e.primeraOp || e.fechaAlta || null;
        out.push(e);
      }
    }
    return out;
  }

  // ───────────────────────── periodo y cohortes ─────────────────────────
  function periodOf(year, quarter) {
    const start = utc(year, (quarter - 1) * 3 + 1, 1);
    const endEx = utc(year, quarter * 3 + 1, 1);
    const last = new Date(endEx - DAY);
    return {
      year, quarter, start, endEx, last,
      label: 'Q' + quarter + ' ' + year,
      mesesLabel: MES_LARGO[(quarter - 1) * 3].slice(0, 3) + '–' + MES_LARGO[quarter * 3 - 1].slice(0, 3) + ' ' + year,
      rango: '1-' + MES_CORTO[(quarter - 1) * 3] + '-' + year + ' a ' + last.getUTCDate() + '-' + MES_CORTO[quarter * 3 - 1] + '-' + year,
      y1: addMonths(last, -12),
      y2: addMonths(last, -24)
    };
  }
  function cohortOf(ref, period) {
    if (!ref) return 'Cartera anterior';
    if (ref > period.y1) return 'Año 1';
    if (ref > period.y2) return 'Año 2';
    return 'Cartera anterior';
  }
  const COHORT_ORDER = { 'Año 1': 0, 'Año 2': 1, 'Cartera anterior': 2, 'Sin alta en reporte': 3 };

  // ───────────────────────── emparejamiento de clientes ─────────────────────────
  function buildAltaIndex(entries) {
    // Por cada clave se queda la alta más reciente; si empatan, gana el resumen de vendedores.
    const byKey = new Map();
    const t = e => (e.fechaAlta || e.primeraOp || utc(e.sheetYear || 1990, 1, 1)).getTime();
    for (const e of entries) {
      if (!e.keys.key) continue;
      const cur = byKey.get(e.keys.key);
      if (!cur || t(e) > t(cur) || (t(e) === t(cur) && e.fuente === 'resumen' && cur.fuente !== 'resumen')) {
        if (cur) e.anterior = cur;
        byKey.set(e.keys.key, e);
      } else if (cur && !cur.anterior) {
        cur.anterior = e;
      }
    }
    const list = [...byKey.values()];
    const byCompact = new Map();
    for (const e of list) {
      const arr = byCompact.get(e.keys.compact) || [];
      arr.push(e); byCompact.set(e.keys.compact, arr);
    }
    return { byKey, byCompact, list };
  }

  function bestOf(arr) {
    if (!arr || !arr.length) return null;
    const t = e => (e.fechaAlta || e.primeraOp || utc(1990, 1, 1)).getTime();
    return arr.slice().sort((a, b) => t(b) - t(a))[0];
  }

  function matchClient(name, idx) {
    const k = clientKeys(name);
    if (!k.key) return null;
    let e = idx.byKey.get(k.key);
    if (e) return { alta: e, metodo: k.key === clean(e.cliente) ? 'exacto' : 'normalizado', score: 1 };
    e = bestOf(idx.byCompact.get(k.compact));
    if (e) return { alta: e, metodo: 'normalizado', score: 1 };
    for (const alt of k.alt) {
      const ak = clientKeys(alt);
      e = idx.byKey.get(ak.key) || bestOf(idx.byCompact.get(ak.compact));
      if (e) return { alta: e, metodo: 'aproximado', score: 0.95, motivo: 'Coincide la parte antes/después de "DBA"' };
    }
    // aproximado: distancia de edición sobre la clave compacta
    let best = null;
    for (const cand of idx.list) {
      const a = k.compact, b = cand.keys.compact;
      if (!a || !b) continue;
      const maxLen = Math.max(a.length, b.length);
      if (Math.abs(a.length - b.length) > 3 || maxLen < 6) continue;
      const d = levenshtein(a, b);
      const sim = 1 - d / maxLen;
      if (d <= 3 && sim >= 0.85 && (!best || sim > best.score)) best = { alta: cand, metodo: 'aproximado', score: sim, motivo: 'Nombre muy parecido (' + Math.round(sim * 100) + '%)' };
    }
    if (best) return best;
    // aproximado: todas las palabras distintivas de uno están en el otro
    if (k.sig.length >= 2) {
      const hits = [];
      for (const cand of idx.list) {
        const s = cand.keys.sig;
        if (s.length < 2) continue;
        const small = k.sig.length <= s.length ? k.sig : s;
        const big = small === k.sig ? s : k.sig;
        if (small.every(t => big.some(b => tokEq(t, b)))) hits.push(cand);
      }
      const vendors = new Set(hits.map(h => clean(h.vendedorRaw)));
      if (hits.length && vendors.size === 1) return { alta: bestOf(hits), metodo: 'aproximado', score: 0.8, motivo: 'Comparten todas las palabras distintivas' };
    }
    return null;
  }

  // ───────────────────────── cálculo principal ─────────────────────────
  const DEFAULT_CONFIG = {
    year: 2026,
    quarter: 3,
    tasaAnio1: 0.10,
    tasaAnio2: 0.05,
    // % de lo facturado en las otras empresas que se toma como utilidad.
    tasaTransport: 0.15,
    tasaLogis: 0.06,
    tasaTransfer: 0.10,
    tiposCambio: {},        // 'AAAA-Qn' → pesos por dólar del primer mes del trimestre
    excluirCancelados: true,
    // La lista de vendedores no va en el código: se captura en la app o se importa
    // con «Importar configuración» (archivo .json que se comparte por fuera).
    vendedores: [],
    decisiones: {},         // «cliente→cliente en altas» → 'aceptar' | 'rechazar' para empates aproximados
    decisionesFecha: {},    // id de aviso de fecha → 'aceptar' | 'rechazar'
    decisionesPersona: {},  // nombre de vendedor (limpio) → 'aceptar' | 'rechazar' la unificación
    asignaciones: {}  // clave cliente → { vendedor, fecha (yyyy-mm-dd), confirmada? } para clientes sin alta
  };

  // ───────────────────────── otras empresas ─────────────────────────
  const OTRAS_TASA = { Transport: 'tasaTransport', Logis: 'tasaLogis', Transfer: 'tasaTransfer' };
  /** A qué empresa del grupo pertenece el renglón ('' = no se reconoce o no lleva porcentaje). */
  function empresaDe(nombre) {
    const n = clean(nombre);
    if (/\bTRANSFER\b/.test(n)) return 'Transfer';
    if (/\bTRANSPORT ONE\b/.test(n)) return '';      // Transport One ya viene dentro de Indiana Brokers
    if (/\bLOGIS\b/.test(n)) return 'Logis';
    if (/\bTRANSPORT\b/.test(n)) return 'Transport';
    return '';
  }
  function monedaDe(m) {
    const n = clean(m);
    if (/^(USD|DLS|DLLS|DOLARES|DOLAR|US)$/.test(n)) return 'USD';
    if (/^(MXP|MXN|MN|M N|PESOS|PESO)$/.test(n)) return 'MXP';
    return '';
  }
  /** Convierte lo facturado en utilidad aproximada (USD). Solo cuenta si el archivo es del trimestre que se calcula. */
  function valuarOtras(entries, cfg, period, trimestre, avisos) {
    const clave = period.year + '-Q' + period.quarter;
    const tc = +((cfg.tiposCambio || {})[clave]) || 0;
    const delTrimestre = trimestre === clave;
    const conMonto = entries.filter(e => e.facturado);
    const faltan = { tc: 0, empresa: 0, moneda: 0, fecha: 0 };
    for (const e of entries) {
      e.empresaGrupo = empresaDe(e.empresa);
      e.monedaTipo = monedaDe(e.moneda);
      e.cohorte = cohortOf(e.fechaRef, period);
      e.tasa = e.empresaGrupo ? +cfg[OTRAS_TASA[e.empresaGrupo]] || 0 : 0;
      e.cuenta = false; e.utilidad = 0;
      if (!delTrimestre || !e.facturado) continue;
      if (!e.fechaRef) { faltan.fecha++; continue; }
      if (!e.empresaGrupo) { faltan.empresa++; continue; }
      if (!e.monedaTipo) { faltan.moneda++; continue; }
      if (e.monedaTipo === 'MXP' && !tc) { faltan.tc++; continue; }
      e.cuenta = true;
      e.utilidad = e.facturado * e.tasa / (e.monedaTipo === 'MXP' ? tc : 1);
    }
    if (conMonto.length && !delTrimestre) {
      avisos.push('La facturación de otras empresas NO se está sumando al bono: ' + (trimestre ? 'el archivo está marcado como ' + trimestre.slice(5) + ' ' + trimestre.slice(0, 4) : 'falta indicar de qué trimestre es el archivo') +
        '. Se necesita el archivo solo de ' + period.label + ' (se marca en Calcular, en la casilla «Facturación otras empresas»).');
    }
    const mes = MES_LARGO[(period.quarter - 1) * 3].toLowerCase() + ' ' + period.year;
    if (faltan.tc) avisos.push(faltan.tc + ' cliente(s) de otras empresas facturados en pesos no se sumaron al bono: falta el tipo de cambio de ' + mes + ' (Configuración → Vendedores y bonos).');
    if (faltan.empresa) avisos.push(faltan.empresa + ' cliente(s) de otras empresas no se sumaron al bono porque la empresa no es Transport, Logis ni Transfer.');
    if (faltan.moneda) avisos.push(faltan.moneda + ' cliente(s) de otras empresas no se sumaron al bono porque no dice si la moneda es USD o MXP.');
    if (faltan.fecha) avisos.push(faltan.fecha + ' cliente(s) de otras empresas no se sumaron al bono porque no tienen fecha de alta ni de 1ra operación.');
    return { trimestre: trimestre || '', delTrimestre, tipoCambio: tc, mes };
  }

  function sum(arr, f) { let s = 0; for (const x of arr) s += f(x); return s; }
  function pct(a, b) { return b ? a / b : 0; }

  /**
   * input: { mensual: sheets[], altas: sheets[], resumen?: sheets[], otras?: sheets[], otrasTrimestre?: 'AAAA-Qn' }
   * cfg: ver DEFAULT_CONFIG
   */
  function build(input, cfg) {
    cfg = Object.assign({}, DEFAULT_CONFIG, cfg || {});
    const period = periodOf(+cfg.year, +cfg.quarter);
    const avisos = [];
    const fechaIssues = [];

    const { ops: allOps, sinFecha } = parseMensual(input.mensual);
    const cancelados = allOps.filter(o => o.estado === 'CANCELADO');
    const ops = cfg.excluirCancelados ? allOps.filter(o => o.estado !== 'CANCELADO') : allOps;
    if (cancelados.length) avisos.push((cfg.excluirCancelados ? 'Se excluyeron ' : 'Se incluyeron ') + cancelados.length + ' operación(es) con factura CANCELADA.');
    if (sinFecha.length) avisos.push(sinFecha.length + ' operación(es) sin Fecha Factura legible (no entran a ningún trimestre).');

    // Directorio de personas: ejecutivos del reporte mensual son los nombres "oficiales".
    const ejNames = [...new Set(ops.map(o => o.ejecutivoRaw).filter(Boolean))];
    const people = new PersonDirectory(ejNames);
    // nombres largos de la columna Vendedor se mapean a los ejecutivos
    const altasEntries = parseAltasSheets(input.altas || [], 'altas', fechaIssues, cfg.decisionesFecha)
      .concat(parseAltasSheets(input.resumen || [], 'resumen', fechaIssues, cfg.decisionesFecha));
    const otrasEntries = parseAltasSheets(input.otras || [], 'otras', []);
    // personas que solo aparecen en altas: se agregan (primero los nombres más largos)
    const extraPeople = [...new Set(altasEntries.concat(otrasEntries).map(e => e.vendedorRaw).filter(Boolean))]
      .sort((a, b) => personTokens(b).length - personTokens(a).length);
    // nombres completos de las hojas GRAFICAS (columna NOMBRE) para completar a quien no está como ejecutivo
    for (const sh of input.altas || []) {
      for (let r = 0; r < Math.min(6, sh.rows.length); r++) {
        const ix = headerIndex(sh.rows[r]);
        if (ix['NOMBRE'] === undefined || ix['PUESTO'] === undefined) continue;
        for (let k = r + 1; k < sh.rows.length; k++) {
          const n = sh.rows[k] && sh.rows[k][ix['NOMBRE']];
          if (n && typeof n === 'string' && personTokens(n).length >= 3 && !people.find(n)) people.add(personTokens(n).join(' '));
        }
        break;
      }
    }
    for (const p of extraPeople) if (!people.find(p) && personTokens(p).length >= 2) people.add(personTokens(p).join(' '));
    for (const v of cfg.vendedores) if (!people.find(v.nombre)) people.add(personTokens(v.nombre).join(' '));
    const mapP = n => people.map(n);

    // Unificación de nombres de vendedor en altas: si se rechaza, el nombre se queda como viene.
    const decP = cfg.decisionesPersona || {};
    const mapAlta = r => {
      if (!r) return '';
      return decP[clean(r)] === 'rechazar' ? (personTokens(r).join(' ') || clean(r)) : mapP(r);
    };
    for (const e of altasEntries) e.vendedor = mapAlta(e.vendedorRaw) || 'SIN VENDEDOR';
    for (const e of otrasEntries) e.vendedor = mapAlta(e.vendedorRaw) || 'SIN VENDEDOR';
    const otrasInfo = valuarOtras(otrasEntries, cfg, period, input.otrasTrimestre || '', avisos);
    const personasMap = [...new Set(altasEntries.concat(otrasEntries).map(e => e.vendedorRaw).filter(Boolean))]
      .map(r => ({ clave: clean(r), original: r, asignado: mapP(r), decision: decP[clean(r)] || '' }))
      .filter(x => x.asignado && x.clave !== x.asignado)
      .map(x => Object.assign(x, { aceptado: x.decision !== 'rechazar', siRechaza: 'Se reporta como ' + (personTokens(x.original).join(' ') || x.clave) + ' (persona aparte)' }))
      .sort((a, b) => a.asignado.localeCompare(b.asignado));

    const idx = buildAltaIndex(altasEntries);

    // Emparejar cada cliente distinto de la operación
    const clientMatch = new Map(); // nombre display → match
    const aproximados = [];
    const opsCountByClient = new Map();
    for (const o of ops) opsCountByClient.set(o.clienteOp, (opsCountByClient.get(o.clienteOp) || 0) + 1);
    for (const name of opsCountByClient.keys()) {
      const ck = clientKeys(name).key;
      const manual = cfg.asignaciones && cfg.asignaciones[ck];
      let m = matchClient(name, idx);
      if (m && m.metodo === 'aproximado') {
        // La decisión vale para esta pareja de nombres: si otro archivo propone un cliente distinto, se vuelve a preguntar.
        const decs = cfg.decisiones || {}, id = ck + '→' + m.alta.keys.key;
        const legado = !decs[id] && decs[ck] ? ck : '';
        const dec = decs[id] || decs[ck] || '';
        const rech = dec === 'rechazar';
        aproximados.push({ clave: id, legado, cliente: name, alta: m.alta.cliente, vendedor: m.alta.vendedor, where: m.alta.where, motivo: m.motivo, score: m.score, ops: opsCountByClient.get(name), aceptado: !rech, decision: dec });
        if (rech) m = null;
      }
      if (manual && manual.vendedor && !m) {
        const f = manual.fecha ? parseDate(manual.fecha).date : null;
        m = { alta: { cliente: name, vendedor: mapP(manual.vendedor), fechaRef: f, fechaAlta: f, primeraOp: null, fuente: 'manual', where: 'Asignación manual en la app', keys: clientKeys(name) }, metodo: 'manual', score: 1 };
      }
      clientMatch.set(name, m);
    }

    // Asignar ejecutivo a cada operación
    const FUENTE = { altas: 'Reporte de altas', resumen: 'Resumen altas vendedores', manual: 'Asignación manual' };
    for (const o of ops) {
      o.ejecutivoOriginal = o.ejecutivoRaw ? mapP(o.ejecutivoRaw) : '';
      const m = clientMatch.get(o.clienteOp);
      o.match = m;
      if (m) { o.ejecutivo = m.alta.vendedor; o.fuente = FUENTE[m.alta.fuente] || 'Reporte de altas'; }
      else if (o.ejecutivoOriginal) { o.ejecutivo = o.ejecutivoOriginal; o.fuente = 'Ejecutivo en operación'; }
      else { o.ejecutivo = 'SIN ASIGNAR'; o.fuente = 'Sin asignar'; }
    }

    const inQ = o => o.fecha && o.fecha >= period.start && o.fecha < period.endEx;
    const opsQ = ops.filter(inQ);
    const opsYear = ops.filter(o => o.fecha && o.fecha.getUTCFullYear() === period.year);

    // Clientes por ejecutivo (trimestre)
    const groups = new Map();
    for (const o of opsQ) {
      const k = o.ejecutivo + '¦' + o.clienteOp;
      let g = groups.get(k);
      if (!g) {
        const m = o.match;
        g = {
          ejecutivo: o.ejecutivo, cliente: o.clienteOp,
          clienteAlta: m ? m.alta.cliente : '— no está en altas —',
          metodo: m ? m.metodo : '',
          cohorte: m ? cohortOf(m.alta.fechaRef, period) : 'Sin alta en reporte',
          fechaRef: m ? m.alta.fechaRef : null,
          fuente: o.fuente, ops: 0, facturacion: 0, utilidad: 0
        };
        groups.set(k, g);
      }
      g.ops++; g.facturacion += o.ingreso; g.utilidad += o.utilidad;
    }
    const clientesPorEjecutivo = [...groups.values()].sort((a, b) =>
      a.ejecutivo.localeCompare(b.ejecutivo) || COHORT_ORDER[a.cohorte] - COHORT_ORDER[b.cohorte] || b.utilidad - a.utilidad);
    for (const g of clientesPorEjecutivo) g.pctUtilidad = pct(g.utilidad, g.facturacion);

    // Altas del periodo
    const opsByAlta = new Map();
    for (const o of ops) if (o.match && o.match.alta) opsByAlta.set(o.match.alta, (opsByAlta.get(o.match.alta) || 0) + 1);
    const altasPeriodo = idx.list.filter(e => e.fechaAlta && e.fechaAlta >= period.start && e.fechaAlta < period.endEx)
      .map(e => {
        const n = opsByAlta.get(e) || 0;
        return { cliente: e.cliente, vendedor: e.vendedor, fechaAlta: e.fechaAlta, primeraOp: e.primeraOp, empresa: e.empresa, reingreso: e.reingreso, ops: n, inicio: (e.primeraOp || n > 0) ? 'SI' : 'NO', where: e.where };
      })
      .sort((a, b) => a.vendedor.localeCompare(b.vendedor) || a.fechaAlta - b.fechaAlta);

    // Primer viaje de cada cliente en el reporte mensual: sirve para juzgar su fecha de alta.
    const primerViaje = new Map();
    for (const o of ops) {
      if (!o.fecha) continue;
      const k = clientKeys(o.clienteOp).key, d = primerViaje.get(k);
      if (!d || o.fecha < d) primerViaje.set(k, o.fecha);
    }
    // Asignaciones manuales: si la fecha deja al cliente fuera de Año 1 y Año 2 no cuenta para bono.
    // Cuando además su primer viaje es reciente, la fecha es dudosa y alguien debe confirmarla.
    const inicioDatos = ops.reduce((m, o) => (o.fecha && (!m || o.fecha < m) ? o.fecha : m), null);
    const medidos = new Set(cfg.vendedores.map(v => mapP(v.nombre)));
    const asigMap = new Map();
    for (const o of opsYear) {
      if (!o.match || o.match.metodo !== 'manual') continue;
      const k = clientKeys(o.clienteOp).key;
      let g = asigMap.get(k);
      if (!g) {
        const a = cfg.asignaciones[k], f = o.match.alta.fechaRef, pv = primerViaje.get(k) || null;
        const cohorte = cohortOf(f, period), cuenta = cohorte === 'Año 1' || cohorte === 'Año 2';
        const vendedor = o.match.alta.vendedor;
        g = { clave: k, cliente: a.cliente || o.clienteOp, vendedor, fecha: a.fecha || '', primerViaje: pv, cohorte, cuenta, medido: medidos.has(vendedor),
          porConfirmar: medidos.has(vendedor) && !cuenta && !a.confirmada && !!pv && (pv - inicioDatos) / DAY >= 58, ops: 0, utilidad: 0, opsQ: 0, utilidadQ: 0 };
        asigMap.set(k, g);
      }
      g.ops++; g.utilidad += o.utilidad;
      if (inQ(o)) { g.opsQ++; g.utilidadQ += o.utilidad; }
    }
    // Los que ya viajaban al empezar el reporte parecen de antes, pero el reporte no lo puede asegurar.
    for (const g of asigMap.values()) g.talVez = g.medido && !g.cuenta && !g.porConfirmar && !cfg.asignaciones[g.clave].confirmada;
    const asignados = [...asigMap.values()].sort((a, b) => b.utilidad - a.utilidad);

    // Clientes sin alta (todo el año)
    const sinMap = new Map();
    for (const o of opsYear) {
      if (o.match) continue;
      let g = sinMap.get(o.clienteOp);
      if (!g) { g = { cliente: o.clienteOp, clave: clientKeys(o.clienteOp).key, ops: 0, facturacion: 0, utilidad: 0, ejCount: new Map(), sinEj: 0, opsQ: 0, utilidadQ: 0 }; sinMap.set(o.clienteOp, g); }
      g.ops++; g.facturacion += o.ingreso; g.utilidad += o.utilidad;
      if (inQ(o)) { g.opsQ++; g.utilidadQ += o.utilidad; }
      if (o.ejecutivoOriginal) g.ejCount.set(o.ejecutivoOriginal, (g.ejCount.get(o.ejecutivoOriginal) || 0) + 1); else g.sinEj++;
    }
    const sinAlta = [...sinMap.values()].map(g => {
      let top = 'SIN ASIGNAR', n = -1;
      for (const [k, v] of g.ejCount) if (v > n) { top = k; n = v; }
      return { cliente: g.cliente, clave: g.clave, ops: g.ops, facturacion: g.facturacion, utilidad: g.utilidad, ejecutivoFrecuente: top, opsSinEjecutivo: g.sinEj, primerViaje: primerViaje.get(g.clave) || null, opsQ: g.opsQ, utilidadQ: g.utilidadQ };
    }).sort((a, b) => b.utilidad - a.utilidad);

    // Utilidad mensual por ejecutivo (año del trimestre)
    const maxMonth = opsYear.reduce((m, o) => Math.max(m, o.fecha.getUTCMonth() + 1), 0);
    const um = new Map();
    for (const o of opsYear) {
      let arr = um.get(o.ejecutivo);
      if (!arr) { arr = new Array(12).fill(0); um.set(o.ejecutivo, arr); }
      arr[o.fecha.getUTCMonth()] += o.utilidad;
    }
    const utilidadMensual = {
      meses: MES_CORTO.slice(0, Math.max(maxMonth, 1)).map(m => m[0].toUpperCase() + m.slice(1)),
      filas: [...um.entries()].map(([ej, arr]) => ({ ejecutivo: ej, valores: arr.slice(0, Math.max(maxMonth, 1)), total: arr.reduce((a, b) => a + b, 0) }))
        .sort((a, b) => b.total - a.total)
    };

    // Dashboard por ejecutivo
    const dash = new Map();
    const dget = ej => { let d = dash.get(ej); if (!d) { d = { ejecutivo: ej, altas: 0, iniciaron: 0, ops: 0, facturacion: 0, utilidad: 0 }; dash.set(ej, d); } return d; };
    for (const g of clientesPorEjecutivo) { const d = dget(g.ejecutivo); d.ops += g.ops; d.facturacion += g.facturacion; d.utilidad += g.utilidad; }
    for (const a of altasPeriodo) { const d = dget(a.vendedor); d.altas++; if (a.inicio === 'SI') d.iniciaron++; }
    const porEjecutivo = [...dash.values()].map(d => Object.assign(d, { conversion: pct(d.iniciaron, d.altas), pctUtilidad: pct(d.utilidad, d.facturacion), ticket: pct(d.facturacion, d.ops) }))
      .sort((a, b) => b.utilidad - a.utilidad || a.ejecutivo.localeCompare(b.ejecutivo));

    // Bonos y hojas por vendedor
    const vendedores = cfg.vendedores.map(v => {
      const canon = mapP(v.nombre);
      const mine = clientesPorEjecutivo.filter(g => g.ejecutivo === canon);
      const a1 = mine.filter(g => g.cohorte === 'Año 1');
      const a2 = mine.filter(g => g.cohorte === 'Año 2');
      const cartera = mine.filter(g => g.cohorte === 'Cartera anterior' || g.cohorte === 'Sin alta en reporte');
      const otras = otrasEntries.filter(e => e.vendedor === canon);
      // Utilidad que cuenta = Indiana Brokers + utilidad aproximada de Transport / Logis / Transfer.
      const deOtras = c => sum(otras, e => (e.cuenta && e.cohorte === c ? e.utilidad : 0));
      const b1 = sum(a1, g => g.utilidad), b2 = sum(a2, g => g.utilidad);
      const o1 = deOtras('Año 1'), o2 = deOtras('Año 2');
      const u1 = b1 + o1, u2 = b2 + o2;
      const meta = +v.meta || 0;
      const t1 = +cfg.tasaAnio1, t2 = +cfg.tasaAnio2;
      const cumple = u1 >= meta;
      const bono1 = v.modoAnio1 === 'flat' ? Math.max(u1 * t1, 0) : Math.max((u1 - meta) * t1, 0);
      const bono2 = Math.max(cumple ? u2 * t2 : (u2 - meta) * t2, 0);
      const altasQ = altasPeriodo.filter(a => a.vendedor === canon);
      return {
        nombre: v.nombre, canon, nivel: v.nivel, meta, modoAnio1: v.modoAnio1 || 'excedente',
        utilidadBrokers1: b1, utilidadBrokers2: b2, utilidadOtras1: o1, utilidadOtras2: o2,
        utilidadAnio1: u1, utilidadAnio2: u2, excedente: u1 - meta, cumple: cumple ? 'SI' : 'NO',
        bonoAnio1: bono1, bonoAnio2: bono2, bonoTotal: bono1 + bono2,
        anio1: a1, anio2: a2, cartera, otras, altasQ,
        opsTotal: sum(mine, g => g.ops), facturacionTotal: sum(mine, g => g.facturacion), utilidadTotal: sum(mine, g => g.utilidad),
        sinDatos: !mine.length && !otras.length
      };
    });
    for (const p of personasMap) {
      const v = vendedores.find(x => x.canon === p.asignado);
      if (v) p.siRechaza += '. Ojo: sus clientes de altas dejan de contar para el bono de ' + v.nombre;
    }
    for (const v of vendedores) if (v.sinDatos) avisos.push(v.nombre + ': no tiene operaciones en ' + period.label + ' ni facturación en otras empresas.');

    const totalAltas = altasPeriodo.length;
    const iniciaron = altasPeriodo.filter(a => a.inicio === 'SI').length;
    const kpis = {
      altas: totalAltas, iniciaron, conversion: pct(iniciaron, totalAltas),
      ops: opsQ.length, facturacion: sum(opsQ, o => o.ingreso), utilidad: sum(opsQ, o => o.utilidad),
      bonos: sum(vendedores, v => v.bonoTotal)
    };
    const dudosos = asignados.filter(a => a.porConfirmar).length;
    const avisoFechas = dudosos ? dudosos + ' cliente(s) asignados a mano no cuentan para el bono por su fecha de alta, pero empezaron a viajar hace poco. Confirma su fecha en Revisión → Fechas de alta.' : '';
    if (avisoFechas) avisos.push(avisoFechas);   // va al Excel; en pantalla ya lo dice el botón de Revisión
    if (!opsQ.length) avisos.push('No hay operaciones en ' + period.label + '. Revisa que el reporte mensual cubra ese periodo.');
    const minF = ops.reduce((m, o) => (o.fecha && (!m || o.fecha < m) ? o.fecha : m), null);
    const maxF = ops.reduce((m, o) => (o.fecha && (!m || o.fecha > m) ? o.fecha : m), null);
    if (maxF && maxF < new Date(period.endEx - DAY)) avisos.push('El reporte mensual llega hasta ' + fmtDate(maxF) + '; ' + period.label + ' está incompleto.');

    const otrasTotales = {};
    for (const e of otrasEntries) { const k = e.moneda || 'SIN MONEDA'; otrasTotales[k] = (otrasTotales[k] || 0) + e.facturado; }

    return {
      config: cfg, period, kpis, avisos, avisoFechas,
      rangoDatos: { desde: minF, hasta: maxF, operaciones: ops.length },
      porEjecutivo, vendedores, clientesPorEjecutivo, altasPeriodo, sinAlta, asignados, utilidadMensual,
      otras: otrasEntries, otrasTotales, otrasInfo,
      ops, opsQ,
      revision: {
        aproximados: aproximados.sort((a, b) => a.score - b.score || b.ops - a.ops),
        fechas: fechaIssues,
        personas: personasMap
      },
      personas: people.canon.map(c => c.name).sort()
    };
  }

  // ───────────────────────── historial: resultado ↔ texto ─────────────────────────
  // Se guarda el resultado completo (para volver a generar el mismo Excel) sin las
  // referencias internas; las operaciones van como arreglos para ocupar menos.
  const OP_FIELDS = ['viaje', 'fecha', 'cliente', 'clienteOp', 'ejecutivoOriginal', 'ejecutivo', 'fuente', 'ingreso', 'utilidad'];
  const DROP_ANY = new Set(['anterior', 'keys', 'ejCount', 'match']);
  function serializeResult(R) {
    const ops = R.ops.map(o => OP_FIELDS.map(f => (o[f] === undefined ? null : o[f])).concat([o.match && o.match.alta ? o.match.alta.cliente : '']));
    const body = JSON.stringify(R, function (k, v) {
      if (this === R && (k === 'ops' || k === 'opsQ')) return undefined;
      return DROP_ANY.has(k) ? undefined : v;
    });
    return '{"formato":1,"r":' + body + ',"ops":' + JSON.stringify(ops) + '}';
  }
  const ISO_RE = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(\.\d{3})?Z$/;
  function reviveResult(text) {
    const o = JSON.parse(text, (k, v) => (typeof v === 'string' && ISO_RE.test(v) ? new Date(v) : v));
    const R = o.r;
    R.ops = o.ops.map(a => {
      const op = {};
      OP_FIELDS.forEach((f, i) => { op[f] = a[i]; });
      const ca = a[OP_FIELDS.length];
      op.match = ca ? { alta: { cliente: ca } } : null;
      return op;
    });
    R.opsQ = R.ops.filter(op => op.fecha && op.fecha >= R.period.start && op.fecha < R.period.endEx);
    return R;
  }

  return {
    serializeResult, reviveResult,
    build, parseDate, parseMoney, clientKeys, matchClient, detectType, periodOf, cohortOf,
    fmtDate, clean, display, DEFAULT_CONFIG, MES_LARGO, MES_CORTO
  };
});
