/*
 * Recorrido guiado: resalta cada parte de la página real y explica qué hacer.
 * En los pasos que requieren una acción (cargar archivos, calcular, entrar a Revisión)
 * espera a que la persona la haga y avanza solo.
 */
(function () {
  'use strict';
  const $ = s => document.querySelector(s);
  const KEY = 'ibGuiaVista';
  const app = () => window.IBApp;
  const st = () => app().state;
  const shown = el => !!(el && el.getClientRects().length && !el.closest('[hidden]'));
  const hasResult = () => !!st().result;
  const esc = s => String(s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);

  const STEPS = [
    {
      center: true,
      title: () => '¡Hola' + (app().firstName() ? ', ' + esc(app().firstName()) : '') + '! Te acompaño',
      text: 'Vamos a sacar juntos el reporte trimestral de vendedores y bonos. Te voy señalando cada parte de la página: ' +
        'cuando un paso necesite que hagas algo, lo haces y yo avanzo solo.<br><br>Puedes salir cuando quieras y repetirla desde el engrane de arriba a la derecha.',
      extra: '<button class="link" data-tour="leer">Prefiero leer la guía completa</button>',
      next: 'Empezar'
    },
    {
      sec: 'calcular', el: '#drop',
      title: 'Carga los Excel',
      text: 'Arrastra aquí los archivos del periodo (todos juntos) o haz clic para elegirlos. Los obligatorios son el ' +
        '<b>Reporte mensual IBL</b> y las <b>Altas de clientes Indiana Brokers</b>; el resumen de altas y la facturación de otras empresas son opcionales. Lo que cargues queda guardado para todo el equipo; si alguien ya los subió, aparecen solos.',
      wait: () => st().files.mensual && st().files.altas,
      waiting: () => 'Esperando: ' + [['mensual', 'Reporte mensual IBL'], ['altas', 'Altas de clientes']].filter(([k]) => !st().files[k]).map(x => x[1]).join(' y '),
      doneMsg: 'Archivos listos.'
    },
    {
      sec: 'calcular', el: '#slots',
      title: 'Revisa que estén bien',
      text: 'Cada archivo que el sistema reconoció aparece aquí con su nombre. Si alguno quedó en el lugar equivocado o te equivocaste de archivo, usa <b>Cambiar archivo</b>.',
      skip: () => !(st().files.mensual || st().files.altas)
    },
    {
      sec: 'calcular', el: '#paso2',
      title: 'Elige el periodo',
      text: 'Selecciona el <b>año</b> y el <b>trimestre</b> que vas a reportar. Abajo ves qué vendedores se miden y con qué tasas; eso lo define un administrador en el engrane → Configuración.'
    },
    {
      sec: 'calcular', el: '#calc',
      title: 'Calcula el reporte',
      text: () => st().files.mensual && st().files.altas
        ? 'Presiona <b>Calcular reporte</b>. Tarda unos segundos.'
        : 'Cuando tengas los dos archivos obligatorios cargados, este botón se activa. Si hoy no los tienes, presiona <b>Saltar este paso</b> y te enseño el resto rápido.',
      wait: hasResult,
      waiting: () => 'Esperando a que presiones Calcular reporte…',
      doneMsg: 'Reporte calculado.'
    },
    {
      sec: 'resultados', el: '#kpis', need: hasResult,
      title: 'Los totales del trimestre',
      text: 'Altas del trimestre, operaciones, facturación, utilidad y el total de bonos a pagar. Arriba de estos cuadros pueden salir avisos en amarillo: léelos.'
    },
    {
      sec: 'resultados', el: '#vendCards', need: hasResult,
      title: 'Cada vendedor',
      text: 'Una tarjeta por vendedor: su utilidad de clientes Año 1 contra su meta (la barra), si cumple o no, y su bono de Año 1 y Año 2.'
    },
    {
      sec: 'resultados', el: '#nav [data-go="revision"]', need: hasResult,
      title: 'Ahora revisa',
      text: 'El número en amarillo son cosas que el sistema corrigió y alguien debe confirmar. <b>Haz clic en Revisión.</b>',
      wait: () => st().sec === 'revision',
      waiting: () => 'Esperando a que entres a Revisión…',
      doneMsg: '¡Eso!'
    },
    {
      sec: 'revision', el: '#tabs', need: hasResult,
      title: 'Qué hay que confirmar',
      text: '<b>Empates por confirmar</b>: nombres de cliente parecidos. <b>Fechas de alta</b>: clientes que parecen nuevos y no están contando para el bono. <b>Clientes sin alta</b>: aquí puedes asignarles vendedor. ' +
        '<b>Fechas corregidas</b> y <b>Nombres unificados</b>: arreglos que hizo el sistema. <b>Todos los ejecutivos</b> es solo consulta.'
    },
    {
      sec: 'revision', el: () => $('#tabBody .dec-pend .dec') || $('#tabBody'), need: hasResult,
      title: 'Aceptar o rechazar',
      text: 'Si la corrección está bien, <b>Aceptar</b>; si no, <b>Rechazar</b>. Cada decisión recalcula el reporte al momento y queda guardada para todo el equipo: al subir otro archivo solo te pregunta lo nuevo. ' +
        'Si estás de acuerdo con todo, usa <b>Aceptar los N pendientes</b>. Lo pendiente cuenta como aceptado.'
    },
    {
      el: '#download', need: hasResult,
      title: 'Descarga el Excel',
      text: 'Aquí bajas el reporte completo: Dashboard, Bonificación, una hoja por vendedor, la revisión y el detalle. Las celdas azules (metas y tasas) se pueden cambiar en el Excel.'
    },
    {
      el: '#saveHist', need: () => hasResult() && shown($('#saveHist')),
      title: 'Guárdalo en el historial',
      text: 'Cuando termines de revisar, presiona <b>Guardar en historial</b>. Así cualquiera del equipo lo vuelve a abrir en el engrane → Configuración → Historial sin cargar archivos.'
    },
    {
      el: '#gearBtn',
      title: 'Siempre a la mano',
      text: () => (hasResult() ? '' : 'Cuando tengas los archivos, repite el recorrido y te enseño los resultados y la revisión. ') +
        'En este engrane están <b>Configuración</b>, esta <b>Guía paso a paso</b> para repetirla cuando quieras y <b>Salir</b>.',
      next: 'Terminar'
    }
  ];

  let i = 0, on = false, raf = 0, spot, pop, lastEl = null, doneAt = 0;
  const val = v => typeof v === 'function' ? v() : v;
  const target = s => s.center ? null : (typeof s.el === 'function' ? s.el() : $(s.el));
  const usable = s => !(s.need && !s.need()) && !(s.skip && s.skip());

  function build() {
    spot = document.createElement('div'); spot.className = 'tour-spot';
    pop = document.createElement('div'); pop.className = 'tour-pop'; pop.setAttribute('role', 'dialog');
    document.body.append(spot, pop);
    pop.addEventListener('click', e => {
      const b = e.target.closest('[data-tour]'); if (!b) return;
      const a = b.dataset.tour;
      if (a === 'next') move(1);
      else if (a === 'back') move(-1);
      else if (a === 'end') end();
      else if (a === 'leer') { end(); app().go('guia'); }
    });
  }

  function start() {
    if (!window.IBApp) return;
    try { localStorage.setItem(KEY, '1'); } catch (e) { /* ignorar */ }
    if (!spot) build();
    on = true; i = 0; document.body.classList.add('touring');
    spot.hidden = pop.hidden = false;
    show();
    cancelAnimationFrame(raf); raf = requestAnimationFrame(loop);
  }
  function end() {
    on = false; cancelAnimationFrame(raf);
    if (spot) spot.hidden = pop.hidden = true;
    document.body.classList.remove('touring');
  }
  function move(d) {
    let j = i + d;
    while (j >= 0 && j < STEPS.length && !usable(STEPS[j])) j += d;
    if (j >= STEPS.length) return end();
    if (j < 0) return;
    i = j; show();
  }

  function show() {
    const s = STEPS[i];
    if (s.sec && st().sec !== s.sec) app().go(s.sec);
    doneAt = 0;
    // Numeración estable: cuenta todos los pasos salvo los que no aplican nunca en esta sesión.
    const L = STEPS.filter(x => !(x.skip && x.skip()) || x === s), n = L.indexOf(s) + 1;
    const waiting = s.wait && !s.wait();
    pop.innerHTML =
      (s.center ? '' : '<div class="tour-step">Paso ' + (n - 1) + ' de ' + (L.length - 1) + '</div>') +
      '<h3>' + val(s.title) + '</h3><p>' + val(s.text) + '</p>' +
      '<div class="tour-status" hidden></div>' + (s.extra || '') +
      '<div class="tour-btns">' +
      '<button class="link" data-tour="end">Salir de la guía</button><span class="sp"></span>' +
      (n > 1 ? '<button class="ghost mini" data-tour="back">Atrás</button>' : '') +
      '<button class="' + (waiting ? 'ghost' : 'primary') + ' mini" data-tour="next">' + (waiting ? 'Saltar este paso' : (s.next || 'Siguiente')) + '</button>' +
      '</div>';
    spot.classList.toggle('wait', !!waiting);
    lastEl = null;
    const el = target(s);
    if (el) el.scrollIntoView({ block: 'center', behavior: 'smooth' });
    status();
    place();
    const nb = pop.querySelector('[data-tour="next"]'); if (nb) nb.focus({ preventScroll: true });
  }

  function status() {
    const s = STEPS[i], box = pop.querySelector('.tour-status');
    if (!s.wait || !box) return;
    if (s.wait()) {
      box.className = 'tour-status ok'; box.textContent = '✓ ' + (s.doneMsg || 'Listo');
      spot.classList.remove('wait');
      if (!doneAt) doneAt = Date.now();
    } else {
      box.className = 'tour-status'; box.textContent = val(s.waiting) || 'Esperando…';
    }
    box.hidden = false;
  }

  function place() {
    const s = STEPS[i], el = target(s);
    const W = window.innerWidth, H = window.innerHeight, pw = pop.offsetWidth, ph = pop.offsetHeight, m = 12;
    if (!el || !shown(el)) {
      Object.assign(spot.style, { left: W / 2 + 'px', top: H / 2 + 'px', width: '0px', height: '0px' });
      Object.assign(pop.style, { left: Math.max(m, (W - pw) / 2) + 'px', top: Math.max(m, (H - ph) / 2) + 'px' });
      pop.dataset.side = 'none';
      return;
    }
    const r = el.getBoundingClientRect(), pad = 6;
    Object.assign(spot.style, { left: r.left - pad + 'px', top: r.top - pad + 'px', width: r.width + pad * 2 + 'px', height: r.height + pad * 2 + 'px' });
    let top, side;
    if (H - r.bottom - pad >= ph + 18) { top = r.bottom + pad + 12; side = 'top'; }
    else if (r.top - pad >= ph + 18) { top = r.top - pad - 12 - ph; side = 'bottom'; }
    else { top = H - ph - m; side = 'none'; }
    let left = Math.min(Math.max(m, r.left + r.width / 2 - pw / 2), W - pw - m);
    Object.assign(pop.style, { left: left + 'px', top: Math.max(m, top) + 'px' });
    pop.dataset.side = side;
    pop.style.setProperty('--arrow', Math.min(Math.max(18, r.left + r.width / 2 - left), pw - 18) + 'px');
  }

  function loop() {
    if (!on) return;
    const s = STEPS[i];
    if (!usable(s)) move(1);
    else {
      if (s.wait) {
        status();
        if (doneAt && Date.now() - doneAt > 900) move(1);
      }
      place();
    }
    raf = requestAnimationFrame(loop);
  }

  document.addEventListener('keydown', e => { if (on && e.key === 'Escape') end(); });

  window.IBTour = {
    start, end,
    // La primera vez que se usa el sistema en este navegador, el recorrido arranca solo.
    first() { let v = true; try { v = !!localStorage.getItem(KEY); } catch (e) { /* ignorar */ } if (!v) setTimeout(start, 400); },
    active: () => on
  };
})();
