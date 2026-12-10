/* Dashboard Valtin (artefacto): gráficos en vivo ordenados en pestañas por
 * tema (reorganizables), armado de la presentación lámina por lámina con
 * vista previa en el formato Valtin, y descarga del .pptx (pptx.js). Los
 * datos vienen precalculados (dashboard/export_artifact.py). */
{
  "use strict";

  const state = {
    bundle: null,
    params: {},        // chart_id -> parámetros elegidos en la tarjeta
    charts: {},        // chart_id -> Chart.js de la tarjeta
    slideCharts: [],   // Chart.js de las miniaturas de láminas
    viewerCharts: [],  // Chart.js del visor
    deck: loadDeck(),
    presets: [],
    base: null,        // presentación base {deck, guardado}: compartida (db config/base) y en este navegador
    baseInf: null,     // informe base {informe, guardado}: compartido (db config/base_inf) y en este navegador
    temas: loadTemas(),   // {asignacion: {chart_id: tema}, extras: [temas creados]}
    tab: loadPref("valtin.tab"),
    db: null,
    informe: loadInforme(),
    vista: "graficos",                       // graficos | pres | inf
    doc: loadPref("valtin.doc") || "pres",   // documento en el panel derecho: pres | inf
    infCharts: [],                           // Chart.js de la vista previa del informe
    editando: null,                          // lámina con el editor de textos abierto
    foco: null,                              // ficha que recupera el foco tras moverla con el teclado
  };

  const nf = (dec) => new Intl.NumberFormat("es-CL", { minimumFractionDigits: dec, maximumFractionDigits: dec });
  const MESES = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"];
  const PALETA = ["002060", "0070C0", "FF0000", "FFC000", "00B050", "7030A0", "00B0F0", "92D050"];
  const MAX_POR_LAMINA = 6;
  // nombres de temas de versiones anteriores -> pestañas actuales
  const MIGRA_TEMAS = { "Finanzas públicas": "Fiscal", "Mercado laboral": "Empleo", "Energía y commodities": "Internacionales",
    "Inversión (CBC)": "Inversión", "Actividad y proyecciones": "Actividad" };
  const $ = (id) => document.getElementById(id);

  /* ---------------------------------------------------------------- utilidades */
  function el(tag, attrs = {}, children = []) {
    const n = document.createElement(tag);
    for (const [k, v] of Object.entries(attrs)) {
      if (v === undefined || v === null || v === false) continue;
      if (k === "class") n.className = v;
      else if (k === "text") n.textContent = v;
      else if (k.startsWith("on")) n.addEventListener(k.slice(2), v);
      else n.setAttribute(k, v === true ? "" : v);
    }
    for (const c of [].concat(children)) if (c !== null && c !== undefined) n.append(c);
    return n;
  }

  function toast(msg, isErr = false) {
    const t = $("toast");
    t.textContent = msg;
    t.className = "toast show" + (isErr ? " err" : "");
    clearTimeout(toast._t);
    toast._t = setTimeout(() => (t.className = "toast"), isErr ? 7000 : 3000);
  }

  /** Pide confirmación dentro de la página (los diálogos del navegador no funcionan aquí). */
  function askConfirm(msg, onYes) {
    const box = $("confirm");
    box.replaceChildren(
      el("span", { class: "grow", text: msg }),
      el("button", { class: "btn primary small", type: "button", text: "Sí", onclick: () => { box.hidden = true; onYes(); } }),
      el("button", { class: "btn ghost small", type: "button", text: "No", onclick: () => { box.hidden = true; } }),
    );
    box.hidden = false;
  }

  function loadPref(k) { try { return localStorage.getItem(k); } catch (_) { return null; } }
  function savePref(k, v) { try { localStorage.setItem(k, v); } catch (_) { /* ignorar */ } }
  const fmtDate = (iso) => (iso ? iso.slice(0, 10).split("-").reverse().join("/") : "—");
  /** Color resuelto de una variable CSS, para Chart.js. */
  function cssVar(name) {
    const probe = document.createElement("span");
    probe.style.color = `var(${name})`;
    document.body.append(probe);
    const c = getComputedStyle(probe).color;
    probe.remove();
    return c;
  }
  const clone = (x) => JSON.parse(JSON.stringify(x));
  const slug = (s) => s.normalize("NFD").replace(/\p{M}/gu, "").toLowerCase().replace(/[^a-z0-9]+/g, "-").replace(/^-|-$/g, "").slice(0, 60) || "x";
  const decimals = (fmt) => { const m = /\.(0+)/.exec(fmt || ""); return m ? m[1].length : 0; };
  const debounce = (fn, ms) => { let t; return (...a) => { clearTimeout(t); t = setTimeout(() => fn(...a), ms); }; };

  /* ---------------------------------------------------------------- datos */
  const catalog = () => state.bundle.catalog;
  const def = (id) => catalog().find((c) => c.id === id);
  const STYLE = () => state.bundle.templates.style;

  function fullParams(id, params) {
    const out = {};
    for (const p of def(id).params) {
      let v = params && params[p.name] !== undefined ? params[p.name] : p.default;
      // un valor que ya no se ofrece (opción retirada) vuelve al de por defecto
      if (Array.isArray(p.options) && p.options.length && !p.options.some((o) => String(o[0]) === String(v))) v = p.default;
      out[p.name] = v === null || v === undefined ? "" : String(v);
    }
    return out;
  }
  const paramKey = (params) => Object.keys(params).sort().map((k) => `${k}=${params[k]}`).join("|");

  function specFor(id, params) {
    const byKey = state.bundle.specs[id] || {};
    const spec = byKey[paramKey(fullParams(id, params))];
    if (!spec) {
      const err = state.bundle.errores && state.bundle.errores[id];
      throw new Error(err ? `Sin datos: ${err}` : `No hay datos para "${def(id).nombre}" con esos parámetros.`);
    }
    return spec;
  }

  /* ---------------------------------------------------------------- temas (pestañas) */
  function normTemas(t) {
    const asignacion = {};
    for (const [k, v] of Object.entries((t && t.asignacion) || {})) asignacion[k] = MIGRA_TEMAS[v] || v;
    const extras = [...new Set(((t && t.extras) || []).map((x) => MIGRA_TEMAS[x] || x))];
    return { asignacion, extras };
  }
  function loadTemas() {
    try { return normTemas(JSON.parse(localStorage.getItem("valtin.temas") || "null")); } catch (_) { return normTemas(null); }
  }
  async function saveTemas() {
    savePref("valtin.temas", JSON.stringify(state.temas));
    if (state.db) {
      try { await state.db.collection("config").doc("temas").set(clone(state.temas)); }
      catch (e) { toast("No se pudo guardar la organización por temas: " + ((e && e.message) || e), true); }
    }
  }
  const temaDe = (id) => state.temas.asignacion[id] || def(id).tema;
  function listaTemas() {
    const out = [...state.bundle.temas];
    for (const t of state.temas.extras.concat(Object.values(state.temas.asignacion))) if (t && !out.includes(t)) out.push(t);
    return out;
  }
  function temasVisibles() {
    const n = conteo();
    return listaTemas().filter((t) => n[t] || state.temas.extras.includes(t));
  }
  function conteo() {
    const n = {};
    for (const c of catalog()) n[temaDe(c.id)] = (n[temaDe(c.id)] || 0) + 1;
    return n;
  }
  function moverATema(id, tema) {
    if (tema === def(id).tema) delete state.temas.asignacion[id];
    else state.temas.asignacion[id] = tema;
    saveTemas();
    renderTabs();
    renderCatalog();
    toast(`"${def(id).nombre}" ahora está en ${tema}`);
  }
  function crearTema(nombre, id) {
    nombre = (nombre || "").trim();
    if (!nombre) return toast("Escribe el nombre del tema.", true);
    if (!listaTemas().includes(nombre)) state.temas.extras.push(nombre);
    if (id) moverATema(id, nombre);
    else { saveTemas(); state.tab = nombre; savePref("valtin.tab", nombre); renderTabs(); renderCatalog(); }
  }
  function borrarTema(nombre) {
    state.temas.extras = state.temas.extras.filter((t) => t !== nombre);
    saveTemas();
    state.tab = null;
    renderTabs();
    renderCatalog();
  }

  function renderTabs() {
    const n = conteo();
    const vis = temasVisibles();
    if (!vis.includes(state.tab)) state.tab = vis[0];
    $("tabs").replaceChildren(...vis.map((t) => el("button", {
      class: "tab" + (t === state.tab ? " active" : ""), type: "button", role: "tab", "aria-selected": t === state.tab ? "true" : "false",
      onclick: () => { state.tab = t; savePref("valtin.tab", t); renderTabs(); renderCatalog(); },
    }, [el("span", { text: t }), el("span", { class: "count", text: String(n[t] || 0) })])));
  }

  /* ---------------------------------------------------------------- presentación en curso (por navegador) */
  function emptyDeck() { return { file_name: "", per_slide: 2, activa: 0, slides: [] }; }
  function loadDeck() {
    try {
      const d = JSON.parse(localStorage.getItem("valtin.deck") || "null");
      if (d && Array.isArray(d.slides)) return d;
    } catch (_) { /* almacenamiento no disponible */ }
    return emptyDeck();
  }
  function saveDeck() { savePref("valtin.deck", JSON.stringify(state.deck)); }
  const capDe = (s) => Math.max(1, Math.min(MAX_POR_LAMINA, s.cap || Math.max(s.items.length, state.deck.per_slide || 2)));

  /* ---------------------------------------------------------------- gráficos (Chart.js) */
  function flatLabels(cats) {
    if (!cats.length || typeof cats[0] !== "object") return cats;
    const out = [];
    for (const g of cats) g.items.forEach((it, i) => out.push(i === 0 ? [it, g.group] : [it, ""]));
    return out;
  }

  function dateLabels(cats) {
    const diario = cats.length > 1 && cats.some((c) => c.slice(8, 10) !== "01");
    return cats.map((c) => {
      const [y, m, d] = c.split("-");
      return (diario ? `${+d}-` : "") + `${MESES[+m - 1]}-${y.slice(2)}`;
    });
  }

  /** Parte un texto en líneas que quepan en maxW px con esa fuente. */
  let medidor = null;
  function partirTexto(text, px, family, bold, maxW) {
    if (!text) return text;
    medidor = medidor || document.createElement("canvas").getContext("2d");
    medidor.font = `${bold ? 700 : 400} ${px}px ${family}`;
    if (medidor.measureText(text).width <= maxW) return text;
    const out = [];
    let cur = "";
    for (const w of text.split(" ")) {
      const prueba = cur ? cur + " " + w : w;
      if (cur && medidor.measureText(prueba).width > maxW) { out.push(cur); cur = w; } else cur = prueba;
    }
    if (cur) out.push(cur);
    return out;
  }

  /**
   * Símbolos de la leyenda como en PowerPoint: las líneas, un trazo (punteado
   * si la serie lo es); sólo marcas, un círculo; barras y áreas, un cuadrado.
   */
  function simbolosLeyenda(chart) {
    const base = Chart.defaults.plugins.legend.labels.generateLabels(chart);
    return base.map((it) => {
      const ds = chart.data.datasets[it.datasetIndex] || {};
      if (ds.type === "line" && ds.borderWidth !== 0) {
        if (ds.showLine === false) return { ...it, pointStyle: "circle", fillStyle: ds.backgroundColor, strokeStyle: ds.borderColor, lineWidth: 1, lineDash: [] };
        return { ...it, pointStyle: "line", strokeStyle: ds.borderColor, lineWidth: 2, lineDash: ds.borderDash && ds.borderDash.length ? [3, 2] : [] };
      }
      const fill = Array.isArray(ds.backgroundColor) ? ds.backgroundColor[0] : ds.backgroundColor;
      return { ...it, pointStyle: "rect", fillStyle: fill, strokeStyle: ds.borderWidth ? ds.borderColor : fill, lineWidth: ds.borderWidth ? 1 : 0, lineDash: [] };
    });
  }

  /**
   * Configuración de Chart.js. opt.slide = true: versión "lámina" (fondo
   * blanco, Arial, tamaños en puntos de la lámina, título del gráfico dentro
   * del gráfico) para la vista previa de la presentación.
   */
  /** "-0,0" -> "0,0" (un negativo que redondea a cero no lleva signo) */
  const sinMenosCero = (t) => (/^[-−]0([.,]0+)?$/.test(t) ? t.slice(1) : t);
  function chartConfig(spec, opt = {}) {
    const hex = (c) => "#" + c;
    const inf = opt.inf || null;  // página del Informe de Inflación: {sz, titulo_sz, color, titulo_color, rotulo, tarjeta}
    const slide = !!opt.slide || !!inf;
    const pt = (x) => (inf ? x * 4 / 3 : x);  // la página del informe se dibuja a 96 px por pulgada
    const ink = inf ? hex(inf.color) : slide ? "#000" : cssVar("--ink"), muted = inf ? hex(inf.color) : slide ? "#000" : cssVar("--muted");
    const grid = inf ? (inf.tarjeta ? "rgba(255,255,255,.55)" : "#cdd5e1") : slide ? "#d9d9d9" : cssVar("--grid");
    const card = inf ? "transparent" : slide ? "#fff" : cssVar("--card");
    const family = inf ? "Inter, Arial, Helvetica, sans-serif" : "Arial, Helvetica, sans-serif";
    const font = (size, bold) => (slide ? { size, weight: bold ? 700 : 400, family } : { size, weight: bold ? 700 : 400 });
    const fs = inf ? pt(inf.sz) : slide ? 10 : 12;  // texto de gráficos: 10 pt en la lámina
    const dec = decimals(spec.number_format);
    // título largo: en varias líneas, como PowerPoint (Chart.js lo comprimiría)
    const lineas = (text, px, bold) => (opt.anchoPx ? partirTexto(text, px, family, bold, opt.anchoPx - 12) : text);
    const titulo = inf ? {
      title: { display: true, text: lineas(inf.rotulo, pt(inf.titulo_sz), true), color: hex(inf.titulo_color || inf.color), font: font(pt(inf.titulo_sz), true), padding: { bottom: 6 } },
      subtitle: { display: false },
    } : slide ? {
      // familia de gráficos con títulos en una línea (proyecciones de tipo de cambio): el mismo tamaño que en el PowerPoint
      title: (() => {
        const tsz = spec.titulos_familia && opt.anchoPx ? ValtinPptx.tamTituloUnaLinea(spec.titulos_familia, opt.anchoPx, 12) : 12;
        return { display: !!spec.title, text: tsz < 12 ? spec.title : lineas(spec.title || "", 12, true), color: "#000", font: font(tsz, true), padding: { bottom: spec.subtitle ? 0 : 6 } };
      })(),
      subtitle: { display: !!spec.subtitle, text: lineas(spec.subtitle || "", 10, false), color: "#000", font: font(10), padding: { bottom: 6 } },
    } : {};
    // vistas previas (lámina/página): tamaño de diseño fijo, a la densidad que pide la escala
    // tarjetas: a la densidad de la pantalla, nunca menos de 2 para que el texto se vea nítido
    const base = { maintainAspectRatio: false, animation: false, responsive: !slide, devicePixelRatio: slide ? (opt.dpr || 2) : Math.max(2, window.devicePixelRatio || 1) };
    if (spec.chart_type === "pie") {
      const s = spec.series[0];
      return {
        type: "pie",
        data: { labels: spec.categories, datasets: [{ data: s.values, backgroundColor: spec.point_colors.map(hex), borderColor: card, borderWidth: 2, radius: slide ? "100%" : "88%" }] },
        options: {
          ...base, layout: { padding: slide ? { left: 70, right: 70, top: 14, bottom: 18 } : { left: 24, right: 40, top: 24, bottom: 24 } },
          plugins: {
            ...titulo,
            legend: { display: !slide, position: "right", labels: { boxWidth: 12, color: ink, font: font(fs) } },
            datalabels: {
              display: (ctx) => ctx.dataset.data[ctx.dataIndex] >= 2, color: ink, anchor: "end", align: "end", offset: 2,
              font: font(fs, true), formatter: (v, ctx) => (slide ? `${ctx.chart.data.labels[ctx.dataIndex]}; ${nf(1).format(v)}` : nf(1).format(v)),
            },
            tooltip: { callbacks: { label: (c) => `${c.label}: ${nf(1).format(c.raw)}%` } },
          },
        },
      };
    }
    // todos los números de la línea de una vez y en orden (cada uno evita a los anteriores),
    // recalculados si cambia la escala
    const rotLinea = (ctx) => {
      const v = ctx.dataset.data[ctx.dataIndex], y = ctx.chart.scales.y;
      if (v == null || !y) return null;
      const x = ctx.chart.scales.x, dxCat = x ? Math.abs(x.getPixelForValue(1) - x.getPixelForValue(0)) : 0;
      const clave = `${ctx.datasetIndex}|${y.top}|${y.bottom}|${y.min}|${y.max}|${dxCat}`;
      const memo = (ctx.chart.$rotLinea = ctx.chart.$rotLinea || {});
      if (!memo[clave]) {
        const ocupados = [];
        // Chart.js: barras de 0,8 × 0,9 de la categoría
        memo[clave] = ctx.dataset.data.map((u, i) => {
          if (u == null) return null;
          const r = ValtinPptx.rotuloLinea(spec, i, u, (w) => y.getPixelForValue(w), fs * 1.2, 2, dxCat, sinMenosCero(nf(1).format(u)).length * 0.6 * fs, 0.72, ocupados);
          ocupados.push(r.caja);
          return r;
        });
      }
      return memo[clave][ctx.dataIndex];
    };
    const isDate = spec.cat_type === "date";
    // eje con formato "yyyy" en la plantilla del informe: sólo el año, en cada enero
    const anual = !!(inf && inf.anual && isDate);
    // eje de tiempo de la presentación y el dashboard (no el del informe): igual que en el PowerPoint
    const ejeT = !inf && ValtinPptx.ejeTemporal(spec);
    const labels = anual ? spec.categories.map((c) => c.slice(0, 4)) : ejeT && isDate ? spec.categories.map((c) => `${MESES[+c.slice(5, 7) - 1]}-${c.slice(2, 4)}`)
      : isDate ? dateLabels(spec.categories) : flatLabels(spec.categories);
    const marcas = [];
    if (ejeT && isDate) {
      const paso = ValtinPptx.pasoMeses(spec, opt.anchoPx ? opt.anchoPx * 0.75 : 460);
      const mes = (c) => +c.slice(0, 4) * 12 + +c.slice(5, 7) - 1;
      const m0 = mes(spec.categories[0]);
      spec.categories.forEach((c, i) => { marcas[i] = (mes(c) - m0) % paso === 0 && (i === 0 || mes(spec.categories[i - 1]) !== mes(c)); });
    }
    const defType = spec.chart_type === "line" ? "line" : "bar";
    const band0 = spec.series.find((s) => s.role === "band_base");
    let anyBar = false, stackedBars = false, horizontal = false;
    const datasets = spec.series.map((s0, j) => {
      // estilo: el de la plantilla (view), con el color propio de la serie si lo trae
      const view = (inf && s0.view_inf) || s0.view;
      const s = Object.assign({}, view || {}, s0);
      const type = s0.type || (view && view.type) || defType;
      // sin color en la plantilla (heredado del tema): negro para líneas, paleta para el resto
      const c = s.color && s.color !== "none" ? hex(s.color) : (view && type === "line" ? "#000000" : hex(PALETA[j % PALETA.length]));
      if (type === "area") {
        if (s.role === "band_base") return { type: "line", label: s.name, data: s.values, borderWidth: 0, pointRadius: 0, fill: false, stack: "band0", legendHidden: true };
        const data = s.values.map((v, i) => (v == null || !band0 ? v : v + band0.values[i]));
        return { type: "line", label: s.name, data, borderWidth: 0, pointRadius: 0, fill: "-1", backgroundColor: "rgba(150,150,150,.35)", stack: "band1" };
      }
      if (type === "line") {
        const soloMarcas = s.color === "none" && s.marker;
        // un solo número, en el último dato (como el rótulo suelto de la plantilla)
        let ult = -1;
        if (s0.labels_last) s0.values.forEach((v, i) => { if (v != null) ult = i; });
        const soloUltimo = s0.labels_last ? {
          datalabels: {
            display: (ctx) => ctx.dataIndex === ult, anchor: "end", align: "bottom", offset: 2,
            color: c, font: font(fs, false), formatter: (v) => nf(1).format(v),
          },
        } : {};
        return {
          ...soloUltimo,
          type: "line", label: s.name, data: s.values, borderColor: c, backgroundColor: s.marker ? hex(s.marker) : c,
          borderDash: s.dash ? [6, 4] : [], borderWidth: inf ? 2 : slide ? 1.5 : 2, pointRadius: s.marker ? (slide ? 3 : 4) : 0, showLine: !soloMarcas,
          spanGaps: true, tension: 0, stack: "l" + j, order: 0,
          showLabels: (inf || spec.rotulos_siempre) && view && view.labels ? true : null, labelsDec: s.number_format ? decimals(s.number_format) : view && view.labels_dec,
        };
      }
      anyBar = true;
      if (s.stacked || spec.stacked || spec.chart_type === "column_stacked") stackedBars = true;
      if (s.horizontal) horizontal = true;
      return {
        type: "bar", label: s.name, data: s.values, order: 1, showLabels: view ? !!view.labels : null,
        backgroundColor: spec.highlight_last ? s.values.map((_, i) => (i === s.values.length - 1 ? hex(spec.highlight_last) : c)) : c,
        borderWidth: s.color && s.color.toUpperCase().startsWith("E") ? 1 : 0, borderColor: "#c9cff2",
        stack: stackedBars ? "bars" : "b" + j,
      };
    });
    // "ultima_destacada": también el primer dato de cada categoría que falta en la primera serie
    if (spec.ultima_destacada && datasets.length >= 3) {
      datasets[0].data.forEach((v, i) => {
        if (v != null) return;
        const j = datasets.findIndex((x) => x.data[i] != null);
        if (j > 0 && j < datasets.length - 1) (datasets[j].extraIdx = datasets[j].extraIdx || []).push(i);
      });
    }
    const pocas = labels.length <= 16;
    // mismos rótulos que el PowerPoint: si no caben en el ancho, se quitan (ValtinPptx.rotulosApretados)
    // números que van siempre (spec.rotulos_siempre): en vertical y más chicos si no caben, como en el PowerPoint
    let rotSiempre = null;
    if (spec.rotulos_siempre) {
      const rot = datasets.filter((x) => x.type === "bar" && x.showLabels === true);
      const ancho = opt.anchoPx || 600;
      // Chart.js: categoryPercentage 0,8 y barPercentage 0,9 → centros a 0,8/n de la categoría
      const base = inf ? inf.sz : 10;
      rotSiempre = ValtinPptx.rotuloBarras(ValtinPptx.nCategorias(spec), rot.length, inf ? ancho * 0.75 : ancho, base);
      rotSiempre.empujes = ValtinPptx.empujesBarras(spec, inf ? ancho * 0.75 : ancho, null, rotSiempre.sz, 0.8 / Math.max(1, rot.length));
    } else if (opt.anchoPx) {
      const rot = datasets.filter((x) => x.type === "bar" && x.showLabels === true);
      if (ValtinPptx.rotulosApretados(ValtinPptx.nCategorias(spec), rot.length, inf ? opt.anchoPx * 0.75 : opt.anchoPx, inf ? inf.sz : 10)) { rot.forEach((x) => { x.showLabels = false; }); datasets.forEach((x) => { delete x.extraIdx; }); }
    }
    // rótulos sobre las barras más altas: espacio bajo el título para que no lo toquen
    const arriba = anyBar && pocas && datasets.filter((x) => x.type === "bar").length > 1 && datasets.some((x) => x.type === "bar" && x.showLabels) ? (inf ? fs + 2 : slide ? 12 : 14) : 0;
    if (arriba && slide) {
      const ult = titulo.subtitle && titulo.subtitle.display ? titulo.subtitle : titulo.title;
      ult.padding = { ...ult.padding, bottom: (ult.padding.bottom || 0) + arriba };
    }
    return {
      type: defType,
      data: { labels, datasets },
      options: {
        ...base, indexAxis: horizontal ? "y" : "x",
        layout: { padding: { top: slide ? 0 : arriba } },
        interaction: { mode: "index", intersect: false },
        scales: {
          x: { stacked: stackedBars, grid: { display: false }, ticks: anual ? { color: muted, autoSkip: false, maxRotation: 0, font: font(fs),
            callback: (v, i) => (spec.categories[i].slice(5, 7) === "01" ? labels[i] : null) }
            : ejeT ? { color: muted, autoSkip: false, minRotation: 45, maxRotation: 45, font: font(fs),
              // como el PowerPoint: "mmm-aa", un rótulo cada `paso` meses contados desde el primero
              callback: (v, i) => (!isDate || marcas[i] ? labels[i] : null) }
            : { color: muted, autoSkip: !pocas || isDate, maxTicksLimit: isDate ? (slide ? 10 : 12) : undefined, maxRotation: 90, font: font(labels.length > 30 && !isDate ? fs - 2 : fs) } },
          y: { stacked: stackedBars || !!band0, min: spec.axis ? spec.axis.min : undefined, max: spec.axis ? spec.axis.max : undefined,
            // mismo paso que el eje del PowerPoint: sin él, Chart.js elige pasos más finos que
            // los decimales del formato y repite rótulos (9,5 9,5 9,6 …)
            ticks: { color: muted, font: font(fs), stepSize: spec.axis && spec.axis.major ? spec.axis.major : undefined, callback: (v, _i, ts) => nf(spec.axis && spec.axis.decimals !== undefined ? spec.axis.decimals : (dec && !(ts || []).every((t) => Number.isInteger(t.value)) && Math.abs(v) < 100 ? Math.min(dec, 1) : 0)).format(v) },  // mismos decimales en todo el eje
            grid: { color: grid }, border: { display: false } },
        },
        plugins: {
          ...titulo,
          // en lámina/informe, sólo si la plantilla del PowerPoint tiene leyenda
          legend: { display: spec.series.length > 1 && !(slide && spec.series.some((x) => ((inf && x.view_inf) || x.view || {}).leyenda === false)), position: "bottom",
            labels: { color: ink, usePointStyle: true, boxHeight: slide ? 8 : 10, padding: slide ? 8 : 10, font: font(fs), generateLabels: simbolosLeyenda,
              filter: (it, data) => !data.datasets[it.datasetIndex].legendHidden } },
          // rótulos de datos: los mismos que trae la plantilla del PowerPoint
          datalabels: (inf || spec.rotulos_siempre) && datasets.some((x) => x.type === "line" && x.showLabels) ? {
            display: (ctx) => ctx.dataset.type === "line" && !!ctx.dataset.showLabels && ctx.dataset.data[ctx.dataIndex] != null,
            // rotulos_siempre: blanco o negro según la barra que quede detrás, y si quedaría a
            // caballo entre la barra y el fondo, más arriba (la misma regla del PowerPoint)
            color: !spec.rotulos_siempre ? ink : (ctx) => {
              const r = rotLinea(ctx);
              return r && r.color ? "#" + r.color : ink;
            },
            anchor: "end", clamp: true, font: font(fs, true),
            // en diagonal (arriba a la izquierda o a la derecha) cuando la línea cruzaría el número
            align: "top",
            offset: !spec.rotulos_siempre ? 1 : (ctx) => { const r = rotLinea(ctx); return 2 - (r ? r.dy : 0); },
            // corrimiento a un lado: relleno solo de un lado (el texto queda corrido dx dentro de su caja)
            padding: !spec.rotulos_siempre ? undefined : (ctx) => {
              const r = rotLinea(ctx), d = r ? r.dx : 0;
              return { top: 0, bottom: 0, left: d > 0 ? 2 * d : 0, right: d < 0 ? -2 * d : 0 };
            },
            formatter: (v, ctx) => sinMenosCero(nf(ctx.dataset.labelsDec !== undefined ? ctx.dataset.labelsDec : 1).format(v)),
          } : anyBar && rotSiempre ? (() => {
            const px = Math.max(6, Math.round((inf ? fs : slide ? 8 : 10) * rotSiempre.sz / (inf ? inf.sz : 10)));
            const txt = (v) => sinMenosCero(nf(dec).format(v));
            return {
              display: (ctx) => ctx.dataset.type === "bar" && ctx.dataset.showLabels !== false && ctx.dataset.data[ctx.dataIndex] != null,
              // encima de las positivas y debajo de las negativas (en el plugin, "end" es siempre el borde superior)
              color: "#262626", clamp: true, rotation: 0,
              anchor: (ctx) => (ctx.dataset.data[ctx.dataIndex] < 0 ? "start" : "end"),
              align: (ctx) => (ctx.dataset.data[ctx.dataIndex] < 0 ? "bottom" : "top"),
              // en vertical, el largo del texto queda en el sentido de la barra: se aleja lo necesario
              // números vecinos que se tocarían: el de la barra más larga se aleja (ValtinPptx.empujesBarras)
              offset: (ctx) => 2 + ((rotSiempre.empujes[`${ctx.dataset.label}|${ctx.dataIndex}`] || 0) * px) / rotSiempre.sz,
              font: font(px, true), formatter: txt,
            };
          })() : anyBar && pocas ? {
            display: (ctx) => (ctx.dataset.type === "bar" && ctx.dataset.data[ctx.dataIndex] != null &&
              ((ctx.dataset.showLabels === null ? !stackedBars && datasets.filter((x) => x.type === "bar").length <= 2 : ctx.dataset.showLabels) ||
                (ctx.dataset.extraIdx && ctx.dataset.extraIdx.includes(ctx.dataIndex)))
              ? (slide ? true : "auto") : false),
            color: (ctx) => (datasets.filter((x) => x.type === "bar").length > 1 ? ink : "#fff"),
            anchor: "end", align: (ctx) => (datasets.filter((x) => x.type === "bar").length > 1 ? "end" : "start"),
            rotation: (ctx) => (datasets.filter((x) => x.type === "bar").length > 1 ? 0 : -90), clamp: true,
            font: font(inf ? fs : slide ? 8 : 10, true), formatter: (v) => nf(dec).format(v),
          } : { display: false },
          tooltip: { enabled: true, filter: (it) => !it.dataset.legendHidden, callbacks: {
            title: (items) => {
              const i = items[0].dataIndex;
              if (spec.categories.length && typeof spec.categories[0] === "object") {
                let k = 0;
                for (const g of spec.categories) for (const it of g.items) { if (k === i) return `Año ${g.group} · catastro ${it}`; k++; }
              }
              return isDate ? fmtDate(spec.categories[i]) : items[0].label;
            },
            label: (c) => {
              const s = spec.series[c.datasetIndex];
              const v = s && s.role === "band" ? s.values[c.dataIndex] : c.raw;
              return v == null ? null : `${c.dataset.label}: ${nf(dec).format(v)}`;
            },
          } },
        },
      },
    };
  }

  function tableRows(spec) {
    return spec.preview || spec.rows.map((r, i) => ({ cells: r, bold: spec.row_bold && spec.row_bold[i] }));
  }

  /**
   * Tabla de plantilla (XML del graphicFrame del PowerPoint) dibujada en HTML con su mismo formato:
   * anchos de columna, alto de filas, rellenos, bordes, alineación, letra y colores.
   * k: px por EMU (vista previa a escala de la lámina) o null (tarjeta: ancho fluido, letra fija).
   */
  const A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main";
  function tablaPlantilla(xml, k, letraPx) {
    const doc = new DOMParser().parseFromString(xml, "application/xml");
    const hijos = (n, name) => Array.from(n ? n.children : []).filter((c) => c.namespaceURI === A_NS && c.localName === name);
    const uno = (n, name) => hijos(n, name)[0] || null;
    const rgb = (n) => { const f = uno(n, "solidFill"); const c = f && uno(f, "srgbClr"); return c ? "#" + c.getAttribute("val") : null; };
    const tbl = doc.getElementsByTagNameNS(A_NS, "tbl")[0];
    const cols = hijos(uno(tbl, "tblGrid"), "gridCol").map((g) => +g.getAttribute("w"));
    const total = cols.reduce((a, b) => a + b, 0);
    const px = (emu) => `${Math.round(emu * k * 100) / 100}px`;
    const colgroup = el("colgroup", {}, cols.map((w) => el("col", { style: k ? `width:${px(w)}` : `width:${(w / total) * 100}%` })));
    const filas = hijos(tbl, "tr").map((tr) => {
      const h = +tr.getAttribute("h");
      const celdas = hijos(tr, "tc").filter((tc) => !tc.getAttribute("hMerge") && !tc.getAttribute("vMerge")).map((tc) => {
        const pr = uno(tc, "tcPr");
        const css = [];
        const fondo = rgb(pr);
        if (fondo) css.push(`background:${fondo}`);
        for (const [lado, nom] of [["left", "lnL"], ["right", "lnR"], ["top", "lnT"], ["bottom", "lnB"]]) {
          const ln = uno(pr, nom), c = ln && rgb(ln);
          if (c) css.push(`border-${lado}:${k ? Math.max(0.5, +(ln.getAttribute("w") || 12700) * k) + "px" : "1px"} solid ${c}`);
        }
        const mar = (a, def) => +(pr && pr.getAttribute(a) !== null ? pr.getAttribute(a) : def);
        if (k) css.push(`padding:0 ${px(mar("marR", 91440))} 0 ${px(mar("marL", 91440))};height:${px(h)}`);
        css.push(`vertical-align:${{ t: "top", b: "bottom" }[pr && pr.getAttribute("anchor")] || "middle"}`);
        const parrafos = hijos(uno(tc, "txBody"), "p").map((p) => {
          const algn = (uno(p, "pPr") || { getAttribute: () => null }).getAttribute("algn");
          const runs = hijos(p, "r").map((r) => {
            const rp = uno(r, "rPr");
            const s = [];
            if (rp) {
              if (rp.getAttribute("b") === "1") s.push("font-weight:700");
              if (rp.getAttribute("i") === "1") s.push("font-style:italic");
              const c = rgb(rp); if (c) s.push(`color:${c}`);
              const sz = rp.getAttribute("sz"); if (sz && k) s.push(`font-size:${px(+sz * 127)}`);
            }
            return el("span", { style: s.join(";") || null, text: (uno(r, "t") || {}).textContent || "" });
          });
          return { algn, runs };
        });
        const algn = (parrafos[0] && parrafos[0].algn) || "l";
        css.push(`text-align:${{ ctr: "center", r: "right", just: "justify" }[algn] || "left"}`);
        const cont = parrafos.length > 1 ? parrafos.map((q) => el("div", {}, q.runs)) : (parrafos[0] ? parrafos[0].runs : []);
        return el("td", { colspan: tc.getAttribute("gridSpan") || null, style: css.join(";") }, cont);
      });
      return el("tr", {}, celdas);
    });
    const t = el("table", { class: "tpl-table", style: k ? `width:${px(total)}` : `font-size:${letraPx || 13}px` }, [colgroup, el("tbody", {}, filas)]);
    const xf = doc.getElementsByTagNameNS("http://schemas.openxmlformats.org/presentationml/2006/main", "xfrm")[0];
    const off = xf && uno(xf, "off"), ext = xf && uno(xf, "ext");
    return { table: t, x: off ? +off.getAttribute("x") : 0, y: off ? +off.getAttribute("y") : 0, cx: ext ? +ext.getAttribute("cx") : total, cy: ext ? +ext.getAttribute("cy") : 0 };
  }

  /** Tabla con plantilla "fill" (estructura fija, como la de tipos de cambio): se dibuja como la original. */
  const conPlantilla = (spec) => spec.mode === "fill" && spec.template && state.bundle.templates.tables[spec.template];

  function renderTable(box, spec) {
    if (conPlantilla(spec)) {
      try {
        const st = STYLE();
        const t = tablaPlantilla(ValtinPptx.tablaXml(spec, state.bundle.templates, st.layout.frame.top, null), null, 13);
        box.replaceChildren(el("div", { class: "table-scroll" }, t.table));
        return;
      } catch (e) { console.warn("tabla de plantilla", e); }
    }
    const numeric = (v) => /^[-+]?[\d.,]+$/.test(String(v || ""));
    const head = el("tr", {}, spec.columns.map((c, i) => el("th", { class: i > 0 && numeric(spec.rows[0] && spec.rows[0][i]) ? "num" : null, text: c })));
    const rows = tableRows(spec).map((f) => f.section
      ? el("tr", { class: "section" }, el("td", { colspan: spec.columns.length, text: f.section }))
      : el("tr", { class: f.bold ? "bold" : null }, f.cells.map((v, i) => el("td", {
        class: [numeric(v) && i > 0 ? "num" : "", v === "s/i" ? "missing" : ""].join(" ").trim() || null,
        style: f.colors && f.colors[i] ? `color:#${f.colors[i]}` : null, text: v,
      }))));
    box.replaceChildren(el("div", { class: "table-scroll" }, el("table", { class: "vtable" }, [el("thead", {}, head), el("tbody", {}, rows)])));
  }

  /* ---------------------------------------------------------------- tarjetas */
  function renderCard(id) {
    const card = $("card-" + id);
    if (!card) return;
    const stamp = card.querySelector(".stamp");
    const body = card.querySelector(".card-body");
    if (state.charts[id]) { state.charts[id].destroy(); delete state.charts[id]; }
    let spec;
    try { spec = specFor(id, state.params[id]); } catch (e) {
      stamp.className = "stamp err";
      stamp.textContent = e.message;
      body.replaceChildren();
      card.querySelectorAll(".add").forEach((b) => { b.disabled = true; });
      return;
    }
    card.querySelectorAll(".add").forEach((b) => { b.disabled = false; });
    card.querySelector(".card-title-preview").textContent = spec.kind === "chart" ? `${spec.title} ${spec.subtitle || ""}` : spec.title;
    stamp.className = "stamp";
    const missing = spec.missing_meta && spec.missing_meta.length ? ` · faltan datos de ${spec.missing_meta.length} proyecto(s)` : "";
    stamp.textContent = `Datos al ${spec.as_of || "—"}${missing}`;
    if (spec.kind === "table") return renderTable(body, spec);
    const box = el("div", { class: "chart-box" }, el("canvas", { role: "img", "aria-label": `${spec.title} ${spec.subtitle || ""}` }));
    body.replaceChildren(box);
    if (window.Chart) state.charts[id] = new Chart(box.querySelector("canvas"), chartConfig(spec));
  }

  function paramControls(d) {
    return d.params.map((p) => {
      const cur = fullParams(d.id, state.params[d.id])[p.name];
      const opts = (p.options || []).map(([val, label]) => el("option", { value: val, text: label, selected: String(val) === cur }));
      const id = `p-${d.id}-${p.name}`;
      const input = el("select", { id }, opts);
      input.addEventListener("change", () => {
        state.params[d.id][p.name] = input.value;
        renderCard(d.id);
      });
      return el("label", { for: id }, [p.label, input]);
    });
  }

  function temaControl(d) {
    const id = `t-${d.id}`;
    const actual = temaDe(d.id);
    const sel = el("select", { id }, [
      ...listaTemas().map((t) => el("option", { value: t, text: t, selected: t === actual })),
      el("option", { value: "__nuevo__", text: "Nuevo tema…" }),
    ]);
    const nuevo = el("span", { class: "nuevo-tema", hidden: true }, [
      el("input", { type: "text", placeholder: "Nombre del tema", "aria-label": "Nombre del tema nuevo", id: `nt-${d.id}` }),
      el("button", { class: "btn ghost small", type: "button", text: "Crear", onclick: () => crearTema($(`nt-${d.id}`).value, d.id) }),
    ]);
    sel.addEventListener("change", () => {
      if (sel.value === "__nuevo__") { nuevo.hidden = false; $(`nt-${d.id}`).focus(); return; }
      moverATema(d.id, sel.value);
    });
    return el("label", { for: id }, ["Mover a pestaña", sel, nuevo]);
  }

  const WIDE = new Set(["cbc_revision_sectores", "cbc_top10", "tabla_tipos_cambio"]);

  function buildCard(d) {
    state.params[d.id] = state.params[d.id] || {};
    return el("section", { class: "card" + (WIDE.has(d.id) ? " wide" : ""), id: "card-" + d.id }, [
      el("div", { class: "card-head" }, [
        el("div", {}, [el("h3", { text: d.nombre }), el("div", { class: "src", text: "Fuente: " + d.fuente })]),
        el("div", { class: "card-add" }, [
          el("button", { class: "btn primary small add", type: "button", text: "+ Presentación", title: "Agrega el gráfico a la presentación, en la lámina activa (o en una nueva si está llena)", onclick: () => addToDeck(d.id, false) }),
          el("button", { class: "btn primary small add", type: "button", text: "+ Informe", title: "Agrega el gráfico al Informe de Inflación, con un párrafo propuesto", onclick: () => addToInforme(d.id) }),
          el("button", { class: "btn ghost small add", type: "button", text: "+ Nueva lámina", title: "Agrega el gráfico a la presentación, en una lámina nueva", onclick: () => addToDeck(d.id, true) }),
        ]),
      ]),
      el("div", { class: "card-title-preview" }),
      el("div", { class: "card-body" }),
      el("div", { class: "card-foot" }, [
        el("div", { class: "params" }, [...paramControls(d), temaControl(d)]),
        el("div", { class: "stamp" }),
      ]),
    ]);
  }

  function renderCatalog() {
    Object.values(state.charts).forEach((c) => c.destroy());
    state.charts = {};
    const tema = state.tab;
    const defs = catalog().filter((c) => temaDe(c.id) === tema);
    $("tab-title").replaceChildren(...[tema || "",
      !defs.length && state.temas.extras.includes(tema)
        ? el("button", { class: "btn ghost small danger", type: "button", text: "Eliminar pestaña vacía", onclick: () => borrarTema(tema) }) : null].filter(Boolean));
    if (!defs.length) {
      $("catalog").replaceChildren(el("p", { class: "vacio", text: "Pestaña vacía: usa \"Mover a pestaña\" en cualquier gráfico para traerlo aquí." }));
      return;
    }
    $("catalog").replaceChildren(...[panelBase(tema)].filter(Boolean), ...seccionesDe(tema).map(panelSeccion), ...defs.map(buildCard));
    for (const c of defs) renderCard(c.id);
  }

  /* ---------------------------------------------------------------- láminas agrupadas */
  const seccionesDe = (tema) => (state.bundle.secciones || []).filter((s) => s.tema === tema && s.laminas.length);

  function panelSeccion(sec) {
    const n = sec.laminas.reduce((a, l) => a + l.items.length, 0);
    return el("section", { class: "card wide grupos" }, [
      el("div", { class: "card-head" }, [
        el("div", {}, [el("h3", { text: "Láminas agrupadas" }),
          el("div", { class: "src", text: `Como en la presentación de referencia: ${sec.laminas.length} láminas, ${n} gráficos. Se agregan después de la lámina activa.` })]),
        el("div", { class: "card-add" }, el("button", { class: "btn primary small", type: "button", text: `Agregar sección completa (${sec.laminas.length} láminas)`, onclick: () => addGrupos(sec.laminas) })),
      ]),
      el("div", { class: "grupos-list" }, sec.laminas.map((lam) => el("button", {
        class: "grupo", type: "button", title: lam.title, onclick: () => addGrupos([lam]),
      }, [el("span", { class: "grupo-n", text: String(lam.items.length) }), el("span", { text: lam.nombre })]))),
    ]);
  }

  function addGrupos(laminas) {
    const d = state.deck;
    let pos = d.slides.length ? Math.min(d.activa + 1, d.slides.length) : 0;
    for (const lam of laminas) {
      d.slides.splice(pos, 0, {
        title: lam.title || "", subtitle: "", key_message: "", source: "", nota: lam.nota || "",
        cap: lam.items.length, grupo: lam.id, boxes: clone(lam.boxes), pictures: clone(lam.pictures || []),
        items: lam.items.map((it) => ({ chart_id: it.chart_id, params: { ...it.params }, title: "", subtitle: "" })),
      });
      pos += 1;
    }
    d.activa = pos - 1;
    saveDeck();
    renderDeck();
    toast(laminas.length > 1 ? `Agregadas ${laminas.length} láminas` : `Agregada: ${laminas[0].nombre}`);
  }

  /* ---------------------------------------------------------------- presentación base */
  // Una presentación modelo (orden, agrupación y textos de las láminas). "Crear presentación
  // base" la arma completa con los datos del día; cada pestaña agrega sus láminas en ese orden.
  const BASE_KEY = "valtin.base";
  function baseLocal() {
    try { const b = JSON.parse(loadPref(BASE_KEY) || "null"); return b && b.deck && Array.isArray(b.deck.slides) ? b : null; } catch (_) { return null; }
  }
  /** Láminas de la base (copias), sin gráficos que ya no existan; `filtro(chart_id)` elige láminas. */
  function baseSlides(filtro) {
    if (!state.base) return [];
    return clone(state.base.deck.slides)
      .map((s) => ({ ...s, items: s.items.filter((it) => def(it.chart_id)) }))
      .filter((s) => s.items.length && (!filtro || s.items.some((it) => filtro(it.chart_id))))
      .map((s) => { s.items.forEach((it) => delete it._k); if (s.boxes && s.boxes.length !== s.items.length) { delete s.boxes; delete s.pictures; } return s; });
  }
  function renderBaseInfo() {
    const n = baseSlides().length;
    $("btn-base").disabled = !n;
    $("btn-base-2").disabled = !n;
    $("base-info").textContent = n ? `Base: ${n} láminas, guardada el ${fmtDate(state.base.guardado)}` : "Aún no hay presentación base";
  }
  function ponerBase(b) {
    const antes = JSON.stringify(state.base);
    state.base = b;
    if (JSON.stringify(b) === antes) return;
    renderBaseInfo();
    renderCatalog();
  }
  async function guardarBase(auto) {
    if (!state.deck.slides.length) return toast("La presentación está vacía.", true);
    const deck = clone(state.deck);
    deck.activa = 0;
    deck.slides.forEach((s) => s.items.forEach((it) => delete it._k));
    const b = { deck, guardado: new Date().toISOString() };
    try {
      if (state.db) await state.db.collection("config").doc("base").set(b);
    } catch (e) { return toast("No se pudo guardar la base: " + ((e && e.message) || e), true); }
    savePref(BASE_KEY, JSON.stringify(b));
    ponerBase(b);
    toast(auto ? "Guardé tu presentación actual como presentación base" : "Presentación base guardada");
  }
  function pedirGuardarBase() {
    if (!state.deck.slides.length) return toast("La presentación está vacía.", true);
    if (state.base) askConfirm("¿Reemplazar la presentación base por la actual?", () => guardarBase(false));
    else guardarBase(false);
  }
  /** Primera vez con esta versión: si no hay base, la presentación que está armada pasa a serlo. */
  function baseInicial() {
    if (state.base || loadPref("valtin.base.auto") || !state.deck.slides.length) return;
    savePref("valtin.base.auto", "1");
    guardarBase(true);
  }
  function crearDesdeBase() {
    const slides = baseSlides();
    if (!slides.length) return toast("Aún no hay presentación base: arma una y pulsa \"Guardar como base\".", true);
    const go = () => {
      state.deck = { ...emptyDeck(), file_name: state.base.deck.file_name || "", per_slide: state.base.deck.per_slide || 2, slides, activa: 0 };
      $("deck-name").value = state.deck.file_name;
      saveDeck();
      renderDeck();
      if (state.vista === "pres") renderVistaPres();
      toast(`Presentación base: ${slides.length} láminas con los datos de hoy`);
    };
    if (state.deck.slides.length) askConfirm("¿Reemplazar la presentación actual por la base?", go);
    else go();
  }
  function panelBase(tema) {
    const enTema = (id) => temaDe(id) === tema;
    const slides = baseSlides(enTema);
    const bloques = baseBloques(enTema);
    if (!slides.length && !bloques.length) return null;
    const pl = (n, a, b) => `${n} ${n === 1 ? a : b}`;
    const txt = [slides.length ? `Presentación base: ${pl(slides.length, "lámina", "láminas")} con ${pl(slides.reduce((a, l) => a + l.items.length, 0), "elemento", "elementos")}, en el mismo orden y agrupación (se agregan después de la lámina activa).` : "",
      bloques.length ? `Informe base: ${pl(bloques.length, "figura", "figuras")} en el mismo orden, con sus párrafos propuestos con los datos de hoy.` : ""].filter(Boolean).join(" ");
    return el("section", { class: "card wide grupos" }, [
      el("div", { class: "card-head" }, [
        el("div", {}, [el("h3", { text: "Como en las bases" }), el("div", { class: "src", text: txt })]),
        el("div", { class: "card-add" }, [
          slides.length ? el("button", { class: "btn primary small", type: "button",
            text: `+ Presentación en orden base (${pl(slides.length, "lámina", "láminas")})`, onclick: () => addBase(tema) }) : null,
          bloques.length ? el("button", { class: "btn primary small", type: "button",
            text: `+ Informe en orden base (${pl(bloques.length, "figura", "figuras")})`, onclick: () => addBaseInf(tema) }) : null,
        ].filter(Boolean)),
      ]),
    ]);
  }
  function addBase(tema) {
    const slides = baseSlides((id) => temaDe(id) === tema);
    if (!slides.length) return;
    const d = state.deck;
    const pos = d.slides.length ? Math.min(d.activa + 1, d.slides.length) : 0;
    d.slides.splice(pos, 0, ...slides);
    d.activa = pos + slides.length - 1;
    saveDeck();
    setDoc("pres");
    renderDeck();
    toast(slides.length > 1 ? `Agregadas ${slides.length} láminas a la presentación` : "Agregada 1 lámina a la presentación");
  }
  /** Pedido puntual: en la lámina de forwards de inflación, la tabla a la izquierda del gráfico. */
  function migrarForwards() {
    if (loadPref("valtin.mig.fwd")) return;
    savePref("valtin.mig.fwd", "1");
    for (const s of state.deck.slides) {
      const i = s.items.findIndex((it) => it.chart_id === "ipc_forwards");
      const j = s.items.findIndex((it) => it.chart_id === "ipc_forwards_tabla");
      if (i >= 0 && j > i) { const [t] = s.items.splice(j, 1); s.items.splice(i, 0, t); }
    }
    saveDeck();
  }

  /* ---------------------------------------------------------------- informe base */
  // Igual que la presentación base: un informe modelo (figuras, orden y secciones). Al armarlo,
  // los párrafos de cada gráfico vuelven a proponerse con los datos del día.
  const BASE_INF_KEY = "valtin.base.inf";
  function baseInfLocal() {
    try { const b = JSON.parse(loadPref(BASE_INF_KEY) || "null"); return b && b.informe && Array.isArray(b.informe.bloques) ? b : null; } catch (_) { return null; }
  }
  /** Bloques del informe base (copias nuevas). Con `filtro(chart_id)` solo las figuras que cumplen. */
  function baseBloques(filtro) {
    if (!state.baseInf) return [];
    const pmHoy = new Map((state.bundle.informe_pm || []).map((p) => [p.id, p]));
    return clone(state.baseInf.informe.bloques)
      .filter((b) => (b.libre ? !filtro : def(b.chart_id) && (!filtro || filtro(b.chart_id))))
      .map((b) => {
        b.uid = uid();
        if (!b.libre) {  // párrafo y viñeta: los propuestos de hoy (se conserva si estaban incorporados)
          b.parrafo = { texto: null, incluir: !!(b.parrafo && b.parrafo.incluir) };
          b.resumen = { texto: null, incluir: !!(b.resumen && b.resumen.incluir) };
        } else if (b.propuesta_pm && pmHoy.has(b.propuesta_pm)) {
          const p = pmHoy.get(b.propuesta_pm);
          b.parrafo = { texto: p.parrafo, incluir: true };
          b.resumen = { texto: p.resumen || "", incluir: !!p.resumen };
          b.conResumen = !!p.resumen;
        }
        return b;
      });
  }
  function renderBaseInfInfo() {
    const n = baseBloques().filter((b) => !b.libre).length;
    $("btn-inf-base").disabled = !state.baseInf;
    $("btn-inf-base-2").disabled = !state.baseInf;
    $("inf-base-info").textContent = state.baseInf ? `Base: ${n} figuras, guardada el ${fmtDate(state.baseInf.guardado)}` : "Aún no hay informe base";
  }
  function ponerBaseInf(b) {
    const antes = JSON.stringify(state.baseInf);
    state.baseInf = b;
    if (JSON.stringify(b) === antes) return;
    renderBaseInfInfo();
    renderCatalog();
  }
  async function guardarBaseInf(auto) {
    if (!state.informe.bloques.length) return toast("El informe está vacío.", true);
    const informe = clone(state.informe);
    const b = { informe, guardado: new Date().toISOString() };
    try {
      if (state.db) await state.db.collection("config").doc("base_inf").set(b);
    } catch (e) { return toast("No se pudo guardar la base: " + ((e && e.message) || e), true); }
    savePref(BASE_INF_KEY, JSON.stringify(b));
    ponerBaseInf(b);
    toast(auto ? "Guardé tu informe actual como informe base" : "Informe base guardado");
  }
  function pedirGuardarBaseInf() {
    if (!state.informe.bloques.length) return toast("El informe está vacío.", true);
    if (state.baseInf) askConfirm("¿Reemplazar el informe base por el actual?", () => guardarBaseInf(false));
    else guardarBaseInf(false);
  }
  function baseInfInicial() {
    if (state.baseInf || loadPref("valtin.base.inf.auto") || !state.informe.bloques.length) return;
    savePref("valtin.base.inf.auto", "1");
    guardarBaseInf(true);
  }
  function crearInformeDesdeBase() {
    if (!state.baseInf) return toast("Aún no hay informe base: arma uno y pulsa \"Guardar como base\".", true);
    const bloques = baseBloques();
    const go = () => {
      state.informe = { ...emptyInforme(), bloques };  // título y archivo: los del mes en curso
      saveInforme();
      renderInformePanel();
      if (state.vista === "inf") renderVistaInforme();
      toast(`Informe base: ${bloques.filter((b) => !b.libre).length} figuras con los datos de hoy`);
    };
    if (state.informe.bloques.length) askConfirm("¿Reemplazar el informe actual por la base?", go);
    else go();
  }
  function addBaseInf(tema) {
    const bloques = baseBloques((id) => temaDe(id) === tema);
    if (!bloques.length) return;
    state.informe.bloques.push(...bloques);
    saveInforme();
    setDoc("inf");
    renderInformePanel();
    if (state.vista === "inf") renderVistaInforme();
    toast(bloques.length > 1 ? `Agregadas ${bloques.length} figuras al informe` : "Agregada 1 figura al informe");
  }

  /* ---------------------------------------------------------------- armado de la presentación */
  const isTable = (id) => { try { return specFor(id, {}).kind === "table"; } catch (_) { return id === "cbc_top10"; } };
  const newSlide = (items, cap) => ({ title: "", subtitle: "", key_message: "", source: "", cap: cap || state.deck.per_slide || 2, items });
  const cabe = (s, id) => s && s.items.length < capDe(s) && !isTable(id) && !s.items.some((it) => isTable(it.chart_id));

  function addToDeck(id, nueva) {
    const d = state.deck;
    const item = { chart_id: id, params: { ...(state.params[id] || {}) }, title: "", subtitle: "" };
    const activa = d.slides[d.activa];
    if (!nueva && cabe(activa, id)) {
      activa.items.push(item);
    } else {
      const pos = d.slides.length ? Math.min(d.activa + 1, d.slides.length) : 0;
      d.slides.splice(pos, 0, newSlide([item], isTable(id) ? 1 : d.per_slide));
      d.activa = pos;
    }
    saveDeck();
    setDoc("pres");
    renderDeck();
    toast(`Agregado a la presentación, lámina ${d.activa + 1}`);
  }

  /** Reparte los gráficos de `old` (en orden) en láminas de `n`; las tablas van solas.
   *  Cada lámina nueva conserva título, subtítulo, mensaje y fuente de la lámina de donde
   *  viene su primer gráfico. */
  function empacar(old, n) {
    const slides = [];
    for (const it of old.flatMap((s) => s.items)) {
      const last = slides[slides.length - 1];
      if (last && last.items.length < n && cabe(last, it.chart_id)) last.items.push(it);
      else slides.push(newSlide([it], isTable(it.chart_id) ? 1 : n));
    }
    slides.forEach((s) => {
      const prev = old.find((o) => o.items[0] === s.items[0]);
      if (prev) Object.assign(s, { title: prev.title, subtitle: prev.subtitle, key_message: prev.key_message, source: prev.source, nota: prev.nota || "" });
    });
    return slides;
  }

  /** Reorganiza toda la presentación con "Gráficos por lámina nueva", sin tocar las
   *  láminas que vienen de una sección agrupada (botón "Agregar sección completa"). */
  function repack() {
    const d = state.deck;
    const n = d.per_slide || 2;
    const out = [];
    let tramo = [];
    const cerrar = () => { if (tramo.length) out.push(...empacar(tramo, n)); tramo = []; };
    for (const s of d.slides) {
      if (s.grupo) { cerrar(); out.push(s); } else tramo.push(s);
    }
    cerrar();
    d.slides = out;
    d.activa = Math.max(0, Math.min(d.activa, out.length - 1));
    saveDeck();
    renderDeck();
  }

  function move(arr, i, delta) {
    const j = i + delta;
    if (j < 0 || j >= arr.length) return false;
    [arr[i], arr[j]] = [arr[j], arr[i]];
    return true;
  }

  /** Parámetros distintos del valor por defecto, en palabras. */
  function paramSummary(id, params) {
    const full = fullParams(id, params), base = fullParams(id, {});
    return def(id).params.filter((p) => full[p.name] !== base[p.name]).map((p) => {
      const o = (p.options || []).find((x) => String(x[0]) === full[p.name]);
      return `${p.label.toLowerCase()}: ${o ? o[1] : full[p.name]}`;
    }).join(", ");
  }

  function itemSpec(it) {
    try { return specFor(it.chart_id, it.params); } catch (_) { return {}; }
  }

  function textInput(obj, key, placeholder, label, onChange) {
    const inp = el("input", { type: "text", value: obj[key] || "", placeholder: placeholder || "", "aria-label": label || placeholder });
    inp.addEventListener("input", () => { obj[key] = inp.value; saveDeck(); if (onChange) onChange(); });
    return label ? el("label", { class: "field" }, [el("span", { text: label }), inp]) : inp;
  }

  function segmented(n, onPick, label) {
    return el("div", { class: "seg", role: "group", "aria-label": label },
      Array.from({ length: MAX_POR_LAMINA }, (_, i) => el("button", {
        type: "button", text: String(i + 1), "aria-pressed": i + 1 === n ? "true" : "false",
        title: `${i + 1} gráfico${i ? "s" : ""} por lámina`, onclick: (e) => { e.stopPropagation(); onPick(i + 1); },
      })));
  }

  /* ---------------------------------------------------------------- vista previa de láminas (formato Valtin) */
  /** Lámina con sus especificaciones finales (títulos editados aplicados), como la arma el PowerPoint. */
  function resolvedSlide(s) {
    const items = s.items.map((it) => {
      const spec = clone(specFor(it.chart_id, it.params));
      spec.id = it.chart_id;
      spec.nombre = def(it.chart_id).nombre;
      if (it.title) spec.title = it.title;
      if (it.subtitle) spec.subtitle = it.subtitle;
      return spec;
    });
    const fijas = fijasDe(s);
    return {
      title: s.title, subtitle: s.subtitle, key_message: s.key_message,
      source: (s.source || "").trim() || fuenteAgrupada(s, items),
      boxes: fijas ? s.boxes : null, pictures: fijas ? s.pictures || [] : [],
      items,
    };
  }

  /** Disposición original de una lámina agrupada, mientras conserve sus gráficos. */
  const fijasDe = (s) => (Array.isArray(s.boxes) && s.boxes.length === s.items.length ? s.boxes : null);

  /** Lámina agrupada: su nota y luego las fuentes de sus gráficos (sin repetir). */
  function fuenteAgrupada(s, items) {
    if (!s.nota) return "";
    const fuentes = ValtinPptx.mergeSources(items.map((x) => x.source)).split(/(?=Fuente)/).filter((x) => /^Fuente/.test(x)).map((x) => x.trim());
    return [s.nota, ...new Set(fuentes)].join(" ");
  }

  /**
   * Dibuja una lámina a escala real (960 x 540 "puntos" = 13,33" x 7,5") sobre
   * el fondo del layout Valtin, con títulos, fuente y gráficos en las mismas
   * posiciones que tendrán en el PowerPoint, y la escala al ancho del contenedor.
   */
  /** Vistas previas nítidas. La lámina/página se diseña a tamaño fijo (960 o
   *  720 px) y se agranda al ancho disponible:
   *  - textos, tablas y fondo: con `zoom`, que vuelve a dibujarlos al tamaño
   *    final (con `transform: scale` Safari agranda una imagen ya pintada);
   *  - gráficos: fuera de la capa con zoom, en una capa propia del tamaño real
   *    en pantalla, pintados a la densidad de la pantalla por la escala
   *    (mín. 2, máx. 4). Si el tamaño cambia, se vuelven a pintar. */
  const ZOOM = !!(window.CSS && CSS.supports && CSS.supports("zoom", "2"));
  const densidad = (k) => Math.min(4, Math.max(2, Math.ceil((window.devicePixelRatio || 1) * k * 2) / 2));

  // el gráfico se dibuja en su tamaño de diseño y se ve más grande o más chico:
  // el mouse se lleva a las coordenadas de diseño para que el tooltip muestre la cifra correcta
  const EVENTO_ESCALADO = {
    id: "eventoEscalado",
    beforeEvent(chart, args) {
      const e = args.event, n = e.native;
      if (!n || n.clientX == null || !chart.canvas) return;
      const r = chart.canvas.getBoundingClientRect();
      if (!r.width || !r.height) return;
      e.x = ((n.clientX - r.left) * chart.width) / r.width;
      e.y = ((n.clientY - r.top) * chart.height) / r.height;
      const a = chart.chartArea;
      args.inChartArea = !a || (e.x >= a.left && e.x <= a.right && e.y >= a.top && e.y <= a.bottom);
    },
  };

  /** Capa de gráficos de una vista previa. defs: [{caja:[x,y,w,h] en px de diseño, clase, config(dpr)}].
   *  Devuelve la función que la ajusta a la escala k. */
  function capaGraficos(wrap, defs, sink) {
    const capa = el("div", { class: "prev-capa" });
    wrap.append(capa);
    const items = defs.map((d) => {
      const cv = el("canvas", { width: d.caja[2], height: d.caja[3], class: "prev-cv" });
      const box = el("div", { class: d.clase }, cv);
      capa.append(box);
      return { d, cv, box, chart: null, dpr: 0, fin: false };
    });
    // para los arreglos de gráficos (destroy / canvas), aunque se vuelvan a crear
    sink.push(...items.map((it) => ({
      get canvas() { return it.fin ? null : it.cv; },
      destroy() { if (it.chart) it.chart.destroy(); it.chart = null; it.fin = true; },
    })));
    return (k) => {
      const dpr = densidad(k);
      for (const it of items) {
        if (it.fin) continue;
        const [x, y, w, h] = it.d.caja;
        Object.assign(it.box.style, { left: `${x * k}px`, top: `${y * k}px`, width: `${w * k}px`, height: `${h * k}px` });
        if (!window.Chart || it.dpr === dpr) continue;
        if (it.chart) it.chart.destroy();
        it.cv.width = w;
        it.cv.height = h;
        const cfg = it.d.config(dpr);
        cfg.plugins = [...(cfg.plugins || []), EVENTO_ESCALADO];
        it.chart = new Chart(it.cv, cfg);
        it.dpr = dpr;
      }
    };
  }

  function ajustar(wrap, el0, ancho, graficos) {
    const fit = () => {
      const w = wrap.clientWidth;
      if (!w) return;  // vista oculta: se ajusta (y se pintan los gráficos) al mostrarse
      const k = w / ancho;
      // al agrandar, zoom (texto nítido en Safari); al achicar (celular), transform: el texto se
      // acomoda igual que en el diseño y no a ~6 px, donde cambian los cortes de línea y el interlineado
      if (ZOOM && k >= 1) { el0.style.transform = ""; el0.style.zoom = k; }
      else { el0.style.zoom = ""; el0.style.transform = `scale(${k})`; }
      graficos(k);
    };
    fit();
    if (window.ResizeObserver) new ResizeObserver(fit).observe(wrap);
  }

  function renderSlide(host, s, sink) {
    const st = STYLE();
    const [SW] = st.layout.slide;
    const k = 960 / SW;  // EMU -> puntos
    const px = (v) => `${Math.round(v * k * 10) / 10}px`;
    const wrap = el("div", { class: "sl-wrap" });
    const sl = el("div", { class: "sl", style: `background-image:url(${state.bundle.templates.preview_bg})` });
    wrap.append(sl);
    host.append(wrap);
    let rs;
    try { rs = resolvedSlide(s); } catch (e) {
      sl.append(el("div", { class: "sl-t sl-sub", style: "left:40px;top:200px;width:880px;color:#c4271b", text: e.message }));
      return;
    }
    const subtitle = (rs.subtitle || "").trim(), key = (rs.key_message || "").trim();
    const source = (rs.source || "").trim() || ValtinPptx.mergeSources(rs.items.map((x) => x.source));
    const caja = (cls, b, text) => sl.append(el("div", { class: `sl-t ${cls}`, style: `left:${px(b[0])};top:${px(b[1])};width:${px(b[2])};height:${px(b[3])}`, text }));
    const T = st.layout.textos;
    caja("sl-title", T.title, rs.title || (rs.items[0] && rs.items[0].slide_title) || "");
    if (subtitle) caja("sl-sub", T.subtitle, subtitle);
    if (key) caja("sl-key", T.key_message, key);
    // nota larga (p.ej. empleo): caja más alta, párrafos con **negrita**, y los gráficos más bajos
    const fl = ValtinPptx.fuenteLayout(source, st);
    if (fl || /\n|\*\*/.test(source)) {
      const b = fl ? fl.caja : T.source;
      sl.append(el("div", { class: "sl-t sl-src sl-nota", style: `left:${px(b[0])};top:${px(b[1])};width:${px(b[2])};height:${px(b[3])}` },
        source.split("\n").map((l) => el("p", {}, ValtinPptx.runsNota(l).map((r) => (r.b ? el("b", { text: r.t }) : document.createTextNode(r.t)))))));
    } else caja("sl-src", T.source, source);

    const f = st.layout.frame;
    const top = f.top + (subtitle ? st.layout.subtitle_shift : 0);
    const tabla = rs.items.length === 1 && rs.items[0].kind === "table" ? rs.items[0] : null;
    const defs = [];
    let tablaLista = false;
    if (tabla && tabla.template && state.bundle.templates.tables[tabla.template]) {
      // la misma tabla del PowerPoint (plantilla original, misma caja y posición), dibujada a escala
      try {
        const t = tablaPlantilla(ValtinPptx.tablaXml(tabla, state.bundle.templates, top, rs.boxes ? rs.boxes[0] : null), k);
        sl.append(el("div", { class: "sl-tpl", style: `left:${px(t.x)};top:${px(t.y)};width:${px(t.cx)}` }, t.table));
        tablaLista = true;
      } catch (e) { console.warn("tabla de plantilla", e); }
    }
    if (tablaLista) {
      /* dibujada arriba */
    } else if (tabla) {
      const box = el("div", { class: "sl-table", style: `left:${px(f.left)};top:${px(top)};width:${px(f.right - f.left)}` });
      const numeric = (v) => /^[-+]?[\d.,]+$/.test(String(v || ""));
      const filas = tableRows(tabla).map((r) => r.section
        ? el("tr", { class: "section" }, el("td", { colspan: tabla.columns.length, text: r.section }))
        : el("tr", { class: r.bold ? "bold" : null }, r.cells.map((v, i) => el("td", { class: numeric(v) && i > 0 ? "num" : null, style: r.colors && r.colors[i] ? `color:#${r.colors[i]}` : null, text: v }))));
      box.append(el("table", {}, [el("thead", {}, el("tr", {}, tabla.columns.map((c) => el("th", { text: c })))), el("tbody", {}, filas)]));
      sl.append(box);
    } else if (rs.items.length) {
      ((rs.boxes && rs.boxes.map(ValtinPptx.sinAsomarMarca)) || ValtinPptx.boxes(rs.items.length, top, st, fl && fl.bottom)).forEach((b, i) => {
        const caja = [Math.round(b[0] * k * 10) / 10, Math.round(b[1] * k * 10) / 10, Math.round(b[2] * k), Math.round(b[3] * k)];
        if (rs.items[i].kind === "table") {  // tabla junto a gráficos: en su caja, como en el PowerPoint
          try {
            const t = tablaPlantilla(ValtinPptx.tablaXml(rs.items[i], state.bundle.templates, top, b, { centrar: !rs.boxes }), k);
            sl.append(el("div", { class: "sl-tpl", style: `left:${px(t.x)};top:${px(t.y)};width:${px(t.cx)}` }, t.table));
          } catch (e) { console.warn("tabla de plantilla", e); }
          return;
        }
        defs.push({ caja, clase: "sl-box", config: (dpr) => chartConfig(rs.items[i], { slide: true, dpr, anchoPx: caja[2] }) });
      });
    }
    for (const pic of rs.pictures) {
      const ley0 = (state.bundle.templates.leyendas || {})[pic.media];
      const ley = ley0 && ValtinPptx.leyendaFx(ley0, rs.items);
      if (ley) {  // leyenda nativa, igual que en el PowerPoint
        const [bx, by, bw, bh] = pic.box, paso = bw / ley.length;
        ley.forEach((it, i) => {
          const x0 = bx + i * paso, largo = Math.round(bw * 0.063 * k), sep = bw * 0.009;
          const svg = document.createElementNS("http://www.w3.org/2000/svg", "svg");
          svg.setAttribute("width", largo);
          svg.setAttribute("height", 4);
          const dash = it.dash && it.dash !== "solid" ? ' stroke-dasharray="4 3"' : "";
          svg.innerHTML = `<line x1="1" y1="2" x2="${largo - 1}" y2="2" stroke="#${it.color}" stroke-width="2.25" stroke-linecap="round"${dash}/>`;
          sl.append(el("div", { class: "sl-ley", style: `left:${px(x0)};top:${px(by)};width:${px(paso)};height:${px(bh)}` },
            [svg, el("span", { text: it.texto, style: `margin-left:${px(sep)}` })]));
        });
        continue;
      }
      const src = (state.bundle.templates.media || {})[pic.media];
      if (src) sl.append(el("img", { src, alt: pic.name || "", style: `position:absolute;left:${px(pic.box[0])};top:${px(pic.box[1])};width:${px(pic.box[2])};height:${px(pic.box[3])}` }));
    }
    ajustar(wrap, sl, 960, capaGraficos(wrap, defs, sink));
  }

  /* ---------------------------------------------------------------- organizador de láminas
   * Cada lámina es una fila: miniatura + fichas de sus gráficos. Las fichas se arrastran
   * (mouse o dedo) a otra posición, a otra lámina o a un espacio entre láminas (lámina
   * nueva); las láminas se arrastran por su asa. Con teclado: flechas sobre una ficha.
   * Los textos (títulos, subtítulos, fuente) se editan aparte con el botón "Textos". */
  const nombreDe = (id) => (def(id) || { nombre: id }).nombre;

  function renderDeck() {
    const d = state.deck;
    state.slideCharts.forEach((c) => c.destroy());
    state.slideCharts = [];
    d.activa = Math.max(0, Math.min(d.activa || 0, d.slides.length - 1));
    $("deck-name").value = d.file_name || "";
    $("deck-name").placeholder = nombrePorDefecto();
    $("per-slide").replaceChildren(...segmented(d.per_slide || 2, (n) => { d.per_slide = n; saveDeck(); renderDeck(); }, "Gráficos por lámina nueva").childNodes);
    const n = d.slides.reduce((a, s) => a + s.items.length, 0);
    $("deck-count").textContent = d.slides.length ? `${d.slides.length} lámina(s) · ${n} gráfico(s)` : "";
    $("deck-empty").hidden = d.slides.length > 0;
    $("btn-ver").disabled = !d.slides.length;
    $("n-pres").textContent = d.slides.length ? `(${d.slides.length})` : "";
    const filas = [hueco(0)];
    d.slides.forEach((s, si) => { filas.push(filaLamina(s, si), hueco(si + 1)); });
    $("slides").replaceChildren(...filas);
    if (state.foco) {  // la ficha movida con el teclado conserva el foco
      const t = document.querySelector(`.org-tile[data-key="${state.foco}"]`);
      if (t) t.focus();
      state.foco = null;
    }
  }

  /** Espacio entre láminas: durante un arrastre, soltar aquí crea una lámina nueva. */
  function hueco(pos) {
    return el("div", { class: "org-gap", "data-gap": pos }, el("span", { text: "Soltar aquí: lámina nueva" }));
  }

  function filaLamina(s, si) {
    const d = state.deck;
    const specs = s.items.map(itemSpec);
    const thumb = el("div", { class: "org-thumb", title: "Así queda la lámina" });
    const abierta = state.editando === s;
    const titulo = s.title || (specs[0] && specs[0].slide_title) || "Sin título";
    const tiles = el("div", { class: "org-tiles" }, s.items.map((it, ii) => ficha(s, si, it, ii, specs[ii])));
    const head = el("div", { class: "org-head" }, [
      el("span", { class: "org-handle", title: "Arrastra para mover la lámina", "aria-hidden": "true", text: "⠿" }),
      el("b", { class: "org-num", text: String(si + 1) }),
      el("span", { class: "org-title", text: titulo, title: titulo }),
      s.grupo ? el("span", { class: "org-tag", text: "sección", title: "Viene de una sección agrupada (disposición original)" }) : null,
      el("span", { class: "org-actions" }, [
        el("button", { class: "icon", type: "button", title: "Subir lámina", "aria-label": `Subir lámina ${si + 1}`, text: "↑", onclick: () => { if (move(d.slides, si, -1)) { d.activa = si - 1; saveDeck(); renderDeck(); } } }),
        el("button", { class: "icon", type: "button", title: "Bajar lámina", "aria-label": `Bajar lámina ${si + 1}`, text: "↓", onclick: () => { if (move(d.slides, si, 1)) { d.activa = si + 1; saveDeck(); renderDeck(); } } }),
        el("button", { class: "btn ghost small", type: "button", text: abierta ? "Cerrar" : "Textos", "aria-expanded": abierta ? "true" : "false",
          title: "Título de la lámina, títulos de los gráficos, mensaje clave y fuente",
          onclick: () => { state.editando = abierta ? null : s; renderDeck(); } }),
        el("button", { class: "icon", type: "button", title: "Eliminar lámina", "aria-label": `Eliminar lámina ${si + 1}`, text: "✕", onclick: () => { d.slides.splice(si, 1); saveDeck(); renderDeck(); } }),
      ]),
    ]);
    const fila = el("div", { class: "org-slide" + (si === d.activa ? " activa" : ""), "data-si": si }, [
      head,
      el("div", { class: "org-body" }, [thumb, tiles]),
      abierta ? editorTextos(s, specs, thumb) : null,
    ]);
    fila.addEventListener("click", (e) => {
      if (d.activa === si || e.target.closest("input,button,summary,.org-tile")) return;
      d.activa = si;
      saveDeck();
      document.querySelectorAll(".org-slide").forEach((x) => x.classList.toggle("activa", x === fila));
    });
    head.querySelector(".org-handle").addEventListener("pointerdown", (e) => arrastrar(e, { tipo: "lamina", si }));
    requestAnimationFrame(() => renderSlide(thumb, s, state.slideCharts));
    return fila;
  }

  function ficha(s, si, it, ii, sp) {
    const pdesc = paramSummary(it.chart_id, it.params);
    const nombre = nombreDe(it.chart_id);
    it._k = it._k || Math.random().toString(36).slice(2, 9);  // identifica la ficha entre renders
    const t = el("div", {
      class: "org-tile" + (sp.kind === "table" ? " tabla" : ""), tabindex: "0", role: "button", "data-key": it._k,
      "aria-label": `${nombre}${pdesc ? ` (${pdesc})` : ""}, gráfico ${ii + 1} de la lámina ${si + 1}. Flechas para moverlo, Supr para quitarlo.`,
      title: "Arrastra para moverlo a otra posición, a otra lámina o entre láminas",
    }, [
      el("span", { class: "org-grip", "aria-hidden": "true", text: "⠿" }),
      el("span", { class: "org-name" }, [el("span", { text: nombre }), pdesc ? el("small", { text: pdesc }) : null]),
      el("button", { class: "icon org-x", type: "button", title: "Quitar de la presentación", "aria-label": `Quitar ${nombre}`, text: "✕",
        onclick: (e) => { e.stopPropagation(); quitarItem(si, ii); } }),
    ]);
    t.addEventListener("pointerdown", (e) => { if (!e.target.closest("button")) arrastrar(e, { tipo: "item", si, ii }); });
    t.addEventListener("keydown", (e) => {
      const delta = { ArrowLeft: -1, ArrowUp: -1, ArrowRight: 1, ArrowDown: 1 }[e.key];
      if (delta) { e.preventDefault(); state.foco = it._k; moveItem(si, ii, delta); }
      else if (e.key === "Delete" || e.key === "Backspace") { e.preventDefault(); quitarItem(si, ii); }
    });
    return t;
  }

  function quitarItem(si, ii) {
    const d = state.deck;
    const s = d.slides[si];
    s.items.splice(ii, 1);
    delete s.boxes; delete s.pictures;
    if (!s.items.length) d.slides.splice(si, 1);
    saveDeck();
    renderDeck();
  }

  /** Textos de una lámina (segundo plano): título, títulos de los gráficos, mensaje y fuente. */
  function editorTextos(s, specs, thumb) {
    const repintar = debounce(() => {
      const viejos = state.slideCharts.filter((c) => thumb.contains(c.canvas));
      viejos.forEach((c) => c.destroy());
      state.slideCharts = state.slideCharts.filter((c) => !viejos.includes(c));
      thumb.replaceChildren();
      renderSlide(thumb, s, state.slideCharts);
      const t = thumb.closest(".org-slide").querySelector(".org-title");
      if (t) t.textContent = s.title || (specs[0] && specs[0].slide_title) || "Sin título";
    }, 250);
    return el("div", { class: "org-editor" }, [
      textInput(s, "title", specs[0] && specs[0].slide_title ? specs[0].slide_title : "Título de la lámina", "Título de la lámina", repintar),
      ...s.items.map((it, ii) => {
        const sp = specs[ii];
        const campos = [textInput(it, "title", sp.title || "Título del gráfico", `Gráfico ${ii + 1}: ${nombreDe(it.chart_id)}`, repintar)];
        if (sp.kind !== "table") campos.push(textInput(it, "subtitle", sp.subtitle || "Subtítulo / unidad", null, repintar));
        return el("div", { class: "org-ed-item" }, campos);
      }),
      textInput(s, "subtitle", "(opcional) bajo el título", "Subtítulo de la lámina", repintar),
      textInput(s, "key_message", "(opcional) texto dentro del círculo azul", "Mensaje clave", repintar),
      textInput(s, "source", (fuenteAgrupada(s, specs) || ValtinPptx.mergeSources(specs.map((x) => x.source)) || "Fuente").replace(/\*\*/g, "").replace(/\s*\n+\s*/g, " "), "Fuente / nota al pie", repintar),
    ]);
  }

  /* ---- arrastrar y soltar con eventos de puntero (mouse, lápiz y dedo; también Safari en iPad) */
  function arrastrar(e, src) {
    if (e.button !== undefined && e.button !== 0) return;
    const origen = e.currentTarget;
    const x0 = e.clientX, y0 = e.clientY;
    let fantasma = null, destino = null, marcado = null;
    const cont = $("slides");
    const scroller = cont.closest(".deck");
    let auto = null;
    const marcar = (nodo, clase) => {
      if (marcado) marcado.n.classList.remove(marcado.c);
      marcado = nodo ? { n: nodo, c: clase } : null;
      if (nodo) nodo.classList.add(clase);
    };
    const buscar = (x, y) => {
      const bajo = document.elementFromPoint(x, y);
      if (!bajo || !cont.contains(bajo)) return null;
      const gap = bajo.closest(".org-gap");
      if (gap) return { gap: +gap.dataset.gap, nodo: gap, clase: "sobre" };
      const fila = bajo.closest(".org-slide");
      if (!fila) return null;
      const si = +fila.dataset.si;
      if (src.tipo === "lamina") {
        const r = fila.getBoundingClientRect();
        const antes = y < r.top + r.height / 2;
        return { gap: antes ? si : si + 1, nodo: fila, clase: antes ? "antes" : "despues" };
      }
      const tile = bajo.closest(".org-tile");
      if (tile && tile !== origen) {
        const tiles = Array.from(fila.querySelectorAll(".org-tile"));
        const ii = tiles.indexOf(tile);
        const r = tile.getBoundingClientRect();
        const antes = x < r.left + r.width / 2;
        return { si, ii: antes ? ii : ii + 1, nodo: tile, clase: antes ? "antes" : "despues" };
      }
      return { si, ii: Infinity, nodo: fila, clase: "dentro" };
    };
    const mover = (ev) => {
      if (!fantasma) {
        if (Math.hypot(ev.clientX - x0, ev.clientY - y0) < 6) return;
        const caja = (src.tipo === "lamina" ? origen.closest(".org-slide") : origen).getBoundingClientRect();
        fantasma = el("div", { class: "org-ghost", text: src.tipo === "lamina" ? `Lámina ${src.si + 1}` : origen.querySelector(".org-name span").textContent });
        fantasma.style.width = `${Math.min(caja.width, 260)}px`;
        document.body.append(fantasma);
        cont.classList.add("arrastrando");
        (src.tipo === "lamina" ? origen.closest(".org-slide") : origen).classList.add("origen");
      }
      ev.preventDefault();
      fantasma.style.transform = `translate(${ev.clientX + 8}px, ${ev.clientY + 8}px)`;
      destino = buscar(ev.clientX, ev.clientY);
      marcar(destino && destino.nodo, destino && destino.clase);
      // desplazamiento automático cerca de los bordes del panel (o de la ventana)
      clearInterval(auto);
      const caja = scroller && scroller.scrollHeight > scroller.clientHeight ? scroller.getBoundingClientRect() : { top: 0, bottom: window.innerHeight };
      const paso = ev.clientY < caja.top + 50 ? -14 : ev.clientY > caja.bottom - 50 ? 14 : 0;
      if (paso) auto = setInterval(() => { if (scroller && scroller.scrollHeight > scroller.clientHeight) scroller.scrollTop += paso; else window.scrollBy(0, paso); }, 16);
    };
    const fin = () => {
      window.removeEventListener("pointermove", mover);
      window.removeEventListener("pointerup", fin);
      window.removeEventListener("pointercancel", cancelar);
      clearInterval(auto);
      if (!fantasma) return;
      fantasma.remove();
      cont.classList.remove("arrastrando");
      marcar(null);
      if (destino) soltar(src, destino); else renderDeck();
    };
    const cancelar = () => { destino = null; fin(); };
    window.addEventListener("pointermove", mover, { passive: false });
    window.addEventListener("pointerup", fin);
    window.addEventListener("pointercancel", cancelar);
  }

  function soltar(src, dst) {
    const d = state.deck;
    if (src.tipo === "lamina") {
      const s = d.slides[src.si];
      const ref = d.slides[dst.gap] || null;  // la lámina antes de la cual queda
      if (ref === s) return renderDeck();
      d.slides.splice(src.si, 1);
      const pos = ref ? d.slides.indexOf(ref) : d.slides.length;
      d.slides.splice(pos, 0, s);
      d.activa = pos;
      saveDeck();
      return renderDeck();
    }
    const desde = d.slides[src.si];
    const it = desde.items[src.ii];
    const tabla = isTable(it.chart_id);
    if (dst.gap !== undefined) {
      const ref = d.slides[dst.gap] || null;
      if (desde.items.length === 1 && (ref === desde || d.slides[dst.gap - 1] === desde)) return renderDeck();  // ya está sola ahí
      desde.items.splice(src.ii, 1);
      if (desde.items.length) { delete desde.boxes; delete desde.pictures; }
      const nueva = newSlide([it], tabla ? 1 : d.per_slide);
      const pos = ref ? d.slides.indexOf(ref) : d.slides.length;
      d.slides.splice(pos, 0, nueva);
      if (!desde.items.length) d.slides.splice(d.slides.indexOf(desde), 1);
      d.activa = d.slides.indexOf(nueva);
      saveDeck();
      return renderDeck();
    }
    const hacia = d.slides[dst.si];
    if (hacia !== desde) {
      if (hacia.items.length >= MAX_POR_LAMINA) { toast(`Una lámina admite hasta ${MAX_POR_LAMINA} gráficos.`, true); return renderDeck(); }
    }
    let ii = Math.min(dst.ii, hacia.items.length);
    desde.items.splice(src.ii, 1);
    if (hacia === desde && src.ii < ii) ii -= 1;
    if (hacia === desde && ii === src.ii) { desde.items.splice(src.ii, 0, it); return renderDeck(); }
    hacia.items.splice(ii, 0, it);
    hacia.cap = Math.max(capDe(hacia), hacia.items.length);
    delete hacia.boxes; delete hacia.pictures;   // cambió la disposición
    if (desde !== hacia) { delete desde.boxes; delete desde.pictures; }
    if (!desde.items.length) d.slides.splice(d.slides.indexOf(desde), 1);
    d.activa = d.slides.indexOf(hacia);
    saveDeck();
    renderDeck();
  }

  function moveItem(si, ii, delta) {
    const slides = state.deck.slides;
    const s = slides[si];
    const j = ii + delta;
    if (j >= 0 && j < s.items.length) move(s.items, ii, delta);
    else {
      const ti = si + (delta < 0 ? -1 : 1);
      if (ti < 0 || ti >= slides.length) return;
      const [it] = s.items.splice(ii, 1);
      if (slides[ti].items.length >= MAX_POR_LAMINA) {
        s.items.splice(ii, 0, it);
        toast(`Una lámina admite hasta ${MAX_POR_LAMINA} gráficos.`, true);
        return;
      }
      if (delta < 0) slides[ti].items.push(it); else slides[ti].items.unshift(it);
      slides[ti].cap = Math.max(capDe(slides[ti]), slides[ti].items.length);
      delete slides[ti].boxes; delete slides[ti].pictures;
      state.deck.activa = ti;
      if (!s.items.length) { slides.splice(si, 1); if (ti > si) state.deck.activa = ti - 1; }
    }
    delete s.boxes; delete s.pictures;
    saveDeck();
    renderDeck();
  }

  /* ---------------------------------------------------------------- vistas: gráficos | presentación | informe */
  function setVista(v) {
    state.vista = v;
    document.querySelectorAll(".vista").forEach((b) => b.setAttribute("aria-selected", b.dataset.vista === v ? "true" : "false"));
    $("vista-graficos").hidden = v !== "graficos";
    $("vista-pres").hidden = v !== "pres";
    $("vista-inf").hidden = v !== "inf";
    state.viewerCharts.forEach((c) => c.destroy());
    state.viewerCharts = [];
    state.infCharts.forEach((c) => c.destroy());
    state.infCharts = [];
    $("viewer-list").replaceChildren();
    $("inf-pages").replaceChildren();
    if (v === "pres") renderVistaPres();
    if (v === "inf") renderVistaInforme();
    window.scrollTo(0, 0);
  }

  function renderVistaPres() {
    const d = state.deck;
    $("vp-title").textContent = (d.file_name || "").trim() || nombrePorDefecto();
    $("vp-sub").textContent = d.slides.length ? `${d.slides.length} lámina(s), tal como saldrán en PowerPoint` : "";
    const list = $("viewer-list");
    list.replaceChildren();
    if (!d.slides.length) {
      list.append(el("p", { class: "preview-empty", text: "La presentación está vacía: agrega gráficos desde la vista Gráficos con \"Agregar\" o \"+ Nueva lámina\"." }));
      return;
    }
    d.slides.forEach((s, i) => {
      const host = el("div", {}, el("div", { class: "sl-num", text: `Lámina ${i + 1}` }));
      list.append(host);
      renderSlide(host, s, state.viewerCharts);
    });
  }

  function setDoc(doc) {
    state.doc = doc;
    savePref("valtin.doc", doc);
    document.querySelectorAll(".doc-switch button").forEach((b) => b.setAttribute("aria-pressed", b.dataset.doc === doc ? "true" : "false"));
    $("panel-pres").hidden = doc !== "pres";
    $("panel-inf").hidden = doc !== "inf";
  }

  /* ---------------------------------------------------------------- Informe de Inflación */
  function emptyInforme() { return { file_name: "", titulo: "", bloques: [] }; }
  function loadInforme() {
    try {
      const d = JSON.parse(localStorage.getItem("valtin.informe") || "null");
      if (d && Array.isArray(d.bloques)) return d;
    } catch (_) { /* almacenamiento no disponible */ }
    return emptyInforme();
  }
  function saveInforme() { savePref("valtin.informe", JSON.stringify(state.informe)); }
  const uid = () => Math.random().toString(36).slice(2, 10);
  const tituloInforme = () => (state.informe.titulo || "").trim() || state.bundle.informe_titulo || "Inflación";
  const archivoInforme = () => ((state.informe.file_name || "").trim() || `Reporte ${tituloInforme()}`).replace(/\.pptx$/i, "").replace(/[\\/:*?"<>|]+/g, "-") + ".pptx";

  function addToInforme(id) {
    state.informe.bloques.push({ uid: uid(), chart_id: id, params: { ...(state.params[id] || {}) }, titulo: "",
      parrafo: { texto: null, incluir: false }, resumen: { texto: null, incluir: false } });
    saveInforme();
    setDoc("inf");
    renderInformePanel();
    const r = resolverInforme();
    const ult = r.items[r.items.length - 1];
    toast(`Agregado al informe como ${ult && ult.ref ? ult.ref.replace(/[()]/g, "") : "objeto"}. Su párrafo propuesto está en el panel: "Incorporar párrafo" lo agrega al texto.`);
  }

  /** Bloques con su spec, numeración (Figura / Tabla) y textos finales. */
  const esPM = (b) => b.seccion === "pm";
  function resolverInforme() {
    let nf_ = 0, nt = 0;
    // la sección "Política Monetaria" es la última página: sus figuras se numeran después
    const orden = state.informe.bloques.filter((b) => !esPM(b)).concat(state.informe.bloques.filter(esPM));
    const items = orden.map((b) => {
      if (b.libre) return { b, spec: null, ref: "", rotulo: "", pm: esPM(b) };
      let spec;
      try { spec = clone(specFor(b.chart_id, b.params)); } catch (e) { return { b, spec: null, error: e.message, ref: "", rotulo: "", pm: esPM(b) }; }
      spec.id = b.chart_id;
      spec.nombre = def(b.chart_id).nombre;
      const tabla = spec.kind === "table";
      const n = tabla ? ++nt : ++nf_;
      const titulo = (b.titulo || "").trim() || spec.titulo_informe || [spec.title, spec.subtitle].filter(Boolean).join(" ");
      return { b, spec, tabla, n, ref: tabla ? `(Tabla ${n})` : `(Figura ${n})`, rotulo: `${tabla ? "Tabla" : "Fig."} ${n}: ${titulo}`, pm: esPM(b) };
    });
    const propuesta = (it, k) => (it.spec && it.spec.informe ? it.spec.informe[k] : "") || "";
    const textoDe = (it, k) => (it.b[k].texto !== null && it.b[k].texto !== undefined ? it.b[k].texto : propuesta(it, k));
    const parrafosDe = (pm) => items.filter((it) => it.pm === pm && it.b.parrafo.incluir && textoDe(it, "parrafo").trim())
      .map((it) => textoDe(it, "parrafo").replace(/\s*\{ref\}/g, it.ref ? " " + it.ref : "").trim());
    const resumen = items.filter((it) => it.b.resumen.incluir && textoDe(it, "resumen").trim())
      .map((it) => textoDe(it, "resumen").replace(/\s*\{ref\}/g, "").trim());
    return { items, parrafos: parrafosDe(false), parrafosPM: parrafosDe(true), resumen, propuesta, textoDe };
  }

  /* -- medición del texto con la tipografía del informe (Inter 9,5 pt), igual que en la vista previa -- */
  function parrafoHtml(markup, vineta) {
    const p = el("p");
    if (vineta) p.append(el("span", { class: "vin", text: "✓" }));
    for (const r of ValtinPptx.runsDe(markup)) {
      let n = document.createTextNode(r.t);
      if (r.i) n = el("i", {}, n);
      if (r.b) n = el("b", {}, n);
      p.append(n);
    }
    return p;
  }
  const EMU_PX = 9525;
  function altoTexto(parrafos, anchoEmu, vinetas, escala) {
    if (!state.med) { state.med = el("div", { class: "inf-txt inf-med", "aria-hidden": "true" }); document.body.append(state.med); }
    const m = state.med;
    m.style.width = `${(anchoEmu - 2 * 91440) / EMU_PX}px`;
    m.style.setProperty("--k", String(escala || 1));
    m.replaceChildren(...parrafos.map((x) => parrafoHtml(x, vinetas)));
    return m.scrollHeight * EMU_PX;
  }
  const cabeTexto = (parrafos, caja, vinetas, escala) => altoTexto(parrafos, caja[2], vinetas, escala) <= (caja[3] - 2 * 45720) * 0.97;

  /** Texto que debe caber en un recuadro fijo (resumen de la página 1, columna de Política Monetaria):
   *  primero se alarga el recuadro hasta `altoMax` (si hay espacio libre debajo) y, si aún no cabe,
   *  se achica la letra y el espacio entre párrafos (hasta 80%). La vista previa y el PowerPoint
   *  usan la misma caja y escala, así el texto nunca queda cortado. */
  const ESCALA_MIN = 0.8;
  function ajustarTexto(parrafos, caja, vinetas, altoMax) {
    if (cabeTexto(parrafos, caja, vinetas)) return { caja, escala: 1, cabe: true };
    const c = altoMax && altoMax > caja[3] ? [caja[0], caja[1], caja[2], altoMax] : caja;
    if (c !== caja && cabeTexto(parrafos, c, vinetas)) {
      const justo = Math.ceil(altoTexto(parrafos, caja[2], vinetas) / 0.97) + 2 * 45720 + 1;
      return { caja: [caja[0], caja[1], caja[2], Math.min(altoMax, Math.max(caja[3], justo))], escala: 1, cabe: true };
    }
    for (let k = 98; k >= ESCALA_MIN * 100; k -= 2) {
      if (cabeTexto(parrafos, c, vinetas, k / 100)) return { caja: c, escala: k / 100, cabe: true };
    }
    return { caja: c, escala: ESCALA_MIN, cabe: false };
  }

  /** Página B cuyo texto no cabe en la columna izquierda: la columna se alarga hacia abajo (mismo ancho)
   *  con los párrafos siguientes que quepan, y la tarjeta azul, el ícono ▶ y la figura de abajo bajan
   *  juntos lo necesario (se acorta el margen de la tarjeta sobre la figura y la figura se achica hasta
   *  fig_min de su alto; su borde inferior no se mueve; la tarjeta y el ícono se dibujan
   *  en la lámina, sobre el layout "sin tarjeta"). Si no cabe ningún párrafo más, no cambia nada. */
  function continuarB(pg, cola, I) {
    const B = I.B, col = B.texto, fig = B.objetos[1], ico = B.icono, card = B.tarjeta_caja;
    const sep = 60000;  // entre el texto y el ícono
    // al bajar la tarjeta, primero se acorta su margen sobre la figura (hasta fig_margen_sup) y luego se achica la figura
    const holgura = Math.max(0, fig[1] - card[1] - B.fig_margen_sup);
    const maxDy = holgura + Math.floor(fig[3] * (1 - B.fig_min));
    const maxCaja = [col[0], col[1], col[2], ico[1] + maxDy - sep - col[1]];
    const texto = pg.texto.slice();
    let k = 0;
    while (k < cola.length && cabeTexto(texto.concat(cola[k]), maxCaja)) texto.push(cola[k++]);
    if (!k) return;
    // alto justo para el texto (con el mismo margen de seguridad de 3% de cabeTexto)
    const alto = Math.max(col[3], Math.ceil(altoTexto(texto, col[2]) / 0.97) + 2 * 45720);
    const dy = Math.max(0, col[1] + alto + sep - ico[1]);
    pg.texto = texto;
    pg.caja_texto = [col[0], col[1], col[2], alto];
    if (dy) {
      pg.fondo = "B2";
      pg.tarjeta_caja = [card[0], card[1] + dy, card[2], card[3] - dy];
      pg.icono = [ico[0], ico[1] + dy, ico[2], ico[3]];
      const dyFig = Math.max(0, dy - holgura);
      if (dyFig) pg.objetos[1].caja = [fig[0], fig[1] + dyFig, fig[2], fig[3] - dyFig];
    }
    cola.splice(0, k);
  }

  /** Páginas del informe: A (resumen + 2 objetos + texto), B (texto + 2 objetos), C (1 objeto o sólo texto)
   *  y, al final, PM ("Política Monetaria", si la sección tiene texto o gráficos). */
  function paginarInforme() {
    const I = STYLE().informe;
    const r = resolverInforme();
    const objetos = r.items.filter((it) => it.spec && !it.pm);
    const avisos = [];
    const obj = (it, caja, tarjeta) => ({ spec: it.spec, caja, tarjeta: !!tarjeta, rotulo: it.rotulo });
    const A = { tipo: "A", resumen: r.resumen, texto: [], objetos: [] };
    if (r.resumen.length) {
      // el resumen puede bajar hasta 150.000 EMU sobre las figuras (o el texto) de la página 1
      const aj = ajustarTexto(r.resumen, I.A.resumen, true, I.A.objetos[0][1] - 150000 - I.A.resumen[1]);
      A.caja_resumen = aj.caja;
      A.escala_resumen = aj.escala;
      A.resumen_cabe = aj.cabe;
      if (!aj.cabe) avisos.push("El resumen no cabe en su recuadro de la página 1 ni con letra más chica: acorta o quita alguna viñeta.");
    }
    if (objetos.length >= 2) A.objetos = [obj(objetos[0], I.A.objetos[0]), obj(objetos[1], I.A.objetos[1])];
    else if (objetos.length === 1) A.objetos = [obj(objetos[0], I.A.objeto_ancho)];
    A.caja_texto = objetos.length ? I.A.texto : I.A.texto_sin_objetos;
    const paginas = [A];
    let resto = objetos.slice(2);
    while (resto.length >= 2) {
      paginas.push({ tipo: "B", texto: [], caja_texto: I.B.texto, objetos: [obj(resto[0], I.B.objetos[0]), obj(resto[1], I.B.objetos[1], true)] });
      resto = resto.slice(2);
    }
    if (resto.length) paginas.push({ tipo: "C", texto: [], caja_texto: I.C.texto, objetos: [obj(resto[0], I.C.objetos[0])] });
    // el texto corre de una página a la siguiente; lo que no cabe va a páginas de sólo texto
    const cola = r.parrafos.slice();
    for (const pg of paginas) {
      while (cola.length && cabeTexto(pg.texto.concat(cola[0]), pg.caja_texto)) pg.texto.push(cola.shift());
      if (pg.tipo === "B" && cola.length) continuarB(pg, cola, I);
    }
    // página con un solo objeto y sin texto: el objeto sube bajo el título
    for (const pg of paginas) {
      if (pg.tipo === "C" && !pg.texto.length && pg.objetos.length && !cola.length) {
        const c = I.C.objetos[0];
        pg.objetos[0].caja = [c[0], I.C.texto[1] + 300000, c[2], c[3]];
      }
    }
    while (cola.length) {
      const pg = { tipo: "C", texto: [cola.shift()], caja_texto: I.C.texto_sin_objetos, objetos: [] };
      while (cola.length && cabeTexto(pg.texto.concat(cola[0]), pg.caja_texto)) pg.texto.push(cola.shift());
      paginas.push(pg);
    }
    // última página: Política Monetaria (texto a la izquierda; a la derecha la foto o hasta 2 gráficos)
    const objPM = r.items.filter((it) => it.spec && it.pm);
    if (r.parrafosPM.length || objPM.length) {
      const n = Math.min(objPM.length, 2);
      const pm = { tipo: "PM", texto: r.parrafosPM, caja_texto: I.PM.texto,
        objetos: n ? objPM.slice(0, n).map((it, k) => obj(it, I.PM.objetos[n - 1][k])) : [],
        imagen: n ? null : "politica_monetaria" };
      paginas.push(pm);
      if (objPM.length > 2) avisos.push("La página de Política Monetaria admite hasta 2 gráficos: los demás no se incluyen.");
      if (pm.texto.length) {
        const aj = ajustarTexto(pm.texto, pm.caja_texto, false);
        pm.escala_texto = aj.escala;
        pm.texto_cabe = aj.cabe;
        if (!aj.cabe) avisos.push("El texto de Política Monetaria no cabe en su columna ni con letra más chica: acórtalo o quita algún párrafo.");
      }
    }
    for (const pg of paginas) {
      if (pg.tipo !== "PM" && pg.texto.length === 1 && !cabeTexto(pg.texto, pg.caja_texto)) avisos.push("Hay un párrafo más largo que el espacio de su página: conviene dividirlo.");
    }
    const errores = r.items.filter((it) => it.error);
    if (errores.length) avisos.push(`${errores.length} gráfico(s) del informe no tienen datos con sus parámetros y no se incluyen.`);
    return { paginas, avisos, r };
  }

  function estiloGrafico(spec, tarjeta) {
    const I = STYLE().informe, T = state.bundle.templates.informe;
    const propio = spec.template_informe && T.chart_style[spec.template_informe];
    const base = propio ? { ...propio } : { sz: 10, titulo_sz: 12, color: "000000", titulo_color: "000000", tarjeta: false };
    if (tarjeta && !base.tarjeta) { base.color = I.colores.texto_tarjeta; base.titulo_color = I.colores.texto_tarjeta; }
    if (!tarjeta && base.tarjeta) { base.color = I.colores.texto_grafico; base.titulo_color = I.colores.texto_grafico; }
    base.tarjeta = tarjeta;
    if (I.grafico) { base.sz = I.grafico.sz; base.titulo_sz = I.grafico.titulo_sz; }  // misma tipografía en todas las figuras
    return base;
  }

  function tablaInforme(box, spec, rotulo) {
    const T = state.bundle.templates.informe;
    const st = spec.template_informe && T.table_style[spec.template_informe];
    if (!st || !Array.isArray(spec.cells)) {
      const t = el("table", {}, [el("tr", {}, spec.columns.map((c) => el("td", { text: c, style: "background:#06269b;color:#e8edf2;font-weight:700" }))),
        ...spec.rows.map((r) => el("tr", {}, r.map((v) => el("td", { text: v }))))]);
      box.append(t);
      return;
    }
    const total = st.columnas.reduce((a, b) => a + b, 0);
    const alto = st.filas.slice(0, spec.cells.length).reduce((a, f) => a + f.h, 0);
    const k = Math.min(1, (+box.dataset.h || alto) / alto);
    const cols = el("colgroup", {}, st.columnas.map((w) => el("col", { style: `width:${(w / total) * 100}%` })));
    const filas = spec.cells.map((row, i) => {
      const f = st.filas[Math.min(i, st.filas.length - 1)];
      const style = `background:#${f.fill || "e8edf2"};color:#${f.color || "2b587a"};font-weight:${f.bold ? 700 : 400};height:${(f.h * k) / EMU_PX}px;font-size:${(f.sz * 4) / 3}px`;
      if (i === 0) return el("tr", {}, el("td", { colspan: row.length, style, text: rotulo }));
      return el("tr", {}, row.map((v, j) => el("td", { class: j ? "num" : null, style, text: v === null ? "" : v })));
    });
    box.append(el("table", {}, [cols, el("tbody", {}, filas)]));
  }

  function renderPagina(host, pg, sink) {
    const I = STYLE().informe, T = state.bundle.templates.informe;
    const px = (v) => `${Math.round((v / EMU_PX) * 10) / 10}px`;
    const posi = (b) => `left:${px(b[0])};top:${px(b[1])};width:${px(b[2])};height:${px(b[3])}`;
    const wrap = el("div", { class: "pg-wrap" });
    const fondo = T.fondos[I.fondos[pg.fondo || pg.tipo]];
    const pgEl = el("div", { class: "pg", style: fondo ? `background-image:url(${fondo})` : "" });
    wrap.append(pgEl);
    if (pg.tarjeta_caja) {  // tarjeta azul e ícono ▶ desplazados (página B con texto a todo el ancho)
      const c0 = I.B.tarjeta_caja, radio = (c0[3] * I.B.tarjeta_radio) / 100000;
      pgEl.append(el("div", { style: `${posi(pg.tarjeta_caja)};position:absolute;background:#${I.B.tarjeta_color};border-radius:${px(radio)}` }));
      if (T.icono_b) pgEl.append(el("img", { src: T.icono_b, alt: "", style: `${posi(pg.icono)};position:absolute` }));
    }
    host.append(wrap);
    const defs = [];
    const tit = I[pg.tipo].titulo;
    const sz = pg.tipo === "A" ? I.titulo.sz_A / 100 : 14;
    const [t1, t2] = pg.tipo === "PM" ? I.PM.titulo_texto : [I.titulo.negrita, tituloInforme()];
    pgEl.append(el("div", { class: "pg-t pg-title", style: `${posi(tit)};font-size:${(sz * 4) / 3}px${pg.tipo === "A" ? ";white-space:nowrap" : ""}` },
      [el("b", { text: t1 }), el("span", { text: t2 })]));
    if (pg.imagen) {  // foto recortada a los lados (srcRect) y estirada a la caja, como en PowerPoint
      const c = I.PM.imagen, rc = I.PM.recorte;
      const visible = 1 - (rc.l + rc.r) / 100000;
      const img = el("img", { src: T.imagenes[pg.imagen], alt: "", style: `position:absolute;top:0;height:100%;width:${(100 / visible).toFixed(3)}%;left:${(-(rc.l / 100000) / visible * 100).toFixed(3)}%;max-width:none` });
      pgEl.append(el("div", { class: "pg-img", style: `${posi(c)};position:absolute;overflow:hidden` }, img));
    }
    if (pg.tipo === "A" && pg.resumen.length) {
      const caja = pg.caja_resumen || I.A.resumen;
      const d = el("div", { class: "inf-txt", style: `${posi(caja)};--k:${pg.escala_resumen || 1}` }, pg.resumen.map((x) => parrafoHtml(x, true)));
      pgEl.append(d);
      if (pg.resumen_cabe === false) d.append(el("div", { class: "pg-over", title: "El resumen no cabe" }));
    }
    if (pg.texto.length) {
      const d = el("div", { class: "inf-txt", style: `${posi(pg.caja_texto)};--k:${pg.escala_texto || 1}` }, pg.texto.map((x) => parrafoHtml(x)));
      pgEl.append(d);
      if (pg.texto_cabe === false) d.append(el("div", { class: "pg-over", title: "El texto no cabe" }));
    }
    for (const o of pg.objetos) {
      if (o.spec.kind === "table") {
        const box = el("div", { class: "pg-table", style: posi(o.caja) });
        box.dataset.h = o.caja[3];
        tablaInforme(box, o.spec, o.rotulo);
        pgEl.append(box);
        continue;
      }
      const caja = [Math.round((o.caja[0] / EMU_PX) * 10) / 10, Math.round((o.caja[1] / EMU_PX) * 10) / 10, Math.round(o.caja[2] / EMU_PX), Math.round(o.caja[3] / EMU_PX)];
      const estilo = { ...estiloGrafico(o.spec, o.tarjeta), rotulo: o.rotulo };
      defs.push({ caja, clase: "pg-box", config: (dpr) => chartConfig(o.spec, { inf: estilo, dpr, anchoPx: caja[2] }) });
    }
    ajustar(wrap, pgEl, 720, capaGraficos(wrap, defs, sink));
  }

  function avisosEn(host, avisos) {
    host.replaceChildren(...avisos.map((a) => el("p", { class: "aviso", text: a })));
  }

  function renderPaginasInforme() {
    state.infCharts.forEach((c) => c.destroy());
    state.infCharts = [];
    const host = $("inf-pages");
    host.replaceChildren();
    $("vi-title").textContent = "Reporte " + tituloInforme();
    if (!state.informe.bloques.length) {
      $("vi-sub").textContent = "";
      avisosEn($("vi-avisos"), []);
      host.append(el("p", { class: "preview-empty", text: "El informe está vacío: agrega gráficos desde la vista Gráficos con \"+ Informe\"." }));
      return;
    }
    const { paginas, avisos } = paginarInforme();
    $("vi-sub").textContent = `${paginas.length} página(s) · ${archivoInforme()}`;
    avisosEn($("vi-avisos"), avisos);
    paginas.forEach((pg, i) => {
      const h = el("div", {}, el("div", { class: "sl-num", text: `Página ${i + 1}` }));
      host.append(h);
      renderPagina(h, pg, state.infCharts);
    });
  }

  function renderVistaInforme() {
    renderBloques($("vi-bloques"));
    renderBloques($("vi-bloques-pm"), true);
    $("vi-editor").hidden = !state.informe.bloques.length;
    renderPaginasInforme();
  }

  /**
   * Párrafo propuesto de un gráfico: el texto tal como quedará en el informe y
   * UN botón para incorporarlo o quitarlo. La viñeta del resumen (página 1)
   * acompaña al párrafo salvo que se desmarque; ambos textos se editan en
   * "Editar texto" y "Restaurar propuesta" vuelve a la redacción sugerida.
   */
  // viñeta en el resumen: por defecto sí para los gráficos y no para los párrafos sin gráfico
  const conResumen = (b) => (b.libre ? b.conResumen === true : b.conResumen !== false);
  function propuestaUI(it, r) {
    const b = it.b;
    const on = !!b.parrafo.incluir;
    const final = (k) => r.textoDe(it, k).replace(/\s*\{ref\}/g, k === "parrafo" && it.ref ? " " + it.ref : "").trim();
    const caja = el("div", { class: "prop" + (on ? " on" : "") });
    const vista = el("div", { class: "prop-txt inf-txt" });
    const pintar = () => {
      const t = final("parrafo");
      vista.replaceChildren(t ? parrafoHtml(t) : el("p", { class: "muted", text: "(sin texto)" }));
    };
    pintar();
    const accion = el("button", { class: "btn small " + (on ? "ghost" : "primary"), type: "button",
      text: on ? "Quitar párrafo" : "Incorporar párrafo",
      "aria-pressed": on ? "true" : "false",
      onclick: () => {
        b.parrafo.incluir = !b.parrafo.incluir;
        b.resumen.incluir = b.parrafo.incluir && conResumen(b);
        saveInforme();
        renderInformePanel();
      } });
    const estado = el("span", { class: "estado", text: on ? "✓ Incorporado al informe" : (b.libre ? "Sin incorporar" : "Párrafo propuesto") });
    const acciones = el("div", { class: "prop-acciones" }, [estado, accion]);
    caja.append(acciones, vista);
    {
      const chk = el("input", { type: "checkbox" });
      chk.checked = conResumen(b);
      chk.addEventListener("change", () => {
        b.conResumen = chk.checked;
        b.resumen.incluir = !!b.parrafo.incluir && chk.checked;
        saveInforme();
        if (b.libre) renderInformePanel(); else refrescarInforme();
      });
      caja.append(el("label", { class: "prop-chk" }, [chk, el("span", { text: b.libre ? "Incluir también una viñeta en el resumen (página 1)" : "Incluir también su viñeta en el resumen (página 1)" })]));
    }
    // edición de los textos
    const editor = (k, etiqueta) => {
      const ta = el("textarea", { rows: k === "parrafo" ? 7 : 3, "aria-label": etiqueta });
      ta.value = r.textoDe(it, k);
      const editado = () => b[k].texto !== null && b[k].texto !== undefined && b[k].texto !== r.propuesta(it, k);
      const restaurar = el("button", { class: "btn ghost small", type: "button", text: "Restaurar propuesta", hidden: !editado() || !!b.libre,
        onclick: () => { b[k].texto = null; ta.value = r.propuesta(it, k); restaurar.hidden = true; saveInforme(); pintar(); refrescarInforme(); } });
      ta.addEventListener("input", () => { b[k].texto = ta.value; restaurar.hidden = !editado() || !!b.libre; saveInforme(); pintar(); refrescarInforme(); });
      return el("div", { class: "prop-campo" }, [el("div", { class: "prop-head" }, [el("span", { text: etiqueta }), restaurar]), ta]);
    };
    const campos = [editor("parrafo", "Párrafo")];
    if (!b.libre || conResumen(b)) campos.push(editor("resumen", "Viñeta del resumen"));
    campos.push(el("p", { class: "ayuda", text: "**negrita**, *cursiva*; {ref} se reemplaza por la referencia (Figura N / Tabla N)." }));
    const det = el("details", { class: "prop-edit" }, [el("summary", { text: b.libre ? "Escribir el texto" : "Editar texto" }), ...campos]);
    if (b.libre && !r.textoDe(it, "parrafo").trim()) det.open = true;
    caja.append(det);
    return caja;
  }

  const refrescarInforme = debounce(() => {
    const { paginas, avisos } = paginarInforme();
    avisosEn($("inf-avisos"), avisos);
    $("inf-count").textContent = state.informe.bloques.length ? `${paginas.length} página(s)` : "";
    $("n-inf").textContent = state.informe.bloques.length ? `(${paginas.length} pág.)` : "";
    if (state.vista === "inf") renderPaginasInforme();
  }, 350);

  function renderInformePanel() {
    const inf = state.informe;
    $("inf-titulo").value = inf.titulo || "";
    $("inf-titulo").placeholder = state.bundle.informe_titulo || "";
    $("inf-archivo").value = inf.file_name || "";
    $("inf-archivo").placeholder = `Reporte ${tituloInforme()}`;
    $("inf-empty").hidden = inf.bloques.length > 0;
    if (!inf.bloques.length) { $("inf-count").textContent = ""; $("n-inf").textContent = ""; }
    $("btn-ver-inf").disabled = !inf.bloques.length;
    renderBloques($("inf-bloques"));
    renderBloques($("inf-bloques-pm"), true);
    if (state.vista === "inf") {
      renderBloques($("vi-bloques"));
      renderBloques($("vi-bloques-pm"), true);
      $("vi-editor").hidden = !inf.bloques.length;
    }
    refrescarInforme();
  }

  /** Lista de gráficos del informe con su título y su párrafo propuesto (panel y vista del informe),
   *  de una sección: la de inflación (pm = false) o la de Política Monetaria (última página). */
  function renderBloques(host, pm) {
    const inf = state.informe;
    const r = resolverInforme();
    const mover = (b, d) => {  // sube o baja dentro de su sección
      const idx = inf.bloques.map((x, k) => (esPM(x) === esPM(b) ? k : -1)).filter((k) => k >= 0);
      const p = idx.indexOf(inf.bloques.indexOf(b));
      const q = p + d;
      if (q < 0 || q >= idx.length) return;
      const a = idx[p], c = idx[q];
      [inf.bloques[a], inf.bloques[c]] = [inf.bloques[c], inf.bloques[a]];
      saveInforme();
      renderInformePanel();
    };
    host.replaceChildren(...r.items.filter((it) => it.pm === !!pm).map((it) => {
      const b = it.b;
      const tools = el("span", { class: "slide-tools" }, [
        el("button", { class: "icon", type: "button", title: "Subir", "aria-label": "Subir", text: "↑", onclick: () => mover(b, -1) }),
        el("button", { class: "icon", type: "button", title: "Bajar", "aria-label": "Bajar", text: "↓", onclick: () => mover(b, 1) }),
        el("button", { class: "icon", type: "button", title: "Eliminar del informe (gráfico y texto)", "aria-label": "Eliminar del informe", text: "✕", onclick: () => { inf.bloques.splice(inf.bloques.indexOf(b), 1); saveInforme(); renderInformePanel(); } }),
      ]);
      const pdesc = b.libre ? "" : paramSummary(b.chart_id, b.params);
      const nombre = b.libre ? (it.pm ? "Párrafo de Política Monetaria" : "Párrafo sin gráfico") : `${def(b.chart_id).nombre}${pdesc ? ` (${pdesc})` : ""}`;
      const hijos = [el("div", { class: "bloque-head" }, [
        it.ref ? el("b", { text: it.ref.replace(/[()]/g, "") }) : null,
        el("span", { class: "nombre", text: nombre }), tools])];
      if (it.error) hijos.push(el("p", { class: "aviso", text: it.error }));
      if (it.spec) {
        const tin = el("input", { type: "text", value: b.titulo || "", placeholder: it.spec.titulo_informe || it.spec.title || "", "aria-label": "Título en el informe" });
        tin.addEventListener("input", () => { b.titulo = tin.value; saveInforme(); refrescarInforme(); });
        hijos.push(el("label", { class: "field" }, [el("span", { text: `Título en el informe (${it.tabla ? "Tabla" : "Fig."} ${it.n}: …)` }), tin]));
      }
      const sec = el("select", { "aria-label": "Sección del informe" }, [
        el("option", { value: "ipc", text: "Inflación" }),
        el("option", { value: "pm", text: "Política Monetaria (última página)" })]);
      sec.value = it.pm ? "pm" : "ipc";
      sec.addEventListener("change", () => {
        if (sec.value === "pm") b.seccion = "pm"; else delete b.seccion;
        saveInforme();
        renderInformePanel();
      });
      hijos.push(el("label", { class: "field sec" }, [el("span", { text: "Sección" }), sec]));
      hijos.push(propuestaUI(it, r));
      return el("div", { class: "bloque" + (b.parrafo.incluir ? " incluido" : "") }, hijos);
    }));
    if (pm) {  // párrafos propuestos de Política Monetaria que aún no están en el informe
      const usados = new Set(inf.bloques.map((b) => b.propuesta_pm).filter(Boolean));
      for (const p of state.bundle.informe_pm || []) {
        if (usados.has(p.id)) continue;
        host.append(el("div", { class: "bloque" }, [
          el("div", { class: "bloque-head" }, [el("span", { class: "nombre", text: `Párrafo propuesto: ${p.titulo || "Política Monetaria"}` })]),
          el("div", { class: "prop" }, [
            el("div", { class: "prop-acciones" }, [el("span", { class: "estado", text: "Párrafo propuesto" }),
              el("button", { class: "btn small primary", type: "button", text: "Incorporar párrafo", onclick: () => {
                inf.bloques.push({ uid: uid(), libre: true, seccion: "pm", propuesta_pm: p.id, conResumen: !!p.resumen,
                  parrafo: { texto: p.parrafo, incluir: true }, resumen: { texto: p.resumen || "", incluir: !!p.resumen } });
                saveInforme();
                renderInformePanel();
              } })]),
            el("div", { class: "prop-txt inf-txt" }, parrafoHtml(p.parrafo)),
            p.resumen ? el("p", { class: "ayuda", text: "Incluye su viñeta para el resumen (página 1); se edita después de incorporarlo." }) : null,
          ]),
        ]));
      }
    }
  }

  /* -- informes terminados que vienen en los datos (data/manual/informes.json) -- */
  const guardados = () => state.bundle.informes_guardados || [];
  const versionDe = (g) => `${g.id}@${g.fecha || ""}`;
  function renderInformesGuardados() {
    const lista = guardados();
    $("inf-guardados-row").hidden = !lista.length;
    $("inf-guardado").replaceChildren(el("option", { value: "", text: "Informes guardados…" }),
      ...lista.map((g) => el("option", { value: g.id, text: g.nombre || g.id })));
  }
  function abrirGuardado(g) {
    state.informe = clone(g.informe);
    state.informe.bloques = (state.informe.bloques || []).filter((b) => b.libre || def(b.chart_id))
      .map((b) => ({ ...b, uid: uid() }));
    saveInforme();
    savePref("valtin.informe.version", versionDe(g));
    renderInformePanel();
    if (state.vista === "inf") renderVistaInforme();
  }
  function abrirInformeGuardado() {
    const g = guardados().find((x) => x.id === $("inf-guardado").value);
    if (!g) return toast("Elige un informe guardado.", true);
    const abrir = () => { abrirGuardado(g); toast(`Abierto: ${g.nombre || g.id}`); };
    if (state.informe.bloques.length) askConfirm(`¿Abrir "${g.nombre || g.id}"? Reemplaza el informe que estás editando.`, abrir);
    else abrir();
  }
  /** La primera vez que llega una versión nueva de un informe guardado, se abre en el editor. */
  function cargarUltimoGuardado() {
    const lista = guardados();
    if (!lista.length) return;
    const g = lista.slice().sort((a, b) => (a.fecha || "").localeCompare(b.fecha || "")).pop();
    if (loadPref("valtin.informe.version") === versionDe(g)) return;
    abrirGuardado(g);
    toast(`Se abrió en el editor del informe: ${g.nombre || g.id}.`);
  }

  function nuevoParrafo(pm) {
    const b = { uid: uid(), libre: true, parrafo: { texto: "", incluir: true }, resumen: { texto: "", incluir: false } };
    if (pm) b.seccion = "pm";
    state.informe.bloques.push(b);
    saveInforme();
    renderInformePanel();
  }

  /** Genera un archivo con el botón deshabilitado mientras tanto y lo guarda. */
  async function generar(btn, hacer) {
    const txt = btn.textContent;
    btn.disabled = true;
    btn.textContent = "Generando…";
    try {
      const [name, blob] = await hacer();
      const res = await saveFile(name, blob);
      if (res && res.status === "saved") toast(`Listo: ${name}`);
    } catch (e) {
      const code = e && e.code;
      if (code === "declined") toast("Descarga cancelada.");
      else if (code === "host_unavailable") toast("Esta app no puede guardar archivos. Abre la página en un navegador o computador.", true);
      else if (code && code !== "BuildError") toast("No se pudo guardar el archivo aquí (" + code + ").", true);
      else toast((e && e.message) || String(e), true);
      if (!code) console.error(e);
    } finally {
      btn.disabled = false;
      btn.textContent = txt;
    }
  }

  function buildInforme(btn) {
    if (!state.informe.bloques.length) return toast("El informe está vacío.", true);
    return generar(btn, async () => {
      const { paginas } = paginarInforme();
      return [archivoInforme(), await ValtinPptx.buildInforme({ titulo: tituloInforme(), paginas }, state.bundle.templates)];
    });
  }
  function excelInforme(btn) {
    if (!state.informe.bloques.length) return toast("El informe está vacío.", true);
    return generar(btn, async () => {
      const { paginas } = paginarInforme();
      return [archivoInforme().replace(/\.pptx$/, " - gráficos.xlsx"),
        await ValtinPptx.buildExcelInforme({ titulo: tituloInforme(), paginas }, state.bundle.templates)];
    });
  }

  function vaciarInforme() {
    if (!state.informe.bloques.length) return;
    askConfirm("¿Vaciar el informe? Se quitan sus gráficos y textos.", () => {
      state.informe = { ...emptyInforme(), titulo: state.informe.titulo, file_name: state.informe.file_name };
      saveInforme();
      renderInformePanel();
      if (state.vista === "inf") renderVistaInforme();
    });
  }
  function vaciarPresentacion() {
    if (!state.deck.slides.length) return;
    askConfirm("¿Vaciar la presentación? Se quitan todas sus láminas.", () => {
      state.deck = emptyDeck();
      saveDeck();
      renderDeck();
      if (state.vista === "pres") renderVistaPres();
    });
  }

  async function saveFile(name, blob) {
    const dl = window.claude && window.claude.use ? await window.claude.use("downloads") : undefined;
    if (dl) return dl.save({ filename: name, data: blob });
    if (dl === null) throw { code: "unavailable" };
    // fuera de claude.ai (archivo local o prueba): descarga normal
    const a = el("a", { href: URL.createObjectURL(blob), download: name });
    document.body.append(a);
    a.click();
    setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 2000);
    return { status: "saved" };
  }

  /** Nombre por defecto: "Presentación_ddmmaaaa" con la fecha de la descarga. */
  const nombrePorDefecto = () => { const h = new Date(), dd = (n) => String(n).padStart(2, "0"); return `Presentación_${dd(h.getDate())}${dd(h.getMonth() + 1)}${h.getFullYear()}`; };
  const nombrePres = () => ((state.deck.file_name || "").trim() || nombrePorDefecto()).replace(/\.pptx$/i, "").replace(/[\\/:*?"<>|]+/g, "-");
  function buildPptx(btn) {
    if (!state.deck.slides.length) return toast("La presentación no tiene gráficos.", true);
    return generar(btn, async () => [nombrePres() + ".pptx",
      await ValtinPptx.build({ slides: state.deck.slides.map(resolvedSlide) }, state.bundle.templates)]);
  }
  function excelPres(btn) {
    if (!state.deck.slides.length) return toast("La presentación no tiene gráficos.", true);
    return generar(btn, async () => [nombrePres() + " - gráficos.xlsx",
      await ValtinPptx.buildExcel({ slides: state.deck.slides.map(resolvedSlide) }, state.bundle.templates)]);
  }

  /* ---------------------------------------------------------------- presentaciones guardadas y temas (base de datos) */
  function renderPresets(selectName) {
    const sel = $("preset-select");
    sel.replaceChildren(el("option", { value: "", text: "Presentaciones guardadas…" }),
      ...state.presets.map((p) => el("option", { value: p.id, text: p.name, selected: p.name === selectName })));
  }
  function localPresets() {
    try { return JSON.parse(localStorage.getItem("valtin.presets") || "[]"); } catch (_) { return []; }
  }
  function storeLocalPresets() { savePref("valtin.presets", JSON.stringify(state.presets)); }

  async function connectDb() {
    state.presets = localPresets();
    renderPresets();
    if (!(window.claude && window.claude.use)) return (baseInicial(), baseInfInicial());
    let db = null;
    try { db = await window.claude.use("db"); } catch (_) { db = null; }
    if (!db) return (baseInicial(), baseInfInicial());
    state.db = db;
    let primeraInf = true;
    db.collection("config").doc("base_inf").onSnapshot((doc) => {
      const b = doc.exists ? doc.data() : null;
      if (b && b.informe && Array.isArray(b.informe.bloques)) { savePref(BASE_INF_KEY, JSON.stringify(b)); ponerBaseInf(b); }
      if (primeraInf) { primeraInf = false; baseInfInicial(); }
    }, () => { if (primeraInf) { primeraInf = false; baseInfInicial(); } });
    let primera = true;
    db.collection("config").doc("base").onSnapshot((doc) => {
      const b = doc.exists ? doc.data() : null;
      if (b && b.deck && Array.isArray(b.deck.slides)) { savePref(BASE_KEY, JSON.stringify(b)); ponerBase(b); }
      if (primera) { primera = false; baseInicial(); }
    }, () => { if (primera) { primera = false; baseInicial(); } });
    db.collection("presets").onSnapshot((snap) => {
      state.presets = snap.docs.filter((x) => x.exists).map((x) => ({ id: x.id, ...x.data() }))
        .sort((a, b) => a.name.localeCompare(b.name, "es"));
      renderPresets($("preset-select").selectedOptions[0] && $("preset-select").selectedOptions[0].text);
    }, () => { /* sin acceso: quedan las guardadas en este navegador */ });
    db.collection("config").doc("temas").onSnapshot((doc) => {
      if (!doc.exists) return;
      const nuevo = normTemas(doc.data());
      if (JSON.stringify(nuevo) === JSON.stringify(state.temas)) return;
      state.temas = nuevo;
      savePref("valtin.temas", JSON.stringify(nuevo));
      renderTabs();
      renderCatalog();
    }, () => { /* sin acceso: queda la organización de este navegador */ });
  }

  async function savePreset() {
    const name = $("preset-name").value.trim() || state.deck.file_name.trim();
    if (!name) return toast("Escribe un nombre para guardar.", true);
    if (!state.deck.slides.length) return toast("La presentación está vacía.", true);
    const doc = { name, deck: clone(state.deck), guardado: new Date().toISOString() };
    const id = slug(name);
    try {
      if (state.db) await state.db.collection("presets").doc(id).set(doc);
      else {
        state.presets = state.presets.filter((p) => p.id !== id).concat([{ id, ...doc }]);
        storeLocalPresets();
      }
      renderPresets(name);
      $("preset-name").value = "";
      toast(`Guardada: ${name}`);
    } catch (e) {
      toast("No se pudo guardar: " + ((e && e.message) || e), true);
    }
  }

  function loadPreset() {
    const p = state.presets.find((x) => x.id === $("preset-select").value);
    if (!p) return toast("Elige una presentación guardada.", true);
    state.deck = clone(p.deck);
    saveDeck();
    renderDeck();
    toast(`Abierta: ${p.name}`);
  }

  function deletePreset() {
    const p = state.presets.find((x) => x.id === $("preset-select").value);
    if (!p) return toast("Elige una presentación guardada.", true);
    askConfirm(`¿Eliminar "${p.name}"?`, async () => {
      try {
        if (state.db) await state.db.collection("presets").doc(p.id).delete();
        else { state.presets = state.presets.filter((x) => x.id !== p.id); storeLocalPresets(); }
        renderPresets();
        toast("Eliminada");
      } catch (e) { toast("No se pudo eliminar: " + ((e && e.message) || e), true); }
    });
  }

  /* ---------------------------------------------------------------- inicio */
  function renderStatus() {
    const b = state.bundle;
    const n = Object.keys(b.errores || {}).length;
    $("st-gen").textContent = `Datos actualizados al ${fmtDate(b.generado)}`;
    $("st-err").hidden = !n;
    $("st-err").textContent = `${n} gráfico(s) sin datos`;
    $("st-manual").replaceChildren(...(b.manuales || []).map((m) => el("li", { text: `${m.dato}: ${m.origen} (cargado el ${fmtDate(m.actualizado)})` })));
  }

  async function init() {
    if (window.Chart && window.ChartDataLabels) {
      Chart.register(ChartDataLabels);
      Chart.defaults.font.family = '"Poppins", system-ui, sans-serif';
      Chart.defaults.plugins.datalabels.display = false;
    }
    $("deck-name").addEventListener("input", (e) => { state.deck.file_name = e.target.value; saveDeck(); });
    $("btn-repack").addEventListener("click", repack);
    $("btn-build").addEventListener("click", (e) => buildPptx(e.currentTarget));
    $("btn-build-2").addEventListener("click", (e) => buildPptx(e.currentTarget));
    $("btn-xlsx").addEventListener("click", (e) => excelPres(e.currentTarget));
    $("btn-xlsx-2").addEventListener("click", (e) => excelPres(e.currentTarget));
    $("btn-xlsx-inf").addEventListener("click", (e) => excelInforme(e.currentTarget));
    $("btn-xlsx-inf-2").addEventListener("click", (e) => excelInforme(e.currentTarget));
    $("btn-ver").addEventListener("click", () => setVista("pres"));
    const ancho = (on) => {
      $("vista-graficos").classList.toggle("deck-ancho", on);
      $("btn-ancho").setAttribute("aria-pressed", on ? "true" : "false");
      $("btn-ancho").textContent = on ? "Panel angosto" : "Panel ancho";
      savePref("valtin.deckAncho", on ? "1" : "0");
    };
    ancho(loadPref("valtin.deckAncho") !== "0");
    $("btn-ancho").addEventListener("click", () => { ancho($("btn-ancho").getAttribute("aria-pressed") !== "true"); renderDeck(); });
    $("btn-ver-inf").addEventListener("click", () => setVista("inf"));
    document.querySelectorAll(".vista").forEach((b) => b.addEventListener("click", () => setVista(b.dataset.vista)));
    document.querySelectorAll(".doc-switch button").forEach((b) => b.addEventListener("click", () => setDoc(b.dataset.doc)));
    $("btn-build-inf").addEventListener("click", (e) => buildInforme(e.currentTarget));
    $("btn-build-inf-2").addEventListener("click", (e) => buildInforme(e.currentTarget));
    $("btn-clear-inf").addEventListener("click", vaciarInforme);
    $("btn-clear-inf-2").addEventListener("click", vaciarInforme);
    $("btn-clear-2").addEventListener("click", vaciarPresentacion);
    $("btn-inf-libre").addEventListener("click", () => nuevoParrafo(false));
    $("btn-inf-pm").addEventListener("click", () => nuevoParrafo(true));
    $("btn-vi-pm").addEventListener("click", () => nuevoParrafo(true));
    $("inf-titulo").addEventListener("input", (e) => { state.informe.titulo = e.target.value; saveInforme(); $("inf-archivo").placeholder = `Reporte ${tituloInforme()}`; });
    $("inf-archivo").addEventListener("input", (e) => { state.informe.file_name = e.target.value; saveInforme(); });
    $("btn-nuevo-tema").addEventListener("click", () => { crearTema($("nt-nav").value); $("nt-nav").value = ""; });
    $("btn-clear").addEventListener("click", vaciarPresentacion);
    $("btn-preset-save").addEventListener("click", savePreset);
    $("btn-base").addEventListener("click", crearDesdeBase);
    $("btn-base-save").addEventListener("click", pedirGuardarBase);
    $("btn-base-2").addEventListener("click", crearDesdeBase);
    $("btn-base-save-2").addEventListener("click", pedirGuardarBase);
    $("btn-inf-base").addEventListener("click", crearInformeDesdeBase);
    $("btn-inf-base-save").addEventListener("click", pedirGuardarBaseInf);
    $("btn-inf-base-2").addEventListener("click", crearInformeDesdeBase);
    $("btn-inf-base-save-2").addEventListener("click", pedirGuardarBaseInf);
    $("btn-preset-load").addEventListener("click", loadPreset);
    $("btn-preset-del").addEventListener("click", deletePreset);
    $("btn-inf-abrir").addEventListener("click", abrirInformeGuardado);
    $("btn-real-inf").addEventListener("click", (e) => {
      const real = !$("inf-pages").classList.contains("real");
      $("inf-pages").classList.toggle("real", real);
      e.currentTarget.setAttribute("aria-pressed", String(real));
      e.currentTarget.textContent = real ? "Ajustar a pantalla" : "Tamaño real";
    });

    try {
      // versión de un solo archivo: los datos vienen incrustados en la página
      const embedded = document.getElementById("bundle-data");
      if (embedded) state.bundle = JSON.parse(embedded.textContent);
      else {
        const r = await fetch("bundle.json");
        if (!r.ok) throw new Error(`HTTP ${r.status}`);
        state.bundle = await r.json();
      }
    } catch (e) {
      $("tab-title").textContent = "No pude cargar los datos del dashboard (" + e.message + ").";
      return;
    }
    // descarta de la presentación guardada los gráficos que ya no existen
    state.deck.slides = state.deck.slides.map((s) => ({ ...s, items: s.items.filter((it) => def(it.chart_id)) })).filter((s) => s.items.length);
    state.informe.bloques = state.informe.bloques.filter((b) => b.libre || def(b.chart_id));
    migrarForwards();
    state.base = baseLocal();
    state.baseInf = baseInfLocal();
    renderBaseInfo();
    renderBaseInfInfo();
    renderStatus();
    renderTabs();
    renderCatalog();
    renderDeck();
    setDoc(state.doc === "inf" ? "inf" : "pres");
    setVista("graficos");
    renderInformesGuardados();
    cargarUltimoGuardado();
    renderInformePanel();
    // la paginación del informe se mide con su tipografía (Inter): se rehace cuando termina de cargar
    if (document.fonts && document.fonts.load) {
      Promise.all([document.fonts.load('400 12.667px "Inter"'), document.fonts.load('700 12.667px "Inter"'), document.fonts.load('italic 400 12.667px "Inter"')])
        .then(() => { refrescarInforme(); if (state.vista === "inf") renderVistaInforme(); }).catch(() => {});
    }
    connectDb();

    // los colores de las tarjetas siguen el tema claro/oscuro (las láminas son siempre blancas)
    const redraw = () => catalog().forEach((c) => renderCard(c.id));
    try { matchMedia("(prefers-color-scheme: dark)").addEventListener("change", redraw); } catch (_) { /* sin soporte */ }
    new MutationObserver(redraw).observe(document.documentElement, { attributes: true, attributeFilter: ["data-theme"] });
  }

  init();
}
