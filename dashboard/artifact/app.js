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
    temas: loadTemas(),   // {asignacion: {chart_id: tema}, extras: [temas creados]}
    tab: loadPref("valtin.tab"),
    db: null,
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
      const v = params && params[p.name] !== undefined ? params[p.name] : p.default;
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

  /**
   * Configuración de Chart.js. opt.slide = true: versión "lámina" (fondo
   * blanco, Arial, tamaños en puntos de la lámina, título del gráfico dentro
   * del gráfico) para la vista previa de la presentación.
   */
  function chartConfig(spec, opt = {}) {
    const hex = (c) => "#" + c;
    const slide = !!opt.slide;
    const ink = slide ? "#000" : cssVar("--ink"), muted = slide ? "#000" : cssVar("--muted");
    const grid = slide ? "#d9d9d9" : cssVar("--grid"), card = slide ? "#fff" : cssVar("--card");
    const font = (size, bold) => (slide ? { size, weight: bold ? 700 : 400, family: "Arial, Helvetica, sans-serif" } : { size, weight: bold ? 700 : 400 });
    const fs = slide ? 10 : 12;  // texto de gráficos: 10 pt en la lámina
    const dec = decimals(spec.number_format);
    const titulo = slide ? {
      title: { display: !!spec.title, text: spec.title, color: "#000", font: font(12, true), padding: { bottom: spec.subtitle ? 0 : 6 } },
      subtitle: { display: !!spec.subtitle, text: spec.subtitle, color: "#000", font: font(10), padding: { bottom: 6 } },
    } : {};
    const base = { maintainAspectRatio: false, animation: false, responsive: !slide, devicePixelRatio: slide ? 2 : undefined };
    if (spec.chart_type === "pie") {
      const s = spec.series[0];
      return {
        type: "pie",
        data: { labels: spec.categories, datasets: [{ data: s.values, backgroundColor: spec.point_colors.map(hex), borderColor: card, borderWidth: 2 }] },
        options: {
          ...base, layout: { padding: slide ? { left: 70, right: 70, top: 14, bottom: 18 } : 24 },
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
    const isDate = spec.cat_type === "date";
    const labels = isDate ? dateLabels(spec.categories) : flatLabels(spec.categories);
    const defType = spec.chart_type === "line" ? "line" : "bar";
    const band0 = spec.series.find((s) => s.role === "band_base");
    let anyBar = false, stackedBars = false, horizontal = false;
    const datasets = spec.series.map((s0, j) => {
      // estilo: el de la plantilla (view), con el color propio de la serie si lo trae
      const s = Object.assign({}, s0.view || {}, s0);
      const type = s0.type || (s0.view && s0.view.type) || defType;
      // sin color en la plantilla (heredado del tema): negro para líneas, paleta para el resto
      const c = s.color && s.color !== "none" ? hex(s.color) : (s0.view && type === "line" ? "#000000" : hex(PALETA[j % PALETA.length]));
      if (type === "area") {
        if (s.role === "band_base") return { type: "line", label: s.name, data: s.values, borderWidth: 0, pointRadius: 0, fill: false, stack: "band0", legendHidden: true };
        const data = s.values.map((v, i) => (v == null || !band0 ? v : v + band0.values[i]));
        return { type: "line", label: s.name, data, borderWidth: 0, pointRadius: 0, fill: "-1", backgroundColor: "rgba(150,150,150,.35)", stack: "band1" };
      }
      if (type === "line") {
        const soloMarcas = s.color === "none" && s.marker;
        return {
          type: "line", label: s.name, data: s.values, borderColor: c, backgroundColor: s.marker ? hex(s.marker) : c,
          borderDash: s.dash ? [6, 4] : [], borderWidth: slide ? 1.5 : 2, pointRadius: s.marker ? (slide ? 3 : 4) : 0, showLine: !soloMarcas,
          spanGaps: true, tension: 0, stack: "l" + j, order: 0,
        };
      }
      anyBar = true;
      if (s.stacked || spec.stacked || spec.chart_type === "column_stacked") stackedBars = true;
      if (s.horizontal) horizontal = true;
      return {
        type: "bar", label: s.name, data: s.values, order: 1, showLabels: s0.view ? !!s0.view.labels : null,
        backgroundColor: spec.highlight_last ? s.values.map((_, i) => (i === s.values.length - 1 ? hex(spec.highlight_last) : c)) : c,
        borderWidth: s.color && s.color.toUpperCase().startsWith("E") ? 1 : 0, borderColor: "#c9cff2",
        stack: stackedBars ? "bars" : "b" + j,
      };
    });
    const pocas = labels.length <= 16;
    return {
      type: defType,
      data: { labels, datasets },
      options: {
        ...base, indexAxis: horizontal ? "y" : "x",
        interaction: { mode: "index", intersect: false },
        scales: {
          x: { stacked: stackedBars, grid: { display: false }, ticks: { color: muted, autoSkip: !pocas || isDate, maxTicksLimit: isDate ? (slide ? 10 : 12) : undefined, maxRotation: 90, font: font(labels.length > 30 && !isDate ? fs - 2 : fs) } },
          y: { stacked: stackedBars || !!band0, min: spec.axis ? spec.axis.min : undefined, max: spec.axis ? spec.axis.max : undefined,
            ticks: { color: muted, font: font(fs), callback: (v) => nf(spec.axis && spec.axis.decimals !== undefined ? spec.axis.decimals : (dec && Math.abs(v) < 100 ? Math.min(dec, 1) : 0)).format(v) },
            grid: { color: grid }, border: { display: false } },
        },
        plugins: {
          ...titulo,
          legend: { display: spec.series.length > 1, position: "bottom", labels: { color: ink, boxWidth: slide ? 8 : 10, font: font(fs), filter: (it, data) => !data.datasets[it.datasetIndex].legendHidden } },
          // rótulos de datos: los mismos que trae la plantilla del PowerPoint
          datalabels: anyBar && pocas ? {
            display: (ctx) => ctx.dataset.type === "bar" && ctx.dataset.data[ctx.dataIndex] != null &&
              (ctx.dataset.showLabels === null ? !stackedBars && datasets.filter((x) => x.type === "bar").length <= 2 : ctx.dataset.showLabels),
            color: (ctx) => (datasets.filter((x) => x.type === "bar").length > 1 ? ink : "#fff"),
            anchor: "end", align: (ctx) => (datasets.filter((x) => x.type === "bar").length > 1 ? "end" : "start"),
            rotation: (ctx) => (datasets.filter((x) => x.type === "bar").length > 1 ? 0 : -90), clamp: true,
            font: font(slide ? 8 : 10, true), formatter: (v) => nf(dec).format(v),
          } : { display: false },
          tooltip: { enabled: !slide, filter: (it) => !it.dataset.legendHidden, callbacks: {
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

  function renderTable(box, spec) {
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
          el("button", { class: "btn primary small add", type: "button", text: "Agregar", title: "Agrega el gráfico a la lámina activa (o a una nueva si está llena)", onclick: () => addToDeck(d.id, false) }),
          el("button", { class: "btn ghost small add", type: "button", text: "+ Nueva lámina", title: "Agrega el gráfico en una lámina nueva", onclick: () => addToDeck(d.id, true) }),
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
    $("catalog").replaceChildren(...seccionesDe(tema).map(panelSeccion), ...defs.map(buildCard));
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
    renderDeck();
    toast(`Agregado a la lámina ${d.activa + 1}`);
  }

  /** Cambia cuántos gráficos admite una lámina; lo que sobra pasa a láminas nuevas a continuación. */
  function setCap(si, n) {
    const d = state.deck;
    const s = d.slides[si];
    s.cap = n;
    delete s.boxes;     // la disposición original de una lámina agrupada deja de aplicar
    delete s.pictures;
    const sobran = s.items.splice(n);
    const nuevas = [];
    for (let i = 0; i < sobran.length; i += n) nuevas.push(newSlide(sobran.slice(i, i + n), n));
    d.slides.splice(si + 1, 0, ...nuevas);
    saveDeck();
    renderDeck();
  }

  function repack() {
    const d = state.deck;
    const old = d.slides;
    const slides = [];
    for (const it of old.flatMap((s) => s.items)) {
      const last = slides[slides.length - 1];
      if (last && cabe(last, it.chart_id)) last.items.push(it);
      else slides.push(newSlide([it], isTable(it.chart_id) ? 1 : d.per_slide));
    }
    slides.forEach((s) => {
      const prev = old.find((o) => o.items[0] === s.items[0]);
      if (prev) Object.assign(s, { title: prev.title, subtitle: prev.subtitle, key_message: prev.key_message, source: prev.source });
    });
    d.slides = slides;
    d.activa = Math.max(0, slides.length - 1);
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
    caja("sl-src", T.source, source);

    const f = st.layout.frame;
    const top = f.top + (subtitle ? st.layout.subtitle_shift : 0);
    const tabla = rs.items.find((x) => x.kind === "table");
    if (tabla) {
      const box = el("div", { class: "sl-table", style: `left:${px(f.left)};top:${px(top)};width:${px(f.right - f.left)}` });
      const numeric = (v) => /^[-+]?[\d.,]+$/.test(String(v || ""));
      const filas = tableRows(tabla).map((r) => r.section
        ? el("tr", { class: "section" }, el("td", { colspan: tabla.columns.length, text: r.section }))
        : el("tr", { class: r.bold ? "bold" : null }, r.cells.map((v, i) => el("td", { class: numeric(v) && i > 0 ? "num" : null, style: r.colors && r.colors[i] ? `color:#${r.colors[i]}` : null, text: v }))));
      box.append(el("table", {}, [el("thead", {}, el("tr", {}, tabla.columns.map((c) => el("th", { text: c })))), el("tbody", {}, filas)]));
      sl.append(box);
    } else if (rs.items.length) {
      (rs.boxes || ValtinPptx.boxes(rs.items.length, top, st)).forEach((b, i) => {
        const w = Math.round(b[2] * k), h = Math.round(b[3] * k);
        const cv = el("canvas", { width: w, height: h, style: `width:${w}px;height:${h}px` });
        sl.append(el("div", { class: "sl-box", style: `left:${px(b[0])};top:${px(b[1])};width:${w}px;height:${h}px` }, cv));
        if (window.Chart) sink.push(new Chart(cv, chartConfig(rs.items[i], { slide: true })));
      });
    }
    for (const pic of rs.pictures) {
      const src = (state.bundle.templates.media || {})[pic.media];
      if (src) sl.append(el("img", { src, alt: pic.name || "", style: `position:absolute;left:${px(pic.box[0])};top:${px(pic.box[1])};width:${px(pic.box[2])};height:${px(pic.box[3])}` }));
    }
    const fit = () => { sl.style.transform = `scale(${wrap.clientWidth / 960})`; };
    fit();
    if (window.ResizeObserver) new ResizeObserver(fit).observe(wrap);
  }

  function renderDeck() {
    const d = state.deck;
    state.slideCharts.forEach((c) => c.destroy());
    state.slideCharts = [];
    d.activa = Math.max(0, Math.min(d.activa || 0, d.slides.length - 1));
    $("deck-name").value = d.file_name || "";
    $("per-slide").replaceChildren(...segmented(d.per_slide || 2, (n) => { d.per_slide = n; saveDeck(); renderDeck(); }, "Gráficos por lámina nueva").childNodes);
    const n = d.slides.reduce((a, s) => a + s.items.length, 0);
    $("deck-count").textContent = d.slides.length ? `${d.slides.length} lámina(s) · ${n} gráfico(s)` : "";
    $("deck-empty").hidden = d.slides.length > 0;
    $("btn-ver").disabled = !d.slides.length;
    const name = (id) => (def(id) || { nombre: id }).nombre;

    $("slides").replaceChildren(...d.slides.map((s, si) => {
      const specs = s.items.map(itemSpec);
      const activa = si === d.activa;
      const prev = el("div", { class: "sl-host" });
      const repintar = debounce(() => {
        const viejos = state.slideCharts.filter((c) => prev.contains(c.canvas));
        viejos.forEach((c) => c.destroy());
        state.slideCharts = state.slideCharts.filter((c) => !viejos.includes(c));
        prev.replaceChildren();
        renderSlide(prev, s, state.slideCharts);
      }, 250);
      const tools = el("div", { class: "slide-tools" }, [
        el("button", { class: "icon", type: "button", title: "Subir lámina", "aria-label": "Subir lámina", text: "↑", onclick: (e) => { e.stopPropagation(); if (move(d.slides, si, -1)) { if (d.activa === si) d.activa--; saveDeck(); renderDeck(); } } }),
        el("button", { class: "icon", type: "button", title: "Bajar lámina", "aria-label": "Bajar lámina", text: "↓", onclick: (e) => { e.stopPropagation(); if (move(d.slides, si, 1)) { if (d.activa === si) d.activa++; saveDeck(); renderDeck(); } } }),
        el("button", { class: "icon", type: "button", title: "Eliminar lámina", "aria-label": "Eliminar lámina", text: "✕", onclick: (e) => { e.stopPropagation(); d.slides.splice(si, 1); saveDeck(); renderDeck(); } }),
      ]);
      const items = s.items.map((it, ii) => {
        const sp = specs[ii];
        const fields = [textInput(it, "title", sp.title || "Título del gráfico", null, repintar)];
        if (sp.kind !== "table") fields.push(textInput(it, "subtitle", sp.subtitle || "Subtítulo / unidad", null, repintar));
        const pdesc = paramSummary(it.chart_id, it.params);
        return el("div", { class: "item" }, [
          el("div", { class: "item-head" }, [
            el("span", { text: name(it.chart_id) + (pdesc ? ` (${pdesc})` : "") }),
            el("span", { class: "slide-tools" }, [
              el("button", { class: "icon", type: "button", title: "Mover antes", "aria-label": "Mover antes", text: "↑", onclick: () => moveItem(si, ii, -1) }),
              el("button", { class: "icon", type: "button", title: "Mover después", "aria-label": "Mover después", text: "↓", onclick: () => moveItem(si, ii, 1) }),
              el("button", { class: "icon", type: "button", title: "Quitar", "aria-label": "Quitar", text: "✕", onclick: () => { s.items.splice(ii, 1); if (!s.items.length) d.slides.splice(si, 1); saveDeck(); renderDeck(); } }),
            ]),
          ]),
          ...fields,
        ]);
      });
      const node = el("div", { class: "slide" + (activa ? " activa" : "") }, [
        el("div", { class: "slide-head" }, [
          el("span", {}, [el("b", { text: `Lámina ${si + 1}` }), activa ? el("span", { class: "activa-tag", text: " · activa" }) : null]),
          el("span", { class: "row" }, [el("span", { class: "seg-label", text: "Gráficos" }), segmented(capDe(s), (n) => setCap(si, n), `Gráficos en la lámina ${si + 1}`)]),
          tools,
        ]),
        prev,
        textInput(s, "title", specs[0] && specs[0].slide_title ? specs[0].slide_title : "Título de la lámina", "Título de la lámina", repintar),
        ...items,
        el("details", {}, [
          el("summary", { text: "Subtítulo, mensaje clave y fuente" }),
          textInput(s, "subtitle", "(opcional) bajo el título", "Subtítulo", repintar),
          textInput(s, "key_message", "(opcional) texto dentro del círculo azul", "Mensaje clave", repintar),
          textInput(s, "source", fuenteAgrupada(s, specs) || ValtinPptx.mergeSources(specs.map((x) => x.source)) || "Fuente", "Fuente / nota al pie", repintar),
        ]),
      ]);
      node.addEventListener("click", (e) => {
        if (d.activa === si || e.target.closest("input,button,select,summary")) return;
        d.activa = si;
        saveDeck();
        document.querySelectorAll(".slide").forEach((x, i) => {
          x.classList.toggle("activa", i === si);
          const tag = x.querySelector(".activa-tag");
          if (tag) tag.remove();
          if (i === si) x.querySelector(".slide-head b").after(el("span", { class: "activa-tag", text: " · activa" }));
        });
      });
      // la miniatura se dibuja cuando el nodo ya tiene ancho
      requestAnimationFrame(() => renderSlide(prev, s, state.slideCharts));
      return node;
    }));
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
      if (delta < 0) slides[ti].items.push(it); else slides[ti].items.unshift(it);
      slides[ti].cap = Math.max(capDe(slides[ti]), slides[ti].items.length);
      if (!s.items.length) slides.splice(si, 1);
    }
    saveDeck();
    renderDeck();
  }

  function abrirVisor() {
    const d = state.deck;
    if (!d.slides.length) return;
    $("viewer-title").textContent = `${d.file_name || "Presentación Valtin"} · ${d.slides.length} lámina(s)`;
    $("viewer").hidden = false;
    document.body.style.overflow = "hidden";
    const list = $("viewer-list");
    list.replaceChildren();
    d.slides.forEach((s, i) => {
      const host = el("div", {}, el("div", { class: "sl-num", text: `Lámina ${i + 1}` }));
      list.append(host);
      renderSlide(host, s, state.viewerCharts);
    });
    $("btn-cerrar").focus();
  }
  function cerrarVisor() {
    state.viewerCharts.forEach((c) => c.destroy());
    state.viewerCharts = [];
    $("viewer").hidden = true;
    $("viewer-list").replaceChildren();
    document.body.style.overflow = "";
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

  async function buildPptx(btn) {
    const d = state.deck;
    if (!d.slides.length) return toast("La presentación no tiene gráficos.", true);
    const txt = btn.textContent;
    btn.disabled = true;
    btn.textContent = "Generando…";
    try {
      const blob = await ValtinPptx.build({ slides: d.slides.map(resolvedSlide) }, state.bundle.templates);
      const name = (d.file_name || "Presentación Valtin").replace(/\.pptx$/i, "").replace(/[\\/:*?"<>|]+/g, "-") + ".pptx";
      const r = await saveFile(name, blob);
      if (r && r.status === "saved") toast(`Listo: ${name}`);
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
    if (!(window.claude && window.claude.use)) return;
    const db = await window.claude.use("db");
    if (!db) return;
    state.db = db;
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
    $("btn-ver").addEventListener("click", abrirVisor);
    $("btn-cerrar").addEventListener("click", cerrarVisor);
    document.addEventListener("keydown", (e) => { if (e.key === "Escape" && !$("viewer").hidden) cerrarVisor(); });
    $("btn-nuevo-tema").addEventListener("click", () => { crearTema($("nt-nav").value); $("nt-nav").value = ""; });
    $("btn-clear").addEventListener("click", () => {
      if (!state.deck.slides.length) return;
      askConfirm("¿Vaciar la presentación?", () => { state.deck = emptyDeck(); saveDeck(); renderDeck(); });
    });
    $("btn-preset-save").addEventListener("click", savePreset);
    $("btn-preset-load").addEventListener("click", loadPreset);
    $("btn-preset-del").addEventListener("click", deletePreset);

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
    renderStatus();
    renderTabs();
    renderCatalog();
    renderDeck();
    connectDb();

    // los colores de las tarjetas siguen el tema claro/oscuro (las láminas son siempre blancas)
    const redraw = () => catalog().forEach((c) => renderCard(c.id));
    try { matchMedia("(prefers-color-scheme: dark)").addEventListener("change", redraw); } catch (_) { /* sin soporte */ }
    new MutationObserver(redraw).observe(document.documentElement, { attributes: true, attributeFilter: ["data-theme"] });
  }

  init();
}
