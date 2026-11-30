/* Dashboard Valtin (artefacto): catálogo de gráficos en vivo, ordenado por
 * temas que el usuario puede reorganizar, y armado de presentaciones. Los
 * datos vienen precalculados (dashboard/export_artifact.py); el .pptx se
 * arma en el navegador (pptx.js). */
{
  "use strict";

  const state = {
    bundle: null,
    params: {},   // chart_id -> parámetros elegidos en la tarjeta
    charts: {},   // chart_id -> instancia Chart.js
    deck: loadDeck(),
    presets: [],
    temas: loadTemas(),   // {asignacion: {chart_id: tema}, extras: [temas creados]}
    db: null,
  };

  const nf = (dec) => new Intl.NumberFormat("es-CL", { minimumFractionDigits: dec, maximumFractionDigits: dec });
  const MESES = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"];
  const PALETA = ["002060", "0070C0", "FF0000", "FFC000", "00B050", "7030A0", "00B0F0", "92D050"];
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
    toast._t = setTimeout(() => (t.className = "toast"), isErr ? 7000 : 3500);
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

  /* ---------------------------------------------------------------- datos */
  const catalog = () => state.bundle.catalog;
  const def = (id) => catalog().find((c) => c.id === id);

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

  /* ---------------------------------------------------------------- temas */
  function loadTemas() {
    try {
      const t = JSON.parse(localStorage.getItem("valtin.temas") || "null");
      if (t && t.asignacion) return { asignacion: t.asignacion, extras: t.extras || [] };
    } catch (_) { /* almacenamiento no disponible */ }
    return { asignacion: {}, extras: [] };
  }
  async function saveTemas() {
    try { localStorage.setItem("valtin.temas", JSON.stringify(state.temas)); } catch (_) { /* ignorar */ }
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
  function moverATema(id, tema) {
    if (tema === def(id).tema) delete state.temas.asignacion[id];
    else state.temas.asignacion[id] = tema;
    saveTemas();
    renderCatalog();
    toast(`"${def(id).nombre}" ahora está en ${tema}`);
  }
  function crearTema(nombre, id) {
    nombre = nombre.trim();
    if (!nombre) return;
    if (!listaTemas().includes(nombre)) state.temas.extras.push(nombre);
    if (id) moverATema(id, nombre);
    else { saveTemas(); renderCatalog(); }
  }
  function borrarTema(nombre) {
    state.temas.extras = state.temas.extras.filter((t) => t !== nombre);
    saveTemas();
    renderCatalog();
  }

  /* ---------------------------------------------------------------- presentación en curso (por navegador) */
  function emptyDeck() { return { file_name: "", per_slide: 2, slides: [] }; }
  function loadDeck() {
    try {
      const d = JSON.parse(localStorage.getItem("valtin.deck") || "null");
      if (d && Array.isArray(d.slides)) return d;
    } catch (_) { /* almacenamiento no disponible */ }
    return emptyDeck();
  }
  function saveDeck() {
    try { localStorage.setItem("valtin.deck", JSON.stringify(state.deck)); } catch (_) { /* ignorar */ }
  }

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

  function chartConfig(spec) {
    const hex = (c) => "#" + c;
    const ink = cssVar("--ink"), muted = cssVar("--muted"), grid = cssVar("--grid"), card = cssVar("--card");
    const dec = decimals(spec.number_format);
    if (spec.chart_type === "pie") {
      const s = spec.series[0];
      return {
        type: "pie",
        data: { labels: spec.categories, datasets: [{ data: s.values, backgroundColor: spec.point_colors.map(hex), borderColor: card, borderWidth: 2 }] },
        options: {
          maintainAspectRatio: false, animation: false, layout: { padding: 24 },
          plugins: {
            legend: { position: "right", labels: { boxWidth: 12, color: ink, font: { size: 12 } } },
            datalabels: { display: (ctx) => ctx.dataset.data[ctx.dataIndex] >= 2, color: ink, anchor: "end", align: "end", offset: 2, font: { size: 11, weight: 600 }, formatter: (v) => nf(1).format(v) },
            tooltip: { callbacks: { label: (c) => `${c.label}: ${nf(1).format(c.raw)}%` } },
          },
        },
      };
    }
    const isDate = spec.cat_type === "date";
    const labels = isDate ? dateLabels(spec.categories) : flatLabels(spec.categories);
    const defType = spec.chart_type === "line" ? "line" : "bar";
    const base = spec.series.find((s) => s.role === "band_base");
    let anyBar = false, stackedBars = false, horizontal = false;
    const datasets = spec.series.map((s0, j) => {
      // estilo: el de la plantilla (view), con el color propio de la serie si lo trae
      const s = Object.assign({}, s0.view || {}, s0);
      const type = s0.type || (s0.view && s0.view.type) || defType;
      const c = s.color && s.color !== "none" ? hex(s.color) : hex(PALETA[j % PALETA.length]);
      if (type === "area") {
        if (s.role === "band_base") return { type: "line", label: s.name, data: s.values, borderWidth: 0, pointRadius: 0, fill: false, stack: "band0", legendHidden: true };
        const data = s.values.map((v, i) => (v == null || !base ? v : v + base.values[i]));
        return { type: "line", label: s.name, data, borderWidth: 0, pointRadius: 0, fill: "-1", backgroundColor: "rgba(150,150,150,.35)", stack: "band1" };
      }
      if (type === "line") {
        const soloMarcas = s.color === "none" && s.marker;
        return {
          type: "line", label: s.name, data: s.values, borderColor: c, backgroundColor: s.marker ? hex(s.marker) : c,
          borderDash: s.dash ? [6, 4] : [], borderWidth: 2, pointRadius: s.marker ? 4 : 0, showLine: !soloMarcas,
          spanGaps: true, tension: 0, stack: "l" + j, order: 0,
        };
      }
      anyBar = true;
      if (s.stacked || spec.stacked || spec.chart_type === "column_stacked") stackedBars = true;
      if (s.horizontal) horizontal = true;
      return {
        type: "bar", label: s.name, data: s.values, order: 1,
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
        maintainAspectRatio: false, animation: false, indexAxis: horizontal ? "y" : "x",
        interaction: { mode: "index", intersect: false },
        scales: {
          x: { stacked: stackedBars, grid: { display: false }, ticks: { color: muted, autoSkip: !pocas || isDate, maxTicksLimit: isDate ? 12 : undefined, maxRotation: 90, font: { size: labels.length > 30 && !isDate ? 9 : 11 } } },
          y: { stacked: stackedBars || !!base, min: spec.axis ? spec.axis.min : undefined, max: spec.axis ? spec.axis.max : undefined,
            ticks: { color: muted, callback: (v) => nf(spec.axis && spec.axis.decimals !== undefined ? spec.axis.decimals : (dec && Math.abs(v) < 100 ? Math.min(dec, 1) : 0)).format(v), font: { size: 11 } }, grid: { color: grid }, border: { display: false } },
        },
        plugins: {
          legend: { display: spec.series.length > 1, position: "bottom", labels: { color: ink, boxWidth: 10, font: { size: 12 }, filter: (it, data) => !data.datasets[it.datasetIndex].legendHidden } },
          datalabels: anyBar && !stackedBars && pocas && datasets.filter((x) => x.type === "bar").length <= 2 ? {
            display: (ctx) => ctx.dataset.type === "bar" && ctx.dataset.data[ctx.dataIndex] != null,
            color: "#fff", anchor: "end", align: "start", rotation: -90, clamp: true, font: { size: 11, weight: 700 },
            formatter: (v) => nf(dec).format(v),
          } : { display: false },
          tooltip: { filter: (it) => !it.dataset.legendHidden, callbacks: {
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

  function renderTable(box, spec) {
    const numeric = (v) => /^[-+]?[\d.,]+$/.test(String(v || ""));
    const head = el("tr", {}, spec.columns.map((c, i) => el("th", { class: i > 0 && numeric(spec.rows[0] && spec.rows[0][i]) ? "num" : null, text: c })));
    const filas = spec.preview || spec.rows.map((r, i) => ({ cells: r, bold: spec.row_bold && spec.row_bold[i] }));
    const rows = filas.map((f) => f.section
      ? el("tr", { class: "section" }, el("td", { colspan: spec.columns.length, text: f.section }))
      : el("tr", { class: f.bold ? "bold" : null }, f.cells.map((v, i) => el("td", {
        class: [numeric(v) && i > 0 ? "num" : "", v === "s/i" ? "missing" : ""].join(" ").trim() || null,
        style: f.colors && f.colors[i] ? `color:#${f.colors[i]}` : null, text: v,
      }))));
    box.replaceChildren(el("div", { class: "table-scroll" }, el("table", { class: "vtable" }, [el("thead", {}, head), el("tbody", {}, rows)])));
  }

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
      card.querySelector(".add").disabled = true;
      return;
    }
    card.querySelector(".add").disabled = false;
    card.querySelector(".card-title-preview").textContent = spec.kind === "chart" ? `${spec.title} ${spec.subtitle || ""}` : spec.title;
    stamp.className = "stamp";
    const missing = spec.missing_meta && spec.missing_meta.length ? ` · faltan datos de ${spec.missing_meta.length} proyecto(s)` : "";
    stamp.textContent = `Datos al ${spec.as_of || "—"}${missing}`;
    if (spec.kind === "table") return renderTable(body, spec);
    const box = el("div", { class: "chart-box" }, el("canvas", { role: "img", "aria-label": `${spec.title} ${spec.subtitle || ""}` }));
    body.replaceChildren(box);
    if (window.Chart) state.charts[id] = new Chart(box.querySelector("canvas"), chartConfig(spec));
  }

  /* ---------------------------------------------------------------- tarjetas */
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
    return el("label", { for: id, class: "tema-sel" }, ["Tema", sel, nuevo]);
  }

  const WIDE = new Set(["cbc_revision_sectores", "cbc_top10", "tabla_tipos_cambio"]);

  function buildCard(d) {
    state.params[d.id] = state.params[d.id] || {};
    return el("section", { class: "card" + (WIDE.has(d.id) ? " wide" : ""), id: "card-" + d.id }, [
      el("div", { class: "card-head" }, [el("h3", { text: d.nombre }), el("div", { class: "src", text: "Fuente: " + d.fuente })]),
      el("div", { class: "card-title-preview" }),
      el("div", { class: "card-body" }),
      el("div", { class: "card-foot" }, [
        el("div", { class: "params" }, [...paramControls(d), temaControl(d)]),
        el("button", { class: "btn primary small add", type: "button", text: "+ Presentación", onclick: () => addToDeck(d.id) }),
        el("div", { class: "stamp" }),
      ]),
    ]);
  }

  function renderCatalog() {
    Object.values(state.charts).forEach((c) => c.destroy());
    state.charts = {};
    const temas = listaTemas();
    const por = Object.fromEntries(temas.map((t) => [t, []]));
    for (const c of catalog()) (por[temaDe(c.id)] = por[temaDe(c.id)] || []).push(c);
    const visibles = temas.filter((t) => por[t].length || state.temas.extras.includes(t));
    $("temas-nav").replaceChildren(...visibles.map((t) => el("a", { href: "#tema-" + slug(t), class: "tema-link" }, [t, el("span", { class: "count", text: String(por[t].length) })])),
      el("span", { class: "nuevo-tema-nav" }, [
        el("input", { type: "text", id: "nt-nav", placeholder: "Nuevo tema", "aria-label": "Nombre del tema nuevo" }),
        el("button", { class: "btn ghost small", type: "button", text: "Crear", onclick: () => crearTema($("nt-nav").value) }),
      ]));
    $("catalog").replaceChildren(...visibles.map((t) => el("div", { id: "tema-" + slug(t), class: "tema" }, [
      el("h2", { class: "group-title" }, [t,
        !por[t].length && state.temas.extras.includes(t)
          ? el("button", { class: "icon", type: "button", title: "Eliminar tema vacío", "aria-label": "Eliminar tema vacío", text: "✕", onclick: () => borrarTema(t) }) : null]),
      por[t].length ? el("div", { class: "cards" }, por[t].map(buildCard))
        : el("p", { class: "muted vacio", text: "Tema vacío: usa el selector \"Tema\" de cualquier gráfico para moverlo aquí." }),
    ])));
    for (const c of catalog()) renderCard(c.id);
  }

  /* ---------------------------------------------------------------- armado de la presentación */
  const isTable = (id) => { try { return specFor(id, {}).kind === "table"; } catch (_) { return id === "cbc_top10"; } };
  const newSlide = (items) => ({ title: "", subtitle: "", key_message: "", source: "", items });

  function addToDeck(id) {
    const d = state.deck;
    const item = { chart_id: id, params: { ...(state.params[id] || {}) }, title: "", subtitle: "" };
    const last = d.slides[d.slides.length - 1];
    const fits = last && !isTable(id) && !last.items.some((it) => isTable(it.chart_id)) && last.items.length < d.per_slide;
    if (fits) last.items.push(item); else d.slides.push(newSlide([item]));
    saveDeck();
    renderDeck();
    toast("Agregado a la presentación");
  }

  function repack() {
    const d = state.deck;
    const old = d.slides;
    const slides = [];
    for (const it of old.flatMap((s) => s.items)) {
      const last = slides[slides.length - 1];
      if (last && !isTable(it.chart_id) && !last.items.some((x) => isTable(x.chart_id)) && last.items.length < d.per_slide) last.items.push(it);
      else slides.push(newSlide([it]));
    }
    slides.forEach((s) => {
      const prev = old.find((o) => o.items[0] === s.items[0]);
      if (prev) Object.assign(s, { title: prev.title, subtitle: prev.subtitle, key_message: prev.key_message, source: prev.source });
    });
    d.slides = slides;
    saveDeck();
    renderDeck();
  }

  function move(arr, i, delta) {
    const j = i + delta;
    if (j < 0 || j >= arr.length) return;
    [arr[i], arr[j]] = [arr[j], arr[i]];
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

  function textInput(obj, key, placeholder, label) {
    const inp = el("input", { type: "text", value: obj[key] || "", placeholder: placeholder || "", "aria-label": label || placeholder });
    inp.addEventListener("input", () => { obj[key] = inp.value; saveDeck(); });
    return label ? el("label", { class: "field" }, [el("span", { text: label }), inp]) : inp;
  }

  function renderDeck() {
    const d = state.deck;
    $("deck-name").value = d.file_name || "";
    $("per-slide").value = String(d.per_slide || 2);
    const n = d.slides.reduce((a, s) => a + s.items.length, 0);
    $("deck-count").textContent = d.slides.length ? `${d.slides.length} lámina(s) · ${n} gráfico(s)` : "";
    $("deck-empty").hidden = d.slides.length > 0;
    const name = (id) => (def(id) || { nombre: id }).nombre;

    $("slides").replaceChildren(...d.slides.map((s, si) => {
      const specs = s.items.map(itemSpec);
      const tools = el("div", { class: "slide-tools" }, [
        el("button", { class: "icon", type: "button", title: "Subir lámina", "aria-label": "Subir lámina", text: "↑", onclick: () => { move(d.slides, si, -1); saveDeck(); renderDeck(); } }),
        el("button", { class: "icon", type: "button", title: "Bajar lámina", "aria-label": "Bajar lámina", text: "↓", onclick: () => { move(d.slides, si, 1); saveDeck(); renderDeck(); } }),
        el("button", { class: "icon", type: "button", title: "Eliminar lámina", "aria-label": "Eliminar lámina", text: "✕", onclick: () => { d.slides.splice(si, 1); saveDeck(); renderDeck(); } }),
      ]);
      const items = s.items.map((it, ii) => {
        const sp = specs[ii];
        const fields = [textInput(it, "title", sp.title || "Título del gráfico")];
        if (sp.kind !== "table") fields.push(textInput(it, "subtitle", sp.subtitle || "Subtítulo / unidad"));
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
      const preview = el("div", { class: "preview n" + Math.min(Math.max(s.items.length, 1), 4) },
        s.items.slice(0, 4).map((it) => el("div", { text: name(it.chart_id) })));
      return el("div", { class: "slide" }, [
        el("div", { class: "slide-head" }, [el("b", { text: `Lámina ${si + 1}` }), tools]),
        textInput(s, "title", specs[0].slide_title || "Título de la lámina", "Título de la lámina"),
        preview,
        ...items,
        el("details", {}, [
          el("summary", { text: "Subtítulo, mensaje clave y fuente" }),
          textInput(s, "subtitle", "(opcional) bajo el título", "Subtítulo"),
          textInput(s, "key_message", "(opcional) texto dentro del círculo azul", "Mensaje clave"),
          textInput(s, "source", ValtinPptx.mergeSources(specs.map((x) => x.source)) || "Fuente", "Fuente / nota al pie"),
        ]),
      ]);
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
      if (!s.items.length) slides.splice(si, 1);
    }
    saveDeck();
    renderDeck();
  }

  function resolvedDeck() {
    return {
      slides: state.deck.slides.map((s) => ({
        title: s.title, subtitle: s.subtitle, key_message: s.key_message, source: s.source,
        items: s.items.map((it) => {
          const spec = clone(specFor(it.chart_id, it.params));
          spec.id = it.chart_id;
          spec.nombre = def(it.chart_id).nombre;
          if (it.title) spec.title = it.title;
          if (it.subtitle) spec.subtitle = it.subtitle;
          return spec;
        }),
      })),
    };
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
    btn.disabled = true;
    btn.textContent = "Generando…";
    try {
      const blob = await ValtinPptx.build(resolvedDeck(), state.bundle.templates);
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
      btn.textContent = "Generar PowerPoint";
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
  function storeLocalPresets() {
    try { localStorage.setItem("valtin.presets", JSON.stringify(state.presets)); } catch (_) { /* ignorar */ }
  }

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
      const t = doc.data();
      const nuevo = { asignacion: { ...(t.asignacion || {}) }, extras: [...(t.extras || [])] };
      if (JSON.stringify(nuevo) === JSON.stringify(state.temas)) return;
      state.temas = nuevo;
      try { localStorage.setItem("valtin.temas", JSON.stringify(nuevo)); } catch (_) { /* ignorar */ }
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
      Chart.defaults.font.family = '"Times New Roman", Times, serif'; // como en el PowerPoint
      Chart.defaults.plugins.datalabels.display = false;
    }
    $("deck-name").addEventListener("input", (e) => { state.deck.file_name = e.target.value; saveDeck(); });
    $("per-slide").addEventListener("change", (e) => { state.deck.per_slide = parseInt(e.target.value, 10); saveDeck(); });
    $("btn-repack").addEventListener("click", repack);
    $("btn-build").addEventListener("click", (e) => buildPptx(e.currentTarget));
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
      $("catalog").replaceChildren(el("p", { class: "stamp err", text: "No pude cargar los datos del dashboard (" + e.message + ")." }));
      return;
    }
    // descarta de la presentación guardada los gráficos que ya no existen
    state.deck.slides = state.deck.slides.map((s) => ({ ...s, items: s.items.filter((it) => def(it.chart_id)) })).filter((s) => s.items.length);
    renderStatus();
    renderCatalog();
    renderDeck();
    connectDb();

    // los colores de los gráficos siguen el tema claro/oscuro
    const redraw = () => catalog().forEach((c) => renderCard(c.id));
    try { matchMedia("(prefers-color-scheme: dark)").addEventListener("change", redraw); } catch (_) { /* sin soporte */ }
    new MutationObserver(redraw).observe(document.documentElement, { attributes: true, attributeFilter: ["data-theme"] });
  }

  init();
}
