/* Dashboard Valtin (artefacto): catálogo de gráficos en vivo + armado de
 * presentaciones. Los datos vienen precalculados en bundle.json
 * (dashboard/export_artifact.py); el .pptx se arma en el navegador (pptx.js). */
{
  "use strict";

  const state = {
    bundle: null,
    params: {},   // chart_id -> parámetros elegidos en la tarjeta
    charts: {},   // chart_id -> instancia Chart.js
    deck: loadDeck(),
    presets: [],
    db: null,
  };

  const nf0 = new Intl.NumberFormat("es-CL", { maximumFractionDigits: 0 });
  const nf1 = new Intl.NumberFormat("es-CL", { minimumFractionDigits: 1, maximumFractionDigits: 1 });
  const nf2 = new Intl.NumberFormat("es-CL", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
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
  /** Color resuelto de una variable CSS (light-dark() incluido), para Chart.js. */
  function cssVar(name) {
    const probe = document.createElement("span");
    probe.style.color = `var(${name})`;
    document.body.append(probe);
    const c = getComputedStyle(probe).color;
    probe.remove();
    return c;
  }
  const clone = (x) => JSON.parse(JSON.stringify(x));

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
    if (!spec) throw new Error(`No hay datos para "${def(id).nombre}" con esos parámetros.`);
    return spec;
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

  function chartConfig(spec) {
    const color = (c) => "#" + c;
    const ink = cssVar("--ink"), muted = cssVar("--muted"), grid = cssVar("--grid"), card = cssVar("--card");
    if (spec.chart_type === "pie") {
      const s = spec.series[0];
      return {
        type: "pie",
        data: { labels: spec.categories, datasets: [{ data: s.values, backgroundColor: spec.point_colors.map(color), borderColor: card, borderWidth: 2 }] },
        options: {
          maintainAspectRatio: false,
          animation: false,
          layout: { padding: 24 },
          plugins: {
            legend: { position: "right", labels: { boxWidth: 12, color: ink, font: { size: 12 } } },
            datalabels: { display: (ctx) => ctx.dataset.data[ctx.dataIndex] >= 2, color: ink, anchor: "end", align: "end", offset: 2, font: { size: 11, weight: 600 }, formatter: (v) => nf1.format(v) },
            tooltip: { callbacks: { label: (c) => `${c.label}: ${nf1.format(c.raw)}%` } },
          },
        },
      };
    }
    const datasets = spec.series.map((s) => ({
      label: s.name,
      data: s.values,
      backgroundColor: spec.highlight_last
        ? s.values.map((_, i) => (i === s.values.length - 1 ? color(spec.highlight_last) : color(s.color)))
        : color(s.color || "0334CE"),
      borderWidth: s.color && s.color.toUpperCase().startsWith("E") ? 1 : 0,
      borderColor: "#c9cff2",
    }));
    const stacked = spec.chart_type === "column_stacked";
    return {
      type: "bar",
      data: { labels: flatLabels(spec.categories), datasets },
      options: {
        maintainAspectRatio: false,
        animation: false,
        scales: {
          x: { stacked, grid: { display: false }, ticks: { color: muted, autoSkip: false, maxRotation: 90, minRotation: stacked ? 90 : 0, font: { size: stacked ? 10 : 12 } } },
          y: { stacked, ticks: { color: muted, callback: (v) => nf0.format(v), font: { size: 11 } }, grid: { color: grid }, border: { display: false } },
        },
        plugins: {
          legend: { display: spec.series.length > 1, position: "bottom", labels: { color: ink, boxWidth: 10, font: { size: 12 } } },
          datalabels: stacked ? { display: false } : {
            display: true, color: "#fff", anchor: "end", align: "start", rotation: -90, clamp: true,
            font: { size: 11, weight: 700 }, formatter: (v) => nf0.format(v),
          },
          tooltip: { callbacks: {
            title: (items) => {
              const i = items[0].dataIndex;
              if (spec.categories.length && typeof spec.categories[0] === "object") {
                let k = 0;
                for (const g of spec.categories) for (const it of g.items) { if (k === i) return `Año ${g.group} · catastro ${it}`; k++; }
              }
              return items[0].label;
            },
            label: (c) => `${c.dataset.label}: ${nf0.format(c.raw)}`,
          } },
        },
      },
    };
  }

  function renderTable(box, spec) {
    const isNum = (i) => i === 2 || i === 3;
    const head = el("tr", {}, spec.columns.map((c, i) => el("th", { class: isNum(i) ? "num" : null, text: c })));
    const rows = spec.rows.map((r) => el("tr", {}, r.map((v, i) =>
      el("td", { class: [isNum(i) ? "num" : "", v === "s/i" ? "missing" : ""].join(" ").trim() || null, text: v }))));
    box.replaceChildren(el("div", { class: "table-scroll" }, el("table", { class: "vtable" }, [el("thead", {}, head), el("tbody", {}, rows)])));
  }

  function renderCard(id) {
    const card = $("card-" + id);
    const stamp = card.querySelector(".stamp");
    let spec;
    try { spec = specFor(id, state.params[id]); } catch (e) {
      stamp.className = "stamp err";
      stamp.textContent = e.message;
      return;
    }
    card.querySelector(".card-title-preview").textContent = spec.kind === "chart" ? `${spec.title} ${spec.subtitle || ""}` : spec.title;
    stamp.className = "stamp";
    const missing = spec.missing_meta && spec.missing_meta.length ? ` · faltan datos de ${spec.missing_meta.length} proyecto(s)` : "";
    stamp.textContent = `Datos al ${spec.as_of || "—"}${missing}`;
    const body = card.querySelector(".card-body");
    if (state.charts[id]) { state.charts[id].destroy(); delete state.charts[id]; }
    if (spec.kind === "table") return renderTable(body, spec);
    const box = el("div", { class: "chart-box" }, el("canvas", { role: "img", "aria-label": `${spec.title} ${spec.subtitle || ""}` }));
    body.replaceChildren(box);
    if (window.Chart) state.charts[id] = new Chart(box.querySelector("canvas"), chartConfig(spec));
  }

  /* ---------------------------------------------------------------- tarjetas */
  function paramControls(d) {
    return d.params.map((p) => {
      const cur = fullParams(d.id, state.params[d.id])[p.name];
      const opts = [];
      if (p.default === null) opts.push(el("option", { value: "", text: "Último", selected: cur === "" }));
      for (const o of p.options || []) {
        const [val, label] = Array.isArray(o) ? o : [o, String(o) + (p.name === "trimestre" ? "T" : "")];
        opts.push(el("option", { value: val, text: label, selected: String(val) === cur }));
      }
      const id = `p-${d.id}-${p.name}`;
      const input = el("select", { id }, opts);
      input.addEventListener("change", () => {
        state.params[d.id][p.name] = input.value;
        renderCard(d.id);
      });
      return el("label", { for: id }, [p.label, input]);
    });
  }

  function buildCard(d) {
    state.params[d.id] = state.params[d.id] || {};
    const wide = d.id === "cbc_revision_sectores" || d.id === "cbc_top10";
    return el("section", { class: "card" + (wide ? " wide" : ""), id: "card-" + d.id }, [
      el("div", { class: "card-head" }, [el("h3", { text: d.nombre }), el("div", { class: "src", text: "Fuente: " + d.fuente })]),
      el("div", { class: "card-title-preview" }),
      el("div", { class: "card-body" }),
      el("div", { class: "card-foot" }, [
        el("div", { class: "params" }, paramControls(d)),
        el("button", { class: "btn primary small", type: "button", text: "+ Presentación", onclick: () => addToDeck(d.id) }),
        el("div", { class: "stamp" }),
      ]),
    ]);
  }

  function renderCatalog() {
    const groups = {};
    for (const c of catalog()) (groups[c.grupo] = groups[c.grupo] || []).push(c);
    $("catalog").replaceChildren(...Object.entries(groups).map(([g, defs]) =>
      el("div", {}, [el("h2", { class: "group-title", text: g }), el("div", { class: "cards" }, defs.map(buildCard))])));
    for (const c of catalog()) renderCard(c.id);
  }

  /* ---------------------------------------------------------------- armado de la presentación */
  const isTable = (id) => id === "cbc_top10" || (def(id) && (() => { try { return specFor(id, {}).kind === "table"; } catch (_) { return false; } })());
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

  /** Parámetros distintos del valor por defecto, en palabras ("2T", "desde 2018"...). */
  function paramSummary(id, params) {
    const full = fullParams(id, params), base = fullParams(id, {});
    return def(id).params.filter((p) => full[p.name] !== base[p.name]).map((p) => {
      const o = (p.options || []).find((x) => String(Array.isArray(x) ? x[0] : x) === full[p.name]);
      const label = Array.isArray(o) ? o[1] : full[p.name] + (p.name === "trimestre" ? "T" : "");
      return `${p.label.toLowerCase()}: ${label}`;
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
    // fuera de claude.ai (prueba local): descarga normal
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

  /* ---------------------------------------------------------------- presentaciones guardadas */
  const slug = (s) => s.normalize("NFD").replace(/\p{M}/gu, "").toLowerCase().replace(/[^a-z0-9]+/g, "-").replace(/^-|-$/g, "").slice(0, 60) || "presentacion";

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
    const e = state.bundle.estado;
    const falta = e.faltan_datos_proyecto.length;
    $("st-cbc").textContent = `CBC: catastro ${e.catastro} (corte ${fmtDate(e.fecha_corte)})` + (falta ? ` · faltan datos de ${falta} proyecto(s)` : "");
    $("st-cbc").className = "chip" + (falta ? " warn" : "");
    $("st-tcn").textContent = `Dólar observado: $${nf2.format(e.tcn_hoy.valor)} al ${fmtDate(e.tcn_hoy.fecha)}`;
    $("st-gen").textContent = `Última actualización: ${fmtDate(state.bundle.generado)}.`;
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
