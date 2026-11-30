/* Dashboard Valtin: catálogo de gráficos en vivo + armado de presentaciones. */
"use strict";

Chart.register(ChartDataLabels);
Chart.defaults.font.family = '"Times New Roman", Times, serif'; // como en el PowerPoint
Chart.defaults.plugins.datalabels.display = false;

const state = {
  catalog: [],
  vintages: [],
  specs: {},      // chart_id -> último spec recibido
  params: {},     // chart_id -> parámetros elegidos en la tarjeta
  charts: {},     // chart_id -> instancia Chart.js
  deck: loadDeck(),
};

const nf0 = new Intl.NumberFormat("es-CL", { maximumFractionDigits: 0 });
const nf1 = new Intl.NumberFormat("es-CL", { minimumFractionDigits: 1, maximumFractionDigits: 1 });

/* ------------------------------------------------------------------ utilidades */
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
  const t = document.getElementById("toast");
  t.textContent = msg;
  t.className = "toast show" + (isErr ? " err" : "");
  clearTimeout(toast._t);
  toast._t = setTimeout(() => (t.className = "toast"), isErr ? 7000 : 3500);
}

async function api(path, opts = {}) {
  const r = await fetch(path, opts);
  const ctype = r.headers.get("Content-Type") || "";
  if (!r.ok) {
    let msg = `Error ${r.status}`;
    if (ctype.includes("json")) msg = (await r.json()).error || msg;
    throw new Error(msg);
  }
  return ctype.includes("json") ? r.json() : r;
}

function fmtStamp(iso) {
  if (!iso) return "";
  const d = new Date(iso);
  return d.toLocaleString("es-CL", { dateStyle: "short", timeStyle: "short" });
}

/* ------------------------------------------------------------------ estado de la presentación */
function emptyDeck() {
  return { file_name: "", per_slide: 2, slides: [] };
}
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

/* ------------------------------------------------------------------ gráficos (Chart.js) */
function flatLabels(cats) {
  if (!cats.length || typeof cats[0] !== "object") return cats;
  const out = [];
  for (const g of cats) g.items.forEach((it, i) => out.push(i === 0 ? [it, g.group] : [it, ""]));
  return out;
}

function chartConfig(spec) {
  const color = (c) => "#" + c;
  if (spec.chart_type === "pie") {
    const s = spec.series[0];
    return {
      type: "pie",
      data: { labels: spec.categories, datasets: [{ data: s.values, backgroundColor: spec.point_colors.map(color), borderColor: "#fff", borderWidth: 2 }] },
      options: {
        maintainAspectRatio: false,
        layout: { padding: 24 },
        plugins: {
          legend: { position: "right", labels: { boxWidth: 12, font: { size: 11 } } },
          datalabels: { display: true, color: "#1d2433", anchor: "end", align: "end", offset: 2, font: { size: 10, weight: 600 },
                        formatter: (v) => nf1.format(v) },
          tooltip: { callbacks: { label: (c) => `${c.label}: ${nf1.format(c.raw)}%` } },
        },
      },
    };
  }
  const labels = flatLabels(spec.categories);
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
    data: { labels, datasets },
    options: {
      maintainAspectRatio: false,
      scales: {
        x: { stacked, grid: { display: false }, ticks: { autoSkip: false, maxRotation: 90, minRotation: stacked ? 90 : 0, font: { size: stacked ? 9 : 11 } } },
        y: { stacked, ticks: { callback: (v) => nf0.format(v), font: { size: 10 } }, grid: { color: "#eef0f6" } },
      },
      plugins: {
        legend: { display: spec.series.length > 1, position: "bottom", labels: { boxWidth: 10, font: { size: 11 } } },
        datalabels: stacked ? { display: false } : {
          display: true, color: "#fff", anchor: "end", align: "start", rotation: -90, clamp: true,
          font: { size: 10, weight: 700 }, formatter: (v) => nf0.format(v),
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
  const head = el("tr", {}, spec.columns.map((c, i) => el("th", { class: i >= 2 && i <= 3 ? "num" : null, text: c })));
  const rows = spec.rows.map((r) =>
    el("tr", {}, r.map((v, i) => el("td", { class: [i >= 2 && i <= 3 ? "num" : "", v === "s/i" ? "missing" : ""].join(" ").trim() || null, text: v }))));
  box.replaceChildren(el("table", { class: "vtable" }, [el("thead", {}, head), el("tbody", {}, rows)]));
}

function renderSpec(id, spec) {
  state.specs[id] = spec;
  const card = document.getElementById("card-" + id);
  if (!card) return;
  card.querySelector(".card-title-preview").textContent = spec.kind === "chart" ? `${spec.title} ${spec.subtitle || ""}` : spec.title;
  const stamp = card.querySelector(".stamp");
  stamp.className = "stamp";
  const missing = spec.missing_meta && spec.missing_meta.length ? ` · faltan datos de ${spec.missing_meta.length} proyecto(s)` : "";
  stamp.textContent = `Datos al ${spec.as_of || "—"} · actualizado ${fmtStamp(spec.actualizado)}${missing}`;
  const body = card.querySelector(".card-body");
  if (spec.kind === "table") {
    if (state.charts[id]) { state.charts[id].destroy(); delete state.charts[id]; }
    renderTable(body, spec);
    return;
  }
  let box = body.querySelector(".chart-box");
  if (!box) { box = el("div", { class: "chart-box" }, el("canvas")); body.replaceChildren(box); }
  if (state.charts[id]) state.charts[id].destroy();
  state.charts[id] = new Chart(box.querySelector("canvas"), chartConfig(spec));
}

/* ------------------------------------------------------------------ tarjetas del catálogo */
function paramControls(def) {
  return def.params.map((p) => {
    const cur = state.params[def.id][p.name];
    let input;
    if (p.type === "vintage") {
      input = el("select", {}, state.vintages.slice().reverse().map((v) => el("option", { value: v, text: v, selected: v === (cur ?? p.default) })));
    } else if (p.type === "select") {
      const opts = [];
      if (p.default === null) opts.push(el("option", { value: "", text: "Último", selected: cur == null || cur === "" }));
      for (const o of p.options) {
        const [val, label] = Array.isArray(o) ? o : [o, String(o) + (p.name === "trimestre" ? "T" : "")];
        opts.push(el("option", { value: val, text: label, selected: String(val) === String(cur ?? p.default) }));
      }
      input = el("select", {}, opts);
    } else {
      input = el("input", { type: "number", value: cur ?? p.default, min: 1, step: 1, style: "width:80px" });
    }
    input.addEventListener("change", () => {
      const v = input.value === "" ? null : (p.type === "int" ? parseInt(input.value, 10) : input.value);
      state.params[def.id][p.name] = v;
      loadChart(def.id);
    });
    return el("label", {}, [p.label, input]);
  });
}

function buildCard(def) {
  state.params[def.id] = state.params[def.id] || {};
  const card = el("section", { class: "card" + (def.id === "cbc_revision_sectores" || def.id === "cbc_top10" ? " wide" : ""), id: "card-" + def.id }, [
    el("div", { class: "card-head" }, [
      el("div", {}, [el("h3", { text: def.nombre }), el("div", { class: "src", text: "Fuente: " + def.fuente })]),
    ]),
    el("div", { class: "card-title-preview" }),
    el("div", { class: "card-body" }, el("div", { class: "chart-box" }, el("canvas"))),
    el("div", { class: "card-foot" }, [
      el("div", { class: "params" }, paramControls(def)),
      el("button", { class: "btn ghost small", text: "Actualizar", title: "Vuelve a consultar sus fuentes", onclick: (e) => refreshChart(def.id, e.currentTarget) }),
      el("button", { class: "btn primary small", text: "+ Presentación", onclick: () => addToDeck(def.id) }),
      el("div", { class: "stamp" }),
    ]),
  ]);
  return card;
}

function renderCatalog() {
  const root = document.getElementById("catalog");
  const groups = {};
  for (const c of state.catalog) (groups[c.grupo] = groups[c.grupo] || []).push(c);
  root.replaceChildren(...Object.entries(groups).map(([g, defs]) =>
    el("div", {}, [el("h2", { class: "group-title", text: g }), el("div", { class: "cards" }, defs.map(buildCard))])));
}

async function loadChart(id) {
  const card = document.getElementById("card-" + id);
  card.classList.add("loading");
  try {
    const q = encodeURIComponent(JSON.stringify(state.params[id] || {}));
    renderSpec(id, await api(`/api/chart/${id}?params=${q}`));
  } catch (e) {
    const s = card.querySelector(".stamp");
    s.className = "stamp err";
    s.textContent = e.message;
  } finally {
    card.classList.remove("loading");
  }
}

async function refreshChart(id, btn) {
  btn.disabled = true;
  const card = document.getElementById("card-" + id);
  card.classList.add("loading");
  try {
    const spec = await api(`/api/chart/${id}/refresh`, {
      method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ params: state.params[id] || {} }),
    });
    renderSpec(id, spec);
    toast(`Actualizado: ${spec.nombre}`);
  } catch (e) {
    toast(e.message, true);
  } finally {
    btn.disabled = false;
    card.classList.remove("loading");
  }
}

/* ------------------------------------------------------------------ armado de la presentación */
function isTable(id) {
  return (state.specs[id] && state.specs[id].kind === "table") || id === "cbc_top10";
}

function addToDeck(id) {
  const d = state.deck;
  const item = { chart_id: id, params: { ...(state.params[id] || {}) }, title: "", subtitle: "" };
  const last = d.slides[d.slides.length - 1];
  const fits = last && !isTable(id) && !last.items.some((it) => isTable(it.chart_id)) && last.items.length < d.per_slide;
  if (fits) last.items.push(item);
  else d.slides.push({ title: "", subtitle: "", key_message: "", source: "", items: [item] });
  saveDeck();
  renderDeck();
  toast("Agregado a la presentación");
}

function repack() {
  const d = state.deck;
  const old = d.slides;
  const items = old.flatMap((s) => s.items);
  const slides = [];
  for (const it of items) {
    const last = slides[slides.length - 1];
    if (last && !isTable(it.chart_id) && !last.items.some((x) => isTable(x.chart_id)) && last.items.length < d.per_slide) last.items.push(it);
    else slides.push({ title: "", subtitle: "", key_message: "", source: "", items: [it] });
  }
  // conserva los textos de las láminas cuyo primer gráfico no cambió
  slides.forEach((s, i) => {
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

function textInput(obj, key, placeholder, label) {
  const inp = el("input", { type: "text", value: obj[key] || "", placeholder: placeholder || "", "aria-label": label });
  inp.addEventListener("input", () => { obj[key] = inp.value; saveDeck(); });
  return label ? el("label", { class: "field" }, [el("span", { text: label }), inp]) : inp;
}

function defaultSource(slide) {
  const seen = new Set();
  const parts = [];
  for (const it of slide.items) {
    const s = state.specs[it.chart_id];
    for (const sent of ((s && s.source) || "").split(/(?<=\.)\s+/)) {
      const k = sent.trim().toLowerCase();
      if (k && !seen.has(k)) { seen.add(k); parts.push(sent.trim()); }
    }
  }
  return parts.filter((p) => !/^fuente/i.test(p)).concat(parts.filter((p) => /^fuente/i.test(p))).join(" ");
}

function renderDeck() {
  const d = state.deck;
  document.getElementById("deck-name").value = d.file_name || "";
  document.getElementById("per-slide").value = String(d.per_slide || 2);
  const n = d.slides.reduce((a, s) => a + s.items.length, 0);
  document.getElementById("deck-count").textContent = d.slides.length ? `${d.slides.length} lámina(s) · ${n} gráfico(s)` : "";
  document.getElementById("deck-empty").hidden = d.slides.length > 0;

  const root = document.getElementById("slides");
  root.replaceChildren(...d.slides.map((s, si) => {
    const spec0 = state.specs[s.items[0] && s.items[0].chart_id] || {};
    const over = s.items.length > 4;
    const tools = el("div", { class: "slide-tools" }, [
      el("button", { class: "icon", title: "Subir lámina", text: "↑", onclick: () => { move(d.slides, si, -1); saveDeck(); renderDeck(); } }),
      el("button", { class: "icon", title: "Bajar lámina", text: "↓", onclick: () => { move(d.slides, si, 1); saveDeck(); renderDeck(); } }),
      el("button", { class: "icon", title: "Eliminar lámina", text: "✕", onclick: () => { d.slides.splice(si, 1); saveDeck(); renderDeck(); } }),
    ]);
    const items = s.items.map((it, ii) => {
      const sp = state.specs[it.chart_id] || {};
      const def = state.catalog.find((c) => c.id === it.chart_id) || { nombre: it.chart_id };
      const fields = [textInput(it, "title", sp.title || "Título del gráfico", null)];
      if (sp.kind !== "table") fields.push(textInput(it, "subtitle", sp.subtitle || "Subtítulo / unidad", null));
      return el("div", { class: "item" }, [
        el("div", { class: "item-head" }, [
          el("span", { text: def.nombre }),
          el("span", { class: "slide-tools" }, [
            el("button", { class: "icon", title: "Mover antes", text: "↑", onclick: () => moveItem(si, ii, -1) }),
            el("button", { class: "icon", title: "Mover después", text: "↓", onclick: () => moveItem(si, ii, 1) }),
            el("button", { class: "icon", title: "Quitar", text: "✕", onclick: () => { s.items.splice(ii, 1); if (!s.items.length) d.slides.splice(si, 1); saveDeck(); renderDeck(); } }),
          ]),
        ]),
        ...fields,
      ]);
    });
    const preview = el("div", { class: "preview n" + Math.min(Math.max(s.items.length, 1), 4) },
      s.items.slice(0, 4).map((it) => el("div", { text: (state.catalog.find((c) => c.id === it.chart_id) || {}).nombre || it.chart_id })));
    return el("div", { class: "slide" + (over ? " over" : "") }, [
      el("div", { class: "slide-head" }, [el("b", { text: `Lámina ${si + 1}` }), tools]),
      textInput(s, "title", spec0.slide_title || "Título de la lámina", "Título de la lámina"),
      preview,
      ...items,
      el("details", {}, [
        el("summary", { text: "Subtítulo, mensaje clave y fuente" }),
        textInput(s, "subtitle", "(opcional) bajo el título", "Subtítulo"),
        textInput(s, "key_message", "(opcional) texto dentro del círculo azul", "Mensaje clave"),
        textInput(s, "source", defaultSource(s) || "Fuente", "Fuente / nota al pie"),
      ]),
    ]);
  }));
}

function moveItem(si, ii, delta) {
  const slides = state.deck.slides;
  const s = slides[si];
  const j = ii + delta;
  if (j >= 0 && j < s.items.length) { move(s.items, ii, delta); }
  else {
    // pasa el gráfico a la lámina anterior / siguiente
    const ti = si + (delta < 0 ? -1 : 1);
    if (ti < 0 || ti >= slides.length) return;
    const [it] = s.items.splice(ii, 1);
    if (delta < 0) slides[ti].items.push(it); else slides[ti].items.unshift(it);
    if (!s.items.length) slides.splice(si, 1);
  }
  saveDeck();
  renderDeck();
}

async function buildPptx(btn) {
  const d = state.deck;
  if (!d.slides.length) return toast("La presentación no tiene gráficos.", true);
  const tooMany = d.slides.findIndex((s) => s.items.length > 4);
  if (tooMany >= 0) return toast(`La lámina ${tooMany + 1} tiene más de 4 gráficos.`, true);
  btn.disabled = true;
  btn.textContent = "Generando…";
  try {
    const r = await api("/api/build", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(d) });
    const blob = await r.blob();
    const name = (d.file_name || "Presentación Valtin").replace(/\.pptx$/i, "") + ".pptx";
    const a = el("a", { href: URL.createObjectURL(blob), download: name });
    document.body.append(a);
    a.click();
    setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 2000);
    toast(`Listo: ${name}`);
  } catch (e) {
    toast(e.message, true);
  } finally {
    btn.disabled = false;
    btn.textContent = "Generar PowerPoint";
  }
}

/* ------------------------------------------------------------------ presentaciones guardadas */
async function loadPresets(selectName) {
  const { presets } = await api("/api/presets");
  state.presets = presets;
  const sel = document.getElementById("preset-select");
  sel.replaceChildren(el("option", { value: "", text: "Presentaciones guardadas…" }),
    ...presets.map((p) => el("option", { value: p.name, text: p.name, selected: p.name === selectName })));
}

/* ------------------------------------------------------------------ CBC: estado, PDF y datos de proyectos */
async function loadCbcStatus() {
  const s = await api("/api/cbc/status");
  const chip = document.getElementById("cbc-status");
  const falta = s.faltan_datos_proyecto.length;
  chip.textContent = `CBC: último catastro ${s.ultimo_txt || "—"}` + (falta ? ` · faltan datos de ${falta} proyecto(s)` : "");
  chip.className = "chip" + (falta ? " warn" : "");
  chip.onclick = falta ? openProjects : null;
  chip.title = s.fuente ? `Fuente: ${s.fuente} · corte ${s.fecha_corte}` : "";
}

async function uploadPdf(file) {
  toast("Leyendo el informe…");
  try {
    const r = await api("/api/cbc/upload", { method: "POST", headers: { "X-Filename": encodeURIComponent(file.name) }, body: file });
    const msg = `${r.reemplazado ? "Actualizado" : "Agregado"} catastro ${r.vintage}: quinquenio USD ${nf0.format(r.quinquenio)} MM, ${r.n_proyectos} proyectos.`;
    toast(msg + (r.advertencias.length ? " " + r.advertencias.join(" ") : ""), r.advertencias.length > 0);
    const cat = await api("/api/catalog");
    state.vintages = cat.vintages;
    renderCatalog();
    await Promise.all(state.catalog.map((c) => loadChart(c.id)));
    await loadCbcStatus();
    renderDeck();
    if (r.estado.faltan_datos_proyecto.length) openProjects();
  } catch (e) {
    toast(e.message, true);
  }
}

async function openProjects() {
  const dlg = document.getElementById("projects-dialog");
  const { top } = await api("/api/meta/projects");
  const table = document.getElementById("projects-table");
  const head = el("tr", {}, ["Nombre en el PDF", "Sector", "Quinq.", "Nombre a mostrar", "Inv. total", "Tipología", "Origen", "Etapa", ""].map((h) => el("th", { text: h })));
  const topN = (state.params.cbc_top10 && state.params.cbc_top10.n) || 10;
  const rows = top.map((p, rank) => {
    const m = p.meta || {};
    const inputs = {
      display: el("input", { value: m.display || p.name_pdf.replace(/…$/, ""), style: "min-width:220px" }),
      total: el("input", { value: m.total ?? "", style: "width:80px" }),
      tipologia: el("input", { value: m.tipologia || "", style: "min-width:200px" }),
      origen: el("input", { value: m.origen || "", style: "width:80px" }),
      etapa: el("input", { value: m.etapa || "", style: "width:100px" }),
    };
    // sólo se marcan en rojo los que entran al top N que se muestra
    const missing = rank < topN && !(m.total && m.tipologia && m.origen && m.etapa);
    const save = el("button", { class: "btn primary small", type: "button", text: "Guardar", onclick: async () => {
      try {
        const body = { name_pdf: p.name_pdf };
        for (const [k, inp] of Object.entries(inputs)) body[k] = inp.value.trim();
        await api("/api/meta/projects", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(body) });
        tr.classList.remove("missing");
        toast("Datos del proyecto guardados");
        await loadChart("cbc_top10");
        await loadCbcStatus();
      } catch (e) { toast(e.message, true); }
    } });
    const tr = el("tr", { class: missing ? "missing" : null }, [
      el("td", { text: p.name_pdf }), el("td", { text: p.sector }), el("td", { text: nf0.format(p.quinquenio) }),
      ...Object.values(inputs).map((i) => el("td", {}, i)), el("td", {}, save),
    ]);
    return tr;
  });
  table.replaceChildren(el("thead", {}, head), el("tbody", {}, rows));
  dlg.showModal();
}

/* ------------------------------------------------------------------ inicio */
async function init() {
  document.getElementById("deck-name").addEventListener("input", (e) => { state.deck.file_name = e.target.value; saveDeck(); });
  document.getElementById("per-slide").addEventListener("change", (e) => { state.deck.per_slide = parseInt(e.target.value, 10); saveDeck(); });
  document.getElementById("btn-repack").addEventListener("click", repack);
  document.getElementById("btn-build").addEventListener("click", (e) => buildPptx(e.currentTarget));
  document.getElementById("btn-clear").addEventListener("click", () => {
    if (!state.deck.slides.length || confirm("¿Vaciar la presentación?")) { state.deck = emptyDeck(); saveDeck(); renderDeck(); }
  });
  document.getElementById("btn-projects").addEventListener("click", openProjects);
  document.getElementById("pdf-input").addEventListener("change", (e) => { if (e.target.files[0]) uploadPdf(e.target.files[0]); e.target.value = ""; });
  document.getElementById("btn-preset-save").addEventListener("click", async () => {
    const name = prompt("Nombre para guardar esta presentación:", state.deck.file_name || "");
    if (!name) return;
    try {
      await api("/api/presets", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ name, deck: state.deck }) });
      await loadPresets(name);
      toast("Presentación guardada");
    } catch (e) { toast(e.message, true); }
  });
  document.getElementById("btn-preset-load").addEventListener("click", () => {
    const name = document.getElementById("preset-select").value;
    const p = (state.presets || []).find((x) => x.name === name);
    if (!p) return toast("Elige una presentación guardada.", true);
    state.deck = JSON.parse(JSON.stringify(p.deck));
    saveDeck();
    renderDeck();
    toast(`Abierta: ${name}`);
  });
  document.getElementById("btn-preset-del").addEventListener("click", async () => {
    const name = document.getElementById("preset-select").value;
    if (!name || !confirm(`¿Eliminar "${name}"?`)) return;
    await api("/api/presets/" + encodeURIComponent(name), { method: "DELETE" });
    await loadPresets();
  });

  try {
    const cat = await api("/api/catalog");
    state.catalog = cat.charts;
    state.vintages = cat.vintages;
    renderCatalog();
    renderDeck();
    await Promise.all([loadCbcStatus(), loadPresets(), ...state.catalog.map((c) => loadChart(c.id))]);
    renderDeck(); // con los títulos por defecto ya cargados
  } catch (e) {
    toast("No pude conectarme al servidor del dashboard: " + e.message, true);
  }
}

init();
