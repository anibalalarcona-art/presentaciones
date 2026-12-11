/* Generador de presentaciones Valtin en el navegador.
 *
 * Port de dashboard/pptx_builder.py: parte del deck base Valtin (masters y
 * layouts), crea una lámina "1 Columna" por cada lámina pedida y en ella
 * gráficos NATIVOS de PowerPoint con su planilla Excel EMBEBIDA, usando como
 * formato las plantillas congeladas del deck de referencia. Igual que
 * python-pptx replace_data(): se reescriben sólo los datos de cada serie
 * (c:tx, c:cat, c:val) y la planilla, sin tocar el formato.
 *
 * Requiere JSZip y SheetJS (XLSX) cargados como globales.
 */
(function (global) {
  "use strict";

  const NS = {
    a: "http://schemas.openxmlformats.org/drawingml/2006/main",
    c: "http://schemas.openxmlformats.org/drawingml/2006/chart",
    r: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    p: "http://schemas.openxmlformats.org/presentationml/2006/main",
    ct: "http://schemas.openxmlformats.org/package/2006/content-types",
    pr: "http://schemas.openxmlformats.org/package/2006/relationships",
  };
  const REL = {
    slide: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide",
    layout: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout",
    chart: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart",
    pkg: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/package",
    image: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
  };
  const CT = {
    slide: "application/vnd.openxmlformats-officedocument.presentationml.slide+xml",
    chart: "application/vnd.openxmlformats-officedocument.drawingml.chart+xml",
    xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  };
  const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
  const LAYOUT_NAME = "1 Columna";

  // Fuente, tamaños y geometría: vienen de dashboard/style.py (bundle.json)
  let STYLE = null;
  // Si no es null, build() y buildInforme() anotan aquí cada gráfico, tabla y leyenda
  // tal como quedan en el PowerPoint (el Excel de gráficos se arma con eso)
  let SINK = null;
  const AFTER_EXTERNAL_DATA = ["printSettings", "userShapes", "extLst"];

  class BuildError extends Error {}

  /* ------------------------------------------------------------ utilidades XML */
  const esc = (s) => String(s ?? "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

  function parse(xml) {
    const doc = new DOMParser().parseFromString(xml, "application/xml");
    const err = doc.getElementsByTagName("parsererror")[0];
    if (err) throw new BuildError("XML inválido: " + err.textContent.slice(0, 200));
    return doc;
  }
  const serialize = (doc) => XML_DECL + new XMLSerializer().serializeToString(doc.documentElement);

  /** Hijos directos con un nombre local (y namespace) dados. */
  function kids(el, ns, name) {
    const out = [];
    for (let n = el.firstElementChild; n; n = n.nextElementSibling) if (n.namespaceURI === ns && n.localName === name) out.push(n);
    return out;
  }
  const kid = (el, ns, name) => kids(el, ns, name)[0] || null;
  /** Ruta de hijos directos, p.ej. path(cs, "c:chart/c:title/c:tx/c:rich"). */
  function path(el, p) {
    let cur = el;
    for (const step of p.split("/")) {
      const [pre, name] = step.split(":");
      cur = cur && kid(cur, NS[pre], name);
    }
    return cur;
  }
  /** Parsea un fragmento con los prefijos a/c/r y lo devuelve importado en `doc`. */
  function frag(doc, xml) {
    const w = parse(`<w xmlns:a="${NS.a}" xmlns:c="${NS.c}" xmlns:r="${NS.r}">${xml}</w>`).documentElement;
    return doc.importNode(w.firstElementChild, true);
  }
  function el(doc, ns, qname, attrs = {}) {
    const n = doc.createElementNS(NS[ns], qname);
    for (const [k, v] of Object.entries(attrs)) n.setAttribute(k, v);
    return n;
  }

  function colLetter(i) { // 0 -> A
    let s = "";
    for (i += 1; i > 0; i = Math.floor((i - 1) / 26)) s = String.fromCharCode(65 + ((i - 1) % 26)) + s;
    return s;
  }

  /* ------------------------------------------------------------ datos del gráfico */
  /** Categorías planas o de dos niveles ({group, items}) -> hojas y grupos. */
  function flatCats(spec) {
    const cats = spec.categories || [];
    if (cats.length && typeof cats[0] === "object") {
      const leaves = [], parents = [];
      for (const g of cats) {
        parents.push({ idx: leaves.length, label: String(g.group) });
        for (const it of g.items) leaves.push(String(it));
      }
      return { depth: 2, leaves, parents };
    }
    if (spec.cat_type === "date") return { depth: 1, leaves: cats.map(String), parents: [], dates: cats.map(excelSerial) };
    return { depth: 1, leaves: cats.map(String), parents: [] };
  }

  /** "2026-03-31" -> número de serie de Excel (días desde 1899-12-30). */
  function excelSerial(iso) {
    const [y, m, d] = String(iso).slice(0, 10).split("-").map(Number);
    return Math.round((Date.UTC(y, m - 1, d || 1) - Date.UTC(1899, 11, 30)) / 86400000);
  }

  /** Planilla embebida con el mismo diseño que python-pptx. */
  function workbook(spec, catFormat) {
    const { depth, leaves, parents, dates } = flatCats(spec);
    const fmt = spec.number_format || "General";
    const ws = {};
    const put = (r, c, v, z) => {
      if (v === null || v === undefined) return;
      const cell = typeof v === "number" ? { t: "n", v } : { t: "s", v: String(v) };
      if (z && cell.t === "n") cell.z = z;
      ws[colLetter(c) + (r + 1)] = cell;
    };
    spec.series.forEach((s, j) => put(0, depth + j, s.name));
    const parentAt = new Map(parents.map((p) => [p.idx, p.label]));
    leaves.forEach((leaf, i) => {
      if (depth === 2) { put(i + 1, 0, parentAt.get(i)); put(i + 1, 1, leaf); }
      else if (dates) put(i + 1, 0, dates[i], catFormat || "yyyy-mm-dd");
      else put(i + 1, 0, leaf);
      spec.series.forEach((s, j) => put(i + 1, depth + j, s.values[i], fmt));
    });
    ws["!ref"] = `A1:${colLetter(depth + spec.series.length - 1)}${leaves.length + 1}`;
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Sheet1");
    return XLSX.write(wb, { bookType: "xlsx", type: "array" });
  }

  function catXml(spec, catFormat) {
    const { depth, leaves, parents, dates } = flatCats(spec);
    const n = leaves.length;
    const pts = (arr) => arr.map((v, i) => `<c:pt idx="${i}"><c:v>${esc(v)}</c:v></c:pt>`).join("");
    if (dates) {
      return `<c:cat><c:numRef><c:f>Sheet1!$A$2:$A$${n + 1}</c:f><c:numCache><c:formatCode>${esc(catFormat || "mmm-yy")}</c:formatCode>` +
        `<c:ptCount val="${n}"/>${pts(dates)}</c:numCache></c:numRef></c:cat>`;
    }
    if (depth === 1) {
      return `<c:cat><c:strRef><c:f>Sheet1!$A$2:$A$${n + 1}</c:f><c:strCache><c:ptCount val="${n}"/>${pts(leaves)}</c:strCache></c:strRef></c:cat>`;
    }
    const par = parents.map((p) => `<c:pt idx="${p.idx}"><c:v>${esc(p.label)}</c:v></c:pt>`).join("");
    return `<c:cat><c:multiLvlStrRef><c:f>Sheet1!$A$2:$B$${n + 1}</c:f><c:multiLvlStrCache><c:ptCount val="${n}"/>` +
      `<c:lvl>${pts(leaves)}</c:lvl><c:lvl>${par}</c:lvl></c:multiLvlStrCache></c:multiLvlStrRef></c:cat>`;
  }

  function writeSeries(doc, spec) {
    const sers = Array.from(doc.getElementsByTagNameNS(NS.c, "ser"));
    if (!sers.length) throw new BuildError(`La plantilla ${spec.template} no tiene series.`);
    while (sers.length < spec.series.length) {
      const last = sers[sers.length - 1];
      if (spec.ultima_destacada && sers.length >= 2) {
        // la última serie de la plantilla (destacada, con rótulos) sigue al final: las que
        // sobran copian el estilo de la penúltima y van antes de ella
        const copy = sers[sers.length - 2].cloneNode(true);
        last.parentNode.insertBefore(copy, last);
        sers.splice(sers.length - 1, 0, copy);
        continue;
      }
      const copy = last.cloneNode(true);
      last.parentNode.insertBefore(copy, last.nextSibling);
      sers.push(copy);
    }
    while (sers.length > spec.series.length) {
      // con "ultima_destacada" se conserva la última de la plantilla (destacada, con rótulos)
      if (spec.ultima_destacada && sers.length >= 2) sers.splice(sers.length - 2, 1)[0].remove();
      else sers.pop().remove();
    }

    const { depth, leaves } = flatCats(spec);
    const n = leaves.length;
    const fmt = esc(spec.number_format || "General");
    const cat = catXml(spec, catFormatOf(doc));
    spec.series.forEach((s, j) => {
      const ser = sers[j];
      const col = colLetter(depth + j);
      kid(ser, NS.c, "idx").setAttribute("val", j);
      kid(ser, NS.c, "order").setAttribute("val", j);
      const tx = frag(doc, `<c:tx><c:strRef><c:f>Sheet1!$${col}$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>${esc(s.name)}</c:v></c:pt></c:strCache></c:strRef></c:tx>`);
      const pts = s.values.map((v, i) => (v === null || v === undefined ? "" : `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`)).join("");
      const val = frag(doc, `<c:val><c:numRef><c:f>Sheet1!$${col}$2:$${col}$${n + 1}</c:f><c:numCache><c:formatCode>${s.number_format ? esc(s.number_format) : fmt}</c:formatCode><c:ptCount val="${n}"/>${pts}</c:numCache></c:numRef></c:val>`);
      replaceOrInsert(ser, "tx", tx, ["spPr", "explosion", "invertIfNegative", "pictureOptions", "dPt", "dLbls", "trendline", "errBars", "cat", "val"]);
      replaceOrInsert(ser, "cat", frag(doc, cat), ["val", "smooth", "shape", "extLst"]);
      replaceOrInsert(ser, "val", val, ["smooth", "shape", "extLst"]);
      if (s.color) setSeriesColor(doc, ser, s.color);
    });
    if (spec.ultima_destacada && sers.length >= 3) rotulosIntermedios(doc, spec, sers);
    else sers.forEach(sinAjustesPorPunto);
    spec.series.forEach((s, j) => rotuloAlUltimo(sers[j], s));
  }
  /**
   * Línea con un solo número (la serie sin rótulos y un rótulo suelto, p. ej. el 2026 del
   * balance acumulado): en la plantilla marca el último dato de entonces; pasa al último
   * dato disponible.
   */
  function rotuloAlUltimo(ser, s) {
    if (!ser || !s || ser.parentNode.localName !== "lineChart") return;
    const dl = kid(ser, NS.c, "dLbls");
    const sv = dl && kid(dl, NS.c, "showVal");
    if (!dl || (sv && /^(1|true)$/.test(sv.getAttribute("val")))) return;
    const vis = kids(dl, NS.c, "dLbl").filter((p) => !kid(p, NS.c, "delete"));
    if (vis.length !== 1) return;
    let ult = -1;
    s.values.forEach((v, i) => { if (v !== null && v !== undefined) ult = i; });
    if (ult >= 0) kid(vis[0], NS.c, "idx").setAttribute("val", ult);
  }
  /**
   * Serie rotulada entera (showVal en la serie): los rótulos sueltos por punto de la
   * plantilla (corridos a mano, o en otro color) se ajustaron a otros datos; se quitan
   * y todos quedan como el de la serie.
   */
  function sinAjustesPorPunto(ser) {
    const dl = kid(ser, NS.c, "dLbls");
    const sv = dl && kid(dl, NS.c, "showVal");
    if (!sv || !/^(1|true)$/.test(sv.getAttribute("val"))) return;
    for (const p of kids(dl, NS.c, "dLbl")) {
      if (kid(p, NS.c, "delete")) continue;
      if (path(p, "c:layout/c:manualLayout") || kid(p, NS.c, "txPr")) p.remove();
    }
  }

  /**
   * Con "ultima_destacada" van rotuladas la primera y la última serie. Las intermedias
   * no llevan rótulos por punto (los que trae la plantilla corresponden a otros datos),
   * salvo el primer dato de cada categoría cuando falta en la primera serie.
   */
  function rotulosIntermedios(doc, spec, sers) {
    let modelo = null, modeloDl = null;
    for (const ser of sers.slice(1, -1)) {
      const dl = kid(ser, NS.c, "dLbls");
      if (!dl) continue;
      for (const p of kids(dl, NS.c, "dLbl")) { if (!modelo) { modelo = p.cloneNode(true); modeloDl = dl; } p.remove(); }
    }
    if (!modelo) return;
    const vacio = modeloDl.cloneNode(true);
    const s0 = spec.series[0].values;
    const nul = (v) => v === null || v === undefined;
    s0.forEach((v, i) => {
      if (!nul(v)) return;
      const j = spec.series.findIndex((s) => !nul(s.values[i]));
      if (j <= 0 || j >= sers.length - 1) return;
      let dl = kid(sers[j], NS.c, "dLbls");
      if (!dl) {
        // serie sin rótulos en la plantilla: los de la serie de donde salió el modelo (apagados)
        dl = vacio.cloneNode(true);
        replaceOrInsert(sers[j], "dLbls", dl, ["trendline", "errBars", "cat", "val", "smooth", "shape", "extLst"]);
      }
      const p = modelo.cloneNode(true);
      kid(p, NS.c, "idx").setAttribute("val", i);
      // i crece: cada rótulo va tras los anteriores (los dLbl preceden al resto de dLbls)
      dl.insertBefore(p, firstNonDLbl(dl));
    });
  }
  function firstNonDLbl(dl) {
    for (let c = dl.firstChild; c; c = c.nextSibling) if (c.nodeType === 1 && c.localName !== "dLbl") return c;
    return null;
  }

  /** Formato de fecha del eje de categorías de la plantilla (p.ej. "mmm-yy"). */
  function catFormatOf(doc) {
    for (const nc of Array.from(doc.getElementsByTagNameNS(NS.c, "numCache"))) {
      if (nc.parentNode.parentNode.localName === "cat") {
        const fc = kid(nc, NS.c, "formatCode");
        if (fc && fc.textContent && fc.textContent !== "General") return fc.textContent;
      }
    }
    return "d-mmm-yy";
  }

  /** Eje de valores: mínimo, máximo, intervalo y formato fijados por el gráfico
   *  (spec.axis), p.ej. para que una paridad cerca de 1,10 no parta de 0. */
  function setValueAxis(doc, axis) {
    const ax = doc.getElementsByTagNameNS(NS.c, "valAx")[0];
    if (!ax || !axis) return;
    const scaling = kid(ax, NS.c, "scaling");
    ["max", "min"].forEach((t) => { const old = kid(scaling, NS.c, t); if (old) old.remove(); });
    const after = kid(scaling, NS.c, "orientation");
    const ins = (node) => scaling.insertBefore(node, after ? after.nextSibling : scaling.firstChild);
    if (axis.min !== undefined && axis.min !== null) ins(frag(doc, `<c:min val="${axis.min}"/>`));
    if (axis.max !== undefined && axis.max !== null) ins(frag(doc, `<c:max val="${axis.max}"/>`));
    if (axis.format) {
      const nf = frag(doc, `<c:numFmt formatCode="${esc(axis.format)}" sourceLinked="0"/>`);
      const old = kid(ax, NS.c, "numFmt");
      if (old) ax.replaceChild(nf, old);
      else ax.insertBefore(nf, ["majorTickMark", "minorTickMark", "tickLblPos", "spPr", "txPr", "crossAx"].map((t) => kid(ax, NS.c, t)).find(Boolean) || null);
    }
    if (axis.major) {
      const old = kid(ax, NS.c, "majorUnit");
      const mu = frag(doc, `<c:majorUnit val="${axis.major}"/>`);
      if (old) ax.replaceChild(mu, old);
      else {
        const cb = kid(ax, NS.c, "crossBetween");
        ax.insertBefore(mu, cb ? cb.nextSibling : null);
      }
    }
  }

  /** Color de una serie: relleno (barras, áreas) o línea (gráficos de líneas). */
  function setSeriesColor(doc, ser, color) {
    const isLine = ser.parentNode.localName === "lineChart";
    let spPr = kid(ser, NS.c, "spPr");
    if (!spPr) {
      spPr = el(doc, "c", "c:spPr");
      const anchor = ["explosion", "invertIfNegative", "pictureOptions", "marker", "dPt", "dLbls", "trendline", "errBars", "cat", "val"]
        .map((t) => kid(ser, NS.c, t)).find(Boolean);
      ser.insertBefore(spPr, anchor || null);
    }
    let target = spPr;
    if (isLine) {
      target = kid(spPr, NS.a, "ln");
      if (!target) target = spPr.appendChild(el(doc, "a", "a:ln"));
    }
    const fills = ["noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"];
    const old = fills.map((t) => kid(target, NS.a, t)).find(Boolean);
    const sf = frag(doc, `<a:solidFill><a:srgbClr val="${esc(color)}"/></a:solidFill>`);
    if (old) target.replaceChild(sf, old);
    else if (isLine) target.insertBefore(sf, target.firstElementChild);
    else target.insertBefore(sf, kid(target, NS.a, "ln") || kid(target, NS.a, "effectLst") || null);
  }

  /** Reemplaza el hijo <c:name>; si no existe lo inserta antes del primero de `before`. */
  function replaceOrInsert(parent, name, node, before) {
    const old = kid(parent, NS.c, name);
    if (old) return parent.replaceChild(node, old);
    for (const b of before) {
      const anchor = kid(parent, NS.c, b);
      if (anchor) return parent.insertBefore(node, anchor);
    }
    parent.appendChild(node);
  }

  function setChartTitle(doc, title, subtitle) {
    const rich = path(doc.documentElement, "c:chart/c:title/c:tx/c:rich");
    if (!rich) return;
    const paras = kids(rich, NS.a, "p");
    const setRuns = (p, texts) => {
      const runs = kids(p, NS.a, "r");
      const proto = runs[0] ? runs[0].cloneNode(true) : null;
      runs.forEach((r) => r.remove());
      kids(p, NS.a, "br").forEach((b) => b.remove());
      const end = kid(p, NS.a, "endParaRPr");
      for (const t of texts) {
        let r;
        if (proto) r = proto.cloneNode(true);
        else { r = el(doc, "a", "a:r"); r.appendChild(el(doc, "a", "a:t")); }
        kid(r, NS.a, "t").textContent = t;
        if (end) p.insertBefore(r, end); else p.appendChild(r);
      }
    };
    if (paras.length >= 2) {
      setRuns(paras[0], [title]);
      if (subtitle) setRuns(paras[paras.length - 1], [subtitle]);
      else paras[paras.length - 1].remove();
      paras.slice(1, -1).forEach((p) => p.remove());
    } else {
      setRuns(paras[0], subtitle ? [title + " ", subtitle] : [title]);
    }
  }

  /** Ancho de un texto en Arial negrita, en pt (métricas de Arial, en milésimas de em). */
  const ANCHO_ARIAL_NEGRITA = {238: "'", 278: " ,./I\\ijlíÍ", 280: "|", 333: "!()-:;[]`ft", 389: "*r{}", 474: '"', 500: "z",
    556: "#$0123456789J_aceksvxyáé", 584: "+<=>^~", 611: "?FLTZbdghnopquóúñü", 667: "EPSVXYÉ", 722: "&ABCDHKNRUÁÚÑ",
    778: "GOQwÓ", 833: "M", 889: "%m", 944: "W", 975: "@"};
  const anchoChar = {};
  for (const [w, cs] of Object.entries(ANCHO_ARIAL_NEGRITA)) for (const c of cs) anchoChar[c] = +w;
  function anchoArialNegrita(texto, sz) {
    let w = 0;
    for (const c of String(texto)) w += anchoChar[c] || 611;
    return (w / 1000) * sz;
  }
  /**
   * Tamaño (pt, de a medio punto) para que el título más largo de una familia de gráficos
   * quepa en una línea: PowerPoint parte el título cuando pasa de ~80% del ancho del gráfico
   * (se usa 75%). Nunca más grande que el de la plantilla.
   */
  function tamTituloUnaLinea(titulos, anchoPt, actual) {
    const w = Math.max(...titulos.map((t) => anchoArialNegrita(t, 1)));
    return Math.min(actual, Math.max(7, Math.floor((2 * 0.75 * anchoPt) / w) / 2));
  }
  function tituloUnaLinea(doc, titulos, anchoPt) {
    const rich = path(doc.documentElement, "c:chart/c:title/c:tx/c:rich");
    if (!rich) return;
    const rprs = ["rPr", "defRPr", "endParaRPr"].flatMap((t) => Array.from(rich.getElementsByTagNameNS(NS.a, t)));
    const conSz = rprs.find((r) => r.getAttribute("sz"));
    const sz = tamTituloUnaLinea(titulos, anchoPt, conSz ? +conSz.getAttribute("sz") / 100 : 12);
    for (const r of rprs) r.setAttribute("sz", Math.round(sz * 100));
    const bp = kid(rich, NS.a, "bodyPr");
    if (bp) bp.setAttribute("wrap", "none");
  }

  function setPointColors(doc, ser, colors, pie) {
    const tpl = kid(ser, NS.c, "dPt");
    kids(ser, NS.c, "dPt").forEach((d) => d.remove());
    let anchor = null;
    for (const t of ["dLbls", "trendline", "errBars", "cat", "val", "smooth", "shape", "extLst"]) {
      anchor = kid(ser, NS.c, t);
      if (anchor) break;
    }
    colors.forEach((color, idx) => {
      if (!color) return;
      let d;
      if (tpl) {
        d = tpl.cloneNode(true);
        kid(d, NS.c, "idx").setAttribute("val", idx);
        const sf = path(d, "c:spPr/a:solidFill");
        while (sf.firstChild) sf.removeChild(sf.firstChild);
        sf.appendChild(el(doc, "a", "a:srgbClr", { val: color }));
      } else {
        d = frag(doc, `<c:dPt><c:idx val="${idx}"/>${pie ? "" : '<c:invertIfNegative val="0"/>'}<c:bubble3D val="0"/>` +
          `<c:spPr><a:solidFill><a:srgbClr val="${color}"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr></c:dPt>`);
      }
      if (anchor) ser.insertBefore(d, anchor); else ser.appendChild(d);
    });
  }

  /**
   * ¿Se encimarían los rótulos de las barras? Cada rótulo ("-14,1") necesita
   * unas 2 veces el tamaño de letra de ancho; el área de trazado es ~85% del
   * gráfico. nRot = series de barras con rótulos en todos sus puntos.
   */
  function rotulosApretados(nCats, nRot, anchoPt, fontPt) {
    return nRot > 0 && nCats > 0 && anchoPt > 0 && (anchoPt * 0.85) / (nCats * nRot) < 2 * fontPt;
  }
  function nCategorias(spec) {
    const c = spec.categories || [];
    return c.length && typeof c[0] === "object" ? c.reduce((a, g) => a + (g.items || []).length, 0) : c.length;
  }
  /* ---------------------------------------------------- eje horizontal de tiempo
   * Todos los gráficos con eje de tiempo de la presentación usan el mismo eje:
   * fechas en "mmm-aa" en español (ene-26), rótulos en diagonal (45°) y, si son
   * muchos meses, uno cada 2, 3, 6, 12 o 24 meses según el ancho del gráfico. */
  const MESES_CORTOS = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"];
  const FMT_MES = "[$-340A]mmm\\-yy";  // es-CL: "ene-26" en cualquier idioma de Office
  const ROT_EJE = -2700000;  // 45° hacia arriba
  /** ¿Eje de tiempo? Fechas, o rótulos de texto como "mar-27", "ene" o "spot". */
  function ejeTemporal(spec) {
    if (spec.cat_type === "date") return true;
    const c = spec.categories || [];
    if (!c.length || typeof c[0] === "object") return false;
    return c.every((x) => /^spot$/i.test(x) || MESES_CORTOS.includes(String(x).slice(0, 3).toLowerCase()) && /^[a-záé]{3}(-\d{2})?$/i.test(x));
  }
  /** Meses entre rótulos: el menor paso que deja a lo más ~1 rótulo cada 32 pt. */
  function pasoMeses(spec, anchoPt) {
    if (spec.cat_type !== "date") return 1;
    const c = spec.categories;
    const [y0, m0] = c[0].split("-").map(Number), [y1, m1] = c[c.length - 1].split("-").map(Number);
    const meses = (y1 - y0) * 12 + (m1 - m0) + 1;
    const max = Math.max(4, Math.min(24, Math.floor((anchoPt || 340) * 0.85 / 32)));
    return [1, 2, 3, 6, 12, 24].find((p) => Math.ceil(meses / p) <= max) || 24;
  }
  /** ¿Datos más seguidos que mensuales (diarios o semanales)? */
  const esDiario = (spec) => spec.cat_type === "date" && spec.categories.some((x) => String(x).slice(8, 10) !== "01");

  function ejeTiempo(doc, spec, anchoPt) {
    if (!ejeTemporal(spec)) return;
    const pa = doc.getElementsByTagNameNS(NS.c, "plotArea")[0];
    let ax = pa && (kid(pa, NS.c, "dateAx") || kid(pa, NS.c, "catAx"));
    if (!ax) return;
    // rótulos en diagonal
    let tx = kid(ax, NS.c, "txPr");
    if (!tx) {
      tx = frag(doc, '<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr/></a:pPr><a:endParaRPr lang="es-CL"/></a:p></c:txPr>');
      ax.insertBefore(tx, kid(ax, NS.c, "crossAx"));
    }
    const bp = kid(tx, NS.a, "bodyPr");
    bp.setAttribute("rot", String(ROT_EJE));
    bp.setAttribute("vert", "horz");
    // la leyenda al pie en posición fija (o superpuesta) taparía los rótulos en diagonal: va abajo, fuera del área del gráfico
    const ley = doc.getElementsByTagNameNS(NS.c, "legend")[0];
    if (ley) {
      const pos = kid(ley, NS.c, "legendPos"), ov = kid(ley, NS.c, "overlay"), y = path(ley, "c:layout/c:manualLayout/c:y");
      const alPie = (pos && pos.getAttribute("val") === "b") || (y && +y.getAttribute("val") > 0.75);
      const lay = kid(ley, NS.c, "layout");
      if (alPie && ov && (lay || /^(1|true)$/.test(ov.getAttribute("val")))) {
        pos.setAttribute("val", "b");
        if (lay) lay.remove();
        ov.setAttribute("val", "0");
      }
    }
    if (spec.cat_type !== "date") return;
    if (esDiario(spec) && doc.getElementsByTagNameNS(NS.c, "barChart").length && ax.localName === "catAx") {
      // barras con datos diarios de días hábiles (Ormuz): en un eje de fechas cada barra ocuparía
      // un día corrido y se adelgazarían por los fines de semana; queda el eje de categorías, en
      // "mmm-aa", con un rótulo cada tantos datos como días hábiles tiene `paso` meses
      const c = spec.categories, n = c.length;
      const dias = (Date.parse(c[n - 1]) - Date.parse(c[0])) / 864e5 + 1;
      const porMes = n / Math.max(1, dias / 30.44);
      const salto = Math.max(1, Math.round(porMes * pasoMeses(spec, anchoPt)));
      const nf = frag(doc, `<c:numFmt formatCode="${esc(FMT_MES)}" sourceLinked="0"/>`);
      const old = kid(ax, NS.c, "numFmt");
      if (old) ax.replaceChild(nf, old);
      else ax.insertBefore(nf, ["majorTickMark", "minorTickMark", "tickLblPos", "spPr", "txPr", "crossAx"].map((t) => kid(ax, NS.c, t)).find(Boolean));
      for (const t of ["tickLblSkip", "tickMarkSkip"]) { const o = kid(ax, NS.c, t); if (o) o.remove(); }
      // auto="0": eje de texto aunque las categorías sean fechas (con "1", PowerPoint lo vuelve de fechas)
      const au = kid(ax, NS.c, "auto");
      if (au) au.setAttribute("val", "0");
      const antes = kid(ax, NS.c, "noMultiLvlLbl") || kid(ax, NS.c, "extLst");
      ax.insertBefore(frag(doc, `<c:tickLblSkip val="${salto}"/>`), antes);
      ax.insertBefore(frag(doc, `<c:tickMarkSkip val="${salto}"/>`), antes);
      // un solo nivel de rótulos (sin esto LibreOffice los encima todos)
      const ml = kid(ax, NS.c, "noMultiLvlLbl");
      if (ml) ml.setAttribute("val", "1");
      return;
    }
    // fechas: eje de fechas en "mmm-aa" con un rótulo cada `paso` meses
    if (ax.localName === "catAx") {
      const da = el(doc, "c", "c:dateAx");
      for (const n of Array.from(ax.children)) if (!["lblAlgn", "tickLblSkip", "tickMarkSkip", "noMultiLvlLbl"].includes(n.localName)) da.appendChild(n);
      ax.parentNode.replaceChild(da, ax);
      ax = da;
    }
    for (const t of ["baseTimeUnit", "majorUnit", "majorTimeUnit", "minorUnit", "minorTimeUnit"]) { const o = kid(ax, NS.c, t); if (o) o.remove(); }
    if (!kid(ax, NS.c, "auto")) ax.insertBefore(frag(doc, '<c:auto val="1"/>'), kid(ax, NS.c, "lblOffset") || kid(ax, NS.c, "extLst"));
    const nf = frag(doc, `<c:numFmt formatCode="${esc(FMT_MES)}" sourceLinked="0"/>`);
    const old = kid(ax, NS.c, "numFmt");
    if (old) ax.replaceChild(nf, old);
    else ax.insertBefore(nf, ["majorTickMark", "minorTickMark", "tickLblPos", "spPr", "txPr", "crossAx"].map((t) => kid(ax, NS.c, t)).find(Boolean));
    const unidades = frag(doc, `<c:baseTimeUnit val="${esDiario(spec) ? "days" : "months"}"/>`);
    const ext = kid(ax, NS.c, "extLst");
    ax.insertBefore(unidades, ext);
    ax.insertBefore(frag(doc, `<c:majorUnit val="${pasoMeses(spec, anchoPt)}"/>`), ext);
    ax.insertBefore(frag(doc, '<c:majorTimeUnit val="months"/>'), ext);
  }

  /** Quita los rótulos de las barras (serie entera) si no caben en anchoPt. */
  function ajustarRotulos(doc, spec, anchoPt, fontPt, altoPt) {
    const conRot = [];
    for (const bc of Array.from(doc.getElementsByTagNameNS(NS.c, "barChart"))) {
      for (const ser of kids(bc, NS.c, "ser")) {
        const sv = path(ser, "c:dLbls/c:showVal");
        if (sv && (sv.getAttribute("val") === "1" || sv.getAttribute("val") === "true")) conRot.push(ser);
      }
    }
    if (spec.rotulos_siempre) return rotulosSiempre(doc, spec, conRot, anchoPt, fontPt, altoPt);
    if (!rotulosApretados(nCategorias(spec), conRot.length, anchoPt, fontPt)) return;
    for (const ser of conRot) ser.replaceChild(frag(doc, '<c:dLbls><c:delete val="1"/></c:dLbls>'), kid(ser, NS.c, "dLbls"));
    // tampoco los rótulos sueltos por punto de las demás series
    for (const bc of Array.from(doc.getElementsByTagNameNS(NS.c, "barChart"))) {
      for (const ser of kids(bc, NS.c, "ser")) {
        const dl = kid(ser, NS.c, "dLbls");
        if (dl) for (const p of kids(dl, NS.c, "dLbl")) p.remove();
      }
    }
  }

  /** Tamaño de los rótulos de barras que van siempre (en horizontal): {sz, vertical: false}. */
  function rotuloBarras(nCats, nRot, anchoPt, fontPt) {
    const hueco = (anchoPt * 0.85) / Math.max(1, nCats * nRot);
    if (!nRot || hueco >= 2 * fontPt) return { sz: fontPt, vertical: false };
    return { sz: Math.max(7, Math.min(fontPt, Math.round(hueco * 0.75))), vertical: false };
  }
  /**
   * Números de barras agrupadas (no apiladas) que van siempre: si dos vecinos de una misma
   * categoría se tocan (barras angostas y valores parecidos), el de la barra más larga se
   * aleja del eje lo justo para quedar a una línea del otro; el tamaño de letra no cambia.
   * `sep`: distancia entre centros de barras vecinas como fracción del ancho de la categoría
   * (PowerPoint: (1 − overlap) / (n + (n − 1)·(−overlap) + gapWidth)). Devuelve los empujes en
   * las mismas unidades que anchoPt, por "nombre de serie|categoría".
   */
  function empujesBarras(spec, anchoPt, altoPt, fontPt, sep) {
    const ser = spec.series.filter((x) => esBarra(x) && !vistaSerie(x).stacked);
    const n = nCategorias(spec), out = {};
    if (ser.length < 2 || !n) return out;
    const dx = ((anchoPt * 0.85) / n) * sep;
    const [lo, hi] = rangoEje(spec);
    const k = ((altoPt || anchoPt * 0.6) * 0.6) / Math.max(1e-9, (hi - lo) * 1.15);
    const dec = decsFmt(spec.number_format || "0.0"), hL = fontPt * 1.2;
    const ancho = (v) => {
      let em = 0;
      for (const ch of (menosCero(v, dec) ? 0 : v).toFixed(dec)) em += ch === "." || ch === "," ? 0.278 : ch === "-" ? 0.333 : 0.556;
      return em * fontPt;
    };
    for (let i = 0; i < n; i++) {
      let prev = null;
      for (const s of ser) {
        const v = s.values[i];
        if (v === null || v === undefined) { prev = null; continue; }
        const cur = { v, p: Math.abs(v) * k, neg: v < 0, key: `${s.name}|${i}` };
        if (prev && prev.neg === cur.neg && (ancho(prev.v) + ancho(v)) / 2 > dx - 1 && Math.abs(cur.p - prev.p) < hL) {
          const [bajo, alto] = cur.p >= prev.p ? [prev, cur] : [cur, prev];
          const d = bajo.p + hL - alto.p;
          alto.p += d;
          out[alto.key] = (out[alto.key] || 0) + d;
        }
        prev = cur;
      }
    }
    return out;
  }
  /* Texto blanco o negro según el color de fondo (luminancia relativa). */
  function textoSobre(hexColor) {
    const c = String(hexColor || "FFFFFF").replace("#", "");
    const lin = (k) => { const v = parseInt(c.slice(k, k + 2), 16) / 255; return v <= 0.03928 ? v / 12.92 : Math.pow((v + 0.055) / 1.055, 2.4); };
    return 0.2126 * lin(0) + 0.7152 * lin(2) + 0.0722 * lin(4) > 0.4 ? "000000" : "FFFFFF";
  }
  const vistaSerie = (s) => Object.assign({}, s.view || {}, s);
  const esBarra = (s) => (s.type || vistaSerie(s).type || "bar") === "bar";
  /**
   * Color de la barra apilada que queda detrás del valor `y` en la categoría i (null: fondo).
   * Las positivas se apilan desde 0 hacia arriba y las negativas hacia abajo, en el orden de las series.
   */
  function barraDetras(spec, i, y) {
    let pos = 0, neg = 0;
    for (const s of spec.series) {
      if (!esBarra(s)) continue;
      const v = s.values[i];
      if (v === null || v === undefined || v === 0) continue;
      let lo, hi;
      if (v > 0) { lo = pos; hi = pos + v; pos = hi; } else { hi = neg; lo = neg + v; neg = lo; }
      if (y >= lo && y <= hi) return vistaSerie(s).color || null;
    }
    return null;
  }
  /** Rango del eje de valores (el fijo del spec o el de los datos apilados). */
  function rangoEje(spec) {
    if (spec.axis && spec.axis.min !== undefined && spec.axis.max !== undefined) return [spec.axis.min, spec.axis.max];
    let lo = 0, hi = 0;
    const n = (spec.categories || []).length;
    for (let i = 0; i < n; i++) {
      let p = 0, q = 0;
      for (const s of spec.series) {
        const v = s.values[i];
        if (v === null || v === undefined) continue;
        if (esBarra(s) && spec.series.some((x) => vistaSerie(x).stacked)) { if (v > 0) p += v; else q += v; } else { hi = Math.max(hi, v); lo = Math.min(lo, v); }
      }
      hi = Math.max(hi, p); lo = Math.min(lo, q);
    }
    return [lo, hi];
  }
  /** Decimales de un formato numérico ("0.0" -> 1). */
  const decsFmt = (f) => { const m = /\.(0+)/.exec(f || ""); return m ? m[1].length : 0; };
  /** ¿Se vería "-0.0"? (negativo que redondea a cero con esos decimales) */
  const menosCero = (v, d) => v < 0 && Math.abs(v) < 0.5 * Math.pow(10, -d);

  /* Rótulos cuyo color se fijó por punto: recolorText (tarjetas del informe) no los toca. */
  const COLOR_FIJO = new WeakSet();

  /**
   * spec.rotulos_siempre: los números no se quitan aunque no quepan, en negrita.
   *  - barras: horizontales, fuera del extremo de la barra (encima o debajo), en
   *    gris oscuro sobre el fondo; si no caben, algo más chicos (mínimo 7 pt);
   *  - línea rotulada: sin recuadro; cada número en blanco o negro según la barra
   *    que tenga detrás (o el color normal si cae sobre el fondo);
   *  - nunca "-0.0": esos puntos usan el formato "0.0;0.0" (sin signo).
   */
  /** Pila de barras de la categoría i: [{lo, hi, color}] desde abajo, y sus extremos. */
  function pilaBarras(spec, i) {
    const segs = [];
    let pos = 0, neg = 0;
    for (const s of spec.series) {
      if (!esBarra(s)) continue;
      const v = s.values[i];
      if (v === null || v === undefined || v === 0) continue;
      if (v > 0) { segs.push({ lo: pos, hi: pos + v, color: vistaSerie(s).color }); pos += v; } else { segs.push({ lo: neg + v, hi: neg, color: vistaSerie(s).color }); neg += v; }
    }
    return { segs, arriba: pos, abajo: neg };
  }
  /**
   * Rótulo del punto v de una línea sobre barras apiladas (categoría i).
   * yPx(valor) da la posición vertical (crece hacia abajo); hL es el alto del rótulo, g la
   * separación con el punto, dxCat el ancho de una categoría, wL el ancho del número y bwFrac
   * el ancho de la barra como fracción de la categoría; todo en las mismas unidades.
   * Prueba, en orden: encima, arriba a la derecha, arriba a la izquierda, debajo y abajo a cada
   * lado, alejándose del punto de a un cuarto de línea (hasta una línea), y se queda con el
   * primer lugar donde no lo cruza la línea y todo lo que tiene detrás es de un solo color
   * (una barra o el fondo; el texto va blanco o negro según ese color). Si no hay ninguno, va
   * encima, y si queda a caballo entre colores, sobre la pila. Devuelve {dy (desde la posición
   * "encima"; negativo = sube), dx, color (hex o null = el del fondo)}.
   */
  function rotuloLinea(spec, i, v, yPx, hL, g, dxCat, wL, bwFrac, ocupados) {
    const n = nCategorias(spec);
    const y0 = yPx(v), hw = (wL || hL * 1.6) / 2, dc = dxCat || hw * 4, bw = dc * (bwFrac || 0.6);
    const ln = spec.series.find((s) => !esBarra(s) && s.values[i] === v);
    const tramos = [];
    for (const k of [-1, 1]) {
      const u = ln && i + k >= 0 && i + k < n ? ln.values[i + k] : null;
      if (u !== null && u !== undefined) tramos.push([k * dc, yPx(u)]);
    }
    const cruza = (x1, x2, yt, yb) => tramos.some(([xe, ye]) => {
      for (let t = 0; t <= 1.0001; t += 0.025) {
        const x = xe * t, y = y0 + (ye - y0) * t;
        if (x >= x1 - 1 && x <= x2 + 1 && y >= yt - 1 && y <= yb + 1) return true;
      }
      return false;
    });
    const colores = (x1, x2, top, bot) => {
      const cs = new Set();
      let cubre = 0;
      for (const k of [-1, 0, 1]) {
        if (i + k < 0 || i + k >= n) continue;
        const ov = Math.min(x2, k * dc + bw / 2) - Math.max(x1, k * dc - bw / 2);
        if (ov <= 0.5) continue;
        cubre += ov;
        const { segs, arriba, abajo } = pilaBarras(spec, i + k);
        for (const sg of segs) {
          const a = yPx(sg.hi), b = yPx(sg.lo);
          if (Math.min(b, bot) - Math.max(a, top) > 0.5) cs.add(textoSobre(sg.color));
        }
        if (!segs.length || top < yPx(arriba) - 0.5 || bot > yPx(abajo) + 0.5) cs.add("fondo");
      }
      if (cubre < x2 - x1 - 0.5) cs.add("fondo");
      return cs;
    };
    const color = (cs) => { const c = cs.size === 1 ? Array.from(cs)[0] : "fondo"; return c === "fondo" ? null : c; };
    const lado = hw + g;
    const cands = [[0, -1], [lado, -1], [-lado, -1], [0, 1], [lado, 1], [-lado, 1]];
    // números ya puestos (de puntos anteriores), en coordenadas con x desde la categoría 0
    const ocupa = (x1, x2, yt, yb) => (ocupados || []).some((o) => Math.min(x2 + i * dc, o.x2) - Math.max(x1 + i * dc, o.x1) > -1 && Math.min(yb, o.yb) - Math.max(yt, o.yt) > -1);
    const caja = (dx, yt, yb) => ({ x1: i * dc + dx - hw, x2: i * dc + dx + hw, yt, yb });
    for (const extra of [0, 0.25, 0.5, 0.75, 1]) {
      for (const [dx, sentido] of cands) {
        const yt = sentido < 0 ? y0 - g - hL - extra * hL : y0 + g + extra * hL, yb = yt + hL;
        if (cruza(dx - hw, dx + hw, yt, yb) || ocupa(dx - hw, dx + hw, yt, yb)) continue;
        const cs = colores(dx - hw, dx + hw, yt, yb);
        if (cs.size === 1) return { dy: yb - (y0 - g), dx, color: color(cs), caja: caja(dx, yt, yb) };
      }
    }
    // sin lugar limpio: encima, y sobre la pila si quedaría a caballo entre colores
    const { arriba } = pilaBarras(spec, i);
    let bot = y0 - g, dy = 0;
    let cs = colores(-hw, hw, bot - hL, bot);
    if (cs.size > 1) {
      const nuevo = Math.min(bot, yPx(Math.max(arriba, 0)) - 2);
      dy = nuevo - bot;
      bot = nuevo;
      cs = colores(-hw, hw, bot - hL, bot);
    }
    return { dy, dx: 0, color: color(cs), caja: caja(0, bot - hL, bot) };
  }
  /** Paso "redondo" de eje (1, 2 o 5 por potencia de 10) para ~n divisiones. */
  function pasoRedondo(rango, n) {
    const bruto = rango / n, mag = Math.pow(10, Math.floor(Math.log10(bruto)));
    return [1, 2, 5, 10].map((k) => k * mag).find((x) => x >= bruto - 1e-12);
  }

  /**
   * spec.rotulos_siempre: los números no se quitan aunque no quepan, en negrita.
   *  - barras: horizontales, fuera del extremo de la barra (encima o debajo), en
   *    gris oscuro sobre el fondo; si no caben, algo más chicos (mínimo 7 pt);
   *  - línea rotulada sobre barras: sin recuadro; para ubicar los números con certeza
   *    se fijan el área de trazado y el eje; cada número va en blanco o negro según la
   *    barra que tenga detrás, y si quedaría a caballo entre la barra y el fondo, sube
   *    hasta quedar sobre el fondo;
   *  - nunca "-0.0": esos puntos usan el formato "0.0;0.0" (sin signo).
   */
  function rotulosSiempre(doc, spec, conRot, anchoPt, fontPt, altoPt) {
    // separación entre barras vecinas según el gapWidth/overlap del gráfico
    const bc = doc.getElementsByTagNameNS(NS.c, "barChart")[0];
    const nb = spec.series.filter((x) => esBarra(x) && !vistaSerie(x).stacked).length || 1;
    const gw = bc && path(bc, "c:gapWidth") ? +path(bc, "c:gapWidth").getAttribute("val") / 100 : 1.5;
    const ov = bc && path(bc, "c:overlap") ? +path(bc, "c:overlap").getAttribute("val") / 100 : 0;
    // números corridos a mano: sin línea guía hacia la barra o el punto
    for (const l of Array.from(doc.getElementsByTagNameNS("http://schemas.microsoft.com/office/drawing/2012/chart", "showLeaderLines"))) l.setAttribute("val", "0");
    const { sz } = rotuloBarras(nCategorias(spec), conRot.length, anchoPt, fontPt);
    const empujes = empujesBarras(spec, anchoPt, altoPt, sz, (1 - ov) / (nb + (nb - 1) * -ov + gw));
    const W = anchoPt, H = altoPt || anchoPt * 0.6;
    const txPr = (tam, color) => frag(doc, `<c:txPr><a:bodyPr rot="0" spcFirstLastPara="1" vertOverflow="overflow" horzOverflow="overflow" vert="horz" wrap="none" anchor="ctr" anchorCtr="1"/><a:lstStyle/>` +
      `<a:p><a:pPr><a:defRPr sz="${Math.round(tam * 100)}" b="1">${color ? `<a:solidFill><a:srgbClr val="${color}"/></a:solidFill>` : ""}</a:defRPr></a:pPr><a:endParaRPr lang="es-CL"/></a:p></c:txPr>`);
    const poner = (dl, nodo, antesDe) => {
      const viejo = kid(dl, NS.c, nodo.localName);
      if (viejo) dl.replaceChild(nodo, viejo);
      else dl.insertBefore(nodo, antesDe.map((t) => kid(dl, NS.c, t)).find(Boolean) || null);
    };
    const ORDEN_TX = ["dLblPos", "showLegendKey", "showVal"];
    const SIN_FONDO = '<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>';
    // decimales con que se muestran los rótulos de una serie
    const decSerie = (ser, s) => {
      const nf = path(ser, "c:dLbls/c:numFmt");
      if (nf && !/^(1|true)$/.test(nf.getAttribute("sourceLinked") || "")) return decsFmt(nf.getAttribute("formatCode"));
      return decsFmt((s && s.number_format) || spec.number_format || "0.0");
    };
    const cero = (d) => "0" + (d ? "." + "0".repeat(d) : "");
    // rótulo de un punto: mismo formato que la serie, con color propio, sin signo y/o corrido
    const porPunto = (i, tam, color, dec, sinSigno, pos, dyFrac, dxFrac) => {
      const p = frag(doc, `<c:dLbl><c:idx val="${i}"/>` +
        (dyFrac || dxFrac ? `<c:layout><c:manualLayout><c:x val="${(dxFrac || 0).toFixed(5)}"/><c:y val="${(dyFrac || 0).toFixed(5)}"/></c:manualLayout></c:layout>` : "") +
        (sinSigno ? `<c:numFmt formatCode="${cero(dec)};${cero(dec)}" sourceLinked="0"/>` : "") + `${SIN_FONDO}</c:dLbl>`);
      const t = txPr(tam, color);
      p.appendChild(t);
      if (color) COLOR_FIJO.add(path(t, "a:p/a:pPr/a:defRPr"));
      if (pos) p.appendChild(frag(doc, `<c:dLblPos val="${pos}"/>`));
      for (const k of ["showLegendKey", "showVal", "showCatName", "showSerName", "showPercent", "showBubbleSize"]) p.appendChild(frag(doc, `<c:${k} val="${k === "showVal" ? 1 : 0}"/>`));
      return p;
    };
    const ponerPuntos = (dl, puntos) => {
      const ancla = (() => { for (let c = dl.firstChild; c; c = c.nextSibling) if (c.nodeType === 1 && c.localName !== "dLbl") return c; return null; })();
      puntos.forEach((p) => dl.insertBefore(p, ancla));
    };
    const serIdx = (ser) => +kid(ser, NS.c, "idx").getAttribute("val");
    for (const ser of conRot) {
      const dl = kid(ser, NS.c, "dLbls");
      for (const p of kids(dl, NS.c, "dLbl")) p.remove();
      const apiladas = path(ser.parentNode, "c:grouping");
      const pos = apiladas && /stacked/i.test(apiladas.getAttribute("val")) ? null : "outEnd";
      poner(dl, frag(doc, SIN_FONDO), ["txPr", ...ORDEN_TX]);
      poner(dl, txPr(sz, "262626"), ORDEN_TX);
      if (pos) poner(dl, frag(doc, `<c:dLblPos val="${pos}"/>`), ["showLegendKey", "showVal"]);
      const s = spec.series[serIdx(ser)];
      const dec = decSerie(ser, s);
      // por punto: "0.0" sin signo, y los números corridos para no tocar al vecino
      if (s) ponerPuntos(dl, s.values.map((v, i) => {
        if (v === null || v === undefined) return null;
        const e = empujes[`${s.name}|${i}`] || 0, sin = menosCero(v, dec);
        return sin || e ? porPunto(i, sz, "262626", dec, sin, pos, (v < 0 ? e : -e) / H) : null;
      }).filter(Boolean));
    }

    // líneas rotuladas
    const lineas = [];
    for (const lc of Array.from(doc.getElementsByTagNameNS(NS.c, "lineChart"))) {
      for (const ser of kids(lc, NS.c, "ser")) {
        const dl = kid(ser, NS.c, "dLbls");
        const sv = dl && kid(dl, NS.c, "showVal");
        if (sv && /^(1|true)$/.test(sv.getAttribute("val")) && spec.series[serIdx(ser)]) lineas.push(ser);
      }
    }
    if (!lineas.length) return;
    // eje de valores fijo (redondo, con espacio arriba para los números) y área de trazado fija
    let [lo, hi] = rangoEje(spec);
    let ax = spec.axis && spec.axis.min !== undefined && spec.axis.max !== undefined ? spec.axis : null;
    const tamRot = (() => {
      const d0 = path(lineas[0], "c:dLbls/c:txPr/a:p/a:pPr/a:defRPr");
      return d0 && +d0.getAttribute("sz") ? +d0.getAttribute("sz") / 100 : fontPt;
    })();
    const hL = tamRot * 1.25 + 3, g = 3;
    // márgenes del área de trazado (pt): título, rótulos del eje de fechas a 45° y leyenda, eje de valores
    const tit = kid(path(doc.documentElement, "c:chart") || doc.documentElement, NS.c, "title");
    let arribaPt = 8;
    if (tit) {
      const ps = Array.from(tit.getElementsByTagNameNS(NS.a, "p"));
      const r0 = tit.getElementsByTagNameNS(NS.a, "rPr")[0] || tit.getElementsByTagNameNS(NS.a, "defRPr")[0];
      const tsz = r0 && +r0.getAttribute("sz") ? +r0.getAttribute("sz") / 100 : 12;
      arribaPt = Math.max(1, ps.length) * tsz * 1.2 + 12;
    }
    const largoCat = Math.max(...(spec.categories || []).map((c) => (spec.cat_type === "date" ? 6 : String(c).length)));
    const ejeX = (largoCat * 0.55 * fontPt + fontPt) * 0.71 + 8;
    const nombres = spec.series.filter((x) => vistaSerie(x).leyenda !== false).map((x) => x.name);
    const anchoLey = nombres.reduce((a, n) => a + n.length * 0.55 * fontPt + 2.5 * fontPt + 6, 0);
    const leyPt = Math.ceil(anchoLey / (W * 0.95)) * fontPt * 1.3 + 8;
    const abajoPt = ejeX + leyPt;
    const altoPlot = Math.max(40, H - arribaPt - abajoPt);
    if (!ax) {
      const paso = pasoRedondo(hi - lo || 1, 7);
      let min = Math.floor(lo / paso + 1e-9) * paso, max = Math.ceil(hi / paso - 1e-9) * paso;
      // espacio para el número sobre el punto más alto
      const masAlto = Math.max(...lineas.map((ser) => Math.max(...spec.series[serIdx(ser)].values.filter((v) => v !== null && v !== undefined))));
      const conRotulo = masAlto + ((hL + g + 2) / altoPlot) * (max - min);
      while (conRotulo > max) max += paso;
      // y bajo el más bajo, por si es un valle (el número va debajo)
      const masBajo = Math.min(...lineas.map((ser) => Math.min(...spec.series[serIdx(ser)].values.filter((v) => v !== null && v !== undefined))));
      while (masBajo - ((hL + g + 2) / altoPlot) * (max - min) < min) min -= paso;
      const r = (x) => +x.toFixed(10);
      ax = { min: r(min), max: r(max), major: paso };
      setValueAxis(doc, ax);
    }
    const decEje = Math.max(0, ...[ax.min, ax.max, ax.major].map((x) => (String(x).split(".")[1] || "").length));
    const nfEje = path(doc.getElementsByTagNameNS(NS.c, "valAx")[0] || doc.documentElement, "c:numFmt");
    const decVal = nfEje && !/^(1|true)$/.test(nfEje.getAttribute("sourceLinked") || "") ? decsFmt(nfEje.getAttribute("formatCode")) : decsFmt(spec.number_format || "0.0");
    const largoVal = Math.max(...[ax.min, ax.max].map((x) => x.toFixed(Math.max(decEje, decVal)).length));
    const izqPt = largoVal * 0.55 * fontPt + 12, derPt = 10;
    const pa = path(doc.documentElement, "c:chart/c:plotArea");
    if (pa) {
      const lay = frag(doc, `<c:layout><c:manualLayout><c:layoutTarget val="inner"/><c:xMode val="edge"/><c:yMode val="edge"/>` +
        `<c:x val="${(izqPt / W).toFixed(4)}"/><c:y val="${(arribaPt / H).toFixed(4)}"/><c:w val="${((W - izqPt - derPt) / W).toFixed(4)}"/><c:h val="${(altoPlot / H).toFixed(4)}"/></c:manualLayout></c:layout>`);
      const old = kid(pa, NS.c, "layout");
      if (old) pa.replaceChild(lay, old); else pa.insertBefore(lay, pa.firstChild);
    }
    const yPt = (v) => arribaPt + ((ax.max - v) / (ax.max - ax.min)) * altoPlot;
    // ancho de las barras como fracción de la categoría: 1 / (1 + gapWidth)
    const bcA = doc.getElementsByTagNameNS(NS.c, "barChart")[0];
    const anchoBarra = 1 / (1 + (bcA && path(bcA, "c:gapWidth") ? +path(bcA, "c:gapWidth").getAttribute("val") / 100 : 1.5));
    for (const ser of lineas) {
      const dl = kid(ser, NS.c, "dLbls");
      for (const p of kids(dl, NS.c, "dLbl")) p.remove();  // todos iguales: sin ajustes de la plantilla
      poner(dl, frag(doc, SIN_FONDO), ["txPr", ...ORDEN_TX]);
      const d0 = path(dl, "c:txPr/a:p/a:pPr/a:defRPr");
      if (d0) d0.setAttribute("b", "1");
      poner(dl, frag(doc, '<c:dLblPos val="t"/>'), ["showLegendKey", "showVal"]);
      const s = spec.series[serIdx(ser)];
      const dec = decSerie(ser, s);
      const ocupados = [];
      ponerPuntos(dl, s.values.map((v, i) => {
        if (v === null || v === undefined) return null;
        const sinSigno = menosCero(v, dec);
        const largo = (sinSigno ? 0 : v).toFixed(dec).length;
        const { dy, dx, color, caja } = rotuloLinea(spec, i, v, yPt, hL, g, (W - izqPt - derPt) / nCategorias(spec), largo * 0.6 * tamRot, anchoBarra, ocupados);
        ocupados.push(caja);
        return color || sinSigno || dy || dx ? porPunto(i, tamRot, color, dec, sinSigno, "t", dy / H, dx / W) : null;
      }).filter(Boolean));
    }
  }

  function chartPartXml(spec, templates, anchoPt, altoPt) {
    const tpl = templates.charts[spec.template];
    if (!tpl) throw new BuildError(`No hay plantilla de gráfico "${spec.template}".`);
    const doc = parse(tpl);
    const cs = doc.documentElement;
    const ext = frag(doc, '<c:externalData r:id="rId1"><c:autoUpdate val="0"/></c:externalData>');
    let anchor = null;
    for (let n = cs.firstElementChild; n; n = n.nextElementSibling) if (AFTER_EXTERNAL_DATA.includes(n.localName)) { anchor = n; break; }
    if (anchor) cs.insertBefore(ext, anchor); else cs.appendChild(ext);

    writeSeries(doc, spec);
    setValueAxis(doc, spec.axis);
    setChartTitle(doc, spec.title || "", spec.subtitle || "");
    if (spec.titulos_familia && anchoPt) tituloUnaLinea(doc, spec.titulos_familia, anchoPt);
    const sers = Array.from(doc.getElementsByTagNameNS(NS.c, "ser"));
    if (spec.highlight_last && sers.length) {
      const n = spec.series[0].values.length;
      setPointColors(doc, sers[0], Array(n - 1).fill(null).concat([spec.highlight_last]), false);
    }
    if (spec.point_colors && sers.length) setPointColors(doc, sers[0], spec.point_colors, spec.chart_type === "pie");
    if (spec.unir_vacios) {  // las curvas de futuros se unen con su enlace aunque haya meses sin contrato
      const db = doc.getElementsByTagNameNS(NS.c, "dispBlanksAs")[0];
      if (db) db.setAttribute("val", "span");
    }
    if (anchoPt) ajustarRotulos(doc, spec, anchoPt, STYLE.sizes.chart_text / 100, altoPt);
    ejeTiempo(doc, spec, anchoPt);
    return serialize(doc);
  }

  /* ------------------------------------------------------------ láminas */
  /** Igual que style.boxes(): cajas del mismo tamaño repartidas parejo en el
   *  área de contenido; 1 gráfico la ocupa entera. */
  function boxes(n, top, bottom) {
    const f = STYLE.layout.frame, gap = STYLE.layout.gap;
    const left = f.left, w = f.right - f.left, h = Math.min(f.bottom, bottom || f.bottom) - top;
    if (n === 1 && STYLE.layout.uno) {  // como en las láminas originales: no ocupa todo el marco
      const cw = Math.min(STYLE.layout.uno.ancho, w), ch = Math.min(STYLE.layout.uno.alto, h);
      const x = Math.min(Math.max(Math.floor(STYLE.layout.slide[0] / 2) - Math.floor(cw / 2), left), f.right - cw);
      return [[x, top + Math.floor((h - ch) / 2), cw, ch]];
    }
    if (n >= 1 && n <= 3) {
      const cw = Math.floor((w - (n - 1) * gap) / n);
      return Array.from({ length: n }, (_, i) => [left + i * (cw + gap), top, cw, h]);
    }
    if (n === 4) {
      const cw = Math.floor((w - gap) / 2), ch = Math.floor((h - gap) / 2);
      return [0, 1, 2, 3].map((i) => [left + (i % 2) * (cw + gap), top + Math.floor(i / 2) * (ch + gap), cw, ch]);
    }
    if (n === 5 || n === 6) { // grilla de 3 x 2
      const cw = Math.floor((w - 2 * gap) / 3), ch = Math.floor((h - gap) / 2);
      return Array.from({ length: n }, (_, i) => [left + (i % 3) * (cw + gap), top + Math.floor(i / 3) * (ch + gap), cw, ch]);
    }
    throw new BuildError("Una lámina admite entre 1 y 6 gráficos.");
  }

  function mergeSources(texts) {
    // una nota larga en párrafos (con saltos de línea y **negrita**, p.ej. la de empleo) se deja tal cual
    const unicas = [...new Set(texts.map((t) => String(t || "").trim()).filter(Boolean))];
    if (unicas.length === 1 && unicas[0].includes("\n")) return unicas[0];
    texts = texts.map((t) => String(t || "").replace(/\s*\n+\s*/g, " "));
    const seen = new Set(), out = [];
    for (const t of texts) {
      // corta después de cada punto (sin lookbehind: Safari < 16.4 no lo soporta)
      for (const sent of String(t || "").trim().replace(/\.\s+/g, ".\n").split("\n")) {
        const k = sent.trim().toLowerCase();
        if (k && !seen.has(k)) { seen.add(k); out.push(sent.trim()); }
      }
    }
    const notas = out.filter((s) => !/^fuente/i.test(s));
    return notas.concat(unirFuentes(out.filter((s) => /^fuente/i.test(s)))).join(" ");
  }

  /** "Fuente: INE, Bloomberg, al 7 de…" + "Fuente: Bloomberg, al 7 de…" -> "Fuente: INE y Bloomberg, al 7 de…".
   *  Sólo junta las que tienen la misma fecha (o ninguna); los nombres se cortan
   *  en comas, " y " o " e " fuera de paréntesis. */
  function unirFuentes(frases) {
    if (frases.length < 2) return frases;
    const partir = (t) => {
      const res = [];
      let prof = 0, ini = 0;
      for (let i = 0; i < t.length; i++) {
        const c = t[i];
        if (c === "(") prof++;
        else if (c === ")") prof = Math.max(0, prof - 1);
        else if (!prof) {
          const m = /^(,\s*| y | e )/.exec(t.slice(i));
          if (m) { res.push(t.slice(ini, i)); ini = i + m[0].length; i = ini - 1; }
        }
      }
      res.push(t.slice(ini));
      return res.map((x) => x.trim()).filter(Boolean);
    };
    const grupos = new Map();
    for (const f of frases) {
      const m = /^fuente(?:s)?:\s*(.+?)(?:,\s*(al \d.*?))?\.?$/i.exec(f);
      if (!m) { grupos.set(f, null); continue; }
      const fecha = m[2] || "";
      if (!grupos.has("\u0000" + fecha)) grupos.set("\u0000" + fecha, { fecha, nombres: [] });
      const g = grupos.get("\u0000" + fecha);
      for (const n of partir(m[1])) if (!g.nombres.some((x) => x.toLowerCase() === n.toLowerCase())) g.nombres.push(n);
    }
    return Array.from(grupos, ([k, g]) => {
      if (!g) return k;
      const ns = g.nombres, ult = ns[ns.length - 1];
      const lista = ns.length < 2 ? ns.join("") : `${ns.slice(0, -1).join(", ")} ${/^h?[ií](?![aeiouáéó])/i.test(ult) ? "e" : "y"} ${ult}`;
      return `Fuente: ${lista}${g.fecha ? ", " + g.fecha : ""}.`;
    });
  }

  /** Nota al pie en párrafos: "\n" separa párrafos (una línea vacía deja un párrafo vacío, como en
   *  el original) y **así** va en negrita. Un "*" suelto es texto (p.ej. "*Aumento indica..."). */
  function runsNota(linea) {
    return String(linea).split("**").map((t, k) => ({ t, b: k % 2 === 1 })).filter((r) => r.t);
  }
  const lineasNota = (text) => String(text || "").split("\n");
  /** Caja de la nota al pie: la del layout (2 líneas) o, si la nota es más larga, una más alta que
   *  termina en el mismo lugar; el área de los gráficos se acorta para dejarle espacio (como la
   *  lámina de empleo original, con la nota de 10 líneas desde 5,15 M EMU). */
  function fuenteLayout(text, style) {
    const st = style || STYLE, T = st.layout.textos.source, sz = st.sizes.source / 100;
    const util = (T[2] - 2 * 91440) / 12700;            // ancho útil en pt
    const porLinea = Math.floor(util / (sz * 0.5));      // Arial: ~0,5 em por carácter en promedio
    const lineas = lineasNota(text).reduce((a, l) => a + Math.max(1, Math.ceil(runsNota(l).map((r) => r.t).join("").length / porLinea)), 0);
    const alto = Math.ceil(lineas * sz * 1.1 * 12700 + 2 * 45720);  // interlineado 90% del layout (~1,1 × tamaño)
    if (alto <= T[3]) return null;
    const fin = T[1] + T[3];
    const caja = [T[0], fin - alto, T[2], alto];
    return { caja, bottom: caja[1] - 80000 };
  }

  function placeholder(id, ph, text, role, caja) {
    const title = role === "slide_title";
    // sin fuente explícita: hereda la del layout Valtin (que todoArial deja en Arial); el título,
    // como en las láminas originales, en negrita y azul de acento
    const font = STYLE.font ? `<a:latin typeface="${esc(STYLE.font)}"/><a:cs typeface="${esc(STYLE.font)}"/>` : "";
    const fill = title ? '<a:solidFill><a:schemeClr val="accent1"/></a:solidFill>' : "";
    const rpr = `<a:rPr lang="es-CL" sz="${STYLE.sizes[role]}"${title ? ' b="1"' : ""}>${fill}${font}</a:rPr>`;
    let para = text ? `<a:p><a:r>${rpr}<a:t>${esc(text)}</a:t></a:r></a:p>` : "<a:p/>";
    if (role === "source" && text && /\n|\*\*/.test(text)) {
      // como la nota original (Laminas 11112026, empleo): Arial 10 pt negro, sin espacio antes
      const ppr = '<a:pPr marL="0" indent="0"><a:spcBef><a:spcPts val="0"/></a:spcBef><a:buNone/></a:pPr>';
      const arial = '<a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:latin typeface="Arial"/><a:cs typeface="Arial"/>';
      para = lineasNota(text).map((l) => {
        const runs = runsNota(l);
        if (!runs.length) return `<a:p>${ppr}<a:endParaRPr lang="es-CL" sz="${STYLE.sizes[role]}">${arial}</a:endParaRPr></a:p>`;
        return `<a:p>${ppr}` + runs.map((r) => `<a:r><a:rPr lang="es-CL" sz="${STYLE.sizes[role]}"${r.b ? ' b="1"' : ""}>${arial}</a:rPr>` +
          `<a:t${/^\s|\s$/.test(r.t) ? ' xml:space="preserve"' : ""}>${esc(r.t)}</a:t></a:r>`).join("") + "</a:p>";
      }).join("");
    }
    const spPr = caja ? `<p:spPr><a:xfrm><a:off x="${caja[0]}" y="${caja[1]}"/><a:ext cx="${caja[2]}" cy="${caja[3]}"/></a:xfrm></p:spPr>` : "<p:spPr/>";
    return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${title ? "Título" : "Marcador de texto"} ${id}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>` +
      `<p:nvPr>${ph}</p:nvPr></p:nvSpPr>${spPr}<p:txBody><a:bodyPr/><a:lstStyle/>${para}</p:txBody></p:sp>`;
  }

  /** Leyenda nativa: una muestra de línea y su texto por serie, repartidas a lo
   *  ancho de la caja (como la imagen del deck original), agrupadas. */
  function leyendaXml(pic, items, id0, font, pre = "p") {
    const [x, y, cx, cy] = pic.box.map(Math.round);
    // la misma leyenda sirve en una lámina (p:) o en el dibujo de una hoja de Excel (xdr:)
    const nvPr = pre === "p" ? "<p:nvPr/>" : "", macro = pre === "p" ? "" : ' macro=""', tl = pre === "p" ? "" : ' macro="" textlink=""';
    const paso = cx / items.length, largo = Math.round(cx * 0.063), sep = Math.round(cx * 0.009);
    const yc = y + Math.round(cy / 2);
    let id = id0 + 1;
    const partes = items.map((it, i) => {
      const x0 = Math.round(x + i * paso);
      const linea = `<${pre}:cxnSp${macro}><${pre}:nvCxnSpPr><${pre}:cNvPr id="${id++}" name="${esc(it.texto)} (línea)"/><${pre}:cNvCxnSpPr/>${nvPr}</${pre}:nvCxnSpPr>` +
        `<${pre}:spPr><a:xfrm><a:off x="${x0}" y="${yc}"/><a:ext cx="${largo}" cy="0"/></a:xfrm><a:prstGeom prst="line"><a:avLst/></a:prstGeom>` +
        `<a:ln w="${it.ancho || 28575}" cap="rnd"><a:solidFill><a:srgbClr val="${it.color}"/></a:solidFill><a:prstDash val="${it.dash || "solid"}"/><a:round/></a:ln></${pre}:spPr></${pre}:cxnSp>`;
      const tx = x0 + largo + sep;
      const texto = `<${pre}:sp${tl}><${pre}:nvSpPr><${pre}:cNvPr id="${id++}" name="${esc(it.texto)}"/><${pre}:cNvSpPr txBox="1"/>${nvPr}</${pre}:nvSpPr>` +
        `<${pre}:spPr><a:xfrm><a:off x="${tx}" y="${y}"/><a:ext cx="${Math.round(x + (i + 1) * paso) - tx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></${pre}:spPr>` +
        `<${pre}:txBody><a:bodyPr wrap="none" lIns="0" tIns="0" rIns="0" bIns="0" anchor="ctr"><a:noAutofit/></a:bodyPr><a:lstStyle/><a:p><a:r>` +
        `<a:rPr lang="es-CL" sz="${it.sz || 1000}" dirty="0"><a:solidFill><a:srgbClr val="${it.texto_color || "404040"}"/></a:solidFill><a:latin typeface="${esc(font)}"/><a:cs typeface="${esc(font)}"/></a:rPr>` +
        `<a:t>${esc(it.texto)}</a:t></a:r></a:p></${pre}:txBody></${pre}:sp>`;
      return linea + texto;
    });
    return `<${pre}:grpSp><${pre}:nvGrpSpPr><${pre}:cNvPr id="${id0}" name="${esc(pic.name || "Leyenda")}"/><${pre}:cNvGrpSpPr/>${nvPr}</${pre}:nvGrpSpPr>` +
      `<${pre}:grpSpPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/><a:chOff x="${x}" y="${y}"/><a:chExt cx="${cx}" cy="${cy}"/></a:xfrm></${pre}:grpSpPr>` +
      partes.join("") + `</${pre}:grpSp>`;
  }

  function chartFrame(id, name, rid, [x, y, cx, cy]) {
    return `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="${esc(name.slice(0, 60))}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>` +
      `<p:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">` +
      `<c:chart xmlns:c="${NS.c}" r:id="${rid}"/></a:graphicData></a:graphic></p:graphicFrame>`;
  }

  /**
   * Tablas, en dos modos:
   *  - "rows" (por defecto): encabezado + una fila por elemento de spec.rows,
   *    clonando la 2a fila de la plantilla; spec.row_bold marca filas en negrita.
   *  - "fill": la plantilla tiene la estructura fija (secciones, celdas
   *    combinadas) y spec.cells trae el texto de CADA fila/celda (null = dejar);
   *    spec.cell_colors / spec.cell_bold ajustan color y negrita por celda.
   */
  /**
   * opts (informe): {sz} pt para todo el texto de la tabla, filas tan bajas
   * como las de la tabla del informe original (min_fila) y sin márgenes
   * verticales de celda, como esa tabla.
   */
  /**
   * Junto a gráficos: ensancha las columnas cuyo texto no cabe en una línea (estimado con
   * Arial, ~0,52 del tamaño por carácter; 0,58 en negrita), hasta el ancho de la caja.
   */
  function anchoSinCortes(tbl, gridCols, maxW) {
    const plantilla = gridCols.map((g) => +g.getAttribute("w"));
    const nec = plantilla.map(() => 0);
    const pt = 12700;
    for (const tr of kids(tbl, NS.a, "tr")) {
      let c = 0;
      for (const tc of kids(tr, NS.a, "tc")) {
        const span = +(tc.getAttribute("gridSpan") || 1);
        if (span === 1 && !tc.getAttribute("hMerge") && c < nec.length) {
          const pr = kid(tc, NS.a, "tcPr");
          const mar = (pr ? +(pr.getAttribute("marL") || 91440) + +(pr.getAttribute("marR") || 91440) : 182880);
          let w = 0;
          for (const p of kids(kid(tc, NS.a, "txBody"), NS.a, "p")) {
            let lw = 0;
            for (const r of kids(p, NS.a, "r")) {
              const rpr = kid(r, NS.a, "rPr");
              const sz = (rpr && +rpr.getAttribute("sz")) || 1000;
              const b = rpr && /^(1|true)$/.test(rpr.getAttribute("b") || "");
              lw += (kid(r, NS.a, "t").textContent || "").length * (sz / 100) * (b ? 0.58 : 0.52) * pt;
            }
            w = Math.max(w, lw);
          }
          nec[c] = Math.max(nec[c], Math.ceil(w + mar + 4 * pt));
        }
        c += span;
      }
    }
    // con un margen a cada lado de su espacio (no se pega al borde ni a la flecha de la lámina)
    const tope = Math.floor(maxW * 0.9);
    const suma = (xs) => xs.reduce((a, b) => a + b, 0);
    let w = plantilla.map((x, i) => Math.max(x, nec[i]));
    if (suma(w) > tope) {
      // la plantilla más lo que falta no cabe: lo justo para cada texto y el resto
      // repartido entre las columnas de números
      w = nec.slice();
      const extra = tope - suma(w);
      if (extra > 0 && w.length > 1) w = w.map((x, i) => (i ? x + Math.floor(extra / (w.length - 1)) : x));
      else if (extra < 0) w = w.map((x) => Math.floor(x * tope / suma(nec)));
    }
    gridCols.forEach((g, i) => g.setAttribute("w", w[i]));
  }

  function tableFrame(spec, templates, id, top, caja, opts) {
    const tpl = templates.tables[spec.template];
    if (!tpl) throw new BuildError(`No hay plantilla de tabla "${spec.template}".`);
    const doc = parse(tpl);
    const gf = doc.documentElement;
    const tbl = gf.getElementsByTagNameNS(NS.a, "tbl")[0];
    const gridCols = kids(kid(tbl, NS.a, "tblGrid"), NS.a, "gridCol");

    const firstRun = (tc) => {
      const body = kid(tc, NS.a, "txBody");
      const paras = kids(body, NS.a, "p");
      paras.slice(1).forEach((x) => x.remove());
      const p = paras[0];
      const runs = kids(p, NS.a, "r");
      runs.slice(1).forEach((x) => x.remove());
      if (runs.length) return runs[0];
      const r = el(doc, "a", "a:r");
      const end = kid(p, NS.a, "endParaRPr");
      if (end) {
        // el formato de la celda vacía está en endParaRPr: se copia al rPr del texto nuevo
        const rpr = el(doc, "a", "a:rPr");
        for (const at of Array.from(end.attributes)) rpr.setAttribute(at.name, at.value);
        for (const ch of Array.from(end.childNodes)) rpr.appendChild(ch.cloneNode(true));
        r.appendChild(rpr);
      }
      r.appendChild(el(doc, "a", "a:t"));
      p.insertBefore(r, end || null);
      return r;
    };
    const fillCell = (tc, text, style) => {
      const r = firstRun(tc);
      kid(r, NS.a, "t").textContent = String(text);
      if (!style) return;
      let rpr = kid(r, NS.a, "rPr");
      if (!rpr) { rpr = el(doc, "a", "a:rPr"); r.insertBefore(rpr, r.firstElementChild); }
      if (style.bold !== undefined && style.bold !== null) rpr.setAttribute("b", style.bold ? "1" : "0");
      if (style.color) {
        const fills = ["noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"];
        const old = fills.map((t) => kid(rpr, NS.a, t)).find(Boolean);
        const sf = frag(doc, `<a:solidFill><a:srgbClr val="${esc(style.color)}"/></a:solidFill>`);
        if (old) rpr.replaceChild(sf, old);
        else rpr.insertBefore(sf, kid(rpr, NS.a, "ln") ? kid(rpr, NS.a, "ln").nextSibling : rpr.firstElementChild);
      }
    };

    const minFila = opts && opts.min_fila ? opts.min_fila : STYLE.layout.table_min_row;
    if (opts && opts.sz) {
      for (const tag of ["rPr", "endParaRPr", "defRPr"]) {
        for (const r of Array.from(tbl.getElementsByTagNameNS(NS.a, tag))) r.setAttribute("sz", String(Math.round(opts.sz * 100)));
      }
      for (const pr of Array.from(tbl.getElementsByTagNameNS(NS.a, "tcPr"))) { pr.setAttribute("marT", "3775"); pr.setAttribute("marB", "0"); }
      for (const tr of kids(tbl, NS.a, "tr")) tr.setAttribute("h", String(Math.min(+tr.getAttribute("h"), minFila)));
    }
    let height;
    // caja fija (x, y, ancho, alto) de una lámina agrupada, o el área de contenido del layout
    const f = caja ? { left: caja[0], right: caja[0] + caja[2], top: caja[1], bottom: caja[1] + caja[3] } : STYLE.layout.frame;
    const frameW = f.right - f.left;
    if (caja) top = caja[1];
    if (spec.mode === "fill") {
      const trs = kids(tbl, NS.a, "tr");
      if (spec.cells.length > trs.length) throw new BuildError(`La plantilla ${spec.template} tiene ${trs.length} filas y la tabla trae ${spec.cells.length}.`);
      // negrita por fila según la tabla (p.ej. sólo Chile), y no la que traiga suelta la plantilla
      const negritaFila = {};
      if (!spec.cell_bold && Array.isArray(spec.preview)) {
        const datos = spec.preview.filter((f) => f && f.cells);
        let i = 0;
        spec.cells.forEach((row, r) => { if (row[0] !== null && row[0] !== undefined && i < datos.length) negritaFila[r] = !!datos[i++].bold; });
      }
      spec.cells.forEach((row, r) => {
        kids(trs[r], NS.a, "tc").forEach((tc, c) => {
          if (tc.getAttribute("hMerge") || row[c] === null || row[c] === undefined) return;
          const color = spec.cell_colors && spec.cell_colors[r] ? spec.cell_colors[r][c] : null;
          const bold = spec.cell_bold && spec.cell_bold[r] ? spec.cell_bold[r][c] : (r in negritaFila ? negritaFila[r] : null);
          fillCell(tc, row[c], color || bold !== null ? { color, bold } : null);
        });
      });
      trs.slice(spec.cells.length).forEach((tr) => tr.remove());
      const filas = kids(tbl, NS.a, "tr");
      height = filas.reduce((a, tr) => a + +tr.getAttribute("h"), 0);
      const disponible = f.bottom - top;
      if (height > disponible) {
        const k = disponible / height;
        filas.forEach((tr) => tr.setAttribute("h", Math.max(minFila, Math.floor(+tr.getAttribute("h") * k))));
        height = filas.reduce((a, tr) => a + +tr.getAttribute("h"), 0);
      }
    } else {
      const trs = kids(tbl, NS.a, "tr");
      const [header, proto] = trs;
      trs.slice(1).forEach((tr) => tr.remove());
      if (spec.columns.length !== gridCols.length) {
        throw new BuildError(`La plantilla ${spec.template} tiene ${gridCols.length} columnas y la tabla trae ${spec.columns.length}.`);
      }
      kids(header, NS.a, "tc").forEach((tc, i) => fillCell(tc, spec.columns[i]));
      spec.rows.forEach((row, ri) => {
        const tr = proto.cloneNode(true);
        const bold = spec.row_bold ? !!spec.row_bold[ri] : null;
        kids(tr, NS.a, "tc").forEach((tc, i) => fillCell(tc, row[i], bold === null ? null : { bold }));
        tbl.appendChild(tr);
      });
      // alto: filas compactadas si no caben (PowerPoint las agranda si el texto lo pide)
      const headerH = +header.getAttribute("h");
      const fit = Math.floor((f.bottom - top - headerH) / Math.max(spec.rows.length, 1));
      const rowH = Math.max(minFila, Math.min(+proto.getAttribute("h"), fit));
      kids(tbl, NS.a, "tr").slice(1).forEach((tr) => tr.setAttribute("h", rowH));
      height = headerH + rowH * spec.rows.length;
    }

    // ancho: se ajusta al área de contenido y se centra
    const libre = !!(opts && opts.centrar);  // junto a gráficos: tamaño natural, sólo se achica si no cabe
    if (libre) anchoSinCortes(tbl, gridCols, frameW);
    let width = gridCols.reduce((a, g) => a + +g.getAttribute("w"), 0);
    if (width > frameW || (caja && !libre)) {  // en una caja fija la tabla toma justo su ancho
      const k = frameW / width;
      gridCols.forEach((g) => g.setAttribute("w", Math.floor(+g.getAttribute("w") * k)));
      width = gridCols.reduce((a, g) => a + +g.getAttribute("w"), 0);
    }
    const xfrm = kid(gf, NS.p, "xfrm");
    kid(xfrm, NS.a, "off").setAttribute("x", f.left + Math.floor((frameW - width) / 2));
    kid(xfrm, NS.a, "off").setAttribute("y", top);
    kid(xfrm, NS.a, "ext").setAttribute("cx", width);
    kid(xfrm, NS.a, "ext").setAttribute("cy", height);
    const cnv = path(gf, "p:nvGraphicFramePr/p:cNvPr");
    cnv.setAttribute("id", id);
    cnv.setAttribute("name", String(spec.title || "Tabla").slice(0, 60));
    kids(cnv, NS.a, "extLst").forEach((x) => x.remove());
    return new XMLSerializer().serializeToString(gf);
  }

  /**
   * La flecha azul del layout (imagen en x 116813-378840, y 1536456-1906448 EMU): un
   * gráfico de fondo blanco que la tapa casi entera deja asomar un filo (una línea
   * vertical). Esa caja parte entonces justo en el borde izquierdo de la flecha.
   */
  const MARCA = [116813, 1536456, 262027, 369992];
  function sinAsomarMarca(b) {
    if (!Array.isArray(b)) return b;
    const [x, y, w, h] = b;
    const cruzaY = y < MARCA[1] + MARCA[3] && y + h > MARCA[1];
    if (cruzaY && x > MARCA[0] && x < MARCA[0] + MARCA[2]) return [MARCA[0], y, w + (x - MARCA[0]), h];
    return b;
  }

  /* ------------------------------------------------------------ paquete */
  function relsDoc(rels) {
    return XML_DECL + `<Relationships xmlns="${NS.pr}">` +
      rels.map(([id, type, target]) => `<Relationship Id="${id}" Type="${type}" Target="${esc(target)}"/>`).join("") + "</Relationships>";
  }

  async function findLayout(zip) {
    for (const name of Object.keys(zip.files)) {
      if (!/^ppt\/slideLayouts\/slideLayout\d+\.xml$/.test(name)) continue;
      const xml = await zip.file(name).async("string");
      if (xml.includes(`name="${LAYOUT_NAME}"`)) return name.replace("ppt/", "../");
    }
    throw new BuildError(`La plantilla base no tiene el layout "${LAYOUT_NAME}".`);
  }

  /**
   * deck: {slides: [{title, subtitle, key_message, source, items: [spec...]}]}
   * Cada item ya viene como spec resuelto (con title/subtitle finales).
   */
  async function build(deck, templates) {
    if (!deck.slides || !deck.slides.length) throw new BuildError("La presentación no tiene láminas.");
    if (!templates.style) throw new BuildError("Faltan los datos de estilo (vuelve a exportar el dashboard).");
    STYLE = templates.style;
    const zip = await JSZip.loadAsync(templates.base_pptx, { base64: true });
    // JSZip crea por defecto entradas de carpeta, que algunos servicios en la nube rechazan
    const put = (name, data, base64) => zip.file(name, data, { createFolders: false, base64: !!base64 });
    const layout = await findLayout(zip);

    const pres = parse(await zip.file("ppt/presentation.xml").async("string"));
    const presRels = parse(await zip.file("ppt/_rels/presentation.xml.rels").async("string"));
    const types = parse(await zip.file("[Content_Types].xml").async("string"));

    let nextRid = 1 + Math.max(0, ...Array.from(presRels.documentElement.children).map((r) => parseInt(r.getAttribute("Id").replace(/\D/g, ""), 10) || 0));
    const sldIdLst = pres.getElementsByTagNameNS(NS.p, "sldIdLst")[0];
    let nextSldId = 1 + Math.max(255, ...Array.from(sldIdLst.children).map((s) => +s.getAttribute("id")));

    const addOverride = (part, type) => {
      const o = types.createElementNS(NS.ct, "Override");
      o.setAttribute("PartName", part);
      o.setAttribute("ContentType", type);
      types.documentElement.appendChild(o);
    };
    const hasDefault = (ext) => Array.from(types.documentElement.children).some((d) => d.localName === "Default" && d.getAttribute("Extension").toLowerCase() === ext);
    if (!hasDefault("xlsx")) {
      const d = types.createElementNS(NS.ct, "Default");
      d.setAttribute("Extension", "xlsx");
      d.setAttribute("ContentType", CT.xlsx);
      types.documentElement.insertBefore(d, types.documentElement.firstElementChild);
    }

    let chartNo = 0, mediaNo = 0;
    if (!hasDefault("png")) {
      const dpng = types.createElementNS(NS.ct, "Default");
      dpng.setAttribute("Extension", "png");
      dpng.setAttribute("ContentType", "image/png");
      types.documentElement.insertBefore(dpng, types.documentElement.firstElementChild);
    }
    deck.slides.forEach((sdef, si) => {
      const items = sdef.items || [];
      if (!items.length) throw new BuildError(`La lámina ${si + 1} no tiene gráficos.`);
      const tables = items.filter((s) => s.kind === "table");
      if (items.length > 6) throw new BuildError(`La lámina ${si + 1} tiene más de 6 gráficos.`);

      const slideNo = si + 1;
      const subtitle = (sdef.subtitle || "").trim();
      const key = (sdef.key_message || "").trim();
      const source = (sdef.source || "").trim() || mergeSources(items.map((s) => s.source));
      let shapeId = 2;
      const shapes = [placeholder(shapeId++, '<p:ph type="title"/>', sdef.title || items[0].slide_title || "", "slide_title")];
      if (key) shapes.push(placeholder(shapeId++, '<p:ph type="body" idx="12" sz="half"/>', key, "key_message"));
      if (subtitle) shapes.push(placeholder(shapeId++, '<p:ph type="body" idx="14" sz="half"/>', subtitle, "slide_subtitle"));
      const fl = fuenteLayout(source);  // nota larga: caja más alta y gráficos más bajos
      shapes.push(placeholder(shapeId++, '<p:ph type="body" idx="15" sz="half"/>', source, "source", fl && fl.caja));

      const rels = [["rId1", REL.layout, layout]];
      const grupo = { titulo: sdef.title || items[0].slide_title || "", fuente: source, items: [] };
      if (SINK) SINK.push(grupo);
      const top = STYLE.layout.frame.top + (subtitle ? STYLE.layout.subtitle_shift : 0);
      const fijas = Array.isArray(sdef.boxes) && sdef.boxes.length === items.length ? sdef.boxes.map(sinAsomarMarca) : null;
      if (tables.length && items.length === 1) {
        const tf = tableFrame(tables[0], templates, shapeId++, top, fijas ? fijas[0] : null);
        shapes.push(tf);
        grupo.items.push({ tipo: "tabla", xml: tf, spec: tables[0] });
      } else {
        // tablas junto a gráficos: cada una en su caja, a su tamaño natural y centrada a lo ancho
        (fijas || boxes(items.length, top, fl && fl.bottom)).forEach((box, k) => {
          const spec = items[k];
          if (spec.kind === "table") {
            const tf = tableFrame(spec, templates, shapeId++, top, box, { centrar: !fijas });
            shapes.push(tf);
            grupo.items.push({ tipo: "tabla", xml: tf, spec, box });
            return;
          }
          chartNo += 1;
          const rid = `rId${k + 2}`;
          rels.push([rid, REL.chart, `../charts/chart${chartNo}.xml`]);
          const cx = chartPartXml(spec, templates, box[2] / 12700, box[3] / 12700);
          grupo.items.push({ tipo: "grafico", xml: cx, spec, box, catFormat: catFormatOf(parse(templates.charts[spec.template])) });
          put(`ppt/charts/chart${chartNo}.xml`, cx);
          put(`ppt/charts/_rels/chart${chartNo}.xml.rels`, relsDoc([["rId1", REL.pkg, `../embeddings/Microsoft_Excel_Sheet${chartNo}.xlsx`]]));
          put(`ppt/embeddings/Microsoft_Excel_Sheet${chartNo}.xlsx`, workbook(spec, catFormatOf(parse(templates.charts[spec.template]))));
          addOverride(`/ppt/charts/chart${chartNo}.xml`, CT.chart);
          shapes.push(chartFrame(shapeId++, spec.nombre || spec.id || "Gráfico", rid, box));
        });
      }

      // elementos fijos: la leyenda compartida de las proyecciones de tipo de cambio
      // se dibuja nativa (líneas + texto); otras imágenes se insertan tal cual
      (fijas ? sdef.pictures || [] : []).forEach((pic, k) => {
        const ley0 = (templates.leyendas || {})[pic.media];
        const ley = ley0 && leyendaFx(ley0, items);
        if (ley) {
          grupo.items.push({ tipo: "leyenda", pic, ley });
          shapes.push(leyendaXml(pic, ley, shapeId, (templates.style && templates.style.font) || "Arial"));
          shapeId += 1 + 2 * ley.length;
          return;
        }
        const src = (templates.media || {})[pic.media];
        if (!src) return;
        mediaNo += 1;
        const rid = `rIdImg${k + 1}`;
        const file = `image_v${mediaNo}.png`;
        put(`ppt/media/${file}`, src.split(",")[1], true);
        rels.push([rid, REL.image, `../media/${file}`]);
        const [x, y, cx, cy] = pic.box;
        shapes.push(`<p:pic><p:nvPicPr><p:cNvPr id="${shapeId++}" name="${esc(pic.name || "Imagen")}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>` +
          `<p:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
          `<p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`);
      });

      const slideXml = XML_DECL +
        `<p:sld xmlns:a="${NS.a}" xmlns:p="${NS.p}" xmlns:r="${NS.r}"><p:cSld><p:spTree>` +
        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>' +
        shapes.join("") + "</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>";
      put(`ppt/slides/slide${slideNo}.xml`, slideXml);
      put(`ppt/slides/_rels/slide${slideNo}.xml.rels`, relsDoc(rels));
      addOverride(`/ppt/slides/slide${slideNo}.xml`, CT.slide);

      const rid = `rId${nextRid++}`;
      const rel = presRels.createElementNS(NS.pr, "Relationship");
      rel.setAttribute("Id", rid);
      rel.setAttribute("Type", REL.slide);
      rel.setAttribute("Target", `slides/slide${slideNo}.xml`);
      presRels.documentElement.appendChild(rel);
      const sid = pres.createElementNS(NS.p, "p:sldId");
      sid.setAttribute("id", nextSldId++);
      sid.setAttributeNS(NS.r, "r:id", rid);
      sldIdLst.appendChild(sid);
    });

    put("ppt/presentation.xml", serialize(pres));
    put("ppt/_rels/presentation.xml.rels", serialize(presRels));
    put("[Content_Types].xml", serialize(types));
    await todoArial(zip);
    return zip.generateAsync({
      type: "blob",
      compression: "DEFLATE",
      mimeType: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    });
  }

  /* ------------------------------------------------------------ Informe de Inflación */
  /** "**negrita** y *cursiva*" -> [{t, b, i}] */
  function runsDe(markup) {
    const out = [];
    let b = false, i = false;
    for (const tok of String(markup || "").replace(/\{ref\}\s?/g, "").split(/(\*\*|\*)/)) {
      if (tok === "**") b = !b;
      else if (tok === "*") i = !i;
      else if (tok) out.push({ t: tok, b, i });
    }
    return out;
  }

  function parrafoXml(markup, ppr, sz) {
    const runs = runsDe(markup).map((r) => `<a:r><a:rPr lang="es-CL"${sz ? ` sz="${sz}"` : ""}${r.b ? ' b="1"' : ""}${r.i ? ' i="1"' : ""} dirty="0"/>` +
      `<a:t${/^\s|\s$/.test(r.t) ? ' xml:space="preserve"' : ""}>${esc(r.t)}</a:t></a:r>`).join("");
    return `<a:p>${ppr}${runs}</a:p>`;
  }

  function cuadroTexto(id, ph, caja, parrafos, bodyPr) {
    const xfrm = caja ? `<p:spPr><a:xfrm><a:off x="${caja[0]}" y="${caja[1]}"/><a:ext cx="${caja[2]}" cy="${caja[3]}"/></a:xfrm></p:spPr>` : "<p:spPr/>";
    return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Texto ${id}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr>${ph}</p:nvPr></p:nvSpPr>` +
      `${xfrm}<p:txBody>${bodyPr || "<a:bodyPr/>"}<a:lstStyle/>${parrafos.join("") || "<a:p/>"}</p:txBody></p:sp>`;
  }

  /** Texto de un gráfico pensado para la tarjeta azul puesto sobre fondo claro (o al revés). */
  /** Área del gráfico sin relleno (los gráficos del informe van sobre la página gris azulada). */
  function areaTransparente(doc) {
    const sp = kid(doc.documentElement, NS.c, "spPr");
    if (!sp) return;
    ["noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"].map((t) => kid(sp, NS.a, t)).filter(Boolean).forEach((x) => x.remove());
    const geo = ["xfrm", "custGeom", "prstGeom"].map((t) => kid(sp, NS.a, t)).filter(Boolean).pop();
    const nf = frag(doc, "<a:noFill/>");
    sp.insertBefore(nf, geo ? geo.nextSibling : sp.firstChild);
  }

  function recolorText(doc, color, grid) {
    const fills = ["noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"];
    for (const tag of ["defRPr", "rPr", "endParaRPr"]) {
      for (const rpr of Array.from(doc.getElementsByTagNameNS(NS.a, tag))) {
        if (COLOR_FIJO.has(rpr)) continue;  // rótulos con color elegido según la barra de detrás
        fills.map((t) => kid(rpr, NS.a, t)).filter(Boolean).forEach((x) => x.remove());
        const sf = frag(doc, `<a:solidFill><a:srgbClr val="${color}"/></a:solidFill>`);
        const ln = kid(rpr, NS.a, "ln");
        rpr.insertBefore(sf, ln ? ln.nextSibling : rpr.firstElementChild);
      }
    }
    for (const g of Array.from(doc.getElementsByTagNameNS(NS.c, "majorGridlines"))) {
      const ln = path(g, "c:spPr/a:ln");
      const sf = ln && kid(ln, NS.a, "solidFill");
      if (sf) ln.replaceChild(frag(doc, `<a:solidFill><a:srgbClr val="${grid}"/></a:solidFill>`), sf);
    }
  }

  /**
   * Misma tipografía en todas las figuras del informe (pt): el título en
   * negrita a szTit y todo lo demás (ejes, leyenda, rótulos) a sz. Los textos
   * sin tamaño propio heredan el del c:txPr del gráfico, que se fija también.
   */
  function tipografiaInforme(doc, sz, szTit) {
    const cs = doc.documentElement;
    let tx = kid(cs, NS.c, "txPr");
    if (!tx) {
      tx = frag(doc, `<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${sz * 100}"/></a:pPr><a:endParaRPr lang="es-CL"/></a:p></c:txPr>`);
      const ext = kid(cs, NS.c, "externalData");
      cs.insertBefore(tx, ext || null);
    }
    const titulo = path(cs, "c:chart/c:title");
    for (const tag of ["defRPr", "rPr", "endParaRPr"]) {
      for (const r of Array.from(doc.getElementsByTagNameNS(NS.a, tag))) {
        const enTitulo = titulo && titulo.contains(r);
        r.setAttribute("sz", String(Math.round((enTitulo ? szTit : sz) * 100)));
        if (enTitulo && tag !== "endParaRPr") r.setAttribute("b", "1");
      }
    }
  }

  /**
   * Reporte de Inflación (formato vertical del informe de octubre 2026).
   * inf: {titulo, paginas: [{tipo: "A"|"B"|"C"|"PM", resumen: [markup], texto: [markup],
   *       caja_texto, objetos: [{spec, caja, tarjeta, rotulo}], imagen?}]}
   * "PM" es la última página, "Política Monetaria", con la foto (imagen) si no lleva gráficos.
   * La paginación (qué texto y qué objetos van en cada página) la decide la
   * página web (app.js), igual que su vista previa.
   */
  async function buildInforme(inf, templates) {
    if (!inf.paginas || !inf.paginas.length) throw new BuildError("El informe está vacío.");
    STYLE = templates.style;
    const I = STYLE.informe, T = templates.informe;
    const zip = await JSZip.loadAsync(T.base_pptx, { base64: true });
    const put = (name, data, o) => zip.file(name, data, Object.assign({ createFolders: false }, o || {}));
    const pres = parse(await zip.file("ppt/presentation.xml").async("string"));
    const presRels = parse(await zip.file("ppt/_rels/presentation.xml.rels").async("string"));
    const types = parse(await zip.file("[Content_Types].xml").async("string"));
    const layoutDe = {};
    for (const name of Object.keys(zip.files)) {
      if (!/^ppt\/slideLayouts\/slideLayout\d+\.xml$/.test(name)) continue;
      const m = /<p:cSld name="([^"]*)"/.exec(await zip.file(name).async("string"));
      if (m) layoutDe[m[1].trim()] = name.replace("ppt/", "../");
    }
    // ícono ▶ de la página B (media del layout), para dibujarlo en la lámina cuando la tarjeta se desplaza
    let iconoB = null;
    if (layoutDe[I.layouts.B]) {
      const rl = zip.file(layoutDe[I.layouts.B].replace("../slideLayouts/", "ppt/slideLayouts/_rels/") + ".rels");
      const m = rl && /relationships\/image" Target="(\.\.\/media\/[^"]+)"/.exec(await rl.async("string"));
      if (m) iconoB = m[1];
    }
    let nextRid = 1 + Math.max(0, ...Array.from(presRels.documentElement.children).map((r) => parseInt(r.getAttribute("Id").replace(/\D/g, ""), 10) || 0));
    const sldIdLst = pres.getElementsByTagNameNS(NS.p, "sldIdLst")[0];
    let nextSldId = 1 + Math.max(255, ...Array.from(sldIdLst.children).map((s) => +s.getAttribute("id")));
    const addOverride = (part, type) => {
      const o = types.createElementNS(NS.ct, "Override");
      o.setAttribute("PartName", part);
      o.setAttribute("ContentType", type);
      types.documentElement.appendChild(o);
    };
    if (!Array.from(types.documentElement.children).some((x) => x.localName === "Default" && x.getAttribute("Extension").toLowerCase() === "xlsx")) {
      const dx = types.createElementNS(NS.ct, "Default");
      dx.setAttribute("Extension", "xlsx");
      dx.setAttribute("ContentType", CT.xlsx);
      types.documentElement.insertBefore(dx, types.documentElement.firstElementChild);
    }

    const tituloRuns = (sz) => {
      const rp = (b) => `<a:rPr lang="es-CL"${sz ? ` sz="${sz}"` : ""}${b ? "" : ' b="0"'} dirty="0"><a:solidFill><a:srgbClr val="${I.titulo.color}"/></a:solidFill></a:rPr>`;
      return `<a:r>${rp(true)}<a:t xml:space="preserve">${esc(I.titulo.negrita)}</a:t></a:r><a:r>${rp(false)}<a:t>${esc(inf.titulo || "")}</a:t></a:r>`;
    };
    const sz = I.texto.sz;
    let chartNo = 0;
    inf.paginas.forEach((pg, pi) => {
      const nomLayout = I.layouts[pg.fondo || pg.tipo];
      const layout = layoutDe[nomLayout];
      if (!layout) throw new BuildError(`La plantilla del informe no tiene el layout "${nomLayout}".`);
      let id = 2;
      const shapes = [];
      const relsExtra = [];
      if (pg.tarjeta_caja) {  // tarjeta azul e ícono ▶ más abajo (layout "sin tarjeta"): mismo radio que en el layout
        const [cx, cy, cw, ch] = pg.tarjeta_caja;
        const adj = Math.round((I.B.tarjeta_radio * I.B.tarjeta_caja[3]) / ch);
        shapes.push(`<p:sp><p:nvSpPr><p:cNvPr id="${id++}" name="Tarjeta"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
          `<p:spPr><a:xfrm><a:off x="${cx}" y="${cy}"/><a:ext cx="${cw}" cy="${ch}"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val ${adj}"/></a:avLst></a:prstGeom>` +
          `<a:solidFill><a:srgbClr val="${I.B.tarjeta_color}"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr>` +
          '<p:txBody><a:bodyPr rtlCol="0" anchor="ctr"/><a:lstStyle/><a:p><a:endParaRPr lang="es-CL"/></a:p></p:txBody></p:sp>');
        if (iconoB) {
          const rid = "rIdIcono";
          relsExtra.push([rid, REL.image, iconoB]);
          const [ix, iy, iw, ih] = pg.icono;
          shapes.push(`<p:pic><p:nvPicPr><p:cNvPr id="${id++}" name="Ícono" descr=""/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>` +
            `<p:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
            `<p:spPr><a:xfrm><a:off x="${ix}" y="${iy}"/><a:ext cx="${iw}" cy="${ih}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`);
        }
      }
      if (pg.tipo === "A") {
        // título en una línea: caja más ancha que la del layout y sin ajuste de línea
        shapes.push(cuadroTexto(id++, '<p:ph type="body" sz="quarter" idx="13"/>', I.A.titulo,
          [`<a:p><a:pPr marL="0" indent="0"><a:buNone/></a:pPr>${tituloRuns(I.titulo.sz_A)}</a:p>`], '<a:bodyPr wrap="none"/>'));
        if ((pg.resumen || []).length) {
          // caja y escala calculadas en la paginación (app.js, ajustarTexto): el resumen se alarga
          // sobre el espacio libre y, si aún no cabe, la letra y el espacio antes se achican
          const k = pg.escala_resumen || 1;
          const spc = k < 1 ? `<a:spcBef><a:spcPts val="${Math.round(I.texto.espacio_antes * k)}"/></a:spcBef>` : "";
          const ppr = `<a:pPr algn="just">${spc}<a:buClr><a:schemeClr val="accent1"><a:lumMod val="50000"/></a:schemeClr></a:buClr></a:pPr>`;
          shapes.push(cuadroTexto(id++, '<p:ph type="body" idx="19"/>', pg.caja_resumen || I.A.resumen,
            pg.resumen.map((m) => parrafoXml(m, ppr, k < 1 ? Math.round(sz * k) : null))));
        }
      } else if (pg.tipo === "PM") {
        // "Política Monetaria": como la 3ª página del informe original (título del layout
        // "Texto + img", 14 pt, la primera palabra en negrita, centrado en su caja)
        const [t1, t2] = I.PM.titulo_texto;
        shapes.push(`<p:sp><p:nvSpPr><p:cNvPr id="${id++}" name="Título"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>` +
          `<p:spPr/><p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:r><a:rPr lang="es-CL" dirty="0"/><a:t xml:space="preserve">${esc(t1)}</a:t></a:r>` +
          `<a:r><a:rPr lang="es-CL" b="0" dirty="0"/><a:t>${esc(t2)}</a:t></a:r></a:p></p:txBody></p:sp>`);
      } else {
        shapes.push(`<p:sp><p:nvSpPr><p:cNvPr id="${id++}" name="Título"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>` +
          `<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p>${tituloRuns(null)}</a:p></p:txBody></p:sp>`);
      }
      if ((pg.texto || []).length) {
        if (pg.tipo === "PM") {  // columna izquierda: 9,5 pt (del layout), justificado, como el original
          const k = pg.escala_texto || 1;  // letra achicada si el texto no cabe en la columna (ajustarTexto)
          const ppr = k < 1 ? `<a:pPr algn="just"><a:spcBef><a:spcPts val="${Math.round(I.texto.espacio_antes * k)}"/></a:spcBef></a:pPr>` : '<a:pPr algn="just"/>';
          shapes.push(cuadroTexto(id++, '<p:ph type="body" sz="half" idx="2"/>', pg.caja_texto,
            pg.texto.map((m) => parrafoXml(m, ppr, k < 1 ? Math.round(sz * k) : null))));
        } else {
          const ph = { A: '<p:ph type="body" sz="quarter" idx="17"/>', B: '<p:ph type="body" idx="15"/>', C: '<p:ph type="body" idx="13"/>' }[pg.tipo];
          const ppr = '<a:pPr marL="0" indent="0" algn="just"><a:buNone/></a:pPr>';
          shapes.push(cuadroTexto(id++, ph, pg.caja_texto, pg.texto.map((m) => parrafoXml(m, ppr, sz))));
        }
      }
      const rels = [["rId1", REL.layout, layout], ...relsExtra];
      if (pg.imagen) {  // foto del Banco Central en el marcador de imagen del layout (recortada como en el original)
        const datos = T.imagenes && T.imagenes[pg.imagen];
        if (!datos) throw new BuildError(`Falta la imagen "${pg.imagen}" de la plantilla del informe.`);
        const media = `ppt/media/${pg.imagen}.jpeg`;
        if (!zip.file(media)) put(media, datos.replace(/^data:[^,]*,/, ""), { base64: true });
        const rid = `rId${(pg.objetos || []).length + 2}`;
        rels.push([rid, REL.image, `../media/${pg.imagen}.jpeg`]);
        const rc = I.PM.recorte;
        shapes.push(`<p:pic><p:nvPicPr><p:cNvPr id="${id++}" name="Imagen" descr="Edificio Banco Central de Chile"/>` +
          '<p:cNvPicPr><a:picLocks noGrp="1" noChangeAspect="1"/></p:cNvPicPr><p:nvPr><p:ph type="pic" idx="1"/></p:nvPr></p:nvPicPr>' +
          `<p:blipFill><a:blip r:embed="${rid}"/><a:srcRect l="${rc.l}" r="${rc.r}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
          '<p:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>');
      }
      (pg.objetos || []).forEach((o, k) => {
        const spec = o.spec;
        const grupo = { titulo: o.rotulo || spec.title || "", fuente: spec.source_informe || spec.source || "", items: [],
          fondo: o.tarjeta ? I.colores.fondo_tarjeta : I.colores.fondo_pagina };
        if (SINK) SINK.push(grupo);
        if (spec.kind === "table") {
          const propia = spec.template_informe && T.tables[spec.template_informe];
          const s2 = Object.assign({}, spec, { template: propia ? spec.template_informe : spec.template, mode: propia && spec.mode_informe ? spec.mode_informe : spec.mode });
          if (propia && Array.isArray(s2.cells)) {
            s2.cells = s2.cells.map((r) => r.slice());
            s2.cells[0][0] = o.rotulo;
          }
          // tabla de la presentación en el informe: con la tipografía de las figuras del informe
          const tf = tableFrame(s2, propia ? T : templates, id++, o.caja[1], o.caja,
            propia || !I.grafico ? null : { sz: I.grafico.sz, min_fila: I.min_fila_tabla || 168462 });
          shapes.push(tf);
          grupo.items.push({ tipo: "tabla", xml: tf, spec: s2 });
          return;
        }
        const propia = spec.template_informe && T.charts[spec.template_informe];
        const xml = propia ? T.charts[spec.template_informe] : templates.charts[spec.template];
        if (!xml) throw new BuildError(`No hay plantilla para "${spec.nombre || spec.id}".`);
        const doc = parse(xml);
        const cs = doc.documentElement;
        const ext = frag(doc, '<c:externalData r:id="rId1"><c:autoUpdate val="0"/></c:externalData>');
        let anchor = null;
        for (let n = cs.firstElementChild; n; n = n.nextElementSibling) if (AFTER_EXTERNAL_DATA.includes(n.localName)) { anchor = n; break; }
        if (anchor) cs.insertBefore(ext, anchor); else cs.appendChild(ext);
        writeSeries(doc, spec);
        setValueAxis(doc, spec.axis);
        setChartTitle(doc, o.rotulo, "");  // el rótulo "Fig. n: ..." ya incluye el subtítulo
        if (!propia) areaTransparente(doc);  // plantilla de la presentación (blanca): en el informe, sobre la página
        if (I.grafico) tipografiaInforme(doc, I.grafico.sz, I.grafico.titulo_sz);
        ajustarRotulos(doc, spec, o.caja[2] / 12700, I.grafico ? I.grafico.sz : 7, o.caja[3] / 12700);
        if (spec.point_colors) {
          const s0 = doc.getElementsByTagNameNS(NS.c, "ser")[0];
          if (s0) setPointColors(doc, s0, spec.point_colors, spec.chart_type === "pie");
        }
        const tplTarjeta = !!(propia && (T.chart_style[spec.template_informe] || {}).tarjeta);
        if (o.tarjeta && !tplTarjeta) recolorText(doc, I.colores.texto_tarjeta, "FFFFFF");
        if (!o.tarjeta && tplTarjeta) recolorText(doc, I.colores.texto_grafico, I.colores.grilla_clara);
        chartNo += 1;
        const rid = `rId${k + 2}`;
        rels.push([rid, REL.chart, `../charts/chart${chartNo}.xml`]);
        const cx = serialize(doc);
        grupo.items.push({ tipo: "grafico", xml: cx, spec, box: o.caja, catFormat: catFormatOf(parse(xml)) });
        put(`ppt/charts/chart${chartNo}.xml`, cx);
        put(`ppt/charts/_rels/chart${chartNo}.xml.rels`, relsDoc([["rId1", REL.pkg, `../embeddings/Microsoft_Excel_Sheet${chartNo}.xlsx`]]));
        put(`ppt/embeddings/Microsoft_Excel_Sheet${chartNo}.xlsx`, workbook(spec, catFormatOf(parse(xml))));
        addOverride(`/ppt/charts/chart${chartNo}.xml`, CT.chart);
        shapes.push(chartFrame(id++, spec.nombre || spec.id || "Gráfico", rid, o.caja));
      });

      const slideNo = pi + 1;
      put(`ppt/slides/slide${slideNo}.xml`, XML_DECL +
        `<p:sld xmlns:a="${NS.a}" xmlns:p="${NS.p}" xmlns:r="${NS.r}"><p:cSld><p:spTree>` +
        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>' +
        shapes.join("") + "</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>");
      put(`ppt/slides/_rels/slide${slideNo}.xml.rels`, relsDoc(rels));
      addOverride(`/ppt/slides/slide${slideNo}.xml`, CT.slide);
      const rid = `rId${nextRid++}`;
      const rel = presRels.createElementNS(NS.pr, "Relationship");
      rel.setAttribute("Id", rid);
      rel.setAttribute("Type", REL.slide);
      rel.setAttribute("Target", `slides/slide${slideNo}.xml`);
      presRels.documentElement.appendChild(rel);
      const sid = pres.createElementNS(NS.p, "p:sldId");
      sid.setAttribute("id", nextSldId++);
      sid.setAttributeNS(NS.r, "r:id", rid);
      sldIdLst.appendChild(sid);
    });
    put("ppt/presentation.xml", serialize(pres));
    put("ppt/_rels/presentation.xml.rels", serialize(presRels));
    put("[Content_Types].xml", serialize(types));
    return zip.generateAsync({ type: "blob", compression: "DEFLATE", mimeType: "application/vnd.openxmlformats-officedocument.presentationml.presentation" });
  }

  /* ------------------------------------------------------------ Excel de gráficos */
  /*
   * Excel con los gráficos de la presentación (una hoja por lámina) o del informe
   * (una hoja por figura o tabla). Los gráficos son los MISMOS que genera el
   * PowerPoint (mismo XML de gráfico, mismo tamaño en EMU), con sus series
   * apuntando a los datos (valores, sin fórmulas) que van en la misma hoja, debajo.
   * Las tablas, que Excel no admite como objeto de dibujo, van como celdas con el
   * formato de la tabla (anchos, altos, rellenos, bordes, fuente, combinadas).
   */
  const NS_X = {
    main: "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    xdr: "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
  };
  const REL_X = {
    doc: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
    sheet: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
    styles: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles",
    theme: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme",
    drawing: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing",
  };
  const CT_X = {
    book: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
    sheet: "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml",
    styles: "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml",
    theme: "application/vnd.openxmlformats-officedocument.theme+xml",
    drawing: "application/vnd.openxmlformats-officedocument.drawing+xml",
  };
  const EMU_PT = 12700;
  const FILA_PT = 15;              // alto de las filas de la hoja
  const FILAS_TITULO = [18, 15, 15]; // título, fuente y una fila en blanco antes del dibujo
  const MARGEN_X = 9525 * 8;       // el dibujo parte a 8 px del borde

  function letraCol(s) { // "AB" -> 27 (0 = A)
    let n = 0;
    for (const ch of s) n = n * 26 + (ch.charCodeAt(0) - 64);
    return n - 1;
  }

  /** Estilos de celda: fuentes, rellenos, bordes y formatos, sin repetir. */
  function Estilos() {
    const fonts = [], fills = [], borders = [], fmts = [], xfs = [];
    const idx = (arr, key) => { let i = arr.indexOf(key); if (i < 0) { arr.push(key); i = arr.length - 1; } return i; };
    const base = { name: "Arial", sz: 10 };
    idx(fonts, JSON.stringify(base));
    idx(fills, "none"); idx(fills, "gray125");
    idx(borders, "{}");
    idx(xfs, JSON.stringify({ font: 0, fill: 0, border: 0, fmt: 0 }));
    const fmtId = (code) => {
      if (!code || code === "General") return 0;
      return 164 + idx(fmts, code);
    };
    return {
      /** {font: {name, sz, b, i, color}, fill: "RRGGBB", border: {l,r,t,b: {style,color}}, fmt, h, v, wrap} */
      xf(o = {}) {
        const f = Object.assign({}, base, o.font || {});
        const key = {
          font: idx(fonts, JSON.stringify(f)),
          fill: o.fill ? idx(fills, o.fill) : 0,
          border: o.border ? idx(borders, JSON.stringify(o.border)) : 0,
          fmt: fmtId(o.fmt), h: o.h || null, v: o.v || null, wrap: !!o.wrap,
        };
        return idx(xfs, JSON.stringify(key));
      },
      xml() {
        const font = (k) => {
          const f = JSON.parse(k);
          return `<font>${f.b ? "<b/>" : ""}${f.i ? "<i/>" : ""}<sz val="${f.sz}"/>${f.color ? `<color rgb="FF${f.color}"/>` : ""}<name val="${esc(f.name)}"/></font>`;
        };
        const fill = (k) => (k === "none" || k === "gray125" ? `<fill><patternFill patternType="${k}"/></fill>`
          : `<fill><patternFill patternType="solid"><fgColor rgb="FF${k}"/><bgColor indexed="64"/></patternFill></fill>`);
        const border = (k) => {
          const b = JSON.parse(k);
          const lado = (n, t) => (b[t] ? `<${n} style="${b[t].style}"><color rgb="FF${b[t].color}"/></${n}>` : `<${n}/>`);
          return `<border>${lado("left", "l")}${lado("right", "r")}${lado("top", "t")}${lado("bottom", "b")}<diagonal/></border>`;
        };
        const xf = (k) => {
          const x = JSON.parse(k);
          const al = x.h || x.v || x.wrap ? `<alignment${x.h ? ` horizontal="${x.h}"` : ""}${x.v ? ` vertical="${x.v}"` : ""}${x.wrap ? ' wrapText="1"' : ""}/>` : "";
          return `<xf numFmtId="${x.fmt}" fontId="${x.font}" fillId="${x.fill}" borderId="${x.border}" xfId="0"` +
            `${x.fmt ? ' applyNumberFormat="1"' : ""}${x.font ? ' applyFont="1"' : ""}${x.fill ? ' applyFill="1"' : ""}${x.border ? ' applyBorder="1"' : ""}` +
            (al ? ` applyAlignment="1">${al}</xf>` : "/>");
        };
        return XML_DECL + `<styleSheet xmlns="${NS_X.main}">` +
          (fmts.length ? `<numFmts count="${fmts.length}">${fmts.map((c, i) => `<numFmt numFmtId="${164 + i}" formatCode="${esc(c)}"/>`).join("")}</numFmts>` : "") +
          `<fonts count="${fonts.length}">${fonts.map(font).join("")}</fonts>` +
          `<fills count="${fills.length}">${fills.map(fill).join("")}</fills>` +
          `<borders count="${borders.length}">${borders.map(border).join("")}</borders>` +
          '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
          `<cellXfs count="${xfs.length}">${xfs.map(xf).join("")}</cellXfs>` +
          '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';
      },
    };
  }

  /** Una hoja: celdas, altos, anchos, combinadas y el dibujo (gráficos y leyendas). */
  function Hoja(nombre) {
    const celdas = new Map(), altos = new Map(), anchos = new Map(), merges = [];
    return {
      nombre, anclas: [], graficos: [], area: null,
      /** Ancho en EMU de la columna c (Excel: ancho en caracteres × 7 px + 5 px de margen). */
      anchoEmu(c) { const w = anchos.get(c); return (w ? Math.trunc(w * 7 + 5) : 64) * 9525; },
      set(r, c, v, s) {
        if (v === null || v === undefined || v === "") { if (s) celdas.set(`${r},${c}`, { r, c, v: null, s }); return; }
        celdas.set(`${r},${c}`, { r, c, v, s });
      },
      alto(r, pt) { altos.set(r, pt); },
      altoDe(r) { return altos.get(r) || FILA_PT; },
      ancho(c, w) { anchos.set(c, Math.max(anchos.get(c) || 0, w)); },
      merge(r0, c0, r1, c1) { merges.push(`${colLetter(c0)}${r0 + 1}:${colLetter(c1)}${r1 + 1}`); },
      xml(drawingRid) {
        const filas = new Map();
        for (const x of celdas.values()) (filas.get(x.r) || filas.set(x.r, []).get(x.r)).push(x);
        for (const r of altos.keys()) if (!filas.has(r)) filas.set(r, []);
        const rows = [...filas.keys()].sort((a, b) => a - b).map((r) => {
          const cs = filas.get(r).sort((a, b) => a.c - b.c).map((x) => {
            const ref = colLetter(x.c) + (r + 1), s = x.s ? ` s="${x.s}"` : "";
            if (x.v === null) return `<c r="${ref}"${s}/>`;
            if (typeof x.v === "number") return `<c r="${ref}"${s}><v>${x.v}</v></c>`;
            return `<c r="${ref}"${s} t="inlineStr"><is><t xml:space="preserve">${esc(x.v)}</t></is></c>`;
          }).join("");
          const ht = altos.get(r);
          return `<row r="${r + 1}"${ht ? ` ht="${ht}" customHeight="1"` : ""}>${cs}</row>`;
        }).join("");
        const cols = [...anchos.keys()].sort((a, b) => a - b)
          .map((c) => `<col min="${c + 1}" max="${c + 1}" width="${anchos.get(c).toFixed(2)}" customWidth="1"/>`).join("");
        return XML_DECL + `<worksheet xmlns="${NS_X.main}" xmlns:r="${NS.r}">` +
          '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><sheetViews><sheetView workbookViewId="0" showGridLines="0"/></sheetViews>' +
          `<sheetFormatPr defaultRowHeight="${FILA_PT}" customHeight="1"/>` +
          (cols ? `<cols>${cols}</cols>` : "") + `<sheetData>${rows}</sheetData>` +
          (merges.length ? `<mergeCells count="${merges.length}">${merges.map((m) => `<mergeCell ref="${m}"/>`).join("")}</mergeCells>` : "") +
          '<pageMargins left="0.5" right="0.5" top="0.6" bottom="0.6" header="0.3" footer="0.3"/>' +
          '<pageSetup orientation="landscape" fitToWidth="1" fitToHeight="1"/>' +
          (drawingRid ? `<drawing r:id="${drawingRid}"/>` : "") + "</worksheet>";
      },
    };
  }

  /** Nombre de hoja válido (31 caracteres, sin []:*?/\) y sin repetir. */
  function nombreHoja(txt, usados) {
    let base = String(txt || "Hoja").replace(/[\[\]:*?\/\\]/g, " ").replace(/\s+/g, " ").trim();
    if (base.length > 31) { const c = base.slice(0, 31); base = c.slice(0, c.lastIndexOf(" ") > 15 ? c.lastIndexOf(" ") : 31); }
    base = base.replace(/[\s,(.-]+$/, "") || "Hoja";
    base = base.replace(/^'+|'+$/g, "");
    let n = base, k = 2;
    while (usados.has(n.toLowerCase())) { const suf = ` (${k++})`; n = base.slice(0, 31 - suf.length) + suf; }
    usados.add(n.toLowerCase());
    return n;
  }

  /** Datos de un gráfico (mismo diseño que su planilla embebida) a partir de (r0, c0). */
  function escribirDatos(hoja, est, spec, catFormat, r0, c0) {
    const { depth, leaves, parents, dates } = flatCats(spec);
    const fmt = spec.number_format || "General";
    const sTit = est.xf({ font: { b: true } });
    const sHead = est.xf({ font: { b: true }, h: "center", wrap: true, border: { b: { style: "thin", color: "808080" } } });
    const sFecha = est.xf({ fmt: catFormat || "yyyy-mm-dd", h: "left" });
    const sCat = est.xf({});
    const sVal = new Map();
    const estVal = (f) => sVal.get(f) || sVal.set(f, est.xf({ fmt: f })).get(f);
    hoja.set(r0 - 1, c0, [spec.title, spec.subtitle].filter(Boolean).join(" "), sTit);
    for (let c = 0; c < depth; c++) hoja.set(r0, c0 + c, null, sHead);
    spec.series.forEach((s, j) => hoja.set(r0, c0 + depth + j, s.name, sHead));
    const parentAt = new Map(parents.map((p) => [p.idx, p.label]));
    leaves.forEach((leaf, i) => {
      const r = r0 + 1 + i;
      if (depth === 2) { hoja.set(r, c0, parentAt.get(i), sCat); hoja.set(r, c0 + 1, leaf, sCat); }
      else if (dates) hoja.set(r, c0, dates[i], sFecha);
      else hoja.set(r, c0, leaf, sCat);
      spec.series.forEach((s, j) => hoja.set(r, c0 + depth + j, s.values[i], estVal(s.number_format || fmt)));
    });
    hoja.ancho(c0, dates ? 10 : Math.min(28, Math.max(8, ...leaves.map((l) => String(l).length + 2))));
    if (depth === 2) hoja.ancho(c0 + 1, Math.min(28, Math.max(8, ...leaves.map((l) => String(l).length + 2))));
    spec.series.forEach((s, j) => hoja.ancho(c0 + depth + j, Math.min(16, Math.max(9, String(s.name).length * 0.9 + 2))));
    return depth + spec.series.length;
  }

  /** El XML del gráfico del PowerPoint con sus rangos apuntando a la hoja (desde r0, c0). */
  function graficoParaHoja(xml, hoja, r0, c0, fondo) {
    const doc = parse(xml);
    const cs = doc.documentElement;
    kids(cs, NS.c, "externalData").forEach((x) => x.remove());
    if (fondo) {  // área transparente (informe): se rellena con el fondo de la página o de la tarjeta
      const sp = kid(cs, NS.c, "spPr");
      const nf = sp && kid(sp, NS.a, "noFill");
      if (nf) sp.replaceChild(frag(doc, `<a:solidFill><a:srgbClr val="${fondo}"/></a:solidFill>`), nf);
      else if (!sp) cs.insertBefore(frag(doc, `<c:spPr><a:solidFill><a:srgbClr val="${fondo}"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr>`),
        ["txPr", "externalData", "printSettings", "userShapes", "extLst"].map((t) => kid(cs, NS.c, t)).find(Boolean) || null);
    }
    const hojaRef = `'${hoja.nombre.replace(/'/g, "''")}'`;
    for (const f of Array.from(doc.getElementsByTagNameNS(NS.c, "f"))) {
      if (!/^Sheet1!/.test(f.textContent)) continue;
      f.textContent = f.textContent.replace(/^Sheet1!/, hojaRef + "!")
        .replace(/\$([A-Z]+)\$(\d+)/g, (_, col, row) => `$${colLetter(letraCol(col) + c0)}$${+row + r0}`);
    }
    return serialize(doc);
  }

  /** Celdas con formato a partir de la tabla (a:tbl) tal como queda en el PowerPoint. */
  function escribirTabla(hoja, est, xml, r0, c0) {
    const gf = parse(xml).documentElement;
    const tbl = gf.getElementsByTagNameNS(NS.a, "tbl")[0];
    const cols = kids(kid(tbl, NS.a, "tblGrid"), NS.a, "gridCol").map((g) => +g.getAttribute("w"));
    cols.forEach((w, c) => hoja.ancho(c0 + c, Math.max(2, w / 9525 / 7)));
    const color = (n) => { const s = n && path(n, "a:solidFill/a:srgbClr"); return s ? s.getAttribute("val") : null; };
    const linea = (ln) => {
      if (!ln || kid(ln, NS.a, "noFill")) return null;
      const c = color(ln);
      if (!c) return null;
      const w = +(ln.getAttribute("w") || 12700);
      return { style: w >= 25400 ? "medium" : w > 0 ? "thin" : "hair", color: c };
    };
    // números escritos como texto: cada tabla usa un separador decimal ("1,039" y "1.08", o
    // "1.039" y "1,08"); se deduce de los números que no pueden ser de miles (p.ej. "0.9")
    const textos = Array.from(tbl.getElementsByTagNameNS(NS.a, "t")).map((t) => t.textContent.trim());
    const punto = textos.some((t) => /^[+\-\u2212]?\d+\.(\d{1,2}|\d{4,})%?$/.test(t));
    const coma = textos.some((t) => /^[+\-\u2212]?\d+,(\d{1,2}|\d{4,})%?$/.test(t));
    const dec = coma && !punto ? "," : ".", mil = dec === "." ? "," : ".";
    const reMil = mil === "," ? "\\d{1,3}(?:,\\d{3})+" : "\\d{1,3}(?:\\.\\d{3})+";
    const reNum = new RegExp(`^([+-]?)(${reMil}|\\d+)(?:\\${dec}(\\d+))?(%?)$`);
    const numero = (t) => {
      const m = reNum.exec(t.trim().replace(/\u2212/g, "-"));
      if (!m) return null;
      const entero = m[2].split(mil).join(""), nd = (m[3] || "").length;
      let v = +(m[1] + entero + (nd ? "." + m[3] : ""));
      let f = (m[2].includes(mil) || +entero >= 1000 ? "#,##0" : "0") + (nd ? "." + "0".repeat(nd) : "");
      if (m[4]) { v /= 100; f += "%"; }
      if (m[1] === "+") f = `+${f};-${f};${f}`;
      return { v: +v.toPrecision(12), f };
    };
    const ocupada = new Set();
    kids(tbl, NS.a, "tr").forEach((tr, r) => {
      hoja.alto(r0 + r, Math.max(12, +tr.getAttribute("h") / EMU_PT));
      kids(tr, NS.a, "tc").forEach((tc, c) => {
        const R = r0 + r, C = c0 + c;
        const paras = kids(kid(tc, NS.a, "txBody"), NS.a, "p");
        const texto = paras.map((p) => Array.from(p.getElementsByTagNameNS(NS.a, "t")).map((t) => t.textContent).join("")).join("\n");
        const p0 = paras[0];
        const rpr = p0 && (p0.getElementsByTagNameNS(NS.a, "rPr")[0] || kid(p0, NS.a, "endParaRPr"));
        const ppr = p0 && kid(p0, NS.a, "pPr");
        const tcPr = kid(tc, NS.a, "tcPr");
        const font = { name: "Arial", sz: 10 };
        if (rpr) {
          if (rpr.getAttribute("sz")) font.sz = +rpr.getAttribute("sz") / 100;
          if (rpr.getAttribute("b") === "1") font.b = true;
          if (rpr.getAttribute("i") === "1") font.i = true;
          const fc = color(rpr); if (fc) font.color = fc;
          const lat = kid(rpr, NS.a, "latin"); if (lat && !/^\+/.test(lat.getAttribute("typeface"))) font.name = lat.getAttribute("typeface");
        }
        const algn = ppr && ppr.getAttribute("algn");
        const anchor = tcPr && tcPr.getAttribute("anchor");
        const border = {};
        if (tcPr) for (const [t, n] of [["l", "lnL"], ["r", "lnR"], ["t", "lnT"], ["b", "lnB"]]) { const b = linea(kid(tcPr, NS.a, n)); if (b) border[t] = b; }
        const fill = tcPr && kid(tcPr, NS.a, "solidFill") ? color(tcPr) : null;
        const num = texto && !texto.includes("\n") ? numero(texto) : null;
        const s = est.xf({
          font, fill, border: Object.keys(border).length ? border : null, fmt: num ? num.f : null,
          h: { ctr: "center", r: "right", l: "left", just: "justify" }[algn] || null,
          v: { ctr: "center", b: "bottom", t: "top" }[anchor] || "center", wrap: texto.includes("\n") || texto.length > 18,
        });
        const merged = tc.getAttribute("hMerge") === "1" || tc.getAttribute("vMerge") === "1";
        hoja.set(R, C, merged ? null : num ? num.v : texto, s);
        const gs = +(tc.getAttribute("gridSpan") || 1), rs = +(tc.getAttribute("rowSpan") || 1);
        if ((gs > 1 || rs > 1) && !ocupada.has(`${R},${C}`)) {
          hoja.merge(R, C, R + rs - 1, C + gs - 1);
          for (let i = 0; i < rs; i++) for (let j = 0; j < gs; j++) ocupada.add(`${R + i},${C + j}`);
        }
      });
    });
    return kids(tbl, NS.a, "tr").length;
  }

  /**
   * Presentación entera en Arial: las fuentes del tema (Aptos) pasan a Arial, y cualquier
   * fuente latina explícita (Scotia en las tablas, Verdana en el patrón…) también; las
   * referencias al tema (+mn-lt, +mj-lt) quedan, porque ahora apuntan a Arial.
   */
  async function todoArial(zip) {
    const partes = Object.keys(zip.files).filter((f) => /^ppt\/(slides|charts|slideLayouts|slideMasters|notesMasters|theme)\/[^/]+\.xml$/.test(f));
    for (const f of partes) {
      const xml = await zip.file(f).async("string");
      const nuevo = xml.replace(/<a:latin\b([^>]*?)(\/?)>/g, (m, attrs, cierre) => {
        const t = /typeface="([^"]*)"/.exec(attrs);
        return t && t[1].startsWith("+") ? m : `<a:latin typeface="Arial"${cierre}>`;
      });
      if (nuevo !== xml) zip.file(f, nuevo);
    }
  }

  async function temaDe(base64) {
    const z = await JSZip.loadAsync(base64, { base64: true });
    const rels = await z.file("ppt/slideMasters/_rels/slideMaster1.xml.rels").async("string");
    const m = /Target="\.\.\/theme\/(theme\d+\.xml)"/.exec(rels);
    return z.file(`ppt/theme/${m ? m[1] : "theme1.xml"}`).async("string");
  }

  /**
   * grupos: [{titulo, fuente, fondo?, items: [{tipo: "grafico"|"tabla"|"leyenda", ...}]}],
   * cada grupo es una hoja. tema: theme.xml del PowerPoint de origen.
   */
  async function libroExcel(grupos, tema, nombres) {
    const est = Estilos(), usados = new Set();
    const sTitulo = est.xf({ font: { b: true, sz: 12 } });
    const sFuente = est.xf({ font: { i: true, sz: 9, color: "595959" } });
    const hojas = grupos.map((g, gi) => {
      const hoja = Hoja(nombreHoja(nombres[gi], usados));
      hoja.set(0, 0, g.titulo, sTitulo); hoja.alto(0, FILAS_TITULO[0]);
      if (g.fuente) hoja.set(1, 0, lineasNota(g.fuente).map((l) => runsNota(l).map((r) => r.t).join("")).filter(Boolean).join(" "), sFuente);
      const r0 = FILAS_TITULO.length;
      const tabla = g.items.length === 1 && g.items[0].tipo === "tabla" ? g.items[0] : null;
      if (tabla) {
        const nf = escribirTabla(hoja, est, tabla.xml, r0, 0);
        const nc = kids(kid(parse(tabla.xml).documentElement.getElementsByTagNameNS(NS.a, "tbl")[0], NS.a, "tblGrid"), NS.a, "gridCol").length;
        hoja.area = `$A$${r0 + 1}:$${colLetter(nc - 1)}$${r0 + nf}`;
        return hoja;
      }
      // dibujo: cada objeto en su posición relativa en la lámina o página
      const cajas = g.items.map((it) => (it.tipo === "leyenda" ? it.pic.box : it.box)).filter(Boolean);
      const x0 = Math.min(...cajas.map((b) => b[0])), y0 = Math.min(...cajas.map((b) => b[1]));
      const alto = Math.max(...cajas.map((b) => b[1] + b[3])) - y0;
      const top = FILAS_TITULO.reduce((a, b) => a + b, 0) * EMU_PT;
      const pos = (b) => [Math.round(b[0] - x0 + MARGEN_X), Math.round(b[1] - y0 + top), Math.round(b[2]), Math.round(b[3])];
      // tablas junto a gráficos: sus celdas, con el formato de la tabla, en el lugar que
      // ocupan en la lámina (la fila y la columna más cercanas a su posición)
      let finTablas = r0, cLibre = 0;
      g.items.filter((it) => it.tipo === "tabla").forEach((it) => {
        const off = path(parse(it.xml).documentElement, "p:xfrm/a:off");
        const xt = +off.getAttribute("x") - x0 + MARGEN_X, yt = +off.getAttribute("y") - y0;
        let c = 0;
        for (let acc = 0; acc + hoja.anchoEmu(c) / 2 < xt; acc += hoja.anchoEmu(c), c++);
        const rt = r0 + Math.max(0, Math.round(yt / (FILA_PT * EMU_PT)));
        const nf = escribirTabla(hoja, est, it.xml, rt, c);
        const nc = kids(kid(parse(it.xml).documentElement.getElementsByTagNameNS(NS.a, "tbl")[0], NS.a, "tblGrid"), NS.a, "gridCol").length;
        finTablas = Math.max(finTablas, rt + nf);
        cLibre = Math.max(cLibre, c + nc + 1);
      });
      // datos: debajo del dibujo (filas de alto real hasta cubrirlo), un bloque por gráfico,
      // uno al lado del otro, en columnas que no usa ninguna tabla (no cambian su ancho)
      let rDatos = r0;
      for (let acc = 0; acc < alto; acc += hoja.altoDe(rDatos) * EMU_PT, rDatos++);
      rDatos = Math.max(rDatos, finTablas) + 2;
      let cDatos = cLibre, id = 2;
      g.items.forEach((it) => {
        if (it.tipo === "leyenda") {
          const [x, y, cx, cy] = pos(it.pic.box);
          const pic = Object.assign({}, it.pic, { box: [x, y, cx, cy] });
          hoja.anclas.push(`<xdr:absoluteAnchor><xdr:pos x="${x}" y="${y}"/><xdr:ext cx="${cx}" cy="${cy}"/>` +
            leyendaXml(pic, it.ley, id, (STYLE && STYLE.font) || "Arial", "xdr") + "<xdr:clientData/></xdr:absoluteAnchor>");
          id += 1 + 2 * it.ley.length;
          return;
        }
        if (it.tipo === "tabla") return;  // ya escrita en el dibujo
        const ancho = escribirDatos(hoja, est, it.spec, it.catFormat, rDatos + 1, cDatos);
        const xml = graficoParaHoja(it.xml, hoja, rDatos + 1, cDatos, g.fondo);
        cDatos += ancho + 1;
        const [x, y, cx, cy] = pos(it.box);
        const rid = `rId${hoja.graficos.length + 1}`;
        hoja.graficos.push(xml);
        hoja.anclas.push(`<xdr:absoluteAnchor><xdr:pos x="${x}" y="${y}"/><xdr:ext cx="${cx}" cy="${cy}"/>` +
          `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${id++}" name="${esc(String(it.spec.nombre || it.spec.title || "Gráfico").slice(0, 60))}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>` +
          '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">' +
          `<c:chart xmlns:c="${NS.c}" r:id="${rid}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:absoluteAnchor>`);
      });
      // área de impresión: sólo el dibujo (al imprimir sale como la lámina o la figura)
      const anchoDib = Math.max(...cajas.map((b) => b[0] + b[2])) - x0 + 2 * MARGEN_X;
      let c = 0;
      for (let acc = hoja.anchoEmu(0); acc < anchoDib; acc += hoja.anchoEmu(++c));
      hoja.area = `$A$${r0 + 1}:$${colLetter(c)}$${rDatos - 1}`;
      return hoja;
    });

    const zip = new JSZip();
    const put = (name, data) => zip.file(name, data, { createFolders: false });
    const over = [];
    let nChart = 0, nDraw = 0;
    hojas.forEach((h, i) => {
      let rid = null;
      if (h.anclas.length) {
        nDraw += 1;
        rid = "rId1";
        put(`xl/worksheets/_rels/sheet${i + 1}.xml.rels`, relsDoc([[rid, REL_X.drawing, `../drawings/drawing${nDraw}.xml`]]));
        const relsDraw = h.graficos.map((xml, k) => {
          nChart += 1;
          put(`xl/charts/chart${nChart}.xml`, xml);
          over.push([`/xl/charts/chart${nChart}.xml`, CT.chart]);
          return [`rId${k + 1}`, REL.chart, `../charts/chart${nChart}.xml`];
        });
        put(`xl/drawings/drawing${nDraw}.xml`, XML_DECL + `<xdr:wsDr xmlns:xdr="${NS_X.xdr}" xmlns:a="${NS.a}" xmlns:r="${NS.r}">${h.anclas.join("")}</xdr:wsDr>`);
        if (relsDraw.length) put(`xl/drawings/_rels/drawing${nDraw}.xml.rels`, relsDoc(relsDraw));
        over.push([`/xl/drawings/drawing${nDraw}.xml`, CT_X.drawing]);
      }
      put(`xl/worksheets/sheet${i + 1}.xml`, h.xml(rid));
      over.push([`/xl/worksheets/sheet${i + 1}.xml`, CT_X.sheet]);
    });
    put("xl/workbook.xml", XML_DECL + `<workbook xmlns="${NS_X.main}" xmlns:r="${NS.r}"><bookViews><workbookView/></bookViews><sheets>` +
      hojas.map((h, i) => `<sheet name="${esc(h.nombre)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join("") + "</sheets>" +
      (hojas.some((h) => h.area) ? `<definedNames>${hojas.map((h, i) => (h.area ? `<definedName name="_xlnm.Print_Area" localSheetId="${i}">'${esc(h.nombre.replace(/'/g, "''"))}'!${h.area}</definedName>` : "")).join("")}</definedNames>` : "") +
      "</workbook>");
    put("xl/_rels/workbook.xml.rels", relsDoc(hojas.map((h, i) => [`rId${i + 1}`, REL_X.sheet, `worksheets/sheet${i + 1}.xml`])
      .concat([[`rId${hojas.length + 1}`, REL_X.styles, "styles.xml"], [`rId${hojas.length + 2}`, REL_X.theme, "theme/theme1.xml"]])));
    put("xl/styles.xml", est.xml());
    put("xl/theme/theme1.xml", tema);
    put("_rels/.rels", relsDoc([["rId1", REL_X.doc, "xl/workbook.xml"]]));
    put("[Content_Types].xml", XML_DECL + `<Types xmlns="${NS.ct}">` +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
      `<Override PartName="/xl/workbook.xml" ContentType="${CT_X.book}"/><Override PartName="/xl/styles.xml" ContentType="${CT_X.styles}"/>` +
      `<Override PartName="/xl/theme/theme1.xml" ContentType="${CT_X.theme}"/>` +
      over.map(([p, t]) => `<Override PartName="${p}" ContentType="${t}"/>`).join("") + "</Types>");
    return zip.generateAsync({ type: "blob", compression: "DEFLATE", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
  }

  /** Excel de la presentación: arma el PowerPoint y toma de él cada lámina (una hoja cada una). */
  async function buildExcel(deck, templates) {
    SINK = [];
    let grupos;
    try { await build(deck, templates); grupos = SINK; } finally { SINK = null; }
    const nombres = grupos.map((g, i) => `${i + 1} ${g.titulo}`);
    return libroExcel(grupos, await temaDe(templates.base_pptx), nombres);
  }

  /** Excel del informe: una hoja por figura o tabla ("Fig. 1 …", "Tabla 1 …"). */
  async function buildExcelInforme(inf, templates) {
    SINK = [];
    let grupos;
    try { await buildInforme(inf, templates); grupos = SINK; } finally { SINK = null; }
    grupos = grupos.filter((g) => g.items.length);
    if (!grupos.length) throw new BuildError("El informe no tiene gráficos ni tablas.");
    const nombres = grupos.map((g) => g.titulo.replace(/:/g, ""));
    return libroExcel(grupos, await temaDe(templates.informe.base_pptx), nombres);
  }

  // boxes() y la geometría también los usa la vista previa de las láminas
  /** Leyenda compartida de las proyecciones de tipo de cambio: si los gráficos de la lámina usan otra
   *  mediana que Bloomberg (p.ej. la EEE del BCCh para el peso), el rótulo la nombra; si se mezclan, "Analistas". */
  function leyendaFx(ley, items) {
    const ets = [...new Set((items || []).map((s) => s && s.etiqueta_mediana).filter(Boolean))];
    if (!ets.length || (ets.length === 1 && ets[0] === "Bloomberg")) return ley;
    const et = ets.length === 1 ? ets[0] : "Analistas";
    return ley.map((it) => ({ ...it, texto: it.texto.replace(/^Bloomberg\b/, et) }));
  }

  global.ValtinPptx = { leyendaFx, build, buildInforme, buildExcel, buildExcelInforme, runsDe, mergeSources, BuildError, sinAsomarMarca, rotulosApretados, rotuloBarras, empujesBarras, tamTituloUnaLinea, barraDetras, rangoEje, textoSobre, rotuloLinea, pasoRedondo, nCategorias, ejeTemporal, pasoMeses, boxes: (n, top, style, bottom) => { STYLE = style; return boxes(n, top, bottom); }, fuenteLayout, runsNota,
    // la misma tabla que va al PowerPoint (XML del graphicFrame), para dibujarla tal cual en la vista previa
    tablaXml: (spec, templates, top, caja, opts) => { STYLE = templates.style; return tableFrame(spec, templates, 1, top, caja, opts); } };
})(window);
