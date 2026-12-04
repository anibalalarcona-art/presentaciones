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
      const copy = last.cloneNode(true);
      last.parentNode.insertBefore(copy, last.nextSibling);
      sers.push(copy);
    }
    while (sers.length > spec.series.length) sers.pop().remove();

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

  function chartPartXml(spec, templates) {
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
    return serialize(doc);
  }

  /* ------------------------------------------------------------ láminas */
  /** Igual que style.boxes(): cajas del mismo tamaño repartidas parejo en el
   *  área de contenido; 1 gráfico la ocupa entera. */
  function boxes(n, top) {
    const f = STYLE.layout.frame, gap = STYLE.layout.gap;
    const left = f.left, w = f.right - f.left, h = f.bottom - top;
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
    const seen = new Set(), out = [];
    for (const t of texts) {
      // corta después de cada punto (sin lookbehind: Safari < 16.4 no lo soporta)
      for (const sent of String(t || "").trim().replace(/\.\s+/g, ".\n").split("\n")) {
        const k = sent.trim().toLowerCase();
        if (k && !seen.has(k)) { seen.add(k); out.push(sent.trim()); }
      }
    }
    return out.filter((s) => !/^fuente/i.test(s)).concat(out.filter((s) => /^fuente/i.test(s))).join(" ");
  }

  function placeholder(id, ph, text, role) {
    const title = role === "slide_title";
    // sin fuente explícita: hereda la del layout Valtin (Verdana); el título,
    // como en las láminas originales, en negrita y azul de acento
    const font = STYLE.font ? `<a:latin typeface="${esc(STYLE.font)}"/><a:cs typeface="${esc(STYLE.font)}"/>` : "";
    const fill = title ? '<a:solidFill><a:schemeClr val="accent1"/></a:solidFill>' : "";
    const rpr = `<a:rPr lang="es-CL" sz="${STYLE.sizes[role]}"${title ? ' b="1"' : ""}>${fill}${font}</a:rPr>`;
    const para = text ? `<a:p><a:r>${rpr}<a:t>${esc(text)}</a:t></a:r></a:p>` : "<a:p/>";
    return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${title ? "Título" : "Marcador de texto"} ${id}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>` +
      `<p:nvPr>${ph}</p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>${para}</p:txBody></p:sp>`;
  }

  /** Leyenda nativa: una muestra de línea y su texto por serie, repartidas a lo
   *  ancho de la caja (como la imagen del deck original), agrupadas. */
  function leyendaXml(pic, items, id0, font) {
    const [x, y, cx, cy] = pic.box.map(Math.round);
    const paso = cx / items.length, largo = Math.round(cx * 0.063), sep = Math.round(cx * 0.009);
    const yc = y + Math.round(cy / 2);
    let id = id0 + 1;
    const partes = items.map((it, i) => {
      const x0 = Math.round(x + i * paso);
      const linea = `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${id++}" name="${esc(it.texto)} (línea)"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr>` +
        `<p:spPr><a:xfrm><a:off x="${x0}" y="${yc}"/><a:ext cx="${largo}" cy="0"/></a:xfrm><a:prstGeom prst="line"><a:avLst/></a:prstGeom>` +
        `<a:ln w="${it.ancho || 28575}" cap="rnd"><a:solidFill><a:srgbClr val="${it.color}"/></a:solidFill><a:prstDash val="${it.dash || "solid"}"/><a:round/></a:ln></p:spPr></p:cxnSp>`;
      const tx = x0 + largo + sep;
      const texto = `<p:sp><p:nvSpPr><p:cNvPr id="${id++}" name="${esc(it.texto)}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
        `<p:spPr><a:xfrm><a:off x="${tx}" y="${y}"/><a:ext cx="${Math.round(x + (i + 1) * paso) - tx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>` +
        `<p:txBody><a:bodyPr wrap="none" lIns="0" tIns="0" rIns="0" bIns="0" anchor="ctr"><a:noAutofit/></a:bodyPr><a:lstStyle/><a:p><a:r>` +
        `<a:rPr lang="es-CL" sz="${it.sz || 1000}" dirty="0"><a:solidFill><a:srgbClr val="${it.texto_color || "404040"}"/></a:solidFill><a:latin typeface="${esc(font)}"/><a:cs typeface="${esc(font)}"/></a:rPr>` +
        `<a:t>${esc(it.texto)}</a:t></a:r></a:p></p:txBody></p:sp>`;
      return linea + texto;
    });
    return `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id0}" name="${esc(pic.name || "Leyenda")}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
      `<p:grpSpPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/><a:chOff x="${x}" y="${y}"/><a:chExt cx="${cx}" cy="${cy}"/></a:xfrm></p:grpSpPr>` +
      partes.join("") + "</p:grpSp>";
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
  function tableFrame(spec, templates, id, top, caja) {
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

    let height;
    // caja fija (x, y, ancho, alto) de una lámina agrupada, o el área de contenido del layout
    const f = caja ? { left: caja[0], right: caja[0] + caja[2], top: caja[1], bottom: caja[1] + caja[3] } : STYLE.layout.frame;
    const frameW = f.right - f.left;
    if (caja) top = caja[1];
    if (spec.mode === "fill") {
      const trs = kids(tbl, NS.a, "tr");
      if (spec.cells.length > trs.length) throw new BuildError(`La plantilla ${spec.template} tiene ${trs.length} filas y la tabla trae ${spec.cells.length}.`);
      spec.cells.forEach((row, r) => {
        kids(trs[r], NS.a, "tc").forEach((tc, c) => {
          if (tc.getAttribute("hMerge") || row[c] === null || row[c] === undefined) return;
          const color = spec.cell_colors && spec.cell_colors[r] ? spec.cell_colors[r][c] : null;
          const bold = spec.cell_bold && spec.cell_bold[r] ? spec.cell_bold[r][c] : null;
          fillCell(tc, row[c], color || bold !== null ? { color, bold } : null);
        });
      });
      trs.slice(spec.cells.length).forEach((tr) => tr.remove());
      const filas = kids(tbl, NS.a, "tr");
      height = filas.reduce((a, tr) => a + +tr.getAttribute("h"), 0);
      const disponible = f.bottom - top;
      if (height > disponible) {
        const k = disponible / height;
        filas.forEach((tr) => tr.setAttribute("h", Math.max(STYLE.layout.table_min_row, Math.floor(+tr.getAttribute("h") * k))));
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
      const rowH = Math.max(STYLE.layout.table_min_row, Math.min(+proto.getAttribute("h"), fit));
      kids(tbl, NS.a, "tr").slice(1).forEach((tr) => tr.setAttribute("h", rowH));
      height = headerH + rowH * spec.rows.length;
    }

    // ancho: se ajusta al área de contenido y se centra
    let width = gridCols.reduce((a, g) => a + +g.getAttribute("w"), 0);
    if (width > frameW || caja) {  // en una caja fija la tabla toma justo su ancho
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
      if (tables.length && items.length > 1) throw new BuildError(`Lámina ${si + 1}: una tabla va sola en su lámina.`);
      if (items.length > 6) throw new BuildError(`La lámina ${si + 1} tiene más de 6 gráficos.`);

      const slideNo = si + 1;
      const subtitle = (sdef.subtitle || "").trim();
      const key = (sdef.key_message || "").trim();
      const source = (sdef.source || "").trim() || mergeSources(items.map((s) => s.source));
      let shapeId = 2;
      const shapes = [placeholder(shapeId++, '<p:ph type="title"/>', sdef.title || items[0].slide_title || "", "slide_title")];
      if (key) shapes.push(placeholder(shapeId++, '<p:ph type="body" idx="12" sz="half"/>', key, "key_message"));
      if (subtitle) shapes.push(placeholder(shapeId++, '<p:ph type="body" idx="14" sz="half"/>', subtitle, "slide_subtitle"));
      shapes.push(placeholder(shapeId++, '<p:ph type="body" idx="15" sz="half"/>', source, "source"));

      const rels = [["rId1", REL.layout, layout]];
      const top = STYLE.layout.frame.top + (subtitle ? STYLE.layout.subtitle_shift : 0);
      const fijas = Array.isArray(sdef.boxes) && sdef.boxes.length === items.length ? sdef.boxes : null;
      if (tables.length) {
        shapes.push(tableFrame(tables[0], templates, shapeId++, top, fijas ? fijas[0] : null));
      } else {
        (fijas || boxes(items.length, top)).forEach((box, k) => {
          const spec = items[k];
          chartNo += 1;
          const rid = `rId${k + 2}`;
          rels.push([rid, REL.chart, `../charts/chart${chartNo}.xml`]);
          put(`ppt/charts/chart${chartNo}.xml`, chartPartXml(spec, templates));
          put(`ppt/charts/_rels/chart${chartNo}.xml.rels`, relsDoc([["rId1", REL.pkg, `../embeddings/Microsoft_Excel_Sheet${chartNo}.xlsx`]]));
          put(`ppt/embeddings/Microsoft_Excel_Sheet${chartNo}.xlsx`, workbook(spec, catFormatOf(parse(templates.charts[spec.template]))));
          addOverride(`/ppt/charts/chart${chartNo}.xml`, CT.chart);
          shapes.push(chartFrame(shapeId++, spec.nombre || spec.id || "Gráfico", rid, box));
        });
      }

      // elementos fijos: la leyenda compartida de las proyecciones de tipo de cambio
      // se dibuja nativa (líneas + texto); otras imágenes se insertan tal cual
      (fijas ? sdef.pictures || [] : []).forEach((pic, k) => {
        const ley = (templates.leyendas || {})[pic.media];
        if (ley) {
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

  function cuadroTexto(id, ph, caja, parrafos) {
    const xfrm = caja ? `<p:spPr><a:xfrm><a:off x="${caja[0]}" y="${caja[1]}"/><a:ext cx="${caja[2]}" cy="${caja[3]}"/></a:xfrm></p:spPr>` : "<p:spPr/>";
    return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Texto ${id}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr>${ph}</p:nvPr></p:nvSpPr>` +
      `${xfrm}<p:txBody><a:bodyPr/><a:lstStyle/>${parrafos.join("") || "<a:p/>"}</p:txBody></p:sp>`;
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
   * Reporte de Inflación (formato vertical del informe de octubre 2026).
   * inf: {titulo, paginas: [{tipo: "A"|"B"|"C", resumen: [markup], texto: [markup],
   *       caja_texto, objetos: [{spec, caja, tarjeta, rotulo}]}]}
   * La paginación (qué texto y qué objetos van en cada página) la decide la
   * página web (app.js), igual que su vista previa.
   */
  async function buildInforme(inf, templates) {
    if (!inf.paginas || !inf.paginas.length) throw new BuildError("El informe está vacío.");
    STYLE = templates.style;
    const I = STYLE.informe, T = templates.informe;
    const zip = await JSZip.loadAsync(T.base_pptx, { base64: true });
    const put = (name, data) => zip.file(name, data, { createFolders: false });
    const pres = parse(await zip.file("ppt/presentation.xml").async("string"));
    const presRels = parse(await zip.file("ppt/_rels/presentation.xml.rels").async("string"));
    const types = parse(await zip.file("[Content_Types].xml").async("string"));
    const layoutDe = {};
    for (const name of Object.keys(zip.files)) {
      if (!/^ppt\/slideLayouts\/slideLayout\d+\.xml$/.test(name)) continue;
      const m = /<p:cSld name="([^"]*)"/.exec(await zip.file(name).async("string"));
      if (m) layoutDe[m[1].trim()] = name.replace("ppt/", "../");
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
      const layout = layoutDe[I.layouts[pg.tipo]];
      if (!layout) throw new BuildError(`La plantilla del informe no tiene el layout "${I.layouts[pg.tipo]}".`);
      let id = 2;
      const shapes = [];
      if (pg.tipo === "A") {
        shapes.push(cuadroTexto(id++, '<p:ph type="body" sz="quarter" idx="13"/>', null,
          [`<a:p><a:pPr marL="0" indent="0"><a:buNone/></a:pPr>${tituloRuns(I.titulo.sz_A)}</a:p>`]));
        if ((pg.resumen || []).length) {
          const ppr = '<a:pPr algn="just"><a:buClr><a:schemeClr val="accent1"><a:lumMod val="50000"/></a:schemeClr></a:buClr></a:pPr>';
          shapes.push(cuadroTexto(id++, '<p:ph type="body" idx="19"/>', I.A.resumen, pg.resumen.map((m) => parrafoXml(m, ppr))));
        }
      } else {
        shapes.push(`<p:sp><p:nvSpPr><p:cNvPr id="${id++}" name="Título"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>` +
          `<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p>${tituloRuns(null)}</a:p></p:txBody></p:sp>`);
      }
      if ((pg.texto || []).length) {
        const ph = { A: '<p:ph type="body" sz="quarter" idx="17"/>', B: '<p:ph type="body" idx="15"/>', C: '<p:ph type="body" idx="13"/>' }[pg.tipo];
        const ppr = '<a:pPr marL="0" indent="0" algn="just"><a:buNone/></a:pPr>';
        shapes.push(cuadroTexto(id++, ph, pg.caja_texto, pg.texto.map((m) => parrafoXml(m, ppr, sz))));
      }
      const rels = [["rId1", REL.layout, layout]];
      (pg.objetos || []).forEach((o, k) => {
        const spec = o.spec;
        if (spec.kind === "table") {
          const propia = spec.template_informe && T.tables[spec.template_informe];
          const s2 = Object.assign({}, spec, { template: propia ? spec.template_informe : spec.template });
          if (propia && Array.isArray(s2.cells)) {
            s2.cells = s2.cells.map((r) => r.slice());
            s2.cells[0][0] = o.rotulo;
          }
          shapes.push(tableFrame(s2, propia ? T : templates, id++, o.caja[1], o.caja));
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
        if (propia) setChartTitle(doc, o.rotulo, "");
        else {
          setChartTitle(doc, o.rotulo, spec.subtitle || "");
          areaTransparente(doc);  // plantilla de la presentación (blanca): en el informe, sobre la página
        }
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
        put(`ppt/charts/chart${chartNo}.xml`, serialize(doc));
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

  // boxes() y la geometría también los usa la vista previa de las láminas
  global.ValtinPptx = { build, buildInforme, runsDe, mergeSources, BuildError, boxes: (n, top, style) => { STYLE = style; return boxes(n, top); } };
})(window);
