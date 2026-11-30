"""
Arma una presentación Valtin a partir de una selección de gráficos.

Cada gráfico se crea como gráfico NATIVO de PowerPoint con su Excel EMBEBIDO
(clic derecho > "Editar datos" abre la planilla, sin depender de ningún
archivo externo), y con el formato exacto del gráfico Valtin de referencia:

  1. python-pptx crea el gráfico y su planilla embebida (estructura válida)
  2. se reemplaza el XML del gráfico por la plantilla congelada (colores,
     fuentes, rótulos, ejes del deck original), conservando el vínculo a la
     planilla embebida
  3. chart.replace_data() escribe las series nuevas en la plantilla y en la
     planilla, sin tocar el formato
  4. ajustes por gráfico: títulos, punto destacado, colores por categoría

Spec de entrada:
{
  "file_name": "CBC 3T-26.pptx",
  "slides": [
    {"title": "...", "subtitle": "", "key_message": "", "source": "",
     "items": [{"chart_id": "...", "params": {...}, "title": "...", "subtitle": "..."}]}
  ]
}
"""
import copy
import io
import re
from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import MSO_THEME_COLOR
from pptx.enum.chart import XL_CHART_TYPE
from pptx.oxml import parse_xml
from pptx.util import Emu, Pt

import charts

ROOT = Path(__file__).resolve().parent
TEMPLATES = ROOT / "templates"
LAYOUT_NAME = "1 Columna"

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
}
A, C, R, P = (f"{{{NS[k]}}}" for k in ("a", "c", "r", "p"))

CHART_TYPES = {
    "column_stacked": XL_CHART_TYPE.COLUMN_STACKED,
    "bar": XL_CHART_TYPE.COLUMN_CLUSTERED,
    "pie": XL_CHART_TYPE.PIE,
}

# Área útil de la lámina "1 Columna" (EMU): entre la flecha de la izquierda,
# el círculo azul de la derecha, el título y la nota de fuente.
CONTENT = {"left": 700_000, "top": 1_500_000, "right": 10_100_000, "bottom": 6_180_000}
TABLE_AREA = {"left": 668_519, "right": 11_792_933}
SUBTITLE_SHIFT = 450_000
GAP = 250_000

# Orden de hijos de <c:chartSpace> según el esquema (externalData va antes de estos)
AFTER_EXTERNAL_DATA = ("printSettings", "userShapes", "extLst")


class BuildError(RuntimeError):
    pass


# ------------------------------------------------------------------ utilidades
def _layout(prs):
    for master in prs.slide_masters:
        for lay in master.slide_layouts:
            if lay.name == LAYOUT_NAME:
                return lay
    raise BuildError(f"La plantilla base no tiene el layout '{LAYOUT_NAME}'.")


def _set_text(shape, text):
    tf = shape.text_frame
    tf.text = text


def _set_title(shape, text):
    """Como en las láminas Valtin: 20 pt, color de acento 1 del tema (azul)."""
    _set_text(shape, text)
    for p in shape.text_frame.paragraphs:
        for r in p.runs:
            r.font.size = Pt(20)
            r.font.color.theme_color = MSO_THEME_COLOR.ACCENT_1


def merge_sources(texts):
    """Une las notas de fuente de varios gráficos sin repetir frases."""
    seen, out = set(), []
    for t in texts:
        for sentence in re.split(r"(?<=\.)\s+", (t or "").strip()):
            key = sentence.strip().lower()
            if key and key not in seen:
                seen.add(key)
                out.append(sentence.strip())
    notes = [s for s in out if not s.lower().startswith("fuente")]
    fuentes = [s for s in out if s.lower().startswith("fuente")]
    return " ".join(notes + fuentes)


def _boxes(n, top):
    left, right, bottom = CONTENT["left"], CONTENT["right"], CONTENT["bottom"]
    w, h = right - left, bottom - top
    if n == 1:
        return [(left, top, w, h)]
    if n == 2:
        cw = (w - GAP) // 2
        return [(left, top, cw, h), (left + cw + GAP, top, cw, h)]
    if n == 3:
        cw = (w - 2 * GAP) // 3
        return [(left + i * (cw + GAP), top, cw, h) for i in range(3)]
    if n == 4:
        cw, ch = (w - GAP) // 2, (h - GAP) // 2
        return [(left + (i % 2) * (cw + GAP), top + (i // 2) * (ch + GAP), cw, ch) for i in range(4)]
    raise BuildError("Una lámina admite entre 1 y 4 gráficos.")


# ------------------------------------------------------------------ gráficos
def _chart_data(spec):
    cd = CategoryChartData(number_format=spec.get("number_format", "General"))
    cats = spec["categories"]
    if cats and isinstance(cats[0], dict):  # eje de dos niveles: grupo > ítems
        for grp in cats:
            parent = cd.add_category(grp["group"])
            for item in grp["items"]:
                parent.add_sub_category(item)
    else:
        cd.categories = cats
    for s in spec["series"]:
        cd.add_series(s["name"], s["values"])
    return cd


def _load_template(name, xlsx_rid):
    # parse_xml de python-pptx (no lxml a secas): devuelve los elementos con
    # sus clases propias (CT_ChartSpace...), que es lo que Chart espera
    root = parse_xml((TEMPLATES / "charts" / f"{name}.xml").read_bytes())
    ext = etree.Element(f"{C}externalData", nsmap={"r": NS["r"]})
    ext.set(f"{R}id", xlsx_rid)
    etree.SubElement(ext, f"{C}autoUpdate").set("val", "0")
    anchor = next((ch for ch in root if etree.QName(ch).localname in AFTER_EXTERNAL_DATA), None)
    if anchor is not None:
        anchor.addprevious(ext)
    else:
        root.append(ext)
    return root


def _set_chart_title(cs, title, subtitle):
    rich = cs.find("c:chart/c:title/c:tx/c:rich", NS)
    if rich is None:
        return
    paras = rich.findall("a:p", NS)

    def set_runs(p, texts):
        runs = p.findall("a:r", NS)
        proto = copy.deepcopy(runs[0]) if runs else None
        for r in runs:
            p.remove(r)
        for el in p.findall("a:br", NS):
            p.remove(el)
        end = p.find("a:endParaRPr", NS)
        for t in texts:
            r = copy.deepcopy(proto) if proto is not None else etree.SubElement(p, f"{A}r")
            if proto is None:
                etree.SubElement(r, f"{A}t")
            r.find("a:t", NS).text = t
            if end is not None:
                end.addprevious(r)
            else:
                p.append(r)

    if len(paras) >= 2:
        set_runs(paras[0], [title])
        if subtitle:
            set_runs(paras[-1], [subtitle])
        else:
            rich.remove(paras[-1])
        for extra in paras[1:-1]:
            rich.remove(extra)
    else:
        set_runs(paras[0], [title + (" " if subtitle else ""), subtitle] if subtitle else [title])


def _fill(color):
    sp = etree.Element(f"{C}spPr")
    sf = etree.SubElement(sp, f"{A}solidFill")
    etree.SubElement(sf, f"{A}srgbClr").set("val", color)
    ln = etree.SubElement(sp, f"{A}ln")
    etree.SubElement(ln, f"{A}noFill")
    return sp


def _set_point_colors(ser, colors, pie=False):
    """Reemplaza los <c:dPt> de una serie: un color por punto (None = sin dPt)."""
    template_dpt = ser.find("c:dPt", NS)
    for d in ser.findall("c:dPt", NS):
        ser.remove(d)
    # dPt va después de idx/order/tx/spPr/invertIfNegative/pictureOptions, antes de dLbls/trendline/cat/val
    anchor = None
    for tag in ("dLbls", "trendline", "errBars", "cat", "val", "smooth", "shape", "extLst"):
        anchor = ser.find(f"c:{tag}", NS)
        if anchor is not None:
            break
    for idx, color in enumerate(colors):
        if color is None:
            continue
        if template_dpt is not None:
            d = copy.deepcopy(template_dpt)
            d.find("c:idx", NS).set("val", str(idx))
            sf = d.find("c:spPr/a:solidFill", NS)
            for ch in list(sf):
                sf.remove(ch)
            etree.SubElement(sf, f"{A}srgbClr").set("val", color)
        else:
            d = etree.Element(f"{C}dPt")
            etree.SubElement(d, f"{C}idx").set("val", str(idx))
            if not pie:
                etree.SubElement(d, f"{C}invertIfNegative").set("val", "0")
            etree.SubElement(d, f"{C}bubble3D").set("val", "0")
            d.append(_fill(color))
        if anchor is not None:
            anchor.addprevious(d)
        else:
            ser.append(d)


def add_chart(slide, spec, box):
    x, y, cx, cy = box
    cd = _chart_data(spec)
    gf = slide.shapes.add_chart(CHART_TYPES[spec["chart_type"]], Emu(x), Emu(y), Emu(cx), Emu(cy), cd)
    part = gf.chart_part
    rid = part._element.find("c:externalData", NS).get(f"{R}id")
    part._element = _load_template(spec["template"], rid)
    for cached in ("chart", "chart_workbook"):
        part.__dict__.pop(cached, None)
    chart = part.chart
    chart.replace_data(cd)
    cs = part._element
    _set_chart_title(cs, spec.get("title", ""), spec.get("subtitle", ""))
    sers = cs.findall(".//c:ser", NS)
    if spec.get("highlight_last") and sers:
        n = len(spec["series"][0]["values"])
        _set_point_colors(sers[0], [None] * (n - 1) + [spec["highlight_last"]])
    if spec.get("point_colors") and sers:
        _set_point_colors(sers[0], spec["point_colors"], pie=spec["chart_type"] == "pie")
    gf.name = (spec.get("nombre") or spec["id"])[:60]
    return gf


# ------------------------------------------------------------------ tablas
def add_table(slide, spec, top):
    src = etree.parse(str(TEMPLATES / "tables" / f"{spec['template']}.xml")).getroot()
    gf = copy.deepcopy(src)
    tbl = gf.find(".//a:tbl", NS)
    trs = tbl.findall("a:tr", NS)
    header, proto = trs[0], trs[1]
    for tr in trs[1:]:
        tbl.remove(tr)
    ncols = len(tbl.findall("a:tblGrid/a:gridCol", NS))
    if len(spec["columns"]) != ncols:
        raise BuildError(f"La plantilla {spec['template']} tiene {ncols} columnas y la tabla trae {len(spec['columns'])}.")

    def fill_cell(tc, text):
        body = tc.find("a:txBody", NS)
        paras = body.findall("a:p", NS)
        for extra in paras[1:]:
            body.remove(extra)
        p = paras[0]
        runs = p.findall("a:r", NS)
        for extra in runs[1:]:
            p.remove(extra)
        if runs:
            runs[0].find("a:t", NS).text = str(text)
        else:
            r = etree.SubElement(p, f"{A}r")
            etree.SubElement(r, f"{A}t").text = str(text)

    for tc, text in zip(header.findall("a:tc", NS), spec["columns"]):
        fill_cell(tc, text)
    for row in spec["rows"]:
        tr = copy.deepcopy(proto)
        for tc, text in zip(tr.findall("a:tc", NS), row):
            fill_cell(tc, text)
        tbl.append(tr)

    height = int(header.get("h")) + int(proto.get("h")) * len(spec["rows"])
    xfrm = gf.find("p:xfrm", NS)
    xfrm.find("a:off", NS).set("x", str(TABLE_AREA["left"]))
    xfrm.find("a:off", NS).set("y", str(top))
    width = sum(int(gc.get("w")) for gc in tbl.findall("a:tblGrid/a:gridCol", NS))
    xfrm.find("a:ext", NS).set("cx", str(width))
    xfrm.find("a:ext", NS).set("cy", str(height))
    cnv = gf.find("p:nvGraphicFramePr/p:cNvPr", NS)
    cnv.set("id", str(slide.shapes._next_shape_id))
    cnv.set("name", spec.get("title", "Tabla")[:60])
    for ext in cnv.findall("a:extLst", NS):
        cnv.remove(ext)
    slide.shapes._spTree.append(gf)


# ------------------------------------------------------------------ presentación
def _resolve_item(item):
    spec = charts.build(item["chart_id"], item.get("params"))
    for k in ("title", "subtitle"):
        if item.get(k) is not None and item.get(k) != "":
            spec[k] = item[k]
    return spec


def build_presentation(deck):
    prs = Presentation(str(TEMPLATES / "valtin_base.pptx"))
    layout = _layout(prs)
    if not deck.get("slides"):
        raise BuildError("La presentación no tiene láminas.")
    for sdef in deck["slides"]:
        items = [_resolve_item(it) for it in sdef.get("items", [])]
        if not items:
            raise BuildError(f"La lámina '{sdef.get('title', '')}' no tiene gráficos.")
        tables = [s for s in items if s["kind"] == "table"]
        if tables and len(items) > 1:
            raise BuildError("Una tabla va sola en su lámina.")

        slide = prs.slides.add_slide(layout)
        ph = {p.placeholder_format.idx: p for p in slide.placeholders}
        _set_title(ph[0], sdef.get("title") or items[0].get("slide_title", ""))
        _set_text(ph[15], sdef.get("source") or merge_sources([s.get("source") for s in items]))
        subtitle, key = sdef.get("subtitle", "").strip(), sdef.get("key_message", "").strip()
        if subtitle:
            _set_text(ph[14], subtitle)
        if key:
            _set_text(ph[12], key)
        for idx in [2] + ([] if subtitle else [14]) + ([] if key else [12]):
            if idx in ph:
                ph[idx]._element.getparent().remove(ph[idx]._element)

        top = CONTENT["top"] + (SUBTITLE_SHIFT if subtitle else 0)
        if tables:
            add_table(slide, tables[0], top - (0 if subtitle else 220_000))
        else:
            for spec, box in zip(items, _boxes(len(items), top)):
                add_chart(slide, spec, box)

    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()
