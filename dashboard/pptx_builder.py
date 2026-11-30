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
import style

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

# Fuente, tamaños y geometría de la lámina: ver style.py
FRAME = style.LAYOUT["frame"]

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


def _set_text(shape, text, role):
    """Texto con la fuente y el tamaño de su rol en style.SIZES."""
    tf = shape.text_frame
    tf.text = text
    for p in tf.paragraphs:
        for r in p.runs:
            r.font.size = Pt(style.SIZES[role] / 100)
            r.font.name = style.FONT
            rpr = r._r.get_or_add_rPr()
            cs = rpr.find("a:cs", NS)
            if cs is None:
                cs = etree.SubElement(rpr, f"{A}cs")
            cs.set("typeface", style.FONT)
            if role == "slide_title":  # como en las láminas Valtin: azul de acento 1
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
    try:
        return style.boxes(n, top)
    except ValueError as e:
        raise BuildError(str(e)) from None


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

    # ancho: se ajusta al área de contenido y se centra
    grid = tbl.findall("a:tblGrid/a:gridCol", NS)
    frame_w = FRAME["right"] - FRAME["left"]
    width = sum(int(gc.get("w")) for gc in grid)
    if width > frame_w:
        k = frame_w / width
        for gc in grid:
            gc.set("w", str(int(int(gc.get("w")) * k)))
        width = sum(int(gc.get("w")) for gc in grid)
    # alto: filas compactadas si no caben (PowerPoint las agranda si el texto lo pide)
    header_h = int(header.get("h"))
    fit = (FRAME["bottom"] - top - header_h) // max(len(spec["rows"]), 1)
    row_h = max(style.LAYOUT["table_min_row"], min(int(proto.get("h")), fit))
    for tr in tbl.findall("a:tr", NS)[1:]:
        tr.set("h", str(row_h))
    height = header_h + row_h * len(spec["rows"])
    xfrm = gf.find("p:xfrm", NS)
    xfrm.find("a:off", NS).set("x", str(FRAME["left"] + (frame_w - width) // 2))
    xfrm.find("a:off", NS).set("y", str(top))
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
        _set_text(ph[0], sdef.get("title") or items[0].get("slide_title", ""), "slide_title")
        _set_text(ph[15], sdef.get("source") or merge_sources([s.get("source") for s in items]), "source")
        subtitle, key = sdef.get("subtitle", "").strip(), sdef.get("key_message", "").strip()
        if subtitle:
            _set_text(ph[14], subtitle, "slide_subtitle")
        if key:
            _set_text(ph[12], key, "key_message")
        for idx in [2] + ([] if subtitle else [14]) + ([] if key else [12]):
            if idx in ph:
                ph[idx]._element.getparent().remove(ph[idx]._element)

        top = FRAME["top"] + (style.LAYOUT["subtitle_shift"] if subtitle else 0)
        if tables:
            add_table(slide, tables[0], top)
        else:
            for spec, box in zip(items, _boxes(len(items), top)):
                add_chart(slide, spec, box)

    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()
