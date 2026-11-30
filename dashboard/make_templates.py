#!/usr/bin/env python3
"""
Genera las plantillas Valtin que usa el constructor de presentaciones, a
partir de un deck de referencia ya armado en PowerPoint:

  templates/valtin_base.pptx        masters/layouts/tema Valtin, sin láminas
  templates/charts/<id>.xml         el XML de un gráfico nativo, "congelado":
                                    colores de tema resueltos a RGB fijo (para
                                    que no dependan del tema del archivo que
                                    lo reciba), sin vínculo a Excel externo
  templates/tables/<id>.xml         el graphicFrame de una tabla

Para agregar un gráfico nuevo al catálogo: se arma una vez en PowerPoint con
el formato deseado, se registra aquí (deck, lámina, nombre del shape) y se
corre este script de nuevo.

Uso:
    python3 dashboard/make_templates.py
"""
import re
import zipfile
from pathlib import Path
from posixpath import dirname, join, normpath

from lxml import etree
from pptx import Presentation

ROOT = Path(__file__).resolve().parent
REPO = ROOT.parent
REF_DECK = REPO / "Laminas CBC 3T2026.pptx"

# (id de plantilla, índice de lámina en REF_DECK, nombre del shape)
CHART_TEMPLATES = [
    ("cbc_revision_sectores", 0, "Gráfico 8"),
    ("cbc_total_3t", 2, "Gráfico 4"),
    ("cbc_sectores_pie", 2, "Gráfico 7"),
]
TABLE_TEMPLATES = [
    ("cbc_top10", 1, "Tabla 8"),
]

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
}
CLRMAP_DEFAULT = {"bg1": "lt1", "tx1": "dk1", "bg2": "lt2", "tx2": "dk2"}


def read_clr_scheme(theme_xml):
    root = etree.fromstring(theme_xml)
    scheme = root.find(".//a:clrScheme", NS)
    out = {}
    for child in scheme:
        name = etree.QName(child).localname
        color = child[0]
        val = color.get("val") if etree.QName(color).localname == "srgbClr" else color.get("lastClr")
        out[name] = val.upper()
    return out


def rel_target(z, part, rid_type_suffix):
    rels_path = join(dirname(part), "_rels", part.split("/")[-1] + ".rels")
    rels = z.read(rels_path).decode("utf-8")
    for m in re.finditer(r'<Relationship [^>]*?Type="([^"]+)"[^>]*?Target="([^"]+)"[^>]*/>', rels):
        typ, target = m.groups()
        if typ.endswith(rid_type_suffix):
            return normpath(join(dirname(part), target))
    for m in re.finditer(r'<Relationship [^>]*?Target="([^"]+)"[^>]*?Type="([^"]+)"[^>]*/>', rels):
        target, typ = m.groups()
        if typ.endswith(rid_type_suffix):
            return normpath(join(dirname(part), target))
    return None


def theme_for_chart(z, chart_part, slide_part):
    """El tema que realmente pinta el gráfico: su themeOverride si lo tiene,
    si no el tema del master de la lámina donde vive."""
    override = rel_target(z, chart_part, "/themeOverride")
    if override:
        return z.read(override)
    layout = rel_target(z, slide_part, "/slideLayout")
    master = rel_target(z, layout, "/slideMaster")
    theme = rel_target(z, master, "/theme")
    return z.read(theme)


def resolve_scheme_colors(el, scheme):
    a = NS["a"]
    for sc in list(el.iter(f"{{{a}}}schemeClr")):
        name = CLRMAP_DEFAULT.get(sc.get("val"), sc.get("val"))
        if name not in scheme:
            continue
        sc.tag = f"{{{a}}}srgbClr"
        sc.set("val", scheme[name])


def freeze_chart_xml(xml_bytes, scheme):
    root = etree.fromstring(xml_bytes)
    c = NS["c"]
    for tag in ("externalData", "userShapes"):
        for el in root.findall(f"c:{tag}", NS):
            root.remove(el)
    # uniqueId de Office 2014: opcionales; si se clonan series quedarían duplicados
    for ext in list(root.iter(f"{{{c}}}ext")):
        if ext.get("uri") == "{C3380CC4-5D6E-409C-BE32-E72D297353CC}":
            parent = ext.getparent()
            parent.remove(ext)
            if len(parent) == 0:
                parent.getparent().remove(parent)
    resolve_scheme_colors(root, scheme)
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def slide_parts_in_order(z):
    """Rutas de las láminas en el orden de la presentación, tal como están en
    el zip (python-pptx renombra slideN.xml en memoria al cargar)."""
    pres = z.read("ppt/presentation.xml").decode("utf-8")
    rels = z.read("ppt/_rels/presentation.xml.rels").decode("utf-8")
    targets = {}
    for m in re.finditer(r"<Relationship ([^>]*)/>", rels):
        attrs = dict(re.findall(r'(\w+)="([^"]*)"', m.group(1)))
        targets[attrs["Id"]] = normpath(join("ppt", attrs["Target"]))
    return [targets[rid] for rid in re.findall(r'<p:sldId [^>]*r:id="(rId\d+)"', pres)]


def main():
    out_charts = ROOT / "templates" / "charts"
    out_tables = ROOT / "templates" / "tables"
    out_charts.mkdir(parents=True, exist_ok=True)
    out_tables.mkdir(parents=True, exist_ok=True)

    z = zipfile.ZipFile(REF_DECK)
    zip_slide_parts = slide_parts_in_order(z)
    prs = Presentation(str(REF_DECK))
    slides = list(prs.slides)

    for tid, slide_idx, shape_name in CHART_TEMPLATES:
        slide = slides[slide_idx]
        shape = next(sh for sh in slide.shapes if sh.name == shape_name)
        chart_part = shape.chart_part.partname.lstrip("/")
        slide_part = zip_slide_parts[slide_idx]
        scheme = read_clr_scheme(theme_for_chart(z, chart_part, slide_part))
        frozen = freeze_chart_xml(z.read(chart_part), scheme)
        (out_charts / f"{tid}.xml").write_bytes(frozen)
        print(f"chart  {tid:24s} <- {chart_part} (accent1={scheme['accent1']})")

    for tid, slide_idx, shape_name in TABLE_TEMPLATES:
        slide = slides[slide_idx]
        shape = next(sh for sh in slide.shapes if sh.name == shape_name)
        layout_part = rel_target(z, zip_slide_parts[slide_idx], "/slideLayout")
        master_part = rel_target(z, layout_part, "/slideMaster")
        scheme = read_clr_scheme(z.read(rel_target(z, master_part, "/theme")))
        el = etree.fromstring(etree.tostring(shape._element))
        resolve_scheme_colors(el, scheme)
        (out_tables / f"{tid}.xml").write_bytes(etree.tostring(el, encoding="UTF-8"))
        print(f"table  {tid:24s} <- lámina {slide_idx + 1}")

    # base: el mismo deck sin láminas (python-pptx sólo escribe las partes
    # alcanzables desde las relaciones, así que gráficos/notas huérfanos se van)
    sld_id_lst = prs.slides._sldIdLst
    for sld_id in list(sld_id_lst):
        prs.part.drop_rel(sld_id.rId)
        sld_id_lst.remove(sld_id)
    prs.save(str(ROOT / "templates" / "valtin_base.pptx"))
    print("base   templates/valtin_base.pptx")


if __name__ == "__main__":
    main()
