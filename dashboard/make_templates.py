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

Todo queda normalizado al estilo de style.py: una sola fuente (también en el
tema, masters y layouts del deck base) y una escala de tamaños homogénea.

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

import style

ROOT = Path(__file__).resolve().parent
REPO = ROOT.parent
REFS = ROOT / "referencias"
REF_DECK = REPO / "Laminas CBC 3T2026.pptx"   # su layout/tema da el deck base
D0910 = REFS / "Laminas 09102026.pptx"
D1111 = REFS / "Laminas 11112026.pptx"
D1311 = REFS / "Laminas 13112026.pptx"
INFORME = REFS / "Informe IPC octubre 2026.pptx"          # Reporte de Inflación (carta vertical)
FIG_IPC = REFS / "Figuras Minuta IPC octubre 2026.xlsx"    # sus figuras en Excel

# (id de plantilla, deck, índice de lámina (desde 0), nombre del shape)
CHART_TEMPLATES = [
    ("cbc_revision_sectores", REF_DECK, 0, "Gráfico 8"),
    ("cbc_total_3t", REF_DECK, 2, "Gráfico 4"),
    ("cbc_sectores_pie", REF_DECK, 2, "Gráfico 7"),
    ("combustibles", D1111, 0, "Gráfico 2"),
    ("fiscal_balance_acumulado", D1111, 1, "Gráfico 1"),
    ("fiscal_gasto", D1111, 1, "Gráfico 6"),
    ("fiscal_ingresos_gastos", D1111, 2, "Gráfico 3"),
    ("fiscal_balance_12m", D1111, 2, "Gráfico 4"),
    ("pib_proyecciones", D1111, 3, "Gráfico 1"),
    ("empleo", D1111, 4, "Gráfico 3"),
    ("ipc_forwards", D1111, 6, "Gráfico 1"),
    ("ormuz", D0910, 5, "Gráfico 3"),
    ("brent_futuros", D1311, 0, "Gráfico 6"),
    ("fx_proyeccion", D1311, 2, "Peso chileno (USDCLP)"),
    ("paridades_latam", D1311, 5, ("2 Gráfico", 0)),
    ("paridades_desarrollados", D1311, 5, ("2 Gráfico", 1)),
    ("paridades_asia", D1311, 5, ("2 Gráfico", 2)),
    ("paridades_otros", D1311, 5, ("2 Gráfico", 3)),
    ("tcr", D1311, 7, "Gráfico 1"),
]
# del Informe de Inflación, también como gráficos de la presentación Valtin
CHART_TEMPLATES += [
    ("inf_incidencias", INFORME, 0, "Marcador de contenido 8"),
    ("inf_bienes_sensibles", INFORME, 1, "Marcador de posición de imagen 3"),
]
TABLE_TEMPLATES = [
    ("cbc_top10", REF_DECK, 1, "Tabla 8"),
    ("ipc_forwards_tabla", D1111, 5, "Tabla 3"),
    ("tipos_de_cambio", D1311, 6, "Tabla 6"),
    ("inf_tabla_ipc", INFORME, 0, "Marcador de contenido 5"),
]

# Plantillas del Informe de Inflación (templates/informe/): con su formato
# original, sin la escala de tamaños de la presentación Valtin.
#   (id, archivo, lámina (pptx) o parte del gráfico (xlsx), shape)
INFORME_CHARTS = [
    ("inf_incidencias", INFORME, 0, "Marcador de contenido 8"),
    ("inf_bienes_sensibles", INFORME, 1, "Marcador de posición de imagen 3"),
    ("ipc_forwards", INFORME, 1, "Marcador de contenido 9"),
    ("combustibles", FIG_IPC, "xl/charts/chart4.xml", None),
]
INFORME_TABLES = [
    ("inf_tabla_ipc", INFORME, 0, "Marcador de contenido 5"),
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
    # colores de sistema ("window" = blanco): su valor fijo, con sus variaciones (lumMod)
    for sc in list(el.iter(f"{{{a}}}sysClr")):
        last = sc.get("lastClr")
        if last:
            sc.tag = f"{{{a}}}srgbClr"
            sc.attrib.clear()
            sc.set("val", last.upper())
    for sc in list(el.iter(f"{{{a}}}schemeClr")):
        name = CLRMAP_DEFAULT.get(sc.get("val"), sc.get("val"))
        if name not in scheme:
            continue
        sc.tag = f"{{{a}}}srgbClr"
        sc.set("val", scheme[name])


def freeze_chart_xml(xml_bytes, scheme, informe=False, estilo_valtin=False):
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
    fix_auto_colors(root, scheme)
    title_to_rich(root)
    free_axes(root)
    strip_data_cache(root)
    blanks_as_gap(root)
    if informe:  # formato original del informe: sólo el fondo transparente y la fuente del tema
        informe_chart(root)
    else:
        auto_plot_layout(root)
        normalize_chart(root)
        white_chart_area(root)
        if estilo_valtin:
            texto_valtin(root)
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def texto_valtin(root):
    """Gráfico tomado del informe para la presentación: el texto con el estilo de
    los gráficos Valtin (Arial, negro) y el eje de valores con un decimal, como
    la vista previa; las series y rótulos de datos mantienen su formato."""
    a = NS["a"]
    for el in root.iter(f"{{{a}}}latin", f"{{{a}}}cs", f"{{{a}}}ea"):
        if el.get("typeface") == "Inter":
            el.set("typeface", "Arial")
    for rpr in root.iter(f"{{{a}}}defRPr", f"{{{a}}}rPr", f"{{{a}}}endParaRPr"):
        clr = rpr.find("a:solidFill/a:srgbClr", NS)
        if clr is not None and clr.get("val") == "2B587A":
            clr.set("val", "000000")
            for ch in list(clr):
                clr.remove(ch)
    for nf in root.iterfind("c:chart/c:plotArea/c:valAx/c:numFmt", NS):
        nf.set("formatCode", "0.0")
        nf.set("sourceLinked", "0")


def white_chart_area(root):
    """Área del gráfico blanca en la presentación: tapa el fondo de la lámina
    (p.ej. el semicírculo azul detrás de los gráficos chicos de tipo de cambio),
    aunque el gráfico venga de un deck con otro fondo (el informe es gris azulado)."""
    a, c = NS["a"], NS["c"]
    sp = root.find("c:spPr", NS)
    if sp is None:
        sp = etree.Element(f"{{{c}}}spPr")
        anchor = next((ch for ch in root if etree.QName(ch).localname in ("txPr", "externalData", "printSettings", "userShapes", "extLst")), None)
        if anchor is not None:
            anchor.addprevious(sp)
        else:
            root.append(sp)
    for ch in list(sp):
        if etree.QName(ch).localname in ("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"):
            sp.remove(ch)
    fill = etree.Element(f"{{{a}}}solidFill")
    etree.SubElement(fill, f"{{{a}}}srgbClr", val="FFFFFF")
    pos = next((i for i, ch in enumerate(sp) if etree.QName(ch).localname not in ("xfrm", "custGeom", "prstGeom")), len(sp))
    sp.insert(pos, fill)


def fix_auto_colors(root, scheme):
    """Series sin color propio: PowerPoint las pinta según su índice (accent1,
    accent2...), y el constructor renumera los índices. Se fija el color que
    tenían en el original."""
    c = NS["c"]
    for ser in root.iter(f"{{{c}}}ser"):
        group = etree.QName(ser.getparent()).localname
        if group in ("pieChart", "doughnutChart", "pie3DChart"):
            continue
        idx = ser.find("c:idx", NS)
        acc = scheme.get(f"accent{int(idx.get('val')) % 6 + 1}") if idx is not None else None
        if not acc:
            continue
        sp = ser.find("c:spPr", NS)
        if sp is None:
            sp = etree.Element(f"{{{c}}}spPr")
            anchor = next((ch for ch in ser if etree.QName(ch).localname in (
                "explosion", "invertIfNegative", "pictureOptions", "marker", "dPt", "dLbls", "trendline", "errBars",
                "cat", "val", "smooth", "shape", "extLst")), None)
            if anchor is not None:
                anchor.addprevious(sp)
            else:
                ser.append(sp)
        fill = etree.fromstring(f'<a:solidFill xmlns:a="{A}"><a:srgbClr val="{acc}"/></a:solidFill>')
        if group in ("lineChart", "scatterChart", "radarChart"):
            ln = sp.find("a:ln", NS)
            if ln is None:
                ln = etree.SubElement(sp, f"{{{A}}}ln")
                sp.insert(0, ln)
            if any(ln.find(f"a:{t}", NS) is not None for t in ("solidFill", "noFill", "gradFill", "pattFill")):
                continue
            ln.insert(0, fill)
        else:
            if any(sp.find(f"a:{t}", NS) is not None for t in ("solidFill", "noFill", "gradFill", "pattFill", "blipFill")):
                continue
            sp.insert(0, fill)


def informe_chart(root):
    """Gráfico del informe: fondo transparente (la página ya es gris azulado;
    en el Excel el fondo era blanco) y la fuente del tema en vez de "Inter
    (Cuerpo)", el nombre que pone PowerPoint en español a la fuente del tema."""
    sp = root.find("c:spPr", NS)
    if sp is not None:
        for tag in ("solidFill", "gradFill", "pattFill", "noFill"):
            for el in sp.findall(f"a:{tag}", NS):
                sp.remove(el)
        sp.insert(0, etree.Element(f"{{{A}}}noFill"))
    for el in root.iter(f"{{{A}}}latin"):
        if "(" in (el.get("typeface") or ""):
            el.attrib.clear()
            el.set("typeface", "+mn-lt")


def es_tarjeta(root):
    """Gráfico pensado sobre la tarjeta azul del informe: texto claro."""
    rpr = root.find("c:txPr//a:defRPr/a:solidFill/a:srgbClr", NS)
    if rpr is None:
        return False
    v = rpr.get("val", "000000")
    r, g, b = (int(v[i:i + 2], 16) / 255 for i in (0, 2, 4))
    return 0.2126 * r + 0.7152 * g + 0.0722 * b > 0.8


# ------------------------------------------------------------------ estilo
A = NS["a"]
RUN_PROPS = ("defRPr", "rPr", "endParaRPr")
# hijos de a:rPr que van DESPUÉS de latin / cs según el esquema
AFTER = {
    "latin": ("ea", "cs", "sym", "hlinkClick", "hlinkMouseOver", "rtl", "extLst"),
    "cs": ("sym", "hlinkClick", "hlinkMouseOver", "rtl", "extLst"),
}


def set_run_font(rpr, size=None, bold=None):
    """Tamaño y negrita (si se indican) y, si style.FONT lo pide, fuente única."""
    if size:
        rpr.set("sz", str(size))
    if bold is not None:
        rpr.set("b", "1" if bold else "0")
    if not style.FONT:  # se conserva la tipografía original de la plantilla
        return
    for tag in ("latin", "cs"):
        el = rpr.find(f"a:{tag}", NS)
        if el is None:
            el = etree.Element(f"{{{A}}}{tag}")
            anchor = next((ch for ch in rpr if etree.QName(ch).localname in AFTER[tag]), None)
            if anchor is not None:
                anchor.addprevious(el)
            else:
                rpr.append(el)
        el.attrib.clear()
        el.set("typeface", style.FONT)


def run_props(el):
    return [x for x in el.iter() if isinstance(x.tag, str) and x.tag.startswith(f"{{{A}}}") and etree.QName(x).localname in RUN_PROPS]


def normalize_chart(root):
    """Título del gráfico en dos párrafos (título en negrita / subtítulo) y el
    resto del texto en un solo tamaño."""
    sz = style.SIZES
    title = root.find("c:chart/c:title", NS)
    in_title = set()
    if title is not None:
        rich = title.find("c:tx/c:rich", NS)
        if rich is not None:
            paras = rich.findall("a:p", NS)
            if len(paras) == 1:  # el constructor escribe el subtítulo en el 2° párrafo
                second = etree.fromstring(etree.tostring(paras[0]))
                paras[0].addnext(second)
                paras.append(second)
            for i, p in enumerate(paras):
                is_title = i == 0
                for rpr in run_props(p):
                    set_run_font(rpr, sz["chart_title"] if is_title else sz["chart_subtitle"], is_title)
        tx_pr = title.find("c:txPr", NS)
        if tx_pr is not None:
            for rpr in run_props(tx_pr):
                set_run_font(rpr, sz["chart_title"], True)
        in_title = set(run_props(title))
    for rpr in run_props(root):
        if rpr not in in_title:
            set_run_font(rpr, sz["chart_text"])
    # rótulos de datos en una sola línea: con el gráfico angosto (2-4 por
    # lámina) PowerPoint los partía letra a letra ("Inmobiliari / o; 8.6")
    for body in root.iterfind(".//c:dLbls//a:bodyPr", NS):
        body.set("wrap", "none")


def normalize_table(el):
    for rpr in run_props(el):
        set_run_font(rpr, style.SIZES["table"])


FONT_RE = re.compile(r'<a:(latin|cs) typeface="([^"]*)"[^>]*?/>')
BASE_FONT_PARTS = re.compile(r"ppt/(theme|slideMasters|slideLayouts|notesMasters|handoutMasters)/[^/]+\.xml$")


def normalize_base(path):
    """Tema, masters y layouts del deck base con la fuente única."""
    if not style.FONT:  # tipografía original del deck
        return

    def fix(m):
        return m.group(0) if m.group(2).startswith("+") else f'<a:{m.group(1)} typeface="{style.FONT}"/>'

    src = zipfile.ZipFile(path)
    items = [(info, src.read(info.filename)) for info in src.infolist()]
    src.close()
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as out:
        for info, data in items:
            if BASE_FONT_PARTS.match(info.filename):
                data = FONT_RE.sub(fix, data.decode("utf-8")).encode("utf-8")
            out.writestr(info, data)


def title_to_rich(root):
    """Títulos tomados de una celda (c:strRef) -> texto propio (c:rich), para
    que el constructor pueda escribir título y subtítulo."""
    title = root.find("c:chart/c:title", NS)
    if title is None:
        return
    tx = title.find("c:tx", NS)
    if tx is None or tx.find("c:strRef", NS) is None:
        return
    text = "".join(v.text or "" for v in tx.iterfind(".//c:v", NS))
    defrpr = title.find("c:txPr//a:defRPr", NS)
    rich = etree.SubElement(etree.Element("x"), f"{{{NS['c']}}}rich")
    etree.SubElement(rich, f"{{{A}}}bodyPr")
    etree.SubElement(rich, f"{{{A}}}lstStyle")
    p = etree.SubElement(rich, f"{{{A}}}p")
    ppr = etree.SubElement(p, f"{{{A}}}pPr")
    ppr.append(etree.fromstring(etree.tostring(defrpr)) if defrpr is not None else etree.Element(f"{{{A}}}defRPr"))
    r = etree.SubElement(p, f"{{{A}}}r")
    etree.SubElement(r, f"{{{A}}}rPr").set("lang", "es-CL")
    etree.SubElement(r, f"{{{A}}}t").text = text
    for ch in list(tx):
        tx.remove(ch)
    tx.append(rich)


def strip_data_cache(root):
    """Sin los datos viejos de la plantilla (el constructor escribe los
    nuevos): achica mucho los gráficos diarios (paridades: 2.000+ puntos)."""
    for tag in ("cat", "val"):
        for el in root.iterfind(f".//c:ser/c:{tag}", NS):
            for pt in el.iterfind(".//c:pt", NS):
                pt.getparent().remove(pt)
            for cnt in el.iterfind(".//c:ptCount", NS):
                cnt.set("val", "0")


def auto_plot_layout(root):
    """Área de dibujo con posición automática: la manual del deck original
    estaba pensada para el tamaño de ese gráfico, y con 2-4 gráficos por
    lámina dejaba sin espacio a los rótulos del eje."""
    layout = root.find("c:chart/c:plotArea/c:layout", NS)
    if layout is not None:
        for ml in layout.findall("c:manualLayout", NS):
            layout.remove(ml)


def blanks_as_gap(root):
    """Meses sin dato como hueco (en el deck original algunas líneas caían a 0)."""
    chart = root.find("c:chart", NS)
    el = chart.find("c:dispBlanksAs", NS)
    if el is None:
        el = etree.Element(f"{{{NS['c']}}}dispBlanksAs")
        anchor = next((ch for ch in chart if etree.QName(ch).localname in ("showDLblsOverMax", "extLst")), None)
        if anchor is not None:
            anchor.addprevious(el)
        else:
            chart.append(el)
    el.set("val", "gap")


def free_axes(root):
    """Sin mínimos/máximos fijos: con datos nuevos el eje se ajusta solo (los
    del deck original estaban fijados a las fechas/valores de ese mes)."""
    for scaling in root.iterfind(".//c:scaling", NS):
        for tag in ("min", "max"):
            for el in scaling.findall(f"c:{tag}", NS):
                scaling.remove(el)


def sin_marcador(el):
    """Una tabla que estaba en un marcador del layout: queda como objeto suelto."""
    for ph in el.iterfind(".//p:nvPr/p:ph", NS):
        ph.getparent().remove(ph)


def rel_by_id(z, part, rid):
    rels_path = join(dirname(part), "_rels", part.split("/")[-1] + ".rels")
    for m in re.finditer(r"<Relationship ([^>]*)/>", z.read(rels_path).decode("utf-8")):
        attrs = dict(re.findall(r'(\w+)="([^"]*)"', m.group(1)))
        if attrs["Id"] == rid:
            return normpath(join(dirname(part), attrs["Target"]))
    raise KeyError(rid)


def find_shape(slide, name):
    """name: el nombre del shape, o (nombre, n) para el n-ésimo con ese nombre."""
    def walk(shapes):  # incluye los shapes dentro de grupos
        for sh in shapes:
            yield sh
            if sh.shape_type == 6:  # MSO_SHAPE_TYPE.GROUP
                yield from walk(sh.shapes)

    n = 0
    if isinstance(name, tuple):
        name, n = name
    return [sh for sh in walk(slide.shapes) if sh.name == name][n]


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

    decks = {}

    def deck(path):
        if path not in decks:
            z = zipfile.ZipFile(path)
            prs = Presentation(str(path))
            decks[path] = (z, slide_parts_in_order(z), prs, list(prs.slides))
        return decks[path]

    for tid, path, slide_idx, shape_name in CHART_TEMPLATES:
        z, zip_slide_parts, _, slides = deck(path)
        slide = slides[slide_idx]
        shape = find_shape(slide, shape_name)
        # python-pptx renombra las partes en memoria: se lee la del zip por la relación de la lámina
        rid = shape._element.find(".//c:chart", NS).get(f"{{{NS['r']}}}id")
        chart_part = rel_by_id(z, zip_slide_parts[slide_idx], rid)
        slide_part = zip_slide_parts[slide_idx]
        scheme = read_clr_scheme(theme_for_chart(z, chart_part, slide_part))
        frozen = freeze_chart_xml(z.read(chart_part), scheme, estilo_valtin=path == INFORME)
        (out_charts / f"{tid}.xml").write_bytes(frozen)
        print(f"chart  {tid:24s} <- {chart_part} (accent1={scheme['accent1']})")

    for tid, path, slide_idx, shape_name in TABLE_TEMPLATES:
        z, zip_slide_parts, _, slides = deck(path)
        slide = slides[slide_idx]
        shape = find_shape(slide, shape_name)
        layout_part = rel_target(z, zip_slide_parts[slide_idx], "/slideLayout")
        master_part = rel_target(z, layout_part, "/slideMaster")
        scheme = read_clr_scheme(z.read(rel_target(z, master_part, "/theme")))
        el = etree.fromstring(etree.tostring(shape._element))
        resolve_scheme_colors(el, scheme)
        sin_marcador(el)
        normalize_table(el)
        (out_tables / f"{tid}.xml").write_bytes(etree.tostring(el, encoding="UTF-8"))
        print(f"table  {tid:24s} <- lámina {slide_idx + 1}")

    informe_templates(deck)

    _, _, prs, _ = deck(REF_DECK)
    # base: el mismo deck sin láminas (python-pptx sólo escribe las partes
    # alcanzables desde las relaciones, así que gráficos/notas huérfanos se van)
    sld_id_lst = prs.slides._sldIdLst
    for sld_id in list(sld_id_lst):
        prs.part.drop_rel(sld_id.rId)
        sld_id_lst.remove(sld_id)
    prs.save(str(ROOT / "templates" / "valtin_base.pptx"))
    normalize_base(ROOT / "templates" / "valtin_base.pptx")
    print("base   templates/valtin_base.pptx")


def informe_templates(deck):
    import json

    out = ROOT / "templates" / "informe"
    (out / "charts").mkdir(parents=True, exist_ok=True)
    (out / "tables").mkdir(parents=True, exist_ok=True)
    meta = {"charts": {}}
    for tid, path, where, shape_name in INFORME_CHARTS:
        if str(path).endswith(".xlsx"):
            z = zipfile.ZipFile(path)
            chart_part = where
            override = rel_target(z, chart_part, "/themeOverride")
            scheme = read_clr_scheme(z.read(override) if override else z.read("xl/theme/theme1.xml"))
        else:
            z, zip_slide_parts, _, slides = deck(path)
            shape = find_shape(slides[where], shape_name)
            rid = shape._element.find(".//c:chart", NS).get(f"{{{NS['r']}}}id")
            chart_part = rel_by_id(z, zip_slide_parts[where], rid)
            scheme = read_clr_scheme(theme_for_chart(z, chart_part, zip_slide_parts[where]))
        frozen = freeze_chart_xml(z.read(chart_part), scheme, informe=True)
        (out / "charts" / f"{tid}.xml").write_bytes(frozen)
        meta["charts"][tid] = {"tarjeta": es_tarjeta(etree.fromstring(frozen))}
        print(f"informe chart {tid:22s} <- {Path(path).name}:{chart_part}")
    for tid, path, slide_idx, shape_name in INFORME_TABLES:
        z, zip_slide_parts, _, slides = deck(path)
        el = etree.fromstring(etree.tostring(find_shape(slides[slide_idx], shape_name)._element))
        layout_part = rel_target(z, zip_slide_parts[slide_idx], "/slideLayout")
        scheme = read_clr_scheme(z.read(rel_target(z, rel_target(z, layout_part, "/slideMaster"), "/theme")))
        resolve_scheme_colors(el, scheme)
        sin_marcador(el)
        (out / "tables" / f"{tid}.xml").write_bytes(etree.tostring(el, encoding="UTF-8"))
        print(f"informe table {tid}")
    (out / "meta.json").write_text(json.dumps(meta, indent=1), encoding="utf-8")
    foto_politica_monetaria(deck, out)

    # base del informe: el mismo archivo sin páginas (masters, layouts y tema)
    _, _, prs, _ = deck(INFORME)
    sld_id_lst = prs.slides._sldIdLst
    for sld_id in list(sld_id_lst):
        prs.part.drop_rel(sld_id.rId)
        sld_id_lst.remove(sld_id)
    prs.save(str(out / "base.pptx"))
    print("informe base  templates/informe/base.pptx")
    layout_sin_tarjeta(out / "base.pptx")


LAYOUT_B = "Texto-img-objetos"
LAYOUT_B2 = "Texto-img-objetos sin tarjeta"


def layout_sin_tarjeta(path):
    """Copia del layout de la página B sin la tarjeta azul ni el ícono ▶: el informe los dibuja en la
    lámina, más abajo, cuando el texto sigue a todo el ancho bajo la columna (app.js, continuarB).
    Idempotente: si ya existe, no hace nada."""
    import zipfile
    with zipfile.ZipFile(path) as z:
        files = {n: z.read(n) for n in z.namelist()}
    layouts = {n: files[n].decode("utf-8") for n in files if re.fullmatch(r"ppt/slideLayouts/slideLayout\d+\.xml", n)}
    if any(f'<p:cSld name="{LAYOUT_B2}"' in x for x in layouts.values()):
        return
    src = next(n for n, x in layouts.items() if f'<p:cSld name="{LAYOUT_B}"' in x)
    xml = layouts[src]
    xml, n_card = re.subn(r'<p:sp>(?:(?!</p:sp>).)*?name="Rectángulo redondeado[^"]*".*?</p:sp>', "", xml, count=1, flags=re.S)
    xml, n_icon = re.subn(r'<p:pic>(?:(?!</p:pic>).)*?name="Imagen[^"]*".*?</p:pic>', "", xml, count=1, flags=re.S)
    if not (n_card and n_icon):
        raise SystemExit("layout B: no encontré la tarjeta o el ícono")
    xml = xml.replace(f'<p:cSld name="{LAYOUT_B}"', f'<p:cSld name="{LAYOUT_B2}"', 1)
    num = 1 + max(int(re.search(r"(\d+)\.xml$", n).group(1)) for n in layouts)
    new = f"ppt/slideLayouts/slideLayout{num}.xml"
    files[new] = xml.encode("utf-8")
    rels = files[src.replace("slideLayouts/", "slideLayouts/_rels/") + ".rels"].decode("utf-8")
    rels = re.sub(r'<Relationship [^>]*relationships/image"[^>]*/>', "", rels)  # el ícono ya no está
    files[new.replace("slideLayouts/", "slideLayouts/_rels/") + ".rels"] = rels.encode("utf-8")
    ct = files["[Content_Types].xml"].decode("utf-8")
    ct = ct.replace("</Types>", f'<Override PartName="/{new}" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/></Types>')
    files["[Content_Types].xml"] = ct.encode("utf-8")
    master = "ppt/slideMasters/slideMaster1.xml"
    mrels_n = "ppt/slideMasters/_rels/slideMaster1.xml.rels"
    mrels = files[mrels_n].decode("utf-8")
    rid = "rId" + str(1 + max(int(x) for x in re.findall(r'Id="rId(\d+)"', mrels)))
    mrels = mrels.replace("</Relationships>", f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout{num}.xml"/></Relationships>')
    files[mrels_n] = mrels.encode("utf-8")
    mx = files[master].decode("utf-8")
    ids = [int(x) for x in re.findall(r'<p:sldLayoutId id="(\d+)"', mx)]
    ids += [int(x) for x in re.findall(r'<p:sldMasterId id="(\d+)"', files["ppt/presentation.xml"].decode("utf-8"))]
    mx = mx.replace("</p:sldLayoutIdLst>", f'<p:sldLayoutId id="{max(ids) + 1}" r:id="{rid}"/></p:sldLayoutIdLst>')
    files[master] = mx.encode("utf-8")
    tmp = path.with_suffix(".tmp")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for n in ["[Content_Types].xml"] + [n for n in files if n != "[Content_Types].xml"]:
            z.writestr(n, files[n])
    tmp.replace(path)
    print(f"informe base  + layout '{LAYOUT_B2}' (slideLayout{num})")


def foto_politica_monetaria(deck, out):
    """Foto del Banco Central de la página "Política Monetaria" (3ª del informe original)."""
    z, zip_slide_parts, _, slides = deck(INFORME)
    for i, sl in enumerate(slides):
        for shp in sl.shapes:
            blip = shp._element.find(".//a:blip", NS)
            if shp._element.tag.endswith("}pic") and shp.is_placeholder and blip is not None:
                rid = blip.get(f"{{{NS['r']}}}embed")
                (out / "politica_monetaria.jpeg").write_bytes(z.read(rel_by_id(z, zip_slide_parts[i], rid)))
                print(f"informe foto  templates/informe/politica_monetaria.jpeg <- página {i + 1}")
                return


if __name__ == "__main__":
    main()
