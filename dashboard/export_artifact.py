"""
Exporta el dashboard a la versión "artefacto" de Claude (dashboard/artifact/).

El artefacto es una página estática: no corre Python ni consulta fuentes.
Este script calcula aquí, con los builders de charts/, cada gráfico para
TODAS las combinaciones de parámetros que ofrece la página (sólo desde las
cachés: los datos se refrescan con update.py), y deja todo en
artifact/bundle.json junto con las plantillas Valtin (deck base, formatos de
gráficos y tablas, estilo). build_artifact.py lo incrusta en
artifact/dist/index.html, que es lo que se publica.

Uso:
    python3 dashboard/export_artifact.py [--debug]
"""
import base64
import datetime
import itertools
import json
import sys
import traceback
from pathlib import Path

from lxml import etree

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))

import build_artifact  # noqa: E402
import charts  # noqa: E402
import manual  # noqa: E402
import secciones  # noqa: E402
import style  # noqa: E402

OUT = ROOT / "artifact" / "bundle.json"
TEMPLATES = ROOT / "templates"
NS = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main",
      "c": "http://schemas.openxmlformats.org/drawingml/2006/chart"}


def key(params):
    """Clave estable de una combinación de parámetros (la misma que usa app.js)."""
    return "|".join(f"{k}={'' if params[k] is None else params[k]}" for k in sorted(params))


# ------------------------------------------------------------------ estilo de las plantillas (vista previa)
def _color(el):
    if el is None:
        return None
    if el.find("a:noFill", NS) is not None:
        return "none"
    c = el.find("a:solidFill/a:srgbClr", NS)
    if c is None:
        return None
    # variaciones de luminosidad (p.ej. blanco con lumMod 50 % = gris)
    mod, off = c.find("a:lumMod", NS), c.find("a:lumOff", NS)
    if mod is None and off is None:
        return c.get("val")
    import colorsys
    rgb = [int(c.get("val")[i:i + 2], 16) / 255 for i in (0, 2, 4)]
    h, l, s = colorsys.rgb_to_hls(*rgb)
    l = l * (int(mod.get("val")) / 100000 if mod is not None else 1) + (int(off.get("val")) / 100000 if off is not None else 0)
    return "".join(f"{round(x * 255):02X}" for x in colorsys.hls_to_rgb(h, min(1, max(0, l)), s))


def template_style(tid, carpeta=TEMPLATES / "charts"):
    root = etree.parse(str(carpeta / f"{tid}.xml")).getroot()
    leyenda = root.find(".//c:legend", NS) is not None  # p.ej. las proyecciones de FX no la tienen
    sers = []
    for ser in root.iter(f"{{{NS['c']}}}ser"):
        group = etree.QName(ser.getparent()).localname.replace("Chart", "")
        sp = ser.find("c:spPr", NS)
        ln = sp.find("a:ln", NS) if sp is not None else None
        st = {"type": {"bar": "bar", "line": "line", "area": "area", "pie": "pie"}.get(group, "line"), "leyenda": leyenda}
        if st["type"] == "line":
            st["color"] = _color(ln)
            dash = ln.find("a:prstDash", NS) if ln is not None else None
            st["dash"] = dash is not None and dash.get("val") not in ("solid", None)
            sym = ser.find("c:marker/c:symbol", NS)
            if sym is not None and sym.get("val") != "none":
                st["marker"] = _color(ser.find("c:marker/c:spPr", NS)) or st["color"]
        else:
            st["color"] = _color(sp)
        g = ser.getparent().find("c:grouping", NS)
        if g is not None and g.get("val") in ("stacked", "percentStacked"):
            st["stacked"] = True
        # rótulos de datos: en la serie o, si no los define, en el grupo del gráfico
        sv = ser.find("c:dLbls/c:showVal", NS)
        if sv is None:
            sv = ser.getparent().find("c:dLbls/c:showVal", NS)
        st["labels"] = sv is not None and sv.get("val") in ("1", "true")
        nfmt = ser.find("c:dLbls/c:numFmt", NS)
        if st["labels"] and nfmt is not None and "." in nfmt.get("formatCode", ""):
            st["labels_dec"] = len(nfmt.get("formatCode").split(".")[1].rstrip("%"))
        bd = ser.getparent().find("c:barDir", NS)
        if bd is not None and bd.get("val") == "bar":
            st["horizontal"] = True
        sers.append(st)
    return sers


def enrich(spec, styles, styles_inf=None):
    if spec.get("kind") != "chart":
        return spec
    n = len(spec["series"])

    def estilo(sts, j):
        # con "ultima_destacada", la última serie siempre toma el estilo de la última de la
        # plantilla (rotulada); si sobran series, el de la penúltima; si faltan, las demás
        # siguen el orden de la plantilla (igual que pptx.js al clonar o quitar series)
        if spec.get("ultima_destacada") and len(sts) >= 2 and n != len(sts):
            return sts[-1] if j == n - 1 else sts[min(j, len(sts) - 2)]
        return sts[min(j, len(sts) - 1)]

    for j, s in enumerate(spec["series"]):
        # sólo para la vista previa: el PowerPoint usa el formato de la plantilla
        # (un "color" en la serie lo pisaría, p.ej. perdiendo el gris del abanico)
        if styles:
            s["view"] = dict(estilo(styles, j))
        if styles_inf:  # con la plantilla del Informe de Inflación
            s["view_inf"] = dict(estilo(styles_inf, j))
    return spec


# ------------------------------------------------------------------ Informe de Inflación
INF = TEMPLATES / "informe"


def _sz(el):
    return int(el.get("sz")) / 100 if el is not None and el.get("sz") else None


def informe_chart_style(tid):
    """Tamaños y colores de texto de una plantilla del informe (vista previa)."""
    root = etree.parse(str(INF / "charts" / f"{tid}.xml")).getroot()
    txt = root.find("c:txPr//a:defRPr", NS)
    tit = root.find("c:chart/c:title", NS)
    tit_r = tit.find(".//a:rPr", NS) if tit is not None else None
    tit_d = tit.find(".//a:defRPr", NS) if tit is not None else None
    sizes = [_sz(x) for x in root.iter(f"{{{NS['a']}}}defRPr") if x.get("sz")]
    color = txt.find("a:solidFill/a:srgbClr", NS) if txt is not None else None
    tcolor = None
    for x in (tit_r, tit_d):
        c = x.find("a:solidFill/a:srgbClr", NS) if x is not None else None
        if c is not None:
            tcolor = c.get("val")
            break
    cat_fmt = root.find("c:chart/c:plotArea/c:dateAx/c:numFmt", NS)
    anual = cat_fmt is not None and cat_fmt.get("formatCode") == "yyyy"  # eje X sólo con años
    return {"anual": anual, "sz": _sz(txt) or (min(sizes) if sizes else 7), "titulo_sz": _sz(tit_r) or _sz(tit_d) or _sz(txt) or 9,
            "color": color.get("val") if color is not None else "2B587A", "titulo_color": tcolor}


def informe_table_style(tid):
    """Relleno, color y negrita de cada fila de una tabla del informe (vista previa)."""
    root = etree.parse(str(INF / "tables" / f"{tid}.xml")).getroot()
    out = []
    for tr in root.iter(f"{{{NS['a']}}}tr"):
        tc = tr.find("a:tc", NS)
        fill = tc.find("a:tcPr/a:solidFill/a:srgbClr", NS)
        rpr = tc.find(".//a:rPr", NS)
        col = rpr.find("a:solidFill/a:srgbClr", NS) if rpr is not None else None
        out.append({"fill": fill.get("val") if fill is not None else None, "color": col.get("val") if col is not None else None,
                    "bold": rpr is not None and rpr.get("b") == "1", "sz": _sz(rpr) or 7,
                    "h": int(tr.get("h"))})
    cols = [int(g.get("w")) for g in root.iter(f"{{{NS['a']}}}gridCol")]
    return {"filas": out, "columnas": cols}


def informe_bundle():
    meta = json.loads((INF / "meta.json").read_text(encoding="utf-8"))
    charts_ = {p.stem: p.read_text(encoding="utf-8") for p in sorted((INF / "charts").glob("*.xml"))}
    return {
        "base_pptx": base64.b64encode((INF / "base.pptx").read_bytes()).decode(),
        "charts": charts_,
        "tables": {p.stem: p.read_text(encoding="utf-8") for p in sorted((INF / "tables").glob("*.xml"))},
        "chart_style": {t: {**informe_chart_style(t), **meta["charts"].get(t, {})} for t in charts_},
        "table_style": {p.stem: informe_table_style(p.stem) for p in sorted((INF / "tables").glob("*.xml"))},
        "fondos": {p.stem: "data:image/png;base64," + base64.b64encode(p.read_bytes()).decode()
                   for p in sorted(INF.glob("fondo_*.png"))},
        "imagenes": {p.stem: "data:image/jpeg;base64," + base64.b64encode(p.read_bytes()).decode()
                     for p in sorted(INF.glob("*.jpeg"))},
        "icono_b": icono_b(),
    }


def icono_b():
    """Ícono ▶ del layout de la página B (vista previa de la página B con la tarjeta desplazada)."""
    import re
    import zipfile
    with zipfile.ZipFile(INF / "base.pptx") as z:
        for n in z.namelist():
            if re.fullmatch(r"ppt/slideLayouts/slideLayout\d+\.xml", n) and \
                    f'<p:cSld name="{style.INFORME["layouts"]["B"]}"' in z.read(n).decode("utf-8"):
                rels = z.read(n.replace("slideLayouts/", "slideLayouts/_rels/") + ".rels").decode("utf-8")
                t = re.search(r'relationships/image" Target="\.\./media/([^"]+)"', rels)
                if t:
                    return "data:image/png;base64," + base64.b64encode(z.read("ppt/media/" + t.group(1))).decode()
    return None


def titulo_informe(specs):
    """"Inflación Octubre 2026": el mes del último IPC publicado."""
    meses = ["Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio", "Agosto", "Septiembre",
             "Octubre", "Noviembre", "Diciembre"]
    for spec in specs.get("inf_incidencias", {}).values():
        y, m = spec["categories"][-1].split("-")[:2]
        return f"Inflación {meses[int(m) - 1]} {y}"
    return "Inflación"


def validar_secciones(specs):
    """Las láminas agrupadas, sin los gráficos que no tengan datos para esos parámetros."""
    out = []
    for sec in secciones.SECCIONES:
        laminas = []
        for lam in sec["laminas"]:
            items, boxes = [], []
            for (cid, prm), box in zip(lam["items"], lam["boxes"]):
                c = charts.BY_ID[cid]
                full = {p["name"]: str(prm.get(p["name"], charts.default_of(p) or "")) for p in c["params"]}
                if key(full) in specs.get(cid, {}):
                    items.append({"chart_id": cid, "params": {k: v for k, v in prm.items()}})
                    boxes.append(box)
                else:
                    print(f"  ! lámina '{lam['nombre']}': sin datos para {cid} {prm}")
            if items:
                laminas.append({**{k: v for k, v in lam.items() if k not in ("items", "boxes")}, "items": items, "boxes": boxes})
        out.append({**{k: v for k, v in sec.items() if k != "laminas"}, "laminas": laminas})
    return out


# ------------------------------------------------------------------ export
def main():
    styles = {p.stem: template_style(p.stem) for p in sorted((TEMPLATES / "charts").glob("*.xml"))}
    styles_inf = {p.stem: template_style(p.stem, INF / "charts") for p in sorted((INF / "charts").glob("*.xml"))}
    catalog, specs, errores = [], {}, {}
    for c in charts.CATALOG:
        params = [{"name": p["name"], "label": p["label"], "options": charts.resolve_options(p),
                   "default": "" if charts.default_of(p) is None else str(charts.default_of(p))} for p in c["params"]]
        catalog.append({"id": c["id"], "nombre": c["nombre"], "tema": c["tema"], "fuente": c["fuente"], "params": params})
        combos = itertools.product(*[[str(o[0]) for o in p["options"]] for p in params]) if params else [()]
        specs[c["id"]] = {}
        for combo in combos:
            prm = dict(zip([p["name"] for p in params], combo))
            try:
                spec = charts.build(c["id"], {k: (None if v == "" else v) for k, v in prm.items()})
                spec.pop("actualizado", None)
                specs[c["id"]][key(prm)] = enrich(spec, styles.get(spec.get("template")),
                                                  styles_inf.get(spec.get("template_informe")))
            except Exception as e:  # el gráfico queda con su error visible en la página
                errores.setdefault(c["id"], f"{type(e).__name__}: {e}")
                if "--debug" in sys.argv:
                    traceback.print_exc()
        if not specs[c["id"]]:
            print(f"  ! {c['id']}: {errores.get(c['id'])}")

    manuales = []
    for nombre in ("combustibles", "ormuz", "brent_futuros", "brent_futuros_hist", "wti_futuros_hist", "ipc_forwards",
                   "ipc_forwards_hist", "pib_proyecciones", "fx_proyecciones",
                   "proyeccion_ipc", "bienes_sensibles"):
        inf = manual.info(nombre)
        if inf:
            manuales.append({"dato": nombre, "origen": inf.get("origen"), "actualizado": inf.get("actualizado")})
    bundle = {
        "generado": datetime.datetime.now().isoformat(timespec="minutes"),
        "temas": charts.TEMAS,
        "catalog": catalog,
        "specs": specs,
        "errores": errores,
        "secciones": validar_secciones(specs),
        "manuales": manuales,
        "informe_titulo": titulo_informe(specs),
        # párrafos propuestos para la página de Política Monetaria (data/manual/politica_monetaria.json)
        "informe_pm": manual.load("politica_monetaria", []) or [],
        # informes terminados (data/manual/informes.json): se abren en el editor con "Informes guardados"
        "informes_guardados": manual.load("informes", []) or [],
        "templates": {
            "informe": informe_bundle(),
            "base_pptx": base64.b64encode((TEMPLATES / "valtin_base.pptx").read_bytes()).decode(),
            "charts": {p.stem: p.read_text(encoding="utf-8") for p in sorted((TEMPLATES / "charts").glob("*.xml"))},
            "tables": {p.stem: p.read_text(encoding="utf-8") for p in sorted((TEMPLATES / "tables").glob("*.xml"))},
            "style": style.as_dict(),
            # leyendas nativas de las láminas agrupadas (líneas + texto)
            "leyendas": secciones.LEYENDAS,
            # imágenes fijas de las láminas agrupadas (p.ej. la leyenda de las proyecciones de tipo de cambio)
            "media": {p.stem: "data:image/png;base64," + base64.b64encode(p.read_bytes()).decode()
                      for p in sorted((TEMPLATES / "media").glob("*.png"))},
            # fondo del layout "1 Columna" (render del deck base, en alta resolución: render_fondos.py)
            "preview_bg": "data:image/png;base64," + base64.b64encode((TEMPLATES / "preview_bg.png").read_bytes()).decode(),
        },
    }
    OUT.parent.mkdir(exist_ok=True)
    OUT.write_text(json.dumps(bundle, ensure_ascii=False, separators=(",", ":")), encoding="utf-8")
    n = sum(len(v) for v in specs.values())
    print(f"{OUT.relative_to(ROOT.parent)}: {len(catalog)} gráficos, {n} variantes, {OUT.stat().st_size / 1024:.0f} KB"
          + (f", {len(errores)} con error" if errores else ""))
    single = build_artifact.build()
    print(f"{single.relative_to(ROOT.parent)}: versión de un solo archivo, {single.stat().st_size / 1024:.0f} KB")


if __name__ == "__main__":
    main()
