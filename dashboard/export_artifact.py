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
    return c.get("val") if c is not None else None


def template_style(tid):
    root = etree.parse(str(TEMPLATES / "charts" / f"{tid}.xml")).getroot()
    sers = []
    for ser in root.iter(f"{{{NS['c']}}}ser"):
        group = etree.QName(ser.getparent()).localname.replace("Chart", "")
        sp = ser.find("c:spPr", NS)
        ln = sp.find("a:ln", NS) if sp is not None else None
        st = {"type": {"bar": "bar", "line": "line", "area": "area", "pie": "pie"}.get(group, "line")}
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
        bd = ser.getparent().find("c:barDir", NS)
        if bd is not None and bd.get("val") == "bar":
            st["horizontal"] = True
        sers.append(st)
    return sers


def enrich(spec, styles):
    if spec.get("kind") != "chart" or not styles:
        return spec
    for j, s in enumerate(spec["series"]):
        # sólo para la vista previa: el PowerPoint usa el formato de la plantilla
        # (un "color" en la serie lo pisaría, p.ej. perdiendo el gris del abanico)
        s["view"] = dict(styles[min(j, len(styles) - 1)])
    return spec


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
                specs[c["id"]][key(prm)] = enrich(spec, styles.get(spec.get("template")))
            except Exception as e:  # el gráfico queda con su error visible en la página
                errores.setdefault(c["id"], f"{type(e).__name__}: {e}")
                if "--debug" in sys.argv:
                    traceback.print_exc()
        if not specs[c["id"]]:
            print(f"  ! {c['id']}: {errores.get(c['id'])}")

    manuales = []
    for nombre in ("combustibles", "ormuz", "brent_futuros", "ipc_forwards", "pib_proyecciones", "fx_proyecciones"):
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
        "templates": {
            "base_pptx": base64.b64encode((TEMPLATES / "valtin_base.pptx").read_bytes()).decode(),
            "charts": {p.stem: p.read_text(encoding="utf-8") for p in sorted((TEMPLATES / "charts").glob("*.xml"))},
            "tables": {p.stem: p.read_text(encoding="utf-8") for p in sorted((TEMPLATES / "tables").glob("*.xml"))},
            "style": style.as_dict(),
            # imágenes fijas de las láminas agrupadas (p.ej. la leyenda de las proyecciones de tipo de cambio)
            "media": {p.stem: "data:image/png;base64," + base64.b64encode(p.read_bytes()).decode()
                      for p in sorted((TEMPLATES / "media").glob("*.png"))},
            # fondo del layout "1 Columna" (render del deck base) para la vista previa de las láminas
            "preview_bg": "data:image/jpeg;base64," + base64.b64encode((TEMPLATES / "preview_bg.jpg").read_bytes()).decode(),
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
