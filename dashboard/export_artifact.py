"""
Exporta el dashboard a la versión "artefacto" de Claude (dashboard/artifact/).

El artefacto es una página estática: no corre Python ni consulta fuentes. Este
script calcula aquí, con los mismos builders del dashboard local, todos los
gráficos para todas las combinaciones de parámetros que ofrece la página, y
los deja en artifact/bundle.json junto con las plantillas Valtin (deck base,
formatos de gráficos y tabla). La página arma el .pptx en el navegador.

Uso:
    python3 dashboard/export_artifact.py [--refresh-tcn]

Después se vuelve a publicar el artefacto: artifact/dist/index.html (un solo archivo).
"""
import argparse
import base64
import datetime
import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))

import build_artifact  # noqa: E402
import charts  # noqa: E402
import store  # noqa: E402
import style  # noqa: E402
from charts import cbc  # noqa: E402
from sources import bcch  # noqa: E402

OUT = ROOT / "artifact" / "bundle.json"
TEMPLATES = ROOT / "templates"

# Valores que la página ofrece en cada selector
REVISION_DESDE_MIN = (2020, 1)
TOP_N = list(range(5, 16))
TOTAL_TRIMESTRES = ["", "1", "2", "3", "4"]
TOTAL_BASES = ["cierre", "hoy"]
TOTAL_DESDE = list(range(2012, 2023))


def key(params):
    """Clave estable de una combinación de parámetros (la misma que usa app.js)."""
    return "|".join(f"{k}={'' if params[k] is None else params[k]}" for k in sorted(params))


def specs_for(chart_id, combos):
    out = {}
    for params in combos:
        build_params = {k: (int(v) if k in ("n", "desde_anio", "trimestre") and v not in (None, "") else v)
                        for k, v in params.items()}
        spec = charts.build(chart_id, build_params)
        spec.pop("actualizado", None)
        out[key(params)] = spec
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--refresh-tcn", action="store_true", help="consulta el dólar observado más reciente al BCCh")
    args = ap.parse_args()

    if args.refresh_tcn:
        bcch.latest(refresh=True)

    vs = store.vintages()
    last = store.latest_vintage(vs)
    vintage_opts = [v for v in sorted(vs, key=store.vintage_key) if store.vintage_key(v) >= REVISION_DESDE_MIN]

    catalog = charts.catalog_public()
    for c in catalog:
        for p in c["params"]:
            if p["name"] == "desde":
                p["type"], p["options"] = "select", [[v, v] for v in reversed(vintage_opts)]
            elif p["name"] == "n":
                p["type"], p["options"] = "select", TOP_N
            elif p["name"] == "desde_anio":
                p["type"], p["options"] = "select", TOTAL_DESDE

    specs = {
        "cbc_revision_sectores": specs_for("cbc_revision_sectores", [{"desde": v} for v in vintage_opts]),
        "cbc_top10": specs_for("cbc_top10", [{"n": n} for n in TOP_N]),
        "cbc_total_3t": specs_for("cbc_total_3t", [
            {"trimestre": q, "base": b, "desde_anio": y}
            for q in TOTAL_TRIMESTRES for b in TOTAL_BASES for y in TOTAL_DESDE]),
        "cbc_sectores_pie": specs_for("cbc_sectores_pie", [{}]),
    }

    tcn_hoy = bcch.latest()
    tcn_cierre = bcch.on_or_before(vs[last]["fecha_corte"])
    e = vs[last]
    bundle = {
        "generado": datetime.datetime.now().isoformat(timespec="minutes"),
        "estado": {
            "catastro": cbc.short_vintage(last),
            "fecha_corte": e.get("fecha_corte"),
            "fuente_catastro": e.get("fuente", ""),
            "tcn_hoy": tcn_hoy,
            "tcn_cierre": tcn_cierre,
            "faltan_datos_proyecto": specs["cbc_top10"][key({"n": 10})].get("missing_meta", []),
        },
        "catalog": catalog,
        "specs": specs,
        "templates": {
            "base_pptx": base64.b64encode((TEMPLATES / "valtin_base.pptx").read_bytes()).decode(),
            "charts": {p.stem: p.read_text(encoding="utf-8") for p in sorted((TEMPLATES / "charts").glob("*.xml"))},
            "tables": {p.stem: p.read_text(encoding="utf-8") for p in sorted((TEMPLATES / "tables").glob("*.xml"))},
            "style": style.as_dict(),
        },
    }
    OUT.parent.mkdir(exist_ok=True)
    OUT.write_text(json.dumps(bundle, ensure_ascii=False, separators=(",", ":")), encoding="utf-8")
    n = sum(len(v) for v in specs.values())
    print(f"{OUT.relative_to(ROOT.parent)}: {n} gráficos, {OUT.stat().st_size / 1024:.0f} KB "
          f"(catastro {bundle['estado']['catastro']}, TCN hoy {tcn_hoy['fecha']} ${tcn_hoy['valor']})")
    single = build_artifact.build()
    print(f"{single.relative_to(ROOT.parent)}: versión de un solo archivo, {single.stat().st_size / 1024:.0f} KB")


if __name__ == "__main__":
    main()
