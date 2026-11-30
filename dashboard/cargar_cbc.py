#!/usr/bin/env python3
"""
Carga un Reporte Trimestral Quinquenio de la CBC (PDF) al historial de
catastros, y lista los proyectos del top 15 a los que les faltan datos
(nombre corto, inversión total, tipología, origen, etapa), que el PDF no
publica en tabla y se completan en data/cbc/proyectos_meta.json.

    python3 dashboard/cargar_cbc.py EIQ_4T2026.pdf
    python3 dashboard/update.py --sin-red      # y re-exportar la página
"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import store  # noqa: E402
from charts import cbc  # noqa: E402
from sources import bcch, cbc_pdf  # noqa: E402


def cargar(pdf):
    rep = cbc_pdf.parse_report(str(pdf))
    vs = store.vintages()
    reemplazado = rep["vintage"] in vs
    entry = {k: rep[k] for k in ("fecha_corte", "years", "sectors", "total", "quinquenio", "sector_quinquenio", "projects")}
    entry["source"] = Path(pdf).name
    vs[rep["vintage"]] = entry
    store.save("cbc/vintages.json", vs)
    print(f"{'Reemplazado' if reemplazado else 'Agregado'} catastro {rep['vintage']}: quinquenio USD {rep['quinquenio']:,.0f} MM, "
          f"{len(rep['projects'])} proyectos.")
    try:
        bcch.on_or_before(rep["fecha_corte"], refresh=True)
    except bcch.TcnError as e:
        print("  aviso:", e)
    meta = store.load("cbc/proyectos_meta.json", {"projects": []})["projects"]
    top = sorted(rep["projects"], key=lambda p: -p["quinquenio"])[:15]
    faltan = [p for p in top if not ((m := cbc.match_meta(p["name_pdf"], meta)) and all(m.get(k) for k in ("total", "tipologia", "origen", "etapa")))]
    for p in faltan:
        print(f"  falta en proyectos_meta.json: {p['name_pdf']} ({p['sector']}, quinquenio {p['quinquenio']:,.0f})")


if __name__ == "__main__":
    for f in sys.argv[1:]:
        cargar(f)
