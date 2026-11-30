#!/usr/bin/env python3
"""
Carga inicial (o recarga completa) de los datos del dashboard:

  1. historial de catastros CBC desde "1. Actividad.xlsx" (hoja CBC4)
  2. el catastro más reciente desde su PDF (por defecto EIQ_3T2026.pdf)
  3. datos fijos de los proyectos del top 10 (los que no vienen en tabla)
  4. dólar observado al cierre de cada trimestre con catastro (caché local)

Uso:
    python3 dashboard/seed.py [--actividad "1. Actividad.xlsx"] [--pdf EIQ_3T2026.pdf] [--sin-tcn]
"""
import argparse
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))

import store  # noqa: E402
from sources import cbc_history, cbc_pdf  # noqa: E402

REPO = ROOT.parent

# Datos de proyecto que el PDF no publica en tabla (nombre corto, inversión
# total, tipología, origen, etapa): vienen del top 10 ya revisado en el deck.
# "aliases" = nombre tal como aparece (truncado) en los cuadros del PDF.
PROYECTOS_META = [
    ("NUEVA CONCENTRADORA, MINERA ESCONDIDA", 5850, "Concentrador (celdas de flotación, espesador, secador)", "Privada", "Ing. Básica",
     ["NUEVA CONCENTRADORA, OBRAS ELÉCTRICAS, ACTUALIZACIÓN MOVIMIENTO…"]),
    ("CONTINUIDAD OPERACIONAL, MINERA EL ABRA", 7500, "Planta mineral de cobre sulfurado", "Privada", "Ing. Básica",
     ["CONTINUIDAD OPERACIONAL MINERA EL ABRA Y DESARROLLO DE PLANTA CO…"]),
    ("DESARROLLO FUTURO DMH", 2800, "Complejo minero de superficie", "Estatal", "Ing. Detalle", []),
    ("LOS BRONCES INTEGRADO", 3500, "Complejo minero subterráneo", "Privado", "Construcción", []),
    ("PROYECTO SANTO DOMINGO", 2365, "Complejo minero de superficie", "Privado", "Ing. Detalle", []),
    ("CONSTRUCCIÓN LÍNEA 9 METRO S.A.", 2733, "Línea de Metro (infraestructura ferroviaria urbana)", "Estatal", "Construcción", []),
    ("NUEVA CENTINELA", 4020, "Planta mineral de cobre sulfurado", "Privado", "Construcción", []),
    ("PROYECTO MINERO LOBO MARTE", 1500, "Planta de procesos de otros minerales", "Privada", "Ing. Básica", []),
    ("EXTENSIÓN VIDA ÚTIL, LOS PELAMBRES", 2000, "Desarrollo de minas", "Privado", "Ing. Detalle",
     ["EXTENSIÓN VIDA ÚTIL DE MINERA LOS PELAMBRES (EVU)"]),
    ("LINEA DE TRANSMISIÓN HVDC KIMAL - LO AGUIRRE", 1480, "Líneas de transmisión sobre 220V", "Privado", "Construcción",
     ["LÍNEA DE TRANSMISIÓN HVDC KIMAL - LO AGUIRRE"]),
    # estuvo en el top 10 de la versión anterior (2T-26)
    ("MODIFICACIONES OPERACIONALES EN ESCONDIDA", 2351, "Concentrador (celdas de flotación, espesador, secador)", "Privado", "Ing. Detalle", []),
]


def seed_meta():
    meta = store.load("cbc/proyectos_meta.json", {"projects": []})
    known = {p["display"] for p in meta["projects"]}
    for display, total, tip, origen, etapa, aliases in PROYECTOS_META:
        if display in known:
            continue
        meta["projects"].append({
            "display": display, "aliases": aliases, "total": total,
            "tipologia": tip, "origen": origen, "etapa": etapa,
        })
    store.save("cbc/proyectos_meta.json", meta)
    return meta


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--actividad", default=str(REPO / "1. Actividad.xlsx"))
    ap.add_argument("--pdf", action="append", default=None, help="PDF(s) de catastro CBC a cargar")
    ap.add_argument("--sin-tcn", action="store_true", help="no consultar el Banco Central")
    args = ap.parse_args()

    vintages = cbc_history.import_cbc4(args.actividad)
    print(f"CBC4: {len(vintages)} catastros ({min(vintages, key=store.vintage_key)} a {max(vintages, key=store.vintage_key)})")

    for pdf in args.pdf or [str(REPO / "EIQ_3T2026.pdf")]:
        rep = cbc_pdf.parse_report(pdf)
        entry = {k: rep[k] for k in ("fecha_corte", "years", "sectors", "total", "quinquenio", "sector_quinquenio", "projects")}
        entry["source"] = Path(pdf).name
        vintages[rep["vintage"]] = entry
        print(f"PDF:  {rep['vintage']} quinquenio {rep['quinquenio']:,} · {len(rep['projects'])} proyectos")

    store.save("cbc/vintages.json", vintages)
    seed_meta()

    if not args.sin_tcn:
        from sources import bcch
        for v in sorted(vintages, key=store.vintage_key):
            r = bcch.on_or_before(vintages[v]["fecha_corte"])
            print(f"TCN  {v} cierre {vintages[v]['fecha_corte']} -> {r['valor']} ({r['fecha']})")
        print("TCN hoy", bcch.latest(refresh=True))


if __name__ == "__main__":
    main()
