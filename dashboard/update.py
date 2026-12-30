#!/usr/bin/env python3
"""
Actualiza el dashboard: consulta todas las fuentes públicas, completa los
combustibles con el informe semanal de ENAP y vuelve a exportar la página
(artifact/dist/index.html), lista para republicar el artefacto.

    python3 dashboard/update.py              # todo
    python3 dashboard/update.py --sin-red    # sólo re-exporta con lo ya guardado
    python3 dashboard/update.py --excel "Gráficos 13112026.xlsx"   # además importa datos de Bloomberg

Cada fuente se intenta por separado: si una falla (red, credenciales, API
caída) se informa y se sigue con las demás; los gráficos de esa fuente
quedan con su último dato guardado.

Requisitos: credenciales del BCCh (BCCH_USER / BCCH_PASS o config.local.json)
y, para ENAP, tesseract-ocr con idioma español. FRED (descarga CSV) y Yahoo
Finance no piden credenciales.
"""
import argparse
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))

import export_artifact  # noqa: E402
import importar_excel  # noqa: E402
from charts import actividad, cambiario, energia, fiscal, inflacion, informe_ipc  # noqa: E402
from sources import bcch, enap, ormuz_ais, series, yahoo  # noqa: E402


def fuentes_bcch():
    out = list(fiscal.FUENTES_BCCH) + list(cambiario.FUENTES_BCCH) + list(energia.FUENTES_BCCH) + list(informe_ipc.FUENTES_BCCH)
    out.append((inflacion.S_IPC, "2022-01-01"))
    for y in actividad.anos_disponibles():
        out.append((actividad.eee_id(y), f"{int(y) - 3}-01-01"))
    vistos, unicos = set(), []
    for sid, desde in out:
        if sid not in vistos:
            vistos.add(sid)
            unicos.append((sid, desde))
    return unicos


def paso(nombre, fn, log):
    try:
        r = fn()
        log.append(f"  ok  {nombre}" + (f": {r}" if r else ""))
    except Exception as e:  # una fuente caída no detiene a las demás
        log.append(f"  !!  {nombre}: {type(e).__name__}: {e}")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--sin-red", action="store_true", help="no consulta fuentes; sólo re-exporta")
    ap.add_argument("--excel", action="append", default=[], help="Excel de trabajo con datos de Bloomberg")
    ap.add_argument("--ine-excel", help="Excel del INE informalidad_ciso_tasas.xlsx ya descargado")
    args = ap.parse_args()
    log = []
    if args.ine_excel:
        paso("INE informalidad (Excel local)",
             lambda: max(series.ine_informalidad(archivo=args.ine_excel)["formal"]), log)
    for x in args.excel:
        for line in importar_excel.importar(x):
            log.append(f"  ok  {line}")
    if not args.sin_red:
        for sid, desde in fuentes_bcch():
            paso(f"BCCh {sid}", lambda sid=sid, desde=desde: max(series.bcch(sid, desde=desde, refresh=True)), log)
        paso("BCCh dólar observado (hoy)", lambda: bcch.latest(refresh=True)["fecha"], log)
        if not args.ine_excel:
            paso("INE informalidad (Excel, medición oficial)",
                 lambda: max(series.ine_informalidad(refresh=True)["formal"]), log)
        paso("BIS tipo de cambio real", lambda: max(series.bis_reer(refresh=True, desde="2010-01")["CL"]), log)
        paso("BIS tipo de cambio nominal efectivo diario", lambda: max(series.bis_neer_diario(refresh=True)["CL"]), log)
        paso("FMI WEO (ediciones, PIB Chile)", lambda: max(series.fmi_weo(refresh=True)), log)
        paso("ENAP informe semanal", enap.actualizar, log)
        # respaldo de Bloomberg: tasas del Tesoro de EE.UU. (forward del peso) y futuros de petróleo
        for sid, desde in cambiario.FUENTES_FRED:
            paso(f"FRED {sid}", lambda sid=sid, desde=desde: max(series.fred(sid, desde=desde, refresh=True)), log)
        for nombre in yahoo.RAICES:
            paso(f"Yahoo Finance {nombre}", lambda nombre=nombre: yahoo.actualizar_curvas(nombre), log)
        paso("Yahoo Finance spot de monedas (día en curso)", yahoo.actualizar_spot_fx, log)
        for crudo, sym in yahoo.PRIMER_CONTRATO.items():
            paso(f"Yahoo Finance {crudo} mensual ({sym})", lambda crudo=crudo: yahoo.actualizar_mensual(crudo), log)
        # Ormuz: días posteriores al último dato de Bloomberg (promedio de 3 rastreadores AIS ajustados)
        paso("Ormuz respaldo AIS (hormuz.now, data-tracking, Windward)", ormuz_ais.actualizar, log)
    print("\n".join(log))
    export_artifact.main()


if __name__ == "__main__":
    main()
