"""
Actividad: proyecciones de crecimiento del PIB de un año, por institución y
por fecha de la proyección.

  EEE        BCCh, Encuesta de Expectativas Económicas: F089.PIB.V12.<año>.M
  Bloomberg  consenso Bloomberg (manual: hoja "PIB <año>")
  FMI        WEO abril/octubre y Article IV de julio (manual)
  BCCh       punto medio del rango del IPoM (manual)
"""
import datetime

import manual
from charts.util import d, mes_label, r
from sources import series

INSTITUCIONES = ["EEE", "Bloomberg", "FMI", "BCCh"]
AZULES = ["C9D3F5", "A5B6EE", "7F95E3", "4F6BD6", "2547C4", "0737AC"]  # de la más antigua a la más nueva
ROJO = "C00000"


def eee_id(year):
    return f"F089.PIB.V12.{int(year)}.M"


def anos_disponibles():
    return sorted((manual.load("pib_proyecciones", {}) or {}).keys())


def proyecciones(ano=None, n_fechas=7):
    hoy = datetime.date.today()
    ano = str(ano or hoy.year + 1)
    man = (manual.load("pib_proyecciones", {}) or {}).get(ano, {})
    try:
        eee = {d(k).replace(day=1): v for k, v in series.bcch(eee_id(ano)).items()}
    except series.SourceError:
        eee = {}
    meses = sorted(set(eee) | {d(k) for k in man})
    if not meses:
        raise RuntimeError(f"No hay proyecciones de PIB {ano}.")
    ultimo = meses[-1]
    # fechas: los meses de abril, julio y octubre (cuando publican FMI e IPoM) y el último disponible
    fechas = [m for m in meses if m.month in (4, 7, 10) and m != ultimo][-(int(n_fechas) - 1):] + [ultimo]

    def valor(inst, m):
        if inst == "EEE":
            return eee.get(m)
        return (man.get(m.isoformat()) or {}).get(inst)

    colores = AZULES[-(len(fechas) - 1):] + [ROJO] if len(fechas) > 1 else [ROJO]
    return {
        "kind": "chart", "chart_type": "bar", "template": "pib_proyecciones",
        "title": f"Crecimiento del PIB en {ano}", "subtitle": "(var. %)",
        "slide_title": "Proyecciones de crecimiento",
        "source": "Fuente: WEO abril y octubre de cada año (Article IV en julio), IPoM BCCh, Bloomberg, EEE BCCh.",
        "categories": INSTITUCIONES,
        "series": [{"name": mes_label(m), "values": [r(valor(i, m), 2) for i in INSTITUCIONES], "color": c}
                   for m, c in zip(fechas, colores)],
        "number_format": "0.0", "as_of": mes_label(ultimo), "params": {"ano": int(ano)},
    }
