"""
Actividad: proyecciones de crecimiento del PIB de un año, por institución y
por fecha de la proyección.

  EEE        BCCh, Encuesta de Expectativas Económicas: F089.PIB.V12.<año>.M
  Bloomberg  consenso Bloomberg (manual: hoja "PIB <año>")
  FMI        WEO (abril y octubre; a veces enero y julio) (manual)
  BCCh       punto medio del rango del IPoM (manual)
"""
import datetime
import math

import manual
from charts.util import axis_bounds, d, mes_label, r
from sources import series

INSTITUCIONES = ["EEE", "Bloomberg", "FMI", "BCCh"]
# de la más antigua a la más nueva (la última fecha va en rojo)
AZULES = ["C7D2F4", "AABBEE", "8DA3E7", "6F8BE0", "4F6FD6", "2A4EC4", "0737AC"]
ROJO = "C00000"
MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre",
         "octubre", "noviembre", "diciembre"]


def eee_id(year):
    return f"F089.PIB.V12.{int(year)}.M"


def anos_disponibles():
    return sorted((manual.load("pib_proyecciones", {}) or {}).keys())


def opciones_desde():
    y = datetime.date.today().year + 1
    return [[str(y - 2), f"Desde {y - 2}"], [str(y - 1), f"Desde {y - 1}"]]


def _fin_trim(m):
    """Mes de cierre del trimestre de m (1 de marzo, junio, septiembre o diciembre)."""
    return datetime.date(m.year, ((m.month - 1) // 3 + 1) * 3, 1)


def _eje(filas):
    """Eje desde 0 (barras), cada 0,5, con holgura arriba para los rótulos."""
    vals = [v for f in filas for v in f if v is not None]
    if min(vals) < 0:
        return axis_bounds(*filas)
    tope = math.ceil((max(vals) + 0.25) / 0.5) * 0.5
    return {"min": 0, "max": tope, "major": 0.5, "decimals": 1, "format": "#,##0.0"}


def proyecciones(ano=None, desde=None):
    """Proyecciones de crecimiento del PIB de `ano` por institución, en los cierres de
    trimestre (mar, jun, sep, dic) desde `desde` hasta el trimestre en curso.
    EEE y Bloomberg: dato del mes de cierre (o el último del trimestre, con nota).
    BCCh: punto medio del rango del IPoM (mar/jun/sep/dic; si el del trimestre aún
    no sale, el anterior, con nota). FMI: el WEO de ene/abr/jul/oct va en el cierre
    del trimestre siguiente a su publicación (mar/jun/sep/dic), con nota de su fecha."""
    hoy = datetime.date.today()
    ano = str(ano or hoy.year + 1)
    desde = int(desde or int(ano) - 2)
    man = {d(k): v for k, v in ((manual.load("pib_proyecciones", {}) or {}).get(ano, {})).items()}
    try:
        eee = {d(k).replace(day=1): v for k, v in series.bcch(eee_id(ano)).items()}
    except series.SourceError:
        eee = {}
    mensual = {"EEE": eee, "Bloomberg": {m: v["Bloomberg"] for m, v in man.items() if v.get("Bloomberg") is not None}}
    ipom = {m: v["BCCh"] for m, v in man.items() if v.get("BCCh") is not None}
    # el WEO se guarda en su mes de publicación (ene/abr/jul/oct) y va al cierre del trimestre siguiente
    weo = {m: v["FMI"] for m, v in man.items() if v.get("FMI") is not None}
    fmi = {datetime.date(m.year, m.month + 2, 1) if m.month <= 10 else m: (v, m) for m, v in weo.items()}
    todos = set(eee) | set(man)
    if not todos:
        raise RuntimeError(f"No hay proyecciones de PIB {ano}.")
    ultimo = _fin_trim(max(todos))
    fechas, m = [], datetime.date(desde, 3, 1)
    while m <= ultimo:
        fechas.append(m)
        m = datetime.date(m.year + (m.month == 12), m.month % 12 + 3, 1)
    notas = {}

    def valor(inst, m):
        if inst == "FMI":
            v = fmi.get(m)
            return v[0] if v else None
        if inst == "BCCh":
            if m in ipom:
                return ipom[m]
            if m == ultimo:  # el IPoM del trimestre aún no sale: el anterior, con nota
                prev = [k for k in ipom if k < m and k.month in (3, 6, 9, 12)]
                if prev:
                    k = max(prev)
                    notas["BCCh"] = f"en {mes_label(m)}, IPoM de {MESES[k.month - 1]}"
                    return ipom[k]
            return None
        obs = mensual[inst]
        if m in obs:
            return obs[m]
        if m == ultimo:  # el dato del mes de cierre aún no sale: el último del trimestre, con nota
            dentro = [k for k in obs if _fin_trim(k) == m]
            if dentro:
                k = max(dentro)
                notas[inst] = f"en {mes_label(m)}, {'encuesta' if inst == 'EEE' else 'dato'} de {MESES[k.month - 1]}"
                return obs[k]
        return None

    filas = [[r(valor(i, m), 2) for i in INSTITUCIONES] for m in fechas]
    usados = [(fmi[m][1], m) for m in fechas if m in fmi]
    nota_fmi = ("FMI: WEO de " + ", ".join(f"{mes_label(w)} (en {mes_label(m)})" for w, m in reversed(usados)) + ". ") if usados else ""
    nota_bcch = "BCCh: punto medio del rango del IPoM" + (f" ({notas['BCCh']})" if "BCCh" in notas else "") + ". "
    extra = "".join(f"{i}: {notas[i]}. " for i in ("EEE", "Bloomberg") if i in notas)
    colores = AZULES[-(len(fechas) - 1):] + [ROJO] if len(fechas) > 1 else [ROJO]
    return {
        "kind": "chart", "chart_type": "bar", "template": "pib_proyecciones",
        "title": f"Crecimiento del PIB en {ano}", "subtitle": "(var. %)",
        "slide_title": "Proyecciones de crecimiento",
        "source": f"{nota_fmi}{nota_bcch}{extra}Fuente: FMI (WEO), BCCh (IPoM y EEE), Bloomberg.",
        "categories": INSTITUCIONES,
        "series": [{"name": mes_label(m), "values": f, "color": c} for m, f, c in zip(fechas, filas, colores)],
        "number_format": "0.0", "as_of": mes_label(ultimo), "params": {"ano": int(ano), "desde": str(desde)},
        "axis": _eje(filas),
        "notas_ultimo": notas, "ultima_destacada": True,
    }
