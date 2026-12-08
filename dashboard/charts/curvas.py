"""
Curvas por fecha de dato (forwards de IPC, futuros de Brent y WTI) y la
elección de las curvas que se comparan en un gráfico.

Hay tres orígenes:
  - curvas sueltas, de una fecha (hojas "IPC forwards", "Brent", "Gráfico fwr",
    "Oil"): data/manual/<nombre>.json;
  - historia diaria (hojas MINF, CO, CL de la planilla de Bloomberg):
    data/manual/<nombre>_hist.json;
  - sin Bloomberg, futuros de Brent y WTI de Yahoo Finance (NYMEX, sources/yahoo.py):
    data/series/yahoo/<nombre>.json. Para una misma fecha manda Bloomberg.

Para una misma fecha manda la curva suelta en los forwards de IPC (es la que
usó el informe) y la de la historia en los futuros (sus meses de contrato
siguen el calendario de vencimientos, ver importar_excel.py).
"""
import calendar
import datetime

import manual
from charts.util import d, dia_mes
from sources import yahoo


ORIGEN_YAHOO = "Yahoo Finance (NYMEX)"


def todas(nombre, prefiere_suelta):
    sueltas = manual.load(nombre, {}) or {}
    hist = manual.load(f"{nombre}_hist", {}) or {}
    out = dict(yahoo.curvas(nombre)) if nombre in yahoo.RAICES else {}
    out.update(hist)
    for f, c in sueltas.items():
        if prefiere_suelta or f not in out:
            out[f] = c
    return dict(sorted(out.items()))


def origen(nombre, fecha):
    """'Bloomberg' o la fuente pública de la curva de esa fecha."""
    if fecha in (manual.load(nombre, {}) or {}) or fecha in (manual.load(f"{nombre}_hist", {}) or {}):
        return "Bloomberg"
    return ORIGEN_YAHOO if nombre in yahoo.RAICES and fecha in yahoo.curvas(nombre) else "Bloomberg"


def referencia(nombre):
    """La curva de referencia: la más antigua guardada como curva suelta (p.ej. 27-feb,
    antes del cierre de Ormuz)."""
    sueltas = manual.load(nombre, {}) or {}
    return min(sueltas) if sueltas else None


def opciones(nombre):
    ref = referencia(nombre)
    return [["1m_ref", f"Hace 1 mes y {dia_mes(ref)}" if ref else "Hace 1 mes y la más antigua"],
            ["1m_3m", "Hace 1 y 3 meses"], ["1m_6m", "Hace 1 y 6 meses"],
            ["1m_12m", "Hace 1 y 12 meses"], ["1m_ini", "Hace 1 mes e inicio de año"]]


def _meses_antes(day, n):
    m = day.month - 1 - n
    y, m = day.year + m // 12, m % 12 + 1
    return datetime.date(y, m, min(day.day, calendar.monthrange(y, m)[1]))


def elegir(fechas, comparar="1m_ref", ref=None):
    """[última, comparación 1, comparación 2] (fechas iso), sin repetir."""
    fechas = sorted(fechas)
    if not fechas:
        return []
    ult = d(fechas[-1])

    def en_o_antes(t):
        previas = [f for f in fechas if d(f) <= t]
        return previas[-1] if previas else None

    out = [fechas[-1]]
    for x in str(comparar).split("_"):
        if x.endswith("m") and x[:-1].isdigit():
            f = en_o_antes(_meses_antes(ult, int(x[:-1])))
        elif x == "ini":
            f = en_o_antes(datetime.date(ult.year - 1, 12, 31))
        elif x == "ref":
            f = en_o_antes(d(ref)) if ref else fechas[0]
        else:
            f = None
        if f and f not in out:
            out.append(f)
    return out


def etiqueta(f, ultima):
    """'4-dic'; con el año si la curva es de otro año que la última ('4-dic-25')."""
    return dia_mes(f) if d(f).year == d(ultima).year else f"{dia_mes(f)}-{d(f).year % 100:02d}"
