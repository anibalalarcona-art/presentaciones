"""
Energía y commodities.

  Combustibles  precios mayoristas semanales (gasolina 93, 97, diésel; $/lt).
                Nivel tomado de los Excel de trabajo y extendido cada semana con
                la variación que publica ENAP los miércoles (sources/enap.py).
  Brent y WTI   histórico: cierre de mes del primer contrato, como la hoja "Oil" de
                los Excel de trabajo (BDH de CO1 Comdty, Per=M, Quote=C), solo
                meses terminados (hasta el mes anterior al en curso). Brent: CO1
                de Bloomberg (hoja "Brent") y, después de su último mes, BZ=F de
                Yahoo Finance; WTI: CL=F de Yahoo Finance. Sin ninguno, el
                promedio mensual del BCCh (F019.PPB.PRE.41AB.M / 41B.M).
                Futuros: curva del día (hoja "Brent"), historia diaria (hojas CO y
                CL) y, sin Bloomberg, contratos BZ / CL de NYMEX (Yahoo Finance).
  Ormuz         buques que cruzan el Estrecho de Ormuz (Bloomberg, manual,
                hoja "Hormuz": TRHECCCD / TRHWCCCD Index).
"""
import datetime

import manual
from charts import curvas as cv
from charts.util import add_months, axis_bounds, d, dia_mes, fecha_txt, mes_label, r
from sources import series, yahoo

S_BRENT = "F019.PPB.PRE.41AB.M"
S_WTI = "F019.PPB.PRE.41B.M"
FUENTES_BCCH = [(S_BRENT, "2015-01-01"), (S_WTI, "2015-01-01")]


def combustibles(desde="inicio_ano"):
    datos = manual.load("combustibles", {}) or {}
    if not datos:
        raise RuntimeError("No hay precios de combustibles cargados.")
    fechas = sorted(d(k) for k in datos)
    ultimo = fechas[-1]
    inicio = datetime.date(ultimo.year, 1, 1) if desde == "inicio_ano" else add_months(ultimo.replace(day=1), -int(str(desde).rstrip("m")))
    sel = [f for f in fechas if f >= inicio]
    if len(sel) < 8:  # comienzo de año: se muestran al menos 12 meses
        sel = [f for f in fechas if f >= add_months(ultimo.replace(day=1), -12)]
    info = manual.info("combustibles")
    return {
        "kind": "chart", "chart_type": "line", "template": "combustibles",
        "title": "Precio mayorista de combustibles ($/lt)", "subtitle": "",
        "slide_title": "Gasolinas",
        "source": f"Precios vigentes desde cada jueves (informe semanal de ENAP), al {fecha_txt(ultimo)}. Fuente: ENAP.",
        "cat_type": "date", "categories": [f.isoformat() for f in sel],
        "series": [{"name": n, "values": [r(datos[f.isoformat()][i], 1) for f in sel]}
                   for i, n in enumerate(["Gasolina 93 ($/lt)", "Gasolina 97 ($/lt)", "Diésel ($/lt)"])],
        "number_format": "#,##0.0", "as_of": fecha_txt(ultimo),
        "params": {"desde": desde}, "origen": info.get("origen", ""),
        "axis": axis_bounds(*[[datos[f.isoformat()][i] for f in sel] for i in range(3)]),
    }


def _petroleo(crudo, desde, comparar):
    """Histórico mensual y curvas de futuros (la última y dos de comparación)."""
    # como la hoja "Oil": cierre de mes del primer contrato, solo meses terminados
    en_curso = datetime.date.today().replace(day=1)
    if crudo == "brent":
        nombre, titulo, lamina = "Brent", "Precio petróleo Brent y futuros (US$/bbl)", "Futuros petróleo"
        bbg = manual.load("brent_historico", {}) or {}
        yh = yahoo.mensual("brent")
        hist = {d(k): v for k, v in bbg.items()}
        extra = {d(k): v for k, v in yh.items() if (not bbg or k > max(bbg)) and d(k) < en_curso}
        hist.update(extra)
        origen = ("Bloomberg, CO1" + (f"; desde {mes_label(min(extra))}, Yahoo Finance BZ=F" if extra else "")) if bbg else "Yahoo Finance, BZ=F"
    else:
        nombre, titulo, lamina = "WTI", "Precio petróleo WTI y futuros (US$/bbl)", "Futuros petróleo WTI"
        hist, origen = {d(k): v for k, v in yahoo.mensual("wti").items()}, "Yahoo Finance, CL=F"
    hist = {m: v for m, v in hist.items() if m < en_curso and v is not None}
    tipo = "cierre"
    fuente_hist = f"{nombre}: cierre de mes ({origen})"
    if not hist:
        # sin cierres: promedio mensual del BCCh
        prom = series.bcch(S_BRENT if crudo == "brent" else S_WTI)
        hist = {d(k).replace(day=1): v for k, v in prom.items() if d(k).replace(day=1) < en_curso}
        tipo, fuente_hist = "promedio", f"{nombre}: promedio mensual (BCCh)"
    curvas = cv.todas(f"{crudo}_futuros", prefiere_suelta=False)
    # la referencia del Brent (27-feb) sirve también para el WTI
    fechas = cv.elegir(curvas, comparar, cv.referencia("brent_futuros"))
    fin = max([max(d(k) for k in curvas[f]) for f in fechas] + [max(hist)])
    meses, m = [], d(f"{desde}-01")
    while m <= fin:
        meses.append(m)
        m = add_months(m, 1)
    sers = [{"name": nombre, "values": [r(hist.get(m), 2) for m in meses]}]
    for f in fechas:
        c = {d(k): v for k, v in curvas[f].items()}
        # enlace: la curva parte del último dato mensual anterior al mes de la curva
        # (como en la hoja "Oil"); los contratos quedan en su mes de entrega y, entre
        # el enlace y el primer contrato, la línea es continua (dispBlanksAs "span")
        previos = [m for m in hist if m < d(f).replace(day=1) and hist[m] is not None]
        if previos and c and max(previos) < min(c):
            c[max(previos)] = hist[max(previos)]
        sers.append({"name": cv.etiqueta(f, fechas[0]), "values": [r(c.get(m), 2) for m in meses]})
    return {
        "kind": "chart", "chart_type": "line", "template": "brent_futuros",
        "title": titulo, "subtitle": "", "slide_title": lamina,
        "source": f"{fuente_hist}. {_fuente_futuros(f'{crudo}_futuros', fechas)}" if fechas else f"{fuente_hist}.",
        "cat_type": "date", "categories": [m.isoformat() for m in meses], "series": sers,
        "number_format": "0.0", "crudo": nombre, "historico": tipo, "unir_vacios": True,
        "as_of": f"{nombre} {mes_label(max(hist))}" + (f", futuros {dia_mes(fechas[0])}" if fechas else ""),
        "params": {"desde": desde, "comparar": comparar},
    }


def _fuente_futuros(nombre, fechas):
    """'Futuros: Bloomberg, al 4-dic.' o, si alguna curva es de Yahoo, de qué fuente es cada una."""
    orig = [cv.origen(nombre, f) for f in fechas]
    if all(o == "Bloomberg" for o in orig):
        return f"Futuros: Bloomberg, al {fecha_txt(fechas[0])}."
    if all(o == orig[0] for o in orig):
        return f"Futuros: {orig[0]}, al {fecha_txt(fechas[0])}."
    otras = sorted(set(orig[1:]) - {orig[0]})
    return f"Futuros: {orig[0]}, al {fecha_txt(fechas[0])}; curvas de comparación: {', '.join(otras)}."


def brent(desde="2018-01", comparar="1m_ref"):
    return _petroleo("brent", desde, comparar)


def wti(desde="2018-01", comparar="1m_ref"):
    return _petroleo("wti", desde, comparar)


def ormuz(dias=180):
    datos = manual.load("ormuz", {}) or {}
    if not datos:
        raise RuntimeError("No hay datos del Estrecho de Ormuz cargados.")
    fechas = sorted(d(k) for k in datos)
    ultimo = fechas[-1]
    sel = [f for f in fechas if f > ultimo - datetime.timedelta(days=int(dias))]
    eo = [datos[f.isoformat()][0] for f in sel]
    oe = [datos[f.isoformat()][1] for f in sel]
    return {
        "kind": "chart", "chart_type": "combo", "template": "ormuz",
        "title": "Número de buques comerciales que atraviesan el Estrecho de Ormuz", "subtitle": "(media 7 días)",
        "slide_title": "Estrecho de Ormuz", "source": f"Fuente: Bloomberg, al {fecha_txt(ultimo)}.",
        "cat_type": "date", "categories": [f.isoformat() for f in sel],
        "series": [{"name": "Este a Oeste", "values": eo, "type": "bar"},
                   {"name": "Oeste a Este", "values": oe, "type": "bar"},
                   {"name": "Total", "values": [a + b for a, b in zip(eo, oe)], "type": "line"}],
        "number_format": "0", "stacked": True, "as_of": fecha_txt(ultimo), "params": {"dias": int(dias)},
    }
