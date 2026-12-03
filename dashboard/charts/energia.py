"""
Energía y commodities.

  Combustibles  precios mayoristas semanales (gasolina 93, 97, diésel; $/lt).
                Nivel tomado de los Excel de trabajo y extendido cada semana con
                la variación que publica ENAP los miércoles (sources/enap.py).
  Brent         histórico: BCCh F019.PPB.PRE.41AB.M (promedio mensual, US$/bbl);
                futuros: curvas de Bloomberg (manual, hoja "Oil").
  Ormuz         buques que cruzan el Estrecho de Ormuz (Bloomberg, manual,
                hoja "Hormuz": TRHECCCD / TRHWCCCD Index).
"""
import datetime

import manual
from charts.util import add_months, axis_bounds, d, dia_mes, fecha_txt, mes_label, r
from sources import series

S_BRENT = "F019.PPB.PRE.41AB.M"
FUENTES_BCCH = [(S_BRENT, "2015-01-01")]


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
        "slide_title": "Gasolinas", "source": "Fuente: ENAP.",
        "cat_type": "date", "categories": [f.isoformat() for f in sel],
        "series": [{"name": n, "values": [r(datos[f.isoformat()][i], 1) for f in sel]}
                   for i, n in enumerate(["Gasolina 93 ($/lt)", "Gasolina 97 ($/lt)", "Diésel ($/lt)"])],
        "number_format": "#,##0.0", "as_of": fecha_txt(ultimo),
        "params": {"desde": desde}, "origen": info.get("origen", ""),
        "axis": axis_bounds(*[[datos[f.isoformat()][i] for f in sel] for i in range(3)]),
    }


def _curvas_brent():
    curvas = manual.load("brent_futuros", {}) or {}
    fechas = sorted(curvas)
    if not fechas:
        return curvas, []
    ultima = fechas[-1]
    mes_antes = [f for f in fechas if f < ultima and (d(ultima) - d(f)).days >= 25]
    elegidas = []
    for f in [ultima] + ([mes_antes[-1]] if mes_antes else []) + [fechas[0]]:
        if f not in elegidas:
            elegidas.append(f)
    return curvas, elegidas[:3]


def brent(desde="2018-01"):
    # histórico: cierre de mes de Bloomberg (CO1 Comdty) si está cargado; si no, promedio mensual del BCCh
    bbg = manual.load("brent_historico", {}) or {}
    if bbg:
        hist, fuente_hist = {d(k): v for k, v in bbg.items()}, "Brent: cierre de mes (Bloomberg, CO1)"
    else:
        hist, fuente_hist = {d(k).replace(day=1): v for k, v in series.bcch(S_BRENT).items()}, "Brent: promedio mensual (BCCh)"
    curvas, fechas = _curvas_brent()
    fin = max([max(d(k) for k in curvas[f]) for f in fechas] + [max(hist)])
    meses, m = [], d(f"{desde}-01")
    while m <= fin:
        meses.append(m)
        m = add_months(m, 1)
    sers = [{"name": "Brent", "values": [r(hist.get(m), 2) for m in meses]}]
    for f in fechas:
        c = {d(k): v for k, v in curvas[f].items()}
        sers.append({"name": dia_mes(f), "values": [r(c.get(m), 2) for m in meses]})
    return {
        "kind": "chart", "chart_type": "line", "template": "brent_futuros",
        "title": "Precio petróleo Brent y futuros (US$/bbl)", "subtitle": "",
        "slide_title": "Futuros petróleo",
        "source": f"{fuente_hist}. Futuros: Bloomberg, al {fecha_txt(fechas[0])}." if fechas else f"{fuente_hist}.",
        "cat_type": "date", "categories": [m.isoformat() for m in meses], "series": sers,
        "number_format": "0.0", "as_of": f"Brent {mes_label(max(hist))}" + (f", futuros {dia_mes(fechas[0])}" if fechas else ""),
    }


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
