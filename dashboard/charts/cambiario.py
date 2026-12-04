"""
Tipo de cambio.

Paridades diarias: Bloomberg (hoja "Gráficos" / "FX diario": CLP ... DXY
Curncy, cierre diario) cuando están cargadas; después de su último día se
extienden con la variación diaria del BCCh. Sin Bloomberg:
BCCh (F072.<MON>.USD.N.O.D = unidades de moneda por
dólar; Chile: dólar observado F073.TCO.PRE.Z.D). Euro y libra se expresan
como dólares por unidad (EURUSD, GBPUSD), como en Bloomberg. El DXY se
calcula con su fórmula oficial (ICE) a partir de las paridades del BCCh:
  DXY = 50.14348112 * EURUSD^-0.576 * USDJPY^0.136 * GBPUSD^-0.119
        * USDCAD^0.091 * USDSEK^0.042 * USDCHF^0.036

Proyecciones (forward y mediana Bloomberg): manual, hoja "Resumen".
TCR: BIS (WS_EER, real, canasta amplia, mensual), con el/los últimos meses
estimados con la variación del tipo de cambio nominal de fin de mes.
"""
import datetime

import manual
from charts.util import add_months, axis_bounds, d, fecha_txt, mes_label, r
from sources import series

S_CLP = "F073.TCO.PRE.Z.D"
F072 = "F072.{}.USD.N.O.D"
# país -> (moneda, "invertida": True si se cotiza como dólares por unidad)
PAISES = {
    "Chile": ("CLP", False), "Brasil": ("BRL", False), "Colombia": ("COP", False), "México": ("MXN", False),
    "Argentina": ("ARS", False), "Europa": ("EUR", True), "Reino Unido": ("GBP", True), "China": ("CNY", False),
    "Japón": ("JPY", False), "Corea": ("KRW", False), "Canadá": ("CAD", False), "Suecia": ("SEK", False),
    "Dinamarca": ("DKK", False), "Noruega": ("NOK", False), "EE.UU.": ("DXY", True),
}
MONEDAS_BCCH = ["BRL", "COP", "MXN", "ARS", "EUR", "GBP", "CNY", "JPY", "KRW", "CAD", "SEK", "DKK", "NOK", "CHF"]
FUENTES_BCCH = [(S_CLP, "2014-01-01")] + [(F072.format(m), "2014-01-01") for m in MONEDAS_BCCH]
REGIONES = {
    "latam": ("Latam", ["Chile", "Brasil", "Colombia", "México", "Argentina"], "depreciación"),
    "desarrollados": ("Desarrollados", ["Europa", "Reino Unido", "EE.UU."], "apreciación"),
    "asia": ("Asia", ["China", "Japón", "Corea"], "depreciación"),
    "otros": ("Otros desarrollados", ["Canadá", "Suecia", "Dinamarca", "Noruega"], "depreciación"),
}
ORDEN_TABLA = ["desarrollados", "latam", "asia", "otros"]
ORDEN_FILAS = {"desarrollados": ["EE.UU.", "Europa", "Reino Unido"]}  # orden de la tabla de la plantilla
DXY_PESOS = {"EUR": -0.576, "JPY": 0.136, "GBP": -0.119, "CAD": 0.091, "SEK": 0.042, "CHF": 0.036}
ROJO, AZUL = "C00000", "002060"


def _daily(sid):
    return {d(k): v for k, v in series.bcch(sid).items()}


def paridades():
    """{país: {fecha: valor}} en la cotización de mercado (X por USD, o USD por
    unidad para euro/libra; DXY índice): Bloomberg si está cargado, extendido
    con la variación del BCCh después de su último día."""
    return _paridades()[0]


def fuente_fx():
    """'Bloomberg', 'Bloomberg y BCCh' o 'BCCh', según lo que usan las paridades."""
    return _paridades()[1]


_CACHE = {}


def _paridades():
    if "par" not in _CACHE:
        bcch = _paridades_bcch()
        bbg = {p: {d(k): v for k, v in obs.items()} for p, obs in (manual.load("fx_diario", {}) or {}).items()}
        out, usa_bbg, extiende = {}, False, False
        for pais in PAISES:
            b, c = bbg.get(pais), bcch.get(pais, {})
            if not b:
                out[pais] = c
                continue
            usa_bbg = True
            serie = dict(b)
            ult = max(b)
            c0 = _on_or_before(c, ult)
            for k in sorted(k for k in c if k > ult):
                if c0:
                    serie[k] = b[ult] * c[k] / c0
                    extiende = True
            out[pais] = serie
        fuente = ("Bloomberg y BCCh" if extiende else "Bloomberg") if usa_bbg else "BCCh"
        _CACHE["par"] = (out, fuente)
    return _CACHE["par"]


def _paridades_bcch():
    raw = {m: _daily(F072.format(m)) for m in MONEDAS_BCCH}
    out = {"Chile": _daily(S_CLP)}
    for pais, (mon, inv) in PAISES.items():
        if mon in raw:
            out[pais] = {k: (1 / v if inv else v) for k, v in raw[mon].items() if v}
    comunes = set.intersection(*(set(raw[m]) for m in DXY_PESOS))
    dxy = {}
    for k in comunes:
        x = 50.14348112
        for m, w in DXY_PESOS.items():
            usd_x = raw[m][k] if m not in ("EUR", "GBP") else 1 / raw[m][k]  # EURUSD, GBPUSD
            x *= usd_x ** w
        dxy[k] = x
    out["EE.UU."] = dxy
    return out


def _on_or_before(obs, day):
    ks = [k for k in obs if k <= day]
    return obs[max(ks)] if ks else None


# ------------------------------------------------------------------ paridades por región
def paridades_region(region="latam", base="inicio_ano"):
    nombre, paises, sentido = REGIONES[region]
    par = paridades()
    ultimo = min(max(par[p]) for p in paises)
    b = datetime.date(ultimo.year, 1, 1) if base == "inicio_ano" else add_months(ultimo.replace(day=1), -12)
    b_txt = f"1-ene-{b.year}" if base == "inicio_ano" else f"{b.day}-{mes_label(b)}"
    fechas = sorted({k for p in paises for k in par[p] if b <= k <= ultimo})
    sers = []
    for p in paises:
        b0 = _on_or_before(par[p], b) or par[p][min(k for k in par[p] if k >= b)]
        vals, last = [], None
        for k in fechas:
            v = par[p].get(k)
            last = v if v is not None else last  # días sin dato: se mantiene el anterior
            vals.append(r(last / b0 * 100) if last else None)
        sers.append({"name": p, "values": vals})
    return {
        "kind": "chart", "chart_type": "line", "template": f"paridades_{region}",
        "title": f"Paridades {nombre}", "subtitle": f"(índice, {b_txt}=100)",
        "slide_title": "Tipos de Cambio",
        "source": (f"*Aumento indica {sentido}. Fuente: {fuente_fx()}." if fuente_fx() != "BCCh" else
                   f"*Aumento indica {sentido}. Fuente: BCCh (DXY calculado con su fórmula a partir de las paridades del BCCh)."),
        "cat_type": "date", "categories": [k.isoformat() for k in fechas], "series": sers,
        "number_format": "0.0", "as_of": fecha_txt(ultimo), "params": {"region": region, "base": base},
        "axis": axis_bounds(*[s["values"] for s in sers]),
    }


# ------------------------------------------------------------------ tabla de variaciones
def _fmt_spot(pais, v):
    if pais == "EE.UU.":
        return f"{v:.1f}"
    return f"{v:,.0f}" if v >= 100 else f"{v:.2f}"


def tabla_tipos_cambio():
    par = paridades()
    hoy = min(max(par[p]) for p in PAISES)

    def meses_atras(n):
        m = add_months(hoy.replace(day=1), -n)
        dia = min(hoy.day, [31, 29 if m.year % 4 == 0 else 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31][m.month - 1])
        return m.replace(day=dia)

    plazos = [("1w", hoy - datetime.timedelta(days=7)), ("1m", meses_atras(1)), ("3m", meses_atras(3)),
              ("6m", meses_atras(6)), ("1y", meses_atras(12)), ("YTD", datetime.date(hoy.year - 1, 12, 31))]
    cells, colors, preview = [], [], []
    # filas 0-1: encabezados de la plantilla (se mantienen)
    cells += [[None] * 8, [None] * 8]
    colors += [[None] * 8, [None] * 8]
    for reg in ORDEN_TABLA:
        nombre, paises, sentido = REGIONES[reg]
        paises = ORDEN_FILAS.get(reg, paises)
        cells.append([None] * 8)  # fila de sección: se mantiene el texto de la plantilla
        colors.append([None] * 8)
        preview.append({"section": f"{nombre} (aumento indica {sentido})"})
        for p in paises:
            spot = _on_or_before(par[p], hoy)
            fila, col = [p, _fmt_spot(p, spot)], [None, None]
            for _, f in plazos:
                prev = _on_or_before(par[p], f)
                var = (spot / prev - 1) * 100
                fila.append(f"{var:.1f}")
                deprecia = var < 0 if sentido == "apreciación" else var > 0
                col.append(ROJO if deprecia else AZUL)
            cells.append(fila)
            colors.append(col)
            preview.append({"cells": fila, "colors": col, "bold": p == "Chile"})
    return {
        "kind": "table", "mode": "fill", "template": "tipos_de_cambio",
        "title": "Tipos de cambio (% var.)", "slide_title": "Tipos de Cambio",
        "source": f"Rojo: depreciación respecto del dólar. Fuente: {fuente_fx()}, al {fecha_txt(hoy)}.",
        "cells": cells, "cell_colors": colors,
        # vista previa en el dashboard
        "columns": ["", "Spot", "1w", "1m", "3m", "6m", "1y", "YTD"],
        "rows": [c for c in cells if c[0]], "preview": preview,
        "as_of": fecha_txt(hoy),
    }


# ------------------------------------------------------------------ proyecciones
def _horizonte(h):
    """'Q4 26' -> 'dic-26'; '2027' -> '2027'."""
    h = str(h).strip()
    if h.upper().startswith("Q") and len(h) >= 5:
        q, yy = int(h[1]), int(h[-2:])
        return mes_label(datetime.date(2000 + yy, 3 * q, 1))
    return h


ORDEN_FX = ["USDCLP", "USDBRL", "USDCOP", "USDMXN", "USDARS", "EURUSD", "GBPUSD", "DXY", "USDCNY", "USDJPY",
            "USDKRW", "USDCAD", "USDSEK", "USDDKK", "USDNOK"]
NOMBRES_FX = {"USDCLP": "Peso chileno", "USDBRL": "Real brasilero", "USDCOP": "Peso colombiano",
              "USDMXN": "Peso mexicano", "USDARS": "Peso argentino", "EURUSD": "Euro", "GBPUSD": "Libra esterlina",
              "DXY": "DXY", "USDCNY": "Yuan chino", "USDJPY": "Yen japonés", "USDKRW": "Won coreano",
              "USDCAD": "Dólar canadiense", "USDSEK": "Corona sueca", "USDDKK": "Corona danesa", "USDNOK": "Corona noruega"}
SERIES_FX = ["Forward 1 mes", "Forward actual", "Bloomberg 1 mes", "Bloomberg actual"]
APRECIA = {"EURUSD", "GBPUSD", "DXY"}


def monedas_proyeccion():
    bloques = manual.load("fx_bloques", {}) or {}
    claves = sorted(bloques, key=lambda k: ORDEN_FX.index(k) if k in ORDEN_FX else 99)
    return [[k, f"{NOMBRES_FX.get(k, k)} ({k})"] for k in claves]


def _bloques(moneda):
    """Exportación FXFC más reciente y la de ~1 mes antes (la más cercana a 30
    días atrás, con al menos 20 días de diferencia)."""
    bl = (manual.load("fx_bloques", {}) or {}).get(moneda)
    if not bl:
        raise RuntimeError(f"No hay pronósticos de {moneda} (importa la planilla de Bloomberg).")
    fechas = sorted(bl)
    ult = fechas[-1]
    antes = [f for f in fechas if (d(ult) - d(f)).days >= 20]
    previa = min(antes, key=lambda f: abs((d(ult) - d(f)).days - 30)) if antes else None
    return ult, bl[ult], previa, (bl[previa] if previa else None)


def proyeccion(moneda="USDCLP"):
    """Forward y mediana de analistas (pantalla FXFC de Bloomberg) para el spot
    y los 4 trimestres siguientes, hoy y hace un mes."""
    ult, b1, previa, b0 = _bloques(moneda)
    hz = [h for h in b1["horizontes"] if str(h).upper().startswith("Q")][:4]

    def fila(b, campo):
        if not b:
            return [None] * (len(hz) + 1)
        idx = {h: i for i, h in enumerate(b["horizontes"])}
        return [b["spot"]] + [b[campo][idx[h]] if h in idx and idx[h] < len(b[campo]) else None for h in hz]

    vals = {"Forward 1 mes": fila(b0, "forward"), "Forward actual": fila(b1, "forward"),
            "Bloomberg 1 mes": fila(b0, "mediana"), "Bloomberg actual": fila(b1, "mediana")}
    star = "*" if moneda in APRECIA else ""
    nota_1m = f" (1 mes: dato al {fecha_txt(previa)})" if previa else ""
    return {
        "kind": "chart", "chart_type": "line", "template": "fx_proyeccion",
        "title": f"{NOMBRES_FX.get(moneda, moneda)} ({moneda}){star}", "subtitle": "",
        "slide_title": "Proyecciones de Tipo de Cambio y precios forward",
        "source": f"*Aumento indica {'apreciación' if star else 'depreciación'}. Fuente: Bloomberg, al {fecha_txt(ult)}.",
        "nota_1m": nota_1m.strip(" ()"),
        "categories": ["spot"] + [_horizonte(h) for h in hz],
        "series": [{"name": s, "values": [r(v, 4) for v in vals[s]]} for s in SERIES_FX],
        "number_format": "#,##0.00" if (b1["spot"] or 0) < 100 else "#,##0",
        "as_of": fecha_txt(ult), "params": {"moneda": moneda},
        "axis": axis_bounds(*vals.values()),
    }


# ------------------------------------------------------------------ TCR
def tcr(promedio=5):
    reer = series.bis_reer()
    par = paridades()
    codes = dict(series.BIS_AREAS)
    ajust = {}
    for pais, (mon, inv) in PAISES.items():
        obs = {d(k): v for k, v in reer[codes[pais]].items()}
        # índice en el sentido "aumento = depreciación" para monedas que se cotizan X por USD
        ajust[pais] = {k: (v if inv else 10000 / v) for k, v in obs.items()}
    ultimo_bis = min(max(v) for v in ajust.values())
    ultimo_tc = min(max(par[p]) for p in PAISES)
    # meses a estimar: los que cerraron después del último dato del BIS
    estimados = []
    m = add_months(ultimo_bis.replace(day=1), 1)
    while True:
        fin = add_months(m, 1) - datetime.timedelta(days=1)
        if fin > ultimo_tc:
            break
        estimados.append(fin)
        m = add_months(m, 1)
    for pais in PAISES:
        prev = ultimo_bis
        for fin in estimados:
            p1, p0 = _on_or_before(par[pais], fin), _on_or_before(par[pais], prev)
            ajust[pais][fin] = ajust[pais][prev] * p1 / p0
            prev = fin
    ultimo = estimados[-1] if estimados else ultimo_bis
    n = int(promedio) * 12
    prom = {p: sum(sorted(ajust[p].items())[-n:][i][1] for i in range(n)) / n for p in PAISES}
    orden = sorted(PAISES, key=lambda p: -prom[p])
    etiqueta = f"TCR {'estimado ' if estimados else ''}{mes_label(ultimo)}"
    nota = (f"*TCR estimado a {mes_label(ultimo)} con la variación del tipo de cambio nominal de fin de mes ({fuente_fx()}). "
            if estimados else "")
    return {
        "kind": "chart", "chart_type": "combo", "template": "tcr",
        "title": "Tipo de Cambio Real en economías seleccionadas",
        "subtitle": "(índice, 2020=100, aumento indica depreciación)",
        "slide_title": f"TCR {'estimado ' if estimados else ''}y promedio {promedio} años",
        "source": nota + f"Fuente: BIS, {fuente_fx()}.",
        "categories": orden,
        "series": [{"name": f"Prom. {promedio}a", "values": [r(prom[p], 2) for p in orden], "type": "bar"},
                   {"name": etiqueta, "values": [r(ajust[p][ultimo], 2) for p in orden], "type": "line"}],
        "number_format": "0.0", "as_of": mes_label(ultimo), "params": {"promedio": int(promedio)},
    }
