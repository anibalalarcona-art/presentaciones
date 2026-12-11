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
import statistics

import manual
from charts.util import add_months, axis_bounds, d, dia_mes, fecha_txt, mes_label, r
from sources import series, yahoo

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
# Sin Bloomberg, el peso chileno: forward por paridad de tasas (swap promedio cámara en
# pesos del BCCh vs. rendimientos del Tesoro de EE.UU. de FRED) y mediana de la EEE
S_SPC = {0.25: "F022.SPC.TPR.D090.NO.Z.D", 0.5: "F022.SPC.TPR.D180.NO.Z.D", 1.0: "F022.SPC.TPR.D360.NO.Z.D",
         2.0: "F022.SPC.TIN.AN02.NO.Z.D", 3.0: "F022.SPC.TIN.AN03.NO.Z.D", 4.0: "F022.SPC.TIN.AN04.NO.Z.D",
         5.0: "F022.SPC.TIN.AN05.NO.Z.D"}
S_UST = {0.25: "DGS3MO", 0.5: "DGS6MO", 1.0: "DGS1", 2.0: "DGS2", 3.0: "DGS3", 5.0: "DGS5"}
S_EEE_TC = {2: "F089.TCN.PRE.13.M", 11: "F089.TCN.PRE.14.M", 23: "F089.TCN.PRE.15.M"}  # meses -> mediana
FUENTES_BCCH = ([(S_CLP, "2014-01-01")] + [(F072.format(m), "2014-01-01") for m in MONEDAS_BCCH]
                + [(sid, "2024-01-01") for sid in S_SPC.values()] + [(sid, "2023-01-01") for sid in S_EEE_TC.values()])
FUENTES_FRED = [(sid, "2024-01-01") for sid in S_UST.values()]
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
        # día en curso: spot de Yahoo Finance como variación sobre el último dato del BCCh
        # (se reemplaza solo cuando el BCCh publica ese día o se carga Bloomberg)
        usa_yahoo = False
        for dia, spot in _yahoo_bcch().items():
            for pais, v in spot.items():
                c, serie = bcch.get(pais, {}), out.get(pais)
                if not serie or not c or dia <= max(serie):
                    continue
                ult = max(serie)
                c0 = c.get(ult)
                if c0:
                    serie[dia] = serie[ult] * v / c0
                    usa_yahoo = True
        fuente = ("Bloomberg y BCCh" if extiende else "Bloomberg") if usa_bbg else "BCCh"
        if usa_yahoo:
            fuente = fuente.replace(" y ", ", ") + " y Yahoo Finance"
        _CACHE["par"] = (out, fuente)
    return _CACHE["par"]


def _yahoo_bcch():
    """Spot de Yahoo por día, en la cotización de _paridades_bcch (incluye el DXY
    sintético con las mismas ponderaciones). Solo días con todas las monedas del DXY."""
    out = {}
    for dia, m in yahoo.spot_fx().items():
        f = d(dia)
        fila = {}
        for pais, (mon, inv) in PAISES.items():
            v = m.get("CLP" if pais == "Chile" else mon)
            if v:
                fila[pais] = 1 / v if inv else v
        if all(m.get(x) for x in DXY_PESOS):
            x = 50.14348112
            for mon, w in DXY_PESOS.items():
                x *= (m[mon] if mon not in ("EUR", "GBP") else 1 / m[mon]) ** w
            fila["EE.UU."] = x
        out[f] = fila
    return out


def _dia_de_mercado(obs):
    """El BCCh fecha el dólar observado y las paridades por el día en que rigen, y
    los calcula con el mercado del día hábil anterior (se publican la víspera: el
    7-dic ya trae el dato "del 9-dic" si el 8 es feriado). Aquí se fechan por el día
    de mercado, como Bloomberg: cada valor pasa a la fecha de la observación
    anterior de la serie. Contra Bloomberg el error medio baja de 0,3–0,7% a
    0,06–0,26%."""
    ks = sorted(obs)
    return {ks[i - 1]: obs[ks[i]] for i in range(1, len(ks))}


def _paridades_bcch():
    raw = {m: _dia_de_mercado(_daily(F072.format(m))) for m in MONEDAS_BCCH}
    out = {"Chile": _dia_de_mercado(_daily(S_CLP))}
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
        # fuente corta fijada por el usuario (lámina 10-dic); el detalle queda para el informe
        "source": f"*Aumento indica {sentido}. Fuente: Bloomberg.",
        "source_informe": (f"*Aumento indica {sentido}. Fuente: {fuente_fx()}." if fuente_fx() != "BCCh" else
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
        "source": "Rojo: depreciación respecto del dólar. Fuente: Bloomberg.",
        "source_informe": f"Rojo: depreciación respecto del dólar. Fuente: {fuente_fx()}, al {fecha_txt(hoy)}.",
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


# ------------------------------------------------------------------ peso chileno sin Bloomberg
def _en_o_antes(obs, dia):
    dia = dia if isinstance(dia, str) else dia.isoformat()
    ks = [k for k in obs if k <= dia]
    return obs[max(ks)] if ks else None


def _interp(puntos, t):
    """Interpolación lineal en t (plano fuera del rango). puntos: {t: valor}."""
    ts = sorted(puntos)
    if t <= ts[0]:
        return puntos[ts[0]]
    if t >= ts[-1]:
        return puntos[ts[-1]]
    for a, b in zip(ts, ts[1:]):
        if a <= t <= b:
            return puntos[a] + (puntos[b] - puntos[a]) * (t - a) / (b - a)


def _brecha(dia, t):
    """ln(factor en pesos / factor en dólares) / t: diferencial de tasas (anual, continuo) a t años,
    con el swap promedio cámara en pesos (BCCh) y el rendimiento del Tesoro de EE.UU. (FRED)."""
    import math
    clp = {k: _en_o_antes(series.bcch(sid), dia) for k, sid in S_SPC.items()}
    usd = {k: _en_o_antes(series.fred(sid), dia) for k, sid in S_UST.items()}
    clp = {k: v / 100 for k, v in clp.items() if v is not None}
    usd = {k: v / 100 for k, v in usd.items() if v is not None}
    if not clp or not usd:
        return None
    rc, ru = _interp(clp, t), _interp(usd, t)
    fc = 1 + rc * t * 365 / 360 if t <= 1 else (1 + rc) ** t  # SPC: lineal act/360 hasta 1 año
    fu = 1 + ru * t if t <= 1 else (1 + ru / 2) ** (2 * t)    # Tesoro: rendimiento semestral
    return math.log(fc / fu) / t


def _fin_trimestre(h):
    """'Q1 27' -> 2027-03-31; '2028' -> 2028-12-31."""
    h = str(h).strip()
    if h.upper().startswith("Q"):
        q, y = int(h[1]), 2000 + int(h[-2:])
        return add_months(datetime.date(y, 3 * q, 1), 1) - datetime.timedelta(days=1)
    return datetime.date(int(h), 12, 31)


def _trimestres(dia, n=4):
    """Los n próximos fines de trimestre a más de 30 días (como la pantalla FXFC)."""
    out, y, q = [], dia.year, (dia.month - 1) // 3 + 1
    while len(out) < n:
        h = f"Q{q} {y % 100:02d}"
        if (_fin_trimestre(h) - dia).days > 30:
            out.append(h)
        q += 1
        if q == 5:
            q, y = 1, y + 1
    return out


def _base_bloomberg(hasta):
    """Base (diferencia entre el forward de Bloomberg y el de paridad de tasas, por plazo) en la
    última exportación FXFC del peso hasta esa fecha: {t: base}, o {} si no hay."""
    import math
    bl = (manual.load("fx_bloques", {}) or {}).get("USDCLP") or {}
    fechas = [f for f in sorted(bl) if f <= hasta.isoformat()]
    if not fechas:
        return {}, None
    f = fechas[-1]
    b, dia = bl[f], d(fechas[-1])
    out = {}
    for h, fw in zip(b["horizontes"], b["forward"]):
        if fw is None or not b.get("spot"):
            continue
        t = (_fin_trimestre(h) - dia).days / 365
        p = _brecha(dia, t)
        if t > 0 and p is not None:
            out[t] = math.log(fw / b["spot"]) / t - p
    return out, f


def _mediana_eee(dia, horizontes):
    """Mediana de la Encuesta de Expectativas Económicas (dólar a 2, 11 y 23 meses) de la
    última encuesta hasta esa fecha, interpolada a cada fin de trimestre."""
    obs = {m: series.bcch(sid) for m, sid in S_EEE_TC.items()}
    meses = sorted(set.intersection(*(set(o) for o in obs.values())))
    # la encuesta se publica cerca del día 10: se usa desde el 12 del mes
    meses = [m for m in meses if (d(m) + datetime.timedelta(days=11)) <= dia]
    if not meses:
        return None, None
    enc = d(meses[-1])
    puntos = {m: obs[m][meses[-1]] for m in S_EEE_TC}
    vals = []
    for h in horizontes:
        f = _fin_trimestre(h)
        vals.append(_interp(puntos, (f.year - enc.year) * 12 + f.month - enc.month))
    return vals, meses[-1]


def bloque_publico(dia, horizontes=None):
    """Bloque como los de FXFC (spot, horizontes, forward, mediana) del peso chileno con
    fuentes públicas, a una fecha (la última con swaps del BCCh hasta ese día)."""
    import math
    swaps = series.bcch(S_SPC[1.0])
    previas = [k for k in swaps if k <= dia.isoformat()]
    if not previas:
        return None
    dia = d(max(previas))
    spot = _en_o_antes(series.bcch(S_CLP), dia.isoformat())
    hz = horizontes or _trimestres(dia)
    base, f_base = _base_bloomberg(dia)
    fwd = []
    for h in hz:
        t = (_fin_trimestre(h) - dia).days / 365
        p = _brecha(dia, t)
        fwd.append(None if p is None or spot is None else spot * math.exp((p + (_interp(base, t) if base else 0)) * t))
    med, enc = _mediana_eee(dia, hz)
    return {"fecha": dia.isoformat(), "spot": spot, "horizontes": hz, "forward": fwd,
            "mediana": med or [None] * len(hz), "encuesta": enc, "base_bloomberg": f_base}


def _usa_publica(moneda, fuente):
    """Para el peso chileno, la fuente pública si se pide o si es más reciente que Bloomberg."""
    if moneda != "USDCLP" or fuente == "bloomberg":
        return None
    try:
        pub = bloque_publico(datetime.date.today())
    except Exception:
        pub = None
    if not pub or pub["forward"][0] is None:
        return None
    bl = (manual.load("fx_bloques", {}) or {}).get(moneda) or {}
    # automática: Bloomberg mientras su último dato tenga a lo más 7 días menos que el público
    if fuente == "publica" or not bl or (d(pub["fecha"]) - d(max(bl))).days > 7:
        return pub
    return None


def _horizontes_disponibles(b):
    """Horizontes de una exportación FXFC desde el primero hasta el último con
    mediana o forward (trimestres y luego años)."""
    hz = list(b["horizontes"])
    hay = [i for i, h in enumerate(hz)
           if any(i < len(b.get(c) or []) and (b.get(c) or [])[i] is not None for c in ("mediana", "forward"))]
    return hz[:hay[-1] + 1] if hay else hz[:4]


def _mediana_mes(b, fecha):
    """Copia del bloque con la mediana y el conteo recalculados sólo con las
    corredoras cuyo pronóstico es del mismo mes calendario de la exportación
    (criterio de la hoja "Resumen" del Excel anterior)."""
    if not b or not b.get("firmas"):
        return b
    mes = fecha[:7]
    del_mes = [v for f, v in b["firmas"] if f[:7] == mes]
    med, n = [], []
    for j in range(len(b["horizontes"])):
        xs = [v[j] for v in del_mes if j < len(v) and v[j] is not None]
        med.append(statistics.median(xs) if xs else None)
        n.append(len(xs))
    return {**b, "mediana": med, "n": n}


def _filtrar_analistas(b, minimo):
    """Copia del bloque sin las medianas con menos de `minimo` pronósticos vigentes
    (Bloomberg las publica desde 3). Devuelve (bloque, horizontes omitidos)."""
    if not b or not b.get("n") or minimo <= 1:
        return b, []
    med, fuera = list(b.get("mediana") or []), []
    for i, n in enumerate(b["n"]):
        if i < len(med) and med[i] is not None and n < minimo:
            med[i] = None
            fuera.append(b["horizontes"][i])
    return {**b, "mediana": med}, fuera


def proyeccion(moneda="USDCLP", fuente="bloomberg", analistas="1", muestra="mes", horizontes="trimestrales"):
    """Forward y mediana de analistas (pantalla FXFC de Bloomberg) desde el spot
    hasta el último horizonte con datos, hoy y hace un mes (emparejados por fecha).
    `analistas`: mínimo de pronósticos vigentes para mostrar la mediana de un horizonte.
    `muestra`: "todas" (las vigentes, como la mediana de Bloomberg) o "mes" (sólo las
    hechas en el mes calendario de cada exportación).
    `horizontes`: "todos" (trimestres y años) o "trimestrales". Para el peso chileno, si no hay
    datos de Bloomberg más recientes, con fuentes públicas (ver bloque_publico)."""
    pub = _usa_publica(moneda, fuente)
    if pub:
        ult, b1 = pub["fecha"], pub
        b0 = bloque_publico(d(ult) - datetime.timedelta(days=30), pub["horizontes"])
        previa = b0["fecha"] if b0 else None
        hz = pub["horizontes"]
        et = "EEE"
        base = (f", ajustado por la base de Bloomberg del {dia_mes(pub['base_bloomberg'])}"
                if pub.get("base_bloomberg") else "")
        fuente_txt = (f"Forward por paridad de tasas (swap promedio cámara y bonos del Tesoro de EE.UU.){base}; "
                      f"mediana de la Encuesta de Expectativas Económicas ({mes_label(pub['encuesta'])}); spot: dólar observado. "
                      f"Fuente: BCCh y FRED")
    else:
        ult, b1, previa, b0 = _bloques(moneda)
        minimo = int(analistas or 3)
        del_mes = muestra == "mes" and bool(b1.get("firmas"))
        if del_mes:
            b1, b0 = _mediana_mes(b1, ult), _mediana_mes(b0, previa) if b0 else b0
        hz = _horizontes_disponibles(b1)
        if horizontes == "trimestrales":  # como la presentación del 13-nov: spot y 4 trimestres
            hz = [h for h in hz if str(h).upper().startswith("Q")][:4]
        fines = {_fin_trimestre(h) for h in hz}
        mostrados = lambda b: [i for i, h in enumerate(b["horizontes"]) if _fin_trimestre(h) in fines]
        etiq = {_fin_trimestre(h): _horizonte(h) for h in hz}

        def filtrar(b):
            """Mediana con `minimo` analistas; si así la curva queda sin ningún punto en los
            horizontes del gráfico, excepcionalmente con el mayor mínimo (hasta 2) que deje alguno.
            Devuelve (bloque, mínimo usado, horizontes omitidos)."""
            if not b:
                return b, minimo, []
            n, med = b.get("n") or [], b.get("mediana") or []
            con_dato = [i for i in mostrados(b) if i < len(med) and med[i] is not None]
            usar = minimo
            for m in range(minimo, 1, -1):
                usar = m
                if any(i < len(n) and n[i] >= m for i in con_dato):
                    break
            b2, fuera = _filtrar_analistas(b, usar)
            return b2, usar, [etiq[_fin_trimestre(h)] for h in fuera if _fin_trimestre(h) in fines]

        b1, min1, fuera1 = filtrar(b1)
        b0, min0, fuera0 = filtrar(b0)

        def hay_dato(h):
            f = _fin_trimestre(h)
            for b in (b0, b1):
                if not b:
                    continue
                for i, hb in enumerate(b["horizontes"]):
                    if _fin_trimestre(hb) == f and any(i < len(b.get(c) or []) and b[c][i] is not None
                                                       for c in ("forward", "mediana")):
                        return True
            return False
        while hz and not hay_dato(hz[-1]):  # horizontes finales sin ningún dato tras el filtro
            hz = hz[:-1]
        quedan = {_horizonte(h) for h in hz}
        fuera1 = [h for h in fuera1 if h in quedan]
        fuera0 = [h for h in fuera0 if h in quedan]
        et = "Bloomberg"
        cual = "del mes" if del_mes else "con pronóstico vigente"
        notas = []
        if del_mes:
            notas.append("Mediana de los pronósticos hechos en el mes de cada fecha ("
                         + (f"{mes_label(d(previa))} y " if previa else "") + f"{mes_label(d(ult))}).")
        if min1 < minimo and min0 < minimo and min1 == min0:
            notas.append(f"Excepcionalmente, ambas medianas con {min1} analistas {cual} (hay menos de {minimo}).")
        else:
            for txt, usado in (("actual", min1), ("de hace 1 mes", min0)):
                if usado < minimo:
                    notas.append(f"Excepcionalmente, la mediana {txt} con {usado} analistas {cual} (hay menos de {minimo}).")
        if minimo < 3:  # sin mínimo (metodología 13-nov): se avisa dónde la mediana descansa en 1 o 2
            partes = []
            for b, txt in ((b1, ""), (b0, "en la de hace 1 mes, ")):
                if not b or not b.get("n"):
                    continue
                med = b.get("mediana") or []
                hs = [etiq[_fin_trimestre(b["horizontes"][i])] for i in mostrados(b)
                      if i < len(b["n"]) and 0 < b["n"][i] < 3 and i < len(med) and med[i] is not None]
                if hs:
                    partes.append(txt + ("todos los horizontes" if len(hs) == len(hz) else ", ".join(hs)))
            if partes:
                notas.append(f"Mediana con 1 o 2 analistas {cual}: {'; '.join(partes)}.")
        sin = fuera1 + [h for h in fuera0 if h not in fuera1]
        if sin:
            solo0 = [h for h in fuera0 if h not in fuera1]
            cuantos = f"menos de {min1} analistas" if min1 == min0 else "pocos analistas"
            if not fuera1:
                lista = f"en la de hace 1 mes: {', '.join(solo0)}"
            else:
                lista = ", ".join(fuera1) + (f"; y en la de hace 1 mes, {', '.join(solo0)}" if solo0 else "")
            notas.append(f"Sin mediana donde hay {cuantos} {cual} ({lista}).")
        fuente_txt = " ".join(notas + ["Fuente: Bloomberg"])

    def fila(b, campo):
        """Spot y valores en los horizontes de hz, emparejados por fecha de término
        (el 'Q4 27' de una exportación es el '2027' de otra)."""
        if not b:
            return [None] * (len(hz) + 1)
        idx = {_fin_trimestre(h): i for i, h in enumerate(b["horizontes"])}
        col = b.get(campo) or []
        out = [b["spot"]]
        for h in hz:
            i = idx.get(_fin_trimestre(h))
            out.append(col[i] if i is not None and i < len(col) else None)
        return out

    nombres = ["Forward 1 mes", "Forward actual", f"{et} 1 mes", f"{et} actual"]
    vals = dict(zip(nombres, [fila(b0, "forward"), fila(b1, "forward"), fila(b0, "mediana"), fila(b1, "mediana")]))
    while hz and all(v[len(hz)] is None for v in vals.values()):  # horizontes finales sin ningún dato
        hz = hz[:-1]
        vals = {k: v[:-1] for k, v in vals.items()}
    star = "*" if moneda in APRECIA else ""
    nota_1m = f" (1 mes: dato al {fecha_txt(previa)})" if previa else ""
    return {
        "kind": "chart", "chart_type": "line", "template": "fx_proyeccion",
        "title": f"{NOMBRES_FX.get(moneda, moneda)} ({moneda}){star}", "subtitle": "",
        # títulos en una línea y del mismo tamaño en los 15 (los fija el más largo)
        "titulos_familia": [f"{NOMBRES_FX.get(m, m)} ({m}){'*' if m in APRECIA else ''}" for m in ORDEN_FX],
        "slide_title": "Proyecciones de Tipo de Cambio y precios forward",
        # fuente corta (lámina 10-dic): sin fecha ni notas de la mediana, que quedan en el informe
        "source": f"*Aumento indica {'apreciación' if star else 'depreciación'}. Fuente: {fuente_txt.rsplit('Fuente: ', 1)[-1]}.",
        "source_informe": (f"*Aumento indica {'apreciación' if star else 'depreciación'}. "
                           f"{fuente_txt}, al {fecha_txt(ult)}."),
        "nota_1m": nota_1m.strip(" ()"), "etiqueta_mediana": et,
        "categories": ["spot"] + [_horizonte(h) for h in hz],
        "series": [{"name": s, "values": [r(v, 4) for v in vals[s]]} for s in nombres],
        "number_format": "#,##0.00" if (b1["spot"] or 0) < 100 else "#,##0",
        "as_of": fecha_txt(ult), "params": {"moneda": moneda, "fuente": fuente, "analistas": analistas, "muestra": muestra,
                   "horizontes": horizontes},
        "axis": axis_bounds(*vals.values()),
    }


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
    # Meses que el BIS aún no publica: variación del promedio mensual del tipo de cambio
    # nominal efectivo diario del BIS (misma canasta; el TCR mensual también es un
    # promedio). Sin esos datos, la del tipo de cambio bilateral de fin de mes.
    neer = {p: {d(k): v for k, v in series.bis_neer_diario()[codes[p]].items()} for p in PAISES}
    con_neer = all(neer.values())

    def prom_mes(obs, fin):
        xs = [v for k, v in obs.items() if k.year == fin.year and k.month == fin.month]
        return sum(xs) / len(xs) if xs else None

    hasta = min(max(v) for v in neer.values()) if con_neer else min(max(par[p]) for p in PAISES)
    estimados = []
    m = add_months(ultimo_bis.replace(day=1), 1)
    while True:
        fin = add_months(m, 1) - datetime.timedelta(days=1)
        if fin > hasta:
            break
        estimados.append(fin)
        m = add_months(m, 1)
    for pais, (mon, inv) in PAISES.items():
        for fin in estimados:
            if con_neer:
                n0, n1 = prom_mes(neer[pais], ultimo_bis), prom_mes(neer[pais], fin)
                # NEER sube = apreciación; el índice graficado sube = depreciación (salvo los directos)
                ajust[pais][fin] = ajust[pais][ultimo_bis] * (n1 / n0 if inv else n0 / n1)
            else:
                prev = max(k for k in ajust[pais] if k < fin)
                p1, p0 = _on_or_before(par[pais], fin), _on_or_before(par[pais], prev)
                ajust[pais][fin] = ajust[pais][prev] * p1 / p0
    ultimo = estimados[-1] if estimados else ultimo_bis
    n = int(promedio) * 12
    prom = {p: sum(sorted(ajust[p].items())[-n:][i][1] for i in range(n)) / n for p in PAISES}
    orden = sorted(PAISES, key=lambda p: -prom[p])
    etiqueta = f"TCR {'estimado ' if estimados else ''}{mes_label(ultimo)}"
    if not estimados:
        nota, fuente = "", "BIS"
    elif con_neer:
        nota = (f"*TCR estimado a {mes_label(ultimo)} con la variación del tipo de cambio nominal efectivo "
                f"diario del BIS (promedio del mes). ")
        fuente = "BIS"
    else:
        nota = f"*TCR estimado a {mes_label(ultimo)} con la variación del tipo de cambio nominal de fin de mes ({fuente_fx()}). "
        fuente = f"BIS, {fuente_fx()}"
    directos = [p for p, (_, inv) in PAISES.items() if inv]

    return {
        "kind": "chart", "chart_type": "combo", "template": "tcr",
        "title": "Tipo de Cambio Real en economías seleccionadas",
        "subtitle": f"(índice, 2020=100; aumento indica depreciación, salvo {', '.join(directos[:-1])} y {directos[-1]})",
        "slide_title": f"TCR {'estimado ' if estimados else ''}y promedio {promedio} años",
        "source": nota + f"Fuente: {fuente}.",
        "categories": orden,
        "series": [{"name": f"Prom. {promedio}a", "values": [r(prom[p], 2) for p in orden], "type": "bar"},
                   {"name": etiqueta, "values": [r(ajust[p][ultimo], 2) for p in orden], "type": "line"}],
        "number_format": "0.0", "as_of": mes_label(ultimo), "params": {"promedio": int(promedio)},
        "directos": directos, "estimacion": ("neer" if con_neer else "paridades") if estimados else None,
    }
