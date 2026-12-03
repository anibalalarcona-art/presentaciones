"""
Informe de Inflación: gráficos del "Reporte Inflación <mes>" y la redacción
propuesta de cada uno (en el estilo del informe).

  Tabla 1  incidencias m/m por división del IPC: el mes efectivo, calculado
           con los índices por división del BCCh, y la proyección del mes
           siguiente (manual: hoja "Tabla 1" del Excel de figuras)
  Fig. 1   IPC total m/m e incidencias de Alimentos, Transporte y el resto
  Fig. 2   bienes sensibles a eventos de descuentos masivos (manual, m/m),
           un año por línea

Incidencias. El IPC (base 2023) es un índice de Laspeyres: el total es la
suma ponderada de los índices de sus 13 divisiones, I_t = Σ w_i I_i,t (con
los mismos pesos para todo el período de la base). Así, la incidencia de la
división i en la variación mensual es

    inc_i,t = w_i (I_i,t − I_i,t−1) / I_t−1 × 100

y las 13 suman la variación del IPC. Los pesos se estiman cada vez por
mínimos cuadrados con los índices publicados (error < 0,01 punto de índice);
con octubre 2026 dan Alimentos 0,230 y Transporte 0,266, igual que la
Tabla 1 del informe (0,231 y 0,266).

Redacción. Cada gráfico trae `informe`: {"parrafo", "resumen"} con el texto
propuesto: **negrita**, *cursiva* y {ref}, que el informe reemplaza por
"(Figura N)" o "(Tabla N)" según el orden en que queden.
"""
import datetime

import numpy as np

import manual
from charts.util import MESES, add_months, d, mes_label, r
from sources import series

S_IPC = "F074.IPC.IND.Z.2023.C.M"
S_SV_MM = "G073.IPCSV.VAR.2023.M"     # IPC sin volátiles, var. m/m (BCCh)
S_SV_AA = "G073.IPCSV.V12.2023.M"     # IPC sin volátiles, var. a/a
S_EEE_MES = "F089.IPC.VAR.11.M"       # EEE: inflación esperada "en el mes"
DIVISIONES = [
    ("10000", "Alimentos y bebidas no alcoh."),
    ("20000", "Bebidas alcohólicas y tabaco"),
    ("30000", "Vestuario y calzado"),
    ("40000", "Vivienda y servicios básicos"),
    ("50000", "Eq. y mantención del hogar"),
    ("60000", "Salud"),
    ("70000", "Transporte"),
    ("80000", "Comunicaciones"),
    ("90000", "Recreación y cultura"),
    ("100000", "Educación"),
    ("110000", "Restaurantes y hoteles"),
    ("120000", "Seguros y servicios financieros"),
    ("130000", "Bienes y servicios diversos"),
]
# nombre corto para la redacción
CORTO = {"Alimentos y bebidas no alcoh.": "Alimentos", "Bebidas alcohólicas y tabaco": "Bebidas alcohólicas y tabaco",
         "Vivienda y servicios básicos": "Vivienda y servicios básicos", "Eq. y mantención del hogar": "Equipamiento del hogar",
         "Restaurantes y hoteles": "Restaurantes y hoteles", "Seguros y servicios financieros": "Seguros y servicios financieros",
         "Bienes y servicios diversos": "Bienes y servicios diversos", "Recreación y cultura": "Recreación y cultura",
         "Vestuario y calzado": "Vestuario y calzado"}
S_DIV = [f"F074.IPC.IND.DIV{c}.2023.C.M" for c, _ in DIVISIONES]
FUENTES_BCCH = [(S_SV_MM, "2018-01-01"), (S_SV_AA, "2018-01-01"), (S_EEE_MES, "2018-01-01")] + [(s, "2023-01-01") for s in S_DIV]
# peso aproximado de los bienes sensibles a eventos de descuentos en la canasta (informe de octubre 2026)
PESO_SENSIBLES = 0.12
MESES_LARGO = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre",
               "octubre", "noviembre", "diciembre"]


# ------------------------------------------------------------------ formatos de texto
def nf(x, dec=1, signo=False):
    """0.4754 -> '0,5' (coma decimal, punto de miles); signo=True antepone '+'."""
    s = f"{abs(x):,.{dec}f}".replace(",", "X").replace(".", ",").replace("X", ".")
    if round(x, dec) < 0:
        s = "-" + s
    elif signo and round(x, dec) > 0:
        s = "+" + s
    return s


def mes_txt(m):
    return MESES_LARGO[d(m).month - 1]


def comparacion(efectivo, esperado):
    """Cómo se compara un dato con lo esperado (ambos redondeados a 1 decimal, como se informan)."""
    dif = round(efectivo, 1) - round(esperado, 1)
    if abs(dif) < 0.05:
        return "en línea con"
    if abs(dif) <= 0.15:
        return "levemente por debajo de" if dif < 0 else "levemente por encima de"
    return "por debajo de" if dif < 0 else "por encima de"


# ------------------------------------------------------------------ datos
def _mensual(sid):
    return {d(k).replace(day=1): v for k, v in series.bcch(sid).items()}


def indices():
    """(IPC total, [índice de cada división]) como {mes: valor}."""
    return _mensual(S_IPC), [_mensual(s) for s in S_DIV]


def pesos(total, divs):
    meses = sorted(set(total).intersection(*[set(x) for x in divs]))
    a = np.array([[x[m] for x in divs] for m in meses])
    b = np.array([total[m] for m in meses])
    w, *_ = np.linalg.lstsq(a, b, rcond=None)
    return w


def incidencias():
    """{mes: [13 incidencias en ppts]} y {mes: var. % m/m del IPC}."""
    total, divs = indices()
    w = pesos(total, divs)
    meses = sorted(set(total).intersection(*[set(x) for x in divs]))
    inc, var = {}, {}
    for m in meses[1:]:
        p = add_months(m, -1)
        if p not in total:
            continue
        inc[m] = [w[i] * (divs[i][m] - divs[i][p]) / total[p] * 100 for i in range(len(divs))]
        var[m] = (total[m] / total[p] - 1) * 100
    return inc, var


def var_anual(total, m):
    b = total.get(add_months(m, -12))
    return (total[m] / b - 1) * 100 if b and m in total else None


def forward_del_mes(m):
    """Variación m/m esperada para el mes m en los forwards de UF: la última curva
    anterior a la publicación del IPC de ese mes (día 8 del mes siguiente)."""
    curvas = manual.load("ipc_forwards", {}) or {}
    corte = add_months(m, 1).replace(day=8)
    for f in sorted(curvas, reverse=True):
        if d(f) >= corte:
            continue
        pts = {d(k).replace(day=1): v for k, v in curvas[f].items() if v < 20}  # sin el ancla (nivel)
        if m in pts:
            return pts[m], f
    return None, None


def eee_del_mes(m):
    try:
        return _mensual(S_EEE_MES).get(m)
    except Exception:
        return None


# ------------------------------------------------------------------ Tabla 1
def tabla_ipc():
    inc, var = incidencias()
    m = max(inc)
    proy = (manual.load("proyeccion_ipc", {}) or {}).get(add_months(m, 1).isoformat())
    efect = inc[m]
    fmt = lambda x: "–" if x is None else f"{x:.2f}"  # noqa: E731
    p_inc = proy["incidencias"] if proy else [None] * len(DIVISIONES)
    cells = [["IPC efectivo y proyectado (inc. m/m, ppts)", None, None],
             ["Divisiones", mes_label(m), f"{mes_label(add_months(m, 1))} (p)"]]
    cells += [[nombre, fmt(efect[i]), fmt(p_inc[i])] for i, (_, nombre) in enumerate(DIVISIONES)]
    cells += [["IPC estimado", fmt(sum(efect)), fmt(proy["total"] if proy else None)]]
    spec = {
        "kind": "table", "mode": "fill", "template": "inf_tabla_ipc", "template_informe": "inf_tabla_ipc",
        "title": "IPC efectivo y proyectado (inc. m/m, ppts)", "titulo_informe": "IPC efectivo y proyectado (inc. m/m, ppts)",
        "slide_title": "IPC por divisiones",
        "source": "Fuente: INE (vía BCCh); proyección Valtin.", "cells": cells,
        # para la vista previa (la tabla del informe numera su título: "Tabla N: ...")
        "columns": cells[1], "rows": cells[2:], "row_bold": [False] * len(DIVISIONES) + [True],
        "as_of": f"IPC {mes_label(m)}" + (f", proyección {mes_label(add_months(m, 1))}" if proy else " (sin proyección cargada)"),
    }
    spec["informe"] = _texto_tabla(m, inc, var, proy)
    return spec


def _texto_tabla(m, inc, var, proy):
    total, _ = indices()
    v, aa = var[m], var_anual(total, m)
    aa_prev = var_anual(total, add_months(m, -1))
    fwd, _ = forward_del_mes(m)
    eee = eee_del_mes(m)
    refs = []
    if fwd is not None:
        refs.append(("lo plasmado en *forwards* de UF", fwd))
    if eee is not None:
        refs.append(("lo esperado por la Encuesta de Expectativas Económicas", eee))
    comp = ""
    if refs:
        partes = []
        for i, (txt, x) in enumerate(refs):
            c = comparacion(v, x)
            if i and c == comparacion(v, refs[0][1]):
                partes.append(f"de {txt.replace('lo ', '', 1)} ({nf(x)}% m/m)")
            else:
                partes.append(f"{c} {txt} ({nf(x)}% m/m)")
        comp = ", " + " y ".join(partes)
    if aa_prev is None or abs(round(aa, 1) - round(aa_prev, 1)) < 0.05:
        anual = f"la inflación interanual se mantuvo en {nf(aa)}%"
    elif aa > aa_prev:
        anual = f"la inflación interanual se aceleró a {nf(aa)}%"
    else:
        anual = f"la inflación interanual se moderó a {nf(aa)}%"
    lead = f"IPC de {mes_txt(m)} se ubicó en {nf(v)}% m/m {{ref}}{comp}. Con esto, {anual}."
    detalle = ""
    try:
        sv_mm, sv_aa = _mensual(S_SV_MM).get(m), _mensual(S_SV_AA)
        if sv_mm is not None and m in sv_aa:
            prev = sv_aa.get(add_months(m, -1))
            mov = ("manteniéndose en" if prev is None or abs(round(sv_aa[m], 1) - round(prev, 1)) < 0.05
                   else "subiendo a" if sv_aa[m] > prev else "bajando a")
            detalle = (f" Por su parte, el IPC sin volátiles, la medida de inflación subyacente preferida por el Banco "
                       f"Central, se ubicó en {nf(sv_mm)}% m/m, {mov} {nf(sv_aa[m])}% a/a.")
    except Exception:
        pass
    proy_txt = ""
    if proy:
        mp = add_months(m, 1)
        base = total.get(add_months(mp, -12))
        aa_p = ((total[m] * (1 + proy["total"] / 100)) / base - 1) * 100 if base else None
        top = max(range(len(DIVISIONES)), key=lambda i: proy["incidencias"][i])
        proy_txt = (f" **Para {mes_txt(mp)} se proyecta una inflación en torno a {nf(proy['total'])}% m/m"
                    + (f" ({nf(aa_p)}% a/a)" if aa_p is not None else "") + "**"
                    + f", con la mayor incidencia en {CORTO.get(DIVISIONES[top][1], DIVISIONES[top][1])} "
                    f"({nf(proy['incidencias'][top], 2)} ppts).")
    top2 = sorted(range(len(DIVISIONES)), key=lambda i: inc[m][i], reverse=True)[:2]
    nombres = [f"{CORTO.get(DIVISIONES[i][1], DIVISIONES[i][1])} ({nf(inc[m][i], 2)} ppts)" for i in top2]
    resumen = (f"**IPC de {mes_txt(m)} se ubicó en {nf(v)}% m/m{comp}.** El registro del mes se explicó "
               f"principalmente por la incidencia de {nombres[0]} y {nombres[1]}.")
    return {"parrafo": f"**{lead}**{detalle}{proy_txt}", "resumen": resumen}


# ------------------------------------------------------------------ Fig. 1
def incidencias_mm(meses=13):
    inc, var = incidencias()
    sel = sorted(inc)[-int(meses):]
    ali = [inc[m][0] for m in sel]
    tra = [inc[m][6] for m in sel]
    tot = [var[m] for m in sel]
    resto = [t - a - b for t, a, b in zip(tot, ali, tra)]
    m = sel[-1]
    spec = {
        "kind": "chart", "chart_type": "combo", "template": "inf_incidencias", "template_informe": "inf_incidencias",
        "title": "IPC total", "subtitle": "(var. %, m/m)", "titulo_informe": "IPC total (var. %, m/m)",
        "slide_title": "Incidencias en el IPC", "source": "Fuente: INE (vía BCCh) y Valtin (incidencias).",
        "cat_type": "date", "categories": [x.isoformat() for x in sel],
        "series": [{"name": "Resto", "values": [r(x) for x in resto], "type": "bar"},
                   {"name": "Transporte", "values": [r(x) for x in tra], "type": "bar"},
                   {"name": "Alimentos y Bebidas no alcohólicas", "values": [r(x) for x in ali], "type": "bar"},
                   {"name": "IPC total", "values": [r(x) for x in tot], "type": "line", "number_format": "0.0"}],
        "number_format": "0.00", "stacked": True, "as_of": f"IPC {mes_label(m)}", "params": {"meses": int(meses)},
    }
    spec["informe"] = _texto_incidencias(m, inc, var)
    return spec


def _texto_incidencias(m, inc, var):
    vals = inc[m]
    orden = sorted(range(len(vals)), key=lambda i: vals[i], reverse=True)
    a, b = orden[:2]
    total = var[m]
    nombre = lambda i: CORTO.get(DIVISIONES[i][1], DIVISIONES[i][1])  # noqa: E731
    share = (vals[a] + vals[b]) / total if total > 0.05 else 0
    grado = "casi completamente" if share >= 0.85 else "principalmente" if share >= 0.6 else "en parte"
    lead = (f"Por divisiones, el registro del mes se explicó {grado} por la incidencia de {nombre(a)} "
            f"({nf(vals[a], 2)} ppts) y {nombre(b)} ({nf(vals[b], 2)} ppts) {{ref}}.")
    negs = [i for i in sorted(range(len(vals)), key=lambda i: vals[i]) if vals[i] <= -0.02][:2]
    det = ""
    if negs:
        det = " En contraste, " + " y ".join(f"{nombre(i)} ({nf(vals[i], 2)} ppts)" for i in negs) + \
              (" restaron" if len(negs) > 1 else " restó") + " al registro del mes."
    # Alimentos y Transporte en los últimos 12 meses
    ult = sorted(inc)[-12:]
    acum_a = sum(inc[x][0] for x in ult)
    acum_t = sum(inc[x][6] for x in ult)
    det += (f" En los últimos doce meses, Alimentos acumula una incidencia de {nf(acum_a, 2)} ppts y "
            f"Transporte de {nf(acum_t, 2)} ppts.")
    resumen = (f"**El IPC de {mes_txt(m)} se explicó {grado} por {nombre(a)} ({nf(vals[a], 2)} ppts) y "
               f"{nombre(b)} ({nf(vals[b], 2)} ppts).**")
    return {"parrafo": f"**{lead}**{det}", "resumen": resumen}


# ------------------------------------------------------------------ Fig. 2
def bienes_sensibles(anos=3):
    datos = {d(k): v for k, v in (manual.load("bienes_sensibles", {}) or {}).items()}
    if not datos:
        raise RuntimeError("No hay datos de bienes sensibles (importa el Excel de figuras, hoja 'Fig. 2').")
    ultimo = max(datos)
    years = list(range(ultimo.year - int(anos) + 1, ultimo.year + 1))
    spec = {
        "kind": "chart", "chart_type": "line", "template": "inf_bienes_sensibles", "template_informe": "inf_bienes_sensibles",
        "title": "Bienes sensibles a eventos de descuentos masivos", "subtitle": "(var. %, m/m)",
        "titulo_informe": "Bienes sensibles a eventos de descuentos masivos (var. %, m/m)",
        "slide_title": "Eventos de descuentos masivos", "source": "Fuente: INE y Valtin.",
        "categories": MESES,
        "series": [{"name": str(y), "values": [r(datos.get(datetime.date(y, i + 1, 1))) for i in range(12)]} for y in years],
        "number_format": "0.00", "as_of": mes_label(ultimo), "params": {"anos": int(anos)},
    }
    spec["informe"] = _texto_sensibles(ultimo, datos)
    return spec


def _texto_sensibles(m, datos):
    v = datos[m]
    inc = v * PESO_SENSIBLES
    verbo = "habrían restado" if inc < 0 else "habrían sumado"
    lead = (f"Bienes sensibles a eventos de descuentos masivos {verbo} {nf(abs(inc), 2)} ppts al IPC de "
            f"{mes_txt(m)} {{ref}}.")
    det = f" Este conjunto de productos registró una variación de {nf(v, 2)}% m/m en el mes"
    prev = datos.get(m.replace(year=m.year - 1))
    if prev is not None:
        if v < 0 and prev < 0:
            det += (f", una caída {'mayor' if v < prev else 'menor'} que la observada el año pasado "
                    f"({nf(prev, 2)}% m/m)")
        else:
            det += f", que se compara con {nf(prev, 2)}% m/m en {mes_txt(m)} de {m.year - 1}"
    det += "."
    hist = [datos[x] for x in datos if x.month == m.month and x.year < m.year]
    if len(hist) >= 3:
        prom = sum(hist) / len(hist)
        det += (f" En promedio, desde {min(x.year for x in datos if x.month == m.month)} este grupo ha variado "
                f"{nf(prom, 2)}% m/m en los meses de {mes_txt(m)}.")
    det += (f" **Cabe señalar que el conjunto de productos sensibles a este tipo de eventos representaría en torno a "
            f"{nf(PESO_SENSIBLES * 100, 0)}% de la canasta.**")
    resumen = (f"**Eventos de descuentos masivos {verbo} {nf(abs(inc), 2)} ppts al IPC de {mes_txt(m)}.** "
               f"Los bienes sensibles a estos eventos variaron {nf(v, 2)}% m/m.")
    return {"parrafo": f"**{lead}**{det}", "resumen": resumen}


# ------------------------------------------------------------------ textos de gráficos de otras secciones
def texto_ipc_forwards(spec):
    """Fig. 3 del informe: IPC efectivo y la trayectoria en forwards."""
    cats = [d(c) for c in spec["categories"]]
    efect = next(s for s in spec["series"] if s["name"] == "Efectivo")["values"]
    curvas = [s for s in spec["series"] if s["name"] != "Efectivo"]
    ult_ef = max(i for i, v in enumerate(efect) if v is not None)
    m_ef = cats[ult_ef]
    dic = datetime.date(m_ef.year if m_ef.month < 12 else m_ef.year + 1, 12, 1)
    if dic not in cats:
        return None
    k = cats.index(dic)
    hoy, antes = curvas[0]["values"][k], (curvas[1]["values"][k] if len(curvas) > 1 else None)
    if hoy is None:
        return None
    if antes is None or abs(round(hoy, 1) - round(antes, 1)) < 0.05:
        verbo, mov = "se mantuvieron en", "se mantiene en"
    elif hoy > antes:
        verbo, mov = "aumentaron a", "se ubicó en"
    else:
        verbo, mov = "disminuyeron a", "se ubicó en"
    lead = (f"Expectativas de inflación en precios *forwards* {verbo} {nf(hoy)}% para diciembre de {dic.year} {{ref}}.")
    det = ""
    if antes is not None:
        det = (f" Hace un mes, el mercado proyectaba una inflación de {nf(antes)}% a/a para diciembre de {dic.year}, "
               f"la que {mov} {nf(hoy)}% a/a tras el registro de inflación de {mes_txt(m_ef)}.")
    fut = [(cats[i], v) for i, v in enumerate(curvas[0]["values"]) if v is not None and cats[i] > m_ef]
    if fut:
        pico = max(fut, key=lambda x: x[1])
        if pico[1] > max(hoy, efect[ult_ef]) + 0.1:
            det += (f" Cabe señalar que se espera que la inflación alcance un *peak* de {nf(pico[1])}% en "
                    f"{mes_txt(pico[0])} de {pico[0].year}.")
        fin = fut[-1]
        det += f" Hacia {mes_txt(fin[0])} de {fin[0].year}, los *forwards* anticipan una inflación de {nf(fin[1])}% a/a."
    resumen = f"**Expectativas de inflación en precios *forwards* {verbo} {nf(hoy)}% para diciembre de {dic.year}.**"
    if fut and pico[1] > max(hoy, efect[ult_ef]) + 0.1:
        resumen += f" Se anticipa un *peak* de {nf(pico[1])}% en {mes_txt(pico[0])} de {pico[0].year}."
    return {"parrafo": f"**{lead}**{det}", "resumen": resumen}


def texto_combustibles(spec):
    cats = [d(c) for c in spec["categories"]]
    g93, g97, die = [s["values"] for s in spec["series"]]
    i = len(cats) - 1
    j = max((k for k in range(i) if (g93[k], die[k]) != (g93[i], die[i])), default=None)
    if j is None:
        return None
    d93, ddi = g93[i] - g93[j], die[i] - die[j]
    sube = d93 + ddi > 0

    def cambio(x):
        return f"subieron ${nf(x, 0)}" if x > 0.5 else f"bajaron ${nf(-x, 0)}" if x < -0.5 else "se mantuvieron"

    lead = (f"Precios mayoristas de combustibles {'subieron' if sube else 'bajaron'} el {cats[i].day} de "
            f"{mes_txt(cats[i])} {{ref}}.")
    det = (f" Las gasolinas {cambio(d93)} por litro y el diésel {cambio(ddi).replace('subieron', 'subió').replace('bajaron', 'bajó').replace('se mantuvieron', 'se mantuvo')}"
           f"{' por litro' if abs(ddi) > 0.5 else ''}, con lo que la gasolina 93 se ubicó en ${nf(g93[i], 0)}/lt, la 97 en "
           f"${nf(g97[i], 0)}/lt y el diésel en ${nf(die[i], 0)}/lt.")
    ene = next((k for k in range(len(cats)) if cats[k].year == cats[i].year), 0)
    if ene < i:
        a93, adi = g93[i] - g93[ene], die[i] - die[ene]
        verbo = lambda x: "un alza" if x > 0 else "una baja"  # noqa: E731
        det += (f" En lo que va de {cats[i].year}, las gasolinas acumulan {verbo(a93)} de ${nf(abs(a93), 0)} por litro"
                f" y el diésel {verbo(adi)} de ${nf(abs(adi), 0)} por litro.")
    resumen = (f"**Precios de combustibles {'subieron' if sube else 'bajaron'} el {cats[i].day} de {mes_txt(cats[i])}.** "
               f"Las gasolinas {cambio(d93)} por litro y el diésel "
               f"{cambio(ddi).replace('subieron', 'subió').replace('bajaron', 'bajó').replace('se mantuvieron', 'se mantuvo')}"
               f"{' por litro' if abs(ddi) > 0.5 else ''}.")
    return {"parrafo": f"**{lead}**{det}", "resumen": resumen}


def texto_tabla_forwards(spec):
    filas = spec["rows"]
    if len(filas) < 2:
        return None
    (m1, v1, _), (m2, v2, _) = filas[0], filas[1]
    dic = next((f for f in filas if f[0].startswith("dic")), None)
    lead = (f"*Forwards* anticipan una inflación de {v1.replace('.', ',')}% m/m para {m1} y de "
            f"{v2.replace('.', ',')}% m/m para {m2} {{ref}}.")
    det = f" Con esto, la inflación anual se ubicaría en {dic[2].replace('.', ',')}% en {dic[0]}." if dic else ""
    resumen = f"***Forwards* anticipan una inflación de {v1.replace('.', ',')}% m/m para {m1}.**"
    return {"parrafo": f"**{lead}**{det}", "resumen": resumen}


def _decimales(spec):
    fmt = str(spec.get("number_format") or "0.0")
    return len(fmt.split(".")[1].rstrip("%")) if "." in fmt else 0


def texto_generico(spec):
    """Para gráficos sin redacción propia: último dato de cada serie (series en
    el tiempo) o el mayor y el menor valor (categorías)."""
    titulo = " ".join(x for x in [spec.get("title", ""), spec.get("subtitle", "")] if x)
    if spec.get("kind") != "chart" or not spec.get("series"):
        return {"parrafo": f"**{titulo} {{ref}}.**", "resumen": f"**{titulo}.**"}
    cats = spec.get("categories") or []
    dec = _decimales(spec)
    partes = []
    if spec.get("cat_type") == "date":
        for s in spec["series"][:3]:
            idx = [i for i, v in enumerate(s["values"]) if v is not None]
            if idx:
                i = idx[-1]
                partes.append(f"{s['name']} se ubicó en {nf(s['values'][i], dec)} en {mes_txt(cats[i])} de {d(cats[i]).year}")
    else:
        hojas = [it for g in cats for it in g["items"]] if cats and isinstance(cats[0], dict) else cats
        s = spec["series"][0]
        pares = [(hojas[i], v) for i, v in enumerate(s["values"]) if v is not None and i < len(hojas)]
        if len(pares) >= 2:
            hi, lo = max(pares, key=lambda x: x[1]), min(pares, key=lambda x: x[1])
            partes.append(f"el mayor valor de {s['name']} corresponde a {hi[0]} ({nf(hi[1], dec)}) y el menor a "
                          f"{lo[0]} ({nf(lo[1], dec)})")
    det = (" " + "; ".join(partes) + ".") if partes else ""
    if det:
        det = det[0] + det[1].upper() + det[2:]
    return {"parrafo": f"**{titulo} {{ref}}.**{det}", "resumen": f"**{titulo}.**{det}"}


TEXTOS = {"ipc_forwards": texto_ipc_forwards, "combustibles": texto_combustibles,
          "ipc_forwards_tabla": texto_tabla_forwards}

# plantillas propias del informe para gráficos de otras secciones (formato del Reporte de Inflación)
PLANTILLA_INFORME = {"ipc_forwards": "ipc_forwards", "combustibles": "combustibles"}


def proponer(chart_id, spec):
    """Agrega al spec la redacción propuesta y la plantilla del informe."""
    if chart_id in PLANTILLA_INFORME:
        spec.setdefault("template_informe", PLANTILLA_INFORME[chart_id])
    spec.setdefault("titulo_informe", " ".join(x for x in [spec.get("title", ""), spec.get("subtitle", "")] if x))
    if "informe" not in spec:
        try:
            spec["informe"] = (TEXTOS.get(chart_id) or texto_generico)(spec) or texto_generico(spec)
        except Exception:
            spec["informe"] = texto_generico(spec)
    return spec
