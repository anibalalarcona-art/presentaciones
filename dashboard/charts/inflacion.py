"""
Inflación: IPC efectivo (INE, vía BCCh) y la trayectoria implícita en los
forwards de inflación (Bloomberg: hojas "IPC forwards" / "Gráfico fwr", y la
historia diaria de la hoja MINF; ver charts/curvas.py).

Cada curva de forwards trae la variación mensual esperada para los meses
siguientes, a una fecha de dato. Se encadena sobre el último índice que se
conocía a esa fecha y se calcula la variación a 12 meses contra el índice
efectivo (o contra el proyectado, si ese mes también era proyección).
"""
import math

from charts import curvas as cv
from charts.redaccion import mes_txt
from charts.util import add_months, d, dia_mes, fecha_txt, mes_label, r
from sources import series

S_IPC = "F074.IPC.IND.Z.2023.C.M"


def _ipc():
    return {d(k).replace(day=1): v for k, v in series.bcch(S_IPC).items()}


def _curva(raw):
    """Curva importada -> (último mes efectivo a esa fecha, {mes: var_mensual}).
    La primera celda de la hoja puede ser el índice efectivo (ancla): se omite."""
    pts = sorted((d(k), v) for k, v in raw.items())
    if pts and pts[0][1] > 20:  # es un nivel de índice, no una variación mensual
        anchor, pts = pts[0][0], pts[1:]
    else:
        anchor = add_months(pts[0][0], -1)
    return anchor, dict(pts)


def trayectoria(ipc, raw, efectivo_hasta=None):
    """{mes: var_12m} de una curva de forwards, desde su ancla. Con
    efectivo_hasta (un mes con IPC publicado después de la fecha de la curva),
    se ancla en ese IPC efectivo y la curva se usa sólo para los meses siguientes."""
    anchor, mm = _curva(raw)
    if efectivo_hasta and efectivo_hasta > anchor and efectivo_hasta in ipc:
        anchor = efectivo_hasta
    idx = {anchor: ipc[anchor]}
    m = anchor
    while add_months(m, 1) in mm:
        nxt = add_months(m, 1)
        idx[nxt] = idx[m] * (1 + mm[nxt] / 100)
        m = nxt
    out = {}
    for m, v in idx.items():
        base = add_months(m, -12)
        b = ipc.get(base) if base <= anchor else idx.get(base)
        if b:
            out[m] = (v / b - 1) * 100
    return anchor, out, mm


def _vintages(n=3, comparar="1m_ref", ipc=None):
    curvas = cv.todas("ipc_forwards", prefiere_suelta=True)
    if ipc is not None:  # sólo curvas cuyo último IPC efectivo ya está en la caché
        curvas = {f: c for f, c in curvas.items() if _curva(c)[0] in ipc}
    if not curvas:
        raise RuntimeError("No hay forwards de inflación cargados (importa la planilla con la hoja 'IPC forwards' o 'MINF').")
    # la última y dos de comparación (por defecto: hace un mes y la referencia guardada)
    return curvas, cv.elegir(curvas, comparar, cv.referencia("ipc_forwards"))[:n]


def ipc_forwards(desde="2024-01", comparar="1m_ref"):
    ipc = _ipc()
    curvas, fechas = _vintages(3, comparar, ipc)
    tray = {f: trayectoria(ipc, curvas[f])[1] for f in fechas}
    meses_ipc = sorted(ipc)
    fin = max(max(t) for t in tray.values())
    meses = []
    m = d(f"{desde}-01")
    while m <= fin:
        meses.append(m)
        m = add_months(m, 1)
    efectivo = [r((ipc[m] / ipc[add_months(m, -12)] - 1) * 100) if m in ipc and add_months(m, -12) in ipc else None
                for m in meses]
    return {
        "kind": "chart", "chart_type": "line", "template": "ipc_forwards",
        "title": "IPC efectivo y futuros (var. %, a/a)", "subtitle": "",
        "slide_title": "Forwards de inflación",
        "source": "Fuente: Bloomberg e INE.",
        "source_informe": f"Fuente: INE, Bloomberg, al {fecha_txt(fechas[0])}.",
        "cat_type": "date", "categories": [m.isoformat() for m in meses],
        "series": [{"name": cv.etiqueta(f, fechas[0]), "values": [r(tray[f].get(m)) for m in meses]} for f in fechas]
        + [{"name": "Efectivo", "values": efectivo}],
        "number_format": "0.0", "as_of": f"IPC {mes_label(meses_ipc[-1])}, forwards {dia_mes(fechas[0])}",
        "params": {"desde": desde, "comparar": comparar},
        # el eje parte en el entero bajo el mínimo (como el informe), no en 0
        "axis": {"min": math.floor(min(v for v in efectivo + [x for t in tray.values() for x in t.values()] if v is not None))},
    }


def tabla_forwards(meses=18):
    ipc = _ipc()
    curvas, fechas = _vintages(1, ipc=ipc)
    # si el INE publicó un IPC después de la curva, ese mes ya no es forward:
    # la tabla parte en el mes siguiente y la var. a/a se encadena desde el efectivo
    ultimo = max(ipc)
    anchor, yoy, mm = trayectoria(ipc, curvas[fechas[0]], efectivo_hasta=ultimo)
    filas = [m for m in sorted(mm) if m > anchor][:int(meses)]
    nota = f" Var. a/a desde el IPC efectivo de {mes_txt(anchor)}." if anchor > _curva(curvas[fechas[0]])[0] else ""
    return {
        "kind": "table", "template": "ipc_forwards_tabla",
        "title": "Forwards de inflación", "slide_title": "Forwards de inflación",
        "source": "Fuente: Bloomberg e INE.",
        "source_informe": f"Fuente: Bloomberg, al {fecha_txt(fechas[0])}.{nota}",
        "columns": ["", "Var. %, m/m", "Var. %, a/a"],
        "rows": [[mes_label(m), f"{mm[m]:.2f}", f"{yoy[m]:.1f}"] for m in filas],
        "row_bold": [m.month == 12 for m in filas],
        "as_of": dia_mes(fechas[0]),
    }
