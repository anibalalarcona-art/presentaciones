"""
Finanzas públicas: Gobierno Central Total (BCCh, base devengada) y PIB nominal.

Reproduce las hojas "Balance 2", "Balance" y "Gasto" de los Excel de
trabajo (ver METODOLOGIA.md, sección Fiscal):

  Ingresos    F051.BT02.FLU.C.D.CLP.M   total de ingresos (millones $)
  Gastos      F051.BT03.FLU.C.D.CLP.M   total gastos (millones $)
  Corriente   F051.AT02.FLU.C.D.CLP.M   gastos (transacciones que afectan el patrimonio)
  Capital     F051.BT01.FLU.C.D.CLP.M   adquisición neta de activos no financieros
  PIB nominal F032.PIB.FLU.N.CLP.EP18.Z.Z.0.T  trimestral, miles de millones $ (x1000)
  IPC         F074.IPC.IND.Z.2023.C.M   para deflactar el gasto
"""
import datetime

import manual
from charts.util import MESES, add_months, axis_bounds, d, mes_label, r
from sources import series

S_ING = "F051.BT02.FLU.C.D.CLP.M"
S_GAS = "F051.BT03.FLU.C.D.CLP.M"
S_CORR = "F051.AT02.FLU.C.D.CLP.M"
S_CAP = "F051.BT01.FLU.C.D.CLP.M"
S_PIB = "F032.PIB.FLU.N.CLP.EP18.Z.Z.0.T"
S_IPC = "F074.IPC.IND.Z.2023.C.M"
FUENTES_BCCH = [(S_ING, "2012-01-01"), (S_GAS, "2012-01-01"), (S_CORR, "2012-01-01"), (S_CAP, "2012-01-01"),
                (S_PIB, "2011-01-01"), (S_IPC, "2012-01-01")]
SOURCE = "Fuente: Elaboración propia en base a Dipres y BCCh."


def _m(sid):
    return {d(k).replace(day=1): v for k, v in series.bcch(sid).items()}


def tabla_mensual():
    """Una fila por mes con datos fiscales: ingresos, gastos, balance, PIB
    mensual (G), PIB anual móvil (F), balance acumulado en el año (% PIB, K)
    y promedios móviles de 12 meses (% PIB: N ingresos, O gastos, P balance)."""
    ing, gas = _m(S_ING), _m(S_GAS)
    pib_q = {d(k).replace(day=1): v * 1000 for k, v in series.bcch(S_PIB).items()}  # inicio de trimestre
    sup = manual.supuestos()
    months = sorted(m for m in ing if m in gas and m >= datetime.date(2013, 1, 1))
    qstart = lambda m: datetime.date(m.year, 3 * ((m.month - 1) // 3) + 1, 1)  # noqa: E731

    # PIB trimestral, extendido con el supuesto para trimestres aún no publicados
    last_pub = max(pib_q)
    E, estimado = dict(pib_q), set()
    q = last_pub
    while q < qstart(months[-1]):
        nq = add_months(q, 3)
        E[nq] = E[q] * (1 + sup["pib_trim_faltante_tt"] / 100)
        estimado.add(nq)
        q = nq

    def annual(qs):  # PIB de los 4 trimestres que terminan en qs (publicados)
        return sum(E[add_months(qs, -3 * k)] for k in range(4))

    rows = []
    for m in months:
        qs = qstart(m)
        G = E[qs] / 3
        if qs in estimado:
            F = annual(last_pub) * (1 + sup["pib_anual_faltante"] / 100)
        else:
            F = annual(qs)
        rows.append({"mes": m, "ing": ing[m], "gas": gas[m], "bal": ing[m] - gas[m], "G": G, "F": F,
                     "pib_estimado": qs in estimado})
    for i, row in enumerate(rows):
        ytd = sum(x["bal"] for x in rows[:i + 1] if x["mes"].year == row["mes"].year)
        row["K"] = ytd / row["F"] * 100
        if i >= 11:
            w = rows[i - 11:i + 1]
            g12 = sum(x["G"] for x in w)
            row["N"] = sum(x["ing"] for x in w) / g12 * 100
            row["O"] = sum(x["gas"] for x in w) / g12 * 100
            row["P"] = sum(x["bal"] for x in w) / g12 * 100
    return rows


def _nota_pib(rows):
    est = sorted({x["mes"] for x in rows if x["pib_estimado"]})
    if not est:
        return ""
    sup = manual.supuestos()
    return (f"PIB nominal de {mes_label(est[0])} a {mes_label(est[-1])} estimado "
            f"(+{sup['pib_trim_faltante_tt']:g}% t/t). ")


def ingresos_gastos(anos=4):
    rows = [x for x in tabla_mensual() if "N" in x]
    rows = rows[-(int(anos) * 12 - 1):]
    return {
        "kind": "chart", "chart_type": "line", "template": "fiscal_ingresos_gastos",
        "title": "Ingresos y Gastos del Gobierno Central", "subtitle": "(% del PIB, acumulado en 12 meses)",
        "slide_title": "Balance Fiscal", "source": _nota_pib(rows) + SOURCE,
        "cat_type": "date", "categories": [x["mes"].isoformat() for x in rows],
        "series": [{"name": "Ingresos efectivos", "values": [r(x["N"]) for x in rows]},
                   {"name": "Gasto", "values": [r(x["O"]) for x in rows]}],
        "number_format": "0.0", "as_of": mes_label(rows[-1]["mes"]),
        "axis": axis_bounds([x["N"] for x in rows], [x["O"] for x in rows]),
    }


def balance_12m(anos=4):
    rows = [x for x in tabla_mensual() if "P" in x]
    rows = rows[-(int(anos) * 12 - 1):]
    return {
        "kind": "chart", "chart_type": "bar", "template": "fiscal_balance_12m",
        "title": "Balance Efectivo del Gobierno Central", "subtitle": "(% del PIB, acumulado en 12 meses)",
        "slide_title": "Balance Fiscal", "source": _nota_pib(rows) + SOURCE,
        "cat_type": "date", "categories": [x["mes"].isoformat() for x in rows],
        "series": [{"name": "Déficit", "values": [r(x["P"]) for x in rows]}],
        "number_format": "0.0", "as_of": mes_label(rows[-1]["mes"]),
    }


def balance_acumulado(base_desde=2014, base_hasta=2019):
    """Balance acumulado en el año (% del PIB) mes a mes: los últimos 3 años
    contra el rango (mín-máx) y el promedio de un período base."""
    rows = tabla_mensual()
    K = {(x["mes"].year, x["mes"].month): x["K"] for x in rows}
    last = rows[-1]["mes"]
    base = range(int(base_desde), int(base_hasta) + 1)
    mins, rng, prom = [], [], []
    for m in range(1, 13):
        vals = [K[(y, m)] for y in base if (y, m) in K]
        mins.append(r(min(vals)))
        rng.append(r(max(vals) - min(vals)))
        prom.append(r(sum(vals) / len(vals)))
    years = [last.year, last.year - 1, last.year - 2]
    per_year = {y: [r(K.get((y, m))) for m in range(1, 13)] for y in years}
    etiqueta = f"{base_desde}-{str(base_hasta)[-2:]}"
    return {
        "kind": "chart", "chart_type": "combo", "template": "fiscal_balance_acumulado",
        "title": "Balance efectivo acumulado (% PIB)", "subtitle": "",
        "slide_title": "Balance Fiscal", "source": _nota_pib(rows) + SOURCE,
        "categories": MESES,
        "series": [
            {"name": "Mín", "values": mins, "type": "area", "role": "band_base"},
            {"name": f"Rango {etiqueta}", "values": rng, "type": "area", "role": "band"},
            {"name": str(years[0]), "values": per_year[years[0]], "type": "line"},
            {"name": str(years[1]), "values": per_year[years[1]], "type": "line"},
            {"name": str(years[2]), "values": per_year[years[2]], "type": "line"},
            {"name": f"Promedio {etiqueta}", "values": prom, "type": "line", "dash": True},
        ],
        "number_format": "0.0", "as_of": mes_label(last),
        "params": {"base_desde": int(base_desde), "base_hasta": int(base_hasta)},
    }


def gasto(meses=8):
    """Crecimiento real anual del gasto (total, corriente, de capital): cada
    mes contra el mismo mes del año anterior, deflactado por el IPC."""
    ipc = _m(S_IPC)
    sers = {k: _m(s) for k, s in (("tot", S_GAS), ("cor", S_CORR), ("cap", S_CAP))}
    ms = sorted(m for m in sers["tot"] if m in ipc and add_months(m, -12) in sers["tot"] and add_months(m, -12) in ipc
                and m in sers["cor"] and m in sers["cap"])[-int(meses):]

    def g(k, m):
        p = add_months(m, -12)
        return (sers[k][m] / sers[k][p]) / (ipc[m] / ipc[p]) * 100 - 100

    return {
        "kind": "chart", "chart_type": "bar", "template": "fiscal_gasto",
        "title": "Crecimiento anual del gasto", "subtitle": "(var. % real, a/a)",
        "slide_title": "Balance Fiscal", "source": SOURCE,
        "categories": [mes_label(m, cap=True) for m in ms],
        "series": [{"name": "Gasto total", "values": [r(g("tot", m)) for m in ms]},
                   {"name": "Gasto corriente", "values": [r(g("cor", m)) for m in ms]},
                   {"name": "Gasto de capital", "values": [r(g("cap", m)) for m in ms]}],
        "number_format": "0.0", "as_of": mes_label(ms[-1]),
    }
