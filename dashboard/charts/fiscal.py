"""
Finanzas públicas: Gobierno Central Total (BCCh, base devengada) y PIB nominal.

Reproduce las hojas "Balance 2", "Balance" y "Gasto" de los Excel de
trabajo (ver METODOLOGIA.md, sección Fiscal):

  Ingresos    F051.BT02.FLU.C.D.CLP.M   total de ingresos (millones $)
  Gastos      F051.BT03.FLU.C.D.CLP.M   total gastos (millones $)
  Corriente   F051.AT02.FLU.C.D.CLP.M   gastos (transacciones que afectan el patrimonio)
  Capital     total gastos - gastos corrientes = inversión + transferencias de
              capital (definición de Dipres; F051.BT01, la adquisición NETA de
              activos no financieros, descuenta además la venta de activos)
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
S_PIB = "F032.PIB.FLU.N.CLP.EP18.Z.Z.0.T"
S_IPC = "F074.IPC.IND.Z.2023.C.M"
FUENTES_BCCH = [(S_ING, "2012-01-01"), (S_GAS, "2012-01-01"), (S_CORR, "2012-01-01"),
                (S_PIB, "2011-01-01"), (S_IPC, "2012-01-01")]
SOURCE = "Fuente: Elaboración propia en base a Dipres y BCCh."


def _m(sid):
    """Serie mensual del BCCh, completada con los meses que el BCCh aún no carga y
    que Dipres ya publicó en su Informe de Ejecución ("fiscal_dipres" en
    data/manual: {serie: {mes: millones $}}). El BCCh manda cuando trae el mes."""
    out = {d(k).replace(day=1): v for k, v in (manual.load("fiscal_dipres", {}) or {}).get(sid, {}).items()}
    out.update({d(k).replace(day=1): v for k, v in series.bcch(sid).items()})
    return out


def tabla_mensual():
    """Una fila por mes con datos fiscales: ingresos, gastos, balance, PIB anual
    del año del mes (F), balance acumulado en el año (% PIB, K) y flujos
    acumulados en 12 meses móviles (% PIB: N ingresos, O gastos, P balance).

    Misma metodología que los Informes de Ejecución de Dipres:
      * el denominador es el PIB nominal ANUAL de cada año: la suma de sus 4
        trimestres cuando el BCCh ya los publicó; si no, el estimado del último
        IFP (supuesto "pib_anual_ifp"); a falta de ambos, el último año móvil
        publicado x (1 + "pib_anual_faltante" %);
      * acumulado en el año (K) = flujo acumulado / PIB anual de ese año;
      * 12 meses móviles (N, O, P) = flujo de 12 meses / suma de 12 PIB
        mensuales, donde el PIB mensual es el PIB anual de su año / 12 (en
        diciembre coincide con el PIB del año)."""
    ing, gas = _m(S_ING), _m(S_GAS)
    pib_q = {d(k).replace(day=1): v * 1000 for k, v in series.bcch(S_PIB).items()}  # inicio de trimestre
    sup = manual.supuestos()
    ifp = {int(k): v * 1000 for k, v in (sup.get("pib_anual_ifp") or {}).items()}
    months = sorted(m for m in ing if m in gas and m >= datetime.date(2013, 1, 1))
    last_pub = max(pib_q)

    def movil(qs):  # PIB de los 4 trimestres que terminan en qs
        return sum(pib_q[add_months(qs, -3 * k)] for k in range(4))

    anual, origen = {}, {}
    for y in sorted({m.year for m in months}):
        qs = [datetime.date(y, mm, 1) for mm in (1, 4, 7, 10)]
        if all(q in pib_q for q in qs):
            anual[y], origen[y] = sum(pib_q[q] for q in qs), "bcch"
        elif y in ifp:
            anual[y], origen[y] = ifp[y], "ifp"
        else:
            anual[y], origen[y] = movil(last_pub) * (1 + sup["pib_anual_faltante"] / 100), "supuesto"

    rows = []
    for m in months:
        rows.append({"mes": m, "ing": ing[m], "gas": gas[m], "bal": ing[m] - gas[m],
                     "F": anual[m.year], "G": anual[m.year] / 12, "pib_origen": origen[m.year]})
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
    notas = []
    for y in sorted({x["mes"].year for x in rows if x["pib_origen"] != "bcch"}):
        x = next(x for x in rows if x["mes"].year == y)
        mm = f"{x['F'] / 1000:,.0f}".replace(",", ".")
        if x["pib_origen"] == "ifp":
            notas.append(f"PIB nominal {y}: estimado del IFP de Dipres (${mm} miles de millones). ")
        else:
            sup = manual.supuestos()
            notas.append(f"PIB nominal {y} estimado (+{sup['pib_anual_faltante']:g}% sobre el último año móvil). ")
    return "".join(notas)


def ingresos_gastos(anos=4):
    rows = [x for x in tabla_mensual() if "N" in x]
    rows = rows[-(int(anos) * 12 - 1):]
    return {
        "kind": "chart", "chart_type": "line", "template": "fiscal_ingresos_gastos",
        "title": "Ingresos y Gastos del Gobierno Central", "subtitle": "(% del PIB, acumulado en 12 meses)",
        "slide_title": "Balance Fiscal", "source": SOURCE, "source_informe": _nota_pib(rows) + SOURCE,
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
        "slide_title": "Balance Fiscal", "source": SOURCE, "source_informe": _nota_pib(rows) + SOURCE,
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
        "slide_title": "Balance Fiscal", "source": SOURCE, "source_informe": _nota_pib(rows) + SOURCE,
        "categories": MESES,
        "series": [
            {"name": "Mín", "values": mins, "type": "area", "role": "band_base"},
            {"name": f"Rango {etiqueta}", "values": rng, "type": "area", "role": "band"},
            # número en el último dato (en el PowerPoint, el rótulo suelto de la plantilla)
            {"name": str(years[0]), "values": per_year[years[0]], "type": "line", "labels_last": True},
            {"name": str(years[1]), "values": per_year[years[1]], "type": "line"},
            {"name": str(years[2]), "values": per_year[years[2]], "type": "line"},
            {"name": f"Promedio {etiqueta}", "values": prom, "type": "line", "dash": True},
        ],
        "number_format": "0.0", "as_of": mes_label(last),
        "params": {"base_desde": int(base_desde), "base_hasta": int(base_hasta)},
    }


def gasto(meses=8):
    """Crecimiento real anual del gasto (total, corriente, de capital): cada
    mes contra el mismo mes del año anterior, deflactado por el IPC. Gasto de
    capital = total - corriente (inversión + transferencias de capital), como
    en los Informes de Ejecución de Dipres."""
    ipc = _m(S_IPC)
    sers = {k: _m(s) for k, s in (("tot", S_GAS), ("cor", S_CORR))}
    sers["cap"] = {m: v - sers["cor"][m] for m, v in sers["tot"].items() if m in sers["cor"]}
    ms = sorted(m for m in sers["tot"] if m in ipc and add_months(m, -12) in sers["tot"] and add_months(m, -12) in ipc
                and m in sers["cor"] and m in sers["cap"])[-int(meses):]

    def g(k, m):
        p = add_months(m, -12)
        return (sers[k][m] / sers[k][p]) / (ipc[m] / ipc[p]) * 100 - 100

    return {
        "kind": "chart", "chart_type": "bar", "template": "fiscal_gasto",
        "title": "Crecimiento anual del gasto", "subtitle": "(var. % real, a/a)",
        "slide_title": "Balance Fiscal", "source": SOURCE,
        "categories": [mes_label(m) for m in ms],
        "series": [{"name": "Gasto total", "values": [r(g("tot", m)) for m in ms]},
                   {"name": "Gasto corriente", "values": [r(g("cor", m)) for m in ms]},
                   {"name": "Gasto de capital", "values": [r(g("cap", m)) for m in ms]}],
        "number_format": "0.0", "as_of": mes_label(ms[-1]),
        "rotulos_siempre": True,  # los números van siempre (en vertical y más chicos si no caben)
    }
