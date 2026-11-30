"""
Mercado laboral: creación de empleo formal / informal (INE, Encuesta
Nacional de Empleo, trimestres móviles, total nacional).

  ocupados          INE DF_OCU_SEXO      (personas)
  ocupados informal INE DF_OCUINF_SEXO   (personas)
  formal = ocupados - informal; variación en miles contra 12 meses antes.
"""
from charts.util import add_months, d, mes_label, r
from sources import series

DF_OCU = "DF_OCU_SEXO"
DF_INF = "DF_OCUINF_SEXO"
FUENTES_INE = [DF_OCU, DF_INF]


def empleo(desde="2024-01"):
    tot = {d(k): v / 1000 for k, v in series.ine(DF_OCU).items()}
    inf = {d(k): v / 1000 for k, v in series.ine(DF_INF).items()}
    meses = sorted(m for m in tot if m in inf and add_months(m, -12) in tot and add_months(m, -12) in inf
                   and m >= d(f"{desde}-01"))
    formal = lambda m: tot[m] - inf[m]  # noqa: E731
    vf = [formal(m) - formal(add_months(m, -12)) for m in meses]
    vi = [inf[m] - inf[add_months(m, -12)] for m in meses]
    return {
        "kind": "chart", "chart_type": "combo", "template": "empleo",
        "title": "Creación de empleo", "subtitle": "(var. en miles, a/a)",
        "slide_title": "Empleo",
        "source": ("Ocupación informal: trabajadores dependientes sin cotización de salud y pensión por su "
                   "relación laboral, e independientes dueños de una unidad económica informal (sin registro en el SII). "
                   "Fuente: INE."),
        "cat_type": "date", "categories": [m.isoformat() for m in meses],
        "series": [{"name": "Formal", "values": [r(x) for x in vf], "type": "bar"},
                   {"name": "Informal", "values": [r(x) for x in vi], "type": "bar"},
                   {"name": "Total", "values": [r(a + b) for a, b in zip(vf, vi)], "type": "line"}],
        "number_format": "0", "stacked": True, "as_of": f"trim. móvil a {mes_label(meses[-1])}",
    }
