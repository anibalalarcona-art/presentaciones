"""
Mercado laboral: creación de empleo formal / informal (INE, Encuesta
Nacional de Empleo, trimestres móviles, total nacional).

  Medición oficial de informalidad vigente desde dic-2026 (CISO-18 y 21.ª
  CIET), con serie desde ene-mar 2020: cuadro estadístico del INE
  "informalidad_ciso_tasas.xlsx", ocupados formales e informales (miles).
  Reemplaza a la medición anterior (API SDMX, DF_OCU_SEXO − DF_OCUINF_SEXO),
  que el INE pide no combinar con la nueva.
  Variación en miles contra 12 meses antes.
"""
from charts.util import add_months, d, mes_label, r
from sources import series

# nota al pie: misma estructura que la original de las láminas (definiciones en
# párrafos, con negritas), con los criterios de la nueva medición del INE
NOTA = (
    "**Ocupación Informal:** desde el trimestre septiembre-noviembre de 2026 el INE la mide con los estándares de la OIT "
    "de 2023 (21.ª CIET y CISO-18), con serie oficial desde enero-marzo de 2020. Está compuesta por: Asalariados y "
    "Trabajadores de Servicio Doméstico sin cotizaciones de salud y pensiones por su vínculo laboral (a las personas en "
    "edad de jubilar solo se les exige la cotización de salud); **Contratistas Dependientes** sin registro formal de su "
    "actividad o sin acceso efectivo a la seguridad social; Trabajadores por Cuenta Propia o Empleadores dueños de una "
    "**unidad económica informal**, y todos los Familiares no Remunerados.\n\n"
    "**Contratistas Dependientes:** tienen un acuerdo comercial, no laboral, pero dependen de otra unidad que controla su "
    "trabajo o su acceso al mercado (por ejemplo, trabajadores a honorarios y de plataformas digitales). Son formales si "
    "entregan boleta de honorarios.\n\n"
    "**Unidad Económica Informal:** no está registrada en el Servicio de Impuestos Internos (SII), no lleva una "
    "contabilidad que separe los gastos del negocio de los del hogar (cuasi-sociedad) y no emplea a asalariados con "
    "ocupación formal.\n\nFuente: INE."
)


def empleo(desde="2024-01"):
    oficial = series.ine_informalidad()
    frm = {d(k): v for k, v in oficial["formal"].items()}
    inf = {d(k): v for k, v in oficial["informal"].items()}
    meses = sorted(m for m in frm if m in inf and add_months(m, -12) in frm and add_months(m, -12) in inf
                   and m >= d(f"{desde}-01"))
    vf = [frm[m] - frm[add_months(m, -12)] for m in meses]
    vi = [inf[m] - inf[add_months(m, -12)] for m in meses]
    return {
        "kind": "chart", "chart_type": "combo", "template": "empleo",
        "title": "Creación de empleo", "subtitle": "(var. en miles, a/a)",
        "slide_title": "Empleo",
        "source": NOTA,
        "cat_type": "date", "categories": [m.isoformat() for m in meses],
        "series": [{"name": "Formal", "values": [r(x) for x in vf], "type": "bar"},
                   {"name": "Informal", "values": [r(x) for x in vi], "type": "bar"},
                   {"name": "Total", "values": [r(a + b) for a, b in zip(vf, vi)], "type": "line"}],
        "number_format": "0", "stacked": True, "as_of": f"trim. móvil a {mes_label(meses[-1])}",
    }
