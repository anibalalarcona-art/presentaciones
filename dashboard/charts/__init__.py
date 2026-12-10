"""
Catálogo de gráficos del dashboard.

Cada ficha: id, nombre, tema (por defecto; el usuario puede moverlo a otro
tema desde el dashboard), fuente, builder y parámetros. Los parámetros
llevan sus opciones (o una función que las calcula con los datos del
momento): el export calcula el gráfico para TODAS las combinaciones, que es
lo que la página muestra al cambiar un selector.

Para agregar un gráfico: escribir su builder (devuelve un spec: ver
charts/fiscal.py), su plantilla en make_templates.py y su ficha aquí.
"""
import datetime

import store
from charts import actividad, cambiario, cbc, curvas, energia, fiscal, inflacion, informe_ipc, laboral

TEMAS = [
    "Fiscal",
    "Tipo de cambio",
    "Inflación",
    "Informe de Inflación",
    "Internacionales",
    "Empleo",
    "Inversión",
    "Actividad",
]


def _vintages_cbc():
    vs = sorted(store.vintages(), key=store.vintage_key)
    return [[v, v] for v in reversed([v for v in vs if store.vintage_key(v) >= (2020, 1)])]


def _comparar(nombre):
    return {"name": "comparar", "label": "Comparar con", "options": lambda: curvas.opciones(nombre), "default": "1m_ref"}


def _anos_pib():
    return [[a, a] for a in actividad.anos_disponibles()]


CATALOG = [
    # ---------------------------------------------------------------- actividad
    {"id": "pib_proyecciones", "nombre": "Proyecciones de crecimiento del PIB por institución",
     "tema": "Actividad", "fuente": "EEE (BCCh), Bloomberg, FMI (API WEO e informes del staff), IPoM",
     "build": actividad.proyecciones,
     "params": [{"name": "ano", "label": "Año proyectado", "options": _anos_pib,
                 "default": lambda: str(datetime.date.today().year + 1)},
                {"name": "desde", "label": "Desde", "options": actividad.opciones_desde,
                 "default": lambda: str(datetime.date.today().year - 1)}]},
    # ---------------------------------------------------------------- laboral
    {"id": "empleo", "nombre": "Creación de empleo formal e informal", "tema": "Empleo",
     "fuente": "INE (Encuesta Nacional de Empleo)", "build": laboral.empleo,
     "params": [{"name": "desde", "label": "Desde", "options": [["2019-01", "2019"], ["2022-01", "2022"], ["2024-01", "2024"]],
                 "default": "2024-01"}]},
    # ---------------------------------------------------------------- fiscal
    {"id": "fiscal_balance_acumulado", "nombre": "Balance efectivo acumulado en el año (% PIB)",
     "tema": "Fiscal", "fuente": "BCCh (Gobierno Central Total) y PIB nominal",
     "build": fiscal.balance_acumulado, "params": []},
    {"id": "fiscal_gasto", "nombre": "Crecimiento real anual del gasto", "tema": "Fiscal",
     "fuente": "BCCh (Gobierno Central Total) e IPC", "build": fiscal.gasto,
     "params": [{"name": "meses", "label": "Meses", "options": [8, 12, 24], "default": 8}]},
    {"id": "fiscal_ingresos_gastos", "nombre": "Ingresos y gastos del Gobierno Central (% PIB, 12 meses)",
     "tema": "Fiscal", "fuente": "BCCh (Gobierno Central Total) y PIB nominal",
     "build": fiscal.ingresos_gastos,
     "params": [{"name": "anos", "label": "Años", "options": [2, 4, 6, 10], "default": 4}]},
    {"id": "fiscal_balance_12m", "nombre": "Balance efectivo del Gobierno Central (% PIB, 12 meses)",
     "tema": "Fiscal", "fuente": "BCCh (Gobierno Central Total) y PIB nominal",
     "build": fiscal.balance_12m,
     "params": [{"name": "anos", "label": "Años", "options": [2, 4, 6, 10], "default": 4}]},
    # ---------------------------------------------------------------- inflación
    {"id": "ipc_forwards_tabla", "nombre": "Tabla de forwards de inflación", "tema": "Inflación",
     "fuente": "Bloomberg e INE", "build": inflacion.tabla_forwards,
     "params": [{"name": "meses", "label": "Meses", "options": [12, 18], "default": 18}]},
    # ---------------------------------------------------------------- informe de inflación
    {"id": "inf_tabla_ipc", "nombre": "IPC efectivo y proyectado por división (incidencias)", "tema": "Informe de Inflación",
     "fuente": "INE (índices por división, vía BCCh); proyección Valtin", "build": informe_ipc.tabla_ipc, "params": []},
    {"id": "inf_incidencias", "nombre": "IPC total e incidencias de Alimentos y Transporte (m/m)", "tema": "Informe de Inflación",
     "fuente": "INE (índices por división, vía BCCh)", "build": informe_ipc.incidencias_mm,
     "params": [{"name": "meses", "label": "Meses", "options": [13, 25], "default": 13}]},
    {"id": "inf_incidencias_sv", "nombre": "IPC total e incidencias de volátiles, SV bienes y SV servicios (m/m)",
     "tema": "Informe de Inflación", "fuente": "INE (IPC volátiles y sin volátiles, vía BCCh)",
     "build": informe_ipc.incidencias_sv,
     "params": [{"name": "meses", "label": "Meses", "options": [13, 25], "default": 13}]},
    {"id": "inf_bienes_sensibles", "nombre": "Bienes sensibles a eventos de descuentos masivos", "tema": "Informe de Inflación",
     "fuente": "INE y Valtin (Excel de figuras, hoja Fig. 2)", "build": informe_ipc.bienes_sensibles,
     "params": [{"name": "anos", "label": "Años", "options": [2, 3, 4], "default": 3}]},
    {"id": "ipc_forwards", "nombre": "IPC efectivo y forwards de inflación", "tema": "Informe de Inflación",
     "fuente": "INE (vía BCCh) y Bloomberg", "build": inflacion.ipc_forwards,
     "params": [{"name": "desde", "label": "Desde", "options": [["2023-01", "2023"], ["2024-01", "2024"], ["2025-01", "2025"]],
                 "default": "2024-01"}, _comparar("ipc_forwards")]},
    {"id": "combustibles", "nombre": "Precio mayorista de combustibles", "tema": "Informe de Inflación",
     "fuente": "ENAP (informe semanal)", "build": energia.combustibles,
     "params": [{"name": "desde", "label": "Período", "options": [["inicio_ano", "Este año"], ["12m", "12 meses"], ["24m", "24 meses"]],
                 "default": "inicio_ano"}]},
    # ---------------------------------------------------------------- tipo de cambio
    {"id": "fx_proyeccion", "nombre": "Proyección de tipo de cambio y forwards", "tema": "Tipo de cambio",
     "fuente": "Bloomberg (forwards y mediana de analistas); peso chileno sin Bloomberg: BCCh (swaps, EEE) y FRED",
     "build": cambiario.proyeccion,
     "params": [{"name": "moneda", "label": "Moneda", "options": cambiario.monedas_proyeccion, "default": "USDCLP"},
                {"name": "fuente", "label": "Fuente (peso chileno)", "options": [
                    ["bloomberg", "Bloomberg (metodología 13-nov)"], ["auto", "La más reciente"], ["publica", "BCCh y FRED"]],
                 "default": "bloomberg"},
                {"name": "analistas", "label": "Mediana", "options": [
                    ["1", "Sin mínimo de analistas (metodología 13-nov)"], ["3", "Como Bloomberg (3 o más)"],
                    ["5", "Con 5 analistas o más"]], "default": "1"},
                {"name": "muestra", "label": "Pronósticos", "options": [
                    ["mes", "Sólo los del mes (metodología 13-nov)"], ["todas", "Todos los vigentes (Bloomberg)"]], "default": "mes"},
                {"name": "horizontes", "label": "Horizontes", "options": [
                    ["trimestrales", "Próximos 4 trimestres (metodología 13-nov)"],
                    ["todos", "Trimestrales y anuales"]], "default": "trimestrales"}]},
    {"id": "paridades", "nombre": "Paridades por región (índice)", "tema": "Tipo de cambio",
     "fuente": "BCCh (paridades diarias)", "build": cambiario.paridades_region,
     "params": [{"name": "region", "label": "Región", "options": [["latam", "Latam"], ["desarrollados", "Desarrollados"],
                                                                 ["asia", "Asia"], ["otros", "Otros desarrollados"]], "default": "latam"},
                {"name": "base", "label": "Base 100", "options": [["inicio_ano", "Inicio de año"], ["12m", "Hace 12 meses"]],
                 "default": "inicio_ano"}]},
    {"id": "tabla_tipos_cambio", "nombre": "Tabla de tipos de cambio (% var.)", "tema": "Tipo de cambio",
     "fuente": "BCCh (paridades diarias)", "build": cambiario.tabla_tipos_cambio, "params": []},
    {"id": "tcr", "nombre": "Tipo de cambio real vs. su promedio", "tema": "Tipo de cambio",
     "fuente": "BIS (TCR efectivo mensual y nominal efectivo diario)", "build": cambiario.tcr,
     "params": [{"name": "promedio", "label": "Promedio de", "options": [[5, "5 años"], [10, "10 años"]], "default": 5}]},
    # ---------------------------------------------------------------- energía
    {"id": "brent_futuros", "nombre": "Brent y curvas de futuros", "tema": "Internacionales",
     "fuente": "Bloomberg (Brent CO1, cierre de mes, y futuros); sin Bloomberg: Yahoo Finance (NYMEX)", "build": energia.brent,
     "params": [{"name": "desde", "label": "Desde", "options": [["2015-01", "2015"], ["2018-01", "2018"], ["2022-01", "2022"]],
                 "default": "2018-01"}, _comparar("brent_futuros")]},
    {"id": "wti_futuros", "nombre": "WTI y curvas de futuros", "tema": "Internacionales",
     "fuente": "BCCh (WTI) y Bloomberg (futuros CL); sin Bloomberg: Yahoo Finance (NYMEX)", "build": energia.wti,
     "params": [{"name": "desde", "label": "Desde", "options": [["2015-01", "2015"], ["2018-01", "2018"], ["2022-01", "2022"]],
                 "default": "2018-01"}, _comparar("brent_futuros")]},
    {"id": "ormuz", "nombre": "Buques en el Estrecho de Ormuz", "tema": "Internacionales",
     "fuente": "Bloomberg", "build": energia.ormuz,
     "params": [{"name": "dias", "label": "Días", "options": [90, 180, 365, 730], "default": 180}]},
    # ---------------------------------------------------------------- CBC
    {"id": "cbc_revision_sectores", "nombre": "Inversión a materializar por sector (revisiones por catastro)",
     "tema": "Inversión", "fuente": "CBC (historial CBC4 + último PDF trimestral)",
     "build": cbc.revision_sectores,
     "params": [{"name": "desde", "label": "Desde catastro", "options": _vintages_cbc, "default": "2024-2T"}]},
    {"id": "cbc_top10", "nombre": "Principales proyectos del quinquenio", "tema": "Inversión",
     "fuente": "CBC (cuadros por sector del PDF) + datos de proyecto", "build": cbc.top_proyectos,
     "params": [{"name": "n", "label": "N° de proyectos", "options": list(range(5, 16)), "default": 10}]},
    {"id": "cbc_total_3t", "nombre": "Inversión del quinquenio por año (mismo trimestre), ajustada por TCN",
     "tema": "Inversión", "fuente": "CBC + dólar observado BCCh", "build": cbc.total_quinquenio,
     "params": [{"name": "trimestre", "label": "Trimestre de cada año", "options": [["", "Último"], [1, "1T"], [2, "2T"], [3, "3T"], [4, "4T"]],
                 "default": ""},
                {"name": "base", "label": "Base cambiaria", "options": [["cierre", "TCN al cierre del último catastro"], ["hoy", "TCN de hoy"]],
                 "default": "cierre"},
                {"name": "desde_anio", "label": "Desde año", "options": list(range(2012, 2023)), "default": 2015}]},
    {"id": "cbc_sectores_pie", "nombre": "Inversión del quinquenio por sector (% del total)", "tema": "Inversión",
     "fuente": "CBC (Cuadro 2 del último catastro)", "build": cbc.sectores_pie, "params": []},
]
BY_ID = {c["id"]: c for c in CATALOG}


def resolve_options(p):
    opts = p["options"]() if callable(p.get("options")) else p.get("options", [])
    return [o if isinstance(o, list) else [o, str(o)] for o in opts]


def default_of(p):
    return p["default"]() if callable(p.get("default")) else p.get("default")


def build(chart_id, params=None):
    c = BY_ID[chart_id]
    kwargs = {}
    for p in c["params"]:
        v = (params or {}).get(p["name"], default_of(p))
        if v not in (None, ""):
            kwargs[p["name"]] = v
    spec = c["build"](**kwargs)
    spec["id"] = chart_id
    spec["nombre"] = c["nombre"]
    # redacción propuesta y formato para el Informe de Inflación (cualquier gráfico puede ir al informe)
    return informe_ipc.proponer(chart_id, spec)
