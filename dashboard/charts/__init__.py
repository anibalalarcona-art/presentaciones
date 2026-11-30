"""
Catálogo de gráficos del dashboard.

Para agregar uno: escribir su builder (devuelve un spec, ver charts/cbc.py),
registrar aquí su ficha, y si tiene un formato propio en PowerPoint, generar
su plantilla con make_templates.py.
"""
import datetime

import store
from charts import cbc

CATALOG = [
    {
        "id": "cbc_revision_sectores",
        "nombre": "Inversión a materializar por sector (revisiones por catastro)",
        "grupo": "CBC · Catastro de inversión",
        "fuente": "CBC (historial: 1. Actividad.xlsx, hoja CBC4; último catastro: PDF trimestral)",
        "build": cbc.revision_sectores,
        "params": [{"name": "desde", "label": "Desde catastro", "type": "vintage", "default": "2024-2T"}],
    },
    {
        "id": "cbc_top10",
        "nombre": "Top 10 proyectos del quinquenio",
        "grupo": "CBC · Catastro de inversión",
        "fuente": "CBC (cuadros por sector del PDF) + datos de proyecto",
        "build": cbc.top_proyectos,
        "params": [{"name": "n", "label": "N° de proyectos", "type": "int", "default": 10}],
    },
    {
        "id": "cbc_total_3t",
        "nombre": "Inversión del quinquenio por año (mismo trimestre), ajustada por TCN",
        "grupo": "CBC · Catastro de inversión",
        "fuente": "CBC + dólar observado BCCh",
        "build": cbc.total_quinquenio,
        "params": [
            {"name": "trimestre", "label": "Trimestre de cada año", "type": "select", "options": [1, 2, 3, 4], "default": None},
            {"name": "base", "label": "Base cambiaria", "type": "select",
             "options": [["cierre", "TCN al cierre del último catastro"], ["hoy", "TCN de hoy"]], "default": "cierre"},
            {"name": "desde_anio", "label": "Desde año", "type": "int", "default": 2015},
        ],
        "refresh_kwargs": {"refresh_tcn": True},
    },
    {
        "id": "cbc_sectores_pie",
        "nombre": "Inversión del quinquenio por sector (% del total)",
        "grupo": "CBC · Catastro de inversión",
        "fuente": "CBC (Cuadro 2 del último catastro)",
        "build": cbc.sectores_pie,
        "params": [],
    },
]
BY_ID = {c["id"]: c for c in CATALOG}


def catalog_public():
    return [{k: v for k, v in c.items() if k not in ("build", "refresh_kwargs")} for c in CATALOG]


def build(chart_id, params=None, refresh=False):
    c = BY_ID[chart_id]
    kwargs = {p["name"]: p["default"] for p in c["params"] if p.get("default") is not None}
    for k, v in (params or {}).items():
        if v not in (None, ""):
            kwargs[k] = v
    if refresh:
        kwargs.update(c.get("refresh_kwargs", {}))
    spec = c["build"](**kwargs)
    spec["id"] = chart_id
    spec["nombre"] = c["nombre"]
    log = store.load("refresh_log.json", {})
    if refresh or chart_id not in log:
        log[chart_id] = datetime.datetime.now().isoformat(timespec="seconds")
        store.save("refresh_log.json", log)
    spec["actualizado"] = log[chart_id]
    return spec
