"""
Datos que no tienen fuente pública y entrega el usuario (Bloomberg y
supuestos propios), guardados en dashboard/data/manual/<nombre>.json.

Cada archivo es {"origen": "...", "actualizado": iso, "datos": {...}}. Los
carga importar_excel.py desde los mismos Excel de trabajo (hojas Oil,
Gráfico fwr, Resumen, Hormuz, PIB 2027, Combustibles), y algunos se
completan solos (combustibles con el informe semanal de ENAP).

Conjuntos y su forma ("datos"):
  combustibles      {"YYYY-MM-DD": [g93, g97, diesel]}   ($/lt, semanal, jueves)
  ormuz             {"YYYY-MM-DD": [este_a_oeste, oeste_a_este]}  (buques, diario)
  brent_futuros     {"YYYY-MM-DD (fecha del dato)": {"YYYY-MM-01": precio}}
  ipc_forwards      {"YYYY-MM-DD (fecha del dato)": {"YYYY-MM-01": var_mensual_%}}
  pib_proyecciones  {"2027": {"YYYY-MM-01": {"Bloomberg": x, "FMI": y, "BCCh": z}}}
  fx_proyecciones   {"YYYY-MM-DD (fecha actual)": {"fecha_1m": iso, "horizontes": [...],
                     "monedas": {"USDCLP": {"nombre": ..., "Forward 1 mes": [...], ...}}}}
  supuestos         {"pib_trim_faltante_tt": 3.0, "pib_anual_faltante": 4.0}
"""
import datetime

import store

DEFAULT_SUPUESTOS = {
    # PIB nominal del trimestre que el BCCh aún no publica: el anterior x (1 + x%)
    "pib_trim_faltante_tt": 3.0,
    # PIB nominal anual (4 trimestres) para meses de un trimestre aún no publicado:
    # el último disponible x (1 + x%) (mismo supuesto que la hoja "Balance 2")
    "pib_anual_faltante": 4.0,
}


def load(nombre, default=None):
    c = store.load(f"manual/{nombre}.json", None)
    return default if c is None else c["datos"]


def info(nombre):
    c = store.load(f"manual/{nombre}.json", None)
    return {k: v for k, v in (c or {}).items() if k != "datos"}


def save(nombre, datos, origen):
    store.save(f"manual/{nombre}.json", {
        "origen": origen,
        "actualizado": datetime.datetime.now().isoformat(timespec="seconds"),
        "datos": datos,
    })


def supuestos():
    s = dict(DEFAULT_SUPUESTOS)
    s.update(load("supuestos", {}) or {})
    return s
