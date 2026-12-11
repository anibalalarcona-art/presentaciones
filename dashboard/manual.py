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
  ormuz_estimado    igual que ormuz, solo días posteriores al último dato de Bloomberg
                    (respaldo AIS, sources/ormuz_ais.py; los datos de Bloomberg lo reemplazan)
  brent_futuros     {"YYYY-MM-DD (fecha del dato)": {"YYYY-MM-01": precio}}
  ipc_forwards      {"YYYY-MM-DD (fecha del dato)": {"YYYY-MM-01": var_mensual_%}}
  pib_proyecciones  {"2027": {"YYYY-MM-01": {"Bloomberg": x, "FMI": y, "BCCh": z}}}
  fmi_documentos    {"CHL": [{"fecha": iso, "tipo": "Artículo IV"|"LCF", "doc", "informe",
                     "tabla", "url", "pib": {"2027": x}}]}  (tabla 1 de cada informe del FMI)
  fx_proyecciones   {"YYYY-MM-DD (fecha actual)": {"fecha_1m": iso, "horizontes": [...],
                     "monedas": {"USDCLP": {"nombre": ..., "Forward 1 mes": [...], ...}}}}
  supuestos         {"pib_anual_faltante": 4.0, "pib_anual_ifp": {"2026": 368922}}
"""
import datetime

import store

DEFAULT_SUPUESTOS = {
    # PIB nominal anual para un año sin los 4 trimestres publicados ni estimado
    # del IFP: el último año móvil publicado x (1 + x%) (supuesto de la hoja "Balance 2")
    "pib_anual_faltante": 4.0,
    # PIB nominal anual (miles de millones $) que Dipres usa como denominador del
    # % del PIB en los Informes de Ejecución mientras el BCCh no publica el año
    # completo: el estimado del último Informe de Finanzas Públicas (IFP 3T26).
    "pib_anual_ifp": {"2026": 368922, "2027": 384875},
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
