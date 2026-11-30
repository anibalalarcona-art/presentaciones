"""
Almacén de datos del dashboard: archivos JSON en dashboard/data/.

  data/cbc/vintages.json        un registro por catastro trimestral CBC
                                ("2026-3T": sectores x años del quinquenio,
                                totales, quinquenio; y la lista de proyectos
                                si vino de un PDF)
  data/cbc/proyectos_meta.json  datos fijos de cada proyecto que no vienen en
                                tabla en el PDF (nombre a mostrar, inversión
                                total, tipología, origen, etapa)
  data/tcn.json                 dólar observado (BCCh) ya consultado, por fecha
  data/refresh_log.json         última actualización de cada gráfico
"""
import json
import os
import tempfile
import threading
from pathlib import Path

ROOT = Path(__file__).resolve().parent
DATA = ROOT / "data"
_lock = threading.Lock()


def path(*parts):
    return DATA.joinpath(*parts)


def load(name, default=None):
    p = path(*name.split("/"))
    if not p.exists():
        return default
    with open(p, encoding="utf-8") as f:
        return json.load(f)


def save(name, obj):
    p = path(*name.split("/"))
    p.parent.mkdir(parents=True, exist_ok=True)
    with _lock:
        fd, tmp = tempfile.mkstemp(dir=p.parent, prefix=".tmp_", suffix=".json")
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            json.dump(obj, f, ensure_ascii=False, indent=1, sort_keys=True)
        os.replace(tmp, p)


def vintage_key(v):
    """'2026-3T' -> (2026, 3) para ordenar."""
    y, q = v.split("-")
    return int(y), int(q[0])


def vintages():
    return load("cbc/vintages.json", {})


def latest_vintage(vs=None):
    vs = vs if vs is not None else vintages()
    return max(vs, key=vintage_key) if vs else None
