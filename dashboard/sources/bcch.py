"""
Dólar observado (Banco Central de Chile, serie F073.TCO.PRE.Z.D) con caché
local en data/tcn.json, para que el dashboard funcione sin conexión con los
valores ya consultados y sólo pida a la API lo que falta o lo que se pidió
actualizar.

Credenciales: variables de entorno BCCH_USER / BCCH_PASS, o el archivo
dashboard/config.local.json (no se sube al repo):
    {"bcch_user": "...", "bcch_pass": "..."}
"""
import datetime
import json
import os
import sys
from pathlib import Path

import store

REPO = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(REPO / "tools"))
import bcch_client  # noqa: E402

SERIE_OBSERVADO = "F073.TCO.PRE.Z.D"


class TcnError(RuntimeError):
    pass


def _ensure_credentials():
    if os.environ.get("BCCH_USER") and os.environ.get("BCCH_PASS"):
        return
    cfg = Path(__file__).resolve().parents[1] / "config.local.json"
    if cfg.exists():
        data = json.loads(cfg.read_text(encoding="utf-8"))
        if data.get("bcch_user") and data.get("bcch_pass"):
            os.environ["BCCH_USER"] = data["bcch_user"]
            os.environ["BCCH_PASS"] = data["bcch_pass"]
            return
    raise TcnError(
        "Faltan las credenciales del Banco Central: define BCCH_USER y BCCH_PASS, "
        "o créalas en dashboard/config.local.json."
    )


def _cache():
    return store.load("tcn.json", {"observado": {}, "latest": None})


def _fetch(first, last):
    _ensure_credentials()
    try:
        obs = bcch_client.get_series(SERIE_OBSERVADO, firstdate=first.isoformat(), lastdate=last.isoformat())
    except Exception as e:  # red, credenciales, API caída
        raise TcnError(f"No pude consultar el dólar observado en el Banco Central: {e}") from e
    return [(d, v) for d, v in obs if v is not None]


def on_or_before(date, refresh=False):
    """Último dólar observado publicado en o antes de `date` (p.ej. el cierre de
    un trimestre que cae en fin de semana toma el viernes anterior)."""
    date = date if isinstance(date, datetime.date) else datetime.date.fromisoformat(date)
    cache = _cache()
    key = date.isoformat()
    if not refresh and key in cache["observado"]:
        return cache["observado"][key]
    obs = _fetch(date - datetime.timedelta(days=12), date)
    if not obs:
        raise TcnError(f"El Banco Central no tiene dólar observado entre {date - datetime.timedelta(days=12)} y {date}.")
    d, v = obs[-1]
    cache["observado"][key] = {"fecha": d.isoformat(), "valor": v}
    store.save("tcn.json", cache)
    return cache["observado"][key]


def latest(refresh=False):
    """Último dólar observado disponible (el 'TCN de hoy')."""
    cache = _cache()
    if not refresh and cache.get("latest"):
        return cache["latest"]
    today = datetime.date.today()
    obs = _fetch(today - datetime.timedelta(days=15), today)
    if not obs:
        raise TcnError("El Banco Central no devolvió dólar observado en los últimos 15 días.")
    d, v = obs[-1]
    cache["latest"] = {"fecha": d.isoformat(), "valor": v, "consultado": datetime.datetime.now().isoformat(timespec="seconds")}
    store.save("tcn.json", cache)
    return cache["latest"]
