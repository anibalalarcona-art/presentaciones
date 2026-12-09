"""
Series de fuentes públicas con caché local (dashboard/data/series/).

Los gráficos se construyen SOLO desde la caché (así el export es
reproducible y funciona sin conexión); `update.py` es quien la refresca
consultando cada fuente (refresh=True).

  bcch(id)        Banco Central de Chile, Base de Datos Estadísticos (SIETE)
  ine(dataflow)   INE, API SDMX (sin credenciales): total nacional, ambos sexos
  bis_reer()      BIS, tipo de cambio real efectivo (WS_EER, mensual, amplio)
  fred(id)        Reserva Federal de St. Louis (FRED), descarga CSV pública (sin clave)
  fmi_weo()       FMI, API SDMX 3.0: cada edición (vintage) del WEO publicada en la API

Formato de la caché: {"actualizado": iso, "obs": {"YYYY-MM-DD": valor}}.
"""
import csv
import datetime
import io
import urllib.request

import store
from sources import bcch as _bcch  # credenciales y cliente del BCCh

ine_base = "https://sdmx.ine.gob.cl/rest/data/CL01,{dataflow},1.0/all?format=csv"
fred_base = "https://fred.stlouisfed.org/graph/fredgraph.csv?id={sid}&cosd={desde}"
bis_base = "https://stats.bis.org/api/v1/data/WS_EER/M.R.B.{areas}/all?startPeriod={start}&format=csv"
# tipo de cambio nominal efectivo diario (canasta amplia): estima los meses que el TCR mensual aún no trae
# FMI: dataflows WEO (el vigente y las ediciones anteriores, "WEO_<año>_<mes>_VINTAGE")
fmi_flujos = "https://api.imf.org/external/sdmx/3.0/structure/dataflow/IMF.RES/*/*?detail=allstubs"
fmi_datos = "https://api.imf.org/external/sdmx/3.0/data/dataflow/IMF.RES/{flujo}/{version}/{pais}.{indicador}.A?attributes=all"
bis_neer_d = "https://stats.bis.org/api/v1/data/WS_EER/D.N.B.{areas}/all?startPeriod={start}&format=csv"

# Países/áreas del TCR (orden del gráfico original) y su código en el BIS
BIS_AREAS = [
    ("Chile", "CL"), ("Brasil", "BR"), ("Colombia", "CO"), ("México", "MX"), ("Argentina", "AR"),
    ("Europa", "XM"), ("Reino Unido", "GB"), ("China", "CN"), ("Japón", "JP"), ("Corea", "KR"),
    ("Canadá", "CA"), ("Suecia", "SE"), ("Dinamarca", "DK"), ("Noruega", "NO"), ("EE.UU.", "US"),
]


class SourceError(RuntimeError):
    pass


def _key(fuente, sid):
    safe = sid.replace("/", "_")
    return f"series/{fuente}/{safe}.json"


def _load(fuente, sid):
    return store.load(_key(fuente, sid), None)


def _save(fuente, sid, obs):
    store.save(_key(fuente, sid), {
        "actualizado": datetime.datetime.now().isoformat(timespec="seconds"),
        "obs": {k: obs[k] for k in sorted(obs)},
    })


def _cached(fuente, sid):
    c = _load(fuente, sid)
    if c is None:
        raise SourceError(f"No hay datos de {fuente}:{sid} (corre dashboard/update.py).")
    return c["obs"]


def actualizado(fuente, sid):
    c = _load(fuente, sid)
    return c["actualizado"] if c else None


# ------------------------------------------------------------------ BCCh
def bcch(series_id, desde="2000-01-01", refresh=False):
    """{fecha_iso: valor} de una serie del Banco Central (sin observaciones vacías)."""
    if refresh:
        _bcch._ensure_credentials()
        try:
            obs = _bcch.bcch_client.get_series(series_id, firstdate=desde)
        except Exception as e:
            raise SourceError(f"BCCh {series_id}: {e}") from e
        prev = (_load("bcch", series_id) or {}).get("obs", {})
        prev.update({d.isoformat(): v for d, v in obs if v is not None})
        _save("bcch", series_id, prev)
    return _cached("bcch", series_id)


# ------------------------------------------------------------------ INE
def ine(dataflow, refresh=False, area="_T", sexo="AS"):
    """{fecha_iso: valor} del total nacional de un dataflow del INE. La fecha
    es el ÚLTIMO mes del trimestre móvil (jul-ago-sep -> 2026-09-01)."""
    sid = f"{dataflow}.{area}.{sexo}"
    if refresh:
        url = ine_base.format(dataflow=dataflow)
        try:
            with urllib.request.urlopen(url, timeout=90) as resp:
                raw = resp.read().decode("utf-8")
        except Exception as e:
            raise SourceError(f"INE {dataflow}: {e}") from e
        obs = {}
        for row in csv.DictReader(io.StringIO(raw)):
            if row.get("AREA_REF") == area and row.get("SEXO") == sexo and row.get("OBS_VALUE"):
                start = datetime.date.fromisoformat(row["TIME_PERIOD"].split("/")[0])
                m = start.month + 2
                end = datetime.date(start.year + (m - 1) // 12, (m - 1) % 12 + 1, 1)
                obs[end.isoformat()] = float(row["OBS_VALUE"])
        if not obs:
            raise SourceError(f"INE {dataflow}: la respuesta no trae el total nacional.")
        _save("ine", sid, obs)
    return _cached("ine", sid)


# ------------------------------------------------------------------ BIS
def bis_reer(refresh=False, desde="2000-01"):
    """{codigo_area: {fin_de_mes_iso: indice}} del tipo de cambio real
    efectivo (canasta amplia) para BIS_AREAS."""
    if refresh:
        url = bis_base.format(areas="+".join(c for _, c in BIS_AREAS), start=desde)
        try:
            with urllib.request.urlopen(url, timeout=90) as resp:
                raw = resp.read().decode("utf-8")
        except Exception as e:
            raise SourceError(f"BIS WS_EER: {e}") from e
        per_area = {c: {} for _, c in BIS_AREAS}
        for row in csv.DictReader(io.StringIO(raw)):
            area = row["REF_AREA"]
            if area in per_area and row.get("OBS_VALUE"):
                y, m = map(int, row["TIME_PERIOD"].split("-"))
                nxt = datetime.date(y + m // 12, m % 12 + 1, 1)
                per_area[area][(nxt - datetime.timedelta(days=1)).isoformat()] = float(row["OBS_VALUE"])
        for code, obs in per_area.items():
            _save("bis", f"reer_{code}", obs)
    return {code: _cached("bis", f"reer_{code}") for _, code in BIS_AREAS}


def bis_neer_diario(refresh=False, desde=None):
    """{codigo_area: {fecha_iso: indice}} del tipo de cambio nominal efectivo diario
    del BIS (canasta amplia; sin fines de semana ni feriados, que vienen como NaN)."""
    if refresh:
        desde = desde or (datetime.date.today() - datetime.timedelta(days=500)).isoformat()
        url = bis_neer_d.format(areas="+".join(c for _, c in BIS_AREAS), start=desde)
        raw = None
        for intento in range(3):
            try:
                with urllib.request.urlopen(url, timeout=120) as resp:
                    raw = resp.read().decode("utf-8")
                break
            except Exception as e:
                if intento == 2:
                    raise SourceError(f"BIS WS_EER diario: {e}") from e
        per_area = {c: {} for _, c in BIS_AREAS}
        for row in csv.DictReader(io.StringIO(raw)):
            v = (row.get("OBS_VALUE") or "").strip()
            if row["REF_AREA"] in per_area and v and v.lower() != "nan":
                per_area[row["REF_AREA"]][row["TIME_PERIOD"]] = float(v)
        if not any(per_area.values()):
            raise SourceError("BIS WS_EER diario: respuesta sin datos.")
        for code, obs in per_area.items():
            prev = (_load("bis", f"neer_d_{code}") or {}).get("obs", {})
            prev.update(obs)
            _save("bis", f"neer_d_{code}", prev)
    return {code: (_load("bis", f"neer_d_{code}") or {}).get("obs", {}) for _, code in BIS_AREAS}


# ------------------------------------------------------------------ FMI (WEO)
def _get_json(url, timeout=120):
    import json
    req = urllib.request.Request(url, headers={"Accept": "application/json"})
    for intento in range(3):
        try:
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                return json.loads(resp.read().decode("utf-8"))
        except Exception as e:
            if intento == 2:
                raise SourceError(f"FMI: {e}") from e


def fmi_weo(pais="CHL", indicador="NGDP_RPCH", refresh=False):
    """{fecha_publicacion_iso: {"flujo": id/versión, "obs": {año: valor}}} de cada edición
    del WEO que publica la API del FMI. Las ediciones ya guardadas se conservan aunque la
    API deje de servirlas (sólo mantiene algunas)."""
    sid = f"weo_{pais}_{indicador}"
    if refresh:
        flujos = [(f["id"], f["version"]) for f in _get_json(fmi_flujos)["data"]["dataflows"]
                  if f["id"] == "WEO" or (f["id"].startswith("WEO_") and f["id"].endswith("_VINTAGE"))]
        if not flujos:
            raise SourceError("FMI: la API no lista ediciones del WEO.")
        prev = dict((_load("fmi", sid) or {}).get("obs", {}))
        for fid, ver in flujos:
            d = _get_json(fmi_datos.format(flujo=fid, version=ver, pais=pais, indicador=indicador))
            ds, st = d["data"]["dataSets"][0], d["data"]["structures"][0]
            attrs = dict(zip([a["id"] for a in st["attributes"].get("dataSet", [])], ds.get("attributes", [])))
            pub = attrs.get("PUBLICATION_DATE")
            pub = (pub[0] if isinstance(pub, list) else pub or "")[:10]
            anos = [v["value"] for v in st["dimensions"]["observation"][0]["values"]]
            for serie in ds.get("series", {}).values():
                obs = {anos[int(i)]: float(o[0]) for i, o in serie["observations"].items() if o and o[0] not in (None, "")}
                if pub and obs:
                    prev[pub] = {"flujo": f"{fid}/{ver}", "obs": obs}
        if not prev:
            raise SourceError("FMI: respuesta sin datos del WEO.")
        _save("fmi", sid, prev)
    return _cached("fmi", sid)


# ------------------------------------------------------------------ FRED
def fred(series_id, desde="2020-01-01", refresh=False):
    """{fecha_iso: valor} de una serie de FRED (p.ej. DGS1, rendimiento del Tesoro a 1 año)."""
    if refresh:
        url = fred_base.format(sid=series_id, desde=desde)
        raw = None
        for intento in range(3):
            try:
                with urllib.request.urlopen(url, timeout=90) as resp:
                    raw = resp.read().decode("utf-8")
                break
            except Exception as e:
                if intento == 2:
                    raise SourceError(f"FRED {series_id}: {e}") from e
        obs = {}
        for row in csv.reader(io.StringIO(raw)):
            if len(row) == 2 and row[0][:1].isdigit() and row[1] not in ("", "."):
                obs[row[0]] = float(row[1])
        if not obs:
            raise SourceError(f"FRED {series_id}: respuesta sin datos.")
        prev = (_load("fred", series_id) or {}).get("obs", {})
        prev.update(obs)
        _save("fred", series_id, prev)
    return _cached("fred", series_id)
