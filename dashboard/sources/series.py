"""
Series de fuentes públicas con caché local (dashboard/data/series/).

Los gráficos se construyen SOLO desde la caché (así el export es
reproducible y funciona sin conexión); `update.py` es quien la refresca
consultando cada fuente (refresh=True).

  bcch(id)        Banco Central de Chile, Base de Datos Estadísticos (SIETE)
  ine(dataflow)   INE, API SDMX (sin credenciales): total nacional, ambos sexos
  ine_informalidad()  INE, Excel de informalidad (medición oficial CISO-18, desde 2020)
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


# INE, cuadros estadísticos de informalidad laboral (Excel): medición oficial
# vigente desde dic-2026 (CISO-18 y 21.ª CIET), con serie desde ene-mar 2020.
# La API SDMX sólo trae la medición anterior (DF_OCUINF_SEXO).
ine_inf_pagina = "https://www.ine.gob.cl/estadisticas-por-tema/mercado-laboral/informalidad-laboral"
ine_inf_carpeta = "178832c7-9e1b-4d27-be52-4e7685fe356d"  # "Series trimestrales oficiales (vigentes)"
ine_inf_titulo = "Serie CISO-18: Informalidad laboral y tasa de ocupación informal"
ine_inf_respaldo = ("https://www.ine.gob.cl/docs/default-source/informalidad-y-condiciones-laborales/"
                    "cuadros-estadisticos/proyecciones_censo_2017/informalidad_ciso_tasas.xlsx")
INE_INF = {"formal": "CISO18_formales", "informal": "CISO18_informales"}
_MESES_INE = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"]


def _ine_inf_url():
    """URL vigente del Excel (cambia su ?sfvrsn= en cada publicación): la entrega
    la misma consulta que usa la página del INE para listar los archivos."""
    import json
    import urllib.parse
    try:
        req = urllib.request.Request(f"{ine_inf_pagina}/getArchivos/",
                                     data=urllib.parse.urlencode({"idFolder": ine_inf_carpeta}).encode(),
                                     method="POST")
        with urllib.request.urlopen(req, timeout=60) as resp:
            docs = json.load(resp).get("documento") or []
        for x in docs:
            if x.get("Titulo", "").strip() == ine_inf_titulo:
                return x["Url"].replace("http://", "https://", 1)
    except Exception:
        pass
    return ine_inf_respaldo


def leer_ine_informalidad(archivo):
    """{"formal": {fin_trimestre_iso: miles}, "informal": {...}} de la hoja "AS"
    (nacional, ambos sexos) del Excel del INE "informalidad_ciso_tasas.xlsx"."""
    import openpyxl
    wb = openpyxl.load_workbook(archivo, read_only=True, data_only=True)
    if "AS" not in wb.sheetnames:
        raise SourceError("El Excel del INE no trae la hoja 'AS' (nacional).")
    filas = list(wb["AS"].iter_rows(values_only=True))
    wb.close()
    cab = next((i for i, r in enumerate(filas) if r and "Trimestre" in [str(x).strip() for x in r if x]), None)
    if cab is None:
        raise SourceError("El Excel del INE no trae la fila de encabezados (Año / Trimestre).")
    col = {}
    for j, x in enumerate(filas[cab]):
        t = str(x or "").strip().lower()
        if t == "ambos sexos (formales)":
            col["formal"] = j + 1  # el valor va a la derecha de la columna "nota"
        elif t == "ambos sexos (informales)":
            col["informal"] = j + 1
    if len(col) < 2:
        raise SourceError("El Excel del INE no trae las columnas de ocupados formales e informales.")
    out = {"formal": {}, "informal": {}}
    fin = None
    for r in filas[cab + 2:]:
        if not r or not r[1] or "-" not in str(r[1]):
            if out["formal"]:
                break
            continue
        ult = str(r[1]).split("-")[-1].strip().lower()[:3]
        m = _MESES_INE.index(ult) + 1
        if fin is None:  # primer trimestre: el año de la fila es el del último mes
            fin = datetime.date(int(r[0]), m, 1)
        else:
            fin = datetime.date(fin.year + fin.month // 12, fin.month % 12 + 1, 1)
            if fin.month != m:
                raise SourceError(f"El Excel del INE salta un trimestre móvil en {r[0]} {r[1]}.")
        for k, j in col.items():
            if isinstance(r[j], (int, float)):
                out[k][fin.isoformat()] = float(r[j])
    if not out["formal"]:
        raise SourceError("El Excel del INE no trae datos.")
    return out


def ine_informalidad(refresh=False, archivo=None):
    """Ocupados formales e informales (miles) de la medición oficial vigente del
    INE. Con refresh baja el Excel de la página de informalidad (o lee `archivo`)."""
    if refresh or archivo:
        if archivo is None:
            import tempfile
            url = _ine_inf_url()
            try:
                with urllib.request.urlopen(url, timeout=120) as resp:
                    raw = resp.read()
            except Exception as e:
                raise SourceError(f"INE informalidad ({url}): {e}") from e
            with tempfile.NamedTemporaryFile(suffix=".xlsx") as tmp:
                tmp.write(raw)
                tmp.flush()
                datos = leer_ine_informalidad(tmp.name)
        else:
            datos = leer_ine_informalidad(archivo)
        for k, sid in INE_INF.items():
            _save("ine", sid, datos[k])
    return {k: _cached("ine", sid) for k, sid in INE_INF.items()}


# ------------------------------------------------------------------ BIS
bis_bulk = "https://data.bis.org/static/bulk/WS_EER_csv_flat.zip"
_bis_bulk_cache = {}


def _bis_bulk_filas(freq, tipo, desde):
    """Respaldo cuando la API del BIS (stats.bis.org) no responde: la descarga masiva
    del dataflow WS_EER en data.bis.org (CSV "flat", con "código: nombre" en cada
    columna). Devuelve filas {REF_AREA, TIME_PERIOD, OBS_VALUE} de la canasta amplia."""
    import zipfile
    if "raw" not in _bis_bulk_cache:
        try:
            with urllib.request.urlopen(bis_bulk, timeout=300) as resp:
                _bis_bulk_cache["raw"] = resp.read()
        except Exception as e:
            raise SourceError(f"BIS descarga masiva: {e}") from e
    z = zipfile.ZipFile(io.BytesIO(_bis_bulk_cache["raw"]))
    with z.open(z.namelist()[0]) as f:
        lector = csv.reader(io.TextIOWrapper(f, "utf-8"))
        cab = [c.split(":")[0] for c in next(lector)]
        for fila in lector:
            r = {k: v.split(":")[0].strip() for k, v in zip(cab, fila)}
            r["OBS_VALUE"] = dict(zip(cab, fila)).get("OBS_VALUE", "").strip()
            if (r.get("FREQ") == freq and r.get("EER_TYPE") == tipo and r.get("EER_BASKET") == "B"
                    and r.get("TIME_PERIOD", "") >= desde):
                yield r


def bis_reer(refresh=False, desde="2000-01"):
    """{codigo_area: {fin_de_mes_iso: indice}} del tipo de cambio real
    efectivo (canasta amplia) para BIS_AREAS."""
    if refresh:
        url = bis_base.format(areas="+".join(c for _, c in BIS_AREAS), start=desde)
        try:
            with urllib.request.urlopen(url, timeout=90) as resp:
                filas = list(csv.DictReader(io.StringIO(resp.read().decode("utf-8"))))
        except Exception as e:
            try:
                filas = list(_bis_bulk_filas("M", "R", desde))
            except SourceError as e2:
                raise SourceError(f"BIS WS_EER: {e}; {e2}") from e
        per_area = {c: {} for _, c in BIS_AREAS}
        for row in filas:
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
        filas = None
        for intento in range(3):
            try:
                with urllib.request.urlopen(url, timeout=120) as resp:
                    filas = list(csv.DictReader(io.StringIO(resp.read().decode("utf-8"))))
                break
            except Exception as e:
                if intento == 2:
                    try:
                        filas = list(_bis_bulk_filas("D", "N", desde))
                    except SourceError as e2:
                        raise SourceError(f"BIS WS_EER diario: {e}; {e2}") from e
        per_area = {c: {} for _, c in BIS_AREAS}
        for row in filas:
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
