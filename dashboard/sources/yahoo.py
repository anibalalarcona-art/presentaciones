"""
Yahoo Finance (sin credenciales): futuros de petróleo de NYMEX, contrato por
contrato, como respaldo de Bloomberg cuando no se carga su planilla.

  WTI    CL<mes><aa>.NYM  (NYMEX Light Sweet Crude, el mismo contrato que CL Comdty)
  Brent  BZ<mes><aa>.NYM  (NYMEX Brent Last Day Financial: se liquida contra el
                           Brent de ICE, CO Comdty, por lo que sigue su precio)
  BZ=F   Brent primer contrato (histórico mensual: cierre de mes)
  CL=F   WTI primer contrato (histórico mensual: cierre de mes)

Las curvas se guardan en data/series/yahoo/<nombre>.json con la misma forma
que la historia de Bloomberg: {"YYYY-MM-DD": {"YYYY-MM-01 (mes de entrega)": precio}}.
Cada actualización trae el último mes de cierres diarios y se SUMA a lo guardado.
Es un servicio no oficial: si cambia o falla, update.py lo informa y los
gráficos siguen con lo último guardado.
"""
import datetime
import json
import time
import urllib.error
import urllib.parse
import urllib.request

import store

BASE = "https://query1.finance.yahoo.com/v8/finance/chart/{sym}?{q}"
MESES = "FGHJKMNQUVXZ"  # código de mes de los futuros (ene..dic)
RAICES = {"brent_futuros": "BZ", "wti_futuros": "CL"}
HEADERS = {"User-Agent": "Mozilla/5.0 (dashboard; datos de mercado)"}


class SourceError(RuntimeError):
    pass


def _get(sym, **q):
    url = BASE.format(sym=urllib.parse.quote(sym), q=urllib.parse.urlencode(q))
    for intento in range(3):
        try:
            with urllib.request.urlopen(urllib.request.Request(url, headers=HEADERS), timeout=40) as r:
                data = json.loads(r.read().decode("utf-8"))
            break
        except urllib.error.HTTPError as e:
            if e.code == 404:
                return None  # contrato vencido o aún no listado
            if intento == 2:
                raise SourceError(f"Yahoo {sym}: HTTP {e.code}") from e
        except Exception as e:
            if intento == 2:
                raise SourceError(f"Yahoo {sym}: {e}") from e
        time.sleep(1.5 * (intento + 1))
    res = (data.get("chart") or {}).get("result")
    return res[0] if res else None


def _cierres(res):
    """{fecha local de la bolsa: cierre} (sin días vacíos)."""
    if not res or not res.get("timestamp"):
        return {}
    off = res["meta"].get("gmtoffset", 0)
    close = res["indicators"]["quote"][0].get("close") or []
    out = {}
    for ts, v in zip(res["timestamp"], close):
        if v is not None:
            out[datetime.datetime.fromtimestamp(ts + off, datetime.timezone.utc).date().isoformat()] = round(v, 4)
    return out


def _mes(d, n):
    m = d.month - 1 + n
    return datetime.date(d.year + m // 12, m % 12 + 1, 1)


def _key(nombre):
    return f"series/yahoo/{nombre}.json"


def curvas(nombre):
    c = store.load(_key(nombre), None)
    return (c or {}).get("obs", {})


def actualizar_curvas(nombre, meses=40, rango="1mo"):
    """Trae los cierres diarios de los próximos `meses` contratos y los suma a lo
    guardado. Devuelve la fecha de la curva más reciente."""
    raiz = RAICES[nombre]
    hoy = datetime.date.today()
    obs = curvas(nombre)
    nuevas, encontrados, faltan = {}, 0, 0
    for k in range(meses + 2):
        m = _mes(hoy, k)
        sym = f"{raiz}{MESES[m.month - 1]}{m.year % 100:02d}.NYM"
        serie = _cierres(_get(sym, range=rango, interval="1d"))
        if not serie:
            faltan += 1
            if encontrados and faltan >= 6:
                break
            continue
        encontrados += 1
        for f, v in serie.items():
            nuevas.setdefault(f, {})[m.isoformat()] = v
    if not nuevas:
        raise SourceError(f"Yahoo {raiz}: no se encontraron contratos.")
    # una curva por día; se descartan días con muy pocos contratos (feriados parciales)
    largo = max(len(c) for c in nuevas.values())
    prov = (store.load(_key(nombre), None) or {}).get("provisoria")
    if prov and prov in obs:
        del obs[prov]  # la curva provisoria anterior se rehace o la reemplaza la completa
    for f, c in nuevas.items():
        if len(c) >= 0.8 * largo:
            obs[f] = dict(sorted(c.items()))
    # día en curso con pocos contratos transados (sesión abierta): curva provisoria
    prov = None
    ult = max(nuevas)
    if ult not in obs and obs and ult > max(obs):
        obs[ult] = _curva_provisoria(obs[max(obs)], nuevas[ult])
        prov = ult
    store.save(_key(nombre), {"actualizado": datetime.datetime.now().isoformat(timespec="seconds"),
                              "provisoria": prov, "obs": dict(sorted(obs.items()))})
    return f"{max(obs)} ({len(obs[max(obs)])} contratos" + (
        f", {len(nuevas[ult])} con precio de hoy y el resto con la variación interpolada)" if prov else ")")


def _curva_provisoria(base, hoy):
    """Curva del día en curso: los contratos con precio de hoy lo usan; al resto se le aplica
    la variación porcentual de hoy interpolada linealmente entre los vencimientos transados
    (antes del primero o después del último, la variación del más cercano)."""
    var = sorted((m, hoy[m] / base[m] - 1) for m in hoy if base.get(m))
    if not var:
        return dict(base)
    t = lambda m: int(m[:4]) * 12 + int(m[5:7])
    out = {}
    for m, v in base.items():
        if m in hoy:
            out[m] = hoy[m]
            continue
        x = t(m)
        izq = [(t(a), r) for a, r in var if t(a) <= x]
        der = [(t(a), r) for a, r in var if t(a) >= x]
        if izq and der and der[0][0] != izq[-1][0]:
            (x0, r0), (x1, r1) = izq[-1], der[0]
            r = r0 + (r1 - r0) * (x - x0) / (x1 - x0)
        else:
            r = (izq[-1] if izq else der[0])[1]
        out[m] = round(v * (1 + r), 4)
    return dict(sorted(out.items()))


# primer contrato de cada crudo, para el histórico mensual (cierre de mes)
PRIMER_CONTRATO = {"brent": "BZ=F", "wti": "CL=F"}


def mensual(crudo):
    """Cierre de cada mes del primer contrato, {YYYY-MM-01: precio}."""
    c = store.load(_key(f"{crudo}_mensual"), None)
    return (c or {}).get("obs", {})


def brent_mensual():
    return mensual("brent")


def actualizar_mensual(crudo, rango="10y"):
    """Cierre de cada mes del primer contrato (BZ=F, CL=F): el último cierre diario de cada
    mes (las velas mensuales de Yahoo a veces faltan). El mes en curso queda con el último
    cierre disponible; el gráfico usa solo meses terminados."""
    sym = PRIMER_CONTRATO[crudo]
    diarios = _cierres(_get(sym, range=rango, interval="1d"))
    if not diarios:
        raise SourceError(f"Yahoo {sym}: sin datos.")
    obs = {}
    for f in sorted(diarios):
        obs[f[:8] + "01"] = diarios[f]
    prev = mensual(crudo)
    prev.update(obs)
    store.save(_key(f"{crudo}_mensual"), {"actualizado": datetime.datetime.now().isoformat(timespec="seconds"),
                                          "obs": dict(sorted(prev.items()))})
    return f"{max(diarios)}"


def actualizar_brent_mensual(rango="10y"):
    return actualizar_mensual("brent", rango)


# ------------------------------------------------------------------ spot de monedas (intradía)
# Respaldo para el día en curso, cuando el BCCh aún no publica el dato del día (lo
# publica la tarde siguiente) ni hay Bloomberg. Se usa solo el precio del momento
# (regularMarketPrice): los "cierres" diarios de monedas de Yahoo no son confiables.
# Moneda (código del BCCh) -> símbolo; EUR y GBP se cotizan en dólares por unidad.
SPOT_FX = {"CLP": "CLP=X", "BRL": "BRL=X", "COP": "COP=X", "MXN": "MXN=X", "ARS": "ARS=X",
           "EUR": "EURUSD=X", "GBP": "GBPUSD=X", "CNY": "CNY=X", "JPY": "JPY=X", "KRW": "KRW=X",
           "CAD": "CAD=X", "SEK": "SEK=X", "DKK": "DKK=X", "NOK": "NOK=X", "CHF": "CHF=X"}


def spot_fx():
    """{fecha (día de mercado en Chile): {moneda: unidades por dólar, "_hora": "HH:MM"}}."""
    c = store.load(_key("fx_spot"), None)
    return (c or {}).get("obs", {})


def actualizar_spot_fx():
    """Guarda el precio del momento de cada moneda (unidades por dólar) con la fecha y
    hora de Chile; si se corre varias veces en el día, queda la última."""
    chile = datetime.timezone(datetime.timedelta(hours=-3))
    precios, horas = {}, []
    for mon, sym in SPOT_FX.items():
        res = _get(sym, range="1d", interval="5m")
        m = (res or {}).get("meta") or {}
        if not m.get("regularMarketPrice") or not m.get("regularMarketTime"):
            continue
        t = datetime.datetime.fromtimestamp(m["regularMarketTime"], chile)
        v = m["regularMarketPrice"]
        precios[mon] = (t.date().isoformat(), round(1 / v if mon in ("EUR", "GBP") else v, 6))
        horas.append(t)
    if not precios:
        raise SourceError("Yahoo: sin precios spot de monedas.")
    hoy = max(f for f, _ in precios.values())
    obs = spot_fx()
    dia = {mon: v for mon, (f, v) in precios.items()}
    dia["_hora"] = max(horas).strftime("%H:%M")
    obs[hoy] = dia
    store.save(_key("fx_spot"), {"actualizado": datetime.datetime.now().isoformat(timespec="seconds"),
                                 "obs": dict(sorted(obs.items()))})
    return f"{hoy} {dia['_hora']} ({len(precios)} monedas)"
