"""
Estrecho de Ormuz: respaldo de Bloomberg cuando su planilla no está al día.

Bloomberg (`TRHECCCD` / `TRHWCCCD Index`, hoja "Ormuz") es la fuente del gráfico. Los
días hábiles posteriores a su último dato se completan con el PROMEDIO de tres
rastreadores AIS públicos, cada uno llevado al nivel de Bloomberg:

  hormuz.now              /api/daily.csv              entradas (inbound) y salidas (outbound), día UTC
  hormuz.data-tracking.net /api/crossings/daily (csv)  inbound / outbound, día UTC (solo 30 días)
  Windward (insights)     gráfico "Inbound vs Outbound" de la página diaria (8 días, 18:00-18:00 UTC)

Entrada al Golfo (inbound, hacia el oeste) = Este a Oeste; salida (outbound) = Oeste a Este.

Ajuste: factor = suma de Bloomberg / suma de la fuente en los últimos 20 días hábiles en
que ambas tienen dato (por dirección; Windward, que tiene pocos días en común, con un solo
factor para el total). El dato estimado es el promedio de las fuentes ajustadas,
redondeado a entero como los de Bloomberg. Se recalcula en cada actualización.

Las series de data-tracking y Windward se ACUMULAN en data/series/ormuz_ais/ (sus páginas
solo muestran los últimos días), así el período en común con Bloomberg crece.

Los estimados se guardan aparte (data/manual/ormuz_estimado.json) y el gráfico los usa
solo para fechas posteriores al último dato de Bloomberg: al importar la planilla de
Bloomberg, sus datos los reemplazan sin hacer nada más.
"""
import csv
import datetime
import io
import json
import re
import statistics
import time
import urllib.request

import manual
import store

HEADERS = {"User-Agent": "Mozilla/5.0 (dashboard; datos de mercado)"}
URLS = {
    "hormuz.now": "https://hormuz.now/api/daily.csv",
    "data-tracking": "https://hormuz.data-tracking.net/api/crossings/daily?days=30&format=csv",
    "Windward": "https://insights.windward.ai/",
}
ANCLA = 20      # días hábiles para el factor de ajuste
MESES_EN = {m: i for i, m in enumerate(["Jan", "Feb", "Mar", "Apr", "May", "Jun",
                                       "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"], 1)}


class SourceError(RuntimeError):
    pass


def _get(url):
    for intento in range(3):
        try:
            with urllib.request.urlopen(urllib.request.Request(url, headers=HEADERS), timeout=60) as r:
                return r.read().decode("utf-8", "replace")
        except Exception as e:
            if intento == 2:
                raise SourceError(f"{url}: {e}") from e
            time.sleep(2 * (intento + 1))


def _hoy():
    return datetime.datetime.now(datetime.timezone.utc).date()


# ------------------------------------------------------------------ lectores
def leer_hormuz_now(txt, parcial=False):
    out = {}
    for r in csv.DictReader(io.StringIO(txt)):
        if ((r.get("partial_day") or "").lower() == "true") != parcial:
            continue
        try:
            out[r["date_utc"]] = [int(r["hormuznow_inbound"]), int(r["hormuznow_outbound"])]
        except (KeyError, ValueError):
            continue
    return out


def leer_data_tracking(txt):
    por_dia = {}
    for r in csv.DictReader(io.StringIO(txt)):
        if r.get("direction") in ("inbound", "outbound"):
            por_dia.setdefault(r["day"], {})[r["direction"]] = int(r["count"])
    return {k: [v.get("inbound", 0), v.get("outbound", 0)] for k, v in por_dia.items()}


def leer_windward(html, hoy=None):
    """Gráfico 'trendChart': labels ['Dec 3', ...] y datasets Inbound / Outbound."""
    hoy = hoy or _hoy()
    i = html.find("getElementById('trendChart')")
    if i < 0:
        raise SourceError("Windward: no se encontró el gráfico de cruces")
    seg = html[i:i + 6000]
    labels = re.search(r"labels:\s*\[([^\]]*)\]", seg)
    ins = re.search(r"label:'Inbound'.*?data:\s*\[([^\]]*)\]", seg, re.S)
    outs = re.search(r"label:'Outbound'.*?data:\s*\[([^\]]*)\]", seg, re.S)
    if not (labels and ins and outs):
        raise SourceError("Windward: cambió el formato del gráfico de cruces")
    fechas = []
    for lab in re.findall(r"'([A-Za-z]{3}) (\d{1,2})'", labels.group(1)):
        m, d = MESES_EN[lab[0]], int(lab[1])
        y = hoy.year - (1 if m > hoy.month else 0)  # 'Dec 30' leído en enero
        fechas.append(datetime.date(y, m, d).isoformat())
    num = lambda s: [None if x.strip() in ("null", "") else float(x) for x in s.split(",")]
    vi, vo = num(ins.group(1)), num(outs.group(1))
    return {f: [a, b] for f, a, b in zip(fechas, vi, vo) if a is not None and b is not None}


LECTORES = {"hormuz.now": leer_hormuz_now, "data-tracking": leer_data_tracking, "Windward": leer_windward}


def actualizar():
    """Descarga las tres fuentes, acumula su historia y recalcula los estimados."""
    hoy = _hoy().isoformat()
    ahora = datetime.datetime.now(datetime.timezone.utc)
    avisos, parcial = [], {}
    for nombre, url in URLS.items():
        try:
            txt = _get(url)
            nuevos = LECTORES[nombre](txt)
            if nombre == "hormuz.now":
                parcial.update({nombre: v for k, v in leer_hormuz_now(txt, parcial=True).items() if k == hoy})
            elif hoy in nuevos:
                parcial[nombre] = nuevos[hoy]
        except Exception as e:  # una fuente caída no detiene a las otras
            avisos.append(f"{nombre}: {e}")
            continue
        ruta = f"series/ormuz_ais/{nombre}.json"
        datos = store.load(ruta, {}) or {}
        datos.update({k: v for k, v in nuevos.items() if k < hoy})  # solo días completos
        store.save(ruta, dict(sorted(datos.items())))
    # día en curso: conteo parcial y fracción del día UTC transcurrida (se reemplaza en cada corrida)
    fr = (ahora - ahora.replace(hour=0, minute=0, second=0, microsecond=0)).total_seconds() / 86400
    store.save("series/ormuz_ais/parcial.json", {"fecha": hoy, "fraccion": round(fr, 4),
                                                  "hora_utc": ahora.strftime("%H:%M"), "fuentes": parcial})
    est = estimar()
    manual.save("ormuz_estimado", est["datos"], est["origen"])
    msg = f"Ormuz (respaldo AIS): {len(est['datos'])} días estimados" + (
        f" ({min(est['datos'])} a {max(est['datos'])})" if est["datos"] else "")
    return msg + ("; " + "; ".join(avisos) if avisos else "")


# ------------------------------------------------------------------ ajuste y promedio
def _factores(bb, f, juntos=False):
    comunes = [k for k in sorted(bb) if k in f][-ANCLA:]
    if not comunes:
        return None
    if juntos:
        den = sum(sum(f[k]) for k in comunes)
        x = sum(sum(bb[k]) for k in comunes) / den if den else None
        return (x, x, len(comunes)) if x else None
    fac = []
    for i in (0, 1):
        den = sum(f[k][i] for k in comunes)
        if not den:
            return None
        fac.append(sum(bb[k][i] for k in comunes) / den)
    return (*fac, len(comunes))


def estimar(bb=None, fuentes=None, hoy=None):
    """{"datos": {fecha: [e_o, o_e]}, "origen": texto, "detalle": {...}} para los días
    hábiles posteriores al último dato de Bloomberg (hasta ayer; hoy, si hay conteo parcial)."""
    bb = bb if bb is not None else (manual.load("ormuz", {}) or {})
    hoy = hoy or _hoy()
    if fuentes is None:
        fuentes = {n: store.load(f"series/ormuz_ais/{n}.json", {}) or {} for n in URLS}
    if not bb:
        return {"datos": {}, "origen": "sin datos de Bloomberg", "detalle": {}}
    ultimo = max(bb)
    fac = {}
    for n, f in fuentes.items():
        x = _factores(bb, f, juntos=(n == "Windward"))
        if x:
            fac[n] = x
    datos, detalle = {}, {}
    d = datetime.date.fromisoformat(ultimo) + datetime.timedelta(days=1)
    while d < hoy:
        k = d.isoformat()
        if d.weekday() < 5:  # Bloomberg: solo días hábiles
            ajust = {n: [fuentes[n][k][0] * fac[n][0], fuentes[n][k][1] * fac[n][1]]
                     for n in fac if k in fuentes[n]}
            if ajust:
                datos[k] = [float(round(statistics.mean(v[i] for v in ajust.values()))) for i in (0, 1)]
                detalle[k] = {n: [round(v[0], 2), round(v[1], 2)] for n, v in ajust.items()}
        d += datetime.timedelta(days=1)
    # día en curso (UTC): conteo parcial de cada rastreador llevado al día completo según la
    # fracción transcurrida; solo con al menos 6 horas de datos
    par = store.load("series/ormuz_ais/parcial.json", {}) or {}
    nota_hoy = ""
    k = hoy.isoformat()
    if (par.get("fecha") == k and k > ultimo and hoy.weekday() < 5 and par.get("fraccion", 0) >= 0.25
            and k not in datos):
        f = par["fraccion"]
        ajust = {n: [v[0] / f * fac[n][0], v[1] / f * fac[n][1]] for n, v in (par.get("fuentes") or {}).items() if n in fac}
        if ajust:
            datos[k] = [float(round(statistics.mean(v[i] for v in ajust.values()))) for i in (0, 1)]
            detalle[k] = {n: [round(v[0], 2), round(v[1], 2)] for n, v in ajust.items()}
            nota_hoy = (f"; {k} parcial a las {par.get('hora_utc')} UTC, proyectado al día completo "
                        f"({', '.join(ajust)})")
    origen = ("promedio de hormuz.now, hormuz.data-tracking.net y Windward ajustados a Bloomberg "
              "(factores: " + "; ".join(f"{n} {v[0]:.3f}/{v[1]:.3f} con {v[2]} días" for n, v in fac.items()) + ")"
              + nota_hoy)
    return {"datos": datos, "origen": origen, "detalle": detalle}


def serie_completa():
    """Bloomberg + estimados posteriores a su último dato: ({fecha: [e_o, o_e]}, fechas estimadas)."""
    bb = manual.load("ormuz", {}) or {}
    est = manual.load("ormuz_estimado", {}) or {}
    ultimo = max(bb) if bb else ""
    extra = {k: v for k, v in est.items() if k > ultimo}
    return {**bb, **extra}, sorted(extra)


if __name__ == "__main__":
    print(actualizar())
    print(json.dumps(manual.load("ormuz_estimado", {}), indent=1))
