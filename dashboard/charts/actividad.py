"""
Actividad: proyecciones de crecimiento del PIB de un año, por institución y
por fecha de la proyección.

  EEE        BCCh, Encuesta de Expectativas Económicas: F089.PIB.V12.<año>.M
  Bloomberg  consenso Bloomberg (manual: hoja "PIB <año>")
  FMI        WEO de cada edición (API del FMI, series.fmi_weo) y otros informes del staff
             con proyección (Artículo IV, Línea de Crédito Flexible: manual "fmi_documentos");
             la planilla sólo completa trimestres sin informe oficial
  BCCh       punto medio del rango del IPoM (manual)
"""
import datetime
import math

import manual
from charts.util import axis_bounds, d, mes_label, r
from sources import series

INSTITUCIONES = ["EEE", "Bloomberg", "FMI", "BCCh"]
# de la más antigua a la más nueva (la última fecha va en rojo)
AZULES = ["C7D2F4", "AABBEE", "8DA3E7", "6F8BE0", "4F6FD6", "2A4EC4", "0737AC"]
ROJO = "C00000"
MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre",
         "octubre", "noviembre", "diciembre"]


def eee_id(year):
    return f"F089.PIB.V12.{int(year)}.M"


def anos_disponibles():
    return sorted((manual.load("pib_proyecciones", {}) or {}).keys())


def opciones_desde():
    y = datetime.date.today().year + 1
    return [[str(y - 2), f"Desde {y - 2}"], [str(y - 1), f"Desde {y - 1}"]]


def _fin_trim(m):
    """Mes de cierre del trimestre de m (1 de marzo, junio, septiembre o diciembre)."""
    return datetime.date(m.year, ((m.month - 1) // 3 + 1) * 3, 1)


def _eje(filas):
    """Eje desde 0 (barras), cada 0,5, con holgura arriba para los rótulos."""
    vals = [v for f in filas for v in f if v is not None]
    if min(vals) < 0:
        return axis_bounds(*filas)
    tope = math.ceil((max(vals) + 0.25) / 0.5) * 0.5
    return {"min": 0, "max": tope, "major": 0.5, "decimals": 1, "format": "#,##0.0"}


# prioridad dentro de un trimestre: WEO, luego Artículo IV, luego otros informes y la planilla
_PRIORIDAD = {"WEO": 0, "Artículo IV": 1, "LCF": 2, "planilla": 3}


def _fmi(ano, man):
    """{cierre de trimestre: {"valor", "fecha", "doc", "tipo"}}: la proyección del FMI para
    `ano` de cada trimestre, ubicada en el cierre del trimestre en que se publicó (WEO de
    enero en marzo, abril en junio, julio en septiembre, octubre en diciembre). Si en un
    trimestre hay más de un informe, manda el WEO, luego el Artículo IV, luego el resto;
    entre iguales, el más reciente."""
    cand = []
    try:
        for pub, ed in series.fmi_weo().items():
            v = ed["obs"].get(str(ano))
            if v is not None:
                cand.append({"valor": v, "fecha": d(pub), "tipo": "WEO", "doc": f"WEO {mes_label(d(pub))}"})
    except series.SourceError:
        pass
    for doc in (manual.load("fmi_documentos", {}) or {}).get("CHL", []):
        v = doc["pib"].get(str(ano))
        if v is not None:
            f = d(doc["fecha"])
            cand.append({"valor": v, "fecha": f, "tipo": doc["tipo"], "doc": doc.get("etiqueta") or f"{doc['tipo']} {mes_label(f)}"})
    oficiales = {_fin_trim(c["fecha"]) for c in cand}
    for m, v in man.items():  # planilla: sólo trimestres sin informe oficial
        if v.get("FMI") is not None and _fin_trim(m) not in oficiales:
            cand.append({"valor": v["FMI"], "fecha": m, "tipo": "planilla", "doc": f"planilla {mes_label(m)}"})
    out = {}
    for c in sorted(cand, key=lambda c: (-_PRIORIDAD.get(c["tipo"], 9), c["fecha"])):
        out[_fin_trim(c["fecha"])] = c  # el último en el orden (mayor prioridad, más reciente) queda
    return out


def proyecciones(ano=None, desde=None):
    """Proyecciones de crecimiento del PIB de `ano` por institución, en los cierres de
    trimestre (mar, jun, sep, dic) desde `desde` hasta el trimestre en curso.
    EEE y Bloomberg: dato del mes de cierre (o el último del trimestre, con nota).
    BCCh: punto medio del rango del IPoM (mar/jun/sep/dic; si el del trimestre aún
    no sale, el anterior, con nota). FMI: ver _fmi (nota con el informe de cada barra)."""
    hoy = datetime.date.today()
    ano = str(ano or hoy.year + 1)
    desde = int(desde or int(ano) - 2)
    man = {d(k): v for k, v in ((manual.load("pib_proyecciones", {}) or {}).get(ano, {})).items()}
    try:
        eee = {d(k).replace(day=1): v for k, v in series.bcch(eee_id(ano)).items()}
    except series.SourceError:
        eee = {}
    mensual = {"EEE": eee, "Bloomberg": {m: v["Bloomberg"] for m, v in man.items() if v.get("Bloomberg") is not None}}
    ipom = {m: v["BCCh"] for m, v in man.items() if v.get("BCCh") is not None}
    fmi = _fmi(ano, man)
    todos = set(eee) | set(man)
    if not todos:
        raise RuntimeError(f"No hay proyecciones de PIB {ano}.")
    ultimo = _fin_trim(max(todos))
    fechas, m = [], datetime.date(desde, 3, 1)
    while m <= ultimo:
        fechas.append(m)
        m = datetime.date(m.year + (m.month == 12), m.month % 12 + 3, 1)
    notas = {}
    ipom_previo = []  # (mes, IPoM usado) cuando el del trimestre aún no sale

    def valor(inst, m):
        if inst == "FMI":
            v = fmi.get(m)
            return v["valor"] if v else None
        if inst == "BCCh":
            if m in ipom:
                return ipom[m]
            if m == ultimo:  # el IPoM del trimestre aún no sale: el anterior, con nota
                prev = [k for k in ipom if k < m and k.month in (3, 6, 9, 12)]
                if prev:
                    k = max(prev)
                    notas["BCCh"] = f"en {mes_label(m)}, IPoM de {MESES[k.month - 1]}"
                    ipom_previo.append((m, k))
                    return ipom[k]
            return None
        obs = mensual[inst]
        if m in obs:
            return obs[m]
        if m == ultimo:  # el dato del mes de cierre aún no sale: el último del trimestre, con nota
            dentro = [k for k in obs if _fin_trim(k) == m]
            if dentro:
                k = max(dentro)
                notas[inst] = f"en {mes_label(m)}, {'encuesta' if inst == 'EEE' else 'dato'} de {MESES[k.month - 1]}"
                return obs[k]
        return None

    filas = [[r(valor(i, m), 2) for i in INSTITUCIONES] for m in fechas]
    # nota al pie en una línea (pedido del usuario); el detalle de qué informe del FMI y qué
    # IPoM/EEE se usó en cada trimestre queda en `detalle` (ver METODOLOGIA.md)
    usados = [fmi[m] for m in reversed(fechas) if m in fmi]
    detalle = [f"FMI {u['doc']} (en {mes_label(_fin_trim(u['fecha']))})" for u in usados] + \
        [f"{i}: {notas[i]}" for i in ("BCCh", "EEE", "Bloomberg") if i in notas]
    colores = AZULES[-(len(fechas) - 1):] + [ROJO] if len(fechas) > 1 else [ROJO]
    return {
        "kind": "chart", "chart_type": "bar", "template": "pib_proyecciones",
        "title": f"Crecimiento del PIB en {ano}", "subtitle": "(var. %)",
        "slide_title": "Proyecciones de crecimiento",
        # texto de la lámina 10-dic; la cláusula del IPoM anterior se arma con los datos
        "source": ("FMI: último WEO o informe del staff de cada trimestre; BCCh: punto medio del rango del IPoM"
                   + "".join(f"; {MESES[m.month - 1]} {m.year} en base a IPoM de {MESES[k.month - 1]}"
                             for m, k in ipom_previo)
                   + ". Fuente: FMI, BCCh (IPoM y EEE), Bloomberg."),
        "detalle": detalle,
        "categories": INSTITUCIONES,
        "series": [{"name": mes_label(m), "values": f, "color": c} for m, f, c in zip(fechas, filas, colores)],
        "number_format": "0.0", "as_of": mes_label(ultimo), "params": {"ano": int(ano), "desde": str(desde)},
        "axis": _eje(filas),
        "notas_ultimo": notas, "ultima_destacada": True,
    }
