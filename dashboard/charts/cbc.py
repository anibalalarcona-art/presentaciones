"""
Gráficos y tablas del catastro de inversión CBC.

Cada builder devuelve un "spec": lo que el dashboard dibuja en vivo y lo que
el constructor de PowerPoint convierte en un gráfico nativo con su Excel
embebido. Todos se arman desde el almacén (data/cbc/vintages.json), así que
al cargar un catastro nuevo se actualizan solos.
"""
import datetime
import re
import unicodedata

import store
from sources import bcch

MES_TRIM = {1: "mar", 2: "jun", 3: "sep", 4: "dic"}
GRUPOS_REVISION = ["Minería", "Energía", "Inmobiliario", "Obras Públicas", "Tecnología", "Otros*"]
NOMBRE_SECTOR = {"Industria": "Industrias"}
COLOR_SECTOR = {  # colores del gráfico de torta del deck Valtin
    "Minería": "FFC000",
    "Obras Públicas": "00B050",
    "Energía": "0070C0",
    "Inmobiliario": "0F9ED5",
    "Industrias": "A02B93",
    "Tecnología": "4EA72E",
    "Puertos": "0D3A4E",
    "Forestal": "7F7F7F",
}
COLOR_REVISION = ["0334CE", "262C9D", "171578", "E6E9FD", "EDEFFE", "0096FF"]


def vlabel(v):
    y, q = store.vintage_key(v)
    return f"{MES_TRIM[q]}-{y % 100:02d}"


def short_vintage(v):
    y, q = store.vintage_key(v)
    return f"{q}T-{y % 100:02d}"


def fmt_fecha(iso):
    return datetime.date.fromisoformat(iso).strftime("%d/%m/%Y")


def fmt_miles(x, dec=0):
    """Separador de miles con punto (para textos: "$1.018")."""
    s = f"{x:,.{dec}f}"
    return s.replace(",", "§").replace(".", ",").replace("§", ".")


def fmt_tabla(x):
    """Montos de la tabla de proyectos: con coma de miles, como en el deck ("5,850")."""
    return f"{x:,.0f}"


def _latest():
    vs = store.vintages()
    if not vs:
        raise RuntimeError("No hay catastros CBC cargados (corre dashboard/seed.py o sube un PDF).")
    return vs, store.latest_vintage(vs)


# ---------------------------------------------------------------- revisión por sector
def revision_sectores(desde="2024-2T"):
    vs, last = _latest()
    ly, _ = store.vintage_key(last)
    targets = list(range(ly - 1, ly + 5))
    ordered = sorted((v for v in vs if store.vintage_key(desde) <= store.vintage_key(v) <= store.vintage_key(last)),
                     key=store.vintage_key)
    groups, series = [], {g: [] for g in GRUPOS_REVISION}
    for y in targets:
        items = []
        for v in ordered:
            e = vs[v]
            if y not in e["years"]:
                continue
            i = e["years"].index(y)
            sec = e["sectors"]
            items.append(vlabel(v))
            named = 0
            for g in GRUPOS_REVISION[:-1]:
                val = sec.get(g, [0] * 5)[i]
                named += val
                series[g].append(round(val))
            # "Otros*" = total publicado menos los sectores con nombre (como en el
            # deck original): así la barra apilada suma exactamente el total CBC
            series["Otros*"].append(round(e["total"][i] - named))
        if items:
            groups.append({"group": str(y), "items": items})
    return {
        "kind": "chart",
        "chart_type": "column_stacked",
        "template": "cbc_revision_sectores",
        "title": f"Estimación de inversión a materializar {targets[0]}-{targets[-1]}, por sectores",
        "subtitle": "(USD MM, CBC)",
        "slide_title": "CBC: Inversión a materializar por sector",
        "source": "*Otros incluye Puertos e Industria. Fuente: CBC.",
        "categories": groups,
        "series": [{"name": g, "values": series[g], "color": COLOR_REVISION[k]} for k, g in enumerate(GRUPOS_REVISION)],
        "number_format": "#,##0",
        "as_of": short_vintage(last),
        "params": {"desde": desde},
    }


# ---------------------------------------------------------------- total quinquenio por año
def total_quinquenio(trimestre=None, base="cierre", desde_anio=2015, refresh_tcn=False):
    """Inversión del quinquenio según el catastro del mismo trimestre de cada
    año, reexpresada a un único tipo de cambio: cada valor se lleva a pesos con
    el dólar observado al cierre de SU trimestre y se vuelve a dólares con el
    TCN de referencia (cierre del último catastro, o el de hoy)."""
    vs, last = _latest()
    ly, lq = store.vintage_key(last)
    q = int(trimestre or lq)
    if base == "hoy":
        ref = bcch.latest(refresh=refresh_tcn)
        ref_txt = f"ajustados al {fmt_fecha(ref['fecha'])}: ${fmt_miles(ref['valor'])}"
    else:
        ref = bcch.on_or_before(vs[last]["fecha_corte"], refresh=refresh_tcn)
        ref_txt = f"a TCN del {fmt_fecha(ref['fecha'])}: ${fmt_miles(ref['valor'])}"
    cats, vals, nominal, tcns = [], [], [], []
    for y in range(int(desde_anio), ly + 1):
        v = f"{y}-{q}T"
        if v not in vs:
            continue
        tcn_v = bcch.on_or_before(vs[v]["fecha_corte"])
        nom = float(vs[v]["quinquenio"])
        cats.append(str(y))
        nominal.append(nom)
        tcns.append(tcn_v["valor"])
        vals.append(round(nom * tcn_v["valor"] / ref["valor"], 1))
    return {
        "kind": "chart",
        "chart_type": "bar",
        "template": "cbc_total_3t",
        "title": f"Inversión total estimada en el {q}T de cada año según catastro CBC",
        "subtitle": f"(MM USD, {ref_txt})",
        "slide_title": "CBC",
        "source": f"Fuente: Catastro CBC al {short_vintage(last)}. Serie ajustada al TCN observado (BCCh) al cierre del {q}T de cada año.",
        "categories": cats,
        "series": [{"name": "Inversión quinquenio", "values": vals, "color": "156082"}],
        "highlight_last": "FF0000",
        "number_format": "#,##0",
        "as_of": short_vintage(last),
        "detail": {"nominal": nominal, "tcn_cierre": tcns, "tcn_referencia": ref},
        "params": {"trimestre": q, "base": base, "desde_anio": int(desde_anio)},
    }


# ---------------------------------------------------------------- torta por sector
def sectores_pie():
    vs, last = _latest()
    e = vs[last]
    tot = e.get("sector_quinquenio") or {s: sum(v) for s, v in e["sectors"].items()}
    tot = {NOMBRE_SECTOR.get(s, s): v for s, v in tot.items() if v}
    grand = sum(tot.values())
    items = sorted(tot.items(), key=lambda kv: -kv[1])
    return {
        "kind": "chart",
        "chart_type": "pie",
        "template": "cbc_sectores_pie",
        "title": "Inversión total estimada por sectores económicos",
        "subtitle": f"(% del total, al {short_vintage(last)})",
        "slide_title": "CBC",
        "source": f"Fuente: Catastro CBC al {short_vintage(last)}.",
        "categories": [k for k, _ in items],
        "series": [{"name": "% del total", "values": [round(v / grand * 100, 1) for _, v in items]}],
        "point_colors": [COLOR_SECTOR.get(k, "7F7F7F") for k, _ in items],
        "number_format": "0.0",
        "as_of": short_vintage(last),
    }


# ---------------------------------------------------------------- top 10 proyectos
def _norm(s):
    s = "".join(ch for ch in unicodedata.normalize("NFD", s.upper()) if unicodedata.category(ch) != "Mn")
    s = s.replace("…", "")
    return re.sub(r"[^A-Z0-9]+", " ", s).strip()


def match_meta(name_pdf, meta):
    n = _norm(name_pdf)
    for p in meta:
        for cand in [p["display"]] + p.get("aliases", []):
            c = _norm(cand)
            if c == n or (len(min(c, n, key=len)) >= 15 and (c.startswith(n) or n.startswith(c))):
                return p
    return None


def top_proyectos(n=10):
    vs, last = _latest()
    e = vs[last]
    if not e.get("projects"):
        raise RuntimeError(f"El catastro {last} no trae la lista de proyectos (cárgalo desde su PDF).")
    meta = store.load("cbc/proyectos_meta.json", {"projects": []})["projects"]
    y0, y1 = e["years"][0], e["years"][-1]
    rows, missing = [], []
    for p in sorted(e["projects"], key=lambda p: -p["quinquenio"])[: int(n)]:
        m = match_meta(p["name_pdf"], meta)
        if m is None or not all(m.get(k) for k in ("total", "tipologia", "origen", "etapa")):
            missing.append(p["name_pdf"])
        m = m or {}
        rows.append([
            m.get("display") or p["name_pdf"],
            NOMBRE_SECTOR.get(p["sector"], p["sector"]),
            fmt_tabla(m["total"]) if m.get("total") else "s/i",
            fmt_tabla(p["quinquenio"]),
            m.get("tipologia") or "s/i",
            m.get("origen") or "s/i",
            m.get("etapa") or "s/i",
        ])
    return {
        "kind": "table",
        "template": "cbc_top10",
        "title": f"Principales proyectos del quinquenio {y0}-{y1}",
        "slide_title": f"CBC: Principales proyectos del quinquenio {y0}-{y1}",
        "source": f"Fuente: CBC, catastro al {short_vintage(last)}.",
        "columns": ["Proyecto", "Sector", "Total (USD MM)", f"{y0}-{y1} (USD MM)", "Tipología", "Origen", "Etapa"],
        "rows": rows,
        "missing_meta": missing,
        "as_of": short_vintage(last),
        "params": {"n": int(n)},
    }
