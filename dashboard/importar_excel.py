#!/usr/bin/env python3
"""
Importa los datos de Bloomberg (y otros que no tienen fuente pública) desde
los Excel de trabajo del usuario, a dashboard/data/manual/.

Reconoce las hojas por su nombre (las mismas de "Gráficos <fecha>.xlsx"):

  Combustibles   precios mayoristas semanales 93 / 97 / diésel ($/lt)
  Hormuz         buques que cruzan el Estrecho de Ormuz (este-oeste, oeste-este)
  Oil            futuros del Brent (columnas C/D/E, con su fecha en la fila 3)
  Gráfico fwr    forwards de IPC: variación mensual implícita (C/D/E, fecha en fila 1)
  PIB 2027       proyecciones de PIB por institución (Bloomberg, FMI, BCCh)
  Resumen        proyecciones de tipo de cambio (forward y mediana Bloomberg,
                 actual y de hace un mes) por moneda

Cada importación SE AGREGA a lo ya guardado (las curvas de otras fechas se
conservan para poder comparar), y los datos de una misma fecha se reemplazan.

Uso:
    python3 dashboard/importar_excel.py "Gráficos 13112026.xlsx" [otro.xlsx ...]
"""
import datetime
import re
import sys
from pathlib import Path

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parent))
import manual  # noqa: E402


def as_date(v):
    if isinstance(v, datetime.datetime):
        return v.date()
    if isinstance(v, datetime.date):
        return v
    if isinstance(v, (int, float)) and 20000 < v < 80000:  # número de serie de Excel
        return datetime.date(1899, 12, 30) + datetime.timedelta(days=int(v))
    if isinstance(v, str):
        for fmt in ("%a %b %d %Y", "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y"):
            try:
                return datetime.datetime.strptime(v.strip(), fmt).date()
            except ValueError:
                pass
    return None


def num(v):
    return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def month(d):
    return d.replace(day=1).isoformat()


def rows(ws, min_row=1, max_col=None):
    return ws.iter_rows(min_row=min_row, max_col=max_col, values_only=True)


# ------------------------------------------------------------------ hojas
def imp_combustibles(ws, origen):
    datos = manual.load("combustibles", {}) or {}
    n = 0
    for r in rows(ws, 3, 4):
        d = as_date(r[0])
        vals = [num(x) for x in r[1:4]]
        if d and all(v is not None for v in vals):
            datos[d.isoformat()] = vals
            n += 1
    manual.save("combustibles", datos, origen)
    return f"combustibles: {n} semanas"


def imp_hormuz(ws, origen):
    datos = manual.load("ormuz", {}) or {}
    n = 0
    for r in rows(ws, 7, 3):
        d = as_date(r[0])
        a, b = num(r[1]), num(r[2])
        if d and a is not None and b is not None:
            datos[d.isoformat()] = [a, b]
            n += 1
    manual.save("ormuz", datos, origen)
    return f"ormuz: {n} días"


def _curvas(ws, header_row, first_row, cols, origen, nombre, label):
    """Curvas por fecha de dato: columnas `cols` (índices 0-based), con su
    fecha en `header_row`, y el mes en la columna A."""
    datos = manual.load(nombre, {}) or {}
    head = list(next(rows(ws, header_row, max(cols) + 1)))
    out = []
    for c in cols:
        asof = as_date(head[c])
        if not asof:
            continue
        curva = {}
        for r in rows(ws, first_row, max(cols) + 1):
            d = as_date(r[0])
            v = num(r[c]) if c < len(r) else None
            if d and v is not None:
                curva[month(d)] = v
        if curva:
            datos[asof.isoformat()] = curva
            out.append(f"{asof.isoformat()} ({len(curva)} meses)")
    manual.save(nombre, datos, origen)
    return f"{label}: " + ", ".join(out)


def imp_oil(ws, origen):
    return _curvas(ws, 3, 7, [2, 3, 4], origen, "brent_futuros", "brent_futuros")


def imp_fwr(ws, origen):
    return _curvas(ws, 1, 2, [2, 3, 4], origen, "ipc_forwards", "ipc_forwards")


def imp_pib(ws, origen):
    title = " ".join(str(x) for x in next(rows(ws, 1, 6)) if x)
    m = re.search(r"(20\d\d)", title)
    if not m:
        return "PIB: no encontré el año en el título de la hoja"
    year = m.group(1)
    head = list(next(rows(ws, 3, 6)))
    insts = {i: str(h).strip() for i, h in enumerate(head) if h and i >= 2}
    datos = manual.load("pib_proyecciones", {}) or {}
    serie = datos.setdefault(year, {})
    n = 0
    for r in rows(ws, 4, 6):
        d = as_date(r[1])
        if not d:
            continue
        vals = {insts[i]: num(r[i]) for i in insts if i < len(r) and num(r[i]) is not None and insts[i] != "EEE"}
        if vals:
            serie[month(d)] = vals
            n += 1
    manual.save("pib_proyecciones", datos, origen)
    return f"pib_proyecciones {year}: {n} meses"


def imp_resumen_fx(ws, origen):
    """Hoja 'Resumen' del libro de tipo de cambio: bloques de 4 filas por moneda."""
    grid = [list(r) for r in rows(ws, 1, 26)]
    horizontes = [str(x).strip() for x in grid[1][4:8] if x]  # E2:H2  ("Q4 26", ...)
    monedas, fechas = {}, []
    i = 3  # fila 4
    while i + 3 < len(grid):
        blk = grid[i:i + 4]
        nombre, ticker = blk[0][1], blk[0][9]
        if not nombre or not ticker:
            i += 1
            continue
        series = {}
        for r in blk:
            if r[2]:
                series[str(r[2]).strip()] = [num(x) for x in r[3:8]]
        f1, f0 = as_date(blk[0][21]), as_date(blk[1][21])  # columna V: fecha del dato (1 mes / actual)
        if f0:
            fechas.append((f0, f1))
        monedas[str(ticker).strip()] = {"nombre": str(nombre).strip(), **series}
        i += 4
    if not monedas or not fechas:
        return "fx_proyecciones: no reconocí la tabla de la hoja Resumen"
    f0, f1 = max(fechas)
    datos = manual.load("fx_proyecciones", {}) or {}
    datos[f0.isoformat()] = {"fecha_1m": f1.isoformat() if f1 else None, "horizontes": horizontes, "monedas": monedas}
    manual.save("fx_proyecciones", datos, origen)
    return f"fx_proyecciones {f0.isoformat()}: {len(monedas)} monedas, horizontes {horizontes}"


IMPORTERS = {
    "Combustibles": imp_combustibles,
    "Hormuz": imp_hormuz,
    "Oil": imp_oil,
    "Gráfico fwr": imp_fwr,
    "PIB 2027": imp_pib,
    "Resumen": imp_resumen_fx,
}


def importar(path):
    path = Path(path)
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    log = []
    for name in wb.sheetnames:
        key = next((k for k in IMPORTERS if name.strip().lower() == k.lower() or
                    (k == "PIB 2027" and re.fullmatch(r"PIB 20\d\d", name.strip()))), None)
        if key:
            log.append(IMPORTERS[key](wb[name], f"{path.name} / hoja {name}"))
    return log or [f"{path.name}: no tiene hojas que reconozca ({', '.join(IMPORTERS)})"]


if __name__ == "__main__":
    for p in sys.argv[1:]:
        for line in importar(p):
            print(line)
