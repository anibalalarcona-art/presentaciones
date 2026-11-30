"""
Importa el historial de catastros CBC desde "1. Actividad.xlsx", hoja CBC4:
un bloque de 5 columnas por catastro trimestral (fila 2 = fecha del catastro,
fila 3 = años "2026e".."2030e"), con la inversión a materializar por sector
(filas 4 a 11) y el total (fila 12). Es la misma base que alimentaba el
gráfico de revisiones del deck de agosto, pero desde 2012 y con todos los
sectores separados.
"""
import datetime

import openpyxl

QUARTER_END = {3: 31, 6: 30, 9: 30, 12: 31}


def import_cbc4(xlsx_path, sheet="CBC4"):
    wb = openpyxl.load_workbook(xlsx_path, data_only=True, read_only=True)
    ws = wb[sheet]
    rows = [list(r) for r in ws.iter_rows(min_row=1, max_row=12, values_only=True)]
    width = max(len(r) for r in rows)
    rows = [r + [None] * (width - len(r)) for r in rows]
    sector_rows = [(r[1].strip(), r) for r in rows[3:11] if r[1]]
    total_row = rows[11]

    out = {}
    for c in range(width):
        d = rows[1][c]
        if not isinstance(d, datetime.datetime):
            continue
        if d.month not in QUARTER_END:
            raise ValueError(f"CBC4: fecha de catastro inesperada {d:%Y-%m-%d} en la columna {c + 1}")
        q = d.month // 3
        vintage = f"{d.year}-{q}T"
        years = [int(str(rows[2][c + k]).rstrip("e")) for k in range(5)]
        if years[0] != d.year or years != list(range(d.year, d.year + 5)):
            raise ValueError(f"CBC4: los años del bloque {vintage} no calzan ({years})")
        sectors = {}
        for name, r in sector_rows:
            vals = [r[c + k] for k in range(5)]
            if all(v in (None, "") for v in vals):
                continue
            sectors[name] = [float(v or 0) for v in vals]
        total = [float(total_row[c + k] or 0) for k in range(5)]
        out[vintage] = {
            "fecha_corte": datetime.date(d.year, d.month, QUARTER_END[d.month]).isoformat(),
            "years": years,
            "sectors": sectors,
            "total": total,
            "quinquenio": sum(total),
            "source": "1. Actividad.xlsx (hoja CBC4)",
        }
    return out
