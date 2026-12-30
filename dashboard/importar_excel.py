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

y las de "Figuras Minuta IPC <mes>.xlsx" (Informe de Inflación):

  Tabla 1        incidencias proyectadas por división para el mes siguiente
                 (columna D, "nov-26 (p)"); las del mes efectivo las calcula el
                 dashboard con los índices por división del BCCh
  Fig. 2         bienes sensibles a eventos de descuentos masivos (var. % m/m)
  Fig. 3         forwards de IPC (igual que "Gráfico fwr")
  Gasolinas      precios mayoristas (igual que "Combustibles")

y las hojas con la historia diaria de las curvas (planilla de Bloomberg, una
fila por fecha y una columna por plazo: t, t+1, ...):

  MINF           seguros de inflación: variación m/m implícita (.1MINF ... Index)
  CO             futuros del Brent (CO1, CO2, ... Comdty)
  CL             futuros del WTI (CL1, CL2, ... Comdty)
  Gráficos /     tipos de cambio diarios de Bloomberg (CLP ... DXY Curncy), con
  FX diario      los tickers en la fila "Ticker:" y los países en "Nombre:"

Cada importación SE AGREGA a lo ya guardado (las curvas de otras fechas se
conservan para poder comparar), y los datos de una misma fecha se reemplazan.

Uso:
    python3 dashboard/importar_excel.py "Gráficos 13112026.xlsx" [otro.xlsx ...]
    python3 dashboard/importar_excel.py --hojas "Hormuz,Gráficos" "Gráficos 11092026.xlsx"
      (sólo esas hojas: para no cargar pestañas antiguas de un Excel de trabajo)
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
    if n:  # una planilla sin refrescar no pisa el origen del dato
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
    if n:  # una planilla sin refrescar no pisa el origen del dato
        manual.save("ormuz", datos, origen)
        # los estimados AIS quedan solo para después del nuevo último dato (y con factores nuevos)
        from sources import ormuz_ais
        est = ormuz_ais.estimar(bb=datos)
        manual.save("ormuz_estimado", est["datos"], est["origen"])
    # descripción de los tickers (hoja Ormuz de la planilla Bloomberg, F3:H7)
    desc = {}
    for fila in ws.iter_rows(min_row=4, max_row=7, min_col=6, max_col=8, values_only=True):
        campo, vals = fila[0], list(fila[1:])
        if campo and any(isinstance(v, str) and v and not v.startswith(("=", "#N/A")) for v in vals):
            desc[campo] = vals
    if desc:
        manual.save("ormuz_tickers", desc, origen)
        return f"ormuz: {n} días; tickers: " + "; ".join(f"{k}: {v[0]} / {v[1]}" for k, v in desc.items())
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
    hist = manual.load("brent_historico", {}) or {}
    for r in rows(ws, 7, 2):
        d, v = as_date(r[0]), num(r[1])
        if d and v is not None:
            hist[month(d)] = v
    manual.save("brent_historico", hist, origen)
    return _curvas(ws, 3, 7, [2, 3, 4], origen, "brent_futuros", "brent_futuros") + f"; histórico CO1: {len(hist)} meses"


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


# ------------------------------------------------------------------ planilla única de Bloomberg (bloomberg_excel.py)
MESES_EN = {m: i + 1 for i, m in enumerate(["JAN", "FEB", "MAR", "APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC"])}
MESES_ES = {m: i + 1 for i, m in enumerate(["ENE", "FEB", "MAR", "ABR", "MAY", "JUN", "JUL", "AGO", "SEP", "OCT", "NOV", "DIC"])}


def mes_contrato(v):
    """'JAN 27' / 'Jan27' / 'JAN 2027' (FUT_MONTH_YR) -> date(2027, 1, 1)."""
    if isinstance(v, (datetime.date, datetime.datetime)):
        return as_date(v).replace(day=1)
    m = re.match(r"\s*([A-Za-z]{3})\w*\s*'?(\d{2}|\d{4})\s*$", str(v or ""))
    if not m:
        return None
    mon = MESES_EN.get(m.group(1).upper()) or MESES_ES.get(m.group(1).upper())
    y = int(m.group(2))
    return datetime.date(y + 2000 if y < 100 else y, mon, 1) if mon else None


def imp_wti(ws, origen):
    """Hoja 'WTI': histórico CL1 (BDH mensual, col. A/B desde la fila 7)."""
    hist = manual.load("wti_historico", {}) or {}
    n = 0
    for r in rows(ws, 7, 2):
        d, v = as_date(r[0]), num(r[1])
        if d and v is not None:
            hist[month(d)] = v
            n += 1
    if not n:
        return "wti: sin datos (¿falta refrescar las fórmulas de Bloomberg?)"
    manual.save("wti_historico", hist, origen)
    return f"wti: {n} meses de histórico"


def imp_brent(ws, origen):
    """Hoja 'Brent': histórico CO1 (BDH mensual, col. A/B desde la fila 7) y la
    curva de contratos genéricos (col. E..H: n, ticker, contrato, precio) con
    su fecha en F4."""
    grid = [list(r) for r in rows(ws, 1, 8)]
    hist = manual.load("brent_historico", {}) or {}
    n = 0
    for r in grid[6:]:
        d, v = as_date(r[0]), num(r[1])
        if d and v is not None:
            hist[month(d)] = v
            n += 1
    if n:
        manual.save("brent_historico", hist, origen)
    asof = as_date(grid[3][5]) if len(grid) > 3 else None
    curva = {}
    for r in grid[6:]:
        mes, precio = mes_contrato(r[6]), num(r[7])
        if mes and precio is not None:
            curva.setdefault(mes.isoformat(), precio)
    out = f"brent: {n} meses de histórico"
    if asof and curva:
        datos = manual.load("brent_futuros", {}) or {}
        datos[asof.isoformat()] = curva
        manual.save("brent_futuros", datos, origen)
        out += f", curva al {asof} ({len(curva)} contratos)"
    return out


def _sumar_meses(d, n):
    m = d.month - 1 + n
    return datetime.date(d.year + m // 12, m % 12 + 1, 1)


def _habil_antes(d, n=1):
    """n días hábiles (lun-vie) antes de d."""
    while n:
        d -= datetime.timedelta(days=1)
        if d.weekday() < 5:
            n -= 1
    return d


def publicacion_ipc(mes):
    """Día en que el INE publica el IPC del mes anterior a `mes`: el 8, o el
    viernes anterior si cae en fin de semana."""
    d = mes.replace(day=8)
    return d - datetime.timedelta(days=max(0, d.weekday() - 4))


def vencimiento_cl(contrato):
    """Último día de negociación del contrato WTI de `contrato` (mes de entrega):
    3 días hábiles antes del 25 del mes anterior (o del hábil previo al 25)."""
    d = _sumar_meses(contrato, -1).replace(day=25)
    if d.weekday() >= 5:
        d = _habil_antes(d)
    return _habil_antes(d, 3)


def mes_minf(fecha, n):
    """Mes al que corresponde .nMINF a esa fecha: .1MINF es el mes cuyo IPC aún no se
    publica (el anterior, hasta su publicación; desde ese día, el mes en curso).
    El día de la publicación no se usa: la serie cambia de mes ese día."""
    hoy = fecha.replace(day=1)
    pub = publicacion_ipc(hoy)
    if fecha == pub:
        return None
    return _sumar_meses(hoy, n - 1 if fecha > pub else n - 2)


def mes_co(fecha, n):
    """Brent: el contrato de un mes vence el último día hábil de dos meses antes,
    así que CO1 entrega dos meses después del mes en curso."""
    return _sumar_meses(fecha.replace(day=1), n + 1)


def mes_cl(fecha, n):
    """WTI: CL1 entrega el mes siguiente hasta su vencimiento (~día 20); después, el subsiguiente."""
    sig = _sumar_meses(fecha.replace(day=1), 1)
    primero = sig if fecha <= vencimiento_cl(sig) else _sumar_meses(sig, 1)
    return _sumar_meses(primero, n - 1)


def _historia_curvas(ws, origen, nombre, mes_de):
    """Hoja con una fila por fecha (col. A, desde la fila 8) y una columna por plazo
    (B = t, que no se usa; C = 1, D = 2, ...). Guarda {fecha: {mes: valor}}."""
    datos = manual.load(nombre, {}) or {}
    n = 0
    for r in rows(ws, 8):
        f = as_date(r[0]) if r else None
        if not f:
            continue
        curva = {}
        for k, v in enumerate(r[2:], start=1):
            x, mes = num(v), mes_de(f, k)
            if x is not None and mes is not None:
                curva[mes.isoformat()] = x
        if curva:
            datos[f.isoformat()] = curva
            n += 1
    if not n:
        return f"{nombre}: sin datos (¿falta refrescar las fórmulas de Bloomberg?)"
    datos = dict(sorted(datos.items()))
    manual.save(nombre, datos, origen)
    fechas = list(datos)
    return f"{nombre}: {n} fechas ({fechas[0]} a {fechas[-1]})"


def imp_minf(ws, origen):
    return _historia_curvas(ws, origen, "ipc_forwards_hist", mes_minf)


def imp_co(ws, origen):
    return _historia_curvas(ws, origen, "brent_futuros_hist", mes_co)


def imp_cl(ws, origen):
    return _historia_curvas(ws, origen, "wti_futuros_hist", mes_cl)


TICKER_PAIS = {"CLP": "Chile", "BRL": "Brasil", "COP": "Colombia", "MXN": "México", "ARS": "Argentina",
               "EUR": "Europa", "GBP": "Reino Unido", "CNY": "China", "JPY": "Japón", "KRW": "Corea",
               "CAD": "Canadá", "SEK": "Suecia", "DKK": "Dinamarca", "NOK": "Noruega", "DXY": "EE.UU."}


def imp_fx_diario(ws, origen):
    """Tipos de cambio diarios (hoja "Gráficos" de los Excel de trabajo / "FX diario"):
    fila "Ticker:" con 'CLP Curncy' ... 'DXY Curncy' (cotización de mercado: USDCLP,
    EURUSD, GBPUSD, DXY...) y los datos desde la fila siguiente a "Nombre:". Se leen
    las fechas mientras sean crecientes (debajo hay otras tablas)."""
    cols, inicio = {}, None
    grid = rows(ws, 1)
    for i, r in enumerate(grid, 1):
        a = str(r[0] or "").strip().lower()
        if a == "ticker:":
            for j, t in enumerate(r[1:], 1):
                mon = str(t or "").split(" ")[0].upper()
                if mon in TICKER_PAIS and str(t).strip().lower().endswith("curncy"):
                    cols[j] = TICKER_PAIS[mon]
        if a == "nombre:":
            inicio = i + 1
            break
    if not cols or not inicio:
        return None
    datos = manual.load("fx_diario", {}) or {}
    n, prev = 0, None
    for r in rows(ws, inicio):
        f = as_date(r[0]) if r else None
        if not f or (prev and f <= prev):
            break
        prev = f
        for j, pais in cols.items():
            v = num(r[j]) if j < len(r) else None
            if v:
                datos.setdefault(pais, {})[f.isoformat()] = v
        n += 1
    if not n:
        return "fx_diario: sin datos (¿falta refrescar las fórmulas de Bloomberg?)"
    manual.save("fx_diario", {p: dict(sorted(v.items())) for p, v in datos.items()}, origen)
    return f"fx_diario: {len(cols)} monedas, {n} días (hasta {prev})"


def imp_ipc_forwards(ws, origen):
    """Hoja 'IPC forwards': fecha del dato en C1; meses y variación m/m desde la fila 4.
    Si la curva es idéntica a una ya guardada (la hoja no se actualizó y C1 tomó la
    fecha de hoy), no se guarda."""
    grid = [list(r) for r in rows(ws, 1, 3)]
    asof = as_date(grid[0][2])
    curva = {}
    for r in grid[3:]:
        d, v = as_date(r[0]), num(r[1])
        if d and v is not None:
            curva[month(d)] = v
    if not (asof and curva):
        return "ipc_forwards: falta la fecha del dato (C1) o la curva"
    datos = manual.load("ipc_forwards", {}) or {}
    igual = next((f for f, c in datos.items() if f != asof.isoformat() and
                  {k: v for k, v in c.items() if v < 20} == curva), None)
    if igual:
        return f"ipc_forwards: la curva pegada es la misma del {igual}; no se guarda con fecha {asof}"
    datos[asof.isoformat()] = curva
    manual.save("ipc_forwards", datos, origen)
    return f"ipc_forwards {asof}: {len(curva)} meses"


def imp_pib_consenso(ws, origen):
    """Hoja 'PIB consenso': año en B1; mes, Bloomberg, FMI, BCCh desde la fila 4."""
    grid = [list(r) + [None] * 11 for r in rows(ws, 1, 11)]
    year = str(int(num(grid[0][1]))) if num(grid[0][1]) else None
    if not year:
        return "pib_proyecciones: falta el año en B1"
    datos = manual.load("pib_proyecciones", {}) or {}
    serie = datos.setdefault(year, {})
    n = 0
    for r in grid[3:]:
        d = as_date(r[0])
        vals = {k: num(v) for k, v in zip(["Bloomberg", "FMI", "BCCh"], r[1:4]) if num(v) is not None}
        if d and vals:
            # se agrega a lo guardado: una celda vacía en la planilla no borra un dato ya cargado
            # (p.ej. el IPoM escrito en el dashboard antes de que llegue a la planilla)
            serie.setdefault(month(d), {}).update(vals)
            n += 1
    # consenso ECFC por ticker (columnas F:G, BDH mensual al cierre de cada mes; J1 = dato de
    # hoy, K1 = fecha del refresh): manda sobre la columna B (pedido del usuario, 14-dic), que
    # queda solo para los meses que el ticker no trae
    auto = 0
    ecfc = {}
    for r in grid[3:]:
        d, v = as_date(r[5]), num(r[6])
        if d and v is not None:
            ecfc[month(d)] = v
    hoy_v, hoy_d = num(grid[0][9]) if len(grid[0]) > 10 else None, as_date(grid[0][10]) if len(grid[0]) > 10 else None
    if hoy_v is not None and hoy_d:
        ecfc[month(hoy_d)] = hoy_v
    for m, v in ecfc.items():
        serie.setdefault(m, {})["Bloomberg"] = round(v, 2)
        auto += 1
    datos[year] = dict(sorted(serie.items()))
    manual.save("pib_proyecciones", datos, origen)
    return f"pib_proyecciones {year}: {n} meses" + (f" ({auto} con el ticker ECFC)" if auto else "")


def _fecha_firma(v):
    """'As Of' de una corredora en FXFC: '02DEC2026_...' (o una fecha)."""
    if isinstance(v, datetime.datetime):
        return v.date()
    if isinstance(v, datetime.date):
        return v
    m = re.match(r"(\d{2})([A-Za-z]{3})(\d{4})", str(v).strip())
    if not m:
        return None
    meses = ["JAN", "FEB", "MAR", "APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC"]
    mes = m.group(2).upper()
    return datetime.date(int(m.group(3)), meses.index(mes) + 1, int(m.group(1))) if mes in meses else None


def bloques_fxfc(ws):
    """Bloques exportados de la pantalla FXFC de Bloomberg (uno o varios por
    hoja): 'Forecast <par>', 'As of <fecha>', encabezado 'Consensus' con los
    horizontes, filas 'Median Forecast' y 'Forward' (spot en la col. B)."""
    out, cur, head = [], None, {}
    for r in rows(ws, 1, 16):
        r = list(r) + [None] * (16 - len(r))
        tag = str(r[0]).strip() if r[0] is not None else ""
        if tag == "Forecast":
            cur = {"par": str(r[1]).strip(), "fecha": None, "horizontes": [], "mediana": [], "forward": [], "spot": None}
            out.append(cur)
            head = {}
        elif cur is None:
            continue
        elif tag == "As of":
            cur["fecha"] = as_date(r[1])
        elif tag == "Consensus":
            head = {i: (str(v).strip() if not isinstance(v, (int, float)) else str(int(v))) for i, v in enumerate(r) if i >= 3 and v not in (None, "")}
            cur["horizontes"] = list(head.values())
        elif tag in ("Median Forecast", "Forward") and head:
            vals = [num(r[i]) for i in head]
            if tag == "Median Forecast":
                cur["mediana"] = vals
            else:
                cur["forward"] = vals
                cur["spot"] = num(r[1])
        elif tag == "Firm" and head:
            cur["n"] = [0] * len(head)
        elif tag.startswith("*"):
            head = {}
        elif tag and head and "n" in cur and r[2] is not None:
            # Fila de una corredora: los valores con '*' (más de 36 días) vienen
            # como texto y Bloomberg los excluye de la mediana; aquí también.
            vals = [r[i] if isinstance(r[i], (int, float)) else None for i in head]
            for j, v in enumerate(vals):
                if v is not None:
                    cur["n"][j] += 1
            f = _fecha_firma(r[2])
            if f and any(v is not None for v in vals):
                cur.setdefault("firmas", []).append([f.isoformat(), vals])
    return [b for b in out if b["fecha"] and b["horizontes"]]


def imp_fxfc(ws, origen):
    bloques = bloques_fxfc(ws)
    if not bloques:
        return None
    datos = manual.load("fx_bloques", {}) or {}
    for b in bloques:
        datos.setdefault(b["par"], {})[b["fecha"].isoformat()] = {k: b[k] for k in ("horizontes", "mediana", "forward", "spot", "n", "firmas") if k in b}
    manual.save("fx_bloques", datos, origen)
    return f"fx_bloques {bloques[0]['par']}: {len(bloques)} fecha(s), última {max(b['fecha'] for b in bloques)}"


def imp_proyeccion_ipc(ws, origen):
    """'Tabla 1' del Excel de figuras: mes efectivo en C2, incidencias
    proyectadas del mes siguiente en D3:D15 (13 divisiones, en el orden del
    INE) y el total en D16. También la pestaña 'Proyección IPC' de la planilla
    única: mes proyectado en B1 y las 13 incidencias + total en B4:B17."""
    grid = [list(r) + [None] * 4 for r in rows(ws, 1, 4)]
    if str(ws.title).strip().lower() == "proyección ipc":
        mes, vals = as_date(grid[0][1]), [num(r[1]) for r in grid[3:17]]
    else:
        efectivo = as_date(grid[1][2])
        mes = efectivo and (efectivo.replace(day=28) + datetime.timedelta(days=4)).replace(day=1)
        vals = [num(r[3]) for r in grid[2:16]]
    if not mes or len(vals) < 14 or any(v is None for v in vals):
        return "proyeccion_ipc: faltan el mes o alguna de las 13 incidencias y el total"
    datos = manual.load("proyeccion_ipc", {}) or {}
    datos[month(mes)] = {"incidencias": vals[:13], "total": vals[13]}
    manual.save("proyeccion_ipc", datos, origen)
    return f"proyeccion_ipc {month(mes)}: total {vals[13]:.2f}"


def imp_bienes_sensibles(ws, origen):
    """Mes en la columna A y variación % m/m en la B (desde la primera fila con fecha)."""
    datos = manual.load("bienes_sensibles", {}) or {}
    n = 0
    for r in rows(ws, 1, 2):
        d, v = as_date(r[0]), num(r[1]) if len(r) > 1 else None
        if d and v is not None:
            datos[month(d)] = v
            n += 1
    if n:
        manual.save("bienes_sensibles", dict(sorted(datos.items())), origen)
    return f"bienes_sensibles: {n} meses"


IMPORTERS = {
    # Excel de trabajo
    "Combustibles": imp_combustibles,
    "Hormuz": imp_hormuz,
    "Oil": imp_oil,
    "Gráfico fwr": imp_fwr,
    "PIB 2027": imp_pib,
    "Resumen": imp_resumen_fx,
    # planilla única de Bloomberg
    "Brent": imp_brent,
    "WTI": imp_wti,
    "Ormuz": imp_hormuz,
    "IPC forwards": imp_ipc_forwards,
    "PIB consenso": imp_pib_consenso,
    # Excel de figuras del Informe de Inflación
    "Tabla 1": imp_proyeccion_ipc,
    "Fig. 2": imp_bienes_sensibles,
    "Fig. 3": imp_fwr,
    "Gasolinas": imp_combustibles,
    # pestañas propias de la planilla única
    "Proyección IPC": imp_proyeccion_ipc,
    "Bienes sensibles": imp_bienes_sensibles,
    # historia diaria de curvas
    "MINF": imp_minf,
    "CO": imp_co,
    "CL": imp_cl,
    # tipos de cambio diarios de Bloomberg
    "Gráficos": imp_fx_diario,
    "FX diario": imp_fx_diario,
}


def importar(path, hojas=None):
    """hojas: nombres de pestañas a cargar (None = todas las que reconoce)."""
    path = Path(path)
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    log = []
    solo = {h.strip().lower() for h in hojas} if hojas else None
    for name in wb.sheetnames:
        if solo is not None and name.strip().lower() not in solo:
            continue
        ws = wb[name]
        key = next((k for k in IMPORTERS if name.strip().lower() == k.lower() or
                    (k == "PIB 2027" and re.fullmatch(r"PIB 20\d\d", name.strip()))), None)
        if key:
            res = IMPORTERS[key](ws, f"{path.name} / hoja {name}")
            if res:
                log.append(res)
            continue
        first = next(rows(ws, 1, 1), (None,))
        if first and first[0] == "Forecast":  # exportación FXFC (hojas por moneda)
            r = imp_fxfc(ws, f"{path.name} / hoja {name}")
            if r:
                log.append(r)
    return log or [f"{path.name}: no tiene hojas que reconozca ({', '.join(IMPORTERS)}, o exportaciones FXFC)"]


if __name__ == "__main__":
    args, hojas = sys.argv[1:], None
    if args[:1] == ["--hojas"]:
        hojas, args = args[1].split(","), args[2:]
    for p in args:
        for line in importar(p, hojas):
            print(line)
