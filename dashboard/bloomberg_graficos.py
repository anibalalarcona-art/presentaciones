"""
Gráficos de la presentación base dentro de la planilla de Bloomberg.

Cada pestaña "G. ..." calcula, con fórmulas de Excel, lo que muestra un gráfico de la
presentación a partir de las pestañas que se refrescan en Bloomberg (FX diario, FX <par>,
Ormuz, MINF, Brent, CO, WTI, CL, PIB consenso), y trae el gráfico nativo con el formato
de las plantillas originales (templates/charts). Al hacer Bloomberg > Refresh Workbook
(o al pegar una exportación FXFC nueva) se recalculan las fórmulas y los gráficos.

Las reglas son las del dashboard (ver METODOLOGIA.md):
  Paridades     índice 1-ene del año del último dato = 100 (base: cierre en o antes del 1-ene).
  Tabla         variación % del spot contra 1 semana, 1, 3, 6 y 12 meses y el cierre del año anterior.
  Proyecciones  spot y 4 trimestres; forward y mediana de los pronósticos hechos en el mes de
                cada exportación FXFC (como la hoja "Resumen"), la última y la anterior.
  Brent / WTI   cierre de mes del primer contrato (meses terminados) y las curvas de hoy, hace
                1 mes y la de referencia (27-feb-2026), cada contrato en su mes de entrega y
                enlazadas con el cierre del mes anterior a la curva.
  Ormuz         últimos 180 días, barras apiladas por sentido y total.
  IPC           var. a/a efectiva (índice del INE, extendido con CNPINSMO) y la implícita en
                los seguros (MINF) de hoy, hace 1 mes y la referencia, encadenados sobre el
                último IPC conocido a la fecha de cada curva; tabla de 18 meses.
  PIB           barras por trimestre (EEE, Bloomberg, FMI, BCCh); la columna Bloomberg sale
                del ticker ECFC de la pestaña PIB consenso; las otras se escriben a mano.

El gráfico se inserta después de guardar con openpyxl (inyectar), copiando el XML de la
plantilla y apuntando sus series a las celdas de la pestaña.
"""
import copy
import datetime
import re
import zipfile
from pathlib import Path

from lxml import etree
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.formula import ArrayFormula

ROOT = Path(__file__).resolve().parent
TPL = ROOT / "templates" / "charts"

AZUL = PatternFill("solid", fgColor="0334CE")
AMARILLO = PatternFill("solid", fgColor="FFF2CC")
GRIS_F = PatternFill("solid", fgColor="E9E9E9")
BLANCO_B = Font(name="Arial", bold=True, color="FFFFFF")
B = Font(name="Arial", bold=True)
NOTA = Font(name="Arial", italic=True, color="666666")
FECHA, MES = "dd-mm-yyyy", "mmm-yy"
MESES3 = '"ene","feb","mar","abr","may","jun","jul","ago","sep","oct","nov","dic"'
MESES_EN = '"JAN","FEB","MAR","APR","MAY","JUN","JUL","AUG","SEP","OCT","NOV","DEC"'
EMU_COL, EMU_FILA = 609600, 190500  # ancho de columna (8,43) y alto de fila (15 pt) por defecto

# hoja de datos -> rangos de las fórmulas BDH de bloomberg_excel.py
FXD = "'FX diario'"
FXD_A = f"{FXD}!$A$11:$A$3010"
CO_A, CO_V = "CO!$A$8:$A$1007", "CO!$C$8:$AL$1007"
CL_A, CL_V = "CL!$A$8:$A$1007", "CL!$C$8:$AL$1007"
MINF_A, MINF_B, MINF_V = "MINF!$A$8:$A$1007", "MINF!$B$8:$B$1007", "MINF!$C$8:$T$1007"
ORM_A = "Ormuz!$A$7:$A$766"


def _cab(ws, fila, col, textos):
    for i, t in enumerate(textos):
        c = ws.cell(row=fila, column=col + i, value=t)
        c.font, c.fill = BLANCO_B, AZUL
        c.alignment = Alignment(horizontal="center", wrap_text=True)


def _ref(ws, c1, r1, c2=None, r2=None):
    hoja = "'" + ws.title.replace("'", "''") + "'"
    a = f"${L(c1)}${r1}"
    return f"{hoja}!{a}" if c2 is None else f"{hoja}!{a}:${L(c2)}${r2}"


def _etiqueta(celda, ultima):
    """'14-dic' (con '-25' si es de otro año que la última curva), sin depender del idioma de Excel."""
    return (f'=IF({celda}="","",DAY({celda})&"-"&CHOOSE(MONTH({celda}),{MESES3})'
            f'&IF(YEAR({celda})<>YEAR({ultima}),"-"&RIGHT(YEAR({celda}),2),""))')


def _pub(f):
    """Día en que el INE publica el IPC del mes anterior al de la fecha f: el 8 o el viernes previo."""
    d8 = f"DATE(YEAR({f}),MONTH({f}),8)"
    return f"({d8}-MAX(0,WEEKDAY({d8},3)-4))"


def _nota(ws, celda, texto):
    ws[celda] = texto
    ws[celda].font = NOTA


class Grafico:
    def __init__(self, ws, plantilla, col, fila, ancho, alto, series, titulo=None, subtitulo=None,
                 titulo_ref=None, formato=None, leyenda=False, unir=False, colores=None, nombre="", cat_texto=False):
        self.ws, self.plantilla, self.col, self.fila = ws, plantilla, col, fila
        self.cx, self.cy = int(ancho), int(alto)
        self.series, self.titulo, self.subtitulo, self.titulo_ref = series, titulo, subtitulo, titulo_ref
        self.formato, self.leyenda, self.unir, self.colores, self.nombre = formato, leyenda, unir, colores, nombre
        self.cat_texto = cat_texto  # categorías de texto (strRef) en vez de fechas o números


# ------------------------------------------------------------------ paridades y tabla
REGIONES = [("Latam", "paridades_latam", ["Chile", "Brasil", "Colombia", "México", "Argentina"], "depreciación"),
            ("Desarrollados", "paridades_desarrollados", ["Europa", "Reino Unido", "EE.UU."], "apreciación"),
            ("Asia", "paridades_asia", ["China", "Japón", "Corea"], "depreciación"),
            ("Otros desarrollados", "paridades_otros", ["Canadá", "Suecia", "Dinamarca", "Noruega"], "depreciación")]


def hoja_paridades(wb, fx_diario, pos):
    """fx_diario: [(moneda, país)] en el orden de las columnas B.. de "FX diario"."""
    ws = wb.create_sheet("G. Paridades", pos)
    ws.sheet_properties.tabColor = "00B050"
    ws["A1"] = "Paridades por región (índice, 1-ene del año del último dato = 100)"
    ws["A1"].font = Font(name="Arial", bold=True, size=12)
    _nota(ws, "A2", "Se actualiza sola con la pestaña FX diario (Bloomberg > Refresh Workbook). *Aumento indica "
                    "depreciación (Desarrollados: apreciación). Fuente: Bloomberg.")
    c0, n = 18, 270  # columna R; 270 días hábiles (más de un año)
    col = {p: c0 + 2 + i for i, (_, p) in enumerate(fx_diario)}
    S = lambda r: f"${L(c0 + 1)}${r}"  # noqa: E731
    ws.cell(row=1, column=c0, value="Cálculo (no editar)").font = B
    for r, (rot, f) in enumerate([
            ("Último dato", f"=MAX({FXD_A})"), ("Base (1-ene)", f"=DATE(YEAR({S(2)}),1,1)"),
            ("N° de fechas", f"=COUNT({FXD_A})"), ("Fila base", f"=MATCH({S(3)},{FXD_A},1)"),
            ("Fila inicio", f"=IF(INDEX({FXD_A},{S(5)})<{S(3)},{S(5)}+1,{S(5)})")], 2):
        ws.cell(row=r, column=c0, value=rot)
        c = ws.cell(row=r, column=c0 + 1, value=f)
        if r <= 3:
            c.number_format = FECHA
    _cab(ws, 8, c0, ["n", "Fecha"] + [p for _, p in fx_diario])
    ws.cell(row=9, column=c0, value="Base")
    r0 = 10
    for j, (_, p) in enumerate(fx_diario):
        cl = L(2 + j)  # columna de la moneda en FX diario
        ws.cell(row=9, column=col[p], value=f"=INDEX({FXD}!${cl}$11:${cl}$3010,{S(5)})")
    for i in range(n):
        r = r0 + i
        nr = f"${L(c0)}{r}"
        ws.cell(row=r, column=c0, value=f"={S(6)}+{i}")
        ws.cell(row=r, column=c0 + 1, value=f"=IF({nr}<={S(4)},INDEX({FXD_A},{nr}),{S(2)})").number_format = FECHA
        for j, (_, p) in enumerate(fx_diario):
            cl, cb = L(2 + j), L(col[p])
            v = f"INDEX({FXD}!${cl}$11:${cl}$3010,{nr})"
            ws.cell(row=r, column=col[p],
                    value=f"=IF({nr}<={S(4)},IFERROR(100/({cb}$9/{v}),NA()),NA())").number_format = "0.0"
    for k in range(c0, c0 + 2 + len(fx_diario)):
        ws.column_dimensions[L(k)].width = 11
    # títulos con el año de la base (cambian solos el 1-ene)
    graficos = []
    for k, (nombre, plantilla, paises, sentido) in enumerate(REGIONES):
        rt = 3 + k
        ws.cell(row=rt, column=c0 + 3, value=f'="Paridades {nombre}"&CHAR(10)&"(índice, 1-ene-"&YEAR({S(3)})&"=100)"')
        x, y = (k % 2) * 8, 3 + (k // 2) * 17
        graficos.append(Grafico(
            ws, plantilla, x, y, 8 * EMU_COL - 60000, 16 * EMU_FILA,
            [(_ref(ws, col[p], 8), _ref(ws, c0 + 1, r0, c0 + 1, r0 + n - 1), _ref(ws, col[p], r0, col[p], r0 + n - 1))
             for p in paises],
            titulo_ref=_ref(ws, c0 + 3, rt), titulo=f"Paridades {nombre}\n(índice, 1-ene-{datetime.date.today().year}=100)",
            nombre=f"Paridades {nombre}", unir=True))
    ws.cell(row=2, column=c0 + 3, value="Títulos de los gráficos").font = B
    return graficos


def hoja_tabla_tc(wb, fx_diario, pos):
    ws = wb.create_sheet("G. Tipos de cambio", pos)
    ws.sheet_properties.tabColor = "00B050"
    ws.sheet_view.showGridLines = False
    col = {p: L(2 + i) for i, (_, p) in enumerate(fx_diario)}
    ws["B1"] = "Tipos de cambio (% var.)"
    ws["B1"].font = Font(name="Arial", bold=True, size=12)
    ws["B2"] = "Al:"
    ws["C2"] = f"=MAX({FXD_A})"
    ws["C2"].number_format = FECHA
    ws["C2"].font = B
    ws.merge_cells("C2:D2")
    plazos = [("1w", "$C$2-7"), ("1m", "EDATE($C$2,-1)"), ("3m", "EDATE($C$2,-3)"), ("6m", "EDATE($C$2,-6)"),
              ("1y", "EDATE($C$2,-12)"), ("YTD", "DATE(YEAR($C$2)-1,12,31)")]
    _cab(ws, 4, 2, ["", "Spot"] + [p for p, _ in plazos])
    orden = [("Desarrollados", ["EE.UU.", "Europa", "Reino Unido"], "apreciación"),
             ("Latam", ["Chile", "Brasil", "Colombia", "México", "Argentina"], "depreciación"),
             ("Asia", ["China", "Japón", "Corea"], "depreciación"),
             ("Otros desarrollados", ["Canadá", "Suecia", "Dinamarca", "Noruega"], "depreciación")]
    fmt_spot = {"EE.UU.": "0.0", "Europa": "0.00", "Reino Unido": "0.00", "Brasil": "0.00", "México": "0.00",
                "China": "0.00", "Canadá": "0.00", "Suecia": "0.00", "Dinamarca": "0.00", "Noruega": "0.00"}
    fino = Side(style="thin", color="D3D3D3")
    r = 5
    rojo, azul = Font(name="Arial", color="C00000"), Font(name="Arial", color="002060")
    for reg, paises, sentido in orden:
        c = ws.cell(row=r, column=2, value=f"{reg} (aumento indica {sentido})")
        c.font = Font(name="Arial", bold=True, italic=True)
        for k in range(2, 10):
            ws.cell(row=r, column=k).fill = GRIS_F
        r += 1
        ini = r
        for p in paises:
            cl = col[p]
            v = f"{FXD}!${cl}$11:${cl}$3010"
            ws.cell(row=r, column=2, value=p).font = Font(name="Arial", bold=p == "Chile")
            ws.cell(row=r, column=3, value=f"=IFERROR(INDEX({v},MATCH($C$2,{FXD_A},1)),\"\")").number_format = \
                fmt_spot.get(p, "#,##0")
            for j, (_, t) in enumerate(plazos, 4):
                ws.cell(row=r, column=j, value=f"=IFERROR(($C{r}/INDEX({v},MATCH({t},{FXD_A},1))-1)*100,\"\")"
                        ).number_format = "0.0"
            for k in range(2, 10):
                ws.cell(row=r, column=k).border = Border(bottom=fino)
                ws.cell(row=r, column=k).alignment = Alignment(horizontal="left" if k == 2 else "center")
            r += 1
        rango = f"D{ini}:I{r - 1}"
        if sentido == "apreciación":
            ws.conditional_formatting.add(rango, FormulaRule(formula=[f"AND(ISNUMBER(D{ini}),D{ini}<0)"], font=rojo))
            ws.conditional_formatting.add(rango, FormulaRule(formula=[f"AND(ISNUMBER(D{ini}),D{ini}>=0)"], font=azul))
        else:
            ws.conditional_formatting.add(rango, FormulaRule(formula=[f"AND(ISNUMBER(D{ini}),D{ini}>0)"], font=rojo))
            ws.conditional_formatting.add(rango, FormulaRule(formula=[f"AND(ISNUMBER(D{ini}),D{ini}<=0)"], font=azul))
    _nota(ws, f"B{r + 1}", "Rojo: depreciación respecto del dólar. Fuente: Bloomberg.")
    _nota(ws, f"B{r + 2}", "Se actualiza sola con la pestaña FX diario. Plazos: el último cierre en o antes de "
                           "la fecha (1w: 7 días antes; YTD: 31-dic del año anterior).")
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 34
    for k in "CDEFGHI":
        ws.column_dimensions[k].width = 9
    return []


# ------------------------------------------------------------------ proyecciones (FXFC)
def hoja_proyecciones(wb, pares, nombres, aprecia, pos):
    """15 gráficos: forward y mediana de analistas, la exportación FXFC más reciente de
    cada pestaña "FX <par>" y la anterior (como las hojas "Resumen" / "Gráficos PPT")."""
    ws = wb.create_sheet("G. Proyecciones TC", pos)
    ws.sheet_properties.tabColor = "00B050"
    ws["A1"] = "Proyecciones de Tipo de Cambio y precios forward"
    ws["A1"].font = Font(name="Arial", bold=True, size=12)
    _nota(ws, "A2", "Se actualiza al pegar una exportación FXFC nueva debajo de la última en cada pestaña "
                    "FX <par>: compara la más reciente con la anterior. Mediana: pronósticos hechos en el mes de "
                    "cada exportación. Fuente: Bloomberg.")
    c0 = 21  # U
    ws.cell(row=1, column=c0, value="Cálculo (no editar)").font = B
    ws.cell(row=2, column=c0, value="Rezago '1 mes' (n° de exportaciones atrás)")
    ws.cell(row=2, column=c0 + 3, value=1).fill = AMARILLO
    rez = f"${L(c0 + 3)}$2"
    h0 = c0 + 7  # AB: columnas auxiliares
    aux = ["Exportación", "Fecha (As of)", "Mes filtro", "Fila 'As of'", "Fila fin", "Fila 'Firm'", "Fila 'Forward'",
           "Col. 1", "Col. 2", "Col. 3", "Col. 4", "1a col.", "Horiz. 1", "Horiz. 2", "Horiz. 3", "Horiz. 4"]
    graficos = []
    for k, par in enumerate(pares):
        s = f"'FX {par}'"
        A, Bc, Cc, DQ = (f"{s}!$A$1:$A$3000", f"{s}!$B$1:$B$3000", f"{s}!$C$1:$C$3000", f"{s}!$D$1:$Q$3000")
        b = 4 + 7 * k
        titulo = f"{nombres[par]} ({par}){'*' if par in aprecia else ''}"
        _cab(ws, b, c0, [titulo])
        ws.cell(row=b, column=c0 + 1, value="spot")
        _cab(ws, b, h0, aux)
        cel = lambda c, r: f"${L(c)}${r}"  # noqa: E731
        for x, etiqueta in ((b + 1, "1 mes"), (b + 2, "Actual")):
            ws.cell(row=x, column=h0, value=etiqueta)
            fy, ff, fw, fz = cel(h0 + 3, x), cel(h0 + 4, x), cel(h0 + 5, x), cel(h0 + 6, x)
            if etiqueta == "Actual":
                yf = f'=IFERROR(1/(1/MAX(IF({A}="As of",ROW({A})))),"")'
            else:
                yf = f'=IFERROR(LARGE(IF({A}="As of",ROW({A})),1+{rez}),"")'
            ws.cell(row=x, column=h0 + 3).value = ArrayFormula(f"{L(h0 + 3)}{x}", yf)
            ws.cell(row=x, column=h0 + 4).value = ArrayFormula(
                f"{L(h0 + 4)}{x}",
                f'=IFERROR(IFERROR(MATCH("As of",INDEX({A},{fy}+1):{s}!$A$3000,0)+{fy}-1,'
                f'MAX(IF({A}<>"",ROW({A})))),"")')
            ws.cell(row=x, column=h0 + 5, value=f'=IFERROR(MATCH("Firm",INDEX({A},{fy}):INDEX({A},{ff}),0)+{fy}-1,"")')
            ws.cell(row=x, column=h0 + 6, value=f'=IFERROR(MATCH("Forward",INDEX({A},{fy}):INDEX({A},{ff}),0)+{fy}-1,"")')
            ws.cell(row=x, column=h0 + 1, value=f'=IFERROR(INDEX({Bc},{fy}),"")')
            fv = cel(h0 + 1, x)
            ws.cell(row=x, column=h0 + 2,
                    value=f'=IF({fv}="","",IF(ISNUMBER({fv}),CHOOSE(MONTH({fv}),{MESES_EN})&YEAR({fv}),'
                          f'UPPER(MID({fv},5,3))&RIGHT({fv},4)))')
        xa, xp = b + 2, b + 1
        primera = cel(h0 + 11, xa)
        ws.cell(row=xa, column=h0 + 11).value = ArrayFormula(
            f"{L(h0 + 11)}{xa}", f'=IFERROR(MATCH(TRUE,LEN(INDEX({DQ},{cel(h0 + 5, xa)},0))>0,0),"")')
        for j in range(4):
            hz = cel(h0 + 12 + j, xa)
            ws.cell(row=xa, column=h0 + 12 + j,
                    value=f'=IFERROR(INDEX({DQ},{cel(h0 + 5, xa)},{primera}+{j})&"","")')
            ws.cell(row=xa, column=h0 + 7 + j, value=f'=IF({hz}="","",{primera}+{j})')
            ws.cell(row=xp, column=h0 + 7 + j,
                    value=f'=IFERROR(MATCH({hz},INDEX({DQ},{cel(h0 + 5, xp)},0),0),'
                          f'IFERROR(MATCH(--{hz},INDEX({DQ},{cel(h0 + 5, xp)},0),0),""))')
            ws.cell(row=b, column=c0 + 2 + j,
                    value=f'=IF({hz}="","",IF(LEFT({hz},1)="Q",CHOOSE(3*MID({hz},2,1),{MESES3})&"-"&RIGHT({hz},2),{hz}))')
        filas = [("Forward 1 mes", xp, "fwd"), ("Forward actual", xa, "fwd"),
                 ("Bloomberg 1 mes", xp, "med"), ("Bloomberg actual", xa, "med")]
        fmt = "#,##0" if par in ("USDCLP", "USDCOP", "USDARS", "USDKRW", "USDJPY") else "#,##0.00"
        for i, (nom, x, tipo) in enumerate(filas, 1):
            r = b + i
            ws.cell(row=r, column=c0, value=nom)
            fz, fw, ff, mesf = cel(h0 + 6, x), cel(h0 + 5, x), cel(h0 + 4, x), cel(h0 + 2, x)
            ws.cell(row=r, column=c0 + 1, value=f"=IFERROR(1/(1/INDEX({Bc},{fz})),NA())").number_format = fmt
            for j in range(4):
                cc = cel(h0 + 7 + j, x)
                if tipo == "fwd":
                    ws.cell(row=r, column=c0 + 2 + j, value=f"=IFERROR(1/(1/INDEX({DQ},{fz},{cc})),NA())")
                else:
                    rng = f"INDEX({DQ},{fw}+1,{cc}):INDEX({DQ},{ff},{cc})"
                    fechas = f"INDEX({Cc},{fw}+1):INDEX({Cc},{ff})"
                    ws.cell(row=r, column=c0 + 2 + j).value = ArrayFormula(
                        f"{L(c0 + 2 + j)}{r}",
                        f"=IFERROR(MEDIAN(IF(ISNUMBER({rng})*ISNUMBER(SEARCH({mesf},{fechas})),{rng})),NA())")
                ws.cell(row=r, column=c0 + 2 + j).number_format = fmt
        x, y = (k % 3) * 6, 3 + (k // 3) * 14
        graficos.append(Grafico(
            ws, "fx_proyeccion", x, y, 6 * EMU_COL - 50000, 13.5 * EMU_FILA,
            [(_ref(ws, c0, b + i), _ref(ws, c0 + 1, b, c0 + 5, b), _ref(ws, c0 + 1, b + i, c0 + 5, b + i))
             for i in range(1, 5)],
            titulo=titulo, formato=fmt, leyenda=True, nombre=titulo, cat_texto=True, unir=True))
    ws.column_dimensions[L(c0)].width = 26
    for k in range(c0 + 1, c0 + 6):
        ws.column_dimensions[L(k)].width = 10
    for k in range(h0, h0 + len(aux)):
        ws.column_dimensions[L(k)].width = 11
    return graficos


# ------------------------------------------------------------------ petróleo
def _bloque_petroleo(ws, c0, nombre, hist, curva_a, curva_v, wti):
    """Histórico mensual y 3 curvas de futuros (hoy, hace 1 mes, referencia) desde la columna c0."""
    H_A, H_B = f"{hist}!$A$7:$A$206", f"{hist}!$B$7:$B$206"
    C = lambda c, r: f"${L(c)}${r}"  # noqa: E731
    _cab(ws, 2, c0, [nombre])
    ws.cell(row=3, column=c0, value="Inicio")
    ws.cell(row=3, column=c0 + 1, value=datetime.date(2018, 1, 1)).number_format = FECHA
    ws.cell(row=3, column=c0 + 1).fill = AMARILLO
    _cab(ws, 4, c0, ["Curva", "Fecha pedida", "Fila", "Fecha", "1er contrato", "Mes enlace", "Cierre enlace", "Etiqueta"])
    pedidas = [f"=MAX({curva_a})", f"=EDATE({C(c0 + 1, 5)},-1)", datetime.date(2026, 2, 27)]
    for j, (rot, ped) in enumerate(zip(["Hoy", "Hace 1 mes", "Referencia"], pedidas)):
        r = 5 + j
        ws.cell(row=r, column=c0, value=rot)
        c = ws.cell(row=r, column=c0 + 1, value=ped)
        c.number_format = FECHA
        if j == 2:
            c.fill = AMARILLO
        ws.cell(row=r, column=c0 + 2, value=f"=MATCH({C(c0 + 1, r)},{curva_a},1)")
        ws.cell(row=r, column=c0 + 3, value=f"=INDEX({curva_a},{C(c0 + 2, r)})").number_format = FECHA
        f = C(c0 + 3, r)
        mf = f"DATE(YEAR({f}),MONTH({f}),1)"
        if wti:  # CL1 entrega el mes siguiente hasta su vencimiento (3 hábiles antes del 25); después, el subsiguiente
            d25 = f"DATE(YEAR({f}),MONTH({f}),25)"
            venc = f"WORKDAY(IF(WEEKDAY({d25},2)>5,WORKDAY({d25},-1),{d25}),-3)"
            m1 = f"=EDATE({mf},IF({f}<={venc},1,2))"
        else:  # CO1 entrega dos meses después del mes en curso
            m1 = f"=EDATE({mf},2)"
        ws.cell(row=r, column=c0 + 4, value=m1).number_format = MES
        ws.cell(row=r, column=c0 + 5, value=f"=EDATE({mf},-1)").number_format = MES
        ml = C(c0 + 5, r)
        ws.cell(row=r, column=c0 + 6,
                value=f"=IFERROR(IF(INDEX({H_A},MATCH(EOMONTH({ml},0),{H_A},1))>={ml},"
                      f"INDEX({H_B},MATCH(EOMONTH({ml},0),{H_A},1)),NA()),NA())").number_format = "0.00"
        ws.cell(row=r, column=c0 + 7, value=_etiqueta(f, C(c0 + 3, 5)))
    ws.cell(row=8, column=c0, value="Último mes")
    ws.cell(row=8, column=c0 + 1, value=f"=EDATE({C(c0 + 4, 5)},35)").number_format = MES
    ws.cell(row=8, column=c0 + 2, value="Mes en curso")
    ws.cell(row=8, column=c0 + 3, value="=DATE(YEAR(TODAY()),MONTH(TODAY()),1)").number_format = MES
    _cab(ws, 10, c0, ["Mes", "Fecha", nombre])
    for j in range(3):
        ws.cell(row=10, column=c0 + 3 + j, value=f"={C(c0 + 7, 5 + j)}").font = BLANCO_B
        ws.cell(row=10, column=c0 + 3 + j).fill = AZUL
    r0, n = 11, 180
    fin, curso = C(c0 + 1, 8), C(c0 + 3, 8)
    for i in range(n):
        r = r0 + i
        m = f"${L(c0)}{r}"
        ws.cell(row=r, column=c0, value=f"=EDATE({C(c0 + 1, 3)},{i})").number_format = MES
        ws.cell(row=r, column=c0 + 1, value=f"=MIN({m},{fin})").number_format = MES
        ws.cell(row=r, column=c0 + 2,
                value=f"=IF(OR({m}>{fin},{m}>={curso}),NA(),IFERROR(IF(INDEX({H_A},MATCH(EOMONTH({m},0),{H_A},1))>={m},"
                      f"INDEX({H_B},MATCH(EOMONTH({m},0),{H_A},1)),NA()),NA()))").number_format = "0.00"
        for j in range(3):
            rr = 5 + j
            m1, ml, lv, fila = C(c0 + 4, rr), C(c0 + 5, rr), C(c0 + 6, rr), C(c0 + 2, rr)
            k = f"((YEAR({m})-YEAR({m1}))*12+MONTH({m})-MONTH({m1})+1)"
            ws.cell(row=r, column=c0 + 3 + j,
                    value=f"=IF({m}>{fin},NA(),IF({m}={ml},{lv},IF(AND({m}>={m1},{k}<=36),"
                          f"IFERROR(1/(1/INDEX({curva_v},{fila},{k})),NA()),NA())))").number_format = "0.00"
    for k in range(c0, c0 + 8):
        ws.column_dimensions[L(k)].width = 11
    cats = _ref(ws, c0 + 1, r0, c0 + 1, r0 + n - 1)
    return [(_ref(ws, c0 + 2 + j, 10), cats, _ref(ws, c0 + 2 + j, r0, c0 + 2 + j, r0 + n - 1)) for j in range(4)]


def hoja_petroleo(wb, pos):
    ws = wb.create_sheet("G. Petróleo", pos)
    ws.sheet_properties.tabColor = "00B050"
    ws["A1"] = "Futuros del petróleo: Brent y WTI (US$/bbl)"
    ws["A1"].font = Font(name="Arial", bold=True, size=12)
    _nota(ws, "A2", "Se actualiza sola con las pestañas Brent, CO, WTI y CL. Curvas: hoy, hace 1 mes y la de "
                    "referencia (celda amarilla). Fuente: Bloomberg.")
    sb = _bloque_petroleo(ws, 22, "Brent", "Brent", CO_A, CO_V, wti=False)
    sw = _bloque_petroleo(ws, 32, "WTI", "WTI", CL_A, CL_V, wti=True)
    an, al = 10 * EMU_COL, 18 * EMU_FILA
    return [Grafico(ws, "brent_futuros", 0, 3, an, al, sb, titulo="Precio petróleo Brent y futuros ",
                    subtitulo="(US$/bbl)", unir=True, nombre="Brent y futuros"),
            Grafico(ws, "brent_futuros", 10, 3, an, al, sw, titulo="Precio petróleo WTI y futuros ",
                    subtitulo="(US$/bbl)", unir=True, nombre="WTI y futuros")]


# ------------------------------------------------------------------ Ormuz
def hoja_ormuz(wb, pos):
    ws = wb.create_sheet("G. Ormuz", pos)
    ws.sheet_properties.tabColor = "00B050"
    ws["A1"] = "Estrecho de Ormuz"
    ws["A1"].font = Font(name="Arial", bold=True, size=12)
    _nota(ws, "A2", "Se actualiza sola con la pestaña Ormuz: días con dato de los últimos 180. Fuente: Bloomberg.")
    c0 = 15  # O
    C = lambda c, r: f"${L(c)}${r}"  # noqa: E731
    for r, (rot, f) in enumerate([("Último dato", f"=MAX({ORM_A})"), ("N° de fechas", f"=COUNT({ORM_A})")], 2):
        ws.cell(row=r, column=c0, value=rot)
        ws.cell(row=r, column=c0 + 1, value=f).number_format = FECHA if r == 2 else "0"
    _cab(ws, 4, c0, ["Fecha", "Este a Oeste", "Oeste a Este", "Total", "Fila"])
    # los últimos 180 días: Bloomberg trae días hábiles (128 a 130 en 180 días); las filas
    # de más al comienzo quedan sin fecha ni dato
    r0, n = 5, 130
    for i in range(n):
        r = r0 + i
        k = f"${L(c0 + 4)}{r}"
        ws.cell(row=r, column=c0 + 4, value=f"={C(c0 + 1, 3)}-{n - 1 - i}")
        fecha = f"INDEX({ORM_A},{k})"
        ws.cell(row=r, column=c0, value=f'=IFERROR(IF({fecha}>{C(c0 + 1, 2)}-180,{fecha},""),"")').number_format = "d-mmm-yy"
        f = f"${L(c0)}{r}"
        for j, cl in enumerate("BC"):
            v = f"INDEX(Ormuz!${cl}$7:${cl}$766,{k})"
            ws.cell(row=r, column=c0 + 1 + j, value=f'=IF({f}="",NA(),IFERROR(IF(ISNUMBER({v}),{v},NA()),NA()))')
        a, b = f"{L(c0 + 1)}{r}", f"{L(c0 + 2)}{r}"
        ws.cell(row=r, column=c0 + 3, value=f"=IF(AND(ISNUMBER({a}),ISNUMBER({b})),{a}+{b},NA())")
    for k in range(c0, c0 + 5):
        ws.column_dimensions[L(k)].width = 12
    cats = _ref(ws, c0, r0, c0, r0 + n - 1)
    ser = [(_ref(ws, c0 + 1 + j, 4), cats, _ref(ws, c0 + 1 + j, r0, c0 + 1 + j, r0 + n - 1)) for j in range(3)]
    return [Grafico(ws, "ormuz", 0, 3, 13 * EMU_COL, 20 * EMU_FILA, ser,
                    titulo="Número de buques comerciales que atraviesan el Estrecho de Ormuz ",
                    subtitulo="(número diario)", nombre="Ormuz")]


# ------------------------------------------------------------------ IPC
def hoja_ipc(wb, pos, ipc_ine):
    """ipc_ine: {date(primero de mes): índice} del INE (para la var. a/a efectiva)."""
    ws = wb.create_sheet("G. IPC forwards", pos)
    ws.sheet_properties.tabColor = "00B050"
    ws["A1"] = "IPC efectivo y futuros (var. %, a/a) y forwards de inflación"
    ws["A1"].font = Font(name="Arial", bold=True, size=12)
    _nota(ws, "A2", "Se actualiza sola con la pestaña MINF. El índice del INE (columna amarilla) se completa con "
                    "CNPINSMO hasta que se escriba el oficial. Fuente: Bloomberg e INE.")
    c0 = 16  # P
    C = lambda c, r: f"${L(c)}${r}"  # noqa: E731
    ws.cell(row=2, column=c0, value="Inicio")
    ws.cell(row=2, column=c0 + 1, value=datetime.date(2023, 1, 1)).number_format = MES
    _cab(ws, 3, c0, ["Curva", "Fecha pedida", "Fila", "Fila (sin día de IPC)", "Fecha", "Publicación IPC",
                     "1er mes", "Ancla (último IPC)", "Etiqueta"])
    pedidas = [f"=MAX({MINF_A})", f"=EDATE({C(c0 + 1, 4)},-1)", datetime.date(2026, 2, 27)]
    for j, (rot, ped) in enumerate(zip(["Hoy", "Hace 1 mes", "Referencia"], pedidas)):
        r = 4 + j
        ws.cell(row=r, column=c0, value=rot)
        c = ws.cell(row=r, column=c0 + 1, value=ped)
        c.number_format = FECHA
        if j == 2:
            c.fill = AMARILLO
        ws.cell(row=r, column=c0 + 2, value=f"=MATCH({C(c0 + 1, r)},{MINF_A},1)")
        d0 = f"INDEX({MINF_A},{C(c0 + 2, r)})"
        # el día en que se publica el IPC la serie cambia de mes: se usa el día anterior
        ws.cell(row=r, column=c0 + 3, value=f"=IF({d0}={_pub(d0)},{C(c0 + 2, r)}-1,{C(c0 + 2, r)})")
        ws.cell(row=r, column=c0 + 4, value=f"=INDEX({MINF_A},{C(c0 + 3, r)})").number_format = FECHA
        f = C(c0 + 4, r)
        ws.cell(row=r, column=c0 + 5, value=f"={_pub(f)}").number_format = FECHA
        ws.cell(row=r, column=c0 + 6, value=f"=EDATE(DATE(YEAR({f}),MONTH({f}),1),IF({f}>{C(c0 + 5, r)},0,-1))"
                ).number_format = MES
        ws.cell(row=r, column=c0 + 7, value=f"=EDATE({C(c0 + 6, r)},-1)").number_format = MES
        ws.cell(row=r, column=c0 + 8, value=_etiqueta(f, C(c0 + 4, 4)))
    ws.cell(row=7, column=c0, value="Último mes")
    ws.cell(row=7, column=c0 + 1, value=f"=EDATE({C(c0 + 6, 4)},17)").number_format = MES
    cab = ["Mes", "Fecha", "IPC INE (índice)", "Var. m/m (CNPINSMO)", "IPC usado", "Efectivo"]
    for j in range(3):
        cab += [f"Índice curva {j + 1}", ""]
    _cab(ws, 9, c0, cab)
    for j in range(3):
        ws.cell(row=9, column=c0 + 7 + 2 * j, value=f"={C(c0 + 8, 4 + j)}").font = BLANCO_B
    r0, n = 10, 96
    fin = C(c0 + 1, 7)
    for i in range(n):
        r = r0 + i
        m = f"${L(c0)}{r}"
        mes = datetime.date(2023 + i // 12, i % 12 + 1, 1)
        ws.cell(row=r, column=c0, value=f"=EDATE({C(c0 + 1, 2)},{i})").number_format = MES
        ws.cell(row=r, column=c0 + 1, value=f"=MIN({m},{fin})").number_format = MES
        c = ws.cell(row=r, column=c0 + 2, value=ipc_ine.get(mes))
        c.fill, c.number_format = AMARILLO, "0.0000"
        sig = f"EDATE({m},1)"
        pub = _pub(sig)
        ws.cell(row=r, column=c0 + 3,
                value=f'=IFERROR(IF(INDEX({MINF_A},MATCH({pub},{MINF_A},1)+1)>{pub},'
                      f'INDEX({MINF_B},MATCH({pub},{MINF_A},1)+1),""),"")').number_format = "0.0"
        ine, mm, usado = f"{L(c0 + 2)}{r}", f"{L(c0 + 3)}{r}", f"{L(c0 + 4)}{r}"
        prev = f"{L(c0 + 4)}{r - 1}"
        ws.cell(row=r, column=c0 + 4,
                value=(f"=IF(ISNUMBER({ine}),{ine},IF(AND(ISNUMBER({mm}),ISNUMBER({prev})),{prev}*(1+{mm}/100),NA()))"
                       if i else f"=IF(ISNUMBER({ine}),{ine},NA())")).number_format = "0.0000"
        if i >= 12:
            ws.cell(row=r, column=c0 + 5,
                    value=f"=IF({m}>{fin},NA(),IFERROR(100*({usado}/{L(c0 + 4)}{r - 12}-1),NA()))").number_format = "0.0"
        else:
            ws.cell(row=r, column=c0 + 5, value="=NA()")
        for j in range(3):
            rr = 4 + j
            ci, ca = c0 + 6 + 2 * j, c0 + 7 + 2 * j
            m1, anc, fila = C(c0 + 6, rr), C(c0 + 7, rr), C(c0 + 3, rr)
            k = f"((YEAR({m})-YEAR({m1}))*12+MONTH({m})-MONTH({m1})+1)"
            v = f"INDEX({MINF_V},{fila},{k})"
            pi = f"{L(ci)}{r - 1}"
            ws.cell(row=r, column=ci,
                    value=f"=IF(OR({m}<{anc},{m}>{fin}),NA(),IF({m}={anc},{usado},IFERROR(IF(AND({k}<=18,ISNUMBER({v})),"
                          f"{pi}*(1+{v}/100),NA()),NA())))").number_format = "0.0000"
            if i >= 12:
                idx, base = f"{L(ci)}{r}", f"IF({L(c0)}{r - 12}<={anc},{L(c0 + 4)}{r - 12},{L(ci)}{r - 12})"
                ws.cell(row=r, column=ca, value=f"=IFERROR(100*({idx}/{base}-1),NA())").number_format = "0.0"
            else:
                ws.cell(row=r, column=ca, value="=NA()")
    for k in range(c0, c0 + 12):
        ws.column_dimensions[L(k)].width = 11
    # tabla de forwards: los 18 meses de la curva de hoy
    t0 = 10  # J
    ws.cell(row=3, column=t0, value="Forwards de inflación").font = B
    _cab(ws, 4, t0, ["", "Var. %, m/m", "Var. %, a/a"])
    for k in range(18):
        r = 5 + k
        mesc = f"${L(t0)}{r}"
        ws.cell(row=r, column=t0, value=f"=EDATE({C(c0 + 6, 4)},{k})").number_format = MES
        v = f"INDEX({MINF_V},{C(c0 + 3, 4)},{k + 1})"
        ws.cell(row=r, column=t0 + 1, value=f'=IFERROR(IF(ISNUMBER({v}),{v},""),"")').number_format = "0.00"
        ws.cell(row=r, column=t0 + 2,
                value=f'=IFERROR(INDEX(${L(c0 + 7)}${r0}:${L(c0 + 7)}${r0 + n - 1},'
                      f'MATCH({mesc},${L(c0)}${r0}:${L(c0)}${r0 + n - 1},0)),"")').number_format = "0.0"
        for c in range(t0, t0 + 3):
            ws.cell(row=r, column=c).alignment = Alignment(horizontal="center")
    ws.conditional_formatting.add(f"{L(t0)}5:{L(t0 + 2)}22",
                                  FormulaRule(formula=[f"MONTH(${L(t0)}5)=12"], font=Font(name="Arial", bold=True)))
    _nota(ws, f"{L(t0)}24", "Fuente: Bloomberg e INE.")
    ws.column_dimensions[L(t0)].width = 9
    ws.column_dimensions[L(t0 + 1)].width = 11
    ws.column_dimensions[L(t0 + 2)].width = 11
    a, b = r0 + 12, r0 + n - 1  # el gráfico parte en ene-24
    cats = _ref(ws, c0 + 1, a, c0 + 1, b)
    ser = [(_ref(ws, c0 + 7 + 2 * j, 9), cats, _ref(ws, c0 + 7 + 2 * j, a, c0 + 7 + 2 * j, b)) for j in range(3)]
    ser.append((_ref(ws, c0 + 5, 9), cats, _ref(ws, c0 + 5, a, c0 + 5, b)))
    return [Grafico(ws, "ipc_forwards", 0, 3, 9 * EMU_COL, 18 * EMU_FILA, ser,
                    titulo="IPC efectivo y futuros (var. %, a/a)", nombre="IPC efectivo y futuros", unir=True)]


# ------------------------------------------------------------------ PIB
def hoja_pib(wb, pos, spec):
    """spec: salida de charts.actividad.proyecciones() (trimestres y valores de hoy)."""
    ws = wb.create_sheet("G. PIB", pos)
    ws.sheet_properties.tabColor = "00B050"
    ano = spec["params"]["ano"]
    ws["A1"] = f"Proyecciones de crecimiento del PIB {ano}"
    ws["A1"].font = Font(name="Arial", bold=True, size=12)
    _nota(ws, "A2", "Bloomberg: se actualiza sola con la pestaña PIB consenso (ticker ECFC). EEE, FMI y BCCh "
                    "(celdas amarillas): a mano cuando publican. Fuente: FMI, BCCh (IPoM y EEE), Bloomberg.")
    c0 = 12  # L
    _cab(ws, 3, c0, ["Trimestre", "Mes"] + spec["categories"])
    datos = [(s["name"], s["values"]) for s in spec["series"]]
    pc = "'PIB consenso'"
    F, G = f"{pc}!$F$4:$F$43", f"{pc}!$G$4:$G$43"
    for i, (nom, vals) in enumerate(datos):
        r = 4 + i
        mm = {"mar": 3, "jun": 6, "sep": 9, "dic": 12}[nom[:3]]
        ws.cell(row=r, column=c0, value=nom)
        ws.cell(row=r, column=c0 + 1, value=datetime.date(2000 + int(nom[-2:]), mm, 1)).number_format = MES
        m = f"${L(c0 + 1)}{r}"
        for j, inst in enumerate(spec["categories"]):
            v = vals[j]
            c = ws.cell(row=r, column=c0 + 2 + j)
            if inst == "Bloomberg":
                # último dato del ticker dentro del trimestre (el del mes de cierre, si ya está)
                manual_v = v if v is not None else '""'
                c.value = ArrayFormula(
                    f"{L(c0 + 2 + j)}{r}",
                    f"=IFERROR(LOOKUP(2,1/(({F}>=EDATE({m},-2))*({F}<=EOMONTH({m},0))*ISNUMBER({G})),{G}),{manual_v})")
            else:
                c.value = v
                c.fill = AMARILLO
            c.number_format = "0.0"
    for k in range(c0, c0 + 6):
        ws.column_dimensions[L(k)].width = 11
    n = len(datos)
    cats = _ref(ws, c0 + 2, 3, c0 + 5, 3)
    ser = [(_ref(ws, c0, 4 + i), cats, _ref(ws, c0 + 2, 4 + i, c0 + 5, 4 + i)) for i in range(n)]
    colores = [s.get("color") for s in spec["series"]]
    return [Grafico(ws, "pib_proyecciones", 0, 3, 10 * EMU_COL, 18 * EMU_FILA, ser,
                    titulo=spec["title"], subtitulo=spec.get("subtitle") or None, colores=colores,
                    nombre=spec["title"], cat_texto=True)]


# ------------------------------------------------------------------ XML de los gráficos
NS = {"c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
      "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
      "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}
CN = "{%s}" % NS["c"]
AN = "{%s}" % NS["a"]


def _q(el, path):
    r = el.find(path, NS)
    return r


def _sub(parent, tag, **attrs):
    ns, t = tag.split(":")
    e = etree.SubElement(parent, "{%s}%s" % (NS[ns], t))
    for k, v in attrs.items():
        e.set(k, str(v))
    return e


def _ref_el(tag, f):
    e = etree.Element(CN + tag)
    etree.SubElement(e, CN + "f").text = f
    return e


def _poner_titulo(cs, g):
    tit = _q(cs, "c:chart/c:title")
    if tit is None:
        return
    tx = _q(tit, "c:tx")
    rich = _q(tit, "c:tx/c:rich")
    if g.titulo_ref:
        # título enlazado a una celda (cambia con los datos): formato del primer párrafo
        rpr = rich.find(".//a:defRPr", NS) if rich is not None else None
        nuevo = etree.Element(CN + "tx")
        sr = etree.SubElement(nuevo, CN + "strRef")
        etree.SubElement(sr, CN + "f").text = g.titulo_ref
        if g.titulo:
            cache = etree.SubElement(sr, CN + "strCache")
            etree.SubElement(cache, CN + "ptCount", val="1")
            pt = etree.SubElement(cache, CN + "pt", idx="0")
            etree.SubElement(pt, CN + "v").text = g.titulo
        if tx is not None:
            tit.replace(tx, nuevo)
        else:
            tit.insert(0, nuevo)
        txpr = _q(tit, "c:txPr")
        if txpr is None:
            txpr = etree.Element(CN + "txPr")
            etree.SubElement(txpr, AN + "bodyPr")
            etree.SubElement(txpr, AN + "lstStyle")
            p = etree.SubElement(txpr, AN + "p")
            ppr = etree.SubElement(p, AN + "pPr")
            d = copy.deepcopy(rpr) if rpr is not None else etree.Element(AN + "defRPr", sz="1200", b="1")
            d.tag = AN + "defRPr"
            ppr.append(d)
            etree.SubElement(p, AN + "endParaRPr", lang="es-CL")
            pos = list(tit).index(_q(tit, "c:overlay")) + 1 if _q(tit, "c:overlay") is not None else len(tit)
            tit.insert(pos, txpr)
        return
    if rich is None:
        return
    paras = rich.findall("a:p", NS)

    def runs(p, textos):
        rs = p.findall("a:r", NS)
        proto = copy.deepcopy(rs[0]) if rs else None
        for r in rs:
            p.remove(r)
        for br in p.findall("a:br", NS):
            p.remove(br)
        end = p.find("a:endParaRPr", NS)
        for t in textos:
            r = copy.deepcopy(proto) if proto is not None else etree.Element(AN + "r")
            te = r.find("a:t", NS)
            if te is None:
                te = etree.SubElement(r, AN + "t")
            te.text = t
            if end is not None:
                end.addprevious(r)
            else:
                p.append(r)
    if len(paras) >= 2:
        runs(paras[0], [g.titulo])
        if g.subtitulo:
            runs(paras[-1], [g.subtitulo])
        else:
            rich.remove(paras[-1])
        for p in paras[1:-1]:
            rich.remove(p)
    else:
        # un párrafo con dos tramos (título en negrita y subtítulo): se conserva el formato de cada uno
        rs = paras[0].findall("a:r", NS)
        if len(rs) >= 2:
            rs[0].find("a:t", NS).text = g.titulo
            rs[-1].find("a:t", NS).text = g.subtitulo or ""
            for r in rs[1:-1]:
                paras[0].remove(r)
            if not g.subtitulo:
                paras[0].remove(rs[-1])
        else:
            runs(paras[0], [g.titulo + (g.subtitulo or "")])


def chart_xml(g):
    xml = (TPL / f"{g.plantilla}.xml").read_bytes()
    cs = etree.fromstring(xml)
    for tag in ("c:externalData", "c:userShapes"):
        for e in cs.findall(tag, NS):
            cs.remove(e)
    sers = cs.findall(".//c:ser", NS)
    n = len(g.series)
    while len(sers) > n:
        s = sers.pop()
        s.getparent().remove(s)
    while len(sers) < n:
        nuevo = copy.deepcopy(sers[-1])
        sers[-1].addnext(nuevo)
        sers.append(nuevo)
    for i, (s, (tx, cat, val)) in enumerate(zip(sers, g.series)):
        _q(s, "c:idx").set("val", str(i))
        _q(s, "c:order").set("val", str(i))
        t = _q(s, "c:tx")
        nuevo = etree.Element(CN + "tx")
        nuevo.append(_ref_el("strRef", tx))
        if t is not None:
            s.replace(t, nuevo)
        else:
            _q(s, "c:order").addnext(nuevo)
        c = _q(s, "c:cat")
        if c is not None:
            for ch in list(c):
                c.remove(ch)
            c.append(_ref_el("strRef" if g.cat_texto else "numRef", cat))
        v = _q(s, "c:val")
        for ch in list(v):
            v.remove(ch)
        v.append(_ref_el("numRef", val))
        if g.colores and i < len(g.colores) and g.colores[i]:
            for d in s.findall("c:dPt", NS):
                s.remove(d)
            sp = _q(s, "c:spPr")
            sf = _q(sp, "a:solidFill") if sp is not None else None
            if sf is not None:
                for ch in list(sf):
                    sf.remove(ch)
                _sub(sf, "a:srgbClr", val=g.colores[i])
    _poner_titulo(cs, g)
    if g.formato:
        for ax in cs.findall(".//c:valAx", NS):
            nf = _q(ax, "c:numFmt")
            if nf is not None:
                nf.set("formatCode", g.formato)
                nf.set("sourceLinked", "0")
    chart = _q(cs, "c:chart")
    if g.unir:
        dba = _q(chart, "c:dispBlanksAs")
        if dba is not None:
            dba.set("val", "span")
    if g.leyenda and _q(chart, "c:legend") is None:
        ley = etree.fromstring(
            f'<c:legend xmlns:c="{NS["c"]}" xmlns:a="{NS["a"]}"><c:legendPos val="b"/><c:overlay val="0"/>'
            '<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="700"><a:latin typeface="Arial"/>'
            '<a:cs typeface="Arial"/></a:defRPr></a:pPr><a:endParaRPr lang="es-CL"/></a:p></c:txPr></c:legend>')
        _q(chart, "c:plotArea").addnext(ley)
    # todo en Arial (la plantilla de Ormuz traía Scotia)
    for lat in cs.iter(AN + "latin"):
        if not lat.get("typeface", "").startswith("+"):
            lat.set("typeface", "Arial")
    return etree.tostring(cs, xml_declaration=True, encoding="UTF-8", standalone=True)


def _drawing_xml(graficos):
    partes = []
    for k, g in enumerate(graficos):
        partes.append(
            f'<xdr:oneCellAnchor><xdr:from><xdr:col>{g.col}</xdr:col><xdr:colOff>0</xdr:colOff>'
            f'<xdr:row>{g.fila}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="{g.cx}" cy="{g.cy}"/>'
            f'<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="{k + 2}" name="{_esc(g.nombre)[:60]}"/>'
            '<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>'
            '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">'
            f'<c:chart xmlns:c="{NS["c"]}" r:id="rId{k + 1}"/></a:graphicData></a:graphic></xdr:graphicFrame>'
            '<xdr:clientData/></xdr:oneCellAnchor>')
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
            f'xmlns:a="{NS["a"]}" xmlns:r="{NS["r"]}">' + "".join(partes) + "</xdr:wsDr>").encode()


def _esc(t):
    return str(t).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")


def _rels(rels):
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            + "".join(f'<Relationship Id="{i}" Type="{t}" Target="{tg}"/>' for i, t, tg in rels)
            + "</Relationships>").encode()


REL_DRAW = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing"
REL_CHART = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart"


def inyectar(path, graficos):
    """Agrega los dibujos y gráficos al .xlsx ya guardado por openpyxl."""
    path = Path(path)
    zin = zipfile.ZipFile(path)
    archivos = {n: zin.read(n) for n in zin.namelist()}
    zin.close()
    wbx = archivos["xl/workbook.xml"].decode()
    rels = archivos["xl/_rels/workbook.xml.rels"].decode()
    rid_target = dict(re.findall(r'<Relationship[^>]*Id="(rId\d+)"[^>]*Target="([^"]+)"', rels))
    rid_target.update({a: b for b, a in re.findall(r'<Relationship[^>]*Target="([^"]+)"[^>]*Id="(rId\d+)"', rels)})
    hojas = {}
    for m in re.finditer(r'<sheet [^>]*name="([^"]+)"[^>]*r:id="(rId\d+)"', wbx):
        nombre = m.group(1).replace("&amp;", "&").replace("&apos;", "'").replace("&quot;", '"')
        hojas[nombre] = "xl/" + rid_target[m.group(2)].lstrip("/").replace("xl/", "", 1)
    por_hoja = {}
    for g in graficos:
        por_hoja.setdefault(g.ws.title, []).append(g)
    ct = archivos["[Content_Types].xml"].decode()
    over = []
    n_chart = n_draw = 0
    for nombre, gs in por_hoja.items():
        hoja = hojas[nombre]
        n_draw += 1
        rels_dibujo = []
        for k, g in enumerate(gs):
            n_chart += 1
            archivos[f"xl/charts/chart{n_chart}.xml"] = chart_xml(g)
            over.append((f"/xl/charts/chart{n_chart}.xml", "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"))
            rels_dibujo.append((f"rId{k + 1}", REL_CHART, f"../charts/chart{n_chart}.xml"))
        archivos[f"xl/drawings/drawing{n_draw}.xml"] = _drawing_xml(gs)
        archivos[f"xl/drawings/_rels/drawing{n_draw}.xml.rels"] = _rels(rels_dibujo)
        over.append((f"/xl/drawings/drawing{n_draw}.xml", "application/vnd.openxmlformats-officedocument.drawing+xml"))
        base = hoja.rsplit("/", 1)
        rels_hoja = f"{base[0]}/_rels/{base[1]}.rels"
        rid = "rIdGraf1"
        if rels_hoja in archivos:
            txt = archivos[rels_hoja].decode()
            txt = txt.replace("</Relationships>",
                              f'<Relationship Id="{rid}" Type="{REL_DRAW}" Target="../drawings/drawing{n_draw}.xml"/></Relationships>')
            archivos[rels_hoja] = txt.encode()
        else:
            archivos[rels_hoja] = _rels([(rid, REL_DRAW, f"../drawings/drawing{n_draw}.xml")])
        sx = archivos[hoja].decode()
        if "xmlns:r=" not in sx[:600]:
            sx = sx.replace("<worksheet ", f'<worksheet xmlns:r="{NS["r"]}" ', 1)
        tag = f'<drawing r:id="{rid}"/>'
        m = re.search(r"<(legacyDrawing|legacyDrawingHF|picture|oleObjects|controls|webPublishItems|tableParts|extLst)\b", sx)
        sx = sx[:m.start()] + tag + sx[m.start():] if m else sx.replace("</worksheet>", tag + "</worksheet>")
        archivos[hoja] = sx.encode()
    ct = ct.replace("</Types>", "".join(f'<Override PartName="{p}" ContentType="{t}"/>' for p, t in over) + "</Types>")
    archivos["[Content_Types].xml"] = ct.encode()
    tmp = path.with_suffix(".tmp")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for n, data in archivos.items():
            z.writestr(n, data)
    tmp.replace(path)
    return n_chart
