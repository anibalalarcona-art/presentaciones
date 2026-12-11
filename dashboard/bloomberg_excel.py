#!/usr/bin/env python3
"""
Genera la planilla única con TODO lo que el dashboard toma de Bloomberg:
    dashboard/bloomberg/Datos Bloomberg - Dashboard Valtin.xlsx

Una pestaña por gráfico. Donde los Excel de trabajo tenían fórmulas de
Bloomberg se usan las mismas (tickers y opciones de BDH); donde pegaban
valores desde una pantalla de Bloomberg, la pestaña trae el último dato como
ejemplo y el lugar exacto donde pegar. Se refresca en un PC con Bloomberg
(Bloomberg > Refresh Workbook), se guarda y se carga con:
    python3 dashboard/update.py --excel "Datos Bloomberg - Dashboard Valtin.xlsx"

Uso:
    python3 dashboard/bloomberg_excel.py
"""
import datetime
import sys
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))
import manual  # noqa: E402
from charts.cambiario import NOMBRES_FX, ORDEN_FX  # noqa: E402
from charts.informe_ipc import DIVISIONES  # noqa: E402

OUT = ROOT / "bloomberg" / "Datos Bloomberg - Dashboard Valtin.xlsx"
REF_FX = ROOT / "referencias" / "Graficos 13112026.xlsx"

AZUL = PatternFill("solid", fgColor="0334CE")
CELESTE = PatternFill("solid", fgColor="EDEFFE")
AMARILLO = PatternFill("solid", fgColor="FFF2CC")
BLANCO_B = Font(bold=True, color="FFFFFF")
B = Font(bold=True)
GRIS = Font(italic=True, color="666666")
FECHA = "dd-mm-yyyy"


def titulo(ws, texto, nota):
    ws["A1"].value = None
    ws.sheet_properties.tabColor = "0334CE"
    return texto, nota


def cabecera(ws, fila, textos, col0=1):
    for i, t in enumerate(textos):
        c = ws.cell(row=fila, column=col0 + i, value=t)
        c.font, c.fill = BLANCO_B, AZUL


def anchos(ws, w):
    for i, x in enumerate(w, 1):
        ws.column_dimensions[get_column_letter(i)].width = x


# ------------------------------------------------------------------ pestañas
def hoja_instrucciones(wb):
    ws = wb.active
    ws.title = "Instrucciones"
    ws["A1"] = "Datos de Bloomberg para el Dashboard Valtin"
    ws["A1"].font = Font(bold=True, size=14, color="0334CE")
    pasos = [
        "1. Abrir esta planilla en un PC con Bloomberg (complemento de Excel activo).",
        "2. Pestañas con fórmulas (Brent, WTI, Ormuz, MINF, CO, CL, FX diario): menú Bloomberg > Refresh Workbook (o Refresh Selected).",
        "3. Pestañas para pegar (celdas amarillas): reemplazar con el dato nuevo, como se indica en cada una.",
        "4. Guardar y enviar el archivo a Claude (o correr: python3 dashboard/update.py --excel \"<este archivo>\").",
        "Cada carga se SUMA al historial del dashboard: las fechas anteriores se conservan para comparar.",
    ]
    for i, t in enumerate(pasos, 3):
        ws.cell(row=i, column=1, value=t)
    fila = 10
    cabecera(ws, fila, ["Pestaña", "Gráfico del dashboard", "Contenido", "Cómo se actualiza", "Tickers / pantalla"])
    filas = [
        ("Brent", "Brent y curvas de futuros", "Histórico mensual (cierre) y curva de futuros",
         "Fórmulas: Refresh", "CO1 Comdty (BDH mensual); CO1..CO40 Comdty (BDP PX_LAST, FUT_MONTH_YR)"),
        ("WTI", "WTI y curvas de futuros", "Histórico mensual (cierre de mes, como el del Brent)",
         "Fórmulas: Refresh", "CL1 Comdty (BDH mensual)"),
        ("Ormuz", "Buques en el Estrecho de Ormuz", "Buques diarios este→oeste y oeste→este",
         "Fórmulas: Refresh", "TRHECCCD Index, TRHWCCCD Index (BDH diario)"),
        ("IPC forwards", "IPC efectivo y forwards; tabla de forwards", "Variación mensual del IPC implícita en los forwards",
         "Pegar la curva (meses y var. % m/m) en A4:B; C1 queda con la fecha de hoy", "Misma fuente que la hoja FRW / Gráfico fwr"),
        ("PIB consenso", "Proyecciones de crecimiento del PIB", "Consenso Bloomberg, FMI e IPoM por mes",
         "Agregar una fila por mes (Bloomberg; FMI e IPoM cuando publican)", "Consenso de economistas Bloomberg (ECFC)"),
    ] + [(f"FX {p}", "Proyección de tipo de cambio y forwards", f"{NOMBRES_FX[p]}: mediana de analistas y forward",
          "Exportar FXFC a Excel y pegar en A1 (reemplaza todo)", f"FXFC {p}") for p in ORDEN_FX] + [
        ("Proyección IPC", "Informe de Inflación: Tabla 1 (columna proyectada)",
         "Incidencias proyectadas del mes siguiente por división y total",
         "Escribir el mes en B1 y las 13 incidencias + el IPC estimado en B4:B17", "Proyección propia (no Bloomberg)"),
        ("Bienes sensibles", "Informe de Inflación: Fig. 2", "Var. % m/m de los bienes sensibles a descuentos masivos",
         "Agregar una fila por mes (A: mes, B: var. %)", "Cálculo propio sobre microdatos INE (no Bloomberg)"),
        ("MINF", "IPC efectivo y forwards: curvas de comparación (hace 1, 3, 6, 12 meses, inicio de año)",
         "Historia diaria de la var. m/m implícita (seguros de inflación), 18 meses", "Fórmulas: Refresh",
         "CNPINSMO Index; .1MINF … .18MINF Index (BDH diario)"),
        ("CO", "Brent y curvas de futuros: curvas de comparación", "Historia diaria de la curva de futuros del Brent",
         "Fórmulas: Refresh", "CO1 … CO36 Comdty (BDH diario)"),
        ("CL", "WTI y curvas de futuros", "Historia diaria de la curva de futuros del WTI",
         "Fórmulas: Refresh", "CL1 … CL36 Comdty (BDH diario)"),
        ("FX diario", "Paridades por región, tabla de tipos de cambio, TCR (meses estimados)",
         "Cierre diario de las 15 monedas y el DXY (como la hoja \"Gráficos\" de los Excel de trabajo)",
         "Fórmulas: Refresh", "CLP … NOK Curncy, DXY Curncy (BDH diario)"),
    ]
    for i, f in enumerate(filas, fila + 1):
        for j, v in enumerate(f, 1):
            ws.cell(row=i, column=j, value=v).alignment = Alignment(wrap_text=True, vertical="top")
    ws.cell(row=fila + len(filas) + 2, column=1,
            value="El TCR lo toma el dashboard del BIS. Sin la pestaña FX diario, las paridades salen del Banco Central.").font = GRIS
    anchos(ws, [16, 38, 44, 48, 52])


def hoja_wti(wb):
    """Histórico mensual del WTI con la misma fórmula que el del Brent (hoja "Oil")."""
    ws = wb.create_sheet("WTI")
    ws["A1"], ws["B1"] = "Start Date", datetime.date(2018, 1, 1)
    ws["A2"] = "End Date"
    ws["B3"], ws["B4"], ws["A6"], ws["B6"] = "WTI", "CL1 Comdty", "Dates", "PX_LAST"
    ws["B1"].number_format = FECHA
    ws["B5"] = '=_xll.BFieldInfo(B$6)'
    ws["A7"] = '=_xll.BDH(B$4,B$6,$B1,$B2,"Dir=V","Per=M","Quote=C","Dts=S","cols=2;rows=150")'
    for r in range(7, 160):
        ws.cell(row=r, column=1).number_format = FECHA
    anchos(ws, [12, 10])


def hoja_brent(wb):
    ws = wb.create_sheet("Brent")
    # histórico: misma fórmula que la hoja "Oil"
    ws["A1"], ws["B1"] = "Start Date", datetime.date(2018, 1, 1)
    ws["A2"] = "End Date"
    ws["B3"], ws["B4"], ws["A6"], ws["B6"] = "Brent", "CO1 Comdty", "Dates", "PX_LAST"
    ws["B1"].number_format = FECHA
    ws["B5"] = '=_xll.BFieldInfo(B$6)'
    ws["A7"] = '=_xll.BDH(B$4,B$6,$B1,$B2,"Dir=V","Per=M","Quote=C","Dts=S","cols=2;rows=120")'
    for r in range(7, 140):
        ws.cell(row=r, column=1).number_format = FECHA
    # curva de futuros: contratos genéricos
    ws["E3"] = "Curva de futuros del Brent (contratos genéricos)"
    ws["E3"].font = B
    ws["E4"], ws["F4"] = "Fecha del dato", "=TODAY()"
    ws["F4"].number_format = FECHA
    cabecera(ws, 6, ["n", "Ticker", "Contrato", "PX_LAST"], col0=5)
    for i in range(1, 41):
        r = 6 + i
        ws.cell(row=r, column=5, value=i)
        ws.cell(row=r, column=6, value=f'="CO"&E{r}&" Comdty"')
        ws.cell(row=r, column=7, value=f'=_xll.BDP(F{r},"FUT_MONTH_YR")')
        ws.cell(row=r, column=8, value=f'=_xll.BDP(F{r},"PX_LAST")')
    anchos(ws, [12, 10, 2, 2, 14, 14, 12, 10])


def hoja_historia(wb, nombre, titulo, plazos, ticker_t, ticker_n):
    """Historia diaria de una curva (como las hojas MINF / CO / CL del usuario): fecha
    de inicio en B1, campo en B2; columna A las fechas, B el plazo t y C.. los
    plazos 1..n, desde la fila 8. Los BDH de C.. ocultan sus fechas (Dts=h) y
    quedan alineados con las de la columna A."""
    ws = wb.create_sheet(nombre)
    ws["A1"], ws["B1"] = "Fecha inicio:", "=TODAY()-1000"
    ws["A2"], ws["B2"] = "Field:", "PX_LAST"
    ws["A4"], ws["B4"] = titulo, nombre
    ws["A4"].font = B
    ws["B1"].number_format = FECHA
    ws["A7"], ws["B7"] = "Fecha:", "t"
    opc = '"Dir=V","Sort=A","Quote=C","QtTyp=Y","Days=w","Per=cd","Fill=P","CDR=5D","DtFmt=D","UseDPDF=Y"'
    ws["A8"] = f'=_xll.BDH({ticker_t},$B$2,$B$1,"",{opc},"Dts=s","cols=2;rows=1000")'
    for k in range(1, plazos + 1):
        c = 2 + k
        ws.cell(row=7, column=c, value=f"t+{k}")
        ws.cell(row=8, column=c, value=f'=_xll.BDH({ticker_n(k)},$B$2,$B$1,"",{opc},"Dts=h","cols=1;rows=1000")')
    for r in range(8, 1010):
        ws.cell(row=r, column=1).number_format = FECHA
    anchos(ws, [12] + [8] * (plazos + 1))


FX_DIARIO = [("CLP", "Chile"), ("BRL", "Brasil"), ("COP", "Colombia"), ("MXN", "México"), ("ARS", "Argentina"),
             ("EUR", "Europa"), ("GBP", "Reino Unido"), ("CNY", "China"), ("JPY", "Japón"), ("KRW", "Corea"),
             ("CAD", "Canadá"), ("SEK", "Suecia"), ("DKK", "Dinamarca"), ("NOK", "Noruega"), ("DXY", "EE.UU.")]


def hoja_fx_diario(wb):
    """Cierre diario de las monedas (misma estructura que la hoja "Gráficos" de los
    Excel de trabajo): tickers en la fila 4, países en la 10, datos desde la 11."""
    ws = wb.create_sheet("FX diario")
    ws["A1"], ws["B1"] = "Fecha inicio:", "=TODAY()-3000"
    ws["A2"], ws["B2"] = "Field:", "PX_LAST"
    ws["B1"].number_format = FECHA
    ws["A4"], ws["A10"] = "Ticker:", "Nombre:"
    opc = '"Dir=V","Sort=A","Quote=C","QtTyp=Y","Days=w","Fill=P","CDR=5D","Per=cd","DtFmt=D","UseDPDF=Y"'
    for j, (mon, pais) in enumerate(FX_DIARIO, 2):
        col = openpyxl.utils.get_column_letter(j)
        ws.cell(row=4, column=j, value=f"{mon} Curncy")
        ws.cell(row=10, column=j, value=pais).font = B
        dts, cols = ('"Dts=s"', "cols=2") if j == 2 else ('"Dts=h"', "cols=1")
        ws.cell(row=11, column=1 if j == 2 else j,
                value=f'=_xll.BDH({col}$4,$B$2,$B$1,"",{opc},{dts},"{cols};rows=3000")')
    for r in range(11, 3020):
        ws.cell(row=r, column=1).number_format = FECHA
    anchos(ws, [12] + [10] * len(FX_DIARIO))


def hojas_historia(wb):
    hoja_historia(wb, "MINF", "Seguros inflación (MINF)", 18, '"CNPINSMO Index"', lambda k: f'".{k}MINF Index"')
    hoja_historia(wb, "CO", "Crudo Brent", 36, '"CO1 Comdty"', lambda k: f'"CO{k} Comdty"')
    hoja_historia(wb, "CL", "Crudo WTI", 36, '"CL1 Comdty"', lambda k: f'"CL{k} Comdty"')


def hoja_ormuz(wb):
    ws = wb.create_sheet("Ormuz")
    # misma estructura y fórmulas que la hoja "Hormuz"
    ws["A1"], ws["B1"] = "Start Date", "=TODAY()-760"
    ws["A2"] = "End Date"
    ws["B1"].number_format = FECHA
    ws["B3"], ws["C3"], ws["D3"] = "Este a Oeste", "Oeste a Este", "Total"
    ws["B4"], ws["C4"] = "TRHECCCD Index", "TRHWCCCD Index"
    ws["B5"], ws["C5"] = '=_xll.BFieldInfo(B$6)', '=_xll.BFieldInfo(C$6)'
    ws["A6"], ws["B6"], ws["C6"] = "Dates", "PX_LAST", "PX_LAST"
    ws["A7"] = '=_xll.BDH(B$4,B$6,$B1,$B2,"Dir=V","CDR=5D","Days=A","Dts=S","cols=2;rows=760")'
    ws["C7"] = '=_xll.BDH(C$4,C$6,$B1,$B2,"Dir=V","CDR=5D","Days=A","Dts=H","cols=1;rows=760")'
    for r in range(7, 800):
        ws.cell(row=r, column=1).number_format = FECHA
        ws.cell(row=r, column=4, value=f'=IF(B{r}="","",B{r}+C{r})')
    # descripción oficial de cada ticker (para confirmar si es conteo diario o media de 7 días);
    # el importador la guarda junto a los datos
    ws["F3"], ws["G3"], ws["H3"] = "Campo", "TRHECCCD Index", "TRHWCCCD Index"
    for i, campo in enumerate(("NAME", "LONG_COMP_NAME", "SECURITY_DES", "CIE_DES")):
        r = 4 + i
        ws.cell(row=r, column=6, value=campo)
        ws.cell(row=r, column=7, value=f'=_xll.BDP(G$3,"{campo}")')
        ws.cell(row=r, column=8, value=f'=_xll.BDP(H$3,"{campo}")')
    anchos(ws, [12, 16, 16, 10, 3, 16, 40, 40])


def hoja_ipc(wb):
    ws = wb.create_sheet("IPC forwards")
    ws["A1"], ws["C1"] = "Fecha del dato", "=TODAY()"
    ws["C1"].number_format = FECHA
    ws["A2"] = "Pegar en A4:B la curva de Bloomberg: mes y variación % mensual implícita (igual que en la hoja FRW)."
    ws["A2"].font = GRIS
    cabecera(ws, 3, ["Mes", "Var. %, m/m"])
    curvas = manual.load("ipc_forwards", {}) or {}
    if curvas:
        ult = curvas[max(curvas)]
        meses = sorted(k for k, v in ult.items() if v < 20)  # sin el ancla (nivel del índice)
        for i, m in enumerate(meses, 4):
            ws.cell(row=i, column=1, value=datetime.date.fromisoformat(m)).number_format = "mmm-yy"
            ws.cell(row=i, column=2, value=ult[m]).number_format = "0.000"
    for r in range(4, 40):
        for c in (1, 2):
            ws.cell(row=r, column=c).fill = AMARILLO
    anchos(ws, [14, 14, 12])


def hoja_pib(wb):
    ws = wb.create_sheet("PIB consenso")
    datos = manual.load("pib_proyecciones", {}) or {}
    ano = max(datos) if datos else str(datetime.date.today().year + 1)
    ws["A1"], ws["B1"] = "Año proyectado", int(ano)
    ws["A2"] = ("Una fila por mes. Bloomberg: consenso de economistas (ECFC). FMI: WEO (abr/oct) y Article IV (jul). "
                "BCCh: punto medio del rango del IPoM. La EEE la toma el dashboard del Banco Central.")
    ws["A2"].font = GRIS
    cabecera(ws, 3, ["Mes", "Bloomberg", "FMI", "BCCh (IPoM)"])
    for i, (m, v) in enumerate(sorted(datos.get(ano, {}).items()), 4):
        ws.cell(row=i, column=1, value=datetime.date.fromisoformat(m)).number_format = "mmm-yy"
        for j, k in enumerate(["Bloomberg", "FMI", "BCCh"], 2):
            if v.get(k) is not None:
                ws.cell(row=i, column=j, value=v[k])
    ult = 4 + len(datos.get(ano, {}))
    for r in range(ult, ult + 6):
        for c in range(1, 5):
            ws.cell(row=r, column=c).fill = AMARILLO
    anchos(ws, [12, 12, 10, 12])


def hoja_proyeccion_ipc(wb):
    ws = wb.create_sheet("Proyección IPC")
    ws.sheet_properties.tabColor = "70AD47"
    datos = manual.load("proyeccion_ipc", {}) or {}
    ult = datos[max(datos)] if datos else None
    ws["A1"], ws["B1"] = "Mes proyectado", datetime.date.fromisoformat(max(datos)) if datos else None
    ws["B1"].number_format, ws["B1"].fill = "mmm-yy", AMARILLO
    ws["A2"] = "Incidencias proyectadas (ppts) para la columna \"(p)\" de la Tabla 1 del informe. El efectivo lo calcula el dashboard."
    ws["A2"].font = GRIS
    cabecera(ws, 3, ["División", "Incidencia (ppts)"])
    nombres = [n for _, n in DIVISIONES] + ["IPC estimado"]
    for i, nombre in enumerate(nombres, 4):
        ws.cell(row=i, column=1, value=nombre).font = B if nombre == "IPC estimado" else Font()
        v = (ult["incidencias"] + [ult["total"]])[i - 4] if ult else None
        c = ws.cell(row=i, column=2, value=round(v, 4) if v is not None else None)
        c.number_format, c.fill = "0.00", AMARILLO
    anchos(ws, [32, 18])


def hoja_bienes_sensibles(wb):
    ws = wb.create_sheet("Bienes sensibles")
    ws.sheet_properties.tabColor = "70AD47"
    ws["A1"] = "Bienes sensibles a eventos de descuentos masivos (var. %, m/m). Una fila por mes."
    ws["A1"].font = GRIS
    cabecera(ws, 2, ["Mes", "Var. %, m/m"])
    datos = manual.load("bienes_sensibles", {}) or {}
    for i, (m, v) in enumerate(sorted(datos.items()), 3):
        ws.cell(row=i, column=1, value=datetime.date.fromisoformat(m)).number_format = "mmm-yy"
        ws.cell(row=i, column=2, value=v).number_format = "0.00"
    ult = 3 + len(datos)
    for r in range(ult, ult + 6):
        for c in (1, 2):
            ws.cell(row=r, column=c).fill = AMARILLO
    anchos(ws, [12, 14])


def hojas_fx(wb):
    """Una pestaña por par con la última exportación FXFC (como ejemplo del formato)."""
    ref = openpyxl.load_workbook(REF_FX, read_only=True, data_only=True)
    por_par = {}
    for name in ref.sheetnames:
        filas = [list(r) for r in ref[name].iter_rows(max_col=13, values_only=True)]
        if filas and filas[0] and filas[0][0] == "Forecast":
            inicios = [i for i, r in enumerate(filas) if r and r[0] == "Forecast"]
            por_par[filas[0][1]] = filas[inicios[-1]:]  # último bloque exportado
    for par in ORDEN_FX:
        ws = wb.create_sheet(f"FX {par}")
        for i, fila in enumerate(por_par.get(par, [["Forecast", par]]), 1):
            for j, v in enumerate(fila, 1):
                if v is not None:
                    ws.cell(row=i, column=j, value=v)
        ws.sheet_properties.tabColor = "FFC000"
        anchos(ws, [34, 12, 28, 4] + [10] * 9)


def main():
    wb = openpyxl.Workbook()
    hoja_instrucciones(wb)
    hoja_brent(wb)
    hoja_wti(wb)
    hoja_ormuz(wb)
    hoja_ipc(wb)
    hoja_pib(wb)
    hoja_proyeccion_ipc(wb)
    hoja_bienes_sensibles(wb)
    hojas_fx(wb)
    hojas_historia(wb)
    hoja_fx_diario(wb)
    OUT.parent.mkdir(exist_ok=True)
    wb.save(OUT)
    print(f"{OUT.relative_to(ROOT.parent)}: {len(wb.sheetnames)} pestañas")


if __name__ == "__main__":
    main()
