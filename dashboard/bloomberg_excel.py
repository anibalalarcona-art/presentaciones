#!/usr/bin/env python3
"""
Genera la planilla única con todo lo que la presentación base toma de Bloomberg:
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
def _filas_instrucciones():
    fx_alt = ("Peso chileno: forward por paridad de tasas (swap cámara BCCh + Tesoro EE.UU. de FRED, con la base de la "
              "última FXFC) y mediana de la Encuesta de Expectativas del BCCh. Las otras 14 monedas no tienen fuente "
              "pública de consenso: se mantiene la última exportación FXFC.")
    return [
        ("Mínimo", "FX diario", "Paridades por región y tabla de tipos de cambio",
         "Cierre diario de las 15 monedas y el DXY (como la hoja \"Gráficos\" de los Excel de trabajo)",
         "Fórmulas: Refresh", "CLP … NOK Curncy, DXY Curncy (BDH diario)",
         "BCCh (dólar observado y paridades diarias), encadenado sobre el último dato de Bloomberg; el día en curso "
         "con el spot de Yahoo Finance. Automático."),
    ] + [("Mínimo", f"FX {p}", "Proyección de tipo de cambio y forwards", f"{NOMBRES_FX[p]}: mediana de analistas y forward",
          "Exportar FXFC a Excel y pegar en A1 (reemplaza todo)", f"FXFC {p}",
          fx_alt if p == ORDEN_FX[0] else "Sin fuente pública: se mantiene la última exportación FXFC.")
         for p in ORDEN_FX] + [
        ("Mínimo", "Ormuz", "Buques en el Estrecho de Ormuz", "Buques diarios este→oeste y oeste→este",
         "Fórmulas: Refresh", "TRHECCCD Index, TRHWCCCD Index (BDH diario)",
         "Estimación con rastreadores AIS (hormuz.now, hormuz.data-tracking.net, Windward) llevada al nivel de "
         "Bloomberg. Automático; al cargar esta pestaña, Bloomberg reemplaza los días estimados."),
        ("Completo", "MINF", "IPC efectivo y forwards; tabla de forwards (curva de hoy y de comparación)",
         "Historia diaria de la var. m/m implícita (seguros de inflación), 18 meses", "Fórmulas: Refresh",
         "CNPINSMO Index; .1MINF … .18MINF Index (BDH diario)",
         "No hay fuente pública vigente (series de seguros del BCCh hasta el 30-sep-2026; RiskAmerica/ICAP hasta el "
         "1-sep-2026). Alternativa: pegar los seguros del día en la pestaña \"IPC forwards\"."),
        ("Completo", "IPC forwards", "IPC efectivo y forwards; tabla de forwards",
         "Curva del día: variación mensual implícita (opcional si MINF está al día)",
         "Pegar la curva (meses y var. % m/m) en A4:B; C1 queda con la fecha de hoy",
         "Misma fuente que la hoja FRW / Gráfico fwr", "La curva que entregues (mesa o corredora), como el 11-dic."),
        ("Completo", "Brent", "Brent y curvas de futuros", "Histórico mensual (cierre) y curva de futuros de hoy",
         "Fórmulas: Refresh", "CO1 Comdty (BDH mensual); CO1..CO40 Comdty (BDP PX_LAST, FUT_MONTH_YR)",
         "Yahoo Finance: contratos NYMEX BZ (curva) y BZ=F (cierre de mes). Sin ninguno, promedio mensual del BCCh. Automático."),
        ("Completo", "CO", "Brent: curvas de comparación (hace 1, 3, 6, 12 meses)", "Historia diaria de la curva de futuros del Brent",
         "Fórmulas: Refresh", "CO1 … CO36 Comdty (BDH diario)",
         "Las curvas de Yahoo se van guardando cada día; las fechas anteriores quedan con lo último de Bloomberg."),
        ("Completo", "WTI", "WTI y curvas de futuros", "Histórico mensual (cierre de mes, como el del Brent)",
         "Fórmulas: Refresh", "CL1 Comdty (BDH mensual)",
         "Yahoo Finance (CL=F) y promedio mensual del BCCh. Automático."),
        ("Completo", "CL", "WTI: curva de hoy y de comparación", "Historia diaria de la curva de futuros del WTI",
         "Fórmulas: Refresh", "CL1 … CL36 Comdty (BDH diario)",
         "Yahoo Finance: contratos NYMEX CL (hasta 40 meses). Automático."),
        ("Completo", "PIB consenso", "Proyecciones de crecimiento del PIB", "Consenso Bloomberg, FMI e IPoM por mes",
         "Agregar una fila por mes (Bloomberg; FMI e IPoM cuando publican)", "Consenso de economistas Bloomberg (ECFC)",
         "EEE del BCCh y WEO del FMI (automáticos); la columna Bloomberg queda con su último dato."),
    ]


def hoja_instrucciones(wb):
    ws = wb.active
    ws.title = "Instrucciones"
    ws["A1"] = "Datos de Bloomberg para la presentación base (Dashboard Valtin)"
    ws["A1"].font = Font(bold=True, size=14, color="0334CE")
    pasos = [
        "1. Abrir esta planilla en un PC con Bloomberg (complemento de Excel activo).",
        "2. Pestañas con fórmulas (FX diario, Ormuz, MINF, Brent, CO, WTI, CL): menú Bloomberg > Refresh Workbook. Esperar a que terminen de cargar.",
        "3. Pestañas para pegar (FX <moneda>, IPC forwards, PIB consenso): reemplazar con el dato nuevo, como se indica en cada una.",
        "4. Guardar y enviar el archivo a Claude (o correr: python3 dashboard/update.py --excel \"<este archivo>\").",
        "Cada carga se SUMA al historial del dashboard: las fechas anteriores se conservan para comparar.",
    ]
    for i, t in enumerate(pasos, 3):
        ws.cell(row=i, column=1, value=t)
    ws["A9"] = ("Prioridad \"Mínimo\": monedas (FX diario y FXFC de las 15 monedas) y Ormuz. \"Completo\": el resto de la "
                "presentación base. Si una pestaña no se refresca, el dashboard sigue con la fuente alternativa de la última columna.")
    ws["A9"].font = GRIS
    fila = 11
    filas = _filas_instrucciones()
    cabecera(ws, fila, ["Prioridad", "Pestaña", "Gráfico del dashboard", "Contenido", "Cómo se actualiza",
                        "Tickers / pantalla", "Fuente alternativa (sin Bloomberg)"])
    for i, f in enumerate(filas, fila + 1):
        for j, v in enumerate(f, 1):
            c = ws.cell(row=i, column=j, value=v)
            c.alignment = Alignment(wrap_text=True, vertical="top")
            if j == 1 and v == "Mínimo":
                c.font, c.fill = B, AMARILLO
    fin = fila + len(filas) + 2
    notas = [
        "No van en esta planilla (no son de Bloomberg; el dashboard los actualiza solo): TCR (BIS), IPC efectivo y "
        "empleo (INE vía BCCh), fiscal (Dipres y BCCh), combustibles (ENAP) e inversión (CBC).",
        "La pestaña \"Tickers\" lista cada ticker con su campo y frecuencia.",
    ]
    for k, t in enumerate(notas):
        ws.cell(row=fin + k, column=1, value=t).font = GRIS
    ws.freeze_panes = "A12"
    anchos(ws, [10, 14, 30, 36, 38, 40, 60])


def hoja_tickers(wb):
    """Lista plana de todos los tickers de la planilla."""
    ws = wb.create_sheet("Tickers", 1)
    cabecera(ws, 1, ["Pestaña", "Ticker", "Campo", "Función", "Frecuencia", "Uso"])
    filas = [("FX diario", f"{m} Curncy", "PX_LAST", "BDH", "Diaria", f"Paridades y tabla de tipos de cambio ({p})")
             for m, p in FX_DIARIO]
    filas += [(f"FX {p}", f"FXFC {p}", "Pantalla FXFC", "Exportar a Excel", "Al preparar la presentación",
               f"Proyección de analistas y forward: {NOMBRES_FX[p]}") for p in ORDEN_FX]
    filas += [("Ormuz", "TRHECCCD Index", "PX_LAST", "BDH", "Diaria (todos los días)", "Buques este → oeste"),
              ("Ormuz", "TRHWCCCD Index", "PX_LAST", "BDH", "Diaria (todos los días)", "Buques oeste → este")]
    filas += [("MINF", "CNPINSMO Index", "PX_LAST", "BDH", "Diaria", "Seguros de inflación (columna t)")]
    filas += [("MINF", f".{k}MINF Index", "PX_LAST", "BDH", "Diaria", f"Var. % m/m implícita, plazo {k}") for k in range(1, 19)]
    filas += [("IPC forwards", "Curva de seguros (misma que hoja FRW)", "Var. % m/m", "Pegar", "Al preparar la presentación",
               "Curva del día (opcional si MINF está al día)")]
    filas += [("Brent", "CO1 Comdty", "PX_LAST", "BDH mensual", "Mensual (cierre)", "Histórico del Brent")]
    filas += [("Brent", f"CO{k} Comdty", "PX_LAST, FUT_MONTH_YR", "BDP", "Día de la planilla", "Curva de futuros de hoy")
              for k in range(1, 41)]
    filas += [("CO", f"CO{k} Comdty", "PX_LAST", "BDH", "Diaria", "Curvas de comparación del Brent") for k in range(1, 37)]
    filas += [("WTI", "CL1 Comdty", "PX_LAST", "BDH mensual", "Mensual (cierre)", "Histórico del WTI")]
    filas += [("CL", f"CL{k} Comdty", "PX_LAST", "BDH", "Diaria", "Curvas del WTI") for k in range(1, 37)]
    filas += [("PIB consenso", "ECFC (consenso de economistas, PIB Chile)", "Mediana", "Pegar", "Mensual",
               "Proyección de PIB: columna Bloomberg")]
    for i, f in enumerate(filas, 2):
        for j, v in enumerate(f, 1):
            ws.cell(row=i, column=j, value=v)
    ws.freeze_panes = "A2"
    anchos(ws, [14, 40, 22, 16, 26, 52])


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
    hoja_tickers(wb)
    # primero lo mínimo (monedas y Ormuz), después el resto de la presentación base
    hoja_fx_diario(wb)
    hojas_fx(wb)
    hoja_ormuz(wb)
    hoja_historia(wb, "MINF", "Seguros inflación (MINF)", 18, '"CNPINSMO Index"', lambda k: f'".{k}MINF Index"')
    hoja_ipc(wb)
    hoja_brent(wb)
    hoja_historia(wb, "CO", "Crudo Brent", 36, '"CO1 Comdty"', lambda k: f'"CO{k} Comdty"')
    hoja_wti(wb)
    hoja_historia(wb, "CL", "Crudo WTI", 36, '"CL1 Comdty"', lambda k: f'"CL{k} Comdty"')
    hoja_pib(wb)
    for ws in wb.worksheets[2:]:
        if ws.title.startswith("FX") or ws.title == "Ormuz":
            ws.sheet_properties.tabColor = "FFC000"
    OUT.parent.mkdir(exist_ok=True)
    wb.save(OUT)
    print(f"{OUT.relative_to(ROOT.parent)}: {len(wb.sheetnames)} pestañas")


if __name__ == "__main__":
    main()
