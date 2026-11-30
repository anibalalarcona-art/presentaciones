"""
Lee el "Reporte Trimestral Quinquenio" de la CBC (PDF) y extrae lo que usan
los gráficos del dashboard:

  - catastro (vintage) y fecha de corte          -> "2026-3T", 2026-09-30
  - Cuadro 2, bloque "Total general" (Estatal +   -> inversión por sector y año
    Privado): inversión a materializar por          del quinquenio + totales
    sector x año + columna quinquenio
  - Cuadros 3.x, "principales proyectos sector X" -> lista de proyectos con su
                                                     inversión en el quinquenio

Valida los totales contra lo publicado (la suma de sectores debe calzar con
"Total general", salvo redondeo) y levanta CbcPdfError con un mensaje claro
si el formato del informe cambió y algo no se pudo leer.
"""
import datetime
import re
import unicodedata

from pypdf import PdfReader

SECTOR_CANON = {
    "mineria": "Minería",
    "forestal": "Forestal",
    "industria": "Industria",
    "industrias": "Industria",
    "energia": "Energía",
    "puertos": "Puertos",
    "inmobiliario": "Inmobiliario",
    "obras publicas": "Obras Públicas",
    "tecnologia": "Tecnología",
}
QUARTER_END = {1: (3, 31), 2: (6, 30), 3: (9, 30), 4: (12, 31)}
MESES = {
    "enero": 1, "febrero": 2, "marzo": 3, "abril": 4, "mayo": 5, "junio": 6, "julio": 7,
    "agosto": 8, "septiembre": 9, "setiembre": 9, "octubre": 10, "noviembre": 11, "diciembre": 12,
}


class CbcPdfError(RuntimeError):
    pass


def strip_accents(s):
    return "".join(ch for ch in unicodedata.normalize("NFD", s) if unicodedata.category(ch) != "Mn")


def canon_sector(name):
    key = strip_accents(name).lower().strip()
    return SECTOR_CANON.get(key)


def parse_num(tok):
    """'7.280' -> 7280, '386' -> 386, '68.534,8' -> 68534.8"""
    tok = tok.strip()
    if "," in tok:
        return float(tok.replace(".", "").replace(",", "."))
    return int(tok.replace(".", ""))


NUM = r"-?\d{1,3}(?:\.\d{3})*(?:,\d+)?"


def read_text(pdf_path):
    reader = PdfReader(str(pdf_path))
    pages = []
    for p in reader.pages:
        pages.append(p.extract_text() or "")
    return pages


def find_vintage(full_text):
    m = re.search(r"Fecha Corte\s+(\d{2})/(\d{2})/(\d{2,4})", full_text)
    if m:
        d, mth, y = (int(x) for x in m.groups())
        y = y + 2000 if y < 100 else y
    else:
        m = re.search(r"al (\d{1,2}) de (\w+) (?:de )?(\d{4})", full_text)
        if not m:
            raise CbcPdfError("No encontré la fecha de corte del catastro (\"Fecha Corte dd/mm/aa\").")
        d, mes, y = int(m.group(1)), m.group(2).lower(), int(m.group(3))
        mth = MESES[mes]
    q = (mth - 1) // 3 + 1
    if QUARTER_END[q] != (mth, d):
        raise CbcPdfError(f"La fecha de corte {d:02d}/{mth:02d}/{y} no es un cierre de trimestre.")
    return f"{y}-{q}T", datetime.date(y, mth, d)


def parse_cuadro2(full_text):
    """Bloque 'Total general' (Estatal + Privado) del Cuadro 2."""
    m = re.search(r"Origen Sector ((?:\d{4} ){5})(\d{4})-(\d{4})", full_text)
    if not m:
        raise CbcPdfError("No encontré el encabezado del Cuadro 2 (\"Origen Sector 2026 2027 ...\").")
    years = [int(y) for y in m.group(1).split()]
    start = m.end()
    block_start = full_text.find("Total Privada", start)
    block_end = full_text.find("Total general", block_start)
    if block_start < 0 or block_end < 0:
        raise CbcPdfError("No encontré el bloque 'Total general' del Cuadro 2.")
    line_end = full_text.find("\n", block_end)
    block = full_text[full_text.find("\n", block_start) + 1: line_end if line_end > 0 else None]

    sectors = {}
    total = None
    row_re = re.compile(rf"^(?:Estatal \+|Estatal|Privado|Privada)?\s*([A-Za-zÁÉÍÓÚáéíóúñÑ ]+?)\s+((?:{NUM}\s+){{5}}{NUM})\s*$")
    for line in block.splitlines():
        line = line.strip()
        if not line:
            continue
        rm = row_re.match(line)
        if not rm:
            continue
        name, nums = rm.group(1).strip(), [parse_num(t) for t in rm.group(2).split()]
        if name.lower().startswith("total general"):
            total = nums
            continue
        sec = canon_sector(name)
        if sec is None:
            raise CbcPdfError(f"Sector no reconocido en el Cuadro 2: {name!r}")
        sectors[sec] = nums
    if total is None or len(sectors) < 5:
        raise CbcPdfError("El bloque 'Total general' del Cuadro 2 vino incompleto.")

    for i, y in enumerate(years):
        s = sum(v[i] for v in sectors.values())
        if abs(s - total[i]) > len(sectors):
            raise CbcPdfError(f"Cuadro 2: la suma de sectores en {y} ({s}) no calza con el total publicado ({total[i]}).")
    for sec, v in sectors.items():
        if abs(sum(v[:5]) - v[5]) > 5:
            raise CbcPdfError(f"Cuadro 2: {sec} no suma su columna quinquenio ({sum(v[:5])} vs {v[5]}).")
    return {
        "years": years,
        "sectors": {sec: v[:5] for sec, v in sectors.items()},
        "sector_quinquenio": {sec: v[5] for sec, v in sectors.items()},
        "total": total[:5],
        "quinquenio": total[5],
    }


def parse_projects(pages):
    """Listas 'principales proyectos sector X' (Cuadros 3.x)."""
    projects = []
    current_sector = None
    header_re = re.compile(r"^Proyecto (?:\dT\d\d ?)+Inversi[oó]n \d{4}-\d{4}", re.M)
    sector_re = re.compile(r"principales\s+proyectos\s+sector\s+([a-záéíóúñ ]+?)\s*\(", re.I)
    row_re = re.compile(rf"^(.+?)\s+({NUM})$")
    for text in pages:
        # el título del cuadro suele venir partido en dos líneas: se busca por
        # posición en el texto de la página, no línea a línea
        events = [(m.start(), "sector", canon_sector(m.group(1))) for m in sector_re.finditer(text)]
        events += [(m.start(), "header", m.end()) for m in header_re.finditer(text)]
        for _, kind, payload in sorted(events, key=lambda e: e[0]):
            if kind == "sector":
                current_sector = payload
                continue
            if current_sector is None:
                raise CbcPdfError("Encontré una lista de proyectos sin saber a qué sector pertenece.")
            lines = text[payload:].splitlines()[1:]
            if lines and lines[0].strip().startswith("(USDMM)"):
                lines = lines[1:]
            for line in lines:
                rm = row_re.match(line.strip())
                if not rm or not re.search(r"[A-ZÁÉÍÓÚÑ]{3}", rm.group(1)):
                    break
                projects.append({
                    "name_pdf": rm.group(1).strip(),
                    "sector": current_sector,
                    "quinquenio": parse_num(rm.group(2)),
                })
    if len(projects) < 20:
        raise CbcPdfError(f"Sólo encontré {len(projects)} proyectos en los cuadros por sector; esperaba al menos 20.")
    return projects


def parse_report(pdf_path):
    pages = read_text(pdf_path)
    full = "\n".join(pages)
    vintage, fecha = find_vintage(full)
    c2 = parse_cuadro2(full)
    if c2["years"][0] != fecha.year:
        raise CbcPdfError(f"El quinquenio del Cuadro 2 parte en {c2['years'][0]}, pero el catastro es de {fecha.year}.")
    projects = parse_projects(pages)
    return {
        "vintage": vintage,
        "fecha_corte": fecha.isoformat(),
        "years": c2["years"],
        "sectors": c2["sectors"],
        "total": c2["total"],
        "quinquenio": c2["quinquenio"],
        "sector_quinquenio": c2["sector_quinquenio"],
        "projects": projects,
    }
