"""
Informe semanal de precios de ENAP (se publica los miércoles, como imagen):
https://www.enap.cl/informacion-comercial/informe-semanal-de-precios

Trae la VARIACIÓN estimada del precio ($/lt) de la gasolina 93, la 97 y el
diésel para la semana. El nivel se obtiene sumándola al último nivel
conocido (jueves anterior), así que la serie se mantiene sólo si se lee
TODAS las semanas: ENAP muestra únicamente el informe vigente. Si falta una
semana, no se encadena y se avisa (hay que completar ese nivel a mano,
p.ej. importando el Excel de trabajo).

La imagen se lee con OCR (tesseract) en varias pasadas: ampliada 2 y 3 veces,
en español y en inglés (el modelo en español a veces se come la coma de
"+7,1" y el de inglés la lee bien; la imagen original, sin ampliar, a veces
pierde el signo). Sólo se acepta un número con signo y coma decimal ("+38,7",
"-32,9"; o "0,0"), y una cifra sólo si la leen igual al menos dos pasadas y
ninguna la lee distinto: si no, no se adivina.
"""
import datetime
import re
import subprocess
import tempfile
import urllib.request
from pathlib import Path

import manual

PAGE = "https://www.enap.cl/informacion-comercial/informe-semanal-de-precios"
MESES = {m: i + 1 for i, m in enumerate(["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto",
                                            "septiembre", "octubre", "noviembre", "diciembre"])}
NUM = r"((?:[+\-−]\s?\d{1,3}|0),\d)"
PASADAS = [("spa", 2), ("eng", 2), ("spa", 3), ("eng", 3)]


class EnapError(RuntimeError):
    pass


def _get(url, binary=False):
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0 (dashboard)"})
    with urllib.request.urlopen(req, timeout=60) as resp:
        data = resp.read()
    return data if binary else data.decode("utf-8", "ignore")


def _num(s):
    return float(s.replace("−", "-").replace(" ", "").replace(",", "."))


def leer_informe():
    """-> {"fecha": date, "g93": x, "g97": y, "diesel": z, "imagen": url, "texto": ocr}"""
    html = _get(PAGE)
    m = re.search(r'src="(https://www\.enap\.cl/userfiles/[^"]*Precios[^"]*\.(?:jpg|jpeg|png))"', html, re.I)
    if not m:
        raise EnapError("No encontré la imagen del informe en la página de ENAP.")
    url = m.group(1)
    with tempfile.TemporaryDirectory() as tmp:
        orig = Path(tmp) / "informe.jpg"
        orig.write_bytes(_get(url, binary=True))
        lecturas = [_leer(_ocr(orig, idioma, escala, tmp)) for idioma, escala in PASADAS]
    planos = [x.pop("texto") for x in lecturas]
    out = {"imagen": url, "texto": planos[0]}
    for k in ("fecha", "g93", "g97", "diesel"):
        vals = [x[k] for x in lecturas if x.get(k) is not None]
        distintos = set(vals)
        if len(distintos) != 1 or len(vals) < 2:
            raise EnapError(f"No pude leer con seguridad {k} del informe (lecturas: {vals}); revisar a mano: {url}")
        out[k] = vals[0]
    return out


def _ocr(imagen, idioma, escala, tmp):
    from PIL import Image
    im = Image.open(imagen).convert("L")
    im = im.resize((im.width * escala, im.height * escala), Image.LANCZOS)
    f = Path(tmp) / f"x{escala}.png"
    im.save(f)
    try:
        txt = subprocess.run(["tesseract", str(f), "-", "-l", idioma], capture_output=True, text=True, timeout=120).stdout
    except FileNotFoundError as e:
        raise EnapError("Falta tesseract (OCR): apt-get install tesseract-ocr tesseract-ocr-spa") from e
    return re.sub(r"\s+", " ", txt)


def _leer(plano):
    """Cifras de una lectura OCR (None donde no se ve con seguridad)."""
    out = {"texto": plano, "fecha": None, "g93": None, "g97": None, "diesel": None}
    fm = re.search(r"Santiago,\s*(\d{1,2})\s+de\s+([a-záéíóú]+)\s+de\s+(\d{4})", plano, re.I)
    if fm and fm.group(2).lower() in MESES:
        out["fecha"] = datetime.date(int(fm.group(3)), MESES[fm.group(2).lower()], int(fm.group(1)))
    gas = re.search(NUM + r"[^0-9]{0,60}?93 octanos[^0-9]{0,15}?" + NUM + r"[^0-9]{0,60}?97 octanos", plano, re.I)
    if not gas:  # "X $/lt en el precio de la gasolina de 93 octanos, y Y $/lt ... 97"
        gas = re.search(NUM + r".{0,80}?93 octanos.{0,20}?" + NUM + r".{0,80}?97 octanos", plano, re.I)
    if gas:
        out["g93"], out["g97"] = _num(gas.group(1)), _num(gas.group(2))
    die = re.search(NUM + r"[^0-9]{0,40}?precio del di.{0,2}sel", plano, re.I)
    if die:
        out["diesel"] = _num(die.group(1))
    return out


def actualizar():
    """Lee el informe vigente y agrega el nivel del jueves siguiente. Devuelve un mensaje."""
    inf = leer_informe()
    vigencia = inf["fecha"] + datetime.timedelta(days=(3 - inf["fecha"].weekday()) % 7 or 7)  # jueves siguiente
    hist = manual.load("enap_informes", {}) or {}
    hist[inf["fecha"].isoformat()] = {k: inf[k] for k in ("g93", "g97", "diesel", "imagen")}
    manual.save("enap_informes", hist, "ENAP, informe semanal de precios (OCR)")

    niveles = manual.load("combustibles", {}) or {}
    if vigencia.isoformat() in niveles:
        return f"ENAP {inf['fecha']}: el nivel del {vigencia} ya estaba."
    previo = vigencia - datetime.timedelta(days=7)
    if previo.isoformat() not in niveles:
        ultimo = max(niveles) if niveles else "—"
        return (f"ENAP {inf['fecha']}: variaciones 93 {inf['g93']:+.1f}, 97 {inf['g97']:+.1f}, diésel {inf['diesel']:+.1f} "
                f"$/lt, pero falta el nivel del {previo} (último: {ultimo}); no se encadena. Completar a mano.")
    base = niveles[previo.isoformat()]
    niveles[vigencia.isoformat()] = [round(base[0] + inf["g93"], 1), round(base[1] + inf["g97"], 1),
                                     round(base[2] + inf["diesel"], 1)]
    manual.save("combustibles", niveles, f"Excel de trabajo + informes semanales ENAP (último {inf['fecha']})")
    return f"ENAP {inf['fecha']}: nivel del {vigencia} = {niveles[vigencia.isoformat()]}"
