"""
Informe semanal de precios de ENAP (se publica los miércoles, como imagen):
https://www.enap.cl/informacion-comercial/informe-semanal-de-precios

Trae la VARIACIÓN estimada del precio ($/lt) de la gasolina 93, la 97 y el
diésel para la semana. El nivel se obtiene sumándola al último nivel
conocido (jueves anterior), así que la serie se mantiene sólo si se lee
TODAS las semanas: ENAP muestra únicamente el informe vigente. Si falta una
semana, no se encadena y se avisa (hay que completar ese nivel a mano,
p.ej. importando el Excel de trabajo).

La imagen se lee con OCR (tesseract, idioma español). Sólo se acepta un
número con coma decimal ("38,7"): si el OCR no la ve, no se adivina.
"""
import datetime
import re
import subprocess
import tempfile
import urllib.request

import manual

PAGE = "https://www.enap.cl/informacion-comercial/informe-semanal-de-precios"
MESES = {m: i + 1 for i, m in enumerate(["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto",
                                            "septiembre", "octubre", "noviembre", "diciembre"])}
NUM = r"([+\-−]?\s?\d{1,3},\d)"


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
    with tempfile.NamedTemporaryFile(suffix=".jpg") as f:
        f.write(_get(url, binary=True))
        f.flush()
        try:
            txt = subprocess.run(["tesseract", f.name, "-", "-l", "spa"], capture_output=True, text=True, timeout=120).stdout
        except FileNotFoundError as e:
            raise EnapError("Falta tesseract (OCR): apt-get install tesseract-ocr tesseract-ocr-spa") from e
    plano = re.sub(r"\s+", " ", txt)
    fm = re.search(r"Santiago,\s*(\d{1,2})\s+de\s+([a-záéíóú]+)\s+de\s+(\d{4})", plano, re.I)
    gas = re.search(NUM + r"[^0-9]{0,60}?93 octanos[^0-9]{0,15}?" + NUM + r"[^0-9]{0,60}?97 octanos", plano, re.I)
    if not gas:  # "X $/lt en el precio de la gasolina de 93 octanos, y Y $/lt ... 97"
        gas = re.search(NUM + r".{0,80}?93 octanos.{0,20}?" + NUM + r".{0,80}?97 octanos", plano, re.I)
    die = re.search(NUM + r"[^0-9]{0,40}?precio del di[ée]sel", plano, re.I)
    if not (fm and gas and die):
        raise EnapError("No pude leer con seguridad las variaciones del informe (revisar a mano): " + plano[-500:])
    fecha = datetime.date(int(fm.group(3)), MESES[fm.group(2).lower()], int(fm.group(1)))
    return {"fecha": fecha, "g93": _num(gas.group(1)), "g97": _num(gas.group(2)), "diesel": _num(die.group(1)),
            "imagen": url, "texto": plano}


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
