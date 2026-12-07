#!/usr/bin/env python3
"""
Fondos de las vistas previas, en alta resolución:
    templates/informe/fondo_1.png, fondo_4.png, fondo_2.png, fondo_6.png, fondo_7.png
                                                             (páginas A, B, C, Política Monetaria y B sin tarjeta)
    templates/preview_bg.png                                 (layout "1 Columna" de la presentación)

Toma los layouts de las plantillas, les quita los marcadores y los renderiza con
LibreOffice (400 ppp para el informe; 4800 px de ancho para la presentación).
Sólo hay que correrlo si cambian las plantillas.

Uso:
    python3 dashboard/render_fondos.py
"""
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from PIL import Image
from pptx import Presentation

ROOT = Path(__file__).resolve().parent
T = ROOT / "templates"
sys.path.insert(0, str(ROOT))
import style  # noqa: E402

SOFFICE = os.environ.get("SOFFICE", "soffice")


def vacia(base, nombres, dst, solo_nuevas=False):
    """Copia de la plantilla con una lámina vacía por layout pedido."""
    prs = Presentation(base)
    lay = {l.name.strip(): l for m in prs.slide_masters for l in m.slide_layouts}
    previas = len(prs.slides)
    for n in nombres:
        s = prs.slides.add_slide(lay[n])
        for ph in list(s.placeholders):
            ph._element.getparent().remove(ph._element)
    if solo_nuevas:  # la plantilla trae láminas propias: quedan sólo las nuevas
        ids = prs.slides._sldIdLst
        for s in list(ids)[:previas]:
            ids.remove(s)
    prs.save(dst)
    return prs.slide_width / 914400


def render(pptx, dpi, tmp):
    subprocess.run([SOFFICE, "--headless", "--convert-to", "pdf", "--outdir", str(tmp), str(pptx)],
                   check=True, capture_output=True, timeout=300)
    pref = tmp / Path(pptx).stem
    subprocess.run(["pdftoppm", "-r", str(dpi), "-png", str(pref) + ".pdf", str(pref)], check=True)
    return sorted(tmp.glob(Path(pptx).stem + "-*.png"))


def main():
    tmp = Path(tempfile.mkdtemp())
    try:
        inf = style.INFORME
        orden = ["A", "B", "C", "PM", "B2"]
        vacia(T / "informe" / "base.pptx", [inf["layouts"][k] for k in orden], tmp / "inf.pptx")
        for png, k in zip(render(tmp / "inf.pptx", 400, tmp), orden):
            dst = T / "informe" / f"{inf['fondos'][k]}.png"
            Image.open(png).convert("RGB").save(dst, optimize=True)
            print(dst.relative_to(ROOT.parent), Image.open(dst).size)
        ancho = vacia(T / "valtin_base.pptx", ["1 Columna"], tmp / "valtin.pptx", solo_nuevas=True)
        png = render(tmp / "valtin.pptx", round(4800 / ancho), tmp)[0]
        Image.open(png).convert("RGB").save(T / "preview_bg.png", optimize=True)
        print((T / "preview_bg.png").relative_to(ROOT.parent), Image.open(T / "preview_bg.png").size)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    main()
