"""
Arma la versión de UN SOLO ARCHIVO del artefacto: artifact/dist/index.html,
con app.js, pptx.js y bundle.json incrustados (sin archivos de apoyo, que
Safari 17 no logra abrir en claude.ai). Lo llama export_artifact.py.
"""
import json
from pathlib import Path

ART = Path(__file__).resolve().parent / "artifact"


def build():
    html = (ART / "index.html").read_text(encoding="utf-8")
    bundle = json.loads((ART / "bundle.json").read_text(encoding="utf-8"))
    data = json.dumps(bundle, ensure_ascii=False, separators=(",", ":")).replace("<", "\\u003c")
    for name in ("pptx.js", "app.js"):
        code = (ART / name).read_text(encoding="utf-8")
        assert "</script" not in code.lower(), name
        tag = f'<script src="{name}"></script>'
        assert tag in html, tag
        inline = f"<script>\n{code}\n</script>"
        if name == "pptx.js":
            inline = f'<script type="application/json" id="bundle-data">{data}</script>\n' + inline
        html = html.replace(tag, inline)
    out = ART / "dist" / "index.html"
    out.parent.mkdir(exist_ok=True)
    out.write_text(html, encoding="utf-8")
    # copia para abrir directo en el navegador (doble clic): documento completo
    # con su codificación, que en claude.ai pone la plataforma
    (ART / "dist" / "local.html").write_text(
        '<!doctype html><html lang="es"><head><meta charset="utf-8">'
        '<meta name="viewport" content="width=device-width,initial-scale=1">'
        "<style>[hidden]{display:none!important}</style></head><body>" + html + "</body></html>",
        encoding="utf-8")
    return out


if __name__ == "__main__":
    out = build()
    print(f"{out}: {out.stat().st_size / 1024:.0f} KB")
