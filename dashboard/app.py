#!/usr/bin/env python3
"""
Dashboard Valtin: servidor local (sólo Python estándar + las librerías de
requirements.txt). Muestra el catálogo de gráficos en vivo, los actualiza
uno a uno desde sus fuentes, y arma presentaciones Valtin con los que se
seleccionen.

Uso:
    python3 dashboard/app.py            # abre http://127.0.0.1:8050
    python3 dashboard/app.py --port 9000 --no-browser
"""
import argparse
import json
import mimetypes
import re
import sys
import tempfile
import threading
import traceback
import urllib.parse
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))

import charts  # noqa: E402
import pptx_builder  # noqa: E402
import store  # noqa: E402
from charts import cbc  # noqa: E402
from sources import bcch, cbc_pdf  # noqa: E402

STATIC = ROOT / "static"
PRESETS = ROOT / "presets"
MAX_UPLOAD = 60 * 1024 * 1024


class ApiError(Exception):
    def __init__(self, status, message):
        super().__init__(message)
        self.status = status


def _safe_name(name):
    name = re.sub(r"[^\w\- áéíóúñÁÉÍÓÚÑ.]", "", name or "").strip()
    if not name:
        raise ApiError(400, "Nombre vacío o inválido.")
    return name[:80]


# ------------------------------------------------------------------ handlers
def api_catalog(_q, _b):
    vs = store.vintages()
    return {
        "charts": charts.catalog_public(),
        "vintages": sorted(vs, key=store.vintage_key),
    }


def api_chart(q, _b, chart_id):
    if chart_id not in charts.BY_ID:
        raise ApiError(404, f"Gráfico desconocido: {chart_id}")
    params = json.loads(q.get("params", ["{}"])[0] or "{}")
    return charts.build(chart_id, params)


def api_chart_refresh(_q, body, chart_id):
    if chart_id not in charts.BY_ID:
        raise ApiError(404, f"Gráfico desconocido: {chart_id}")
    return charts.build(chart_id, (body or {}).get("params"), refresh=True)


def api_cbc_status(_q, _b):
    vs = store.vintages()
    last = store.latest_vintage(vs)
    e = vs.get(last, {})
    top = cbc.top_proyectos() if e.get("projects") else None
    return {
        "ultimo": last,
        "ultimo_txt": cbc.short_vintage(last) if last else None,
        "fecha_corte": e.get("fecha_corte"),
        "fuente": e.get("source"),
        "quinquenio": e.get("quinquenio"),
        "n_catastros": len(vs),
        "faltan_datos_proyecto": top["missing_meta"] if top else [],
    }


def api_cbc_upload(_q, raw, filename):
    if not raw or raw[:4] != b"%PDF":
        raise ApiError(400, "El archivo no es un PDF.")
    with tempfile.NamedTemporaryFile(suffix=".pdf", delete=False) as f:
        f.write(raw)
        tmp = f.name
    try:
        rep = cbc_pdf.parse_report(tmp)
    except cbc_pdf.CbcPdfError as e:
        raise ApiError(422, f"No pude leer el informe: {e}")
    finally:
        Path(tmp).unlink(missing_ok=True)
    vs = store.vintages()
    replaced = rep["vintage"] in vs
    entry = {k: rep[k] for k in ("fecha_corte", "years", "sectors", "total", "quinquenio", "sector_quinquenio", "projects")}
    entry["source"] = filename or "PDF CBC"
    vs[rep["vintage"]] = entry
    store.save("cbc/vintages.json", vs)
    warnings = []
    try:
        bcch.on_or_before(rep["fecha_corte"])
    except bcch.TcnError as e:
        warnings.append(str(e))
    status = api_cbc_status(None, None)
    return {
        "vintage": rep["vintage"],
        "reemplazado": replaced,
        "quinquenio": rep["quinquenio"],
        "n_proyectos": len(rep["projects"]),
        "advertencias": warnings,
        "estado": status,
    }


def api_meta_get(_q, _b):
    meta = store.load("cbc/proyectos_meta.json", {"projects": []})
    vs = store.vintages()
    last = store.latest_vintage(vs)
    top = sorted(vs[last].get("projects", []), key=lambda p: -p["quinquenio"])[:15] if last else []
    rows = []
    for p in top:
        m = cbc.match_meta(p["name_pdf"], meta["projects"])
        rows.append({"name_pdf": p["name_pdf"], "sector": p["sector"], "quinquenio": p["quinquenio"], "meta": m})
    return {"top": rows, "projects": meta["projects"]}


def api_meta_save(_q, body):
    fields = ("display", "total", "tipologia", "origen", "etapa")
    name_pdf = (body or {}).get("name_pdf", "").strip()
    data = {k: body.get(k) for k in fields}
    if not data["display"]:
        raise ApiError(400, "Falta el nombre a mostrar.")
    if data["total"] not in (None, ""):
        try:
            data["total"] = float(str(data["total"]).replace(".", "").replace(",", "."))
        except ValueError:
            raise ApiError(400, "La inversión total debe ser un número.")
    meta = store.load("cbc/proyectos_meta.json", {"projects": []})
    target = cbc.match_meta(name_pdf, meta["projects"]) if name_pdf else None
    if target is None:
        target = next((p for p in meta["projects"] if p["display"] == data["display"]), None)
    if target is None:
        target = {"aliases": []}
        meta["projects"].append(target)
    target.update(data)
    if name_pdf and name_pdf != target["display"] and name_pdf not in target.setdefault("aliases", []):
        target["aliases"].append(name_pdf)
    store.save("cbc/proyectos_meta.json", meta)
    return {"ok": True, "project": target}


def api_presets(_q, _b):
    PRESETS.mkdir(exist_ok=True)
    out = []
    for p in sorted(PRESETS.glob("*.json")):
        try:
            out.append({"name": p.stem, "deck": json.loads(p.read_text(encoding="utf-8"))})
        except ValueError:
            continue
    return {"presets": out}


def api_preset_save(_q, body):
    name = _safe_name((body or {}).get("name"))
    PRESETS.mkdir(exist_ok=True)
    (PRESETS / f"{name}.json").write_text(json.dumps(body["deck"], ensure_ascii=False, indent=1), encoding="utf-8")
    return {"ok": True, "name": name}


def api_preset_delete(_q, _b, name):
    p = PRESETS / f"{_safe_name(urllib.parse.unquote(name))}.json"
    if p.exists():
        p.unlink()
    return {"ok": True}


GET_ROUTES = [
    (r"^/api/catalog$", api_catalog),
    (r"^/api/chart/([\w-]+)$", api_chart),
    (r"^/api/cbc/status$", api_cbc_status),
    (r"^/api/meta/projects$", api_meta_get),
    (r"^/api/presets$", api_presets),
]
POST_ROUTES = [
    (r"^/api/chart/([\w-]+)/refresh$", api_chart_refresh),
    (r"^/api/meta/projects$", api_meta_save),
    (r"^/api/presets$", api_preset_save),
]
DELETE_ROUTES = [
    (r"^/api/presets/(.+)$", api_preset_delete),
]


class Handler(BaseHTTPRequestHandler):
    server_version = "ValtinDashboard/1.0"

    def log_message(self, fmt, *args):
        sys.stderr.write("  " + (fmt % args) + "\n")

    # -------------------------------------------------- respuestas
    def _send(self, status, body, ctype="application/json; charset=utf-8", headers=None):
        if isinstance(body, (dict, list)):
            body = json.dumps(body, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        for k, v in (headers or {}).items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(body)

    def _error(self, status, message):
        self._send(status, {"error": message})

    def _read_body(self):
        n = int(self.headers.get("Content-Length") or 0)
        if n > MAX_UPLOAD:
            raise ApiError(413, "Archivo demasiado grande.")
        return self.rfile.read(n) if n else b""

    def _dispatch(self, routes, body):
        url = urllib.parse.urlparse(self.path)
        q = urllib.parse.parse_qs(url.query)
        for pattern, fn in routes:
            m = re.match(pattern, url.path)
            if m:
                try:
                    self._send(200, fn(q, body, *m.groups()))
                except ApiError as e:
                    self._error(e.status, str(e))
                except (bcch.TcnError, RuntimeError, pptx_builder.BuildError, KeyError, ValueError) as e:
                    traceback.print_exc()
                    self._error(500, str(e))
                return
        self._error(404, f"Ruta desconocida: {url.path}")

    # -------------------------------------------------- verbos
    def do_GET(self):
        path = urllib.parse.urlparse(self.path).path
        if path.startswith("/api/"):
            return self._dispatch(GET_ROUTES, None)
        if path in ("/", "/index.html"):
            path = "/index.html"
        f = (STATIC / path.lstrip("/")).resolve()
        if STATIC.resolve() not in f.parents or not f.is_file():
            return self._error(404, "No encontrado")
        ctype = mimetypes.guess_type(f.name)[0] or "application/octet-stream"
        if ctype.startswith("text/") or ctype.endswith("javascript"):
            ctype += "; charset=utf-8"
        self._send(200, f.read_bytes(), ctype)

    def do_POST(self):
        path = urllib.parse.urlparse(self.path).path
        try:
            raw = self._read_body()
        except ApiError as e:
            return self._error(e.status, str(e))
        if path == "/api/cbc/upload":
            try:
                name = urllib.parse.unquote(self.headers.get("X-Filename", "") or "")
                return self._send(200, api_cbc_upload(None, raw, name))
            except ApiError as e:
                return self._error(e.status, str(e))
        if path == "/api/build":
            try:
                deck = json.loads(raw or b"{}")
                data = pptx_builder.build_presentation(deck)
            except (pptx_builder.BuildError, bcch.TcnError, RuntimeError, KeyError, ValueError) as e:
                traceback.print_exc()
                return self._error(400, str(e))
            fname = _safe_name(deck.get("file_name") or "Presentacion Valtin")
            if not fname.lower().endswith(".pptx"):
                fname += ".pptx"
            disp = f"attachment; filename=\"presentacion.pptx\"; filename*=UTF-8''{urllib.parse.quote(fname)}"
            return self._send(200, data,
                              "application/vnd.openxmlformats-officedocument.presentationml.presentation",
                              {"Content-Disposition": disp})
        try:
            body = json.loads(raw or b"{}")
        except ValueError:
            return self._error(400, "JSON inválido.")
        self._dispatch(POST_ROUTES, body)

    def do_DELETE(self):
        self._dispatch(DELETE_ROUTES, None)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--port", type=int, default=8050)
    ap.add_argument("--no-browser", action="store_true")
    args = ap.parse_args()
    if not store.vintages():
        print("No hay datos cargados todavía: corre primero  python3 dashboard/seed.py")
    srv = ThreadingHTTPServer(("127.0.0.1", args.port), Handler)
    url = f"http://127.0.0.1:{args.port}/"
    print(f"Dashboard Valtin en {url}  (Ctrl+C para cerrar)")
    if not args.no_browser:
        threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()
