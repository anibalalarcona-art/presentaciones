#!/bin/bash
# Doble clic en macOS: prepara el entorno la primera vez y abre el dashboard.
cd "$(dirname "$0")" || exit 1
if [ ! -d .venv ]; then
  echo "Preparando el entorno (sólo la primera vez)…"
  python3 -m venv .venv || { echo "No encontré python3. Instálalo desde python.org"; read -r; exit 1; }
  ./.venv/bin/pip install --quiet --upgrade pip
  ./.venv/bin/pip install --quiet -r requirements.txt || { echo "Falló la instalación de dependencias."; read -r; exit 1; }
fi
exec ./.venv/bin/python app.py "$@"
