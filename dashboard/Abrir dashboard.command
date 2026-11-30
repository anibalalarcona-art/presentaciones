#!/bin/bash
# Doble clic en macOS: abre el dashboard (la misma página publicada en Claude)
# en el navegador (necesita internet para las librerías de gráficos). Genera el PowerPoint igual que en Claude.
cd "$(dirname "$0")" || exit 1
open "artifact/dist/local.html"
