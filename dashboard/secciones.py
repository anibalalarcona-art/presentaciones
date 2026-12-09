"""
Láminas agrupadas: conjuntos de gráficos que van juntos en una lámina, con la
disposición exacta de las presentaciones de referencia, para agregarlos de una
vez desde el dashboard (lámina por lámina o la sección completa).

Cada lámina:
  nombre    texto del botón
  title     título de la lámina
  nota      nota al pie antes de las fuentes (las fuentes salen de los gráficos)
  items     gráficos [chart_id, {parámetros}] en orden
  boxes     posición de cada gráfico (x, y, ancho, alto en EMU), tomada del deck
  pictures  elementos fijos (p.ej. la leyenda compartida de las proyecciones,
            que se dibuja nativa según LEYENDAS)

Tipo de cambio: "referencias/Laminas 13112026.pptx", láminas 3 a 9.
"""

# Proyecciones: 5 gráficos en fila (grupo "Lámina 1" del deck: x0=135359, y=1335066)
_X0, _Y_FX, _W_FX, _H_FX = 135_359, 1_335_066, 2_347_163, 3_712_786
_PASO = 2_363_337
FILA_5 = [[_X0 + i * _PASO, _Y_FX, _W_FX, _H_FX] for i in range(5)]
LEYENDA_FX = {"media": "leyenda_fx", "box": [1_914_134, 5_047_852, 8_363_732, 402_533], "name": "Leyenda proyecciones"}
# La leyenda compartida se dibuja con líneas y texto nativos (nítida y editable),
# con el estilo de las series del gráfico (plantilla fx_proyeccion), en vez de la
# imagen de 748 px del deck original, que se veía borrosa a ese tamaño.
LEYENDAS = {
    "leyenda_fx": [
        {"texto": "Forward 1 mes", "color": "FF0000", "dash": "sysDash"},
        {"texto": "Forward actual", "color": "002060", "dash": "sysDash"},
        {"texto": "Bloomberg 1 mes", "color": "FF0000", "dash": "solid"},
        {"texto": "Bloomberg actual", "color": "002060", "dash": "solid"},
    ],
}

# Paridades: grilla 2x2 (grupo "Grupo 22": x0=1204621, y0=998372)
_GX, _GY = 1_204_621, 998_372
PARIDADES_4 = [
    [_GX + 27_213, _GY, 4_369_480, 2_520_000],                    # Desarrollados (arriba izq.)
    [_GX + 4_621_478, _GY, 4_323_711, 2_520_000],                 # Otros desarrollados (arriba der.)
    [_GX, _GY + 2_653_391, 4_369_480, 2_520_000],                 # Latam (abajo izq.)
    [_GX + 4_607_873, _GY + 2_653_395, 4_323_711, 2_520_000],     # Asia (abajo der.)
]
TABLA = [[1_206_260, 1_058_230, 8_943_550, 4_919_877]]
TCR = [[2_496_000, 1_269_000, 7_200_000, 4_320_000]]

TITULO_FX = "Proyecciones de Tipo de Cambio y precios forward"


def _fx(monedas):
    # la sección va con los 4 trimestres (como las láminas originales); el gráfico
    # suelto sigue ofreciendo también los años
    return [["fx_proyeccion", {"moneda": m, "horizontes": "trimestrales"}] for m in monedas]


SECCIONES = [
    {
        "id": "tipo_de_cambio",
        "tema": "Tipo de cambio",
        "nombre": "Sección tipo de cambio",
        "laminas": [
            {"id": "fx_latam", "nombre": "Proyecciones Latam (5)", "title": TITULO_FX,
             "nota": "*Aumento indica depreciación.",
             "items": _fx(["USDCLP", "USDBRL", "USDCOP", "USDMXN", "USDARS"]),
             "boxes": FILA_5, "pictures": [LEYENDA_FX]},
            {"id": "fx_desarrollados", "nombre": "Proyecciones desarrollados y Asia (5)", "title": TITULO_FX,
             "nota": "*Aumento indica apreciación. Para Yuan y Yen, aumento indica depreciación.",
             "items": _fx(["EURUSD", "GBPUSD", "DXY", "USDCNY", "USDJPY"]),
             "boxes": FILA_5, "pictures": [LEYENDA_FX]},
            {"id": "fx_otros", "nombre": "Proyecciones otros (5)", "title": TITULO_FX,
             "nota": "*Aumento indica depreciación.",
             "items": _fx(["USDKRW", "USDCAD", "USDSEK", "USDDKK", "USDNOK"]),
             "boxes": FILA_5, "pictures": [LEYENDA_FX]},
            {"id": "paridades", "nombre": "Paridades por región (4)", "title": "Tipos de Cambio",
             "nota": "*Aumento indica apreciación. Para Otros desarrollados, Latam y Asia, aumento indica depreciación.",
             "items": [["paridades", {"region": r}] for r in ("desarrollados", "otros", "latam", "asia")],
             "boxes": PARIDADES_4},
            {"id": "tabla_tc", "nombre": "Tabla de tipos de cambio", "title": "Tipos de Cambio",
             "items": [["tabla_tipos_cambio", {}]], "boxes": TABLA},
            {"id": "tcr_5", "nombre": "TCR y promedio 5 años", "title": "TCR estimado y promedio 5 años",
             "items": [["tcr", {"promedio": "5"}]], "boxes": TCR},
            {"id": "tcr_10", "nombre": "TCR y promedio 10 años", "title": "TCR estimado y promedio 10 años",
             "items": [["tcr", {"promedio": "10"}]], "boxes": TCR},
        ],
    },
]
