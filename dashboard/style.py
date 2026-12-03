"""
Estilo de las presentaciones: fuente, escala de tamaños y geometría de la
lámina "1 Columna". Única fuente de verdad para los dos constructores
(artifact/pptx.js, que lo recibe dentro de bundle.json) y
para la normalización de plantillas de make_templates.py.
"""

# None = se respeta la tipografía original de cada plantilla (Verdana en los
# textos de la lámina, Arial en los gráficos, la de cada tabla). Poner un
# nombre ("Arial", ...) la impone en todo.
FONT = None

# Tamaños en centésimas de punto (como en el XML de Office): una escala corta
# para que todas las láminas y gráficos se vean homogéneos.
SIZES = {
    "slide_title": 2000,     # título de la lámina
    "slide_subtitle": 1400,  # subtítulo bajo el título
    "key_message": 1400,     # texto dentro del círculo azul
    "source": 1000,          # nota de fuente al pie
    "chart_title": 1200,     # título del gráfico (negrita)
    "chart_subtitle": 1000,  # unidad / subtítulo del gráfico
    "chart_text": 1000,      # ejes, leyenda, rótulos de datos
    "table": 1000,           # tablas
}

# Geometría (EMU) de la lámina "1 Columna": el área de contenido va alineada
# con los marcadores de texto del layout (subtítulo, cuerpo y fuente), entre
# la flecha de la izquierda y la franja azul de la derecha.
LAYOUT = {
    "frame": {"left": 378_840, "right": 10_066_070, "top": 1_503_914, "bottom": 6_198_669},
    "subtitle_shift": 450_000,  # si hay subtítulo, el contenido baja
    "gap": 250_000,             # separación entre gráficos
    "table_min_row": 190_000,   # alto mínimo de fila al compactar una tabla (una línea de 10 pt)
    "max_por_lamina": 6,
    # cajas de texto del layout "1 Columna" (x, y, ancho, alto), para la vista previa
    "textos": {
        "title": [1_925_053, 0, 8_729_720, 1_194_296],
        "subtitle": [378_840, 1_503_914, 9_687_230, 402_534],
        "key_message": [10_654_773, 2_705_323, 1_465_385, 1_629_655],
        "source": [378_840, 6_277_520, 9_687_230, 402_534],
    },
    "slide": [12_192_000, 6_858_000],
}


def boxes(n, top):
    """Cajas (x, y, ancho, alto) para n gráficos, del mismo tamaño y
    repartidas parejo en el área de contenido; 1 gráfico la ocupa entera."""
    f, gap = LAYOUT["frame"], LAYOUT["gap"]
    left, w, h = f["left"], f["right"] - f["left"], f["bottom"] - top
    if n in (1, 2, 3):
        cw = (w - (n - 1) * gap) // n
        return [(left + i * (cw + gap), top, cw, h) for i in range(n)]
    if n == 4:
        cw, ch = (w - gap) // 2, (h - gap) // 2
        return [(left + (i % 2) * (cw + gap), top + (i // 2) * (ch + gap), cw, ch) for i in range(4)]
    if n in (5, 6):  # grilla de 3 x 2
        cw, ch = (w - 2 * gap) // 3, (h - gap) // 2
        return [(left + (i % 3) * (cw + gap), top + (i // 3) * (ch + gap), cw, ch) for i in range(n)]
    raise ValueError("Una lámina admite entre 1 y 6 gráficos.")


def as_dict():
    return {"font": FONT, "sizes": SIZES, "layout": LAYOUT}
