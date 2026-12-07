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
    # un gráfico solo NO ocupa todo el marco: como en las láminas originales
    # (Laminas 09-10, 11-11 y 13-11-2026: 7,2-7,8 M de ancho x 3,6-3,8 M de
    # alto, centrado en la lámina), mediana de esas láminas
    "uno": {"ancho": 7_450_000, "alto": 3_750_000},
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
    repartidas parejo en el área de contenido. 1 gráfico: el tamaño de las
    láminas originales, centrado en la lámina y en el alto disponible."""
    f, gap = LAYOUT["frame"], LAYOUT["gap"]
    left, w, h = f["left"], f["right"] - f["left"], f["bottom"] - top
    if n == 1:
        cw, ch = min(LAYOUT["uno"]["ancho"], w), min(LAYOUT["uno"]["alto"], h)
        x = min(max(LAYOUT["slide"][0] // 2 - cw // 2, left), f["right"] - cw)
        return [(x, top + (h - ch) // 2, cw, ch)]
    if n in (2, 3):
        cw = (w - (n - 1) * gap) // n
        return [(left + i * (cw + gap), top, cw, h) for i in range(n)]
    if n == 4:
        cw, ch = (w - gap) // 2, (h - gap) // 2
        return [(left + (i % 2) * (cw + gap), top + (i // 2) * (ch + gap), cw, ch) for i in range(4)]
    if n in (5, 6):  # grilla de 3 x 2
        cw, ch = (w - 2 * gap) // 3, (h - gap) // 2
        return [(left + (i % 3) * (cw + gap), top + (i // 3) * (ch + gap), cw, ch) for i in range(n)]
    raise ValueError("Una lámina admite entre 1 y 6 gráficos.")


# Reporte de Inflación (carta vertical, 7,5" x 10"): posiciones en EMU tomadas
# del informe de octubre 2026 y de sus layouts. Las usan la vista previa y el
# generador del .pptx (pptx.js), así la paginación es la misma en ambos.
#   A  primera página (layout "Texto + 2 objetos"): resumen con viñetas, dos
#      objetos lado a lado (o uno a lo ancho) y el texto debajo
#   B  páginas siguientes (layout "Texto-img-objetos"): texto a la izquierda,
#      un objeto arriba a la derecha y otro abajo sobre la tarjeta azul
#   C  página con un solo objeto o sólo texto (layout "Texto + objeto")
INFORME = {
    "pagina": [6858000, 9144000],
    # todas las figuras con la misma tipografía (pt): la de la tabla y la Fig. 1
    # del informe original (rótulo "Fig. n: ..." en negrita, ejes y leyenda)
    "grafico": {"sz": 7, "titulo_sz": 7},
    # B2: la página B sin tarjeta ni ícono en el layout (los dibuja la lámina, más abajo, cuando el texto
    # sigue a todo el ancho bajo la columna; make_templates.layout_sin_tarjeta)
    "layouts": {"A": "Texto + 2 objetos", "B": "Texto-img-objetos", "C": "Texto + objeto", "PM": "Texto + img",
                "B2": "Texto-img-objetos sin tarjeta"},
    "fondos": {"A": "fondo_1", "B": "fondo_4", "C": "fondo_2", "PM": "fondo_6", "B2": "fondo_7"},
    "A": {
        # caja del título más ancha que la del layout (3.423.491) y sin ajuste de línea, para que
        # "Reporte Inflación Noviembre 2026" (o Septiembre) quede en una línea; termina antes del logo (~5,5 M)
        "titulo": [686496, 321407, 4650000, 465106],
        "resumen": [575402, 786513, 5756293, 1756954],
        "objetos": [[575402, 3144545, 2780255, 2701008], [3502344, 3144545, 2780253, 2701008]],
        "objeto_ancho": [575402, 3144545, 5707197, 2701008],
        "texto": [575402, 5861785, 5707197, 2646948],
        "texto_sin_objetos": [575402, 3144545, 5707197, 5364188],
    },
    "B": {
        "titulo": [654369, 323206, 4514398, 421213],
        "texto": [614612, 847725, 2814388, 3425894],
        "objetos": [[3522663, 1154113, 2738437, 3119437], [654050, 5403850, 5495925, 2690813]],
        "tarjeta": 1,  # el segundo objeto va sobre la tarjeta azul del layout
        # tarjeta azul (rectángulo redondeado) e ícono ▶ del layout: se desplazan juntos con la figura de abajo
        "tarjeta_caja": [385011, 4920401, 6001502, 3549831],
        "icono": [553067, 4397722, 559496, 484179],
        "fig_min": 0.55,  # la figura de abajo puede achicarse hasta 55% de su alto
        "fig_margen_sup": 250000,  # margen mínimo entre el borde superior de la tarjeta y la figura
        "tarjeta_color": "6699FF", "tarjeta_radio": 7448,  # relleno y "adj" del rectángulo redondeado (layout)
    },
    "C": {
        "titulo": [702494, 294331, 4658777, 421213],
        "texto": [575402, 847725, 5707197, 4100000],
        "objetos": [[575402, 5100000, 5707197, 3300000]],
        "texto_sin_objetos": [575402, 847725, 5707197, 7700000],
    },
    # última página, "Política Monetaria" (layout "Texto + img" del informe original): título
    # "Política Monetaria" (14 pt, centrado en su caja), texto en la columna izquierda y la
    # foto del Banco Central a la derecha (recortada 32,287% a cada lado, como en el original).
    # Si la sección lleva gráficos, van en el lugar de la foto (hasta 2, uno bajo el otro).
    "PM": {
        "titulo": [612441, 837398, 2071824, 1636295],
        "titulo_texto": ["Política ", "Monetaria"],
        # en el original el recuadro mide 5.793.317 de alto, pero su texto lo sobrepasa
        # (llega a ~7,95 M EMU): se alarga hasta 8,4 M (sobre el pie de página, 8,73 M)
        # para que el mismo texto quepa y se mida sin aviso
        "texto": [612441, 2032000, 2071823, 6368000],
        "imagen": [2993457, 1694046, 3252101, 6120690],
        "recorte": {"l": 32287, "r": 32287},
        "objetos": [[[2993457, 2032000, 3252101, 3000000]],
                    [[2993457, 1694046, 3252101, 2960000], [2993457, 4854736, 3252101, 2960000]]],
    },
    # texto del cuerpo: Inter 9,5 pt, interlineado 90 %, 7,5 pt antes de cada párrafo
    "texto": {"sz": 950, "espacio_antes": 750, "interlineado": 0.9, "margen": [91440, 45720]},
    "titulo": {"negrita": "Reporte ", "color": "06269B", "sz_A": 1600},
    "colores": {"texto_grafico": "2B587A", "texto_tarjeta": "E8EDF2", "grilla_clara": "C9D3DF",
                # fondo de la página y de la tarjeta azul (layouts del informe): el Excel de
                # gráficos rellena con ellos el área de los gráficos, que en el informe es transparente
                "fondo_pagina": "E8EDF2", "fondo_tarjeta": "6699FF"},
}


def as_dict():
    return {"font": FONT, "sizes": SIZES, "layout": LAYOUT, "informe": INFORME}
