# Dashboard Valtin

Catálogo de gráficos en vivo construidos desde fuentes oficiales, que se
actualizan uno a uno y se combinan en presentaciones Valtin con gráficos
**nativos** de PowerPoint (con su planilla Excel embebida: clic derecho >
"Editar datos" funciona en cualquier computador, sin vínculos a archivos de red).

## Abrirlo

En macOS: doble clic en **`Abrir dashboard.command`** (la primera vez crea un
entorno de Python e instala las dependencias; después abre directo). Se abre
`http://127.0.0.1:8050` en el navegador. Cerrar la ventana de Terminal lo apaga.

Manual (cualquier sistema):

```bash
pip install -r dashboard/requirements.txt
python3 dashboard/app.py
```

Para actualizar el dólar observado del Banco Central se necesitan las
credenciales de la Base de Datos Estadísticos: variables de entorno
`BCCH_USER` / `BCCH_PASS`, o un archivo `dashboard/config.local.json` (no se
sube al repositorio):

```json
{"bcch_user": "tu_usuario", "bcch_pass": "tu_clave"}
```

Sin credenciales el dashboard funciona igual con los tipos de cambio ya
guardados; sólo falla el botón "Actualizar" de los gráficos que consultan el BCCh.

## Versión en Claude (artefacto)

El mismo dashboard está publicado como artefacto en claude.ai (carpeta
`artifact/`): gráficos en vivo, armado de láminas y descarga del `.pptx`, todo
en el navegador. No consulta fuentes por sí solo; para actualizarlo:

```bash
python3 dashboard/export_artifact.py --refresh-tcn
```

recalcula todas las combinaciones de parámetros en `artifact/bundle.json`
(con las plantillas Valtin adentro) y arma `artifact/dist/index.html`, la
página en UN SOLO ARCHIVO (código y datos incrustados), que es lo que se
publica: con archivos de apoyo aparte, Safari 17 no abre el artefacto.
`artifact/pptx.js` es el port a JavaScript de `pptx_builder.py`: produce los
mismos gráficos (XML y planilla embebida) que la versión Python. Las
presentaciones guardadas viven en la base de datos del artefacto.

## Uso

- **Tarjetas**: cada gráfico se dibuja con sus datos actuales. "Actualizar"
  vuelve a consultar sus fuentes; los selectores de abajo cambian sus
  parámetros (p.ej. el trimestre o la base cambiaria).
- **+ Presentación**: lo agrega a la presentación del panel derecho. "Gráficos
  por lámina" (1 a 4) define cómo se agrupan; "Reorganizar" reparte de nuevo
  todo lo agregado. Cada lámina permite editar título, subtítulo, mensaje clave
  (el texto dentro del círculo azul) y la nota de fuente; cada gráfico, su
  título y subtítulo. Lo que se deja en blanco usa el texto por defecto
  (se ve en gris).
- **Generar PowerPoint** descarga el `.pptx`. "Guardar" deja la selección
  como plantilla reutilizable (carpeta `presets/`).
- **Cargar catastro CBC (PDF)**: lee un Reporte Trimestral Quinquenio de la
  CBC y actualiza todos los gráficos CBC (agrega el catastro nuevo a la serie
  histórica). Si entra al top 10 un proyecto que no se conocía, el aviso
  amarillo abre **Datos de proyectos** para completar nombre, inversión total,
  tipología, origen y etapa (el PDF no los publica en tabla); se guardan para
  los catastros siguientes.

## Gráficos disponibles

| Gráfico | Datos | Actualización |
|---|---|---|
| Inversión a materializar por sector (revisiones por catastro) | CBC: historial en `1. Actividad.xlsx` (hoja CBC4) + último PDF | al cargar un PDF nuevo |
| Top 10 proyectos del quinquenio | Cuadros 3.x del PDF + datos de proyecto | al cargar un PDF nuevo |
| Inversión del quinquenio por año (mismo trimestre), ajustada por TCN | CBC + dólar observado BCCh | PDF nuevo; "Actualizar" consulta el BCCh |
| Inversión del quinquenio por sector (% del total) | Cuadro 2 del último PDF | al cargar un PDF nuevo |

Ajuste por tipo de cambio: cada catastro se lleva a pesos con el dólar
observado al cierre de **su** trimestre y se vuelve a dólares con el de
referencia: por defecto el del cierre del último catastro (así el último punto
queda en sus dólares originales); con "TCN de hoy" se usa el último disponible.

## Datos (`data/`)

| Archivo | Contenido |
|---|---|
| `cbc/vintages.json` | un registro por catastro (2012-1T en adelante): inversión por sector y año del quinquenio, totales; proyectos si vino de PDF |
| `cbc/proyectos_meta.json` | datos fijos de proyectos (nombre corto, inversión total, tipología, origen, etapa) |
| `tcn.json` | dólar observado ya consultado, por fecha |

Recargar todo desde cero: `python3 dashboard/seed.py` (historial CBC4 +
`EIQ_3T2026.pdf` + tipos de cambio).

## Agregar un gráfico nuevo

1. Armarlo una vez en PowerPoint con el formato Valtin deseado.
2. Registrar en `make_templates.py` de qué deck/lámina/shape sale su formato y
   correr `python3 dashboard/make_templates.py` (congela colores y estilo en
   `templates/charts/`).
3. Escribir su builder (devuelve categorías + series, ver `charts/cbc.py`) y
   su ficha en `charts/__init__.py` (nombre, fuente, parámetros).

## Piezas

- `app.py` — servidor local (sólo biblioteca estándar) y API
- `charts/` — catálogo y builders de cada gráfico
- `sources/` — lectores de fuentes: PDF CBC, historial CBC4, BCCh
- `style.py` — fuente (Times New Roman), escala de tamaños y geometría de las
  láminas; lo usan ambos constructores y `make_templates.py`
- `pptx_builder.py` — arma el .pptx: `add_chart` de python-pptx crea el
  gráfico y su Excel embebido, se reemplaza su XML por la plantilla Valtin
  congelada y `replace_data` escribe las series nuevas sin tocar el formato
- `templates/` — `valtin_base.pptx` (masters/layouts) y formatos de gráficos/tablas
- `static/` — la interfaz (Chart.js incluido en `static/vendor/`, MIT)
