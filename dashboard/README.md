# Dashboard Valtin

Catálogo de gráficos construidos desde fuentes oficiales (Banco Central, INE,
BIS, ENAP, CBC) y datos de Bloomberg, organizados por **temas**, para armar
presentaciones Valtin con gráficos **nativos** de PowerPoint: cada gráfico trae
su planilla Excel embebida (clic derecho > "Editar datos" funciona en cualquier
computador, sin vínculos a archivos de red).

Cómo se calcula cada gráfico: **[METODOLOGIA.md](METODOLOGIA.md)**.

## Dónde se usa

- **En Claude** (artefacto publicado): la página `artifact/dist/index.html`.
- **En el Mac**: doble clic en `Abrir dashboard.command` abre la misma página
  (`artifact/dist/local.html`) en el navegador. Necesita internet para cargar
  las librerías de gráficos.

En la página:

- **Temas**: los gráficos se agrupan por tema. El selector "Tema" de cada
  tarjeta lo mueve a otro tema o a uno nuevo. La organización queda guardada
  en la página (en Claude, para todos sus usuarios).
- **Selectores** de cada tarjeta: cambian período, moneda, región, base,
  etc.
- **+ Presentación**: agrega el gráfico al panel derecho.
  - "Gráficos por lámina" (1 a 4) define cómo se agrupan, y "Reorganizar"
    reparte de nuevo todo lo agregado.
  - En cada lámina se editan el título, el subtítulo, el mensaje clave (el
    círculo azul) y la fuente. En cada gráfico, su título y subtítulo.
- **Generar PowerPoint**: descarga el `.pptx`. "Guardar" deja la selección
  como presentación reutilizable.

## Actualizar los datos

```bash
python3 dashboard/update.py
```

Consulta todas las fuentes públicas y completa los combustibles con el
informe de ENAP de la semana. Luego recalcula todos los gráficos y deja la
página lista para republicar. Si una fuente falla, se avisa y las demás
siguen.

Requiere credenciales del BCCh: variables `BCCH_USER` / `BCCH_PASS`, o
`dashboard/config.local.json` (no se sube al repositorio). El JSON tiene esta
forma:

```json
{"bcch_user": "...", "bcch_pass": "..."}
```

Para ENAP también se necesita el OCR `tesseract-ocr` con idioma español
(`tesseract-ocr-spa`).

Hay dos fuentes que se cargan a mano:

- **Datos de Bloomberg**: los Excel de trabajo, con las mismas hojas de
  siempre ("Oil", "Gráfico fwr", "Resumen", "Hormuz", "PIB 2027",
  "Combustibles"). Se cargan así:

  ```bash
  python3 dashboard/update.py --excel "Gráficos 13112026.xlsx"
  ```

- **Catastro CBC nuevo**:

  ```bash
  python3 dashboard/cargar_cbc.py EIQ_4T2026.pdf
  ```

  Avisa si a algún proyecto del top le faltan datos: se completan en
  `data/cbc/proyectos_meta.json`.

## Gráficos

| Tema | Gráfico | Fuente | Actualización |
|---|---|---|---|
| Actividad y proyecciones | Proyecciones de PIB por institución | EEE (BCCh); Bloomberg, FMI, IPoM | EEE automática; resto, Excel |
| Mercado laboral | Creación de empleo formal / informal | INE | automática |
| Finanzas públicas | Balance acumulado en el año (abanico 2014-19) | BCCh | automática |
| Finanzas públicas | Crecimiento real del gasto | BCCh | automática |
| Finanzas públicas | Ingresos y gastos (% PIB, 12 m) | BCCh | automática |
| Finanzas públicas | Balance efectivo (% PIB, 12 m) | BCCh | automática |
| Inflación | IPC efectivo y forwards | INE/BCCh; Bloomberg | IPC automático; forwards, Excel |
| Inflación | Tabla de forwards | Bloomberg | Excel |
| Tipo de cambio | Proyecciones y forwards por moneda | Bloomberg | Excel |
| Tipo de cambio | Paridades por región | BCCh | automática |
| Tipo de cambio | Tabla de variaciones | BCCh | automática |
| Tipo de cambio | TCR vs. promedio 5/10 años | BIS + BCCh | automática |
| Energía y commodities | Precio mayorista de combustibles | ENAP | semanal (automática si no falta una semana) |
| Energía y commodities | Brent y futuros | BCCh; Bloomberg | Brent automático; futuros, Excel |
| Energía y commodities | Buques en Ormuz | Bloomberg | Excel |
| Inversión (CBC) | 4 gráficos del catastro | CBC + BCCh | PDF trimestral |

## Piezas

- `update.py`: actualiza todo (fuentes → cálculo → página).
- `charts/`: el catálogo (`__init__.py`: temas, parámetros) y el cálculo de
  cada gráfico, por tema.
- `sources/`: los lectores de fuentes.
  - `series.py`: BCCh, INE y BIS, con caché en `data/series/`.
  - `enap.py`: informe semanal con OCR.
  - `cbc_pdf.py` y `cbc_history.py`: catastro CBC.
  - `bcch.py`: credenciales y dólar observado.
- `importar_excel.py` y `manual.py`: datos de Bloomberg y supuestos
  (`data/manual/`).
- `make_templates.py`: extrae y normaliza el formato Valtin de cada gráfico
  desde los decks de `referencias/`, y lo guarda en `templates/`.
- `style.py`: fuente (Times New Roman), escala de tamaños y geometría de las
  láminas.
- `export_artifact.py` y `build_artifact.py`: calculan todas las variantes y
  arman la página en un solo archivo (`artifact/dist/`).
- `artifact/`: la página.
  - `index.html` y `app.js`: la interfaz.
  - `pptx.js`: el generador de PowerPoint en el navegador.

Para agregar un gráfico, ver el final de METODOLOGIA.md.
