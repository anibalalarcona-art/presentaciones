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

- **Pestañas a la izquierda**: Fiscal, Tipo de cambio, Inflación, Informe
  de Inflación, Internacionales, Empleo, Inversión y Actividad.
  - "Mover a pestaña" lleva un gráfico a otra pestaña o a una nueva; también
    se pueden crear pestañas con "Nuevo tema".
  - La organización queda guardada en la página (en Claude, para todos sus
    usuarios).
- **Selectores** de cada tarjeta: cambian período, moneda, región, base,
  etc.
- **Botones de cada gráfico**: "Agregar" lo pone en la lámina activa
  (marcada en azul en el panel) si tiene espacio; "+ Nueva lámina" lo pone
  en una lámina nueva. Un clic en una lámina la deja activa.
- **Gráficos por lámina**: cada lámina tiene sus botones 1 a 6. Si se baja
  la cantidad, lo que sobra pasa a láminas nuevas. Arriba se elige la
  cantidad para las láminas nuevas, y "Reorganizar" reparte todo de nuevo.
- **Láminas agrupadas** (pestaña Tipo de cambio): las 7 láminas de la
  presentación de tipo de cambio con su disposición original (`secciones.py`):
  - proyecciones en 3 láminas de 5 monedas con la leyenda compartida;
  - paridades 2×2;
  - tabla de tipos de cambio;
  - TCR a 5 y 10 años.

  Se agregan de a una o la sección completa, después de la lámina activa. Si
  se cambia la cantidad de gráficos de una de esas láminas, vuelve a la
  disposición automática.
- **Tres vistas** (arriba): "Gráficos" (catálogo y panel lateral),
  "Presentación Valtin" e "Informe de Inflación". Las dos últimas muestran la
  vista previa de cada documento en grande, con sus botones de generar y
  vaciar.
- **Vista previa**: cada lámina se ve como saldrá en PowerPoint (fondo
  Valtin, títulos, fuente y gráficos en su posición real), en alta
  resolución:
  - textos, tablas y fondo se escalan con `zoom`, que los vuelve a dibujar
    al tamaño final (con `transform`, Safari los agrandaba borrosos);
  - los gráficos van en una capa aparte, del tamaño real en pantalla, y se
    pintan a la densidad de la pantalla por la escala (mín. 2×, también en
    las tarjetas). Si cambia el tamaño, se vuelven a pintar;
  - al pasar el mouse se ven las cifras, también en las vistas previas;
  - las páginas del informe se muestran de a una, hasta 920 px de ancho;
  - los fondos son PNG de las plantillas (`render_fondos.py`: 4800 px de
    ancho la lámina, 400 ppp el informe).
- Los gráficos de la presentación llevan **fondo blanco** propio, así el
  fondo de la lámina no se ve detrás de los gráficos chicos (p.ej. las
  proyecciones de tipo de cambio).
- En cada lámina se editan el título, el subtítulo, el mensaje clave (el
  círculo azul) y la fuente; en cada gráfico, su título y subtítulo.
- **Descargar Excel de gráficos** (presentación e informe): un `.xlsx` con
  los mismos gráficos del documento, en formato nativo de Excel:
  - presentación: una hoja por lámina, con los gráficos en la misma posición
    y tamaño que en la lámina (también la leyenda compartida de las
    proyecciones de tipo de cambio);
  - informe: una hoja por figura o tabla ("Fig. 1", "Tabla 1"), con el fondo
    de la página (o el azul de la tarjeta) en el área del gráfico, que en el
    informe es transparente;
  - el XML de cada gráfico es el mismo del PowerPoint (formato, colores,
    fuentes, ejes y tamaño idénticos); sus series apuntan a los datos, como
    valores, que van en la misma hoja debajo del dibujo;
  - las tablas van como celdas con el formato de la tabla (anchos, altos,
    rellenos, bordes, fuentes, celdas combinadas) y los números como números;
  - el área de impresión es el dibujo (o la tabla), en una página horizontal.
- **Generar PowerPoint**: descarga el `.pptx`. "Guardar" deja la selección
  como presentación reutilizable. "Vaciar presentación" quita todas las láminas (pide
  confirmación).
- **Informe de Inflación** (formato de `referencias/Informe IPC octubre
  2026.pptx`, vertical):
  - "+ Informe" en cualquier gráfico lo agrega al informe; el selector del
    panel lateral cambia entre "Presentación" e "Informe".
  - Cada gráfico trae un **párrafo propuesto**, redactado con el estilo del
    informe y a la vista en su bloque. **Un botón** lo incorpora al texto o
    lo quita ("Incorporar párrafo" / "Quitar párrafo"); con él va su viñeta
    en el resumen de la página 1, salvo que se desmarque "Incluir también su
    viñeta". "Editar texto" permite cambiar párrafo y viñeta, y "Restaurar
    propuesta" vuelve al original.
  - En la vista "Informe de Inflación" los párrafos propuestos quedan en una
    columna al lado de las páginas, que se actualizan al incorporar, quitar
    o editar.
  - "+ Párrafo sin gráfico" agrega texto libre.
  - Las figuras y tablas se numeran solas ("Fig. 1:", "Tabla 1:") y el
    texto las cita como "(Figura N)".
  - Las páginas se arman solas con los tres diseños del informe: la
    portada con resumen y dos objetos, texto con objetos y tarjeta azul, y
    texto con objeto.
  - "Generar informe" descarga el `.pptx`; "Vaciar informe" quita gráficos
    y textos.
- **Tipografía**: la original de las láminas Valtin (Verdana en los textos,
  Arial en los gráficos, la propia de cada tabla). `style.FONT` permite
  imponer otra.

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

- **Datos de Bloomberg**: la planilla única
  `bloomberg/Datos Bloomberg - Dashboard Valtin.xlsx` (la genera
  `bloomberg_excel.py`). Trae solo datos de Bloomberg para la presentación
  base, con dos pestañas de guía: "Instrucciones" (prioridad de cada pestaña
  —mínimo: monedas y Ormuz—, cómo se actualiza y la fuente alternativa que
  usa el dashboard si no se refresca) y "Tickers" (lista de todos los
  tickers). Una pestaña por gráfico:
  - Brent y Ormuz con las mismas fórmulas BDH/BDP de los Excel de trabajo;
  - IPC forwards para pegar (opcional) y PIB consenso: el consenso ECFC
    (`ECGDCL <aa> Index`, BDH mensual) se carga solo; FMI e IPoM a mano;
  - MINF, CO y CL: la historia diaria de las curvas de forwards de IPC y de
    futuros de Brent y WTI (fórmulas BDH), para comparar con la curva de
    hace 1, 3, 6 o 12 meses o de inicio de año;
  - FX diario: el cierre diario de las 15 monedas y el DXY, igual que la
    hoja "Gráficos" de los Excel de trabajo. Alimenta las paridades, la tabla
    de tipos de cambio y los meses estimados del TCR; después de la última
    fecha de Bloomberg se encadena con la variación diaria del BCCh;
  - una pestaña por moneda para pegar la exportación de FXFC (la nueva,
    debajo de la última).

  Además trae los gráficos de la presentación que salen de Bloomberg, en
  pestañas verdes "G. ..." (las genera `bloomberg_graficos.py`): paridades
  por región, tabla de tipos de cambio, las 15 proyecciones de tipo de
  cambio, Brent y WTI con futuros, Ormuz, IPC efectivo y futuros con la
  tabla de forwards y PIB del próximo año. Son gráficos nativos de Excel con
  el formato de las plantillas originales, calculados con fórmulas sobre las
  pestañas de datos, así que se actualizan solos al hacer Refresh (o al pegar
  una exportación FXFC). El importador no lee esas pestañas.

  La proyección propia del IPC y los bienes sensibles del Informe de
  Inflación (no son de Bloomberg) se cargan desde el Excel de figuras (hojas
  "Tabla 1" y "Fig. 2") o desde cualquier Excel con pestañas "Proyección IPC"
  y "Bienes sensibles".

  Se refresca en un PC con Bloomberg, se guarda y se carga así:

  ```bash
  python3 dashboard/update.py --excel "Datos Bloomberg - Dashboard Valtin.xlsx"
  ```

  También se siguen leyendo los Excel de trabajo antiguos (hojas "Oil",
  "Gráfico fwr", "Resumen", "Hormuz", "Gráficos", "PIB 2027", "Combustibles"
  y las hojas por moneda) y el Excel de figuras del informe ("Tabla 1",
  "Fig. 2", "Fig. 3", "Gasolinas"). Para leer sólo algunas hojas (p.ej. las
  que Bloomberg actualiza solas y no las pegadas a mano, que pueden estar
  viejas):

  ```bash
  python3 dashboard/importar_excel.py --hojas "Hormuz,Gráficos" Gráficos.xlsx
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
| Mercado laboral | Creación de empleo formal / informal (nueva medición de informalidad) | INE (Excel de informalidad) | automática |
| Finanzas públicas | Balance acumulado en el año (abanico 2014-19) | BCCh | automática |
| Finanzas públicas | Crecimiento real del gasto | BCCh | automática |
| Finanzas públicas | Ingresos y gastos (% PIB, 12 m) | BCCh | automática |
| Finanzas públicas | Balance efectivo (% PIB, 12 m) | BCCh | automática |
| Informe de Inflación | Tabla 1: incidencias por división (efectivo y proyectado) | INE/BCCh; proyección propia | efectivo automático; proyección, Excel |
| Informe de Inflación | Fig. 1: IPC total e incidencias | INE/BCCh | automática |
| Informe de Inflación | Fig. 2: bienes sensibles a descuentos masivos | propio | Excel |
| Informe de Inflación | IPC efectivo y forwards | INE/BCCh; Bloomberg | IPC automático; forwards, Excel |
| Informe de Inflación | Precio mayorista de combustibles | ENAP | semanal (automática si no falta una semana) |
| Inflación | Tabla de forwards | Bloomberg | Excel |
| Tipo de cambio | Proyecciones y forwards por moneda | Bloomberg; peso chileno sin Bloomberg: BCCh (swaps, EEE) y FRED | Excel; peso chileno, automática |
| Tipo de cambio | Paridades por región | Bloomberg; BCCh | Excel; días posteriores, automática |
| Tipo de cambio | Tabla de variaciones | Bloomberg; BCCh | Excel; días posteriores, automática |
| Tipo de cambio | TCR vs. promedio 5/10 años | BIS + Bloomberg/BCCh | automática |
| Energía y commodities | Brent y futuros | Bloomberg; Yahoo Finance (NYMEX); BCCh | Excel; sin Bloomberg, automática |
| Energía y commodities | WTI y futuros | BCCh; Bloomberg; Yahoo Finance (NYMEX) | WTI automático; futuros, Excel o, sin Bloomberg, automática |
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
- `render_fondos.py`: renderiza (LibreOffice) los fondos en alta resolución
  de las vistas previas; sólo hace falta si cambian las plantillas.
- `charts/redaccion.py`: los párrafos y viñetas propuestos de cada gráfico.
- `style.py`: escala de tamaños y geometría de las láminas y de las páginas
  del informe.
- `export_artifact.py` y `build_artifact.py`: calculan todas las variantes y
  arman la página en un solo archivo (`artifact/dist/`).
- `artifact/`: la página.
  - `index.html` y `app.js`: la interfaz.
  - `pptx.js`: el generador de PowerPoint en el navegador (presentación e
    informe).

Para agregar un gráfico, ver el final de METODOLOGIA.md.
