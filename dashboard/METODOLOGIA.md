# Metodología de los gráficos

Cómo se construye cada gráfico del dashboard: de dónde salen los datos, qué
cálculo se hace y contra qué se validó. Es la referencia para mantenerlos y
para reconstruir uno nuevo con el mismo criterio. El código de cada cálculo
está en `charts/<tema>.py`.

Fuentes:

- **Públicas** (se refrescan con `update.py`): Banco Central (SIETE, usuario y
  clave), INE (SDMX, sin clave), BIS (SDMX, sin clave), ENAP (informe semanal,
  OCR) y el catastro CBC (PDF trimestral).
- **Manuales** (Bloomberg y supuestos): se cargan con `importar_excel.py` desde
  los mismos Excel de trabajo (`referencias/Graficos <fecha>.xlsx` muestran el
  formato). Cada importación **se suma** a lo ya guardado, así que el historial
  de curvas (forwards, futuros) se va acumulando.

Validación: cada cálculo se reconstruyó desde la fuente pública y se comparó
con los valores de los Excel de referencia (`referencias/`). Abajo se anota
el resultado.

---

## Finanzas públicas (`charts/fiscal.py`)

Gobierno Central Total, base devengada, millones de $ (BCCh):

| Serie | Código |
|---|---|
| Total de ingresos | `F051.BT02.FLU.C.D.CLP.M` |
| Total gastos | `F051.BT03.FLU.C.D.CLP.M` |
| Gasto corriente (transacciones que afectan el patrimonio neto) | `F051.AT02.FLU.C.D.CLP.M` |
| PIB nominal trimestral (miles de millones $, ×1000) | `F032.PIB.FLU.N.CLP.EP18.Z.Z.0.T` |
| IPC (2023=100), para deflactar | `F074.IPC.IND.Z.2023.C.M` |

Tabla mensual. Desde diciembre de 2026 sigue la metodología de los Informes
de Ejecución mensual de Dipres (antes replicaba la hoja "Balance 2"; ver
abajo):

- **Balance**: D = ingresos − gastos.
- **PIB anual del año del mes (F)**:
  - la suma de sus 4 trimestres, si el BCCh ya los publicó;
  - si no, el PIB nominal estimado en el último Informe de Finanzas Públicas
    (IFP). Hoy es el IFP 3T26: $368.922 miles de millones para 2026 y
    $384.875 para 2027 (`pib_anual_ifp` en `data/manual/supuestos.json`);
  - a falta de ambos, el último año móvil publicado × (1 + 4%).
- **PIB mensual**: G = F / 12.
- **Balance acumulado en el año**: K = suma del balance desde enero / F × 100.
- **12 meses**:
  - N (ingresos) = Σ12 ingresos / Σ12 G × 100
  - O (gastos) = Σ12 gastos / Σ12 G × 100
  - P (balance) = Σ12 balance / Σ12 G × 100

  Así, en octubre el denominador es (2 × PIB 2025 + 10 × PIB 2026) / 12. En
  diciembre coincide con el PIB del año.

La nota de fuente avisa qué años usan PIB estimado. Cuando Dipres publique un
nuevo IFP, hay que actualizar `pib_anual_ifp`.

Gráficos:

- **Ingresos y gastos (% PIB, 12 m)**: N y O.
- **Balance efectivo (% PIB, 12 m)**: P.
- **Balance acumulado en el año (abanico)**: K mes a mes para los 3 últimos
  años, contra el mínimo, el rango (máx − mín) y el promedio de 2014-2019. La
  banda es un área apilada: mínimo transparente + rango gris.
- **Crecimiento real del gasto**: (gasto_t / gasto_t−12) / (IPC_t / IPC_t−12)
  − 1, mes contra el mismo mes del año anterior, para el total, el corriente y
  el de capital. Gasto de capital = total − corriente = inversión +
  transferencias de capital, como lo define Dipres. `F051.BT01`, la
  adquisición *neta* de activos no financieros, descuenta además la venta de
  activos físicos: en octubre de 2026 daba −1,3% en vez de −1,7%.

Cuadre con el Informe de Ejecución de Dipres de octubre 2026 (30-nov-2026),
Gobierno Central total:

| Cifra | Dipres | Dashboard |
|---|---|---|
| Ingresos acumulados ene-oct (MM$) | 67.284.699 | 67.284.699 |
| Gastos acumulados ene-oct (MM$) | 71.108.606 | 71.108.606 |
| Ingresos / gastos / balance acumulado en el año (% PIB) | 18,2 / 19,3 / −1,0 | 18,24 / 19,27 / −1,04 |
| Balance acumulado a oct-25 (% PIB) | −2,3 | −2,33 |
| Ingresos / gastos / balance en 12 meses (% PIB) | 22,0 / 23,5 / −1,5 | 22,02 / 23,51 / −1,49 |
| Balance en 12 meses a dic-25 (% PIB) | −2,8 | −2,80 |
| Gasto total / corriente / de capital (var. real a/a) | 3,8 / 4,7 / −1,7 | 3,77 / 4,74 / −1,68 |

**Meses que el BCCh aún no carga**: se completan con el Informe de Ejecución
de Dipres (`data/manual/fiscal_dipres.json`, por código de serie); el BCCh
manda en cuanto trae el mes. Noviembre 2026 (Dipres, 30-dic-2026; el BCCh
llegaba a octubre): Gobierno Central total, ingresos 6.750.415 y gastos
7.332.470 MM$; gasto corriente = el presupuestario (6.381.134) más el
extrapresupuestario (7.332.470 − 7.332.365 = 105), como en octubre, cuando la
serie del BCCh difería del presupuestario en lo mismo en el total y en el
corriente. Cuadre: balance acumulado −1,19% (Dipres −1,2%), en 12 meses −1,68%
(−1,7%), ingresos acumulados 20,1% del PIB (20,1%), gasto real a/a total /
corriente / capital 15,7 / 15,3 / 18,0 (presupuestario: 15,7 / 15,4 / 18,0).

Diferencia conocida: Dipres dice que el déficit en 12 meses de octubre es 0,3
puntos menor que el de septiembre, lo que implica unos −1,8% en septiembre. Con
el PIB del IFP 3T26, septiembre da −1,73%. Dipres compara con la cifra que
publicó en septiembre, calculada con el PIB del IFP anterior (más bajo). Con
los mismos flujos, el dashboard muestra toda la serie con el último IFP.

Antes (hoja "Balance 2"): G = PIB del trimestre / 3, F = suma de los 4
trimestres que terminan en el del mes, y para trimestres no publicados
trimestre anterior × 1,03 y anual × 1,04. Con esa fórmula octubre daba 22,4 /
23,9 / −1,5 en 12 meses y −1,02 acumulado.

Validación (Excel 11-nov-2026, simulando que el 3T-26 aún no estaba
publicado):

- K: diferencia máxima de 0,004 puntos.
- N/O: hasta 0,15 puntos, por revisiones posteriores del PIB nominal.
- Gasto: el total y el corriente calzan al centésimo; el de capital difiere
  en ~0,1 por revisiones de los datos.

## Mercado laboral (`charts/laboral.py`)

- **Medición**: la oficial de informalidad del INE desde el trimestre
  sep-nov 2026 (publicada el 30-dic-2026): estándares de la OIT de 2023
  (21.ª CIET) y clasificación CISO-18, con serie desde ene-mar 2020. Reemplaza
  a la medición anterior (CISE-93), que el INE sigue publicando sólo como
  referencia y pide no combinar con la nueva; por eso el gráfico usa sólo la
  serie nueva. Con la nueva medición la tasa de ocupación informal baja ~4 pp
  (ASO 2026: 27,0% la publicada y 22,3% la nueva), sobre todo porque los
  asalariados a honorarios pasan a ser contratistas dependientes formales; el
  total de ocupados no cambia.
- **Fuente**: cuadro estadístico del INE "Serie CISO-18: Informalidad laboral y
  tasa de ocupación informal" (`informalidad_ciso_tasas.xlsx`, carpeta "Series
  trimestrales oficiales (vigentes)" de la página de informalidad laboral),
  hoja "AS" (nacional): ocupados formales e informales de ambos sexos, en
  miles. La API SDMX del INE aún trae sólo la medición anterior
  (`DF_OCUINF_SEXO`), así que ya no se usa. La fecha es el último mes del
  trimestre móvil.
- **Cálculo**: las barras son la variación contra 12 meses antes (formal e
  informal) y la línea es su suma. Como la serie parte en ene-mar 2020, la
  variación a/a parte en ene-mar 2021 (la opción "Desde" más antigua es 2021).
- **Validación**: formales + informales = ocupados de `DF_OCU_SEXO` en todos
  los trimestres (p. ej. ASO 2026: 9.351,0 miles en ambos).
- **Actualización**: `update.py` pide a la página del INE la lista de archivos
  de esa carpeta (la URL del Excel cambia en cada publicación) y lo descarga;
  con `--ine-excel <archivo>` lee uno ya descargado. El INE publica cada
  trimestre móvil a fin del mes siguiente (sep-oct-nov, a fines de diciembre).
- **Nota al pie**: la de las láminas (Laminas 11112026, lámina 5) actualizada
  a la nueva medición, con el mismo formato: definiciones en párrafos ("Ocupación
  Informal", "Contratistas Dependientes" y "Unidad Económica Informal", con
  negritas) y "Fuente: INE.", según el documento del INE "Actualización de la
  medición de estadísticas de informalidad laboral en la ENE" (dic-2026) y su
  página. Arial 10 pt negro, sin espacio antes; como ocupa ~11 líneas, la caja
  de la nota es más alta (termina donde la del layout) y el gráfico se acorta
  para dejarle espacio (`fuenteLayout` en `pptx.js`).

## Actividad: proyecciones de PIB (`charts/actividad.py`)

- **Instituciones y fuentes**:
  - EEE: BCCh `F089.PIB.V12.<año>.M`, automático (`update.py`). La encuesta
    del mes sale alrededor del día 10; mientras no esté, se usa la del mes
    anterior con nota.
  - Bloomberg (consenso ECFC): en la planilla de Bloomberg, BDH mensual de
    `ECGDCL <aa> Index` (columna G de "PIB consenso", valor al cierre de cada
    mes) y el dato del día del refresh (J1, con su fecha en K1). Desde el
    14-dic (pedido del usuario) el ticker manda sobre la columna escrita a
    mano, que queda solo para los meses que el ticker no trae (ene-25 y, hasta
    el próximo refresh, dic-26). La serie anterior escrita a mano iba un mes
    adelantada respecto del ticker hasta jul-26 (p. ej. 2,48 en feb-25 a mano
    y en mar-25 en el ticker) y desde ago-26 difería (nov-26: 2,7 vs 2,99).
  - Bloomberg (consenso, ECGDCL), FMI (WEO) e IPoM BCCh (punto medio del
    rango): manuales, en `data/manual/pib_proyecciones.json` (importados de la
    hoja "PIB <año>").
  - IPoM de diciembre 2026 (16-dic): PIB 2027 entre 1,75% y 2,75% (2%-3% en
    septiembre), punto medio 2,25, escrito en `pib_proyecciones.json` (la
    planilla de Bloomberg del 30-dic no lo traía). Al importar la planilla,
    una celda vacía ya no borra un dato guardado. Cierre de dic-26: EEE 2,9
    (encuesta de diciembre), Bloomberg 2,92 (ECGDCL al 30-dic), FMI 2,61 y
    BCCh 2,25.
  - FMI (datos oficiales, sin la planilla):
    - WEO: cada edición desde la API SDMX del FMI (`api.imf.org`, dataflows
      `IMF.RES/WEO` y `WEO_<año>_<mes>_VINTAGE`, serie `CHL.NGDP_RPCH.A`), con
      su fecha de publicación (`sources/series.py: fmi_weo`, en `update.py`).
      Las ediciones guardadas se conservan aunque la API deje de servirlas.
      Las actualizaciones de enero y julio del WEO no traen a Chile.
    - Informes del staff (tabla 1, "Selected Economic Indicators"), leídos en
      los PDF oficiales y guardados en `data/manual/fmi_documentos.json` con el
      informe, la tabla y la URL: Artículo IV y Línea de Crédito Flexible (LCF).
    - La planilla sólo completa un trimestre sin ningún informe oficial.
  - Verificación (dic-26), PIB 2027:

    | Informe | Publicación | 2027 | Planilla |
    |---|---|---|---|
    | Artículo IV 2024 (CR 25/37) | feb-25 | 2,3 | — |
    | WEO abr-25 | abr-25 | 2,258 | 2,258 |
    | Revisión LCF (informe del staff jul-25) | ago-25 | 2,3 | — |
    | WEO oct-25 | oct-25 | 2,278 | 2,278 |
    | Actualización WEO ene-26 | ene-26 | 2,278 (sin cambios) | — |
    | WEO abr-26 | abr-26 | 2,572 | 2,572 |
    | Artículo IV 2026 (CR 26/169) | jul-26 | 2,6 | 2,6 |
    | Nueva LCF (informe del staff jul-26) | ago-26 | 2,8 | — |
    | WEO oct-26 | oct-26 | 2,611 | 2,6 |

    La actualización de enero 2026 no publica cifras de Chile (en la región
    sólo Brasil y México), y entre oct-25 y abr-26 el FMI no publicó otro
    informe sobre Chile. Según EFE (Infobae, 14-abr-26), el FMI "mantuvo esa
    cifra en su última estimación del pasado enero": en mar-26 va el WEO de
    oct-25 (2,278) con la nota "WEO ene-26, igual a oct-25"
    (`fmi_documentos`, campo `etiqueta`). El resumen en Markdown que el sitio del FMI ofrece para el
    informe de la LCF de ago-25 dice 2,2 para 2027, pero ese número es el
    supuesto del Ministerio de Hacienda (IFP de julio) citado en el suplemento;
    la tabla 1 del staff dice 2,3. Por eso se leen siempre los PDF.
- **Fechas**: sólo cierres de trimestre (mar, jun, sep, dic), desde el primer
  trimestre del año elegido en "Desde" (año anterior o el previo; por defecto
  el año anterior) hasta el trimestre en curso. Van en azules de claro a
  oscuro, y la última en rojo.
- **Dato de cada fecha**:
  - EEE, Bloomberg e IPoM: el del mes de cierre del trimestre. Si aún no está
    (p. ej. la EEE de diciembre antes del día 10, o el IPoM de diciembre antes
    de publicarse), el último del trimestre ("en dic-26, encuesta de
    noviembre"; "en dic-26, IPoM de septiembre", en `detalle` del spec).
  - FMI: cada informe va en el cierre del trimestre en que se publicó (enero en
    marzo, abril en junio, julio en septiembre, octubre en diciembre). Si hay
    más de uno en el trimestre manda el WEO, luego el Artículo IV, luego el
    resto (LCF); entre iguales, el más reciente. Así, en sep-26 va el Artículo
    IV de julio (2,6) y no la LCF de agosto (2,8). Qué informe es cada barra
    queda en `detalle` del spec (no en la lámina).
- **Nota al pie** (una línea, pedido del usuario, 9-dic-2026): "FMI: último
  WEO o informe del staff de cada trimestre; BCCh: punto medio del rango del
  IPoM. Fuente: FMI, BCCh (IPoM y EEE), Bloomberg."
- **Rótulos**: el primer y el último dato de cada institución (si la primera
  fecha no tiene dato, como el FMI en marzo, se rotula su primer dato). El eje
  parte en 0 y termina 0,25 puntos o más sobre el máximo, en pasos de 0,5, para
  que el rótulo de la última barra no quede fuera.

## Inflación (`charts/inflacion.py`)

- **IPC efectivo**: BCCh `F074.IPC.IND.Z.2023.C.M` (INE); variación a 12
  meses.
- **Forwards** (Bloomberg, manual: hoja "Gráfico fwr", columnas C/D/E con su
  fecha en la fila 1): variación mensual esperada.
  - Cada curva se encadena sobre el último índice conocido a su fecha (el
    ancla: la primera celda de la hoja trae ese índice).
  - La variación a 12 meses se calcula contra el índice efectivo, o contra el
    proyectado si ese mes también era proyección.
  - Curvas: las sueltas (hoja "IPC forwards" / "Gráfico fwr", con su fecha) y
    la historia diaria de la hoja MINF (`.1MINF` … `.18MINF Index`, seguros
    de inflación). Si hay dos para una fecha, manda la suelta (es la que usó
    el informe).
  - Mes de cada plazo en MINF: `.1MINF` es el mes cuyo IPC aún no se publica.
    Hasta el día de publicación del INE (el 8, o el viernes anterior si cae en
    fin de semana) es el mes anterior; desde el día siguiente, el mes en
    curso. El día mismo de la publicación no se usa: ese día la serie cambia
    de mes y trae un valor de transición. Validado contra las curvas sueltas
    del 27-feb, 6-oct, 12-oct y 6-nov (calzan).
  - Curva del 7-dic-2026 (pedido del usuario, sin dato nuevo de Bloomberg):
    réplica de la curva MINF del 4-dic, desde diciembre, anclada en el IPC
    efectivo de noviembre (114,77). Se compara con la de hace 1 mes (6-nov,
    la última en o antes del 7-nov) y con la del 27-feb (último día hábil
    antes del 28-feb).
  - Se muestran la última curva y dos de comparación, a elección ("Comparar
    con"): hace 1 mes y la referencia (la curva suelta más antigua, 27-feb;
    por defecto), o hace 1 mes y hace 3, 6 o 12 meses, o hace 1 mes e inicio
    de año. "Hace n meses" es la última curva disponible en o antes del mismo
    día n meses atrás. Si una curva es de otro año, su nombre lleva el año
    ("4-dic-25").
- **Eje**: parte en el entero bajo el mínimo (como en el informe), no en 0.
- **Tabla**: los 18 meses siguientes de la última curva (variación m/m y a/a),
  con diciembre en negrita. Si el INE publicó un IPC después de la fecha de la
  curva (p. ej. IPC de noviembre el 7-dic con la curva del 4-dic), ese mes ya
  no es forward: la tabla parte en el mes siguiente y la variación a/a se
  encadena desde el IPC efectivo. El gráfico sigue mostrando cada curva desde
  su propia ancla.
- **Seguros entregados por el usuario**: la curva del 11-dic-2026 son seguros
  de inflación (m/m dic-26 a dic-27) anclados en el IPC efectivo de nov-26;
  la a/a se encadena desde ese índice. Se compara con la curva del 11-nov.
- **Validación**: la tabla calza con la hoja "FRW" (4,7 / 4,9 / 4,8 …). La
  curva difiere en centésimas por diferencias mínimas del índice.

## Informe de Inflación (`charts/informe_ipc.py`)

Pestaña con los gráficos del informe mensual de IPC. Desde que se creó, el
"IPC efectivo y forwards" y los "Precios mayoristas de combustibles" están
aquí (ya no en Inflación ni en Energía), para no duplicarlos.

- **Incidencias por división**: el IPC es un Laspeyres encadenado,
  I_t = Σ w_i · I_i,t, con las 13 divisiones del BCCh
  (`F074.IPC.IND.DIV{10000…130000}.2023.C.M`).
  - Los pesos w_i (la canasta en términos del índice) se estiman por mínimos
    cuadrados sobre los índices desde la base 2023.
  - Calzan con las ponderaciones del INE: Alimentos 0,230 vs 0,231;
    Transporte 0,266 vs 0,266.
  - Incidencia de la división i en el mes t:
    w_i · (I_i,t − I_i,t−1) / I_t−1 × 100, en puntos porcentuales. La suma de
    las 13 da la variación del IPC total.
- **Tabla 1** (incidencias m/m, ppts):
  - el mes efectivo se calcula como arriba;
  - el mes siguiente "(p)" es la proyección propia (manual: pestaña
    "Proyección IPC" de cualquier Excel, u hoja "Tabla 1" del Excel de
    figuras; desde el 14-dic ya no va en la planilla de Bloomberg);
  - la última fila es el IPC (efectivo / estimado).
  - Diciembre 2026: incidencias de la tabla enviada el 7-dic (IPC estimado
    −0,19; redondeado −0,20), en `data/manual/proyeccion_ipc.json`.
  - En la redacción, las divisiones que "explican" la proyección son las de
    mayor incidencia del mismo signo que el total (si el total es negativo, las
    que más restan).
- **Fig. 1, IPC total**: barras apiladas con las incidencias de Alimentos,
  Transporte y Resto, más la línea del IPC total (13 o 25 meses).
- **IPC total: volátiles, SV bienes y SV servicios**: el mismo gráfico, con la
  apertura analítica del INE (vía BCCh, base 2023): Volátiles
  (`G073.IPCV.IND.2023.M`), Bienes sin volátiles (`G073.IPCBSV.IND.2023.M`) y
  Servicios sin volátiles (`G073.IPCSSV.IND.2023.M`).
  - Las incidencias se calculan igual que por división: pesos por mínimos
    cuadrados sobre los índices desde 2023 (0,380 / 0,270 / 0,351, suman 1,000)
    e incidencia w_i · ΔI_i / I_total,t−1.
  - Las tres suman la variación del IPC total (nov-26: 0,37 + 0,09 + 0,11 =
    0,56%, con diferencias de redondeo de ±0,003 pp).
- **Fig. 2, bienes sensibles a descuentos masivos**: var. % m/m por año
  (manual: pestaña "Bienes sensibles" u hoja "Fig. 2" del Excel de figuras). Su incidencia en el IPC se aproxima
  como variación × 12% (su peso en la canasta).
  - Noviembre 2026: 0,51% m/m, informado por el usuario el 7-dic.
- **IPC sin volátiles** (`G073.IPCSV.VAR/V12.2023.M`) y **EEE del mes**
  (`F089.IPC.VAR.11.M`): se usan solo en la redacción.

### Política Monetaria (última página)

Réplica de la 3ª página del informe original (layout "Texto + img"):

- Título "**Política** Monetaria" (14 pt, azul 06269B, centrado en su caja).
- Texto en la columna izquierda: 9,5 pt del layout, justificado, primera
  oración en negrita.
- A la derecha, la foto del Banco Central del original
  (`templates/informe/politica_monetaria.jpeg`), en el marcador de imagen del
  layout y con el mismo recorte (32,287% a cada lado).
- El recuadro de texto se alargó de 5,79 a 6,37 M EMU (llega a 8,4 M, sobre
  el pie). En el original el texto ya sobrepasaba su recuadro; así el mismo
  texto cabe y la vista previa lo mide sin aviso. Visualmente no cambia nada:
  el recuadro no tiene borde ni relleno.
- La página se agrega sólo si la sección tiene algún párrafo incorporado o
  algún gráfico.
- Se escribe con **+ Párrafo de Política Monetaria**: son párrafos sin
  gráfico, que pueden llevar una viñeta en el resumen de la página 1 (va al
  final del resumen, como en el original).
- Cualquier gráfico o párrafo se puede pasar a esta sección con el selector
  **Sección**:
  - el gráfico va en el lugar de la foto (hasta 2, uno bajo el otro);
  - sus figuras se numeran después de las de inflación.
- Si el texto no cabe en la columna, la letra y el espacio entre párrafos se
  achican lo justo (ver "Texto que no cabe en su recuadro"); sólo si ni al
  80% cabe aparece un aviso.
- Fondo de la vista previa: `fondo_6.png` (`render_fondos.py`).

### Párrafos propuestos

Para cada gráfico agregado al informe se propone un párrafo y una viñeta de
resumen, con el estilo del informe:

- la primera oración va en negrita, con la conclusión;
- cifras con coma decimal, "m/m" / "a/a" y "ppts";
- *forwards*, *peak* y *Cyber* en cursiva;
- referencia "(Figura N)" / "(Tabla N)", numerada según el orden final.

Cómo se arma cada texto:

- **IPC del mes**: se compara con los *forwards* de UF de la última curva
  anterior al día 8 del mes siguiente y con la EEE. "En línea" si la
  diferencia es de hasta 0,05 pp.
  - Si las referencias redondean a la misma cifra: "(ambos en x% m/m)".
  - Es una "sorpresa tanto a nivel total como subyacente" si el IPC supera a
    todas las referencias en 0,1 pp o más y el IPC sin volátiles queda sobre
    su mediana histórica.
  - El IPC SV del mes se compara con la mediana del mismo mes calendario
    desde 2010 (`G073.IPCSV.VAR.2023.M`). Se agrega "en parte por el repunte
    en precios de bienes luego del *Cyber*" si:
    - el mes anterior tuvo un evento de descuentos;
    - los bienes SV (`G073.IPCBSV.VAR.2023.M`) subieron 0,15 pp o más frente
      a ese mes.
- **Divisiones**: las de mayor y menor incidencia, y lo acumulado en 12 meses.
- **Volátiles / sin volátiles**: si los volátiles explican ≥50% del total:
  - "Ítems volátiles continúan inyectando inflación" si también lo hicieron el
    mes anterior.
  - Su parte del registro: "algo más de la mitad", "cerca de dos tercios"
    (≥60%), "cerca de tres cuartos" (≥72%) o "casi la totalidad" (≥85%).
  - La variación de volátiles (`G073.IPCV.VAR.2023.M`) se ubica en la
    historia del mismo mes desde 2010: "la mayor", "solo superada por …" o
    "sobre la mediana".

  Si explican ≤40%, el párrafo atribuye el registro al IPC sin volátiles; si
  no, "se repartió". Luego vienen bienes SV ("un repunte frente a …" si su
  incidencia sube 0,05 pp o más) y servicios SV, y lo acumulado en 12 meses.
- **Política Monetaria**: párrafos propuestos manuales en
  `data/manual/politica_monetaria.json` (aparecen en la sección del panel
  con "Incorporar párrafo"). Dic-2026:
  - Idea central: mantener la TPM en 4,5% el 15-dic, de la columna
    "¿Subir la tasa con desempleo de 10%?" (El Líbero, 2-dic), sin
    mencionar el desempleo.
  - Tras la sorpresa del IPC, el mercado empezaría a asignar mayor
    probabilidad a un alza de 25 pb.
- **Página B con texto largo**: si el texto no cabe en la columna izquierda,
  la columna se alarga hacia abajo (mismo ancho) con los párrafos siguientes
  que quepan. La tarjeta azul, el ícono ▶ y la figura de abajo bajan lo
  necesario: primero se acorta el margen de la tarjeta sobre la figura (hasta
  `fig_margen_sup`) y luego la figura se achica hasta 55% de su alto
  (`INFORME["B"]["fig_min"]`); su borde inferior no se mueve. Como la tarjeta
  del layout no se puede mover, esa página usa el layout "Texto-img-objetos
  sin tarjeta" (creado por `make_templates.py`, fondo `fondo_7.png`) y la
  tarjeta (mismo radio) y el ícono se dibujan en la lámina. Si no cabe ningún
  párrafo más, la página queda como antes. Nov-2026: el párrafo de forwards
  queda en la página 2 (Fig 3 al 57% de su alto) y el informe en 3 páginas.
- **Texto que no cabe en su recuadro** (resumen de la página 1 y columna de
  Política Monetaria; `ajustarTexto` en `app.js`): primero el resumen se
  alarga hacia abajo sobre el espacio libre, hasta 150.000 EMU antes de las
  figuras; si aún no cabe (o en la columna de Política Monetaria, que no
  tiene espacio libre), la letra y el espacio antes de cada párrafo se
  achican en pasos de 2% hasta que quepa (mínimo 80%). La vista previa y el
  PowerPoint usan la misma caja y escala (`caja_resumen`, `escala_resumen`,
  `escala_texto`): en el .pptx van como tamaño de letra (`sz`) y `spcBef`
  explícitos. Antes, el texto sobrante quedaba oculto y la vista previa
  marcaba el recuadro con una línea roja. Nov-2026: el resumen (5 viñetas) se
  alarga a 2.114.277 EMU con letra normal, y Política Monetaria queda al 86%
  (8,2 pt).
- **Vista previa en celular**: las páginas (720 px) y láminas (960 px) se
  agrandan con `zoom` (texto nítido en Safari) y se achican con
  `transform: scale`, así el texto se acomoda como en el diseño y no a ~6 px,
  donde cambiaban los cortes de línea y el interlineado. `text-size-adjust:
  100%` evita que iOS/Android agranden la letra por su cuenta (afectaba
  también la medición de "no cabe"). En pantallas angostas, "Tamaño real"
  muestra las páginas a 720 px con desplazamiento lateral. Verificado: los
  cortes de línea en iPhone/Pixel (emulados) son idénticos a escritorio.
- **Informes guardados** (`data/manual/informes.json`): informes terminados
  con sus bloques (gráfico y parámetros, título, párrafo, viñeta y sección),
  en el mismo formato del editor. Van en el bundle (`informes_guardados`) y
  se abren con el selector "Informes guardados" del panel del informe (pide
  confirmar si reemplaza lo que se está editando). Una versión nueva
  (`id@fecha`) se abre sola en el editor la primera vez que se carga el
  dashboard. Las referencias "(Tabla n)"/"(Figura n)" se guardan como `{ref}`
  y las negritas y cursivas como `**`/`*`.
  - Informe IPC Noviembre 2026: versión final del usuario (pptx del 7-dic),
    texto idéntico. Tabla 1, Fig. 1 (volátiles/SV con título "IPC total"),
    Fig. 2 (combustibles, este año), párrafo MEPCO sin gráfico, Fig. 3
    (forwards 7-dic vs 6-nov y 27-feb) y 3 párrafos de Política Monetaria.
    El texto de la página 2 y de Política Monetaria excede sus cajas (también
    en el pptx del usuario), así que el dashboard lo reparte en 4 páginas y
    lo advierte.
- **Título de la página 1**: caja más ancha que la del layout (4,65 M EMU,
  termina antes del logo) y sin ajuste de línea, para que "Reporte Inflación
  Noviembre 2026" quede en una línea.
- **Forwards**: el cambio frente a la curva de un mes antes ("aumentaron a /
  disminuyeron a / se mantuvieron en") y el *peak* de la curva.
- **Combustibles**: el cambio de la última semana (fechado en la semana en
  que ENAP lo informó, con "volvieron a subir/bajar" si repite el sentido
  del cambio anterior) y lo acumulado en el año.
- **Resto de los gráficos** (`charts/redaccion.py`): PIB, empleo, balance
  fiscal, gasto e ingresos, paridades y tabla de tipos de cambio,
  proyecciones FX, TCR, Brent, Ormuz y catastro CBC. Cada uno parte con la
  conclusión en negrita (último dato y su cambio) y sigue con la
  comparación pertinente: año anterior, promedio histórico, *forwards*
  frente a Bloomberg, monedas agrupadas según se aprecian o deprecian, etc.
  En tipo de cambio, en EUR, GBP y DXY un alza es apreciación; en el resto,
  depreciación.

Cada propuesta se incorpora o quita con un solo botón (con su viñeta de
resumen, que se puede excluir), se puede editar, y "Restaurar propuesta" la
recupera.

### Armado del documento

El informe usa la plantilla `referencias/Informe IPC octubre 2026.pptx`
(7,5 × 10 pulgadas; `templates/informe/`). Tiene tres tipos de página, con
las cajas de `style.INFORME`:

- **A** (primera página): título, viñetas de resumen, dos objetos lado a
  lado (o uno ancho) y texto.
- **B**: texto a la izquierda, un objeto arriba a la derecha y otro abajo,
  sobre la tarjeta azul.
- **C**: un objeto y texto, o solo texto.

El texto se pagina midiendo cada párrafo con la fuente del informe (Inter,
9,5 pt, justificado). La misma división en páginas se usa en la vista previa
y en el PowerPoint, así que lo que se ve es lo que sale. Los gráficos usan
el formato del informe (títulos "Fig. N:", colores y tamaños). En la tarjeta
azul el texto del gráfico pasa a color claro.

Tipografía: todas las figuras y tablas del informe usan la misma letra que la
tabla y la Fig. 1 del informe original (`style.INFORME["grafico"]`): título
"Fig. N: ..." en 7 pt negrita y ejes, leyenda y rótulos en 7 pt. Antes, los
gráficos sin plantilla propia del informe salían con la de la presentación
(10/12 pt) y la Fig. 3 original trae 12 pt. El rótulo ya incluye el
subtítulo. Si no cabe en una línea, en la vista previa se parte en dos, como
lo hace PowerPoint. Las tablas de la presentación que van al informe pasan a
7 pt, con filas de la altura de la tabla del informe.

## Tipo de cambio (`charts/cambiario.py`)

**Paridades diarias** (Bloomberg, encadenadas con el BCCh):

- Fuente principal: el cierre diario de Bloomberg (`<MON> Curncy`, PX_LAST,
  días hábiles con el último dato repetido), de la pestaña "FX diario" de la
  planilla o la hoja "Gráficos" de los Excel de trabajo
  (`data/manual/fx_diario.json`). Son las cotizaciones de mercado: USDCLP,
  EURUSD, GBPUSD y el DXY de ICE.
- Los días posteriores a la última fecha de Bloomberg se completan con la
  variación diaria del BCCh, aplicada sobre el último dato de Bloomberg; la
  fuente queda como "Bloomberg, BCCh" mientras haya días encadenados. Sin
  datos de Bloomberg se usa sólo el BCCh, como sigue.
- **Día en curso (Yahoo Finance)**: el BCCh publica el dato de un día de mercado
  recién la tarde siguiente. Para llegar a hoy, `update.py` guarda el precio del
  momento de cada moneda en Yahoo (`CLP=X`, `BRL=X`, …, `EURUSD=X`, `GBPUSD=X`,
  `CHF=X`; `sources/yahoo.py`, `actualizar_spot_fx`) y el día de hoy se agrega como
  continuación de la serie: variación del spot de Yahoo sobre el último dato del
  BCCh, aplicada al último valor del gráfico (el DXY se recalcula con las mismas
  ponderaciones del DXY sintético). No se usan los "cierres" diarios de monedas de
  Yahoo, que no coinciden con sus propias cotizaciones del día. Ese día se reemplaza
  solo cuando el BCCh lo publica o se carga Bloomberg. La nota corta sigue diciendo
  "Fuente: Bloomberg."; la del informe agrega "BCCh y Yahoo Finance".
- No se usa la hoja "TCN" (tipo de cambio de fin de mes): el diario la
  cubre.

Serie del BCCh:

- `F072.<MON>.USD.N.O.D` (unidades por dólar). Chile usa el dólar observado
  `F073.TCO.PRE.Z.D`.
- Euro y libra se invierten a dólares por unidad (EURUSD, GBPUSD), como en
  Bloomberg.
- **Fecha**: el BCCh fecha el dólar observado y las paridades por el día en
  que rigen, calculados con el mercado del día hábil anterior y publicados
  la víspera (el 7-dic ya trae el dato "del 9-dic" si el 8 es feriado). Se
  refechan al día de mercado, como Bloomberg: cada valor pasa a la fecha de
  la observación anterior de la serie. Contra Bloomberg, el error medio baja
  de 0,3–0,7% (mismo día) a 0,06–0,26%. Así la tabla de tipos de cambio ya
  no dice "al 9 de diciembre" el 8 de diciembre, y el empalme con Bloomberg
  usa el mismo día de mercado.
- El **DXY** se calcula con su fórmula oficial (ICE):

  `50,14348112 × EURUSD^−0,576 × USDJPY^0,136 × GBPUSD^−0,119 × USDCAD^0,091 × USDSEK^0,042 × USDCHF^0,036`

- Validación contra Bloomberg al 13-nov-2026: diferencias de décimas (DXY
  103,19 vs 103,33).

Gráficos:

- **Paridades por región**: índice con base 100 el último dato al cierre del
  año anterior (o hace 12 meses). Los días sin dato mantienen el anterior.
  - Latam, Asia y Otros: un aumento indica depreciación.
  - Desarrollados (EURUSD, GBPUSD, DXY): un aumento indica apreciación.
- **Tabla de variaciones**: spot y variación a 1 semana, 1, 3, 6 y 12 meses
  y en el año, contra el último dato en o antes de cada fecha. Va en rojo si
  la moneda se deprecia frente al dólar y en azul si se aprecia.
- **Proyecciones** (Bloomberg, pantalla FXFC exportada a Excel; una pestaña
  por moneda en la planilla de Bloomberg):
  - de cada exportación se guardan la fecha, los horizontes, la mediana de
    analistas ("Median Forecast"), el forward, el spot y, por horizonte, el
    número de corredoras con pronóstico vigente (`n`: valores numéricos de
    la tabla "Firm"; los marcados con "*" tienen más de 36 días y Bloomberg
    los excluye) (`data/manual/fx_bloques.json`);
  - el gráfico usa la exportación más reciente ("actual") y la más cercana a
    30 días antes con al menos 20 días de diferencia ("1 mes"), desde el spot
    hasta el último horizonte con mediana o forward: los trimestres
    (Q1 27 → mar-27) y luego los años (2028, 2029…);
  - los horizontes se emparejan por **fecha de término**, no por rótulo: el
    "Q4 27" de diciembre es el "2027" de noviembre (dic-27). Antes se
    emparejaban por rótulo y la línea "1 mes" se cortaba;
  - mediana de Bloomberg (opción "Todos los vigentes"): pronósticos de los
    últimos 36 días, publicada con 3 o más. Verificada: recalculada desde la
    tabla "Firm" calza en los 240 horizontes de las exportaciones del 13-nov y
    4-dic. Parámetro "Mediana": por defecto "Sin mínimo de analistas"
    (metodología 13-nov; la nota avisa dónde descansa en 1 o 2: "Mediana
    con 1 o 2 analistas del mes: en la de hace 1 mes, todos los
    horizontes"); "Como Bloomberg (3 o más)" y "Con 5 analistas o más" la
    omiten donde hay menos (lo dice la nota de fuente, tanto para la curva
    actual como para la de hace 1 mes: "Sin mediana donde hay menos de 3
    analistas del mes (2029; y en la de hace 1 mes, 2030)").
    **Excepción** (con mínimo 3 o 5): si con ese mínimo una de las dos curvas de
    mediana queda sin ningún punto en el gráfico, se usa para esa curva el
    mayor mínimo que deje alguno (hasta 2 analistas) y la nota lo dice
    ("Excepcionalmente, la mediana de hace 1 mes con 2 analistas del mes").
    Es el caso del peso argentino al 13-nov (2 corredoras con pronóstico de
    noviembre). Los horizontes finales sin ningún dato después del filtro se
    quitan del eje. Ejemplo: la mediana 2029 de la corona noruega (8,71)
    descansa en 3 corredoras, frente a 9 en 2028 y 18–21 en los trimestres;
  - parámetro "Pronósticos": "Sólo los del mes" (por defecto, para mantener
    la continuidad con las presentaciones anteriores) o "Todos los vigentes"
    (la mediana de Bloomberg). "Sólo los del mes" recalcula la mediana con las
    corredoras cuyo "As Of" cae en el mismo mes calendario de cada
    exportación (criterio del Excel anterior; se guardan los pronósticos de
    cada corredora en `firmas`). En los horizontes trimestrales del 13-nov y
    4-dic usa en promedio el 54% de la muestra y difiere de la de Bloomberg
    en 0,6% en promedio (máx. 4,3%); en 16 de 120 casos quedan menos de 5
    corredoras, que el mínimo de analistas omite. Verificada contra el
    recálculo de la hoja "Resumen": calza en los 240 horizontes;
  - parámetro "Horizontes": "Próximos 4 trimestres" (por defecto,
    metodología 13-nov: spot y los 4 trimestres de la exportación; al 4-dic,
    mar-27 a dic-27) o "Trimestrales y anuales" (agrega 2028, 2029…). Con la
    fuente pública del peso los horizontes ya son trimestrales.
    El botón "Agregar sección completa" de Tipo de cambio (y las láminas de
    proyecciones de esa sección) envía sólo los trimestres; el gráfico suelto
    usa lo elegido en su selector;
  - **metodología de la presentación del 13-nov = la combinación por
    defecto** (10-dic-2026): fuente Bloomberg, "Sólo los del mes", "Sin
    mínimo de analistas" y "Próximos 4 trimestres". Verificación
    independiente (script aparte, que lee las hojas FXFC sin el importador
    del dashboard y recalcula spot, forward y mediana de las corredoras del
    mes): (a) con los bloques del 13-oct y 13-nov pegados en el Excel de esa
    fecha reproduce las 15 láminas del 13-nov, 300 de 300 puntos (spot +
    dic-26, mar-27, jun-27 y sep-27; forward y mediana, actual y 1 mes);
    (b) con la planilla de Bloomberg del 4-dic reproduce lo que hoy entrega
    el dashboard por defecto, 300 de 300 puntos (spot + mar-27 a dic-27;
    actual = 4-dic, 1 mes = 13-nov emparejado por fecha de término). Con
    "Como Bloomberg (3 o más)" el peso argentino no calzaba (su mediana de
    noviembre descansa en 1 o 2 corredoras). Con la exportación del 4-dic, las curvas
    "1 mes" (13-nov) reproducen las "actual" de la hoja "Resumen" del
    13-nov en 146 de 150 puntos (spot, mar-27, jun-27, sep-27 y dic-27; el
    dic-26 ya no es un horizonte futuro). Las 4 diferencias son el peso
    argentino, cuya mediana del mes en el Excel salía de 1 o 2 analistas
    (ahora se muestra excepcionalmente con 2 en mar-27, jun-27 y sep-27; el
    dic-27, de un solo analista, queda en blanco); el forward 2027 del DXY, que el Excel mostraba
    en 0, aquí no aparece porque Bloomberg no lo publica;
  - **auditoría de la hoja "Resumen"** del Excel anterior: (1) "actual" =
    último bloque pegado y "1 mes" = bloque anterior, sin mirar fechas;
    (2) toma 5 horizontes desde la primera columna con datos de la tabla
    "Firm" y los busca por rótulo, así que al pasar de "2027" a "Q4 27" el
    dato queda vacío o en 0 (el forward 2027 del DXY salía 0); (3) la
    "mediana Bloomberg" se recalculaba sólo con las corredoras cuyo "As Of"
    cae en el mismo mes calendario de la exportación: usa cerca de la mitad
    de la muestra, depende del día del mes en que se exporta y puede quedar
    con 1 analista. Por eso difería de la de Bloomberg (corona noruega al
    13-nov: 9,36 / 9,35 / 9,30 / 9,26 / 9,18 en el Excel vs 9,41 / 9,51 /
    9,48 / 9,45 / 9,35 en Bloomberg). El forward sí calza.
- **Proyección del peso chileno sin Bloomberg** (BCCh y FRED, se actualiza
  sola con `update.py`):
  - **Forward** por paridad de tasas: spot × e^((i$ − iUS$ + base) × t), con
    i$ el swap promedio cámara en pesos del BCCh (90, 180 y 360 días; 2 a 5
    años; lineal act/360 hasta un año, compuesto después) e iUS$ el
    rendimiento del Tesoro de EE.UU. de FRED (`DGS3MO`…`DGS5`, descarga CSV
    sin clave), interpolados al plazo de cada fin de trimestre.
  - **Base**: el forward de Bloomberg (FXFC) trae una base de unos −0,6 a
    −1,0 pp anuales respecto de esa paridad (premio del mercado local de
    forwards). Se mide, por plazo, en la última exportación FXFC del peso
    hasta esa fecha y se mantiene. Validación: con la base del 13-nov, el
    forward calculado al 4-dic quedó a 0,5–1,3 pesos del de Bloomberg (sin
    base, a ~7 pesos).
  - **Mediana**: Encuesta de Expectativas Económicas del BCCh (dólar dentro
    de 2, 11 y 23 meses, `F089.TCN.PRE.13/14/15.M`), interpolada al fin de
    cada trimestre; cada encuesta se usa desde el día 12 de su mes. La serie
    se llama "EEE actual"/"EEE 1 mes" y la leyenda compartida de la lámina lo
    dice (con otras monedas de Bloomberg en la misma lámina dice "Analistas").
  - **Spot**: dólar observado. "1 mes": el mismo cálculo 30 días antes.
  - Parámetro "Fuente (peso chileno)": Bloomberg (por defecto, metodología
    13-nov), "La más reciente" (Bloomberg mientras su último dato tenga a lo
    más 7 días menos que el público) o BCCh y FRED. Las demás monedas no tienen fuente pública de consenso: se
    quedan con Bloomberg.
- **TCR** (BIS `WS_EER`, real, canasta amplia, mensual):
  - **Fuente**: API del BIS (`stats.bis.org`); si no responde (p.ej. 503 el
    30-dic-2026), la descarga masiva del mismo dataflow en `data.bis.org`
    (`WS_EER_csv_flat.zip`), con los mismos filtros (mensual real y diaria
    nominal, canasta amplia).
  - **Orientación**: se invierte (100/x × 100) en las monedas que se cotizan
    como unidades por dólar, para que un aumento indique depreciación. Europa,
    Reino Unido y EE.UU. se dejan directos.
  - **Meses que el BIS aún no publica**: TCR_mes = TCR del último mes del
    BIS × (promedio del mes del tipo de cambio nominal efectivo diario del
    BIS / promedio del último mes publicado), con la misma orientación
    (invertido salvo Europa, Reino Unido y EE.UU.). Serie BIS `WS_EER`
    diaria, nominal, canasta amplia (`D.N.B.<país>`; los "NaN" de fines de
    semana y feriados se descartan); sólo meses completos. Antes se usaba la
    variación del tipo de cambio bilateral contra el dólar de fin de mes (la
    hoja "TCR (ajustado)"), que aplicada a un índice efectivo y promedio
    exageraba el movimiento en Europa, Suecia, Dinamarca y Noruega. Con el
    nuevo método, la brecha de nov-26 contra el promedio de 5 años: Chile
    +6,6% (antes +10,3%), Suecia +3,1% (+8,2%), Noruega −6,2% (−0,3%),
    Colombia −23,8% (−19,4%). Brasil salta de 84,5 (oct) a 92,9 (nov) porque
    el real se depreció ~9% el 26-oct y siguió hasta 5,9 por dólar a
    mediados de noviembre; el NEER diario lo refleja. Al 9-dic el BIS
    mensual llega a oct-26 y el diario al 1-dic. Si el diario no está, se
    vuelve al método bilateral.
  - **Backtest** (9-dic-2026, contra el TCR que el BIS publicó después):
    - Octubre 2026: la estimación del Excel de las láminas del 13-nov
      (TCR de septiembre × tipo de cambio contra el dólar de fin de mes,
      hoja "TCN") erró 1,1% en promedio; con el NEER diario, 0,3%. Los
      mayores errores del Excel: Reino Unido −1,9%, Dinamarca +1,9%,
      Noruega +1,5%, Suecia +1,4%, Japón +1,3%, Europa −1,3%; con el NEER
      ninguno pasa de 0,5% salvo Argentina (+1,7%).
    - Nov-25 a oct-26 (12 meses, cada mes estimado desde el anterior
      publicado): error absoluto medio de 1,49% con el tipo de cambio
      bilateral de fin de mes y 0,45% con el NEER diario. Por país, el NEER
      queda entre 0,16% (Reino Unido) y 0,52% (Suecia); la excepción es
      Argentina (2,0% bilateral, 2,1% NEER), donde la inflación separa lo
      nominal de lo real.
  - **Excel anterior** (hojas "TCR", "TCR (ajustado)" y "TCN"): misma
    inversión, mismos promedios (incluyen el mes estimado) y mismo orden.
    Notas: la nota de las láminas decía "variación del Tipo de Cambio
    nominal efectivo" pero la fórmula usaba el bilateral contra el dólar; la
    fila de noviembre daba 0 al no tener la hoja "TCN" ese mes. Contra las
    láminas del 13-nov (oct-26 estimado), el dashboard al 9-dic (nov-26
    estimado) tiene promedios a ±0,6 puntos y el mismo orden (en 10 años,
    Brasil y México se intercambian: estaban en 87,3 ambos). La brecha de
    Chile contra el promedio de 5 años pasa de +6,8% a +6,6%; Brasil, de
    −4,9% a +4,0% por la depreciación del real.
  - **Subtítulo**: "aumento indica depreciación, salvo Europa, Reino Unido
    y EE.UU." (en la web, el PowerPoint y el informe; la tarjeta web no
    muestra la nota de fuente). La nota de fuente dice cómo se estimó el
    último mes. El párrafo propuesto ordena la mayor depreciación y
    apreciación con el sentido de cada índice.
  - **Promedios**: de los últimos 5 o 10 años, incluido el mes estimado.
  - **Orden**: los países van de mayor a menor promedio.

## Energía y commodities (`charts/energia.py`)

**Combustibles**:

- El nivel semanal (jueves) sale de los Excel de trabajo.
- Desde ahí se encadena con la **variación** que publica ENAP los miércoles
  en su [informe semanal](https://www.enap.cl/informacion-comercial/informe-semanal-de-precios).
  Es una imagen; se lee con OCR (`sources/enap.py`).
- ENAP sólo muestra el informe vigente, así que hay que correrlo **todas las
  semanas**. Si falta una semana, no se encadena y se avisa para completar
  ese nivel a mano.
- El OCR (tesseract, que se instala con `tesseract-ocr` y `tesseract-ocr-spa`)
  lee la imagen 4 veces: ampliada 2 y 3 veces, en español y en inglés. El
  modelo en español a veces se come la coma ("+71" por "+7,1") y la imagen
  sin ampliar a veces pierde el signo del diésel. Sólo se aceptan números con
  signo y coma decimal ("+7,1", "−32,9"; o "0,0"), y una cifra sólo si la leen
  igual al menos dos pasadas y ninguna distinto; si no, no se adivina y se
  avisa para revisarla a mano.
- Los informes leídos quedan en `data/manual/enap_informes.json`.
- Semanas cargadas el 7-dic-2026: 18-nov (vigente 19-nov; gasolinas −38,7,
  diésel −141,9 $/lt, tomado de prensa porque ENAP ya no lo mostraba),
  25-nov (sin cambios) y 2-dic (vigente 3-dic; gasolinas −33,5, diésel 0,0,
  OCR del informe vigente). Semanas cargadas el 30-dic-2026: 16-dic
  (vigente 17-dic; sin variación en 93, 97 ni diésel, tomado de prensa,
  Epicentro Chile, porque ENAP ya no lo mostraba) y 23-dic (vigente 24-dic;
  93 +7,1, 97 +33,5, diésel −32,9 $/lt, OCR del informe vigente, verificado
  contra la imagen).

**Brent y futuros**:

- Histórico (Brent y WTI), con el criterio de la hoja "Oil" de los Excel de
  trabajo (`Graficos 13112026.xlsx`): **cierre de mes del primer contrato**
  (BDH de `CO1 Comdty` con `Per=M`, `Quote=C`), **solo meses terminados**:
  la serie llega al mes anterior al mes en curso (en el Excel del 13-nov,
  hasta octubre; hoy, 10-dic, hasta noviembre). La curva de futuros de cada
  fecha parte del cierre del mes anterior al de la curva (en el Excel,
  `=B112`: la del 13-nov parte del cierre de octubre; la del 13-oct, del de
  septiembre) y sigue con los contratos.
  - Por mes manda Bloomberg; Yahoo Finance (`BZ=F`, `CL=F`, último cierre
    diario de cada mes) solo completa los meses que Bloomberg no tiene, y la
    nota dice cuáles ("WTI: cierre de mes (Bloomberg, CL1; hasta feb-24,
    Yahoo Finance CL=F)").
  - Brent: `CO1 Comdty` de la hoja "Brent" de la planilla de Bloomberg.
  - WTI: `CL1 Comdty` de la hoja "WTI" (nueva en la planilla, la misma
    fórmula que la del Brent, desde 2018); mientras no se refresque, el
    primer contrato del último día hábil de cada mes en la historia diaria
    de la hoja CL (desde mar-24). Al 4-dic calza con `CL=F` en la mayoría de
    los meses; difiere en algunos (mar–jun y ago–sep 2026, hasta ~5 US$) por
    el día en que cada fuente pasa al contrato siguiente.
- **Futuros: cierres, no promedios.** Cada punto de una curva es el precio de
  cierre (PX_LAST en Bloomberg, cierre diario en Yahoo) del contrato que
  entrega en ese mes, en la fecha de la curva. Por eso el histórico va en
  cierre de mes (el mismo tipo de dato: el cierre del primer contrato) y no
  en promedio mensual.
  - Sin ninguno, el promedio mensual del BCCh (`F019.PPB.PRE.41AB.M`,
    `F019.PPB.PRE.41B.M`), también solo meses terminados.
- Curva de futuros en la planilla de Bloomberg: contratos genéricos
  `CO1`…`CO40 Comdty` (PX_LAST y FUT_MONTH_YR, el mes de cada contrato).
- Historia diaria de la curva (hoja CO: `CO1`…`CO36 Comdty`). El mes de cada
  contrato sigue el vencimiento del Brent (último día hábil de dos meses
  antes del mes de entrega): `COn` entrega en el mes en curso + n + 1.
  Calza con FUT_MONTH_YR de la hoja "Brent" (al 4-dic, CO1 = feb-27).
- Curvas de la hoja "Oil" de los Excel de trabajo: se conservan, pero para
  una misma fecha manda la de la historia.
- Comparación: las mismas opciones que los forwards de IPC (la referencia es
  la curva suelta más antigua, 27-feb).
- **Sin Bloomberg** (Yahoo Finance, `sources/yahoo.py`, sin clave):
  - Curvas: cierre diario de cada contrato de NYMEX, `BZ<mes><aa>.NYM` (Brent
    Last Day Financial, que se liquida contra el Brent de ICE) y
    `CL<mes><aa>.NYM` (WTI), hasta 40 meses. Se guardan en
    `data/series/yahoo/` y se suman a lo anterior en cada actualización.
    Para una misma fecha manda Bloomberg; la curva más reciente puede ser de
    Yahoo y la nota de fuente lo dice ("Futuros: Yahoo Finance (NYMEX), al
    7-dic; curvas de comparación: Bloomberg").
  - **Día en curso** (pedido del 11-dic): con la sesión abierta, solo los contratos
    líquidos tienen precio de hoy (el 11-dic a las 9:30 de Chile: 7 de 15 en Brent y
    15 de 36 en WTI), y la curva no pasaría el filtro del 80% de contratos. Se arma
    una curva provisoria como continuación de la anterior: los contratos con precio
    de hoy lo usan y al resto se le aplica la variación de hoy interpolada entre los
    vencimientos transados (más allá del último, la variación de éste). Se rehace en
    cada actualización y la reemplaza la curva completa cuando Yahoo tiene el cierre
    de todos los contratos (o Bloomberg).
  - Validación: al 13-nov los cierres de Yahoo calzan exacto con Bloomberg
    (WTI 33 contratos, Brent 15); al 4-dic difieren hasta ~1 US$ porque la
    planilla de Bloomberg se refrescó a media tarde (precio intradía).
  - Yahoo lista menos contratos de Brent (los primeros meses y luego
    trimestrales): la curva se dibuja uniendo los meses que faltan.
  - Histórico del Brent: después del último mes de Bloomberg sigue con el
    último cierre de cada mes de `BZ=F` (Yahoo); sin Bloomberg se usa entero.
    En los meses de cambio de contrato puede diferir de `CO1` (Yahoo cambia
    de contrato algunos días antes).
  - Es un servicio no oficial: si deja de responder, `update.py` lo informa y
    los gráficos siguen con lo último guardado.
- **Enlace con el histórico** (como en la hoja "Oil"): cada curva parte del
  último dato mensual anterior al mes de la curva (la del 4-dic, del cierre
  de noviembre; la del 27-feb, del de enero). Los contratos quedan en su mes
  de entrega; entre el enlace y el primer contrato (p.ej. dic y ene, si
  CO1 = feb) la línea sigue recta: en el PowerPoint (y en el Excel de
  gráficos) las celdas vacías se unen (`dispBlanksAs="span"`) y en la vista
  previa igual.

**WTI y futuros**:

- Histórico: promedio mensual del BCCh (`F019.PPB.PRE.41B.M`).
- Historia diaria de la curva (hoja CL: `CL1`…`CL36 Comdty`). `CL1` entrega
  el mes siguiente hasta su vencimiento (3 días hábiles antes del 25 del mes
  en curso, o del hábil anterior al 25) y después el subsiguiente.
- Mismas opciones de comparación y el mismo enlace que el Brent (referencia
  27-feb). Como el promedio mensual del mes recién terminado lo publica el
  BCCh con desfase, la curva puede enlazar con el mes anterior.
- La columna "t" de las hojas CO y CL (`COA` / `CLA Comdty`) no se usa.

**Estrecho de Ormuz**:

- Buques diarios este→oeste y oeste→este (Bloomberg `TRHECCCD` /
  `TRHWCCCD Index`, manual: hoja "Hormuz").
- Barras apiladas y línea total.
- **Respaldo cuando la planilla de Bloomberg no está al día** (`sources/ormuz_ais.py`, corre en
  cada actualización diaria): los días hábiles posteriores al último dato de Bloomberg se
  completan con el promedio de tres rastreadores AIS (hormuz.now, hormuz.data-tracking.net y
  Windward), cada uno llevado al nivel de Bloomberg con la razón de los últimos 20 días hábiles
  en común (por dirección; Windward con un solo factor para el total porque tiene pocos días en
  común), redondeado a entero. Se eligió así (11-dic) porque en la prueba fuera de muestra
  (18-nov a 4-dic) hormuz.now ajustada con 20 días tuvo el menor error (1,5 buques/día vs 2,4 de
  repetir el promedio de Bloomberg), y promediar las tres modera los saltos que solo marca una
  fuente. No se encontró un gráfico público de Bloomberg que confirme los días estimados.
- **Día en curso** (pedido del 11-dic): si al actualizar ya pasaron al menos 6 horas del día UTC,
  el conteo parcial de cada rastreador (hormuz.now marca `partial_day`; data-tracking trae el día
  incompleto; Windward no publica el día en curso) se divide por la fracción del día transcurrida,
  se ajusta con los mismos factores y se promedia (`data/series/ormuz_ais/parcial.json`). Es un
  dato provisorio: en la actualización siguiente se recalcula, y una vez terminado el día se usa
  el conteo completo.
- Los estimados se guardan aparte (`data/manual/ormuz_estimado.json`, con los factores en
  "origen") y el gráfico los usa solo después del último dato de Bloomberg: **al importar la hoja
  "Ormuz" de Bloomberg, sus datos los reemplazan** (el importador además recalcula los factores).
  La fuente que se muestra en la lámina, el Excel y el dashboard sigue siendo "Bloomberg"
  (pedido del usuario). Las series de data-tracking (30 días) y Windward (8 días) se acumulan en
  `data/series/ormuz_ais/` para que el período en común con Bloomberg crezca.
- Tipo de dato (revisado 11-dic): **conteo diario, no media de 7 días**. Los gráficos de
  Bloomberg con estos datos ("Hormuz Traffic", Hormuz Tracker del 4-abr y 9-jun-2026) dicen
  "Note: Daily count of visible commercial ships based on AIS signals" y "Source: Vessel
  tracking data compiled by Bloomberg". En la serie importada, el total pasa de 65/58
  (27-feb-2026) a 1/5 (2-mar-2026): una media de 7 días no podría caer así en un día hábil.
  Además los valores son enteros y tan volátiles como un conteo diario. Este→Oeste
  (`TRHECCCD`) calza con "Inbound" (hacia el Golfo) y Oeste→Este (`TRHWCCCD`) con
  "Outbound". El subtítulo de la lámina original decía "(media 7 días)"; desde el 11-dic dice "(número diario)". La hoja "Ormuz"
  de la planilla Bloomberg trae además en F3:H7 la descripción de ambos tickers (BDP NAME,
  LONG_COMP_NAME, SECURITY_DES, CIE_DES), que el importador guarda en
  `data/manual/ormuz_tickers.json`.

## Inversión: catastro CBC (`charts/cbc.py`)

Ver `README.md` (historial CBC4 + PDF trimestral, ajuste por TCN observado del
BCCh al cierre de cada trimestre).

---

## Formato de las láminas

- **Plantillas**: `make_templates.py` toma el formato de cada gráfico de un
  deck de referencia (`referencias/`, `Laminas CBC 3T2026.pptx`) y lo
  normaliza:
  - colores de tema → RGB fijo;
  - Times New Roman con la escala de `style.py`;
  - título en dos párrafos (título / unidad);
  - ejes sin mínimos ni máximos fijos, sin datos viejos guardados;
  - celdas vacías como hueco (salvo Brent y WTI, que unen la curva con su
    enlace), y área de dibujo automática;
  - área del gráfico con relleno blanco, para que el fondo de la lámina no
    se vea detrás de gráficos chicos;
  - los gráficos tomados del informe usan, en la presentación, Arial negro
    y eje con un decimal, como el resto de las láminas.
- **Ejes de los gráficos de líneas**: el builder fija límites "redondos"
  (`util.axis_bounds`) para que no partan de 0.
- **Eje horizontal de tiempo** (`pptx.js` `ejeTiempo`, igual en la vista
  previa y en el dashboard; no en el informe, que conserva su formato):
  - todos los gráficos con fechas o meses en el eje (paridades, Ormuz,
    WTI/Brent y futuros, empleo, fiscal, forwards de inflación, proyecciones
    de tipo de cambio…) llevan los rótulos en diagonal a 45°, el mismo
    ángulo en todos (antes había verticales, horizontales y automáticos);
  - las fechas van en `mmm-aa` en español (`[$-340A]mmm-yy`, ene-26), también
    los datos diarios (paridades, Ormuz), que antes salían `d-mmm-aa` o en
    inglés (Jan-26), y los futuros (antes sólo el año);
  - un rótulo cada 1, 2, 3, 6, 12 o 24 meses: el menor paso que deja a lo más
    un rótulo cada ~32 pt del ancho del gráfico (p. ej. paridades en 2×2,
    cada 2 meses; empleo, cada 3; WTI desde 2018, cada 24);
  - si la leyenda de la plantilla iba superpuesta al pie, pasa abajo fuera
    del área del gráfico para no tapar los rótulos;
  - barras con datos diarios de días hábiles (Ormuz): el eje queda de
    categorías (`auto=0`), no de fechas, porque en un eje de fechas cada barra
    ocupa un día corrido y los fines de semana las adelgazan; se rotula en
    `mmm-aa` un dato de cada tantos como días hábiles tiene el paso
    (`tickLblSkip`), con un solo nivel de rótulos (`noMultiLvlLbl=1`);
  - el crecimiento del gasto rotula sus meses en minúscula (mar-26), como
    el resto.
- **Generador** (`artifact/pptx.js`, en el navegador):
  - escribe los datos en la plantilla y en la planilla embebida (fechas como
    fechas);
  - aplica el eje;
  - arma las tablas, de dos modos: por filas, o de estructura fija rellenada
    celda a celda.
- **Un gráfico solo en la lámina** no ocupa todo el marco: va centrado en la
  lámina, con el tamaño de las láminas originales (`style.LAYOUT["uno"]`:
  7,45 × 3,75 M EMU, la mediana de los gráficos únicos de Laminas 09-10,
  11-11 y 13-11-2026). De 2 a 6 gráficos se reparten en el marco.
- **Rótulos de datos de barras**: si al ancho del gráfico no caben (cada uno
  necesita unas 2 veces el tamaño de letra y el área de trazado es ~85% del
  ancho), se quitan los de esas series. Pasa, por ejemplo, con el crecimiento
  del gasto (8 meses × 3 series) en una lámina de 2 o más gráficos o en el
  informe; solo en la lámina, los conserva. La vista previa aplica la misma
  regla.
- **Números que van siempre** (`rotulos_siempre`: crecimiento del gasto e
  incidencias del IPC): no se quitan aunque no quepan, y van en negrita.
  - Barras: horizontales, encima de las positivas y debajo de las negativas
    (sobre el fondo, no sobre el color), en gris oscuro; si no caben, algo más
    chicos (mínimo 7 pt). Si dos números vecinos de una misma categoría se
    tocarían (barras angostas y valores parecidos, p. ej. 2.3 y 2.8 en
    sep-26), el de la barra más larga se aleja del eje lo justo
    (`empujesBarras`, con el gapWidth/overlap del gráfico), sin línea guía.
  - Línea del IPC total: sin recuadro; para ubicar los números con certeza
    se fijan el eje (paso 1/2/5, con espacio arriba y abajo para los números)
    y el área de trazado. Cada número busca, en orden, encima, arriba a la
    derecha, arriba a la izquierda, debajo y abajo a cada lado (alejándose de
    a un cuarto de línea), y queda en el primer lugar donde no lo cruza la
    línea, no toca otro número y tiene detrás un solo color (`rotuloLinea`):
    en los valles va debajo y en las pendientes fuertes en diagonal. El texto
    va en blanco o negro según la barra que tenga detrás (luminancia: blanco
    sobre azul y gris, negro sobre amarillo) y con el color normal sobre el
    fondo.
  - Nunca "-0.0": un negativo que redondea a cero usa el formato "0.0;0.0"
    en ese punto (sin cambiar el dato); en la tabla de incidencias, "0.00".
  - La vista previa y el dashboard hacen lo mismo.
- **Títulos de las proyecciones de tipo de cambio**: los 15 en una línea y
  del mismo tamaño, el que deja caber al más largo ("Peso colombiano
  (USDCOP)", "Dólar canadiense (USDCAD)") en el 75% del ancho del gráfico
  (PowerPoint parte el título pasado ~80%): 10 pt con 5 gráficos por lámina
  (`titulos_familia`, `tamTituloUnaLinea`, medido con las métricas de Arial
  negrita). Con menos gráficos por lámina vuelven a 12 pt.
- **Todo en Arial**: al armar la presentación, las fuentes del tema (Aptos)
  pasan a Arial y cualquier fuente explícita de láminas, gráficos, patrón y
  diseños también (las tablas de forwards e incidencias venían en "Scotia" y
  el patrón en Verdana; `todoArial`). La vista previa de las láminas usa
  Arial. El informe conserva su tipografía.
- **Número en el último dato**: una línea con un solo rótulo suelto en la
  plantilla (el 2026 del balance efectivo acumulado, que marcaba sep) lo
  lleva en el último dato disponible (`rotuloAlUltimo`; en el dashboard,
  `labels_last`).
- **Flecha azul de la lámina**: el diseño trae una flecha a la izquierda
  (x 116 813 a 378 840 EMU, a la altura del contenido). Un gráfico o tabla
  que empieza sobre ella, con fondo blanco, la tapaba dejando asomar una
  franja azul delgada (la "línea vertical" del primer gráfico de paridades);
  ahora ese elemento parte en el borde izquierdo de la flecha y se ensancha
  lo mismo, de modo que la cubre entera (`sinAsomarMarca`, también en la
  vista previa).
- **Tablas junto a gráficos**: las columnas se ensanchan lo necesario para
  que ningún texto pase a una segunda línea (estimado con Arial), hasta el 90%
  de su espacio en la lámina; si con el ancho de la plantilla no cabe, cada
  columna toma lo justo y el sobrante se reparte entre las de números.
- **Tabla de incidencias del IPC en la presentación**: con el formato de la
  tabla de forwards de inflación (encabezado azul, filas sin relleno, total en
  negrita; plantilla `ipc_forwards_tabla`, por filas) y encabezado
  "Incidencia m/m (ppts)", nov-26, dic-26 (p). En el informe mantiene su
  plantilla propia (`mode_informe: fill`).
- **Vista previa**: la leyenda dibuja las líneas como trazo (punteado si la
  serie lo es) y las barras como cuadrado, como PowerPoint. En las tarjetas
  del dashboard se ocultan los rótulos que se encimarían, y la torta deja
  espacio entre sus rótulos y la leyenda.

## Fuentes y notas al pie (lámina 10-dic)

Las fuentes de la presentación, del Excel descargable y de las tarjetas del dashboard son las
cortas que fijó el usuario en `Presentación_10122026.pptx` (sin fechas ni detalles). Se
mantienen tal cual aunque alguna no sea la fuente exacta de los datos; los datos se siguen
actualizando con las fuentes disponibles (Bloomberg, BCCh, Yahoo, INE, ENAP, BIS…):

| Láminas | Fuente |
|---|---|
| Proyecciones de tipo de cambio (15) | `*Aumento indica …. Fuente: Bloomberg.` (con el peso por BCCh/FRED: `Fuente: BCCh y FRED.`) |
| Paridades y tabla de tipos de cambio | `… Fuente: Bloomberg.` |
| TCR | igual que antes (mes del estimado dinámico). `Fuente: BIS.` |
| Fiscal (4 gráficos) | `Fuente: Elaboración propia en base a Dipres y BCCh.` (sin la nota del PIB nominal) |
| Forwards de inflación (tabla y gráfico) | `Fuente: Bloomberg e INE.` |
| Tabla IPC e incidencias | `Fuente: INE y Valtin.` |
| Combustibles | `Fuente: ENAP.` |
| Brent/WTI con futuros y Ormuz | `Fuente: Bloomberg.` |
| Empleo | nota de informalidad + `Fuente: INE.` |
| Proyecciones de PIB | `…; BCCh: punto medio del rango del IPoM[; diciembre 2026 en base a IPoM de septiembre]. Fuente: FMI, BCCh (IPoM y EEE), Bloomberg.` — la cláusula entre corchetes aparece sola cuando el IPoM del último trimestre aún no sale |

El texto detallado anterior (fechas de corte, origen de cada tramo del petróleo, nota del PIB
nominal, notas de la mediana de analistas…) queda en `source_informe` de cada gráfico y lo usa
sólo el Informe de Inflación (`buildInforme`: `spec.source_informe || spec.source`). La
presentación base guardada (`config/base`, lámina 11) quedó con `Fuente: INE y Valtin.`

## Excel de gráficos (`artifact/pptx.js`, `buildExcel` / `buildExcelInforme`)

- Se arma primero el PowerPoint (presentación o informe) y se toma de él cada
  gráfico tal como quedó: el mismo XML (plantilla, colores, fuentes, ejes,
  títulos) y el mismo tamaño en EMU. Sólo cambian los rangos de las series,
  que apuntan a los datos escritos en la misma hoja (valores, sin fórmulas).
- Presentación: una hoja por lámina, con los gráficos en su posición relativa
  y la leyenda compartida dibujada igual (líneas y textos nativos).
- Informe: una hoja por figura o tabla. El área de esos gráficos es
  transparente en el informe; en el Excel se rellena con el color que queda
  detrás (página `E8EDF2`, tarjeta `6699FF`, de `style.INFORME`).
- Tablas: Excel no admite tablas de PowerPoint como dibujo, así que se
  escriben en celdas con su formato. Los números se convierten a número con
  su formato; el separador decimal se deduce de cada tabla. En una lámina con
  tabla y gráficos, las celdas de la tabla van dentro del dibujo, en la fila y
  columna más cercanas a su posición en la lámina; los datos de los gráficos
  van debajo, en columnas que la tabla no usa (no cambian su ancho).
- Nombre por defecto de la presentación: `Presentación_ddmmaaaa` con la fecha
  de la descarga (el Excel: `Presentación_ddmmaaaa - gráficos.xlsx`); si se
  escribe un nombre en "Nombre del archivo", se usa ése.
- Verificación de la presentación base (9-dic-2026, 13 láminas, 30 gráficos y
  2 tablas): el PowerPoint valida, se revisó cada lámina convertida a PDF, y
  cada hoja del Excel muestra sus gráficos y tablas en su lugar, con números
  como números (formatos `#,##0`, `0.0`, `0.00`, fechas `mmm-yy`).
- Verificación: los 28 gráficos de una presentación y un informe de prueba
  son idénticos a los del PowerPoint (salvo los rangos), y las hojas,
  dibujos y gráficos validan contra el esquema OOXML.

## Gráficos en la planilla de Bloomberg (`bloomberg_graficos.py`)

La planilla `bloomberg/Datos Bloomberg - Dashboard Valtin.xlsx` trae, además de
las pestañas con fórmulas de Bloomberg, una pestaña "G. ..." por gráfico de la
presentación que sale de Bloomberg. Cada una calcula con fórmulas de Excel lo
mismo que el dashboard (probado con los datos al 14-dic: las mismas cifras en
todos los puntos) y trae el gráfico nativo con el XML de la plantilla original
(`templates/charts`), con sus series apuntando a esas celdas:

| Pestaña | Gráficos | Datos | Regla |
|---|---|---|---|
| G. Paridades | 4 regiones | FX diario | Índice = 100 en el cierre en o antes del 1-ene del año del último dato; el título lleva el año (celda enlazada) |
| G. Tipos de cambio | tabla | FX diario | Spot y var. % contra el cierre en o antes de 7 días, 1, 3, 6 y 12 meses (EDATE) y el 31-dic anterior; rojo = depreciación |
| G. Proyecciones TC | 15 | FX <par> | Última exportación FXFC y la anterior ("1 mes", celda de rezago); spot y 4 trimestres; forward y mediana de los pronósticos hechos en el mes de la exportación (como la hoja "Resumen") |
| G. Petróleo | Brent y WTI | Brent, CO, WTI, CL | Cierre de mes del primer contrato (meses terminados); curvas de hoy, hace 1 mes y la de referencia (27-feb-2026, celda amarilla), cada contrato en su mes de entrega (CO: mes + n + 1; CL: según vencimiento) y enlazadas con el cierre del mes anterior |
| G. Ormuz | 1 | Ormuz | Días con dato de los últimos 180 |
| G. IPC forwards | gráfico y tabla | MINF e índice del INE | Var. a/a efectiva con el índice del INE (celdas amarillas), completado con CNPINSMO (la var. m/m publicada, el día siguiente a la publicación) hasta que se escriba el oficial; curvas encadenadas sobre el último IPC conocido a su fecha (sin el día de publicación del IPC) |
| G. PIB | 1 | PIB consenso | Bloomberg: último dato del ticker ECFC dentro de cada trimestre; EEE, FMI y BCCh escritos (celdas amarillas) |

Las filas sobrantes al final de una serie de fechas repiten la última fecha con
#N/A (el eje no se alarga y la línea no cae a cero). Las fórmulas que buscan
filas en las exportaciones FXFC (MAX/LARGE/MEDIAN con IF) son matriciales. Los
gráficos se agregan después de guardar con openpyxl (`inyectar`): dibujo por
pestaña, relaciones y tipos de contenido; el XML pasa el esquema de DrawingML.

## Láminas agrupadas (`secciones.py`)

Conjuntos de gráficos que van juntos, con la posición exacta de cada gráfico
tomada de la presentación de referencia. Para tipo de cambio se usan las
láminas 3 a 9 de `referencias/Laminas 13112026.pptx`:

| Lámina | Contenido | Disposición |
|---|---|---|
| Proyecciones Latam | USDCLP, USDBRL, USDCOP, USDMXN, USDARS | 5 gráficos en fila + leyenda compartida, dibujada en PowerPoint con líneas y textos (`secciones.LEYENDAS`), nítida a cualquier zoom |
| Proyecciones desarrollados y Asia | EURUSD, GBPUSD, DXY, USDCNY, USDJPY | Igual |
| Proyecciones otros | USDKRW, USDCAD, USDSEK, USDDKK, USDNOK | Igual |
| Paridades | Desarrollados y Otros desarrollados arriba, Latam y Asia abajo | 2×2 |
| Tabla de tipos de cambio | | Caja original |
| TCR 5 años y TCR 10 años | | Gráfico centrado |

- **Notas largas**: en el `source` de un gráfico, "\n" separa párrafos y
  `**texto**` va en negrita (un "*" suelto es texto). Si la nota no cabe en
  la caja del layout (2 líneas), `fuenteLayout` estima sus líneas (Arial
  10 pt, ~0,5 em por carácter, interlineado 90%), sube la caja y acorta el
  área de los gráficos; igual en la vista previa. Si la lámina junta varios
  gráficos, las notas se unen en un solo párrafo.
- **Nota al pie**: cada lámina lleva la nota del deck (por ejemplo, "*Aumento
  indica apreciación. Para Yuan y Yen, aumento indica depreciación."), seguida
  de las fuentes de sus gráficos.
- **Agregar otra sección**: una entrada en `SECCIONES` con sus cajas (EMU) y
  correr el export.

### Organizar la presentación (`app.js`, organizador de láminas)

- Cada lámina es una fila: miniatura de cómo queda y, al lado, una ficha por
  gráfico. Lo principal es ubicar los gráficos; los textos van aparte.
- **Arrastrar y soltar** (mouse, lápiz o dedo; eventos de puntero, funciona en
  Safari de iPad):
  - una ficha sobre otra ficha: queda antes o después de ella (marca azul);
  - una ficha sobre otra lámina: va al final de esa lámina;
  - una ficha en el espacio entre dos láminas: crea una lámina nueva ahí;
  - una lámina por su asa ⠿: se mueve a otra posición.
  Cerca del borde del panel, la lista se desplaza sola.
- **Teclado**: con una ficha enfocada, las flechas la mueven (al pasar el
  primer o último lugar cambia de lámina) y Supr la quita.
- **Reglas**: una lámina admite hasta 6 elementos (gráficos o tablas). Una
  tabla se puede arrastrar junto a gráficos (p.ej. la tabla de forwards de
  inflación mensual al lado del gráfico de forwards): ocupa su caja de la
  disposición automática a su tamaño natural (sólo se achica si no cabe),
  centrada a lo ancho y alineada arriba, igual en la vista previa y en el
  PowerPoint; en el Excel sus celdas van junto a los datos de los gráficos.
  Las fuentes de la lámina se combinan ("Fuente: INE, Bloomberg, al …" +
  "Fuente: Bloomberg, al …" → "Fuente: INE y Bloomberg, al …"; sólo si tienen
  la misma fecha). **+ Presentación** sigue poniendo una tabla sola en lámina nueva.
  Si una lámina de sección cambia de gráficos, pierde la disposición original
  y usa la automática.
- **Presentación base**: una presentación modelo (orden, agrupación y textos
  de las láminas, y los parámetros de cada gráfico), guardada en la base de
  datos compartida del dashboard (`config/base`) y en el navegador.
  **Crear presentación base** la arma completa con los datos del día (si hay
  una presentación en curso, pide confirmar antes de reemplazarla).
  **Guardar como base** convierte la presentación actual en la base. Ambos
  botones están en la pestaña superior **Presentación** y arriba del panel
  "Presentación Valtin". En cada pestaña de gráficos, el panel "Como en las
  bases" (**+ Presentación en orden base**) agrega, después de la lámina
  activa, las láminas de la base que tienen algún gráfico de esa pestaña, en
  el mismo orden. La primera vez que se abre esta versión, si no hay base, la
  presentación en curso pasa a serlo; además, en la lámina de forwards de
  inflación, la tabla queda a la izquierda del gráfico.
- **Contenido de la base (10-dic-2026, 15 láminas)**: tras "Forwards de
  inflación" se agregaron dos láminas tomadas del Informe de Inflación:
  "IPC de noviembre y proyección de diciembre" (tabla de incidencias por
  división `inf_tabla_ipc` + incidencias m/m de volátiles, SV bienes y SV
  servicios `inf_incidencias_sv`, fuente "INE (vía BCCh); proyección de
  diciembre e incidencias: Valtin") y "Precios de combustibles"
  (`combustibles`, gasolina 93, 97 y diésel desde inicio de año). Con
  **Crear presentación base** salen solas, con los datos del día.
- **Combustibles**: el nivel de cada jueves es el del jueves anterior más la
  variación del informe semanal de ENAP del miércoles (`sources/enap.py`).
  El informe del 9-dic-2026 trae $0,0 en las tres, así que el 10-dic repite
  el nivel del 3-dic. La nota dice hasta qué jueves llegan los precios.
- **Rótulos por punto de las plantillas**: en una serie rotulada entera, los
  rótulos sueltos por punto que traía la plantilla (corridos a mano o en otro
  color, ajustados a los datos originales) se quitan; antes, en las
  incidencias del IPC, uno salía casi blanco y otros desplazados.
- **Presentación e informe con el mismo peso**: salen del mismo dashboard, así
  que cada tarjeta tiene **+ Presentación** y **+ Informe** con el mismo
  estilo (más **+ Nueva lámina**), y cada documento tiene su base, sus botones
  en su pestaña superior y en su panel, y su botón "en orden base" en cada
  pestaña de gráficos. Agregar a uno abre su panel; al abrir el dashboard ya
  no se cambia solo al panel del informe cuando llega un informe guardado
  nuevo (se carga en su editor y se avisa).
- **Informe base**: como la presentación base, pero del Informe de Inflación
  (figuras, orden, secciones y qué párrafos van incorporados), en
  `config/base_inf` y en el navegador. **Crear informe base** lo arma con los
  datos de hoy: los párrafos y viñetas de cada figura vuelven a ser los
  propuestos del día (un texto editado a mano no se arrastra), los de Política
  Monetaria propuestos se renuevan y los párrafos escritos a mano se
  conservan; el título y el archivo quedan en los del mes en curso.
  **+ Informe en orden base** agrega al final las figuras de la base que son
  de esa pestaña. La primera vez, si no hay informe base, el informe en curso
  pasa a serlo.
- **Textos**: el botón de cada lámina abre título, títulos y subtítulos de los
  gráficos, subtítulo de la lámina, mensaje clave y fuente.
- **+ Presentación** sigue llenando la lámina activa (marcada en azul) hasta
  "Gráficos por lámina nueva"; **Reorganizar** reparte con esa cantidad sólo
  las láminas sueltas (las secciones agrupadas no cambian).
- **Panel ancho / angosto**: botón en la cabecera; con más ancho, la miniatura
  crece.

## Agregar un gráfico nuevo

1. Agregar el gráfico de referencia a `referencias/` (el .pptx con su formato)
   y registrarlo en `make_templates.py`. Luego correr
   `python3 dashboard/make_templates.py`.
2. Escribir su builder en `charts/<tema>.py` (devuelve un spec: categorías,
   series, títulos, fuente) y validarlo contra el Excel.
3. Agregar su ficha en `charts/__init__.py` (tema por defecto y parámetros
   con sus opciones).
4. Si tiene datos manuales, agregar su hoja a `importar_excel.py`.
5. Correr `python3 dashboard/update.py` y republicar
   `artifact/dist/index.html`.
