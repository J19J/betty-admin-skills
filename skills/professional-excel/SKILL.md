---
name: professional-excel
description: Crea, consolida, limpia, formatea y revisa libros de Excel (.xlsx) y archivos CSV para trabajo administrativo en español, de modo que parezcan hechos por un profesional y no por una IA. Úsala cuando pidan un Excel, una hoja de cálculo, un cuadro, una matriz, un consolidado, un informe de ejecución presupuestal, un tablero de indicadores con semáforo, unir varios archivos mensuales, limpiar una base de datos, "dejar presentable" o "poner bonito" un Excel, o revisar un libro antes de enviarlo. No la uses si el entregable es un documento de Word, una presentación o un análisis que no termina en una hoja de cálculo.
license: MIT
---

# professional-excel

Un libro profesional se reconoce por tres cosas: quien lo recibe puede cambiar un dato y todo se recalcula, puede rastrear cada cifra hasta su origen, y puede imprimirlo sin arreglar nada. Esta skill fija las reglas para lograrlo y trae tres scripts que hacen la parte mecánica.

## Flujo de trabajo

1. Entender el encargo: quién lo va a leer, qué decisión apoya, qué periodo cubre, de dónde salen los datos.
2. Si hay varios archivos de origen, consolidarlos con `scripts/consolidar.py`. Nunca editar los originales.
3. Construir el libro con openpyxl: hojas de cálculos, supuestos y resumen, todo con fórmulas.
4. Dar formato con `scripts/formatear_libro.py`.
5. Verificar con `scripts/verificar_libro.py` y mirar el resultado como imagen. No se entrega nada sin este paso.

```bash
python scripts/consolidar.py enero.csv febrero.csv marzo.xlsx --salida libro.xlsx --marca marca.json
python scripts/formatear_libro.py libro.xlsx --en-sitio --marca marca.json --hojas Cálculos Supuestos
python scripts/verificar_libro.py libro.xlsx
```

Las rutas de los scripts son relativas a la carpeta de esta skill. `--marca` recibe el JSON de identidad compartido del repositorio (`marca/marca.ejemplo.json`): colores, tipografía, tamaño de página, moneda y configuración regional. Sin `--marca` se usan valores sobrios por defecto.

Si el agente no puede ejecutar scripts, las reglas de este documento siguen valiendo: se aplican a mano y la lista de verificación del final se recorre punto por punto.

## Datos: consolidar y limpiar sin alterar los originales

- Los archivos que entrega el usuario son evidencia. Se leen, no se modifican, no se sobrescriben y no se "arreglan" en el sitio.
- El libro conserva una hoja `Datos_crudos` con todas las filas tal como llegaron, con el archivo y la fila de origen.
- La hoja `Datos` es la versión limpia sobre la que se calcula. También lleva las columnas `Origen` y `Fila origen`.
- La hoja `Limpieza` registra cada cambio: archivo, fila, columna, tipo de cambio, valor original, valor final y motivo. Si un cambio no está en el registro, no se hizo.
- Cambios admitidos sin consultar: recortar espacios, convertir a número o fecha un texto que claramente lo es, descartar filas totalmente vacías, retirar duplicados exactos.
- Cambios que no se hacen nunca por cuenta propia: rellenar un vacío, estimar un valor faltante, corregir una cifra que "parece" errada, unificar nombres parecidos. Se anotan y se le preguntan al usuario.
- Un dato faltante queda vacío y se menciona en el resumen. Un cero y un vacío no son lo mismo.

`consolidar.py` hace todo lo anterior: acepta CSV (detecta delimitador y codificación) y XLSX con los mismos encabezados aunque vengan en otro orden, se detiene si la estructura no coincide, y comprueba con huella SHA-256 que las entradas no cambiaron. Opciones útiles: `--clave` para definir qué columnas identifican un registro duplicado, `--conservar-duplicados` para solo señalarlos, `--hoja` para elegir la hoja de los XLSX.

Lea el resumen que imprime. Si una columna numérica quedó como texto, el registro dice cuántos valores lo impidieron; eso se resuelve con el usuario, no a la fuerza.

## Estructura del libro

| Hoja | Contenido | Regla |
|---|---|---|
| Resumen | Lo que lee la gerencia: cifras clave, tabla principal, indicadores, un gráfico | Solo fórmulas que leen de Cálculos y Supuestos. Cabe en una página impresa |
| Datos | Registros limpios, una fila por registro, una columna por variable | Sin totales, sin filas en blanco, sin celdas combinadas |
| Cálculos | Agregaciones y cruces | Cada tabla con su título y una fila en blanco entre tablas |
| Supuestos | Metas, tasas, umbrales y parámetros | Cada supuesto en su celda, con rótulo y fuente |
| Limpieza y Datos_crudos | Trazabilidad | No se editan |
| Notas | Fuentes, fecha de corte, convenciones y advertencias | Texto corto, sin relleno |

La primera hoja es el Resumen. Los nombres de hoja dicen qué contienen; nunca Sheet1 ni Hoja1. Un libro pequeño puede unir Cálculos y Resumen, pero los supuestos y las notas de fuente siempre tienen lugar propio.

## Fórmulas vivas

- Todo lo que se puede calcular se escribe como fórmula: `ws["C12"] = "=SUM(C4:C11)"`, nunca el número que calculó Python.
- Ninguna constante dentro de una fórmula. `=C5*Supuestos!$B$4`, no `=C5*1.19`.
- Los denominadores que pueden ser cero se protegen: `=IF(B5=0,0,C5/B5)`.
- Las agregaciones sobre Datos usan columnas completas (`=SUMIFS(Datos!$G:$G,Datos!$D:$D,$A5)`) para que una fila nueva entre sola.
- Las fórmulas se escriben con nombres en inglés y coma como separador; Excel las muestra en el idioma de quien abre.
- Preferir funciones que LibreOffice también calcula: `SUMIFS`, `COUNTIFS`, `INDEX`, `MATCH`, `IFERROR`, `SUMPRODUCT`. Evitar `XLOOKUP`, `FILTER`, `UNIQUE`, `SORT` y `LET`: sin recálculo verificable no hay entrega.
- Los porcentajes se guardan como fracción (0,95 con formato de porcentaje), nunca como 95.
- Incluir controles de consistencia: dos caminos al mismo total y una celda con la diferencia, que debe ser cero.
- openpyxl no calcula. El archivo recién escrito no tiene resultados guardados hasta que Excel o LibreOffice lo abren; por eso el recálculo del paso de verificación es obligatorio.

## Dato proporcionado, dato calculado y supuesto

Quien lee debe saber qué le entregaron, qué se calculó y qué se supuso.

| Tipo | Dónde va | Cómo se distingue |
|---|---|---|
| Dato proporcionado | Datos, o celdas de entrada en Cálculos | Texto azul cuando convive con fórmulas |
| Dato calculado | Cálculos y Resumen | Texto oscuro normal; siempre fórmula |
| Supuesto | Supuestos | Valor en azul, con rótulo y columna de fuente o justificación |

La convención se explica en la hoja Notas. Un supuesto sin fuente se rotula como criterio del área o del autor; no se presenta como dato. Una cifra que nadie entregó no se inventa: se deja la celda de entrada vacía y marcada, y se pide.

## Formato

`formatear_libro.py` aplica esto a cada tabla que detecta, sin tocar valores ni fórmulas (compara el contenido antes y después y falla si algo cambia):

- Encabezados en negrilla, texto blanco sobre el color de marca, con ajuste de línea. Una sola fila de encabezado.
- Anchos ajustados al contenido real, con mínimo y máximo. Los textos largos se ajustan en varias líneas.
- Texto a la izquierda, números a la derecha, fechas centradas. El encabezado se alinea igual que su columna.
- Formato de número por tipo de columna: moneda con el símbolo y los decimales de la moneda de la marca (pesos colombianos sin decimales), enteros con separador de miles, porcentajes con un decimal, fechas `dd/mm/aaaa`, códigos e identificadores sin separador de miles.
- Bandas alternas muy suaves y líneas finas horizontales. Sin cuadrícula negra en todas las celdas.
- Fila de total en negrilla con línea superior.
- Paneles inmovilizados bajo el encabezado y filtro automático en tablas de datos.
- Impresión: tamaño de página de la marca, orientación según el ancho, ajuste a una página de ancho, encabezados repetidos en cada página, área de impresión definida, pie con organización y "Página X de Y".

Sobre separadores regionales: dentro del archivo el formato se escribe siempre como `#,##0.00`. El script añade el identificador regional de la marca (por ejemplo `[$-240A]` para es-CO), con lo que LibreOffice y los PDF muestran punto de miles y coma decimal. Excel de escritorio usa la configuración regional del equipo. Nunca escribir `#.##0,00` en el código de formato ni convertir números a texto para forzar los separadores.

El script respeta los formatos de número y colores de fuente que ya existan (`--forzar-formatos` los reemplaza). Use `--hojas` o `--excluir` para dejar por fuera hojas con diseño propio, como el Resumen. La hoja Resumen se diseña a mano: título, línea con organización y periodo, unidad de las cifras, fecha de corte y, al pie, fuente y salvedades.

Las celdas combinadas solo se admiten en títulos fuera de las tablas. Dentro de una zona de datos rompen filtros, ordenamientos y sumas.

## Gráficos

Un gráfico por mensaje, y solo si dice algo que la tabla no deja ver de inmediato.

- El título dice el hallazgo, no el tema: "Mercadeo y Logística superaron su presupuesto", no "Presupuesto vs. ejecutado". Si los datos cambian, el título se revisa.
- Barras y columnas con el eje desde cero, siempre. Truncar el eje exagera diferencias.
- Sin 3D, sin sombras, sin degradados, sin bordes redondeados.
- Torta solo para partes de un todo y con cinco porciones o menos; con más, barras horizontales ordenadas.
- Dos o tres colores de la marca. Un color neutro para la referencia (presupuesto, meta) y el primario para el dato que importa.
- Unidades en el eje ("Millones de pesos"), cuadrícula gris clara, leyenda abajo, sin doble eje salvo necesidad real.
- El gráfico lee sus datos de celdas del libro, no de valores incrustados.
- En openpyxl: `chart.roundedCorners = False`, `overlay = False` en título y leyenda, `x_axis.delete = False`, `y_axis.delete = False` y `y_axis.scaling.min = 0`. Sin esto Excel puede ocultar los ejes o montar el título sobre las barras.

## Indicadores con semáforo

Cada indicador ocupa una fila con cinco columnas: indicador, meta, resultado, cumplimiento y semáforo.

- Meta: referencia a una celda de Supuestos.
- Resultado: fórmula sobre Cálculos.
- Cumplimiento: `=IF(meta=0,0,resultado/meta)`. Si menos es mejor (días de trámite, quejas), se invierte: `meta/resultado`, y se dice en una nota.
- Semáforo: fórmula que devuelve la palabra, con umbrales tomados de Supuestos: `=IF(D5>=Supuestos!$B$8,"Verde",IF(D5>=Supuestos!$B$9,"Amarillo","Rojo"))`.
- El color lo pone un formato condicional sobre la palabra, en tonos apagados (fondo claro, texto oscuro). La palabra se conserva para que se entienda impreso en blanco y negro.
- Bajo la tabla, una línea con la regla: qué es cumplimiento y desde qué valor cambia el color.

Pocos indicadores bien definidos valen más que quince. Cada uno debe poder explicarse en una frase y recalcularse desde la hoja Datos.

## Delatores de IA en hojas de cálculo

| Delator | Qué hacer |
|---|---|
| Totales y porcentajes escritos como números fijos | Fórmulas, siempre |
| Columnas con el ancho por defecto, texto cortado o `#####` | Ajustar anchos al contenido |
| Hojas llamadas Sheet1, Hoja1 o Sheet | Nombres que describen el contenido |
| Colores estridentes, arcoíris, un color por columna | Paleta de la marca: un color principal y grises |
| Cifras redondas que nadie entregó (10.000.000, 25 %) | No inventar. Si es un ejemplo o una estimación, rotularlo como tal |
| Fechas y números guardados como texto | Tipos reales con formato de celda |
| Encabezados genéricos (Columna1, Valor, Dato) o en inglés | El nombre que usa el área, con unidad si aplica |
| Bordes gruesos en todas las celdas | Líneas finas horizontales |
| Emojis, flechas o símbolos decorativos en celdas y títulos | Texto simple |
| Fila de notas largas y obvias ("Esta tabla muestra...") | Notas solo para fuente, fecha de corte y salvedades |
| Decimales inútiles en moneda, porcentajes con cuatro decimales | Precisión acorde con el uso |
| Celdas combinadas para "centrar bonito" dentro de los datos | Sin combinar en zonas de datos |
| Datos de muestra que suman perfecto o crecen en línea recta | Usar los datos reales; nunca completar con cifras plausibles |
| Gráfico titulado "Gráfico 1" o con el nombre de la serie | Título con el hallazgo |
| Todo en una sola hoja, con supuestos metidos en las fórmulas | Estructura de hojas de esta skill |

## Verificación obligatoria antes de entregar

1. Ejecutar el verificador. Recalcula con LibreOffice sobre una copia y nunca modifica el archivo.

   ```bash
   python scripts/verificar_libro.py libro.xlsx            # informe en texto
   python scripts/verificar_libro.py libro.xlsx --json     # para procesar
   ```

   Hallazgos graves (código de salida 1): errores de fórmula (`#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`), totales escritos como constante bajo una columna sumable, números o fechas guardados como texto, celdas combinadas en zonas de datos, columnas con datos y sin encabezado. Advertencias (código 0, o 1 con `--estricto`): nombres de hoja por defecto, anchos por defecto, tablas largas sin paneles, libro sin fórmulas. Las hojas `Datos_crudos` y `Limpieza` guardan valores originales y quedan exentas de la revisión de texto; otras se declaran con `--hojas-crudas`.

2. Con hallazgos graves no se entrega. Se corrige la causa y se vuelve a ejecutar hasta obtener "sin hallazgos".
3. Que el verificador pase prueba que las fórmulas calculan, no que estén bien. Comprobar a mano dos o tres cifras contra los datos de origen y revisar que los controles de consistencia den cero.
4. Mirar el Resumen como lo verá el destinatario:

   ```bash
   soffice --headless --convert-to pdf --outdir salida libro.xlsx
   pdftoppm -r 110 -png -f 1 -l 1 salida/libro.pdf salida/resumen
   ```

   Revisar en la imagen: nada cortado ni con `####`, cabe en una página, títulos legibles, gráfico con ejes y leyenda, separadores de miles y decimales del país.
5. Decir en la entrega lo que no quedó resuelto: datos faltantes, supuestos sin fuente, filas descartadas, y si no se pudo recalcular.

Si LibreOffice no está instalado, el verificador lo avisa y revisa con los valores guardados; en ese caso hay que decir que las fórmulas no se recalcularon. Un archivo escrito con openpyxl no trae resultados guardados: Excel y LibreOffice los calculan al abrir, pero los visores que no calculan (vista previa del correo o del teléfono) muestran las fórmulas vacías. Si el destinatario lo verá así, entregue la copia que produce `--salida-recalculada` y revísela como imagen, o adjunte el PDF del Resumen.

## Ejemplo completo

`ejemplos/` contiene un caso ficticio de ejecución presupuestal trimestral por centro de costo:

- `entradas/`: tres reportes mensuales (dos CSV con delimitadores distintos y un XLSX) con defectos reales: espacios sobrantes, una fila en blanco, una fila repetida, cifras con separador de miles, una fecha como texto y un valor sin reportar.
- `ejecucion_presupuestal_T3_2026.xlsx`: el libro resultante, con Resumen (cifras, tabla, indicadores con semáforo y gráfico), Datos, Cálculos, Supuestos, Limpieza, Datos_crudos y Notas.
- `resumen_vista_previa.png`: la hoja Resumen tal como se imprime.
- `contraejemplo_con_delatores.xlsx`: libro con los defectos habituales, que el verificador rechaza.
- `construir_ejemplo.py`: reconstruye todo lo anterior con los tres scripts. Sirve de plantilla para libros nuevos.

## Dependencias y portabilidad

- Python 3.9 o superior y `openpyxl` (`pip install openpyxl`). Los scripts no usan pandas ni conexión a internet.
- LibreOffice (`soffice` en el PATH) para recalcular y convertir a PDF. Opcional para formatear, necesario para una verificación completa.
- `pdftoppm` (paquete poppler-utils) para convertir el PDF en imagen.
- Los scripts son de línea de comandos y no dependen de ningún agente en particular. Cada uno explica sus opciones con `--help`.
- Formatos: lee `.xlsx`, `.xlsm` y `.csv`. No lee `.xls` antiguo; hay que convertirlo antes (`soffice --headless --convert-to xlsx archivo.xls`).
- Al guardar con openpyxl un libro ajeno se pierden cuadros de texto, formas y segmentaciones de datos. Si el libro los tiene, avisar antes de formatearlo y trabajar sobre una copia.

Las fuentes consultadas y lo que se adaptó de cada una están en `FUENTES.md`.
