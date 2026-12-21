# Formato de la especificación JSON

`scripts/generar_docx.py` recibe un archivo JSON con el contenido del documento. Los
ejemplos completos están en `ejemplos/`. Las rutas de imágenes se resuelven respecto de la
carpeta donde está la especificación; la ruta del logo, respecto de la carpeta del archivo
de marca.

## Raíz

| Campo | Obligatorio | Contenido |
|---|---|---|
| `tipo` | Sí | `informe_gestion`, `informe_ejecutivo`, `memorando`, `acta` o `propuesta` |
| `metadatos` | Sí | Datos del documento; varían por tipo (ver abajo) |
| `resumen` | No | Lista de bloques que va antes de las secciones (informes y propuestas) |
| `cuerpo` | No | Lista de bloques sin título; es el texto de un memorando |
| `secciones` | Sí, salvo que haya `cuerpo` | Lista de secciones |
| `compromisos` | No | Solo actas: lista de `{compromiso, responsable, fecha}` |
| `firmas` | No | Lista de `{nombre, cargo, rol}`; se disponen en dos columnas |
| `opciones` | No | Ajustes de diseño (ver abajo) |

## Metadatos

Comunes a informes y propuestas: `titulo` (obligatorio), `subtitulo`, `titulo_corto` (va en
el encabezado de página), `periodo`, `destinatario`, `autor`, `cargo`, `fecha`, `version`,
`codigo`.

Memorando: `para`, `de`, `fecha` y `asunto` son obligatorios; `numero` es opcional. `para` y
`de` aceptan un texto, un objeto `{nombre, cargo}` o una lista de ellos. `despedida` cambia
el "Atentamente," que precede a la firma.

Acta: `titulo` (nombre del comité o de la reunión) y `fecha` son obligatorios. Opcionales:
`numero`, `hora_inicio`, `hora_fin`, `lugar`, `convoca`, `asistentes` (lista de
`{nombre, cargo, asistio}`; `asistio` vale verdadero si se omite), `orden_del_dia` (lista de
textos), `proxima_reunion`. Las `secciones` de un acta son el desarrollo de cada punto.

En cualquier tipo, al final del documento se escriben en letra pequeña los campos `anexos`,
`copia`, `elaboro`, `reviso` y `aprobo` que existan. Aceptan texto o lista.

Las fechas en formato ISO (`2026-10-09`) se escriben con el `formato_fecha` de la marca.
Cualquier otro texto se deja como está.

## Secciones

```json
{
  "titulo": "Resultados del trimestre",
  "contenido": [ "bloques" ],
  "subsecciones": [ { "titulo": "Ejecución presupuestal", "contenido": [] } ]
}
```

Hay tres niveles de título como máximo. En un acta, las secciones quedan en el nivel 2,
debajo de "Desarrollo".

## Bloques de contenido

Un texto suelto es un párrafo. Los demás bloques son objetos con `tipo`.

| `tipo` | Campos | Notas |
|---|---|---|
| `parrafo` | `texto` | Equivale a escribir el texto suelto |
| `lista` | `items`, `ordenada` | Un item puede ser `{"texto": "...", "subitems": ["..."]}`; las listas numeradas reinician en 1 |
| `tabla` | `titulo`, `columnas`, `filas`, `fila_total`, `nota`, `fuente` | Ver abajo |
| `figura` | `archivo`, `titulo`, `fuente`, `nota`, `texto_alternativo`, `ancho_cm` | `titulo` es obligatorio; PNG o JPG |
| `nota` | `texto` | Párrafo destacado con una línea al margen |
| `cifras` | `items`: lista de `{valor, etiqueta, detalle}` | Hasta cuatro cifras clave en una franja; el `valor` se escribe ya formateado |
| `salto_pagina` | | Úselo solo si la revisión visual lo pide |

### Texto con énfasis

Un texto puede ser una lista de fragmentos. El énfasis se aplica con estilos de carácter de
Word, no con asteriscos:

```json
["El contrato vence el ", {"texto": "31 de diciembre", "estilo": "negrita"}, "."]
```

Estilos disponibles: `negrita`, `cursiva`, `etiqueta`. Úselos poco.

### Tablas

```json
{
  "tipo": "tabla",
  "titulo": "Ejecución por rubro, tercer trimestre de 2026",
  "columnas": [
    { "titulo": "Rubro" },
    { "titulo": "Presupuesto", "tipo": "moneda" },
    { "titulo": "Ejecución", "tipo": "porcentaje", "decimales": 1 }
  ],
  "filas": [["Nómina", 412000000, 97.3]],
  "fila_total": ["Total", 628100000, 97.1],
  "nota": "cifras en pesos colombianos.",
  "fuente": "sistema contable, corte al 30 de septiembre de 2026."
}
```

Tipos de columna:

| `tipo` | Alineación | Formato con la marca de ejemplo |
|---|---|---|
| `texto` (por defecto) | Izquierda | Sin cambios |
| `entero` | Derecha | `3.150` |
| `numero` | Derecha | `6,4`; `decimales` fija la cantidad |
| `moneda` | Derecha | `$ 1.250.000`; sin decimales salvo que se pidan |
| `porcentaje` | Derecha | `97,1 %`; un decimal salvo que se pida otra cosa |
| `fecha` | Izquierda | `9 de octubre de 2026` si el valor viene en ISO |

Una celda numérica escrita como texto se respeta tal cual, lo que permite valores como
"11 de 12" o "No aplica". Una celda `null` queda vacía. `ancho_cm` fija el ancho de una
columna; las demás se reparten el resto según su contenido. El script escribe "Nota:" y
"Fuente:" por su cuenta: no los repita en el texto. Las tablas de hasta 14 filas no se
parten entre páginas; las más largas repiten el encabezado.

## Opciones

| Opción | Valores | Efecto |
|---|---|---|
| `portada` | `true`, `false` | Fuerza o quita la portada del tipo |
| `indice` | `true`, `false`, `"auto"` | `auto` lo incluye desde cinco secciones principales |
| `numerar_titulos` | `true`, `false` | Numeración 1., 1.1, 1.1.1 ligada a los estilos de título |
| `justificar` | `true`, `false` | Texto justificado (por defecto) o alineado a la izquierda |
| `estilo_tabla` | Nombre de un estilo de tabla | Para usar el de la plantilla en vez de "Betty Tabla" |

## Archivo de marca

Es el JSON compartido del repositorio (`marca/marca.ejemplo.json`). Campos que usa esta
skill:

- `organizacion`, `area`: membrete, portada y encabezado de página.
- `logo`: ruta de una imagen. Si existe, reemplaza al nombre de la organización en la
  portada y en el membrete.
- `colores`: `primario` (títulos), `secundario` (Título 3), `acento` (detalle de portada
  y notas), `texto`, `texto_suave`, `fondo_tabla_encabezado`, `fondo_tabla_alterno`, `borde`.
  Hexadecimal sin almohadilla.
- `tipografia`: `titulos`, `cuerpo`, `tamano_cuerpo_pt`. Los demás tamaños se calculan a
  partir del cuerpo.
- `pagina`: `tamano` (`carta`, `a4`, `oficio`, `legal`) y `margenes_cm`.
- `regional`: `idioma` (idioma de revisión del documento), `moneda` (código ISO),
  `separador_decimal`, `separador_miles`, `formato_fecha` (fichas `d`, `dd`, `M`, `MM`,
  `MMMM`, `yyyy`, `EEEE` y texto entre comillas simples).
- `pie_de_pagina`: texto del pie, a la izquierda del número de página.

Los campos que falten toman el valor por defecto. Con `--plantilla` solo se usa `regional`.

## Estilos que quedan en el documento

Para que el usuario pueda ajustar el diseño desde el panel de estilos de Word:

- De Word: Normal, Título 1 a 3, Título, Subtítulo, Descripción (leyendas de tablas y
  figuras), Lista con viñetas, Lista con números, Encabezado, Pie de página, TDC 1 a 3.
- Propios: Fuente, Figura, Nota, Tabla texto, Tabla número, Tabla encabezado, Tabla
  encabezado número, Dato, Dato final, Membrete, Membrete área, Portada (organización,
  área, regla, tipo, título, subtítulo, datos), Cierre, Firma nombre, Firma cargo,
  Control, Cifra valor, Cifra etiqueta, y el estilo de carácter Etiqueta.
- De tabla: Betty Tabla (datos), Betty Cifras (cifras clave) y Betty Diseño (firmas).

Las tablas de firmas y de cifras clave llevan la descripción "Tabla de diseño", que el
verificador usa para no exigirles fila de encabezado. Los datos de la portada (periodo,
destinatario, autor, fecha) están en el pie de la primera página para que queden anclados
al margen inferior: se editan con doble clic en esa zona.
