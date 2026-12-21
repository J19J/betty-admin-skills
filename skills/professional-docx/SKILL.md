---
name: professional-docx
description: >
  Crea y revisa documentos administrativos de Word (.docx) en español que se vean hechos por un
  profesional y no por una IA: informes de gestión, informes ejecutivos, memorandos, actas de
  reunión y propuestas. Úsala cuando el usuario pida un informe, memorando, acta, propuesta o
  reporte en Word o .docx; cuando quiera pasar a Word un texto, unas notas o unas cifras; cuando
  entregue una plantilla .docx institucional para llenar; o cuando diga que un documento "se ve
  muy IA", "parece de ChatGPT" o pida revisar el formato de un .docx antes de entregarlo. No la
  uses para hojas de cálculo, presentaciones ni PDF, ni para corregir la redacción (eso lo hace
  humanize-spanish).
license: MIT
metadata:
  version: "1.0.0"
  requisitos: "Python 3.9 o superior, python-docx; LibreOffice y poppler (pdftoppm, pdftotext) para verificar"
---

# Documentos de Word con acabado profesional

Un documento se nota hecho por IA antes de leerlo: viñetas en todas partes, negritas regadas,
asteriscos sueltos, secciones del mismo tamaño y una tabla donde bastaba una frase. Esta skill
produce el documento con estilos reales de Word, un diseño distinto para cada tipo y una
verificación que termina mirando las páginas.

Las rutas de este archivo son relativas a la carpeta de la skill.

## Flujo de trabajo

1. Aclarar el encargo. Pregunte en un solo mensaje lo que falte: tipo de documento, quién lo
   lee y qué decisión debe tomar, periodo, quién firma, cifras y su fuente, y si existe una
   plantilla .docx de la organización. No invente cifras, nombres ni fuentes; si falta un
   dato, pídalo.
2. Elegir tipo y estructura con la tabla de la sección siguiente.
3. Redactar el contenido en una especificación JSON (formato en
   `references/especificacion.md`, modelos en `ejemplos/`). El texto va limpio: sin
   Markdown, sin emojis.
4. Generar el .docx con `scripts/generar_docx.py`.
5. Verificar con `scripts/verificar_docx.py` y corregir todo hallazgo grave.
6. Convertir a PDF, pasar a imagen y mirar cada página. Corregir y repetir hasta que no
   haya nada que arreglar.
7. Entregar el .docx y decir qué se verificó y qué no.

Si el agente no puede ejecutar scripts, las reglas de diseño y la lista de delatores de
este archivo siguen sirviendo como guía para construir o revisar el documento a mano.

## Tipo de documento y estructura

| Tipo (`tipo`) | Para qué | Extensión usual | Portada | Índice | Títulos numerados |
|---|---|---|---|---|---|
| `informe_gestion` | Rendir cuentas de un periodo frente a metas y presupuesto | 4 a 20 páginas | Sí | Desde 5 secciones | Sí |
| `informe_ejecutivo` | Que un directivo decida en cinco minutos | 1 a 3 páginas | No | No | No |
| `memorando` | Comunicar una instrucción o información interna | 1 página, 2 como máximo | No | No | No |
| `acta` | Dejar constancia de lo decidido y de quién responde | 1 a 4 páginas | No | No | No |
| `propuesta` | Pedir aprobación de un proyecto, compra o cambio | 3 a 15 páginas | Sí | Desde 5 secciones | Sí |

Estructura de cada uno. Es un punto de partida: quite la sección que no tenga contenido y
no agregue secciones para rellenar.

- Informe de gestión: presentación (qué cubre y los dos o tres resultados que importan),
  resultados por frente de trabajo, indicadores frente a metas, dificultades y decisiones
  pendientes, prioridades del periodo siguiente. Firma quien responde; al final van
  Elaboró, Revisó y Aprobó si la organización los usa.
- Informe ejecutivo: título, para quién y de quién, hasta cuatro cifras clave, la conclusión
  en el primer párrafo, el sustento y lo que se pide decidir.
- Memorando: membrete, número, Para, De, Fecha, Asunto, el mensaje en dos a cuatro párrafos
  (qué pasa, qué se pide y para cuándo, a quién acudir), firma, anexos y copias.
- Acta: número, fecha, hora, lugar, quién convoca, asistentes, orden del día, desarrollo por
  punto en pasado y tercera persona (qué se presentó, qué se decidió), compromisos con
  responsable y fecha, firmas de quien preside y de quien hace la secretaría.
- Propuesta: necesidad o problema, solución propuesta, alcance, cronograma, inversión,
  beneficios esperados con cifras, riesgos, y qué se solicita aprobar.

## Cuándo usar cada elemento

- Portada: solo en documentos de cuatro páginas o más que circulan fuera del área. Un
  memorando, un acta o un informe de dos páginas con portada es relleno.
- Índice: desde cinco secciones principales o más de seis páginas. En menos, estorba.
- Tabla: cuando el lector necesita comparar valores en dos dimensiones (rubros por
  periodo, ofertas por criterio) o consultar un dato exacto. Si son dos o tres cifras,
  van en una frase.
- Gráfico: cuando lo que importa es la forma (una tendencia, una brecha, una proporción)
  y no el valor exacto. Un gráfico por idea; si repite una tabla sin agregar lectura, sobra
  uno de los dos.
- Lista con viñetas: elementos paralelos e independientes (requisitos, prioridades).
  Lista numerada: pasos o un orden que importa. El razonamiento, las causas y las
  conclusiones van en párrafos.
- Nota destacada: una advertencia o aclaración que el lector no debe pasar por alto. Una
  por sección como máximo.
- Imagen: solo si informa (un plano, una foto de evidencia, un gráfico). Nunca decorativa.

## Reglas de diseño

Tipografía y jerarquía:

- Una familia tipográfica, dos como máximo. Cuerpo de 10,5 a 12 puntos.
- Tres niveles de título y no más. El nivel se distingue por tamaño y peso, no por color
  nuevo ni subrayado. Título 1 unos 5 puntos mayor que el cuerpo, Título 2 unos 2 puntos,
  Título 3 casi igual al cuerpo.
- Los títulos se escriben como una oración: mayúscula inicial y en nombres propios, sin
  punto final ni dos puntos. "Resultados del trimestre", no "Resultados Del Trimestre".
- Un título describe el contenido ("Ejecución presupuestal"), no lo anuncia ("Análisis
  detallado y perspectivas").
- La negrita se reserva para títulos, encabezados de tabla y, rara vez, un término que el
  lector buscará. El énfasis del texto se logra con la redacción.

Espaciado y página:

- El espacio entre párrafos y antes de los títulos va en el estilo, nunca con líneas en
  blanco. Más espacio antes de un título que después.
- Interlineado de 1,1 a 1,2. Márgenes de 2,5 a 3 cm.
- Un título no queda solo al final de la página; una firma no queda sola en la última.
- Encabezado con organización y nombre corto del documento; pie con "Página X de Y". La
  portada no lleva ni encabezado ni número.

Tablas:

- Título arriba, numerado ("Tabla 1. Ejecución por rubro, tercer trimestre de 2026"), y
  fuente abajo. El título dice qué, de dónde y de cuándo son los datos.
- Fila de encabezado marcada para repetirse en cada página. Texto a la izquierda, números
  a la derecha con la misma cantidad de decimales en toda la columna.
- Sin bordes verticales ni cuadrícula completa; basta una línea fina entre filas. Total en
  negrita con una línea encima.
- La unidad va en el encabezado o en la nota ("millones de pesos"), no repetida en cada celda
  salvo el símbolo de moneda.
- Cifras con el formato regional de la marca. En Colombia: 1.234.567,8; $ 1.250.000; 97,1 %.
- Los estados van con palabras ("Cumple", "No cumple"), no con círculos de colores.

Figuras:

- Título numerado debajo ("Figura 1. ..."), fuente en la línea siguiente y texto alternativo.
- Colores de la marca, fondo blanco, sin 3D, sin sombras y sin leyenda si hay una sola serie.
- Ancho máximo igual al del texto; resolución de 200 puntos por pulgada o más.

## Delatores de IA en un .docx

Si aparece alguno, el documento no se entrega.

1. Asteriscos, almohadillas, barras verticales o acentos graves de Markdown en el texto.
2. Viñetas donde va un párrafo: listas de frases sueltas en lugar de una explicación.
3. Viñetas que abren con una entradilla en negrita seguida de dos puntos.
4. Negritas decorativas en medio de los párrafos.
5. Emojis y pictogramas, también en títulos y tablas (semáforos, vistos, cohetes).
6. Títulos con Mayúscula En Cada Palabra, o títulos que terminan en dos puntos.
7. Rayas largas como inciso. Se reescribe con coma, punto o paréntesis.
8. Tablas para datos no tabulares: una tabla de dos columnas "Aspecto" y "Descripción",
   o una tabla de una sola celda usada como recuadro.
9. Imágenes decorativas sin función, o imágenes sin título ni fuente.
10. Todas las secciones del mismo largo, con el mismo número de párrafos y viñetas.
11. Una sección de conclusiones que repite lo ya dicho, o un cierre que ofrece más ayuda.
12. Títulos simulados: texto normal en negrita en vez de un estilo de título.
13. Formato aplicado a mano párrafo por párrafo en vez de estilos.
14. Líneas en blanco repetidas para separar o para bajar el texto en la página.
15. Viñetas tecleadas como carácter ("•", "-") en vez de una lista real.
16. Líneas separadoras entre secciones.
17. Restos de la conversación ("Aquí tienes el informe", "Espero que sea útil") y
    marcadores sin llenar ("[Nombre]", "XXXX").
18. Propiedades del archivo con el nombre de la herramienta como autor.

`scripts/verificar_docx.py` detecta 1, 3, 4, 5, 6, 7, 10, 12 a 15, 17 y 18, las tablas de
una columna y las imágenes sin título. Los números 2, 8, 9, 11 y 16 requieren criterio:
revíselos al mirar las páginas.

## Si el usuario entrega una plantilla

La plantilla manda. No invente diseño encima de ella.

```bash
python3 scripts/generar_docx.py informe.json --marca marca.json --plantilla plantilla.docx -o informe.docx
```

Con `--plantilla` el script conserva tamaño de página, márgenes, encabezado, pie y todos
los estilos que la plantilla ya tiene (Normal, Título 1 a 3, Título, Subtítulo, Descripción,
listas); borra el texto de muestra del cuerpo; no numera los títulos por su cuenta; crea
solo los estilos que falten y toma del Título 1 de la plantilla el color de las tablas. De
la marca usa únicamente el formato regional de cifras y fechas.

Antes de generar, abra la plantilla y revise qué trae: si ya tiene portada, tablas modelo o
campos de formulario, puede ser mejor llenarla a mano que regenerarla. Si la plantilla
tiene un estilo de tabla propio, páselo con `"opciones": {"estilo_tabla": "Nombre"}`.
Si es un archivo .dotx o .doc, conviértalo primero a .docx con LibreOffice.

## Generar el documento

```bash
python3 scripts/generar_docx.py ejemplos/informe_gestion_trimestral.json \
  --marca ../../marca/marca.ejemplo.json -o salida/informe.docx
```

- `--marca` recibe el JSON de identidad compartido del repositorio: organización, área,
  logo, colores, tipografía, tamaño de página, márgenes y configuración regional. Sin
  `--marca` se usa un diseño sobrio por defecto.
- La especificación lleva `tipo`, `metadatos`, `secciones` (con `subsecciones`) y
  `firmas`. Los bloques de contenido son párrafo, lista, tabla, figura, nota y cifras
  clave. Todos los campos están en `references/especificacion.md`.
- Las cifras de las tablas se escriben como números en el JSON y el script les da el formato
  regional; las fechas se escriben en formato ISO (2026-10-09).
- El índice es un campo de Word real. Si LibreOffice está instalado, el script calcula los
  números de página; si no, avisa y hay que actualizar el campo en Word.
- El script avisa por la salida de error si encuentra en el texto algo de la lista de
  delatores, una tabla sin título o un bloque sin fuente. Atienda cada aviso.

Lo que el script garantiza: estilos reales (Título 1 a 3, Descripción, listas, estilo de
tabla "Betty Tabla"), encabezado de tabla repetido, números a la derecha, "Página X de Y",
idioma de revisión en español y propiedades del archivo limpias. Lo que no garantiza: que
el contenido merezca la estructura que se le dio. Eso es trabajo de quien redacta.

## Verificación obligatoria antes de entregar

Paso 1, revisión automática. Código de salida distinto de cero si hay hallazgos graves:

```bash
python3 scripts/verificar_docx.py salida/informe.docx
```

Paso 2, revisión visual. No es opcional: muchos defectos solo se ven en la página.

```bash
soffice --headless --convert-to pdf --outdir salida salida/informe.docx
pdftoppm -png -r 70 salida/informe.pdf salida/pagina
```

Abra cada imagen `pagina-N.png` y revise:

- Portada: título completo, sin cortes raros de línea, datos al pie y nada superpuesto.
- Índice: los números coinciden con las páginas reales.
- Texto que se sale del margen, columnas de tabla demasiado angostas, palabras partidas.
- Tablas: encabezado legible, números alineados, ninguna tabla corta partida en dos páginas.
- Figuras: nítidas, con título y fuente en la misma página.
- Títulos solos al final de una página; firma o pie de control solos en la última.
- Páginas casi vacías. Si el último renglón pasa a una página nueva, ajuste el texto.
- Encabezado y pie correctos desde la segunda página y ausentes en la portada.

Corrija en la especificación, genere de nuevo y repita los dos pasos. LibreOffice sustituye
las fuentes que no tiene instaladas (Calibri por Carlito, por ejemplo), así que los saltos
de página pueden variar un poco respecto de Word; dígalo al entregar si el documento tiene
índice.

También sirve para un documento que no generó esta skill: ejecute los dos pasos sobre el
archivo recibido y use el reporte como lista de correcciones.

## Dependencias por plataforma

- Python 3.9 o superior y `pip install python-docx`. El ejemplo de la figura usa además
  `matplotlib`.
- LibreOffice (`soffice`) y poppler (`pdftoppm`, `pdftotext`) para la verificación visual
  y para los números de página del índice. Linux: `apt install libreoffice poppler-utils`.
  macOS: `brew install --cask libreoffice` y `brew install poppler`. Windows: instaladores de
  LibreOffice y de poppler, con ambas carpetas en el PATH.
- Claude Code, Gemini CLI, Codex y otros agentes que ejecutan comandos usan los scripts tal
  cual. En agentes sin terminal, aplique las reglas de este archivo sobre el documento.

## Archivos de la skill

- `scripts/generar_docx.py`: genera el .docx desde la especificación.
- `scripts/verificar_docx.py`: detecta delatores de forma determinista.
- `references/especificacion.md`: formato completo de la especificación y de la marca.
- `ejemplos/`: informe de gestión trimestral, memorando y acta, con su JSON y su .docx.
- `FUENTES.md`: de dónde se adaptaron técnicas y estructuras, con licencias.
