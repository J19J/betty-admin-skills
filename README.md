
# BETTY

<img width="452" height="678" alt="images (1)" src="https://github.com/user-attachments/assets/997d2b57-57de-4b43-9248-07472e0a3093" />


Skills de agente para trabajo administrativo en español: informes, memorandos, actas, correos y libros de Excel que se leen y se ven como hechos por un profesional de oficina, no por un chatbot.

El nombre es un guiño a la asistente que sostenía la empresa con sus informes impecables. Es un proyecto independiente, sin relación con la serie ni con sus productores.

## Qué resuelve

Un documento armado con IA se reconoce por dos cosas. La redacción: frases infladas, conectores de plantilla, recomendaciones que servirían para cualquier empresa. Y el formato: viñetas para todo, negritas decorativas, tablas sin criterio, la misma plantilla en cada entrega. BETTY ataca las dos y agrega una tercera defensa, que es la que más importa en administración: que ninguna cifra, nombre o fecha salga distinta de la fuente.

No busca engañar detectores de IA ni ocultar que se usó una herramienta. Busca que el trabajo quede bien.

## Skills

| Skill | Para qué |
|---|---|
| `humanize-spanish` | Reescribir o auditar prosa en español: 32 patrones con antes y después, severidad y perfiles por tipo de documento. |
| `executive-writing` | Redactar desde cero informes, memorandos, actas, correos, comunicados y propuestas. |
| `professional-docx` | Generar y verificar documentos Word con estilos reales, identidad configurable y revisión visual. |
| `professional-excel` | Consolidar datos, dar formato profesional y verificar libros de Excel con fórmulas vivas. |
| `quality-audit` | Revisión final: cotejo de cifras contra las fuentes, coherencia y presentación. |

Cada carpeta de `skills/` es independiente: un `SKILL.md` con las instrucciones y, cuando hace falta, `scripts/`, `references/` y `ejemplos/`.

## Identidad de la organización

`marca/marca.ejemplo.json` define colores, tipografía, márgenes, formato regional de cifras y fechas, y la ruta del logo. Copie el archivo, ajústelo y páselo a los scripts con `--marca`. Lo que más mejora el resultado es entregar además un .docx real de la organización como plantilla: `professional-docx` clona sus estilos en vez de inventar el diseño.

## Instalación

Las skills siguen el formato abierto Agent Skills (carpeta con `SKILL.md`).

- Claude Code: copie las carpetas de `skills/` a `~/.claude/skills/` (personal) o a `.claude/skills/` del proyecto.
- Claude en la web o el escritorio: comprima cada carpeta de skill en un .zip y súbala en la sección de skills de la configuración.
- Otros agentes compatibles con Agent Skills: copie las carpetas al directorio de skills que indique su documentación.
- Chats sin soporte de skills (por ejemplo un Gem de Gemini o un GPT): pegue el contenido del `SKILL.md` como instrucciones. Funciona la parte de redacción; los scripts necesitan un entorno que ejecute Python.

Los scripts requieren Python 3.10 o superior, `python-docx` y `openpyxl`. La verificación visual usa LibreOffice y `pdftoppm` si están instalados.

## Créditos y licencias

Código y textos propios bajo licencia MIT. Las obras de terceros adaptadas conservan su licencia y se detallan en `NOTICE.md` y en el `FUENTES.md` de cada skill.
