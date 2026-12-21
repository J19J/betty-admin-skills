# Fuentes y atribución

Esta skill se escribió desde cero. No incluye archivos copiados de otros repositorios. De
los dos siguientes se adaptaron técnicas y estructuras, que se detallan para cumplir sus
licencias y para que se pueda rastrear cada idea.

## anthropics/skills

- Repositorio: https://github.com/anthropics/skills
- Ruta consultada: `skills/docx/SKILL.md`
- Licencia: Apache License 2.0

Qué se adaptó:

- El procedimiento de verificación visual: convertir el .docx a PDF con LibreOffice, pasar
  las páginas a imagen con `pdftoppm` y mirarlas. Está en la sección "Verificación
  obligatoria antes de entregar" de `SKILL.md`.
- Varias advertencias técnicas sobre la construcción de documentos, aplicadas en
  `scripts/generar_docx.py`: las listas se hacen con numeración real y no con el carácter
  de la viñeta; cada nivel de título define su fuente, su espacio antes y después y la
  propiedad de mantener con el siguiente; el índice depende de los estilos de título
  integrados; las tablas llevan ancho en la tabla y en cada celda; el sombreado de celdas
  usa el tipo "clear"; una línea horizontal es un borde de párrafo y no una tabla; los
  puntos de relleno se hacen con tabulación.

Qué se cambió: la fuente describe estas técnicas en inglés para la biblioteca `docx` de
JavaScript. Aquí se reescribieron en español y se implementaron con `python-docx`. No se
copió código ni texto literal, y no se usaron sus scripts.

## whoanperez/cowork-skills-sector-publico-colombia

- Repositorio: https://github.com/whoanperez/cowork-skills-sector-publico-colombia
- Rutas consultadas: `bloque-1-gestion-documental/informe-gestion-entidad/SKILL.md`,
  `bloque-1-gestion-documental/oficio-memorando-entidad/SKILL.md` y
  `bloque-1-gestion-documental/acta-reunion-entidad/SKILL.md`
- Licencia: MIT, Copyright (c) 2026 Juan Camilo Pérez Cuervo

Qué se adaptó:

- El flujo por pasos que empieza reuniendo en una sola interacción los datos que faltan y
  preguntando por la plantilla institucional.
- El orden de las partes del informe de gestión (presentación, resultados, indicadores,
  dificultades, cierre, y el pie con Elaboró, Revisó y Aprobó), del memorando (Para, De,
  Asunto, Fecha, cuerpo, firma, anexos, copia) y del acta (datos de la reunión, asistentes,
  orden del día, desarrollo, compromisos, firmas).

Qué se cambió: se quitó todo lo específico del sector público colombiano (dimensiones del
MIPG, normas de archivo, radicación, sellos de conformidad). El semáforo de indicadores con
círculos de colores se reemplazó por estados escritos con palabras. Las estructuras en
mayúsculas sostenidas pasaron a títulos con mayúscula inicial. La sección de conclusiones
se sustituyó por prioridades y decisiones pendientes. No se copió texto literal.

## Consultado sin reutilizar

- santmun/docs-entrega-skill, archivo `md_to_docx.py`. No tiene una licencia formal, de modo
  que solo se leyó como referencia general de un conversor a Word con python-docx. No se
  tomó código ni texto.

## Datos de los ejemplos

Las organizaciones, personas, cifras y correos de `ejemplos/` son ficticios.
