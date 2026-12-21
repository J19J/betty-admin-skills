# Fuentes y atribución de quality-audit

El texto de esta skill, el script `scripts/cotejar_cifras.py`, sus pruebas y el caso de `ejemplos/` son originales de este repositorio. No se copió texto ni código de otros proyectos. Se tomaron dos ideas de diseño, que se anotan aquí por transparencia.

| Repositorio | Ruta consultada | Licencia | Qué se tomó y qué se cambió |
|---|---|---|---|
| conorbronsdon/avoid-ai-writing | `SKILL.md`, sección "Severity tiers" (P0, P1, P2) | MIT | La idea de ordenar los hallazgos en tres niveles según su efecto en la credibilidad. Aquí los niveles se llaman bloqueante, importante y menor, se definen por el efecto en quien decide con el documento y se aplican a datos, coherencia y completitud, no solo a patrones de redacción. Las definiciones y los ejemplos son propios. |
| whoanperez/cowork-skills-sector-publico-colombia | `bloque-1-gestion-documental/oficio-memorando-entidad/evals/evals.json` | MIT | La idea de expresar la calidad como aserciones que se pueden comprobar una por una ("el documento incluye el nombre X como firmante"). Aquí se convirtió en la regla de que cada hallazgo cite ubicación, texto del entregable y texto de la fuente. No se reutilizó ninguna aserción ni contenido normativo colombiano. |

La dimensión de redacción remite a la skill hermana `humanize-spanish`, que tiene sus propias fuentes.
