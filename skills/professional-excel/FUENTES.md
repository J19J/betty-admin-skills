# Fuentes de professional-excel

El código de `scripts/` y de `ejemplos/` es propio. No se copió código de ningún repositorio. De las fuentes siguientes se adaptaron criterios y prácticas, reescritos en español y ajustados al trabajo administrativo.

## anthropics/skills

- Repositorio: https://github.com/anthropics/skills
- Ruta consultada: `skills/xlsx/SKILL.md` y `skills/xlsx/scripts/recalc.py` (solo lectura)
- Licencia: Apache 2.0 (`skills/xlsx/LICENSE.txt`)

Qué se tomó como idea y qué se cambió:

| Práctica de origen | Cómo quedó aquí |
|---|---|
| Fórmulas en vez de resultados calculados en Python | Sección "Fórmulas vivas" y revisión de totales fijos en `verificar_libro.py` |
| Recálculo obligatorio con LibreOffice y cero errores de fórmula | `recalcular_copia()` en `scripts/betty_comun.py`. Implementación distinta y más simple: convierte una copia temporal con `soffice --convert-to` y lee los valores; no reescribe el archivo original ni usa macros |
| Supuestos en celdas rotuladas, sin constantes dentro de las fórmulas | Hoja Supuestos con columna de fuente o justificación |
| Código de colores para entradas y fórmulas (azul y negro) | Se conserva azul para dato proporcionado o supuesto y texto oscuro para fórmulas. Se descartaron el verde, el rojo y el relleno amarillo por sobriedad |
| `number_format` explícito y porcentajes guardados como fracción | Formatos por tipo de columna con moneda y configuración regional tomadas de `--marca` |
| Preferir funciones que LibreOffice calcula y evitar las de matriz dinámica | Lista corta en "Fórmulas vivas" |
| Ajustes de gráficos de openpyxl para que Excel muestre ejes y no monte títulos | Lista en "Gráficos", aplicada en `ejemplos/construir_ejemplo.py` |
| Advertencia sobre pérdida de formas y segmentaciones al guardar con openpyxl | Nota en "Dependencias y portabilidad" |

No se adaptó: la validación de esquemas XML, la inyección de valores calculados en el archivo, ni las convenciones de modelos financieros (múltiplos, negativos entre paréntesis).

## whoanperez/cowork-skills-sector-publico-colombia

- Repositorio: https://github.com/whoanperez/cowork-skills-sector-publico-colombia
- Rutas consultadas: `bloque-2-planeacion-estrategica/` y `bloque-4-transparencia-control/` (referencias con tablas de indicadores y semáforo)
- Licencia: MIT

Qué se tomó como idea y qué se cambió:

| Práctica de origen | Cómo quedó aquí |
|---|---|
| Tablas de indicadores con semáforo rojo, ámbar y verde por rangos | Tabla de indicador, meta, resultado, cumplimiento y semáforo. Los umbrales no son fijos: viven en la hoja Supuestos y el semáforo es una fórmula |
| Listas de chequeo antes de entregar | Sección "Verificación obligatoria antes de entregar", con la parte mecánica automatizada en `verificar_libro.py` |

No se copiaron textos normativos ni plantillas de entidades públicas.

## Datos de ejemplo

Los archivos de `ejemplos/` son ficticios y los genera `ejemplos/construir_ejemplo.py` con una semilla fija. La organización "Comercializadora Andina S.A.S." proviene de `marca/marca.ejemplo.json` del repositorio y no corresponde a una empresa real conocida.
