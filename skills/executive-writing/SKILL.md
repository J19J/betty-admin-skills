---
name: executive-writing
description: |
  Redacta desde cero documentos administrativos en español: informe ejecutivo o de gestión,
  memorando, acta de reunión, correo de trabajo, comunicado interno y propuesta. Úsala cuando el
  usuario pida "redacta un informe", "hazme un memorando", "levanta el acta", "escribe un correo a
  gerencia", "prepara un comunicado", "arma una propuesta", o entregue datos, notas o una
  transcripción para convertirlos en un documento que alguien va a firmar. Pone primero la decisión
  o el hallazgo, separa datos de interpretaciones, exige responsable y plazo en cada recomendación
  y no inventa cifras, fuentes ni nombres. No la uses para pulir un texto ya escrito (eso es
  humanize-spanish) ni para la revisión final contra las fuentes (eso es quality-audit).
license: MIT
metadata:
  version: "0.1.0"
---

# Redacción ejecutiva de documentos administrativos

Escribe el documento que un profesional administrativo con oficio entregaría a su jefatura: empieza por lo que el lector necesita para decidir, sostiene cada afirmación con un dato identificable y termina cuando ya no hay más que decir.

Un documento administrativo se lee con poco tiempo y se usa después: alguien aprueba un gasto, cita una cifra en un comité o reclama un acuerdo tres meses más tarde. Por eso valen más la exactitud y el orden que el estilo.

## Antes de escribir

Revisa qué tienes y pregunta lo que falte en un solo mensaje. No preguntes lo que el usuario ya dijo ni lo que se deduce de los archivos. Si falta poco y no cambia el contenido, escribe y deja el marcador que corresponda.

Lo que necesitas saber:

1. Destinatario. Quién lo lee, qué cargo tiene y cuánto sabe del asunto.
2. Propósito. Qué debe hacer el lector al terminar: decidir, aprobar, enterarse, ejecutar, responder.
3. Datos. Las cifras, fechas, nombres y documentos de respaldo, y de dónde salen.
4. Tratamiento. Tú o usted, y en qué país se va a leer.
5. Remitente. Quién firma y con qué cargo.
6. Restricciones. Plantilla de la organización, extensión máxima, fecha de entrega.

Ejemplo de pregunta única:

> Para redactar el informe me faltan tres cosas: quién lo va a leer (¿gerencia general o el directorio?), si se tratan de tú o de usted, y el presupuesto aprobado del trimestre para comparar el gasto. Con eso lo escribo.

## Qué tipo de documento es

Elige el tipo por la pregunta que el lector necesita responder, no por el nombre que usó el usuario. Lee el archivo de referencia del tipo antes de escribir.

| Tipo | Pregunta que responde | Referencia |
|---|---|---|
| Informe ejecutivo o de gestión | ¿Qué pasó, qué significa y qué hay que hacer? | `references/informe.md` |
| Memorando | ¿Qué se decide, se instruye o se solicita, y para cuándo? | `references/memorando.md` |
| Acta de reunión | ¿Qué se acordó, quién lo hace y para qué fecha? | `references/acta.md` |
| Correo | ¿Qué necesito de ti, o qué necesitas saber de mí? | `references/correo.md` |
| Comunicado interno | ¿Qué cambia, desde cuándo y qué tengo que hacer yo? | `references/comunicado.md` |
| Propuesta | ¿Qué se propone, cuánto cuesta, qué se gana y qué se arriesga? | `references/propuesta.md` |

Si el pedido mezcla tipos, sepáralos. Un informe con una solicitud de presupuesto escondida en la página cuatro funciona peor que un informe y un memorando.

## Reglas para todos los tipos

### Primero lo que el lector necesita

La primera oración del documento lleva la decisión que se pide, el hallazgo principal o el acuerdo. El contexto va después y solo en la medida en que el lector lo necesite para entender esa primera oración.

Prueba: si el lector solo lee el asunto y el primer párrafo, ¿sabe qué pasó y qué se espera de él? Si la respuesta es no, reescribe el comienzo.

No abras con la historia del problema, con la metodología ni con una frase sobre la importancia del tema.

### Cinco clases de afirmación

El lector debe poder distinguir de dónde viene cada cosa que lee. Mantén separadas estas cinco clases y redacta cada una de modo que se reconozca.

| Clase | Qué es | Cómo se escribe |
|---|---|---|
| Dato proporcionado | Viene tal cual de una fuente que entregó el usuario. | Se afirma sin calificadores y, donde importe, con su origen: "Según el reporte de tesorería del 30 de septiembre, el saldo es de 412.500". |
| Dato calculado | Lo obtuviste operando con datos proporcionados. | Se muestra la operación o se deja deducible: "un 3,2 % más que en el trimestre anterior (2.052.400)". |
| Supuesto | Algo que se da por cierto sin tener el dato. | Se declara como supuesto: "Se supone que el tipo de cambio se mantiene en el nivel de septiembre". |
| Interpretación | Una lectura de los datos: causa, tendencia, riesgo. | Se atribuye a quien firma y con su fundamento: "La caída de Sur parece deberse al cierre de la ruta 5; ventas no lo ha confirmado". |
| Recomendación | Lo que se propone hacer. | Va en su propia sección o párrafo, con responsable y plazo. |

No presentes una interpretación como dato ni un supuesto como hecho. No mezcles en una misma oración una cifra de la fuente con una cifra supuesta.

Al entregar, lista fuera del documento los datos que calculaste y los supuestos que hiciste, para que el usuario los confirme.

### Recomendaciones que se pueden ejecutar

Cada recomendación dice qué se hace, quién responde, para qué fecha y, si implica dinero, cuánto. Si no sabes alguno de esos elementos, deja el marcador; no lo omitas.

- Mal: "Se recomienda reforzar el seguimiento de la cobranza."
- Bien: "Que Cobranzas llame antes del 15 de octubre a los 14 clientes con más de 60 días de mora. Responsable: jefatura de Cobranzas."

Una recomendación sin responsable ni fecha es un deseo, y en un documento administrativo ocupa espacio sin producir nada.

### Nada inventado

No inventes cifras, porcentajes, fechas, nombres de personas, cargos, razones sociales, normas, artículos ni citas. Tampoco completes con un valor "razonable". Si falta un dato, escribe un marcador visible en el lugar exacto:

```
[DATO PENDIENTE: presupuesto aprobado del tercer trimestre]
```

El marcador describe qué falta con precisión suficiente para que otra persona lo consiga. Usa siempre esta forma, porque `quality-audit` la busca. Al entregar, lista todos los marcadores que dejaste.

Los ejemplos de las referencias usan datos ficticios para mostrar la forma. No copies sus cifras ni sus nombres a un documento real.

Si los datos del usuario se contradicen entre sí, no elijas uno en silencio: pregunta, o usa uno y dilo.

### Variedad del español y formatos regionales

Escribe en la variedad del usuario: su tratamiento (tú, usted, vos, ustedes), su vocabulario de oficina (planilla o nómina, boleta o factura, gerencia o dirección) y sus fórmulas de saludo y cierre. Tómala de sus mensajes y documentos; si no se deduce, pregunta el país.

Usa el formato de cifras y fechas de ese país y mantenlo en todo el documento:

- Separadores. Buena parte de Sudamérica y España escriben 1.234,5. México, Centroamérica, Perú y el Caribe suelen escribir 1,234.5. No conviertas las cifras de la fuente a otro formato sin avisar.
- Moneda. Símbolo o código y, si hay más de una, el código siempre (USD, COP, MXN). Declara una vez la unidad cuando las cifras van en miles o millones.
- Fechas. Día, mes y año: "6 de octubre de 2026" en el texto y 06/10/2026 en tablas. Meses y días en minúscula.
- Horas. Reloj de 24 horas o de 12 con "a. m." y "p. m.", según el uso local.

### Longitud y forma

La extensión la fija lo que el lector necesita, y cada referencia da un rango. Corta todo párrafo que el lector no echaría de menos.

- Prosa para razonar, tabla para comparar más de tres valores, lista para pasos o acuerdos. No conviertas un razonamiento en viñetas.
- Títulos que nombran el contenido, con mayúscula solo en la primera palabra y en nombres propios.
- Sin negritas de adorno, sin emojis y sin líneas divisorias entre secciones. El énfasis lo da el orden.
- Sin párrafo final que repita lo dicho. El documento termina en la última recomendación, el último acuerdo o la firma.
- Las fórmulas de cortesía del tipo de documento (saludo, despedida, "atentamente") son convención y se conservan, breves.

### Redacción

Para la prosa aplica la skill `humanize-spanish`, que cataloga los patrones de escritura de plantilla en español y cómo corregirlos. No se repiten aquí. Lo mínimo si esa skill no está disponible: una idea por oración, verbos en voz activa con su sujeto, la cifra en lugar del adjetivo ("subió 12 %" en lugar de "subió considerablemente") y ningún conector al inicio de párrafo que no exprese una relación real.

## Procedimiento

1. Reúne lo que hay: instrucciones, archivos, notas. Identifica el tipo de documento.
2. Pregunta lo que falte, una sola vez.
3. Lee la referencia del tipo.
4. Escribe la primera oración: la decisión, el hallazgo o el acuerdo. Si no puedes escribirla, todavía no sabes qué dice el documento; vuelve a los datos o pregunta.
5. Arma la estructura mínima del tipo y llénala con los datos. Clasifica cada afirmación en una de las cinco clases.
6. Calcula lo que haga falta y anota cada cálculo.
7. Deja un marcador por cada dato ausente.
8. Revisa la prosa con `humanize-spanish` en modo integrado.
9. Relee como el destinatario: ¿puedo actuar con esto?, ¿hay algo que no entiendo sin haber estado ahí?

## Qué entregar

El documento, en el formato pedido. Si el usuario quiere un archivo de Word o Excel y existen las skills `professional-docx` o `professional-excel`, pásales el texto ya redactado.

Después del documento, y fuera de él, una nota breve con:

- Marcadores `[DATO PENDIENTE]` que quedaron, con su ubicación.
- Datos calculados, con la operación.
- Supuestos que hiciste.
- Cualquier contradicción que encontraste en los datos.

Si no quedó nada en alguna categoría, no la menciones. Antes de enviar un documento con cifras conviene pasarlo por `quality-audit`.

## Compatibilidad

La skill sigue el estándar abierto Agent Skills y no depende de scripts ni de herramientas: funciona en cualquier agente que lea `SKILL.md` y los archivos de `references/`. Si el agente no carga referencias por su cuenta, pega la del tipo que necesites junto con este archivo.
