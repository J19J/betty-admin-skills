# Caso de ejemplo: informe trimestral con dos cifras alteradas

Todo el contenido es ficticio. La empresa "Comercial Los Arrayanes", sus sucursales y sus cifras no existen.

## Archivos

| Archivo | Qué es |
|---|---|
| `fuentes/ventas_t3_2026.csv` | Ventas por sucursal y por mes, con totales del tercer y del segundo trimestre. Separador de columnas: punto y coma. Punto de miles. |
| `fuentes/nota_cobranza.md` | Nota del área de cobranza con la cartera vencida y la fecha del comité. |
| `informe_t3.md` | El entregable que se audita. |
| `salida_esperada.txt` | Lo que imprime el script con estos archivos. |

## Cómo ejecutarlo

Desde la carpeta `quality-audit`:

```
python scripts/cotejar_cifras.py ejemplos/informe_t3.md ejemplos/fuentes
```

El código de salida es 1, porque hay puntos por revisar.

## Qué debe encontrar la auditoría

El script lista ocho cifras sin coincidencia y un marcador pendiente. Al revisarlas una por una quedan así:

| Cifra del informe | Resultado de la revisión |
|---|---|
| 597.850 (ventas de Norte) | Error. La fuente dice 579.850: hay dos dígitos transpuestos. Primera cifra alterada a propósito. |
| 68.420 (cartera vencida) | Error. La fuente dice 86.420. Segunda cifra alterada a propósito. |
| 2.117.750 (ventas del trimestre) | Cálculo correcto: suma de la columna `total_t3`. |
| 2.052.400 (ventas del trimestre anterior) | Cálculo correcto: suma de la columna `total_t2`. |
| 3,2 % (crecimiento) | Cálculo correcto: de 2.052.400 a 2.117.750 hay un alza de 3,18 %. |
| 58,7 % (participación de Centro) | Cálculo correcto: 1.242.450 / 2.117.750 = 58,67 %. |
| 5,0 % (caída de Sur) | Cálculo correcto: de 310.900 a 295.450 hay una baja de 4,97 %. |
| 6 de octubre de 2026 | Fecha del propio informe. No requiere fuente. |

El caso muestra por qué la lista del script no es una lista de errores: seis de las ocho cifras son legítimas. También muestra un límite de las pistas de cálculo. Para el 3,2 % el script propone tres operaciones que dan ese valor y solo la tercera es la que corresponde a la frase; las otras dos son coincidencias numéricas.

El marcador `[DATO PENDIENTE: meta de ventas del cuarto trimestre aprobada por Gerencia]` es un hallazgo bloqueante de completitud.

Los tres hallazgos redactados están en la sección "Forma del reporte" de `SKILL.md`.
