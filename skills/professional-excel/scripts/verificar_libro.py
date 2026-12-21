#!/usr/bin/env python3
"""Revisa un libro .xlsx antes de entregarlo y reporta problemas de forma determinista.

Uso:
    python verificar_libro.py libro.xlsx
    python verificar_libro.py libro.xlsx --json
    python verificar_libro.py libro.xlsx --salida-recalculada libro_con_valores.xlsx

Hallazgos graves (código de salida 1):
    errores de fórmula, totales escritos como número fijo, números guardados
    como texto, fechas guardadas como texto (salvo en hojas de datos crudos o
    de registro de limpieza, que conservan los valores originales), celdas combinadas dentro de zonas
    de datos, columnas con datos y sin encabezado.
Advertencias (código de salida 0, o 1 con --estricto):
    hojas con nombre por defecto, hojas con todos los anchos por defecto,
    tablas largas sin paneles inmovilizados, libro sin fórmulas.
Código 2: el archivo no existe o no se pudo abrir.

Las fórmulas se recalculan con LibreOffice sobre una copia temporal; el archivo
revisado nunca se modifica. Sin LibreOffice se usan los valores guardados.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import shutil
import sys
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

sys.path.insert(0, str(Path(__file__).resolve().parent))
from betty_comun import (  # noqa: E402
    ERRORES_EXCEL, NOMBRES_HOJA_POR_DEFECTO, detectar_tablas, es_encabezado_identificador,
    es_formula, es_numero, recalcular_copia, sin_tildes,
)

GRAVE, AVISO = "grave", "advertencia"
MAX_POR_TIPO = 25

RE_NUMERO_TEXTO = re.compile(
    r"^\(?[-+]?\s*(?:[$€]|US\$|COP|USD|S/)?\s*[-+]?"
    r"(?:\d{1,3}(?:[.,\s]\d{3})+|\d+)(?:[.,]\d+)?\s*(?:%|[$€]|COP|USD)?\)?$"
)
RE_FECHA_TEXTO = re.compile(
    r"^(?:\d{1,2}[/\-.]\d{1,2}[/\-.]\d{2,4}|\d{4}[/\-.]\d{1,2}[/\-.]\d{1,2}"
    r"|\d{1,2}[/\- ](?:ene|feb|mar|abr|may|jun|jul|ago|sep|sept|oct|nov|dic)[a-z]*\.?[/\- ]\d{2,4}"
    r"|\d{1,2} de [a-záéíóú]+ de \d{4})(?:\s+\d{1,2}:\d{2}(?::\d{2})?)?$",
    re.IGNORECASE,
)
RE_ROTULO_TOTAL = re.compile(r"^(gran |sub)?total(es)?\b|^suma\b")


def cifra(valor: float) -> str:
    """Número con punto de miles y coma decimal, sin decimales si es entero."""
    texto = f"{valor:,.0f}" if float(valor).is_integer() else f"{valor:,.2f}"
    return texto.replace(",", "\u00a0").replace(".", ",").replace("\u00a0", ".")


class Informe:
    def __init__(self):
        self.hallazgos: list[dict] = []

    def agregar(self, gravedad, tipo, hoja, celda, detalle):
        self.hallazgos.append(
            {"gravedad": gravedad, "tipo": tipo, "hoja": hoja, "celda": celda, "detalle": detalle}
        )

    def cuenta(self, gravedad):
        return sum(1 for h in self.hallazgos if h["gravedad"] == gravedad)


def revisar_errores(wb, wb_valores, informe: Informe) -> int:
    """Errores en el resultado de las fórmulas y errores escritos como texto."""
    total_formulas = 0
    for ws in wb.worksheets:
        ws_val = wb_valores[ws.title] if ws.title in wb_valores.sheetnames else None
        for fila in ws.iter_rows():
            for celda in fila:
                valor = celda.value
                if valor is None:
                    continue
                formula = es_formula(valor) or celda.data_type == "f"
                if formula:
                    total_formulas += 1
                    if "#REF!" in str(valor):
                        informe.agregar(GRAVE, "error_formula", ws.title, celda.coordinate,
                                        f"La fórmula contiene una referencia rota: {valor}")
                        continue
                resultado = ws_val[celda.coordinate].value if (formula and ws_val is not None) else valor
                if isinstance(resultado, str) and resultado.strip().upper() in ERRORES_EXCEL:
                    origen = f"La fórmula {valor} da {resultado}" if formula else f"Error escrito como valor: {resultado}"
                    informe.agregar(GRAVE, "error_formula", ws.title, celda.coordinate, origen)
    return total_formulas


def revisar_totales_fijos(ws, informe: Informe) -> None:
    """Números fijos donde debería haber una suma de la columna de arriba."""
    rotulos_total = set()
    for fila in ws.iter_rows():
        for celda in fila:
            if isinstance(celda.value, str) and not es_formula(celda.value):
                if RE_ROTULO_TOTAL.match(sin_tildes(celda.value)):
                    rotulos_total.add(celda.row)
                    break
    max_fila = ws.max_row
    for col in range(1, ws.max_column + 1):
        suma, cuantos, inicio, vacias = 0.0, 0, None, 0
        for fila in range(1, max_fila + 1):
            valor = ws.cell(row=fila, column=col).value
            if valor is None:
                vacias += 1
                if vacias > 1:
                    suma, cuantos, inicio = 0.0, 0, None
                continue
            vacias = 0
            if isinstance(valor, str) and RE_NUMERO_TEXTO.match(valor.strip()):
                continue  # número guardado como texto: se reporta aparte y no corta la columna
            if not es_numero(valor):
                suma, cuantos, inicio = 0.0, 0, None
                continue
            coincide = cuantos >= 2 and valor != 0 and abs(valor - suma) <= max(0.5, abs(suma) * 1e-9)
            debajo = ws.cell(row=fila + 1, column=col).value if fila < max_fila else None
            letra = get_column_letter(col)
            rango = f"{letra}{inicio}:{letra}{fila - 1}" if inicio else ""
            if fila in rotulos_total and cuantos >= 2:
                detalle = (
                    f"Fila rotulada como total con el número fijo {cifra(valor)}; "
                    f"debería ser =SUMA({rango})"
                    + ("" if coincide else f". Además no coincide con la suma de los números de arriba ({cifra(suma)})")
                )
                informe.agregar(GRAVE, "total_fijo", ws.title, f"{letra}{fila}", detalle)
                suma, cuantos, inicio = 0.0, 0, None
                continue
            if coincide and cuantos >= 3 and debajo is None:
                informe.agregar(
                    GRAVE, "total_fijo", ws.title, f"{letra}{fila}",
                    f"El número fijo {cifra(valor)} es igual a la suma de {rango}; debería ser =SUMA({rango})",
                )
                suma, cuantos, inicio = 0.0, 0, None
                continue
            if inicio is None:
                inicio = fila
            suma += valor
            cuantos += 1


def es_hoja_de_registro(nombre: str, extra=()) -> bool:
    """Hojas de datos crudos o de registro de limpieza: guardan valores tal como
    llegaron, así que el texto con forma de número o fecha es esperado."""
    plano = sin_tildes(nombre)
    return nombre in extra or "crudo" in plano or plano.startswith("limpieza")


def revisar_tablas(ws, informe: Informe, revisar_texto=True) -> list:
    """Texto que debería ser número o fecha, combinadas y columnas sin encabezado."""
    tablas = detectar_tablas(ws)
    for tabla in tablas:
        for col in range(tabla.primera_col, tabla.ultima_col + 1):
            encabezado = tabla.encabezados.get(col)
            letra = get_column_letter(col)
            valores = [
                (f, ws.cell(row=f, column=col).value)
                for f in range(tabla.primera_fila, tabla.ultima_fila + 1)
            ]
            con_dato = [(f, v) for f, v in valores if v is not None and str(v).strip() != ""]
            if not encabezado and con_dato:
                informe.agregar(
                    GRAVE, "columna_sin_encabezado", ws.title, f"{letra}{tabla.fila_encabezado}",
                    f"La columna {letra} tiene {len(con_dato)} celdas con datos y no tiene encabezado",
                )
            identificador = es_encabezado_identificador(encabezado)
            for fila, valor in con_dato:
                if not revisar_texto or not isinstance(valor, str) or es_formula(valor):
                    continue
                texto = valor.strip()
                if RE_FECHA_TEXTO.match(texto):
                    informe.agregar(GRAVE, "fecha_como_texto", ws.title, f"{letra}{fila}",
                                    f"Fecha guardada como texto: '{texto}'")
                elif RE_NUMERO_TEXTO.match(texto) and not identificador:
                    digitos = re.sub(r"\D", "", texto)
                    if len(digitos) > 1 and digitos.startswith("0") and not re.match(r"^0[.,]", texto):
                        continue  # códigos con ceros a la izquierda son texto legítimo
                    informe.agregar(GRAVE, "numero_como_texto", ws.title, f"{letra}{fila}",
                                    f"Número guardado como texto: '{texto}'")
        for rango in ws.merged_cells.ranges:
            if (
                rango.max_row >= tabla.primera_fila and rango.min_row <= tabla.ultima_fila
                and rango.max_col >= tabla.primera_col and rango.min_col <= tabla.ultima_col
            ):
                informe.agregar(
                    GRAVE, "combinadas_en_datos", ws.title, str(rango),
                    "Celdas combinadas dentro de una zona de datos; impiden ordenar, filtrar y sumar",
                )
    return tablas


def revisar_presentacion(ws, tablas, informe: Informe) -> None:
    if NOMBRES_HOJA_POR_DEFECTO.match(ws.title.strip()):
        informe.agregar(AVISO, "nombre_hoja_por_defecto", ws.title, "",
                        "La hoja conserva el nombre por defecto; póngale un nombre que diga qué contiene")
    if not tablas:
        return
    anchos = [d.width for d in ws.column_dimensions.values() if d.width and d.customWidth]
    if not anchos:
        informe.agregar(AVISO, "anchos_por_defecto", ws.title, "",
                        "Ninguna columna tiene ancho ajustado; el contenido puede verse cortado o como ####")
    larga = max(tablas, key=lambda t: t.filas_datos)
    if larga.filas_datos > 30 and len(tablas) == 1 and not ws.freeze_panes:
        informe.agregar(AVISO, "sin_paneles", ws.title, "",
                        f"Tabla de {larga.filas_datos} filas sin encabezado inmovilizado")


def verificar(ruta: Path, recalcular=True, salida_recalculada: Path | None = None, hojas_crudas=()) -> tuple[Informe, dict]:
    informe = Informe()
    wb = load_workbook(ruta)
    copia, mensaje = (None, "Recálculo omitido; se usaron los valores guardados en el archivo.")
    if recalcular:
        copia, mensaje = recalcular_copia(ruta)
    try:
        wb_valores = load_workbook(copia or ruta, data_only=True)
        if copia and salida_recalculada:
            shutil.copy2(copia, salida_recalculada)
    finally:
        if copia:
            shutil.rmtree(copia.parent.parent, ignore_errors=True)

    total_formulas = revisar_errores(wb, wb_valores, informe)
    exentas: list[str] = []
    for ws in wb.worksheets:
        revisar_totales_fijos(ws, informe)
        cruda = es_hoja_de_registro(ws.title, hojas_crudas)
        if cruda:
            exentas.append(ws.title)
        tablas = revisar_tablas(ws, informe, revisar_texto=not cruda)
        revisar_presentacion(ws, tablas, informe)
    if total_formulas == 0 and any(ws.max_row > 1 for ws in wb.worksheets):
        informe.agregar(AVISO, "sin_formulas", "", "",
                        "El libro no tiene ninguna fórmula; confirme que los cálculos no se pegaron como valores")
    datos = {
        "archivo": str(ruta),
        "fecha_revision": dt.datetime.now().isoformat(timespec="seconds"),
        "recalculo": mensaje,
        "recalculado": copia is not None,
        "hojas": wb.sheetnames,
        "hojas_exentas_de_texto": exentas,
        "total_formulas": total_formulas,
        "graves": informe.cuenta(GRAVE),
        "advertencias": informe.cuenta(AVISO),
    }
    return informe, datos


TITULOS = {
    "error_formula": "Errores de fórmula",
    "total_fijo": "Totales escritos como número fijo",
    "numero_como_texto": "Números guardados como texto",
    "fecha_como_texto": "Fechas guardadas como texto",
    "combinadas_en_datos": "Celdas combinadas en zonas de datos",
    "columna_sin_encabezado": "Columnas sin encabezado",
    "nombre_hoja_por_defecto": "Hojas con nombre por defecto",
    "anchos_por_defecto": "Columnas con ancho por defecto",
    "sin_paneles": "Tablas largas sin paneles inmovilizados",
    "sin_formulas": "Libro sin fórmulas",
}


def imprimir(informe: Informe, datos: dict) -> None:
    print(f"Verificación de {datos['archivo']}")
    print(f"Hojas: {', '.join(datos['hojas'])}")
    print(f"Fórmulas: {datos['total_formulas']}. {datos['recalculo']}")
    if datos["hojas_exentas_de_texto"]:
        print("Hojas de datos crudos o registro (no se revisa texto con forma de número o fecha): "
              + ", ".join(datos["hojas_exentas_de_texto"]))
    for gravedad, rotulo in ((GRAVE, "GRAVE"), (AVISO, "ADVERTENCIA")):
        for tipo, titulo in TITULOS.items():
            grupo = [h for h in informe.hallazgos if h["tipo"] == tipo and h["gravedad"] == gravedad]
            if not grupo:
                continue
            print(f"\n[{rotulo}] {titulo}: {len(grupo)}")
            for h in grupo[:MAX_POR_TIPO]:
                lugar = "!".join(p for p in (h["hoja"], h["celda"]) if p)
                print(f"  {lugar + ': ' if lugar else ''}{h['detalle']}")
            if len(grupo) > MAX_POR_TIPO:
                print(f"  ... y {len(grupo) - MAX_POR_TIPO} más (use --json para la lista completa)")
    print()
    if datos["graves"]:
        print(f"Resultado: NO ENTREGAR. {datos['graves']} hallazgo(s) grave(s), {datos['advertencias']} advertencia(s).")
    elif datos["advertencias"]:
        print(f"Resultado: sin hallazgos graves, {datos['advertencias']} advertencia(s) por revisar.")
    else:
        print("Resultado: sin hallazgos.")
    if not datos["recalculado"]:
        print("Atención: las fórmulas no se recalcularon en esta revisión.")


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="Revisa un .xlsx y reporta problemas antes de entregarlo.")
    ap.add_argument("libro")
    ap.add_argument("--json", action="store_true", help="Salida en JSON")
    ap.add_argument("--estricto", action="store_true", help="Las advertencias también dan código 1")
    ap.add_argument("--sin-recalcular", action="store_true", help="No usar LibreOffice")
    ap.add_argument("--hojas-crudas", nargs="+", default=[],
                    help="Hojas adicionales que guardan datos tal como llegaron (además de las que "
                         "se llaman Datos_crudos o Limpieza)")
    ap.add_argument("--salida-recalculada", help="Guarda aquí la copia recalculada por LibreOffice")
    args = ap.parse_args(argv)

    ruta = Path(args.libro)
    if not ruta.exists():
        print(f"No existe el archivo: {ruta}", file=sys.stderr)
        return 2
    try:
        informe, datos = verificar(
            ruta, recalcular=not args.sin_recalcular,
            salida_recalculada=Path(args.salida_recalculada) if args.salida_recalculada else None,
            hojas_crudas=args.hojas_crudas,
        )
    except Exception as exc:  # archivo dañado o formato no soportado
        print(f"No se pudo abrir el libro: {exc}", file=sys.stderr)
        return 2
    if args.json:
        print(json.dumps({**datos, "hallazgos": informe.hallazgos}, ensure_ascii=False, indent=2))
    else:
        imprimir(informe, datos)
    if datos["graves"] or (args.estricto and datos["advertencias"]):
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
