#!/usr/bin/env python3
"""Aplica formato profesional a un libro .xlsx existente sin tocar su contenido.

Uso:
    python formatear_libro.py entrada.xlsx --salida salida.xlsx --marca marca.json
    python formatear_libro.py libro.xlsx --en-sitio --hojas Datos Limpieza

Qué hace en cada tabla que detecta: estilo de encabezado, anchos ajustados al
contenido, bandas alternas suaves, bordes finos, formato de número según el
tipo de columna, alineación, paneles inmovilizados, filtro y configuración de
impresión (orientación, ajuste a una página de ancho, títulos repetidos, pie).

Qué no hace: no cambia valores, no cambia fórmulas, no reordena ni borra nada.
Al terminar compara el contenido antes y después y falla si algo difiere.
"""

from __future__ import annotations

import argparse
import datetime as dt
import shutil
import sys
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties

sys.path.insert(0, str(Path(__file__).resolve().parent))
from betty_comun import (  # noqa: E402
    Tabla, cargar_marca, clasificar_columna, detectar_tablas, es_formula,
    es_numero, formatos_numero, recalcular_copia, sin_tildes,
)

ANCHO_MIN, ANCHO_MAX = 9, 48
# Formatos que nadie eligió: el general y los que openpyxl asigna solo a las fechas.
FORMATOS_SIN_DEFINIR = ("General", "yyyy-mm-dd", "yyyy-mm-dd h:mm:ss")
PAPEL = {"carta": 1, "letter": 1, "oficio": 5, "legal": 5, "a4": 9, "a3": 8}
ANCHO_UTIL_VERTICAL = 95  # caracteres que caben con holgura en una hoja vertical


def _contenido(wb) -> dict:
    return {
        (ws.title, celda.coordinate): celda.value
        for ws in wb.worksheets
        for fila in ws.iter_rows()
        for celda in fila
        if celda.value is not None
    }


def _largo_mostrado(valor, tipo: str, simbolo_moneda: str = "$") -> int:
    if valor is None:
        return 0
    if isinstance(valor, (dt.date, dt.datetime)):
        return 10
    if es_numero(valor):
        if tipo == "porcentaje":
            return len(f"{valor * 100:,.1f}") + 2
        if tipo == "moneda":
            return len(f"{valor:,.0f}") + len(simbolo_moneda) + 2
        if tipo == "decimal":
            return len(f"{valor:,.2f}")
        if tipo == "identificador":
            return len(str(valor))
        return len(f"{valor:,.0f}")
    return max((len(parte) for parte in str(valor).split("\n")), default=0)


def _es_fila_total(ws, tabla: Tabla, fila: int) -> bool:
    for col in range(tabla.primera_col, tabla.ultima_col + 1):
        valor = ws.cell(row=fila, column=col).value
        if isinstance(valor, str) and not es_formula(valor):
            return sin_tildes(valor).startswith(("total", "subtotal", "gran total"))
    return False


def formatear_tabla(ws, tabla: Tabla, marca: dict, anchos_hoja: dict, ws_valores=None, bandas=True, forzar=False) -> dict:
    """Formatea una tabla. anchos_hoja acumula el ancho mayor por columna cuando
    varias tablas comparten columnas. Devuelve los anchos de esta tabla."""
    colores, tipografia = marca["colores"], marca["tipografia"]
    formatos = formatos_numero(marca)
    fuente = tipografia["cuerpo"]
    tamano = tipografia["tamano_cuerpo_pt"]
    borde_fino = Side(style="thin", color=colores["borde"])
    borde_total = Side(style="thin", color=colores["primario"])
    relleno_cab = PatternFill("solid", fgColor=colores["fondo_tabla_encabezado"])
    relleno_alt = PatternFill("solid", fgColor=colores["fondo_tabla_alterno"])
    anchos = {}

    for col in range(tabla.primera_col, tabla.ultima_col + 1):
        encabezado = tabla.encabezados.get(col, "")
        valores = []
        for f in range(tabla.primera_fila, tabla.ultima_fila + 1):
            valor = ws.cell(row=f, column=col).value
            if es_formula(valor) and ws_valores is not None:
                calculado = ws_valores.cell(row=f, column=col).value
                valor = calculado if calculado is not None else valor
            valores.append(valor)
        tipo = clasificar_columna(encabezado, valores)
        numerica = tipo in ("moneda", "entero", "decimal", "porcentaje")
        # Columnas de respuestas cortas (Sí, No, OK) se leen mejor centradas.
        corta = tipo == "texto" and col > tabla.primera_col and all(
            len(str(v)) <= 3 for v in valores if v is not None and not es_formula(v)
        )

        cab = ws.cell(row=tabla.fila_encabezado, column=col)
        cab.font = Font(name=tipografia["titulos"], size=tamano, bold=True, color="FFFFFF")
        cab.fill = relleno_cab
        cab.alignment = Alignment(
            horizontal="right" if numerica else ("center" if tipo == "fecha" or corta else "left"),
            vertical="center", wrap_text=True, indent=1 if numerica else 0,
        )
        cab.border = Border(bottom=borde_fino)

        largo = max((len(p) for p in encabezado.split()), default=0) + 2
        largo_total_cab = len(encabezado) + 2
        for fila in range(tabla.primera_fila, tabla.ultima_fila + 1):
            celda = ws.cell(row=fila, column=col)
            valor = celda.value
            es_total = _es_fila_total(ws, tabla, fila)
            color = colores["texto"]
            previo = celda.font.color.rgb if celda.font and celda.font.color else None
            if not forzar and isinstance(previo, str) and previo[-6:] != "000000":
                color = previo[-6:]  # conserva colores con significado (entradas, supuestos)
            celda.font = Font(name=fuente, size=tamano, bold=es_total, color=color)
            if tipo == "fecha" or corta:
                horizontal = "center"
            elif numerica:
                horizontal = "right"
            else:
                horizontal = "left"
            celda.alignment = Alignment(
                horizontal=horizontal, vertical="top", indent=1 if numerica else 0,
                wrap_text=tipo == "texto" and isinstance(valor, str) and len(valor) > ANCHO_MAX,
            )
            if es_total:
                celda.border = Border(top=borde_total, bottom=borde_total)
            else:
                celda.border = Border(bottom=borde_fino)
                if bandas and (fila - tabla.primera_fila) % 2 == 1:
                    celda.fill = relleno_alt
            if tipo != "texto" and (forzar or celda.number_format in FORMATOS_SIN_DEFINIR):
                if valor is not None and (es_numero(valor) or es_formula(valor) or tipo == "fecha"):
                    celda.number_format = formatos[tipo]
            mostrado = valor
            if es_formula(valor):
                mostrado = ws_valores.cell(row=fila, column=col).value if ws_valores is not None else None
                if mostrado is None:
                    largo = max(largo, 18 if numerica else 12)
            largo = max(largo, _largo_mostrado(mostrado, tipo) + (3 if numerica else 2) + (2 if es_total else 0))
        ancho = max(ANCHO_MIN, min(ANCHO_MAX, largo))
        if largo_total_cab <= ancho + 4:
            ancho = max(ancho, min(largo_total_cab, ANCHO_MAX))
        anchos[col] = ancho
        anchos_hoja[col] = max(anchos_hoja.get(col, 0), ancho)
        ws.column_dimensions[get_column_letter(col)].width = anchos_hoja[col]

    lineas = max(
        (-(-len(tabla.encabezados.get(c, "")) // max(1, int(anchos[c]) - 2)) for c in anchos), default=1
    )
    ws.row_dimensions[tabla.fila_encabezado].height = max(20, 15 * min(lineas, 3) + 4)
    return anchos


def configurar_hoja(ws, tablas: list[Tabla], marca: dict) -> None:
    """Paneles, filtro e impresión. Usa la primera tabla como principal."""
    principal = max(tablas, key=lambda t: t.filas_datos)
    ws.sheet_view.showGridLines = False
    if len(tablas) == 1:
        ws.freeze_panes = ws.cell(row=principal.primera_fila, column=principal.primera_col)
        if principal.filas_datos >= 5 and not ws.merged_cells.ranges:
            ws.auto_filter.ref = (
                f"{get_column_letter(principal.primera_col)}{principal.fila_encabezado}:"
                f"{get_column_letter(principal.ultima_col)}{principal.ultima_fila}"
            )
        ws.print_title_rows = f"{principal.fila_encabezado}:{principal.fila_encabezado}"

    ultima_col = max(t.ultima_col for t in tablas)
    ultima_fila = max(ws.max_row, max(t.ultima_fila for t in tablas))
    ws.print_area = f"A1:{get_column_letter(ultima_col)}{ultima_fila}"
    ancho_total = sum((ws.column_dimensions[get_column_letter(c)].width or 10) for c in range(1, ultima_col + 1))
    pagina = marca["pagina"]
    ws.page_setup.paperSize = PAPEL.get(str(pagina.get("tamano", "carta")).lower(), 1)
    ws.page_setup.orientation = "landscape" if ancho_total > ANCHO_UTIL_VERTICAL else "portrait"
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    margenes = pagina.get("margenes_cm", {})
    # En hojas de cálculo los márgenes de un documento de texto quitan demasiado
    # espacio; se respetan hasta un máximo de 2 cm.
    ws.page_margins.top = min(margenes.get("superior", 2.0), 2.0) / 2.54
    ws.page_margins.bottom = min(margenes.get("inferior", 2.0), 2.0) / 2.54
    ws.page_margins.left = min(margenes.get("izquierdo", 2.0), 2.0) / 2.54
    ws.page_margins.right = min(margenes.get("derecho", 2.0), 2.0) / 2.54
    ws.print_options.horizontalCentered = True
    pie = marca.get("pie_de_pagina") or ""
    organizacion = marca.get("organizacion") or ""
    izquierda = " · ".join(p for p in (organizacion, pie) if p)
    ws.oddFooter.left.text = izquierda.replace("&", "&&")
    ws.oddFooter.left.size = 8
    ws.oddFooter.right.text = "Página &P de &N"
    ws.oddFooter.right.size = 8


def formatear_libro(wb, marca: dict, wb_valores=None, hojas=None, excluir=(), bandas=True, forzar=False) -> list[str]:
    """Formatea las hojas indicadas (todas por defecto). Devuelve un resumen."""
    resumen = []
    for ws in wb.worksheets:
        if hojas and ws.title not in hojas:
            continue
        if ws.title in excluir:
            continue
        tablas = detectar_tablas(ws)
        if not tablas:
            resumen.append(f"{ws.title}: sin tablas reconocibles, no se modificó.")
            continue
        anchos_hoja: dict = {}
        ws_valores = wb_valores[ws.title] if wb_valores is not None and ws.title in wb_valores.sheetnames else None
        for tabla in tablas:
            formatear_tabla(ws, tabla, marca, anchos_hoja, ws_valores, bandas=bandas, forzar=forzar)
        configurar_hoja(ws, tablas, marca)
        resumen.append(
            f"{ws.title}: {len(tablas)} tabla(s), {sum(t.filas_datos for t in tablas)} filas de datos, "
            f"impresión {'horizontal' if ws.page_setup.orientation == 'landscape' else 'vertical'}."
        )
    return resumen


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="Aplica formato profesional a un .xlsx sin tocar valores ni fórmulas.")
    ap.add_argument("entrada", help="Libro .xlsx a formatear")
    ap.add_argument("--salida", help="Ruta del libro formateado (por defecto, <nombre>_formateado.xlsx)")
    ap.add_argument("--en-sitio", action="store_true", help="Sobrescribe el archivo de entrada")
    ap.add_argument("--marca", help="JSON de identidad (colores, tipografía, regional)")
    ap.add_argument("--hojas", nargs="+", help="Solo estas hojas")
    ap.add_argument("--excluir", nargs="+", default=[], help="Hojas que no se deben tocar")
    ap.add_argument("--sin-recalcular", action="store_true",
                    help="No usar LibreOffice para conocer el resultado de las fórmulas al medir anchos")
    ap.add_argument("--sin-bandas", action="store_true", help="No aplicar relleno alterno en las filas")
    ap.add_argument("--forzar-formatos", action="store_true",
                    help="Reemplaza también formatos de número y colores de fuente ya definidos")
    args = ap.parse_args(argv)

    entrada = Path(args.entrada)
    if not entrada.exists() or entrada.suffix.lower() not in (".xlsx", ".xlsm"):
        print(f"No se encontró un libro .xlsx o .xlsm en: {entrada}", file=sys.stderr)
        return 2
    if args.en_sitio and args.salida:
        print("Use --salida o --en-sitio, no ambos.", file=sys.stderr)
        return 2
    salida = entrada if args.en_sitio else Path(args.salida or entrada.with_name(entrada.stem + "_formateado.xlsx"))
    try:
        marca = cargar_marca(args.marca)
    except (OSError, ValueError) as exc:
        print(f"No se pudo leer la marca: {exc}", file=sys.stderr)
        return 2

    macros = entrada.suffix.lower() == ".xlsm"
    wb = load_workbook(entrada, keep_vba=macros)
    wb_valores = load_workbook(entrada, data_only=True)
    sin_valor = any(
        es_formula(c.value) and wb_valores[ws.title][c.coordinate].value is None
        for ws in wb.worksheets for fila in ws.iter_rows() for c in fila
    )
    if sin_valor and not args.sin_recalcular:
        # Sin valores calculados no se puede medir el ancho ni el tipo de las columnas con fórmulas.
        copia, _ = recalcular_copia(entrada)
        if copia:
            wb_valores = load_workbook(copia, data_only=True)
            shutil.rmtree(copia.parent.parent, ignore_errors=True)
    if args.hojas:
        faltan = [h for h in args.hojas if h not in wb.sheetnames]
        if faltan:
            print(f"Hojas inexistentes: {', '.join(faltan)}. Disponibles: {', '.join(wb.sheetnames)}", file=sys.stderr)
            return 2
    antes = _contenido(wb)
    resumen = formatear_libro(
        wb, marca, wb_valores, hojas=args.hojas, excluir=args.excluir,
        bandas=not args.sin_bandas, forzar=args.forzar_formatos,
    )
    if _contenido(wb) != antes:
        print("Error interno: el formato alteró el contenido. No se guardó nada.", file=sys.stderr)
        return 3
    wb.save(salida)
    print(f"Libro formateado: {salida}")
    for linea in resumen:
        print("  " + linea)
    print("Valores y fórmulas sin cambios (comparación antes y después: idénticos).")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
