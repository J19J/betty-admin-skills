#!/usr/bin/env python3
"""Reconstruye el ejemplo completo de professional-excel.

Uso:
    python construir_ejemplo.py [--marca ruta/marca.json] [--regenerar-entradas]

Pasos:
    1. (Opcional) genera los tres archivos mensuales ficticios en entradas/.
    2. Los consolida con scripts/consolidar.py.
    3. Agrega las hojas Cálculos, Supuestos y Resumen, todas con fórmulas vivas.
    4. Aplica scripts/formatear_libro.py a Cálculos y Supuestos.
    5. Revisa el resultado con scripts/verificar_libro.py.

Todos los datos son ficticios. La organización y las cifras no corresponden a
ninguna empresa real.
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import random
import subprocess
import sys
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.chart.text import RichText
from openpyxl.drawing.line import LineProperties
from openpyxl.drawing.text import CharacterProperties, Font as FuenteGrafico, Paragraph, ParagraphProperties
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.properties import PageSetupProperties

AQUI = Path(__file__).resolve().parent
SCRIPTS = AQUI.parent / "scripts"
sys.path.insert(0, str(SCRIPTS))
from betty_comun import cargar_marca, formatos_numero  # noqa: E402

ENTRADAS = AQUI / "entradas"
LIBRO = AQUI / "ejecucion_presupuestal_T3_2026.xlsx"
COLUMNAS = ["Fecha de corte", "Código centro", "Centro de costo", "Rubro", "Presupuesto", "Ejecutado"]

# Centro de costo: código, nombre, proporción de ejecución típica (ficticia)
CENTROS = [
    ("CC-110", "Administración", 0.93),
    ("CC-120", "Talento Humano", 0.88),
    ("CC-210", "Comercial", 0.97),
    ("CC-220", "Mercadeo", 1.09),
    ("CC-310", "Logística", 1.04),
    ("CC-320", "Tecnología", 0.71),
]
# Presupuesto mensual por rubro y centro, en pesos (ficticio)
RUBROS = {
    "Personal": [38_500_000, 21_200_000, 46_800_000, 17_400_000, 33_900_000, 29_600_000],
    "Servicios": [12_300_000, 4_800_000, 9_700_000, 22_500_000, 18_200_000, 31_400_000],
    "Suministros": [3_900_000, 1_650_000, 2_800_000, 6_200_000, 14_700_000, 8_300_000],
    "Viajes y eventos": [1_800_000, 2_400_000, 11_500_000, 9_800_000, 3_600_000, 2_100_000],
}
CORTES = [dt.date(2026, 7, 31), dt.date(2026, 8, 31), dt.date(2026, 9, 30)]

AZUL_ENTRADA = "1F4E9C"  # dato proporcionado o supuesto editable
SEMAFORO = {
    "Verde": ("E3EFDA", "2F5A1E"),
    "Amarillo": ("FCF1CC", "7A5B00"),
    "Rojo": ("F6D5CD", "8A2A14"),
}


def miles(n: int) -> str:
    return f"{n:,}".replace(",", ".")


def generar_entradas() -> None:
    """Tres archivos con la misma estructura y los defectos típicos de un reporte mensual."""
    azar = random.Random(2026)
    ENTRADAS.mkdir(exist_ok=True)
    meses = []
    for corte in CORTES:
        filas = []
        for i, (codigo, centro, factor) in enumerate(CENTROS):
            for rubro, presupuestos in RUBROS.items():
                presupuesto = presupuestos[i]
                ejecutado = round(presupuesto * (factor + azar.uniform(-0.06, 0.06)))
                filas.append([corte, codigo, centro, rubro, presupuesto, ejecutado])
        meses.append(filas)

    # Julio: CSV con punto y coma, fechas día/mes/año, espacios sobrantes y una fila en blanco.
    julio = [[f[0].strftime("%d/%m/%Y")] + f[1:] for f in meses[0]]
    julio[5][2] = "  Talento Humano "
    julio[14][3] = "Suministros  "
    julio.insert(12, [""] * len(COLUMNAS))
    with open(ENTRADAS / "ejecucion_2026-07.csv", "w", newline="", encoding="utf-8") as fh:
        escritor = csv.writer(fh, delimiter=";")
        escritor.writerow(COLUMNAS)
        escritor.writerows(julio)

    # Agosto: CSV con comas y marca BOM, fechas ISO, cifras con separador de miles y una fila repetida.
    agosto = [[f[0].isoformat()] + f[1:] for f in meses[1]]
    for indice in (2, 3, 9, 17):
        agosto[indice][4] = miles(agosto[indice][4])
        agosto[indice][5] = miles(agosto[indice][5])
    agosto[20][5] = "$ " + miles(agosto[20][5])
    agosto.insert(8, list(agosto[7]))
    with open(ENTRADAS / "ejecucion_2026-08.csv", "w", newline="", encoding="utf-8-sig") as fh:
        escritor = csv.writer(fh, delimiter=",")
        escritor.writerow(COLUMNAS)
        escritor.writerows(agosto)

    # Septiembre: XLSX con una fecha como texto, un número como texto y un valor sin reportar.
    wb = Workbook()
    ws = wb.active
    ws.title = "Ejecución"
    ws.append(COLUMNAS)
    for fila in meses[2]:
        ws.append(fila)
    for celda in ws["A"][1:]:
        celda.number_format = "dd/mm/yyyy"
    ws["A11"] = "30/09/2026"
    ws["F7"] = miles(ws["F7"].value)
    ws["F24"] = None  # Tecnología, Suministros: área no reportó a la fecha de corte
    wb.save(ENTRADAS / "ejecucion_2026-09.xlsx")


def ejecutar(orden: list[str], permitir=(0,)) -> int:
    print("$ " + " ".join(Path(o).name if o.endswith(".py") else o for o in orden[1:]))
    proceso = subprocess.run(orden, text=True, capture_output=True)
    print(proceso.stdout.rstrip())
    if proceso.returncode not in permitir:
        print(proceso.stderr, file=sys.stderr)
        raise SystemExit(f"Falló con código {proceso.returncode}")
    return proceso.returncode


def titulo_seccion(ws, celda: str, texto: str, marca: dict) -> None:
    ws[celda] = texto
    ws[celda].font = Font(name=marca["tipografia"]["titulos"], size=12, bold=True, color=marca["colores"]["primario"])


def hoja_supuestos(wb, marca: dict, fmt: dict):
    ws = wb.create_sheet("Supuestos")
    titulo_seccion(ws, "A1", "Supuestos y metas", marca)
    ws["A2"] = "Los valores en azul se pueden cambiar; el resto del libro se recalcula a partir de ellos."
    ws["A2"].font = Font(name=marca["tipografia"]["cuerpo"], italic=True, color=marca["colores"]["texto_suave"])
    ws.append(["Supuesto", "Valor", "Fuente o justificación"])
    filas = [
        ("Meta de ejecución presupuestal del trimestre", 0.95,
         "Meta fijada por la Dirección Administrativa y Financiera para 2026 (ejemplo ficticio)."),
        ("Meta de centros de costo dentro del presupuesto", 1.0,
         "Política interna: ningún centro debe ejecutar más de lo aprobado."),
        ("Meta de registros con ejecución reportada", 1.0,
         "Todos los centros deben reportar antes de la fecha de corte."),
        ("Cumplimiento mínimo para semáforo verde", 0.95,
         "Criterio del área: cumplimiento igual o superior al 95 % de la meta."),
        ("Cumplimiento mínimo para semáforo amarillo", 0.80,
         "Criterio del área: entre 80 % y 95 % requiere seguimiento; por debajo, plan de acción."),
    ]
    claves = ("meta_ejecucion", "meta_centros", "meta_registros", "umbral_verde", "umbral_amarillo")
    sup = {}
    for clave, (supuesto, valor, fuente) in zip(claves, filas):
        ws.append([supuesto, valor, fuente])
        celda = ws.cell(row=ws.max_row, column=2)
        sup[clave] = f"Supuestos!$B${ws.max_row}"
        celda.number_format = fmt["porcentaje"]
        celda.font = Font(name=marca["tipografia"]["cuerpo"], color=AZUL_ENTRADA)
    return sup


def hoja_calculos(wb, marca: dict, fmt: dict):
    ws = wb.create_sheet("Cálculos")
    titulo_seccion(ws, "A1", "Ejecución por centro de costo", marca)
    ws.append(["Código centro", "Centro de costo", "Presupuesto", "Ejecutado", "Saldo", "% ejecución",
               "Dentro del presupuesto"])
    primera = ws.max_row + 1
    for codigo, centro, _ in CENTROS:
        f = ws.max_row + 1
        ws.append([
            codigo, centro,
            f"=SUMIFS(Datos!$G:$G,Datos!$D:$D,$A{f})",
            f"=SUMIFS(Datos!$H:$H,Datos!$D:$D,$A{f})",
            f"=C{f}-D{f}",
            f"=IF(C{f}=0,0,D{f}/C{f})",
            f'=IF(D{f}<=C{f},"Sí","No")',
        ])
        ws.cell(row=f, column=1).font = Font(name=marca["tipografia"]["cuerpo"], color=AZUL_ENTRADA)
        ws.cell(row=f, column=2).font = Font(name=marca["tipografia"]["cuerpo"], color=AZUL_ENTRADA)
    ultima = ws.max_row
    total = ultima + 1
    ws.append(["Total", "", f"=SUM(C{primera}:C{ultima})", f"=SUM(D{primera}:D{ultima})",
               f"=C{total}-D{total}", f"=IF(C{total}=0,0,D{total}/C{total})",
               f'=COUNTIF(G{primera}:G{ultima},"Sí")'])
    ws.cell(row=total, column=7).number_format = '0 "de 6"'
    ws.cell(row=total, column=7).alignment = Alignment(horizontal="center")
    ref = {"primera": primera, "ultima": ultima, "total": total}

    titulo_seccion(ws, f"A{ws.max_row + 2}", "Ejecución por mes", marca)
    ws.append(["Fecha de corte", "Registros", "Presupuesto", "Ejecutado", "Saldo", "% ejecución"])
    p_mes = ws.max_row + 1
    for corte in CORTES:
        f = ws.max_row + 1
        ws.append([
            corte, f"=COUNTIFS(Datos!$C:$C,$A{f})",
            f"=SUMIFS(Datos!$G:$G,Datos!$C:$C,$A{f})",
            f"=SUMIFS(Datos!$H:$H,Datos!$C:$C,$A{f})",
            f"=C{f}-D{f}", f"=IF(C{f}=0,0,D{f}/C{f})",
        ])
        ws.cell(row=f, column=1).number_format = fmt["fecha"]
        ws.cell(row=f, column=1).font = Font(name=marca["tipografia"]["cuerpo"], color=AZUL_ENTRADA)
    u_mes = ws.max_row
    t_mes = u_mes + 1
    ws.append(["Total", f"=SUM(B{p_mes}:B{u_mes})", f"=SUM(C{p_mes}:C{u_mes})", f"=SUM(D{p_mes}:D{u_mes})",
               f"=C{t_mes}-D{t_mes}", f"=IF(C{t_mes}=0,0,D{t_mes}/C{t_mes})"])
    ref["total_mes"] = t_mes

    titulo_seccion(ws, f"A{ws.max_row + 2}", "Controles de consistencia", marca)
    ws.append(["Control", "Resultado", "Lectura"])
    f = ws.max_row + 1
    ws.append(["Registros en Datos", "=COUNTA(Datos!$D:$D)-1", "Filas tras la limpieza"])
    ws.append(["Registros con ejecutado", "=COUNT(Datos!$H:$H)", "Menor si falta algún valor"])
    ws.append(["Diferencia centro y mes", f"=C{total}-C{t_mes}", "Debe ser 0"])
    ws.append(["Diferencia centro y Datos", f"=C{total}-SUM(Datos!$G:$G)", "Debe ser 0"])
    ws.cell(row=f, column=2).number_format = fmt["entero"]
    ws.cell(row=f + 1, column=2).number_format = fmt["entero"]
    ws.cell(row=f + 2, column=2).number_format = fmt["moneda"]
    ws.cell(row=f + 3, column=2).number_format = fmt["moneda"]
    ref["registros"], ref["con_ejecutado"] = f, f + 1
    return ws, ref


def grafico(ws_calc, ref: dict, marca: dict, titulo: str, fmt: dict) -> BarChart:
    colores, fuente = marca["colores"], marca["tipografia"]["cuerpo"]
    g = BarChart()
    g.type = "col"
    g.grouping = "clustered"
    g.style = 2
    datos = Reference(ws_calc, min_col=3, max_col=4, min_row=ref["primera"] - 1, max_row=ref["ultima"])
    categorias = Reference(ws_calc, min_col=2, min_row=ref["primera"], max_row=ref["ultima"])
    g.add_data(datos, titles_from_data=True)
    g.set_categories(categorias)
    for serie, color in zip(g.series, ("B4BFCE", colores["primario"])):
        serie.graphicalProperties = GraphicalProperties(solidFill=color)
        serie.graphicalProperties.line = LineProperties(noFill=True)
    g.gapWidth = 70
    g.overlap = -8
    g.roundedCorners = False

    def texto(tamano, color, negrita=False):
        return CharacterProperties(sz=tamano * 100, b=negrita, solidFill=color, latin=FuenteGrafico(typeface=fuente))

    g.title = titulo
    parrafo = g.title.tx.rich.p[0]
    parrafo.pPr = ParagraphProperties(defRPr=texto(11, colores["primario"], True))
    for tramo in parrafo.r:
        tramo.rPr = texto(11, colores["primario"], True)
    g.title.overlay = False

    def eje_texto():
        return RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=texto(9, colores["texto_suave"])), endParaRPr=texto(9, colores["texto_suave"]))])

    g.y_axis.title = "Millones de pesos"
    g.y_axis.title.overlay = False
    p_eje = g.y_axis.title.tx.rich.p[0]
    p_eje.pPr = ParagraphProperties(defRPr=texto(9, colores["texto_suave"]))
    for tramo in p_eje.r:
        tramo.rPr = texto(9, colores["texto_suave"])
    g.y_axis.scaling.min = 0  # las barras siempre parten de cero
    g.y_axis.number_format = "#,##0,,"
    g.y_axis.numFmt.sourceLinked = False
    g.y_axis.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill="E3E6EB", w=6350))
    g.y_axis.spPr = GraphicalProperties(ln=LineProperties(noFill=True))
    g.x_axis.spPr = GraphicalProperties(ln=LineProperties(solidFill=colores["borde"], w=9525))
    g.y_axis.txPr = eje_texto()
    g.x_axis.txPr = eje_texto()
    g.x_axis.delete = False
    g.y_axis.delete = False
    g.legend.position = "b"
    g.legend.overlay = False
    g.legend.txPr = eje_texto()
    g.width, g.height = 20.6, 8.4
    return g


def hoja_resumen(wb, ws_calc, ref: dict, sup: dict, marca: dict, fmt: dict, titulo_grafico: str):
    colores, tip = marca["colores"], marca["tipografia"]
    ws = wb.create_sheet("Resumen", 0)
    ws.sheet_view.showGridLines = False
    for letra, ancho in zip("ABCDE", (40, 18, 18, 18, 16)):
        ws.column_dimensions[letra].width = ancho
    fuente = tip["cuerpo"]
    suave = Font(name=fuente, size=10, color=colores["texto_suave"])
    linea = Side(style="thin", color=colores["borde"])
    linea_fuerte = Side(style="thin", color=colores["primario"])
    relleno_cab = PatternFill("solid", fgColor=colores["fondo_tabla_encabezado"])

    ws["A1"] = "Ejecución presupuestal por centro de costo"
    ws["A1"].font = Font(name=tip["titulos"], size=16, bold=True, color=colores["primario"])
    ws["A2"] = " · ".join(p for p in (marca.get("organizacion"), marca.get("area")) if p)
    ws["A2"].font = suave
    ws["A3"] = "Tercer trimestre de 2026 (julio a septiembre). Cifras en pesos colombianos. Corte: 30/09/2026."
    ws["A3"].font = suave
    ws.row_dimensions[1].height = 26
    for col in range(1, 6):
        ws.cell(row=4, column=col).border = Border(top=Side(style="medium", color=colores["acento"]))
    ws.row_dimensions[4].height = 8

    def encabezados(fila, textos):
        for col, texto in enumerate(textos, start=1):
            c = ws.cell(row=fila, column=col, value=texto)
            c.font = Font(name=tip["titulos"], size=tip["tamano_cuerpo_pt"], bold=True, color="FFFFFF")
            c.fill = relleno_cab
            c.alignment = Alignment(horizontal="left" if col == 1 else "right", vertical="center", wrap_text=True, indent=0 if col == 1 else 1)
        ws.row_dimensions[fila].height = 22

    # Cifras del trimestre
    t = ref["total"]
    titulo_seccion(ws, "A5", "Cifras del trimestre", marca)
    cifras = [
        ("Presupuesto", f"='Cálculos'!C{t}", fmt["moneda"]),
        ("Ejecutado", f"='Cálculos'!D{t}", fmt["moneda"]),
        ("Saldo sin ejecutar", f"='Cálculos'!E{t}", fmt["moneda"]),
        ("Ejecución", f"='Cálculos'!F{t}", fmt["porcentaje"]),
    ]
    for col, (rotulo, formula, formato) in zip((1, 2, 3, 4), cifras):
        a = ws.cell(row=6, column=col, value=rotulo)
        a.font = suave
        a.alignment = Alignment(horizontal="left" if col == 1 else "right", indent=0 if col == 1 else 1)
        v = ws.cell(row=7, column=col, value=formula)
        v.number_format = formato
        v.font = Font(name=fuente, size=13, bold=True, color=colores["texto"])
        v.alignment = Alignment(horizontal="left" if col == 1 else "right", indent=0 if col == 1 else 1)
        v.border = Border(bottom=linea)
    ws.row_dimensions[7].height = 22

    # Tabla por centro de costo
    titulo_seccion(ws, "A9", "Ejecución por centro de costo", marca)
    encabezados(10, ["Centro de costo", "Presupuesto", "Ejecutado", "Saldo", "% ejecución"])
    fila = 11
    for f_calc in list(range(ref["primera"], ref["ultima"] + 1)) + [t]:
        es_total = f_calc == t
        valores = [
            "Total" if es_total else f"='Cálculos'!B{f_calc}",
            f"='Cálculos'!C{f_calc}", f"='Cálculos'!D{f_calc}", f"='Cálculos'!E{f_calc}",
            f"='Cálculos'!F{f_calc}",
        ]
        formatos = ["General", fmt["moneda"], fmt["moneda"], fmt["moneda"], fmt["porcentaje"]]
        for col, (valor, formato) in enumerate(zip(valores, formatos), start=1):
            c = ws.cell(row=fila, column=col, value=valor)
            c.number_format = formato
            c.font = Font(name=fuente, size=tip["tamano_cuerpo_pt"], bold=es_total, color=colores["texto"])
            c.alignment = Alignment(horizontal="left" if col == 1 else "right", vertical="center", indent=0 if col == 1 else 1)
            c.border = Border(top=linea_fuerte, bottom=linea_fuerte) if es_total else Border(bottom=linea)
        fila += 1
    # Indicadores
    fila += 1
    titulo_seccion(ws, f"A{fila}", "Indicadores", marca)
    fila += 1
    encabezados(fila, ["Indicador", "Meta", "Resultado", "Cumplimiento", "Semáforo"])
    ws.cell(row=fila, column=5).alignment = Alignment(horizontal="center", vertical="center")
    indicadores = [
        ("Ejecución presupuestal del trimestre", "=" + sup["meta_ejecucion"], f"='Cálculos'!F{t}"),
        ("Centros de costo dentro del presupuesto", "=" + sup["meta_centros"],
         f"='Cálculos'!G{t}/COUNTA('Cálculos'!A{ref['primera']}:A{ref['ultima']})"),
        ("Registros con ejecución reportada", "=" + sup["meta_registros"],
         f"=IF('Cálculos'!B{ref['registros']}=0,0,'Cálculos'!B{ref['con_ejecutado']}/'Cálculos'!B{ref['registros']})"),
    ]
    primera_ind = fila + 1
    for nombre, meta, resultado in indicadores:
        fila += 1
        valores = [
            nombre, meta, resultado, f"=IF(B{fila}=0,0,C{fila}/B{fila})",
            f'=IF(D{fila}>={sup["umbral_verde"]},"Verde",IF(D{fila}>={sup["umbral_amarillo"]},"Amarillo","Rojo"))',
        ]
        for col, valor in enumerate(valores, start=1):
            c = ws.cell(row=fila, column=col, value=valor)
            c.font = Font(name=fuente, size=tip["tamano_cuerpo_pt"], color=colores["texto"])
            c.alignment = Alignment(horizontal="left" if col == 1 else ("center" if col == 5 else "right"), vertical="center",
                                    indent=1 if col in (2, 3, 4) else 0)
            c.border = Border(bottom=linea)
            if col in (2, 3, 4):
                c.number_format = fmt["porcentaje"]
    for estado, (fondo, letra) in SEMAFORO.items():
        ws.conditional_formatting.add(
            f"E{primera_ind}:E{fila}",
            CellIsRule(operator="equal", formula=[f'"{estado}"'], fill=PatternFill("solid", bgColor=fondo, fgColor=fondo),
                       font=Font(bold=True, color=letra)),
        )
    pequena = Font(name=fuente, size=9, italic=True, color=colores["texto_suave"])
    for nota in (
        "Cumplimiento = resultado / meta. Verde desde 95 %, amarillo desde 80 %, rojo por debajo (umbrales en la hoja Supuestos).",
    ):
        fila += 1
        ws.cell(row=fila, column=1, value=nota).font = pequena

    # Gráfico
    fila += 2
    ws.add_chart(grafico(ws_calc, ref, marca, titulo_grafico, fmt), f"A{fila}")
    fila += 18
    notas = [
        "Fuente: hoja Datos, consolidado de los tres reportes mensuales de ejecución. Detalle de limpieza en la hoja Limpieza.",
        "Un registro de septiembre (Tecnología, Suministros) no tenía valor ejecutado a la fecha de corte; no se estimó.",
    ]
    for nota in notas:
        ws.cell(row=fila, column=1, value=nota).font = Font(name=fuente, size=9, color=colores["texto_suave"])
        fila += 1

    # Impresión: una página vertical
    ws.print_area = f"A1:E{fila - 1}"
    ws.page_setup.paperSize = 1 if str(marca["pagina"].get("tamano", "carta")).lower() in ("carta", "letter") else 9
    ws.page_setup.orientation = "portrait"
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.page_margins.left = ws.page_margins.right = 1.8 / 2.54
    ws.page_margins.top = ws.page_margins.bottom = 1.8 / 2.54
    ws.print_options.horizontalCentered = True
    pie = " · ".join(p for p in (marca.get("organizacion"), marca.get("pie_de_pagina")) if p)
    ws.oddFooter.left.text = pie.replace("&", "&&")
    ws.oddFooter.left.size = 8
    ws.oddFooter.right.text = "Página &P de &N"
    ws.oddFooter.right.size = 8
    return ws


def contraejemplo() -> Path:
    """Libro con los defectos habituales, para comprobar que verificar_libro.py los detecta."""
    wb = Workbook()
    ws = wb.active  # conserva el nombre por defecto a propósito
    ws.append(["Mes", "Área", "Valor", "Fecha de pago", None, "Variación"])
    filas = [
        ("Enero", "Ventas", 5_000_000, dt.date(2026, 1, 30), "ok", 0.10),
        ("Febrero", "Ventas", "6.000.000", "27/02/2026", "ok", 0.20),
        ("Marzo", "Ventas", 7_000_000, dt.date(2026, 3, 31), "revisar", "=F3/0"),
        ("Abril", "Ventas", 8_000_000, "2026-04-30", "ok", "=#REF!+1"),
    ]
    for fila in filas:
        ws.append(fila)
    ws.append(["Total", "", 26_000_000, None, None, None])
    ws.merge_cells("A2:A3")
    ruta = AQUI / "contraejemplo_con_delatores.xlsx"
    wb.save(ruta)
    return ruta


def titulo_del_hallazgo(ws_datos) -> str:
    """Redacta el título del gráfico a partir de los datos consolidados."""
    presupuesto, ejecutado = {}, {}
    for fila in ws_datos.iter_rows(min_row=2, values_only=True):
        centro = fila[4]
        presupuesto[centro] = presupuesto.get(centro, 0) + (fila[6] or 0)
        ejecutado[centro] = ejecutado.get(centro, 0) + (fila[7] or 0)
    sobre = [c for c in presupuesto if ejecutado[c] > presupuesto[c]]
    menor = min(presupuesto, key=lambda c: ejecutado[c] / presupuesto[c])
    pct = round(100 * ejecutado[menor] / presupuesto[menor])
    if sobre:
        return f"{' y '.join(sobre)} superaron su presupuesto; {menor} ejecutó solo el {pct} %"
    return f"Ningún centro superó su presupuesto; {menor} ejecutó el {pct} %"


def completar_notas(wb) -> None:
    ws = wb["Notas"]
    ws.append([])
    lineas = [
        "Convenciones del libro",
        "Texto azul: dato proporcionado o supuesto que se puede cambiar. Texto oscuro: fórmula; no se debe sobrescribir.",
        "Resumen: cifras, indicadores y gráfico para la gerencia; solo contiene fórmulas que leen de Cálculos y Supuestos.",
        "Datos: registros consolidados y limpios. Cálculos: agregaciones con SUMAR.SI.CONJUNTO sobre Datos.",
        "Supuestos: metas y umbrales del semáforo, cada uno con su fuente.",
        "El título del gráfico describe el hallazgo del trimestre; si cambian los datos hay que revisarlo.",
        "Fuente de los datos: reportes mensuales de ejecución de julio, agosto y septiembre de 2026 (datos ficticios de ejemplo).",
    ]
    for i, linea in enumerate(lineas):
        ws.append([linea])
        if i == 0:
            ws.cell(row=ws.max_row, column=1).font = Font(bold=True)


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--marca", default=str(AQUI.parents[2] / "marca" / "marca.ejemplo.json"),
                    help="JSON de identidad (por defecto, marca/marca.ejemplo.json del repositorio)")
    ap.add_argument("--regenerar-entradas", action="store_true")
    args = ap.parse_args()
    marca = cargar_marca(args.marca)
    fmt = formatos_numero(marca)

    if args.regenerar_entradas or not ENTRADAS.exists():
        generar_entradas()
    entradas = sorted(str(p) for p in ENTRADAS.iterdir() if p.suffix in (".csv", ".xlsx"))
    py = sys.executable
    ejecutar([py, str(SCRIPTS / "consolidar.py"), *entradas, "--salida", str(LIBRO), "--marca", args.marca,
              "--fecha", "2026-10-05"])

    wb = load_workbook(LIBRO)
    sup = hoja_supuestos(wb, marca, fmt)
    ws_calc, ref = hoja_calculos(wb, marca, fmt)
    hoja_resumen(wb, ws_calc, ref, sup, marca, fmt, titulo_del_hallazgo(wb["Datos"]))
    completar_notas(wb)
    orden = ["Resumen", "Datos", "Cálculos", "Supuestos", "Limpieza", "Datos_crudos", "Notas"]
    wb._sheets = [wb[n] for n in orden]
    wb.active = 0
    for ws in wb.worksheets:
        ws.sheet_view.tabSelected = ws.title == "Resumen"
    wb.save(LIBRO)

    ejecutar([py, str(SCRIPTS / "formatear_libro.py"), str(LIBRO), "--en-sitio", "--marca", args.marca,
              "--hojas", "Cálculos", "Supuestos"])
    codigo = ejecutar([py, str(SCRIPTS / "verificar_libro.py"), str(LIBRO)], permitir=(0, 1))
    print("\nContraejemplo: el verificador debe rechazarlo (código 1).")
    rechazo = ejecutar([py, str(SCRIPTS / "verificar_libro.py"), str(contraejemplo())], permitir=(1,))
    return codigo if rechazo == 1 else 3


if __name__ == "__main__":
    raise SystemExit(main())
