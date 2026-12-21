"""Utilidades compartidas por los scripts de professional-excel.

Contiene la lectura de la configuración de marca, los formatos de número
regionales, la detección de tablas dentro de una hoja y el recálculo con
LibreOffice. No tiene dependencias fuera de openpyxl y la biblioteca estándar.
"""

from __future__ import annotations

import json
import re
import shutil
import subprocess
import tempfile
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path

MARCA_POR_DEFECTO = {
    "organizacion": "",
    "area": "",
    "colores": {
        "primario": "1F3A5F",
        "secundario": "4A6FA5",
        "acento": "C8963E",
        "texto": "222222",
        "texto_suave": "5A5A5A",
        "fondo_tabla_encabezado": "1F3A5F",
        "fondo_tabla_alterno": "F3F5F8",
        "borde": "C9CED6",
    },
    "tipografia": {"titulos": "Calibri", "cuerpo": "Calibri", "tamano_cuerpo_pt": 11},
    "pagina": {
        "tamano": "carta",
        "margenes_cm": {"superior": 2.5, "inferior": 2.5, "izquierdo": 3.0, "derecho": 2.5},
    },
    "regional": {
        "idioma": "es-CO",
        "moneda": "COP",
        "separador_decimal": ",",
        "separador_miles": ".",
    },
    "pie_de_pagina": "",
}

# Identificadores de configuración regional que entienden Excel y LibreOffice.
LCID = {
    "es-CO": "240A", "es-MX": "080A", "es-ES": "0C0A", "es-AR": "2C0A",
    "es-CL": "340A", "es-PE": "280A", "es-EC": "300A", "es-VE": "200A",
    "es-UY": "380A", "es-BO": "400A", "es-PY": "3C0A", "es-CR": "140A",
    "es-PA": "180A", "es-GT": "100A", "es-DO": "1C0A", "es-US": "540A",
}

# Símbolo y decimales habituales por moneda.
MONEDAS = {
    "COP": ("$", 0), "CLP": ("$", 0), "PYG": ("₲", 0), "MXN": ("$", 2),
    "ARS": ("$", 2), "USD": ("US$", 2), "EUR": ("€", 2), "PEN": ("S/", 2),
    "UYU": ("$", 2), "BOB": ("Bs", 2), "CRC": ("₡", 0), "GTQ": ("Q", 2),
    "DOP": ("RD$", 2), "VES": ("Bs.", 2),
}

NOMBRES_HOJA_POR_DEFECTO = re.compile(
    r"^(sheet|hoja|tabelle|feuil|planilha|foglio|worksheet)\s*\d*$", re.IGNORECASE
)

ERRORES_EXCEL = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!", "#¡REF!", "#¡DIV/0!")


def _mezclar(base: dict, extra: dict) -> dict:
    salida = dict(base)
    for clave, valor in (extra or {}).items():
        if isinstance(valor, dict) and isinstance(salida.get(clave), dict):
            salida[clave] = _mezclar(salida[clave], valor)
        elif valor is not None:
            salida[clave] = valor
    return salida


def cargar_marca(ruta: str | None) -> dict:
    """Lee el JSON de marca y completa con valores sobrios lo que falte."""
    if not ruta:
        return _mezclar(MARCA_POR_DEFECTO, {})
    with open(ruta, encoding="utf-8") as fh:
        datos = json.load(fh)
    marca = _mezclar(MARCA_POR_DEFECTO, datos)
    for nombre, valor in marca["colores"].items():
        valor = str(valor).lstrip("#").upper()
        if not re.fullmatch(r"[0-9A-F]{6}", valor):
            raise ValueError(f"Color '{nombre}' no es hexadecimal de seis dígitos: {valor}")
        marca["colores"][nombre] = valor
    return marca


def formatos_numero(marca: dict) -> dict:
    """Códigos de formato según la configuración regional de la marca.

    En el archivo .xlsx el código siempre se escribe con coma de miles y punto
    decimal; el prefijo regional hace que LibreOffice (y el PDF que produce)
    muestre los separadores del país. Excel los toma del equipo de quien abre.
    """
    regional = marca["regional"]
    lcid = LCID.get(regional.get("idioma", ""))
    pref = f"[$-{lcid}]" if lcid else ""
    simbolo, decimales = MONEDAS.get(regional.get("moneda", ""), ("$", 2))
    dec = "." + "0" * decimales if decimales else ""
    positivo = f'{pref}"{simbolo}" #,##0{dec}'
    negativo = f'{pref}-"{simbolo}" #,##0{dec}'
    return {
        "moneda": f"{positivo};{negativo}",
        "entero": f"{pref}#,##0",
        "decimal": f"{pref}#,##0.00",
        "porcentaje": f"{pref}0.0%",
        "fecha": "dd/mm/yyyy",
        "identificador": "0",
        "texto": "@",
    }


def sin_tildes(texto: str) -> str:
    plano = unicodedata.normalize("NFKD", str(texto))
    return "".join(c for c in plano if not unicodedata.combining(c)).lower().strip()


PALABRAS_IDENTIFICADOR = (
    "codigo", "cod.", "cod ", "id", "nit", "cedula", "documento", "telefono", "celular",
    "factura", "consecutivo", "radicado", "cuenta", "referencia", "ano", "vigencia",
    "numero", "nro", "no.", "n°", "fila", "item",
)
PALABRAS_PORCENTAJE = (
    "%", "porcentaje", "cumplimiento", "participacion", "variacion", "margen",
    "tasa", "avance", "ejecucion %", "peso",
)
PALABRAS_MONEDA = (
    "valor", "monto", "presupuesto", "ejecutado", "costo", "precio", "total", "saldo",
    "ingreso", "gasto", "pago", "venta", "compra", "salario", "importe", "apropiacion",
    "recaudo", "deuda", "abono", "descuento", "iva", "subtotal", "$", "cop", "usd",
)


def _contiene_palabra(encabezado: str, palabras) -> bool:
    plano = sin_tildes(encabezado)
    for palabra in palabras:
        if palabra in ("%", "$", "n°", "no.", "cod."):
            if palabra in plano:
                return True
        elif re.search(rf"(?<![a-z]){re.escape(palabra.strip())}(?![a-z])", plano):
            return True
    return False


def es_encabezado_identificador(encabezado) -> bool:
    return bool(encabezado) and _contiene_palabra(encabezado, PALABRAS_IDENTIFICADOR)


def es_formula(valor) -> bool:
    return isinstance(valor, str) and valor.startswith("=")


def es_numero(valor) -> bool:
    return isinstance(valor, (int, float)) and not isinstance(valor, bool)


@dataclass
class Tabla:
    """Bloque tabular dentro de una hoja: fila de encabezados y filas de datos."""

    fila_encabezado: int
    primera_fila: int
    ultima_fila: int
    primera_col: int
    ultima_col: int
    encabezados: dict = field(default_factory=dict)  # columna -> texto

    @property
    def filas_datos(self) -> int:
        return self.ultima_fila - self.primera_fila + 1


def _fila_valores(ws, fila: int, max_col: int) -> dict:
    valores = {}
    for col in range(1, max_col + 1):
        valor = ws.cell(row=fila, column=col).value
        if valor is not None and str(valor).strip() != "":
            valores[col] = valor
    return valores


def detectar_tablas(ws) -> list[Tabla]:
    """Encuentra las tablas de una hoja.

    Una tabla empieza en una fila con dos o más celdas de texto (los encabezados)
    seguida de una fila con contenido, y termina en la primera fila vacía. Los
    títulos sueltos (una sola celda) y los bloques de notas quedan por fuera.
    """
    tablas: list[Tabla] = []
    max_fila, max_col = ws.max_row, ws.max_column
    fila = 1
    while fila <= max_fila:
        actual = _fila_valores(ws, fila, max_col)
        es_cabecera = (
            len(actual) >= 2
            and all(isinstance(v, str) and not es_formula(v) for v in actual.values())
        )
        if not es_cabecera or fila == max_fila:
            fila += 1
            continue
        siguiente = _fila_valores(ws, fila + 1, max_col)
        if not siguiente:
            fila += 1
            continue
        primera_col, ultima_col = min(actual), max(actual)
        ultima = fila
        cursor = fila + 1
        while cursor <= max_fila:
            valores = _fila_valores(ws, cursor, max_col)
            if not valores:
                break
            primera_col = min(primera_col, min(valores))
            ultima_col = max(ultima_col, max(valores))
            ultima = cursor
            cursor += 1
        tablas.append(
            Tabla(
                fila_encabezado=fila,
                primera_fila=fila + 1,
                ultima_fila=ultima,
                primera_col=primera_col,
                ultima_col=ultima_col,
                encabezados={c: str(v).strip() for c, v in actual.items()},
            )
        )
        fila = cursor + 1
    return tablas


def clasificar_columna(encabezado: str, valores: list) -> str:
    """Devuelve el tipo de una columna: fecha, porcentaje, moneda, entero,
    decimal, identificador o texto. Las fórmulas se clasifican por encabezado."""
    import datetime as _dt

    reales = [v for v in valores if v is not None and not es_formula(v)]
    hay_formulas = any(es_formula(v) for v in valores)
    if reales and all(isinstance(v, (_dt.date, _dt.datetime)) for v in reales):
        return "fecha"
    numeros = [v for v in reales if es_numero(v)]
    textos = [v for v in reales if isinstance(v, str)]
    if textos and len(textos) >= len(numeros):
        return "texto"
    if not numeros and not hay_formulas:
        return "texto"
    if es_encabezado_identificador(encabezado):
        return "identificador"
    if _contiene_palabra(encabezado, PALABRAS_PORCENTAJE):
        if not numeros or all(abs(v) <= 10 for v in numeros):
            return "porcentaje"
    if _contiene_palabra(encabezado, PALABRAS_MONEDA):
        return "moneda"
    if not numeros:
        formulas = [v.upper() for v in valores if es_formula(v)]
        if formulas and all(f.startswith(("=COUNT", "=CONTAR", "=ROWS", "=FILAS")) for f in formulas):
            return "entero"
        return "decimal" if hay_formulas else "texto"
    if all(float(v).is_integer() for v in numeros):
        return "entero"
    return "decimal"


def recalcular_copia(ruta: Path, segundos: int = 120) -> tuple[Path | None, str]:
    """Recalcula el libro con LibreOffice en una carpeta temporal.

    Devuelve (ruta de la copia recalculada, mensaje). La copia la debe borrar
    quien llama (está en su propia carpeta temporal). El original no se toca.
    """
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        return None, "LibreOffice no está instalado; se usaron los valores guardados en el archivo."
    tmp = Path(tempfile.mkdtemp(prefix="betty_recalc_"))
    entrada = tmp / "entrada" / ruta.name
    entrada.parent.mkdir()
    shutil.copy2(ruta, entrada)
    salida = tmp / "salida"
    perfil = (tmp / "perfil").as_uri()
    orden = [
        soffice, f"-env:UserInstallation={perfil}", "--headless", "--norestore",
        "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", str(salida), str(entrada),
    ]
    try:
        subprocess.run(orden, capture_output=True, timeout=segundos, check=False)
    except subprocess.TimeoutExpired:
        shutil.rmtree(tmp, ignore_errors=True)
        return None, f"LibreOffice no respondió en {segundos} segundos; se usaron los valores guardados."
    resultado = salida / (ruta.stem + ".xlsx")
    if not resultado.exists():
        shutil.rmtree(tmp, ignore_errors=True)
        return None, "LibreOffice no pudo recalcular el libro; se usaron los valores guardados."
    return resultado, "Fórmulas recalculadas con LibreOffice."
