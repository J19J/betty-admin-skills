#!/usr/bin/env python3
"""Une varios CSV o XLSX con la misma estructura en un solo libro de trabajo.

Uso:
    python consolidar.py enero.csv febrero.csv marzo.xlsx --salida consolidado.xlsx --marca marca.json

El libro resultante tiene cuatro hojas:
    Datos         datos limpios, con columnas Origen y Fila origen.
    Limpieza      registro de cada cambio: archivo, fila, columna, valor original,
                  valor final y motivo.
    Datos_crudos  todas las filas tal como venían en los archivos, sin tocar.
    Notas         archivos de origen (con huella SHA-256), fecha y reglas aplicadas.

Los archivos de entrada se abren solo para lectura y se comprueba con su huella
que no cambiaron. Nada se rellena ni se estima: las celdas vacías quedan vacías
y se anotan en el registro.
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import hashlib
import re
import sys
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font

sys.path.insert(0, str(Path(__file__).resolve().parent))
from betty_comun import cargar_marca, es_encabezado_identificador, es_numero, sin_tildes  # noqa: E402
from formatear_libro import formatear_libro  # noqa: E402

UMBRAL_TIPO = 0.9  # proporción mínima de valores convertibles para tratar la columna como número o fecha
FORMATOS_FECHA = ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%d.%m.%Y", "%Y/%m/%d", "%d/%m/%y", "%d-%m-%y")
RE_SIMBOLOS = re.compile(r"US\$|COP|USD|EUR|S/|[$€\s\u00a0]")


def huella(ruta: Path) -> str:
    return hashlib.sha256(ruta.read_bytes()).hexdigest()


def clave_columna(nombre) -> str:
    return re.sub(r"\s+", " ", sin_tildes(nombre or ""))


def leer_csv(ruta: Path) -> list[list]:
    crudo = ruta.read_bytes()
    for codificacion in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            texto = crudo.decode(codificacion)
            break
        except UnicodeDecodeError:
            continue
    primera = texto.splitlines()[0] if texto.strip() else ""
    delimitador = max(";,\t|", key=primera.count)
    return [fila for fila in csv.reader(texto.splitlines(), delimiter=delimitador)]


def leer_xlsx(ruta: Path, hoja: str | None) -> list[list]:
    wb = load_workbook(ruta, read_only=True, data_only=True)
    ws = wb[hoja] if hoja and hoja in wb.sheetnames else wb.worksheets[0]
    filas = [list(fila) for fila in ws.iter_rows(values_only=True)]
    wb.close()
    return filas


def vacio(valor) -> bool:
    return valor is None or (isinstance(valor, str) and valor.strip() == "")


def a_numero(texto: str, sep_decimal: str, sep_miles: str):
    """Convierte texto con formato regional a número. Devuelve None si no es un número."""
    t = texto.strip()
    negativo = t.startswith("(") and t.endswith(")")
    t = t.strip("()")
    porcentaje = t.endswith("%")
    t = RE_SIMBOLOS.sub("", t.rstrip("%"))
    if t.startswith(("-", "+")):
        negativo = negativo or t[0] == "-"
        t = t[1:]
    if not re.fullmatch(r"\d[\d.,]*", t):
        return None
    tiene_dec, tiene_mil = sep_decimal in t, sep_miles in t
    if tiene_dec and tiene_mil:
        ultimo = sep_decimal if t.rfind(sep_decimal) > t.rfind(sep_miles) else sep_miles
        otro = sep_miles if ultimo == sep_decimal else sep_decimal
        t = t.replace(otro, "").replace(ultimo, ".")
    elif tiene_mil:
        if re.fullmatch(rf"\d{{1,3}}(?:{re.escape(sep_miles)}\d{{3}})+", t):
            t = t.replace(sep_miles, "")
        elif t.count(sep_miles) == 1:
            t = t.replace(sep_miles, ".")
        else:
            return None
    elif tiene_dec:
        if t.count(sep_decimal) > 1:
            if not re.fullmatch(rf"\d{{1,3}}(?:{re.escape(sep_decimal)}\d{{3}})+", t):
                return None
            t = t.replace(sep_decimal, "")
        else:
            t = t.replace(sep_decimal, ".")
    try:
        numero = float(t)
    except ValueError:
        return None
    if porcentaje:
        numero /= 100
    if negativo:
        numero = -numero
    return int(numero) if numero.is_integer() and not porcentaje else numero


def a_fecha(texto: str):
    t = texto.strip()
    for formato in FORMATOS_FECHA:
        try:
            return dt.datetime.strptime(t, formato).date()
        except ValueError:
            continue
    return None


def codigo_con_ceros(valor) -> bool:
    return isinstance(valor, str) and re.fullmatch(r"0\d+", valor.strip()) is not None


def inferir_tipos(encabezados: list[str], filas: list[dict], sep_decimal: str, sep_miles: str):
    """Devuelve los tipos por columna y avisos sobre columnas con valores mezclados."""
    tipos, avisos = [], []
    for i, encabezado in enumerate(encabezados):
        valores = [f["valores"][i] for f in filas if not vacio(f["valores"][i])]
        if not valores or es_encabezado_identificador(encabezado) or any(codigo_con_ceros(v) for v in valores):
            tipos.append("texto")
            continue
        n_num = sum(
            1 for v in valores
            if es_numero(v) or (isinstance(v, str) and a_numero(v, sep_decimal, sep_miles) is not None)
        )
        n_fec = sum(
            1 for v in valores
            if isinstance(v, (dt.date, dt.datetime)) or (isinstance(v, str) and a_fecha(v) is not None)
        )
        if n_fec / len(valores) >= UMBRAL_TIPO:
            tipos.append("fecha")
        elif n_num / len(valores) >= UMBRAL_TIPO:
            tipos.append("numero")
        else:
            tipos.append("texto")
            mayor = max(n_num, n_fec)
            if mayor / len(valores) >= 0.5:
                clase = "números" if n_num >= n_fec else "fechas"
                avisos.append((encabezado, f"{len(valores) - mayor} de {len(valores)} valores no son {clase}"))
    return tipos, avisos


def consolidar(rutas: list[Path], hoja: str | None, marca: dict, claves: list[str] | None,
               conservar_duplicados: bool, fecha: dt.date):
    regional = marca["regional"]
    sep_decimal, sep_miles = regional.get("separador_decimal", ","), regional.get("separador_miles", ".")
    registro: list[list] = []
    crudas: list[list] = []
    filas: list[dict] = []
    fuentes: list[dict] = []
    encabezados: list[str] = []
    claves_base: list[str] = []

    def anotar(archivo, fila, columna, tipo, original, final, motivo):
        registro.append([archivo, fila, columna, tipo, "" if original is None else str(original),
                         "" if final is None else str(final), motivo])

    for ruta in rutas:
        contenido = leer_csv(ruta) if ruta.suffix.lower() in (".csv", ".txt", ".tsv") else leer_xlsx(ruta, hoja)
        while contenido and all(vacio(v) for v in contenido[0]):
            contenido.pop(0)
        if not contenido:
            raise ValueError(f"{ruta.name}: el archivo está vacío")
        cabecera = ["" if c is None else str(c).strip() for c in contenido[0]]
        while cabecera and cabecera[-1] == "":
            cabecera.pop()
        claves_archivo = [clave_columna(c) for c in cabecera]
        if not encabezados:
            if "" in claves_archivo or len(set(claves_archivo)) != len(claves_archivo):
                raise ValueError(f"{ruta.name}: hay encabezados vacíos o repetidos: {cabecera}")
            encabezados, claves_base = cabecera, claves_archivo
        elif set(claves_archivo) != set(claves_base):
            faltan = [e for e, c in zip(encabezados, claves_base) if c not in claves_archivo]
            sobran = [e for e, c in zip(cabecera, claves_archivo) if c not in claves_base]
            raise ValueError(
                f"{ruta.name}: la estructura no coincide con {rutas[0].name}. "
                f"Faltan: {faltan or 'ninguna'}. Sobran: {sobran or 'ninguna'}."
            )
        elif claves_archivo != claves_base:
            anotar(ruta.name, 1, "", "Columnas reordenadas", "; ".join(cabecera), "; ".join(encabezados),
                   "El archivo traía las mismas columnas en otro orden")
        posicion = [claves_archivo.index(c) for c in claves_base]
        leidas = 0
        for n_fila, fila in enumerate(contenido[1:], start=2):
            valores = [fila[p] if p < len(fila) else None for p in posicion]
            crudas.append([ruta.name, n_fila] + valores)
            leidas += 1
            if all(vacio(v) for v in valores):
                anotar(ruta.name, n_fila, "", "Fila vacía descartada", "", "", "La fila no tenía ningún dato")
                continue
            filas.append({"archivo": ruta.name, "fila": n_fila, "valores": valores})
        fuentes.append({"archivo": ruta.name, "formato": ruta.suffix.lower().lstrip("."), "leidas": leidas,
                        "sha256": huella(ruta),
                        "modificado": dt.datetime.fromtimestamp(ruta.stat().st_mtime).date()})

    # 1. Espacios sobrantes
    for f in filas:
        for i, valor in enumerate(f["valores"]):
            if isinstance(valor, str):
                limpio = re.sub(r"\s+", " ", valor.replace("\u00a0", " ")).strip()
                if limpio != valor:
                    if limpio:
                        anotar(f["archivo"], f["fila"], encabezados[i], "Espacios recortados",
                               repr(valor), limpio, "Espacios al inicio, al final o repetidos")
                    f["valores"][i] = limpio or None

    # 2. Tipos por columna
    tipos, avisos = inferir_tipos(encabezados, filas, sep_decimal, sep_miles)
    for columna, detalle in avisos:
        anotar("(todos)", None, columna, "Columna dejada como texto", "", "",
               f"{detalle}; corrija el origen o conviértala a mano antes de calcular con ella")
    fechas_csv: dict = {}
    for f in filas:
        for i, valor in enumerate(f["valores"]):
            columna = encabezados[i]
            if vacio(valor):
                f["valores"][i] = None
                anotar(f["archivo"], f["fila"], columna, "Celda vacía (sin modificar)", "", "",
                       "Dato faltante en el origen; no se rellenó")
                continue
            if tipos[i] == "numero" and isinstance(valor, str):
                numero = a_numero(valor, sep_decimal, sep_miles)
                if numero is None:
                    anotar(f["archivo"], f["fila"], columna, "Valor no convertible (sin modificar)",
                           valor, valor, "La columna es numérica y este valor no es un número")
                else:
                    f["valores"][i] = numero
                    if not re.fullmatch(r"-?\d+(\.\d+)?", valor):
                        anotar(f["archivo"], f["fila"], columna, "Texto convertido a número", valor, numero,
                               "Tenía separadores, símbolo de moneda o signo de porcentaje")
            elif tipos[i] == "fecha":
                if isinstance(valor, dt.datetime):
                    f["valores"][i] = valor.date()
                elif isinstance(valor, str):
                    fecha_valor = a_fecha(valor)
                    if fecha_valor is None:
                        anotar(f["archivo"], f["fila"], columna, "Valor no convertible (sin modificar)",
                               valor, valor, "La columna es de fechas y este valor no es una fecha reconocible")
                    else:
                        f["valores"][i] = fecha_valor
                        if f["archivo"].lower().endswith((".xlsx", ".xlsm")):
                            anotar(f["archivo"], f["fila"], columna, "Texto convertido a fecha", valor,
                                   fecha_valor.strftime("%d/%m/%Y"), "Fecha escrita como texto en una columna de fechas")
                        else:
                            # En CSV toda fecha llega como texto: se resume por archivo y columna.
                            grupo = fechas_csv.setdefault((f["archivo"], columna), [0, valor, fecha_valor])
                            grupo[0] += 1
    for (archivo, columna), (cuantas, ejemplo, leida) in fechas_csv.items():
        anotar(archivo, None, columna, "Fechas leídas desde texto", f"{ejemplo} (ejemplo)", leida.strftime("%d/%m/%Y"),
               f"{cuantas} fechas del archivo interpretadas; las ambiguas se leen como día/mes/año")

    # 3. Duplicados
    if claves:
        indices = []
        for c in claves:
            if clave_columna(c) not in claves_base:
                raise ValueError(f"La columna clave '{c}' no existe. Columnas: {encabezados}")
            indices.append(claves_base.index(clave_columna(c)))
    else:
        indices = list(range(len(encabezados)))
    vistos: dict = {}
    finales = []
    for f in filas:
        clave = tuple(f["valores"][i] for i in indices)
        if clave in vistos:
            primero = vistos[clave]
            tipo = "Duplicado señalado (se conserva)" if conservar_duplicados else "Duplicado retirado"
            anotar(f["archivo"], f["fila"], "", tipo, " | ".join("" if v is None else str(v) for v in clave), "",
                   f"Igual a la fila {primero['fila']} de {primero['archivo']}")
            if not conservar_duplicados:
                continue
        else:
            vistos[clave] = f
        finales.append(f)

    # Libro de salida
    wb = Workbook()
    ws = wb.active
    ws.title = "Datos"
    ws.append(["Origen", "Fila origen"] + encabezados)
    for f in finales:
        ws.append([f["archivo"], f["fila"]] + f["valores"])

    wl = wb.create_sheet("Limpieza")
    wl.append(["Archivo", "Fila origen", "Columna", "Tipo de cambio", "Valor original", "Valor final", "Motivo"])
    for entrada in registro:
        wl.append(entrada)
    if not registro:
        wl.append(["(ninguno)", None, "", "Sin cambios", "", "", "Los archivos no requirieron limpieza"])

    wc = wb.create_sheet("Datos_crudos")
    wc.append(["Origen", "Fila origen"] + encabezados)
    for fila in crudas:
        wc.append(fila)

    wn = wb.create_sheet("Notas")
    wn["A1"] = "Notas de consolidación"
    cuerpo = marca["tipografia"]["cuerpo"]
    wn["A1"].font = Font(name=marca["tipografia"]["titulos"], bold=True, size=14, color=marca["colores"]["primario"])
    wn["A2"] = f"Consolidado el {fecha.strftime('%d/%m/%Y')} con consolidar.py (skill professional-excel)."
    wn.append([])
    wn.append(["Archivo de origen", "Formato", "Filas leídas", "Filas en Datos", "Última modificación", "Huella SHA-256"])
    for fuente in fuentes:
        en_datos = sum(1 for f in finales if f["archivo"] == fuente["archivo"])
        wn.append([fuente["archivo"], fuente["formato"], fuente["leidas"], en_datos,
                   fuente["modificado"], fuente["sha256"]])
    wn.append(["Total", "", f"=SUM(C5:C{4 + len(fuentes)})", f"=SUM(D5:D{4 + len(fuentes)})", "", ""])
    wn.append([])
    notas = [
        "Reglas aplicadas",
        "La hoja Datos_crudos conserva todas las filas tal como venían; no debe editarse.",
        "La hoja Limpieza registra cada cambio hecho para llegar a la hoja Datos.",
        "Las celdas vacías del origen quedan vacías: no se rellenan ni se estiman.",
        f"Números en texto se leyeron con '{sep_decimal}' como separador decimal y '{sep_miles}' como separador de miles.",
        "Fechas en texto se leyeron como día/mes/año.",
        ("Los duplicados exactos se señalan en Limpieza y se conservan en Datos." if conservar_duplicados
         else "Los duplicados exactos se retiraron de Datos y siguen visibles en Datos_crudos."),
    ]
    for i, nota in enumerate(notas):
        wn.append([nota])
        if i == 0:
            wn.cell(row=wn.max_row, column=1).font = Font(name=cuerpo, bold=True)

    formatear_libro(wb, marca)
    wn.column_dimensions["A"].width = 34
    wn.freeze_panes = None
    wn.print_title_rows = None
    resumen = {
        "filas_leidas": len(crudas), "filas_datos": len(finales), "cambios": len(registro),
        "tipos": dict(zip(encabezados, tipos)),
        "por_tipo": {t: sum(1 for r in registro if r[3] == t) for t in sorted({r[3] for r in registro})},
    }
    return wb, resumen


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="Consolida CSV o XLSX de igual estructura en un libro con registro de limpieza.")
    ap.add_argument("archivos", nargs="+", help="Archivos de entrada (.csv, .xlsx)")
    ap.add_argument("--salida", required=True, help="Libro .xlsx de salida")
    ap.add_argument("--marca", help="JSON de identidad y configuración regional")
    ap.add_argument("--hoja", help="Nombre de la hoja a leer en los .xlsx (por defecto, la primera)")
    ap.add_argument("--clave", nargs="+", help="Columnas que identifican un registro para detectar duplicados "
                                                "(por defecto, todas)")
    ap.add_argument("--conservar-duplicados", action="store_true", help="Señala los duplicados sin retirarlos")
    ap.add_argument("--fecha", help="Fecha de consolidación AAAA-MM-DD (por defecto, hoy)")
    args = ap.parse_args(argv)

    rutas = [Path(a) for a in args.archivos]
    salida = Path(args.salida)
    for ruta in rutas:
        if not ruta.is_file():
            print(f"No existe el archivo: {ruta}", file=sys.stderr)
            return 2
        if ruta.suffix.lower() not in (".csv", ".txt", ".tsv", ".xlsx", ".xlsm"):
            print(f"Formato no soportado: {ruta.name}", file=sys.stderr)
            return 2
        if ruta.resolve() == salida.resolve():
            print("La salida no puede ser uno de los archivos de entrada.", file=sys.stderr)
            return 2
    try:
        marca = cargar_marca(args.marca)
        fecha = dt.date.fromisoformat(args.fecha) if args.fecha else dt.date.today()
        antes = {ruta: huella(ruta) for ruta in rutas}
        wb, resumen = consolidar(rutas, args.hoja, marca, args.clave, args.conservar_duplicados, fecha)
    except (OSError, ValueError) as exc:
        print(f"No se pudo consolidar: {exc}", file=sys.stderr)
        return 2
    if any(huella(ruta) != antes[ruta] for ruta in rutas):
        print("Error: un archivo de entrada cambió durante el proceso. No se guardó la salida.", file=sys.stderr)
        return 3
    wb.save(salida)
    print(f"Libro consolidado: {salida}")
    print(f"  Archivos: {len(rutas)}. Filas leídas: {resumen['filas_leidas']}. Filas en Datos: {resumen['filas_datos']}.")
    print(f"  Tipos detectados: {resumen['tipos']}")
    print(f"  Cambios registrados en Limpieza: {resumen['cambios']}")
    for tipo, cuantos in resumen["por_tipo"].items():
        print(f"    {tipo}: {cuantos}")
    print("  Archivos de entrada sin modificar (huellas SHA-256 iguales antes y después).")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
