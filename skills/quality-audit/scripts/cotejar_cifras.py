#!/usr/bin/env python3
"""Coteja las cifras de un entregable contra sus fuentes.

Extrae números, porcentajes, montos, fechas y horas del entregable
(.docx, .md, .txt) y de las fuentes (.xlsx, .csv, .docx, .md, .txt),
normaliza los formatos regionales (1.234,5 frente a 1,234.5) y lista:

  1. las cifras del entregable que no aparecen en ninguna fuente,
  2. las que solo coinciden al redondear una cifra de la fuente,
  3. los marcadores [DATO PENDIENTE: ...] que sigan en el entregable.

Una cifra sin coincidencia NO es necesariamente falsa: puede ser un
cálculo legítimo (una suma, una variación, un porcentaje) o venir de una
fuente que no se entregó al script. El resultado es una lista de puntos
por revisar, no un veredicto.

Uso:
    python cotejar_cifras.py ENTREGABLE FUENTE [FUENTE ...] [opciones]

Dependencias: solo la biblioteca estándar de Python 3.8 o superior. Los
.docx se leen con zipfile, sin python-docx. Los .xlsx necesitan openpyxl;
si no está instalado, exporta la hoja a .csv.

Códigos de salida: 0 sin puntos por revisar, 1 con puntos por revisar,
2 error de uso o de lectura.
"""

from __future__ import annotations

import argparse
import bisect
import json
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_EVEN, ROUND_HALF_UP
from pathlib import Path

EXT_ENTREGABLE = {".docx", ".md", ".txt"}
EXT_FUENTE = {".xlsx", ".xlsm", ".csv", ".docx", ".md", ".txt"}

# ---------------------------------------------------------------------------
# Patrones
# ---------------------------------------------------------------------------

MESES = {
    "enero": 1, "febrero": 2, "marzo": 3, "abril": 4, "mayo": 5, "junio": 6,
    "julio": 7, "agosto": 8, "septiembre": 9, "setiembre": 9, "octubre": 10,
    "noviembre": 11, "diciembre": 12,
}
_MES = "|".join(MESES)

RE_URL = re.compile(r"https?://\S+|www\.\S+|\b[\w.+-]+@[\w-]+\.[\w.-]+\b")
RE_MARCADOR = re.compile(r"\[\s*DATO\s+PENDIENTE[^\]\n]*\]?", re.IGNORECASE)
RE_MARCADOR_OTRO = re.compile(
    r"\[\s*(?:PENDIENTE|COMPLETAR|POR\s+DEFINIR|POR\s+CONFIRMAR|INSERTAR|TBD|TODO|X{2,})"
    r"[^\]\n]*\]|\bX{4,}\b|\blorem\s+ipsum\b",
    re.IGNORECASE,
)
RE_NUMERACION = re.compile(
    r"^\s*(?:[#>*\-]+\s*)*\d{1,3}(?:\.\d{1,3})*[.)](?=\s)"   # "1." "2.3." "4)"
    r"|^\s*#+\s*\d{1,3}(?:\.\d{1,3})*(?=\s)"                 # "## 3.2 Título"
)

RE_ISO = re.compile(r"(?<![\d/.\-])(\d{4})-(\d{1,2})-(\d{1,2})(?!\d)")
RE_DMA = re.compile(r"(?<![\d/.,\-])(\d{1,2})([/.\-])(\d{1,2})\2(\d{4}|\d{2})(?!\d)")
RE_LARGA = re.compile(
    rf"(?<![\d.,])(\d{{1,2}})(?:\.?[º°])?\s+de\s+({_MES})\b(?:\s+(?:de|del)\s+(\d{{4}})\b)?",
    re.IGNORECASE,
)
RE_MES_ANIO = re.compile(rf"\b({_MES})\s+(?:(?:de|del)\s+)?(\d{{4}})\b", re.IGNORECASE)
RE_HORA = re.compile(r"(?<![\d:.,])([01]?\d|2[0-3]):([0-5]\d)(?::[0-5]\d)?(?![\d:])")

_ESP = " \u00a0\u2009\u202f"
_NUM = rf"\d{{1,3}}(?:[.,'’{_ESP}]\d{{3}})+(?:[.,]\d+)?|\d+(?:[.,]\d+)?"
_MON = r"US\$|USD|COP|CLP|MXN|ARS|PEN|EUR|UF|S/\.?|Bs\.?|\$|€"
RE_NUM = re.compile(
    rf"(?<![\w.,])(?P<mon>(?:{_MON})[{_ESP}]?)?(?P<num>{_NUM})(?![.,]?\d)"
)
RE_ESCALA = re.compile(
    rf"[{_ESP}]?(mil[{_ESP}]+millones|millones|millón|billones|billón|mil|MM|M|k)\b"
)
RE_PCT = re.compile(rf"[{_ESP}]?(%|por[{_ESP}]+ciento\b)")
RE_MON_POST = re.compile(
    rf"[{_ESP}]?(?:(?:{_MON})(?!\w)|(?:de[{_ESP}]+)?(?:pesos|d[oó]lares|euros|soles|bolivianos)\b)",
    re.IGNORECASE,
)
RE_ORDINAL = re.compile(r"\.?[ºª]")

ESCALAS = {
    "mil": [Decimal(1000)],
    "millón": [Decimal(10) ** 6],
    "millones": [Decimal(10) ** 6],
    "milmillones": [Decimal(10) ** 9],
    "billón": [Decimal(10) ** 12],
    "billones": [Decimal(10) ** 12],
    "k": [Decimal(1000)],
    "MM": [Decimal(10) ** 6],
    # "M" se usa para miles en unos sectores y para millones en otros.
    "M": [Decimal(10) ** 6, Decimal(1000)],
}


# ---------------------------------------------------------------------------
# Estructuras
# ---------------------------------------------------------------------------

@dataclass
class Fragmento:
    ubicacion: str
    texto: str


@dataclass
class Cifra:
    tipo: str                 # numero, porcentaje, monto, fecha, fecha_parcial, mes_anio, hora
    texto: str                # tal como está escrita
    ubicacion: str
    contexto: str = ""
    # Para tipos numéricos: lista de (valor, unidad de redondeo, nota).
    candidatos: list = field(default_factory=list)
    # Para fechas y horas: claves normalizadas (más de una si es ambigua).
    claves: list = field(default_factory=list)
    partes: list = field(default_factory=list)   # cifras alternativas si la unión por espacio es dudosa
    ambigua: bool = False


@dataclass
class Documento:
    ruta: Path
    fragmentos: list = field(default_factory=list)
    cifras_directas: list = field(default_factory=list)   # celdas numéricas o de fecha de un .xlsx
    columnas: list = field(default_factory=list)          # (etiqueta, [Decimal]) de celdas tipadas
    columnas_texto: list = field(default_factory=list)    # (etiqueta, [texto de celda]) de .csv
    avisos: list = field(default_factory=list)
    formato: str = "auto"                                 # es, en o indeterminado tras inferir
    evidencia: dict = field(default_factory=lambda: {"es": 0, "en": 0})


# ---------------------------------------------------------------------------
# Lectura de archivos
# ---------------------------------------------------------------------------

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
MC_FALLBACK = "{http://schemas.openxmlformats.org/markup-compatibility/2006}Fallback"


def _texto_parrafo(p, anidados):
    """Texto de un párrafo de Word. Omite texto eliminado con control de cambios
    (w:delText), campos y el contenido alternativo duplicado; los párrafos
    anidados (cuadros de texto) se devuelven aparte."""
    trozos = []

    def bajar(nodo):
        for hijo in nodo:
            etiqueta = hijo.tag
            if etiqueta == W + "p":
                anidados.append(hijo)
            elif etiqueta == MC_FALLBACK:
                continue
            elif etiqueta == W + "t":
                trozos.append(hijo.text or "")
            elif etiqueta == W + "tab":
                trozos.append("\t")
            elif etiqueta in (W + "br", W + "cr"):
                trozos.append(" ")
            elif etiqueta == W + "noBreakHyphen":
                trozos.append("-")
            else:
                bajar(hijo)

    bajar(p)
    return "".join(trozos)


def _parrafos_xml(raiz):
    """Párrafos en orden de lectura, incluidos los de tablas y cuadros de texto."""
    salida = []

    def bajar(nodo):
        for hijo in nodo:
            if hijo.tag == MC_FALLBACK:
                continue
            if hijo.tag == W + "p":
                pendientes = [hijo]
                while pendientes:
                    p = pendientes.pop(0)
                    anidados = []
                    salida.append(_texto_parrafo(p, anidados))
                    pendientes = anidados + pendientes
            else:
                bajar(hijo)

    bajar(raiz)
    return salida


def leer_docx(ruta: Path) -> Documento:
    doc = Documento(ruta)
    try:
        z = zipfile.ZipFile(ruta)
    except zipfile.BadZipFile:
        raise ValueError(f"{ruta.name} no es un .docx válido")
    with z:
        nombres = z.namelist()
        if "word/document.xml" not in nombres:
            raise ValueError(f"{ruta.name} no es un .docx válido")
        partes = [("", "word/document.xml")]
        for n in sorted(nombres):
            m = re.fullmatch(r"word/(header|footer|footnotes|endnotes)\d*\.xml", n)
            if m:
                rotulo = {"header": "encabezado", "footer": "pie de página",
                          "footnotes": "notas al pie", "endnotes": "notas finales"}[m.group(1)]
                partes.append((rotulo, n))
        for rotulo, nombre in partes:
            raiz = ET.fromstring(z.read(nombre))
            n = 0
            for texto in _parrafos_xml(raiz):
                if not texto.strip():
                    continue
                n += 1
                ubic = f"párrafo {n}" if not rotulo else f"{rotulo}, párrafo {n}"
                doc.fragmentos.append(Fragmento(ubic, texto))
    return doc


def _decodificar(datos: bytes) -> str:
    for cod in ("utf-8-sig", "cp1252"):
        try:
            return datos.decode(cod)
        except UnicodeDecodeError:
            continue
    return datos.decode("latin-1", errors="replace")


def leer_texto(ruta: Path) -> Documento:
    doc = Documento(ruta)
    for i, linea in enumerate(_decodificar(ruta.read_bytes()).splitlines(), 1):
        if linea.strip():
            doc.fragmentos.append(Fragmento(f"línea {i}", linea))
    return doc


def _delimitador_csv(texto: str) -> str:
    primera = next((l for l in texto.splitlines() if l.strip()), "")
    fuera, dentro = [], False
    for c in primera:
        if c == '"':
            dentro = not dentro
        elif not dentro:
            fuera.append(c)
    fuera = "".join(fuera)
    for d in (";", "\t", "|"):
        if d in fuera:
            return d
    return ","


def leer_csv(ruta: Path) -> Documento:
    import csv
    import io

    doc = Documento(ruta)
    texto = _decodificar(ruta.read_bytes())
    filas = list(csv.reader(io.StringIO(texto, newline=""), delimiter=_delimitador_csv(texto)))
    if not filas:
        return doc
    encabezado = filas[0]
    ancho = max(len(f) for f in filas)
    columnas = [[] for _ in range(ancho)]
    for i, fila in enumerate(filas, 1):
        for j, celda in enumerate(fila):
            if not celda.strip():
                continue
            nombre = encabezado[j].strip() if j < len(encabezado) and i > 1 else ""
            ubic = f"fila {i}, columna {j + 1}" + (f" ({nombre})" if nombre else "")
            doc.fragmentos.append(Fragmento(ubic, celda))
            if i > 1:
                columnas[j].append(celda)
    for j, celdas in enumerate(columnas):
        nombre = encabezado[j].strip() if j < len(encabezado) else ""
        doc.columnas_texto.append((nombre or f"columna {j + 1}", celdas))
    return doc


def _decimal_de_float(v) -> Decimal:
    if isinstance(v, int):
        return Decimal(v)
    return Decimal(repr(round(v, 10)))


def leer_xlsx(ruta: Path) -> Documento:
    try:
        import openpyxl
    except ImportError:
        raise ValueError(
            f"para leer {ruta.name} hace falta openpyxl (pip install openpyxl); "
            "como alternativa, exporta la hoja a .csv"
        )
    from openpyxl.utils import get_column_letter

    doc = Documento(ruta)
    libro = openpyxl.load_workbook(ruta, data_only=True)
    libro_formulas = openpyxl.load_workbook(ruta, data_only=False)
    sin_cache = 0
    for hoja in libro.worksheets:
        hoja_f = libro_formulas[hoja.title]
        columnas = {}
        encabezados = {}
        for fila in hoja.iter_rows():
            for celda in fila:
                v = celda.value
                ubic = f"hoja «{hoja.title}», celda {celda.coordinate}"
                if v is None:
                    f = hoja_f[celda.coordinate].value
                    if isinstance(f, str) and f.startswith("="):
                        sin_cache += 1
                    continue
                if isinstance(v, bool):
                    continue
                if isinstance(v, (datetime, date)):
                    d = v.date() if isinstance(v, datetime) else v
                    doc.cifras_directas.append(
                        Cifra("fecha", d.isoformat(), ubic, claves=[d.isoformat()]))
                    continue
                if isinstance(v, (int, float)):
                    try:
                        val = _decimal_de_float(v)
                    except InvalidOperation:
                        continue
                    if not val.is_finite():
                        continue
                    es_pct = "%" in (celda.number_format or "")
                    cands = [(val, Decimal(0), "")]
                    if es_pct:
                        cands.insert(0, (val * 100, Decimal(0), "celda con formato de porcentaje"))
                    doc.cifras_directas.append(
                        Cifra("porcentaje" if es_pct else "numero", str(val), ubic, candidatos=cands))
                    columnas.setdefault(celda.column, []).append(val * 100 if es_pct else val)
                    continue
                texto = str(v)
                if texto.strip():
                    doc.fragmentos.append(Fragmento(ubic, texto))
                    if celda.column not in columnas and celda.column not in encabezados:
                        encabezados[celda.column] = texto.strip()
        for col, valores in columnas.items():
            nombre = encabezados.get(col) or f"columna {get_column_letter(col)}"
            doc.columnas.append((f"«{nombre}» de la hoja «{hoja.title}»", valores))
    if sin_cache:
        doc.avisos.append(
            f"{ruta.name}: {sin_cache} celdas con fórmula no tienen valor guardado. "
            "Abre el archivo en Excel o LibreOffice, guárdalo y vuelve a ejecutar el cotejo; "
            "hasta entonces esos resultados no se comparan."
        )
    return doc


def leer(ruta: Path) -> Documento:
    ext = ruta.suffix.lower()
    if ext == ".docx":
        return leer_docx(ruta)
    if ext in (".xlsx", ".xlsm"):
        return leer_xlsx(ruta)
    if ext == ".csv":
        return leer_csv(ruta)
    if ext in (".md", ".txt"):
        return leer_texto(ruta)
    raise ValueError(f"formato no admitido: {ruta.name}")


# ---------------------------------------------------------------------------
# Interpretación de números
# ---------------------------------------------------------------------------

def interpretar_numero(crudo: str, formato: str = "auto"):
    """Devuelve (candidatos, evidencia, ambiguo).

    candidatos: lista de (Decimal, cantidad de decimales).
    evidencia: "es" (punto de miles, coma decimal), "en" (al revés) o None.
    formato: "es", "en" o "auto". En "auto", un número como 1.234 o 1,234
    admite dos lecturas y se devuelven ambas.
    """
    s = re.sub(rf"[{_ESP}'’]", "", crudo)
    agrupado_por_espacio = s != crudo
    puntos, comas = s.count("."), s.count(",")

    def dec(txt, ndec):
        return (Decimal(txt), ndec)

    try:
        if not puntos and not comas:
            return [dec(s, 0)], None, False
        if puntos and comas:
            ult = max(s.rfind("."), s.rfind(","))
            sep_dec = s[ult]
            sep_mil = "," if sep_dec == "." else "."
            if sep_mil in s[ult:]:
                return [], None, False
            entero = s[:ult].replace(sep_mil, "")
            frac = s[ult + 1:]
            return [dec(f"{entero}.{frac}", len(frac))], ("es" if sep_dec == "," else "en"), False
        sep = "." if puntos else ","
        grupos = s.split(sep)
        if len(grupos) > 2:
            if all(len(g) == 3 for g in grupos[1:]) and 1 <= len(grupos[0]) <= 3:
                return [dec("".join(grupos), 0)], ("es" if sep == "." else "en"), False
            return [], None, False
        entero, frac = grupos
        if agrupado_por_espacio:
            # 1 234,5 o 1 234.5: el espacio ya separa los miles
            return [dec(f"{entero}.{frac}", len(frac))], ("es" if sep == "," else "en"), False
        dudoso = len(frac) == 3 and 1 <= len(entero) <= 3 and not entero.startswith("0")
        if not dudoso:
            return [dec(f"{entero}.{frac}", len(frac))], ("es" if sep == "," else "en"), False
        miles = dec(entero + frac, 0)
        decimal = dec(f"{entero}.{frac}", 3)
        if formato == "es":
            return [miles if sep == "." else decimal], None, False
        if formato == "en":
            return [miles if sep == "," else decimal], None, False
        return [miles, decimal], None, True
    except InvalidOperation:
        return [], None, False


def _fecha_valida(a, m, d):
    try:
        return date(a, m, d).isoformat()
    except ValueError:
        return None


def _contexto(texto, ini, fin, margen=45):
    a, b = max(0, ini - margen), min(len(texto), fin + margen)
    trozo = re.sub(r"\s+", " ", texto[a:b]).strip()
    return ("…" if a > 0 else "") + trozo + ("…" if b < len(texto) else "")


def _enmascarar(texto, ini, fin):
    return texto[:ini] + " " * (fin - ini) + texto[fin:]


def extraer_cifras(frag: Fragmento, formato: str, orden_fechas: str,
                   evidencia: dict, es_entregable: bool, no_interpretadas: list):
    """Extrae las cifras de un fragmento de texto."""
    original = frag.texto
    texto = original
    cifras = []

    for m in list(RE_URL.finditer(texto)):
        texto = _enmascarar(texto, m.start(), m.end())
    for patron in (RE_MARCADOR, RE_MARCADOR_OTRO):
        for m in list(patron.finditer(texto)):
            texto = _enmascarar(texto, m.start(), m.end())
    if es_entregable:
        m = RE_NUMERACION.match(texto)
        if m:
            texto = _enmascarar(texto, m.start(), m.end())

    def nueva(tipo, m_ini, m_fin, **kw):
        c = Cifra(tipo, original[m_ini:m_fin].strip(), frag.ubicacion,
                  _contexto(original, m_ini, m_fin), **kw)
        cifras.append((m_ini, c))
        return c

    # Fechas
    for m in list(RE_ISO.finditer(texto)):
        clave = _fecha_valida(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        if clave:
            nueva("fecha", m.start(), m.end(), claves=[clave])
            texto = _enmascarar(texto, m.start(), m.end())
    for m in list(RE_DMA.finditer(texto)):
        a_txt, sep = m.group(4), m.group(2)
        if len(a_txt) == 2 and sep != "/":
            continue
        anio = int(a_txt) + (2000 if len(a_txt) == 2 else 0)
        p, q = int(m.group(1)), int(m.group(3))
        dma, mda = _fecha_valida(anio, q, p), _fecha_valida(anio, p, q)
        if orden_fechas == "dma":
            claves = [dma] if dma else []
        elif orden_fechas == "mda":
            claves = [mda] if mda else []
        else:
            claves = [c for c in (dma, mda) if c]
        claves = list(dict.fromkeys(claves))
        if claves:
            nueva("fecha", m.start(), m.end(), claves=claves, ambigua=len(claves) > 1)
            texto = _enmascarar(texto, m.start(), m.end())
    for m in list(RE_LARGA.finditer(texto)):
        dia, mes = int(m.group(1)), MESES[m.group(2).lower()]
        if m.group(3):
            clave = _fecha_valida(int(m.group(3)), mes, dia)
            if clave:
                nueva("fecha", m.start(), m.end(), claves=[clave])
                texto = _enmascarar(texto, m.start(), m.end())
        elif _fecha_valida(2024, mes, dia):
            nueva("fecha_parcial", m.start(), m.end(), claves=[f"--{mes:02d}-{dia:02d}"])
            texto = _enmascarar(texto, m.start(), m.end())
    for m in list(RE_MES_ANIO.finditer(texto)):
        anio = int(m.group(2))
        if 1900 <= anio <= 2200:
            nueva("mes_anio", m.start(), m.end(),
                  claves=[f"{anio:04d}-{MESES[m.group(1).lower()]:02d}"])
            texto = _enmascarar(texto, m.start(), m.end())
    for m in list(RE_HORA.finditer(texto)):
        nueva("hora", m.start(), m.end(), claves=[f"{int(m.group(1)):02d}:{m.group(2)}"])
        texto = _enmascarar(texto, m.start(), m.end())

    # Números
    for m in RE_NUM.finditer(texto):
        crudo = m.group("num")
        fin = m.end()
        if RE_ORDINAL.match(texto, fin):
            continue
        cands, evid, ambiguo = interpretar_numero(crudo, formato)
        if not cands:
            no_interpretadas.append(f"{frag.ubicacion}: «{crudo}»")
            continue
        if evid:
            # Un número con dos separadores o varios grupos pesa más que un decimal suelto.
            fuerte = ("." in crudo and "," in crudo) or len(re.findall(r"[.,]", crudo)) > 1
            evidencia[evid] += 3 if fuerte else 1

        tipo = "monto" if m.group("mon") else "numero"
        factores = [Decimal(1)]
        me = RE_ESCALA.match(texto, fin)
        if me:
            factores = ESCALAS[re.sub(r"\s+", "", me.group(1))] + [Decimal(1)]
            fin = me.end()
        mp = RE_PCT.match(texto, fin)
        if mp:
            tipo = "porcentaje"
            fin = mp.end()
        else:
            mm = RE_MON_POST.match(texto, fin)
            if mm:
                tipo = "monto"
                fin = mm.end()

        candidatos = []
        for valor, ndec in cands:
            unidad = Decimal(1).scaleb(-ndec)
            for f in factores:
                nota = "" if f == 1 or not me else f"leído como {me.group(1).strip()}"
                if f == 1 and me:
                    nota = "sin aplicar la escala"
                candidatos.append((valor * f, unidad * f, nota))
        c = nueva(tipo, m.start(), fin, candidatos=candidatos, ambigua=ambiguo)

        # Una unión por espacio corriente puede ser dos cifras distintas ("Tabla 3 250 unidades").
        if " " in crudo and not re.search(r"[\u00a0\u2009\u202f'’]", crudo):
            for trozo in re.split(r" ", crudo):
                pc, _, _ = interpretar_numero(trozo, formato)
                if pc:
                    v, nd = pc[0]
                    c.partes.append(Cifra("numero", trozo, frag.ubicacion, c.contexto,
                                          candidatos=[(v, Decimal(1).scaleb(-nd), "")]))

    cifras.sort(key=lambda t: t[0])
    return [c for _, c in cifras]


def marcadores(frag: Fragmento):
    hallados = []
    for m in RE_MARCADOR.finditer(frag.texto):
        hallados.append(("pendiente", m.group(0), frag.ubicacion))
    resto = RE_MARCADOR.sub(lambda m: " " * len(m.group(0)), frag.texto)
    for m in RE_MARCADOR_OTRO.finditer(resto):
        hallados.append(("otro", m.group(0), frag.ubicacion))
    return hallados


def procesar(doc: Documento, formato: str, orden_fechas: str, es_entregable: bool):
    """Devuelve (cifras, no_interpretadas). Infiere el formato si es 'auto'."""
    descartes = []
    if formato == "auto":
        evid = {"es": 0, "en": 0}
        for frag in doc.fragmentos:
            extraer_cifras(frag, "auto", orden_fechas, evid, es_entregable, [])
        doc.evidencia = evid
        if evid["es"] > evid["en"]:
            formato = "es"
        elif evid["en"] > evid["es"]:
            formato = "en"
    else:
        evid = {"es": 0, "en": 0}
        for frag in doc.fragmentos:
            extraer_cifras(frag, formato, orden_fechas, evid, es_entregable, [])
        doc.evidencia = evid
    doc.formato = formato if formato != "auto" else "indeterminado"
    lectura = formato  # "auto" conserva las dos lecturas de los números dudosos
    cifras = []
    for frag in doc.fragmentos:
        cifras.extend(extraer_cifras(frag, lectura, orden_fechas, {"es": 0, "en": 0},
                                     es_entregable, descartes))
    cifras.extend(doc.cifras_directas)
    # Columnas de un .csv: solo las celdas que son un número completo.
    for nombre, celdas in doc.columnas_texto:
        valores = []
        for celda in celdas:
            t = celda.strip()
            m = RE_NUM.fullmatch(t.rstrip("% ").strip())
            if not m:
                continue
            cands, _, _ = interpretar_numero(m.group("num"), lectura)
            if len(cands) == 1:
                valores.append(cands[0][0])
        if len(valores) >= 2:
            doc.columnas.append((f"«{nombre}» de {doc.ruta.name}", valores))
    return cifras, descartes


# ---------------------------------------------------------------------------
# Índice de fuentes y cotejo
# ---------------------------------------------------------------------------

class Indice:
    def __init__(self):
        self.valores = {}        # Decimal (valor absoluto) -> [orígenes]
        self.ordenados = []
        self.fechas = {}
        self.parciales = set()
        self.meses = set()
        self.anios = set()
        self.horas = set()
        self.columnas = []

    def agregar(self, cifra: Cifra, archivo: str):
        origen = f"{archivo}, {cifra.ubicacion}"
        if cifra.tipo in ("fecha", "fecha_parcial", "mes_anio"):
            for clave in cifra.claves:
                if cifra.tipo == "fecha":
                    self.fechas.setdefault(clave, []).append(origen)
                    self.parciales.add("--" + clave[5:])
                    self.meses.add(clave[:7])
                    self.anios.add(int(clave[:4]))
                elif cifra.tipo == "fecha_parcial":
                    self.parciales.add(clave)
                else:
                    self.meses.add(clave)
                    self.anios.add(int(clave[:4]))
            return
        if cifra.tipo == "hora":
            self.horas.update(cifra.claves)
            return
        for valor, _, _ in cifra.candidatos:
            self.valores.setdefault(abs(valor), []).append(origen)
        for parte in cifra.partes:
            for valor, _, _ in parte.candidatos:
                self.valores.setdefault(abs(valor), []).append(origen)

    def cerrar(self):
        self.ordenados = sorted(self.valores)

    def redondeo(self, valor: Decimal, unidad: Decimal):
        """Busca un valor de fuente que, redondeado a `unidad`, dé `valor`."""
        if unidad <= 0:
            return None
        i = bisect.bisect_left(self.ordenados, valor - unidad)
        while i < len(self.ordenados) and self.ordenados[i] <= valor + unidad:
            s = self.ordenados[i]
            i += 1
            if s == valor:
                continue
            cociente = s / unidad
            for modo in (ROUND_HALF_UP, ROUND_HALF_EVEN):
                if cociente.quantize(Decimal(1), rounding=modo) * unidad == valor:
                    return s
        return None


def fmt(d: Decimal, formato: str = "es") -> str:
    """Escribe un Decimal con separadores del formato indicado."""
    d = d.normalize() if d == d.to_integral_value() else d
    s = format(d, "f")
    if "." in s:
        s = s.rstrip("0").rstrip(".")
    neg = s.startswith("-")
    s = s.lstrip("-")
    entero, _, frac = s.partition(".")
    if len(entero) > 4:
        entero = re.sub(r"(?<=\d)(?=(\d{3})+$)", "\u0000", entero)
    mil, decimal = (".", ",") if formato != "en" else (",", ".")
    entero = entero.replace("\u0000", mil)
    return ("-" if neg else "") + entero + (decimal + frac if frac else "")


def buscar_calculos(valor, unidad, es_pct, indice: Indice, formato, limite_pares=250):
    """Operaciones simples entre cifras de las fuentes que dan el valor buscado.

    Devuelve (pistas, total). Es una ayuda para la revisión: que exista una
    combinación no prueba que el cálculo sea el que hizo el autor.
    """
    objetivo = float(valor)
    medio = float(unidad) / 2 if unidad > 0 else 0.0
    medio = max(medio, abs(objetivo) * 1e-12) + 1e-12

    def cerca(x):
        return abs(x - objetivo) <= medio

    pistas = []
    if not es_pct:
        for nombre, vals in indice.columnas:
            if len(vals) < 2:
                continue
            suma = float(sum(vals))
            if cerca(suma):
                pistas.append(f"suma de la columna {nombre} = {fmt(sum(vals), formato)}")
            prom = suma / len(vals)
            if cerca(prom):
                pistas.append(f"promedio de la columna {nombre} = "
                              f"{fmt(Decimal(repr(round(prom, 6))), formato)}")
    vals = [v for v in indice.ordenados if v != 0]
    if len(vals) > limite_pares:
        return pistas, len(pistas), True
    # Operandos: las cifras de las fuentes y, además, los totales de columna.
    ops = [(float(v), fmt(v, formato)) for v in vals]
    vistos = set(vals)
    for nombre, cvals in indice.columnas:
        total = sum(cvals)
        if len(cvals) >= 2 and total != 0 and abs(total) not in vistos:
            vistos.add(abs(total))
            ops.append((float(abs(total)), f"{fmt(abs(total), formato)} (suma de {nombre})"))
    n = len(ops)
    for i in range(n):
        a, ta = ops[i]
        for j in range(n):
            if i == j:
                continue
            b, tb = ops[j]
            if es_pct:
                if cerca(a / b * 100):
                    pistas.append(f"{ta} / {tb} × 100")
                if a > b and cerca((a - b) / b * 100):
                    pistas.append(f"alza de {tb} a {ta}")
                if a < b and cerca((b - a) / b * 100):
                    pistas.append(f"baja de {tb} a {ta}")
            else:
                if i < j and cerca(a + b):
                    pistas.append(f"{ta} + {tb}")
                if a > b and cerca(a - b):
                    pistas.append(f"{ta} − {tb}")
                if i < j and cerca(a * b):
                    pistas.append(f"{ta} × {tb}")
                if cerca(a / b):
                    pistas.append(f"{ta} / {tb}")
    return pistas, len(pistas), False


def cotejar_cifra(c: Cifra, indice: Indice):
    """Devuelve (estado, detalle). Estados: exacta, redondeo, no_encontrada."""
    if c.tipo == "fecha":
        for clave in c.claves:
            if clave in indice.fechas:
                return "exacta", indice.fechas[clave][0]
        return "no_encontrada", ""
    if c.tipo == "fecha_parcial":
        return ("exacta", "") if any(k in indice.parciales for k in c.claves) else ("no_encontrada", "")
    if c.tipo == "mes_anio":
        return ("exacta", "") if any(k in indice.meses for k in c.claves) else ("no_encontrada", "")
    if c.tipo == "hora":
        return ("exacta", "") if any(k in indice.horas for k in c.claves) else ("no_encontrada", "")

    candidatos = list(c.candidatos)
    if c.tipo == "porcentaje":
        candidatos += [(v / 100, u / 100, "la fuente lo expresa como fracción") for v, u, _ in c.candidatos]
    for valor, _, _ in candidatos:
        if abs(valor) in indice.valores:
            return "exacta", indice.valores[abs(valor)][0]
    for valor, _, _ in c.candidatos:
        if valor == valor.to_integral_value() and 1900 <= valor <= 2200 and int(valor) in indice.anios:
            return "exacta", "año de una fecha de las fuentes"
    for valor, unidad, _ in candidatos:
        s = indice.redondeo(abs(valor), unidad)
        if s is not None:
            return "redondeo", (s, indice.valores[s][0])
    return "no_encontrada", ""


def fecha_cercana(c: Cifra, indice: Indice):
    if c.tipo != "fecha" or not indice.fechas:
        return None
    mejor = None
    for clave in c.claves:
        d0 = date.fromisoformat(clave)
        for k in indice.fechas:
            dist = abs((date.fromisoformat(k) - d0).days)
            if dist <= 31 and (mejor is None or dist < mejor[0]):
                mejor = (dist, k)
    return mejor[1] if mejor else None


def cotejar(ruta_entregable: Path, rutas_fuentes, formato_entregable="auto",
            formato_fuentes="auto", orden_fechas="auto", ignorar_enteros_hasta=-1,
            con_calculos=True):
    avisos = []
    entregable = leer(ruta_entregable)
    cifras, descartes = procesar(entregable, formato_entregable, orden_fechas, True)
    avisos.extend(entregable.avisos)
    if entregable.evidencia["es"] and entregable.evidencia["en"]:
        avisos.append(
            "El entregable mezcla formatos de número (unos con coma decimal y otros con punto "
            "decimal). Unifícalos según el país del lector."
        )
    if descartes:
        avisos.append("Cifras del entregable que no se pudieron interpretar: " + "; ".join(descartes[:10]))

    indice = Indice()
    fuentes_info = []
    for ruta in rutas_fuentes:
        doc = leer(ruta)
        cs, _ = procesar(doc, formato_fuentes, orden_fechas, False)
        for c in cs:
            indice.agregar(c, ruta.name)
        indice.columnas.extend(doc.columnas)
        avisos.extend(doc.avisos)
        formato_doc = doc.formato
        if formato_doc == "indeterminado" and doc.cifras_directas:
            formato_doc = "celdas"
        fuentes_info.append({"archivo": ruta.name, "formato": formato_doc, "cifras": len(cs)})
    indice.cerrar()

    fmt_salida = entregable.formato if entregable.formato in ("es", "en") else "es"
    exactas, redondeos, faltantes, omitidas = 0, [], [], 0
    muchos_valores = False

    def evaluar(c):
        nonlocal exactas, omitidas, muchos_valores
        if (c.tipo == "numero" and ignorar_enteros_hasta >= 0 and c.candidatos
                and all(v == v.to_integral_value() and abs(v) <= ignorar_enteros_hasta
                        for v, _, _ in c.candidatos)):
            omitidas += 1
            return
        estado, detalle = cotejar_cifra(c, indice)
        if estado == "no_encontrada" and c.partes:
            if all(cotejar_cifra(p, indice)[0] == "exacta" for p in c.partes):
                exactas += len(c.partes)
                return
        base = {"ubicacion": c.ubicacion, "cifra": c.texto, "tipo": c.tipo, "contexto": c.contexto}
        if c.ambigua:
            base["nota"] = ("lectura ambigua: se probaron las dos interpretaciones "
                            "(separador de miles o decimal; día/mes o mes/día)")
        if estado == "exacta":
            exactas += 1
        elif estado == "redondeo":
            s, origen = detalle
            base["valor_fuente"] = fmt(s, fmt_salida)
            base["origen"] = origen
            redondeos.append(base)
        else:
            if c.tipo == "fecha":
                cerca = fecha_cercana(c, indice)
                if cerca:
                    base["fecha_cercana_en_fuentes"] = cerca
            elif c.candidatos and con_calculos:
                valor, unidad, _ = c.candidatos[0]
                valor = abs(valor)
                trivial = valor == valor.to_integral_value() and valor < 10 and c.tipo != "porcentaje"
                if not trivial:
                    pistas, total, saltado = buscar_calculos(
                        valor, unidad, c.tipo == "porcentaje", indice, fmt_salida)
                    muchos_valores = muchos_valores or saltado
                    if pistas:
                        base["posibles_calculos"] = pistas[:3]
                        base["total_combinaciones"] = total
            faltantes.append(base)

    for c in cifras:
        evaluar(c)

    if muchos_valores:
        avisos.append(
            "Las fuentes tienen demasiadas cifras distintas para probar combinaciones de a pares; "
            "solo se probaron sumas y promedios de columnas."
        )
    if not indice.valores and not indice.fechas:
        avisos.append("No se extrajo ninguna cifra de las fuentes. Revisa que sean los archivos correctos.")

    pendientes, otros = [], []
    for frag in entregable.fragmentos:
        for clase, texto, ubic in marcadores(frag):
            (pendientes if clase == "pendiente" else otros).append({"ubicacion": ubic, "marcador": texto})

    total = exactas + len(redondeos) + len(faltantes)
    return {
        "entregable": {"archivo": ruta_entregable.name, "formato": entregable.formato},
        "fuentes": fuentes_info,
        "resumen": {
            "cifras_cotejadas": total,
            "coinciden": exactas,
            "coinciden_por_redondeo": len(redondeos),
            "sin_coincidencia": len(faltantes),
            "enteros_omitidos": omitidas,
            "marcadores_pendientes": len(pendientes),
            "otros_marcadores": len(otros),
        },
        "sin_coincidencia": faltantes,
        "coinciden_por_redondeo": redondeos,
        "marcadores_pendientes": pendientes,
        "otros_marcadores": otros,
        "avisos": avisos,
    }


# ---------------------------------------------------------------------------
# Salida
# ---------------------------------------------------------------------------

NOMBRE_FORMATO = {
    "es": "punto de miles y coma decimal",
    "en": "coma de miles y punto decimal",
    "indeterminado": "sin indicios; los números dudosos se leyeron de las dos formas",
    "celdas": "celdas numéricas de la hoja",
}
NOMBRE_TIPO = {
    "numero": "número", "porcentaje": "porcentaje", "monto": "monto", "fecha": "fecha",
    "fecha_parcial": "fecha sin año", "mes_anio": "mes y año", "hora": "hora",
}


def informe_texto(r) -> str:
    L = []
    res = r["resumen"]
    L.append("COTEJO DE CIFRAS")
    L.append(f"Entregable: {r['entregable']['archivo']} ({NOMBRE_FORMATO[r['entregable']['formato']]})")
    for f in r["fuentes"]:
        L.append(f"Fuente: {f['archivo']} ({NOMBRE_FORMATO[f['formato']]}; {f['cifras']} cifras)")
    L.append("")
    L.append(f"Cifras cotejadas: {res['cifras_cotejadas']}")
    L.append(f"  coinciden con una fuente: {res['coinciden']}")
    L.append(f"  coinciden por redondeo: {res['coinciden_por_redondeo']}")
    L.append(f"  sin coincidencia: {res['sin_coincidencia']}")
    if res["enteros_omitidos"]:
        L.append(f"  enteros pequeños omitidos a pedido: {res['enteros_omitidos']}")
    L.append(f"Marcadores [DATO PENDIENTE]: {res['marcadores_pendientes']}")
    L.append("")

    L.append("SIN COINCIDENCIA EN LAS FUENTES")
    if r["sin_coincidencia"]:
        L.append("Una cifra de esta lista no es necesariamente falsa. Puede ser un cálculo legítimo")
        L.append("(suma, diferencia, variación, porcentaje) o venir de una fuente que no se cotejó.")
        L.append("Revisa cada una: rehaz el cálculo o ubica la fuente antes de darla por buena.")
        for i, h in enumerate(r["sin_coincidencia"], 1):
            L.append(f"{i}. {h['ubicacion']}: {h['cifra']} [{NOMBRE_TIPO[h['tipo']]}]")
            L.append(f"   contexto: {h['contexto']}")
            if "nota" in h:
                L.append(f"   nota: {h['nota']}")
            if "fecha_cercana_en_fuentes" in h:
                L.append(f"   fecha más cercana en las fuentes: {h['fecha_cercana_en_fuentes']}")
            if "posibles_calculos" in h:
                total = h["total_combinaciones"]
                if total > 5:
                    L.append(f"   {total} combinaciones de cifras de las fuentes dan este valor; "
                             "con tantas, la coincidencia orienta poco. Ejemplos:")
                else:
                    L.append("   posible cálculo a partir de las fuentes (verifícalo):")
                for p in h["posibles_calculos"]:
                    L.append(f"     {p}")
    else:
        L.append("Ninguna.")
    L.append("")

    L.append("COINCIDEN POR REDONDEO")
    if r["coinciden_por_redondeo"]:
        L.append("La fuente tiene más precisión que el entregable. Confirma que el redondeo es intencional.")
        for i, h in enumerate(r["coinciden_por_redondeo"], 1):
            L.append(f"{i}. {h['ubicacion']}: {h['cifra']} frente a {h['valor_fuente']} ({h['origen']})")
            if "nota" in h:
                L.append(f"   nota: {h['nota']}")
    else:
        L.append("Ninguna.")
    L.append("")

    L.append("MARCADORES PENDIENTES")
    if r["marcadores_pendientes"] or r["otros_marcadores"]:
        for h in r["marcadores_pendientes"]:
            L.append(f"- {h['ubicacion']}: {h['marcador']}")
        for h in r["otros_marcadores"]:
            L.append(f"- {h['ubicacion']}: {h['marcador']} (posible texto de relleno)")
    else:
        L.append("Ninguno.")

    if r["avisos"]:
        L.append("")
        L.append("AVISOS")
        for a in r["avisos"]:
            L.append(f"- {a}")
    L.append("")
    L.append("Límites: no se comparan signos, unidades ni monedas, solo valores. Tampoco se leen")
    L.append("cifras escritas con letras, ni las que están dentro de imágenes o gráficos.")
    return "\n".join(L)


def _expandir(rutas):
    salida = []
    for r in rutas:
        p = Path(r)
        if p.is_dir():
            salida.extend(sorted(q for q in p.rglob("*")
                                 if q.is_file() and q.suffix.lower() in EXT_FUENTE
                                 and not q.name.startswith("~$")))
        else:
            salida.append(p)
    return salida


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(
        description="Coteja las cifras de un entregable contra sus fuentes.",
        epilog="Una cifra sin coincidencia puede ser un cálculo legítimo: revísala, no la des por falsa.",
    )
    ap.add_argument("entregable", help="archivo .docx, .md o .txt que se va a enviar")
    ap.add_argument("fuentes", nargs="+", help="archivos o carpetas con las fuentes (.xlsx, .csv, .docx, .md, .txt)")
    ap.add_argument("--formato-entregable", choices=["auto", "es", "en"], default="auto",
                    help="es: 1.234,5; en: 1,234.5; auto: lo infiere del propio archivo")
    ap.add_argument("--formato-fuentes", choices=["auto", "es", "en"], default="auto",
                    help="igual, para las fuentes de texto y .csv (se infiere archivo por archivo)")
    ap.add_argument("--fechas", choices=["auto", "dma", "mda"], default="auto",
                    help="orden de las fechas numéricas; auto prueba día/mes y mes/día cuando hay duda")
    ap.add_argument("--ignorar-enteros-hasta", type=int, default=-1, metavar="N",
                    help="no cotejar enteros sueltos de valor N o menor (por ejemplo, conteos de 1 a 9)")
    ap.add_argument("--sin-calculos", action="store_true",
                    help="no buscar operaciones entre cifras de las fuentes que expliquen una cifra")
    ap.add_argument("--json", action="store_true", help="salida en JSON")
    args = ap.parse_args(argv)

    for flujo in (sys.stdout, sys.stderr):
        try:
            flujo.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass

    entregable = Path(args.entregable)
    fuentes = _expandir(args.fuentes)
    try:
        if not entregable.is_file():
            raise ValueError(f"no existe el entregable: {entregable}")
        if entregable.suffix.lower() not in EXT_ENTREGABLE:
            raise ValueError("el entregable debe ser .docx, .md o .txt")
        if not fuentes:
            raise ValueError("no se encontró ninguna fuente")
        for f in fuentes:
            if not f.is_file():
                raise ValueError(f"no existe la fuente: {f}")
            if f.suffix.lower() not in EXT_FUENTE:
                raise ValueError(f"formato de fuente no admitido: {f.name}")
            if f.resolve() == entregable.resolve():
                raise ValueError("el entregable no puede ser su propia fuente")
        r = cotejar(entregable, fuentes, args.formato_entregable, args.formato_fuentes,
                    args.fechas, args.ignorar_enteros_hasta, not args.sin_calculos)
    except (ValueError, OSError, ET.ParseError, KeyError) as e:
        print(f"Error: {e}", file=sys.stderr)
        return 2

    print(json.dumps(r, ensure_ascii=False, indent=2) if args.json else informe_texto(r))
    res = r["resumen"]
    por_revisar = (res["sin_coincidencia"] or res["coinciden_por_redondeo"]
                   or res["marcadores_pendientes"] or res["otros_marcadores"])
    return 1 if por_revisar else 0


if __name__ == "__main__":
    sys.exit(main())
