#!/usr/bin/env python3
"""Revisa un .docx y reporta los delatores de IA que se pueden detectar sin interpretación.

Uso:
    python3 verificar_docx.py documento.docx [--estricto] [--json]

Código de salida: 0 sin hallazgos graves, 1 con hallazgos graves (o con cualquier
hallazgo si se usa --estricto), 2 si el archivo no se pudo leer.

Qué revisa:
  Graves        marcas de Markdown sin convertir, emojis, viñetas escritas a mano,
                restos de chat y marcadores sin llenar, tres o más párrafos vacíos
                seguidos, títulos simulados con negrita, tablas sin fila de encabezado,
                imágenes sin título, formato directo generalizado.
  Advertencias  rayas largas, dos párrafos vacíos seguidos, formato directo parcial,
                títulos con mayúscula en cada palabra o terminados en dos puntos, exceso de negritas, exceso de
                listas, secciones del mismo largo, tablas de una columna, falta de
                numeración de páginas, metadatos de la herramienta.

Esta revisión no reemplaza mirar las páginas: después hay que convertir a PDF y a
imagen, como indica SKILL.md. Requiere python-docx.
"""
from __future__ import annotations

import argparse
import json
import re
import statistics
import sys
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn

GRAVE, ADVERTENCIA = "grave", "advertencia"

RE_MARKDOWN = [
    ("negrita con asteriscos", re.compile(r"\*\*[^*\n]+\*\*|\*\*")),
    ("negrita con guiones bajos", re.compile(r"(?<!\w)__[^_\n]+__(?!\w)")),
    ("cursiva con asteriscos", re.compile(r"(?<![\w*])\*[^*\s][^*\n]*[^*\s]\*(?![\w*])")),
    ("título con almohadillas", re.compile(r"^\s*#{1,6}\s+\S")),
    ("viñeta de Markdown", re.compile(r"^\s*[-*+]\s+\S")),
    ("código entre acentos graves", re.compile(r"`[^`\n]+`|```")),
    ("enlace de Markdown", re.compile(r"\[[^\]\n]+\]\((https?://|www\.|#)")),
    ("tabla de Markdown", re.compile(r"^\s*\|.*\|\s*$|\|\s*:?-{3,}")),
    ("línea separadora", re.compile(r"^\s*(-{3,}|\*{3,}|_{3,}|={3,})\s*$")),
    ("cita de Markdown", re.compile(r"^\s*>\s+\S")),
]
RE_EMOJI = re.compile(
    "[\U0001F000-\U0001FAFF\U0001F1E6-\U0001F1FF\u2600-\u2712\u2714-\u2716\u2718-\u27BF"
    "\u2B05-\u2B07\u2B1B\u2B1C\u2B50\u2B55\u231A\u231B\u23E9-\u23F3\u23F8-\u23FA\u2934\u2935\u3030\u303D"
    "\uFE0F\u200D\u20E3]")
RE_VINETA_LITERAL = re.compile(r"^\s*[•●○◦▪■□‣➢➤➔►▶✓✔·]\s+\S")
RE_RESTOS = re.compile(
    r"como (modelo|asistente) de (lenguaje|inteligencia|IA)|espero que (esto|esta información) (te|le) (sea|ayude|sirva)"
    r"|aquí (tienes|tiene|está) (el|la|un|una|tu|su) |¡claro!|por supuesto, aquí|¿(te|le) gustaría que"
    r"|si (necesitas|necesita|quieres|desea) (que|más|algo)|\[(insertar|nombre|fecha|cargo|empresa|completar|tu |su )[^\]]*\]"
    r"|lorem ipsum|\bX{4,}\b|\{\{[^}]+\}\}", re.IGNORECASE)
RE_LEYENDA = re.compile(r"^(figura|gráfico|gráfica|imagen|ilustración|foto|fotografía|mapa|diagrama|esquema)\s+\d+",
                        re.IGNORECASE)
RE_ESTILO_TITULO = re.compile(r"^(heading|t[ií]tulo|titre|encabezado)\s*(\d)$", re.IGNORECASE)
RE_ESTILO_LEYENDA = re.compile(r"caption|descripci[oó]n|ep[ií]grafe|leyenda", re.IGNORECASE)
RE_ESTILO_LISTA = re.compile(r"list|lista|vi[ñn]eta", re.IGNORECASE)
MENORES = {"de", "del", "la", "las", "el", "los", "y", "e", "o", "u", "a", "en", "con", "por", "para",
           "al", "un", "una", "que", "se", "su", "sus", "sin", "sobre", "entre", "desde", "hasta", "como"}
FORMATO_RUN = ("b", "i", "u", "color", "sz", "rFonts", "highlight", "shd", "caps")
FORMATO_PARRAFO = ("jc", "spacing", "ind", "shd", "pBdr")
DESCRIPCION_DISENO = "tabla de diseño"


class Parrafo:
    def __init__(self, el, numero, estilos, en_tabla):
        self.el = el
        self.numero = numero
        self.en_tabla = en_tabla
        self.texto = "".join(t.text or "" for t in el.iter(qn("w:t")))
        pPr = el.find(qn("w:pPr"))
        self.pPr = pPr
        sid = None
        if pPr is not None and pPr.find(qn("w:pStyle")) is not None:
            sid = pPr.find(qn("w:pStyle")).get(qn("w:val"))
        self.estilo = estilos.get(sid, estilos.get(None, "Normal"))
        m = RE_ESTILO_TITULO.match(self.estilo or "")
        self.nivel = int(m.group(2)) if m else None
        self.es_titulo_doc = (self.estilo or "").lower() in ("title", "título", "titulo", "puesto")
        self.tiene_imagen = el.find(".//" + qn("w:drawing")) is not None or el.find(".//" + qn("w:pict")) is not None
        self.tiene_salto = any(b.get(qn("w:type")) == "page" for b in el.iter(qn("w:br"))) \
            or (pPr is not None and pPr.find(qn("w:sectPr")) is not None)
        self.es_lista = (pPr is not None and pPr.find(qn("w:numPr")) is not None) \
            or bool(RE_ESTILO_LISTA.search(self.estilo or ""))

    @property
    def vacio(self):
        return not self.texto.strip() and not self.tiene_imagen and not self.tiene_salto

    def runs(self):
        return [r for r in self.el.iter(qn("w:r")) if "".join(t.text or "" for t in r.iter(qn("w:t"))).strip()]

    def muestra(self, largo=70):
        t = " ".join(self.texto.split())
        return t if len(t) <= largo else t[:largo - 1] + "…"


def run_negrita(r, estilos_negrita) -> bool:
    rPr = r.find(qn("w:rPr"))
    if rPr is None:
        return False
    b = rPr.find(qn("w:b"))
    if b is not None and b.get(qn("w:val")) not in ("0", "false"):
        return True
    rs = rPr.find(qn("w:rStyle"))
    return rs is not None and rs.get(qn("w:val")) in estilos_negrita


def formato_directo_run(r) -> bool:
    rPr = r.find(qn("w:rPr"))
    if rPr is None or rPr.find(qn("w:rStyle")) is not None:
        return False
    return any(rPr.find(qn("w:" + e)) is not None for e in FORMATO_RUN)


def formato_directo_parrafo(p: Parrafo) -> bool:
    if p.pPr is not None and any(p.pPr.find(qn("w:" + e)) is not None for e in FORMATO_PARRAFO):
        return True
    runs = p.runs()
    return bool(runs) and all(formato_directo_run(r) for r in runs)


def mayuscula_en_cada_palabra(texto: str) -> bool:
    palabras = re.findall(r"[A-Za-zÁÉÍÓÚÜÑáéíóúüñ][\wÁÉÍÓÚÜÑáéíóúüñ]*", texto)
    if len(palabras) < 3:
        return False
    resto = [w for w in palabras[1:] if w.lower() not in MENORES and not w.isupper() and len(w) > 2]
    if len(resto) < 2:
        return False
    altas = sum(1 for w in resto if w[0].isupper())
    return altas == len(resto) or (len(resto) >= 4 and altas / len(resto) >= 0.75)


class Verificador:
    def __init__(self, ruta: Path, max_ejemplos: int = 5):
        self.ruta = ruta
        self.max = max_ejemplos
        self.doc = Document(str(ruta))
        self.hallazgos: list[dict] = []
        self.estilos = {None: "Normal"}
        self.estilos_negrita = set()
        for s in self.doc.styles.element.findall(qn("w:style")):
            sid = s.get(qn("w:styleId"))
            nombre = s.find(qn("w:name"))
            nombre = nombre.get(qn("w:val")) if nombre is not None else sid
            self.estilos[sid] = nombre
            if s.get(qn("w:type")) == "paragraph" and s.get(qn("w:default")) == "1":
                self.estilos[None] = nombre
            if s.get(qn("w:type")) == "character":
                rPr = s.find(qn("w:rPr"))
                if rPr is not None and rPr.find(qn("w:b")) is not None:
                    self.estilos_negrita.add(sid)
        self.parrafos: list[Parrafo] = []
        self.tablas = []
        self.nivel_superior = []  # elementos del cuerpo en orden: Parrafo o tabla
        n = 0
        for el in self.doc.element.body:
            if el.tag == qn("w:p"):
                n += 1
                p = Parrafo(el, n, self.estilos, False)
                self.parrafos.append(p)
                self.nivel_superior.append(p)
            elif el.tag == qn("w:tbl"):
                self.tablas.append(el)
                self.nivel_superior.append(el)
                for pel in el.iter(qn("w:p")):
                    n += 1
                    self.parrafos.append(Parrafo(pel, n, self.estilos, True))

    def anotar(self, gravedad, regla, mensaje, ejemplos=None, total=None):
        ejemplos = ejemplos or []
        self.hallazgos.append({"gravedad": gravedad, "regla": regla, "mensaje": mensaje,
                               "casos": total if total is not None else len(ejemplos),
                               "ejemplos": ejemplos[:self.max]})

    @staticmethod
    def ej(p: Parrafo, detalle: str = "") -> str:
        return f"párrafo {p.numero}{' (' + detalle + ')' if detalle else ''}: «{p.muestra()}»"

    # ---- reglas -----------------------------------------------------------

    def textos_de_encabezados(self):
        vistos = set()
        for sec in self.doc.sections:
            for parte in (sec.header, sec.footer, sec.first_page_header, sec.first_page_footer,
                          sec.even_page_header, sec.even_page_footer):
                try:
                    el = parte._element
                except Exception:
                    continue
                if id(el) in vistos:
                    continue
                vistos.add(id(el))
                yield el

    def regla_markdown(self):
        casos = []
        for p in self.parrafos:
            for nombre, patron in RE_MARKDOWN:
                if nombre == "viñeta de Markdown" and re.match(r"^\s*-\s*\$?\s?\d", p.texto):
                    continue  # un número negativo en una celda no es una viñeta
                if patron.search(p.texto):
                    casos.append(self.ej(p, nombre))
                    break
        if casos:
            self.anotar(GRAVE, "markdown", "Marcas de Markdown sin convertir (asteriscos, almohadillas, barras)", casos)

    def regla_emojis(self):
        casos = [self.ej(p) for p in self.parrafos if RE_EMOJI.search(p.texto)]
        for el in self.textos_de_encabezados():
            texto = "".join(t.text or "" for t in el.iter(qn("w:t")))
            if RE_EMOJI.search(texto):
                casos.append(f"encabezado o pie: «{texto[:60]}»")
        if casos:
            self.anotar(GRAVE, "emojis", "Emojis o pictogramas en el texto", casos)

    def regla_vinetas_literales(self):
        casos = [self.ej(p) for p in self.parrafos if RE_VINETA_LITERAL.search(p.texto)]
        if casos:
            self.anotar(GRAVE, "viñetas escritas a mano",
                        "Viñetas tecleadas como carácter en vez de un estilo de lista", casos)

    def regla_restos(self):
        casos = [self.ej(p) for p in self.parrafos if RE_RESTOS.search(p.texto)]
        if casos:
            self.anotar(GRAVE, "restos de chat o marcadores", "Frases del chat o marcadores sin llenar", casos)

    def regla_rayas(self):
        casos = [self.ej(p) for p in self.parrafos if "\u2014" in p.texto]
        total = sum(p.texto.count("\u2014") for p in self.parrafos)
        if casos:
            self.anotar(ADVERTENCIA, "rayas largas",
                        "Rayas largas en el texto; reescriba con coma, punto o paréntesis", casos, total)

    def regla_vacios(self):
        rachas, actual = [], []
        for el in self.nivel_superior + [None]:
            if isinstance(el, Parrafo) and el.vacio:
                actual.append(el)
                continue
            if len(actual) >= 2:
                rachas.append(actual)
            actual = []
        largas = [r for r in rachas if len(r) >= 3]
        dobles = [r for r in rachas if len(r) == 2]
        if largas:
            self.anotar(GRAVE, "párrafos vacíos", "Tres o más párrafos vacíos seguidos usados como espaciado",
                        [f"párrafos {r[0].numero} a {r[-1].numero} ({len(r)} vacíos)" for r in largas])
        if dobles:
            self.anotar(ADVERTENCIA, "párrafos vacíos", "Dos párrafos vacíos seguidos; el espacio va en el estilo",
                        [f"párrafos {r[0].numero} y {r[1].numero}" for r in dobles])

    def cuerpo(self):
        return [p for p in self.parrafos if not p.en_tabla and p.texto.strip()]

    def regla_titulos_simulados(self):
        casos = []
        sup = [e for e in self.nivel_superior if not (isinstance(e, Parrafo) and e.vacio)]
        for i, p in enumerate(sup):
            if not isinstance(p, Parrafo) or p.nivel or p.es_titulo_doc or p.es_lista or not p.texto.strip():
                continue
            if (self.estilos.get(None) != p.estilo) and not formato_directo_parrafo(p):
                continue  # tiene un estilo propio: es una decisión de diseño, no un título simulado
            texto = p.texto.strip()
            if len(texto) > 90 or texto[-1] in ".;,":
                continue
            runs = p.runs()
            if not runs or not all(run_negrita(r, self.estilos_negrita) for r in runs):
                continue
            if i + 1 < len(sup):
                casos.append(self.ej(p))
        if casos:
            self.anotar(GRAVE, "títulos simulados",
                        "Títulos hechos con negrita sobre texto normal; use Título 1, 2 o 3", casos)

    def regla_formato_directo(self):
        base = [p for p in self.parrafos if p.texto.strip()]
        if not base:
            return
        afectados = [p for p in base if formato_directo_parrafo(p)]
        proporcion = len(afectados) / len(base)
        if proporcion >= 0.5 and len(afectados) >= 5:
            gravedad = GRAVE
        elif proporcion >= 0.15 and len(afectados) >= 3:
            gravedad = ADVERTENCIA
        else:
            return
        self.anotar(gravedad, "formato directo",
                    f"{round(proporcion * 100)} % de los párrafos tiene formato aplicado a mano en vez de estilos",
                    [self.ej(p) for p in afectados], len(afectados))
        usados = {p.estilo for p in base}
        if len(usados) <= 2 and len(base) >= 10:
            self.anotar(ADVERTENCIA, "formato directo",
                        f"Todo el documento usa {len(usados)} estilo(s) de párrafo: {', '.join(sorted(usados))}")

    def regla_mayusculas(self):
        casos = [self.ej(p) for p in self.parrafos
                 if (p.nivel or p.es_titulo_doc) and mayuscula_en_cada_palabra(p.texto)]
        if casos:
            self.anotar(ADVERTENCIA, "mayúscula en cada palabra",
                        "Títulos con Mayúscula En Cada Palabra; en español solo va la inicial y los nombres propios",
                        casos)

    def regla_titulos_con_dos_puntos(self):
        casos = [self.ej(p) for p in self.parrafos if p.nivel and p.texto.strip().endswith(":")]
        if casos:
            self.anotar(ADVERTENCIA, "títulos con dos puntos", "Títulos que terminan en dos puntos", casos)

    def regla_negritas(self):
        cuerpo = [p for p in self.cuerpo() if not p.nivel and not p.es_titulo_doc]
        total = sum(len(p.texto) for p in cuerpo)
        if total < 400:
            return
        en_negrita, entradillas = 0, []
        for p in cuerpo:
            runs = p.runs()
            negritas = [r for r in runs if run_negrita(r, self.estilos_negrita)]
            if len(negritas) == len(runs):
                continue  # párrafo entero en negrita: lo evalúan otras reglas
            en_negrita += sum(len("".join(t.text or "" for t in r.iter(qn("w:t")))) for r in negritas)
            if p.el.find(".//" + qn("w:tab")) is not None:
                continue  # línea de datos con tabulación (Para:, Fecha:), no una entradilla
            if runs and negritas and runs[0] is negritas[0]:
                inicio = "".join(t.text or "" for t in runs[0].iter(qn("w:t"))).strip()
                if inicio.endswith(":") or inicio.endswith("."):
                    entradillas.append(p)
        proporcion = en_negrita / total
        if proporcion > 0.08:
            self.anotar(ADVERTENCIA, "negritas decorativas",
                        f"{round(proporcion * 100)} % del texto corrido está en negrita")
        if len(entradillas) >= 5:
            self.anotar(ADVERTENCIA, "negritas decorativas",
                        "Muchos párrafos o viñetas abren con una entradilla en negrita",
                        [self.ej(p) for p in entradillas], len(entradillas))

    def regla_listas(self):
        cuerpo = [p for p in self.cuerpo() if not p.nivel and not p.es_titulo_doc]
        if len(cuerpo) < 10:
            return
        listas = [p for p in cuerpo if p.es_lista]
        proporcion = len(listas) / len(cuerpo)
        if proporcion > 0.5:
            self.anotar(ADVERTENCIA, "exceso de listas",
                        f"{round(proporcion * 100)} % de los párrafos son viñetas o listas; el razonamiento va en párrafos")

    def regla_secciones(self):
        secciones, actual = [], None
        for el in self.nivel_superior:
            if isinstance(el, Parrafo):
                if el.nivel == 1:
                    actual = {"titulo": el.muestra(40), "palabras": 0}
                    secciones.append(actual)
                elif actual is not None:
                    actual["palabras"] += len(el.texto.split())
            elif actual is not None:
                actual["palabras"] += sum(len((t.text or "").split()) for t in el.iter(qn("w:t")))
        conteos = [s["palabras"] for s in secciones]
        if len(conteos) >= 4 and statistics.mean(conteos) >= 40:
            variacion = statistics.pstdev(conteos) / statistics.mean(conteos)
            if variacion < 0.15:
                self.anotar(ADVERTENCIA, "secciones del mismo largo",
                            "Todas las secciones miden casi lo mismo; el largo debe seguir al contenido",
                            [f"{s['titulo']}: {s['palabras']} palabras" for s in secciones])
        vacias = [s["titulo"] for s in secciones if s["palabras"] == 0]
        if vacias:
            self.anotar(GRAVE, "secciones vacías", "Títulos sin contenido debajo", vacias)

    @staticmethod
    def es_diseno(tbl) -> bool:
        tblPr = tbl.find(qn("w:tblPr"))
        if tblPr is None:
            return False
        for etiqueta in ("w:tblDescription", "w:tblCaption"):
            d = tblPr.find(qn(etiqueta))
            if d is not None and (d.get(qn("w:val")) or "").lower().startswith(DESCRIPCION_DISENO):
                return True
        return False

    def regla_tablas(self):
        sin_encabezado, una_columna = [], []
        for i, tbl in enumerate(self.tablas, 1):
            if self.es_diseno(tbl):
                continue
            filas = tbl.findall(qn("w:tr"))
            if not filas:
                continue
            primera = " | ".join("".join(t.text or "" for t in tc.iter(qn("w:t"))).strip()
                                 for tc in filas[0].findall(qn("w:tc")))[:70]
            columnas = max(len(f.findall(qn("w:tc"))) for f in filas)
            if columnas == 1:
                una_columna.append(f"tabla {i}: «{primera}»")
                continue
            trPr = filas[0].find(qn("w:trPr"))
            marca = trPr.find(qn("w:tblHeader")) if trPr is not None else None
            if marca is None or marca.get(qn("w:val")) in ("0", "false"):
                sin_encabezado.append(f"tabla {i}: «{primera}»")
        if sin_encabezado:
            self.anotar(GRAVE, "tablas sin encabezado",
                        "Tablas cuya primera fila no está marcada como encabezado que se repite", sin_encabezado)
        if una_columna:
            self.anotar(ADVERTENCIA, "tablas para datos no tabulares",
                        "Tablas de una sola columna usadas como recuadro o lista", una_columna)

    def regla_imagenes(self):
        def es_leyenda(p):
            return bool(RE_ESTILO_LEYENDA.search(p.estilo or "")) or bool(RE_LEYENDA.match(p.texto.strip()))

        casos = []
        for idx, p in enumerate(self.parrafos):
            if not p.tiene_imagen:
                continue
            descripciones = [d.get("descr", "") for d in p.el.iter() if d.tag.endswith("}docPr")]
            if any(d.lower().startswith("logo") for d in descripciones):
                continue
            if es_leyenda(p):
                continue
            vecinos = [q for q in self.parrafos[max(0, idx - 2):idx] + self.parrafos[idx + 1:idx + 3] if not q.vacio]
            if not any(es_leyenda(q) for q in vecinos):
                casos.append(f"imagen en el párrafo {p.numero}, sin título de figura antes ni después")
        if casos:
            self.anotar(GRAVE, "imágenes sin título",
                        "Imágenes sin título numerado (Figura N. …); si es decorativa, quítela", casos)

    def regla_paginacion(self):
        hay_campo = False
        for el in self.textos_de_encabezados():
            instrucciones = " ".join((i.text or "") for i in el.iter(qn("w:instrText")))
            simples = " ".join(f.get(qn("w:instr"), "") for f in el.iter(qn("w:fldSimple")))
            if re.search(r"\bPAGE\b", instrucciones + " " + simples):
                hay_campo = True
        if not hay_campo and len(self.cuerpo()) >= 12:
            self.anotar(ADVERTENCIA, "numeración de páginas", "El documento no tiene número de página en el pie ni en el encabezado")

    def regla_metadatos(self):
        cp = self.doc.core_properties
        autor = (cp.author or "").strip().lower()
        sospechosos = ("python-docx", "chatgpt", "openai", "claude", "gemini", "copilot", "docx-js", "un-named")
        if any(s in autor for s in sospechosos) or "python-docx" in (cp.comments or "").lower():
            self.anotar(ADVERTENCIA, "metadatos",
                        f"Las propiedades del archivo delatan la herramienta (autor: «{cp.author}», comentarios: «{cp.comments}»)")

    def ejecutar(self):
        for regla in (self.regla_markdown, self.regla_emojis, self.regla_vinetas_literales, self.regla_restos,
                      self.regla_vacios, self.regla_titulos_simulados, self.regla_tablas, self.regla_imagenes,
                      self.regla_formato_directo, self.regla_secciones, self.regla_rayas, self.regla_mayusculas, self.regla_titulos_con_dos_puntos,
                      self.regla_negritas, self.regla_listas, self.regla_paginacion, self.regla_metadatos):
            regla()
        self.hallazgos.sort(key=lambda h: 0 if h["gravedad"] == GRAVE else 1)
        return self.hallazgos

    def resumen(self) -> dict:
        return {
            "archivo": str(self.ruta),
            "parrafos_con_texto": len([p for p in self.parrafos if p.texto.strip()]),
            "titulos": len([p for p in self.parrafos if p.nivel]),
            "tablas": len([t for t in self.tablas if not self.es_diseno(t)]),
            "imagenes": len([p for p in self.parrafos if p.tiene_imagen]),
            "graves": len([h for h in self.hallazgos if h["gravedad"] == GRAVE]),
            "advertencias": len([h for h in self.hallazgos if h["gravedad"] == ADVERTENCIA]),
        }


def imprimir(v: Verificador):
    r = v.resumen()
    print(f"Verificación de {r['archivo']}")
    print(f"  {r['parrafos_con_texto']} párrafos con texto, {r['titulos']} títulos, "
          f"{r['tablas']} tablas, {r['imagenes']} imágenes")
    if not v.hallazgos:
        print("  Sin hallazgos. Falta la revisión visual: convierta a PDF y mire las páginas.")
        return
    for h in v.hallazgos:
        etiqueta = "GRAVE      " if h["gravedad"] == GRAVE else "ADVERTENCIA"
        casos = f" ({h['casos']} casos)" if h["casos"] > 1 else ""
        print(f"\n  {etiqueta} [{h['regla']}] {h['mensaje']}{casos}")
        for e in h["ejemplos"]:
            print(f"      {e}")
        if h["casos"] > len(h["ejemplos"]) and h["ejemplos"]:
            print(f"      y {h['casos'] - len(h['ejemplos'])} más")
    print(f"\n  Resultado: {r['graves']} hallazgos graves y {r['advertencias']} advertencias.")


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="Detecta delatores de IA en el formato de un .docx.")
    ap.add_argument("documento", type=Path)
    ap.add_argument("--estricto", action="store_true", help="las advertencias también hacen fallar la verificación")
    ap.add_argument("--json", action="store_true", help="salida en JSON")
    ap.add_argument("--max-ejemplos", type=int, default=5, help="ejemplos que se muestran por hallazgo")
    args = ap.parse_args(argv)
    try:
        v = Verificador(args.documento, args.max_ejemplos)
        v.ejecutar()
    except Exception as e:  # archivo dañado, ruta inexistente, formato que no es docx
        print(f"Error: no se pudo leer {args.documento}: {e}", file=sys.stderr)
        return 2
    if args.json:
        print(json.dumps({"resumen": v.resumen(), "hallazgos": v.hallazgos}, ensure_ascii=False, indent=2))
    else:
        imprimir(v)
    r = v.resumen()
    return 1 if r["graves"] or (args.estricto and r["advertencias"]) else 0


if __name__ == "__main__":
    sys.exit(main())
