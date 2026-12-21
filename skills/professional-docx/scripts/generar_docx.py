#!/usr/bin/env python3
"""Genera un documento administrativo .docx a partir de una especificación JSON.

Uso:
    python3 generar_docx.py especificacion.json --marca marca.json -o salida.docx
    python3 generar_docx.py especificacion.json --marca marca.json --plantilla base.docx -o salida.docx

Tipos de documento: informe_gestion, informe_ejecutivo, memorando, acta, propuesta.

El documento usa estilos reales de Word (Heading 1 a 3, Caption, estilos de tabla
propios, estilos de lista) y deja el formato directo en cero para que el usuario
pueda cambiar el diseño desde el panel de estilos. El formato de la especificación
está descrito en references/especificacion.md.

Requiere python-docx. El índice con números de página necesita además LibreOffice
(soffice) y pdftotext; si faltan, el índice queda marcado para actualizarse en Word.
"""
from __future__ import annotations

import argparse
import copy
import datetime as dt
import json
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Emu, Pt, RGBColor

TIPOS = {
    "informe_gestion": {"etiqueta": "Informe de gestión", "portada": True, "indice": "auto", "numerar": True},
    "propuesta": {"etiqueta": "Propuesta", "portada": True, "indice": "auto", "numerar": True},
    "informe_ejecutivo": {"etiqueta": "Informe ejecutivo", "portada": False, "indice": False, "numerar": False},
    "memorando": {"etiqueta": "Memorando", "portada": False, "indice": False, "numerar": False},
    "acta": {"etiqueta": "Acta de reunión", "portada": False, "indice": False, "numerar": False},
}

MARCA_BASE = {
    "organizacion": "",
    "area": "",
    "logo": None,
    "colores": {
        "primario": "1F3A5F", "secundario": "4A6FA5", "acento": "C8963E", "texto": "222222",
        "texto_suave": "5A5A5A", "fondo_tabla_encabezado": "1F3A5F",
        "fondo_tabla_alterno": "F3F5F8", "borde": "C9CED6",
    },
    "tipografia": {"titulos": "Calibri", "cuerpo": "Calibri", "tamano_cuerpo_pt": 11},
    "pagina": {"tamano": "carta",
               "margenes_cm": {"superior": 2.5, "inferior": 2.5, "izquierdo": 3.0, "derecho": 2.5}},
    "regional": {"idioma": "es-CO", "moneda": "COP", "separador_decimal": ",",
                 "separador_miles": ".", "formato_fecha": "d 'de' MMMM 'de' yyyy"},
    "pie_de_pagina": "",
}

TAMANOS_CM = {"carta": (21.59, 27.94), "a4": (21.0, 29.7), "oficio": (21.59, 33.02), "legal": (21.59, 35.56)}
SIMBOLOS_MONEDA = {"COP": "$", "MXN": "$", "CLP": "$", "ARS": "$", "USD": "US$", "EUR": "€",
                   "PEN": "S/", "BOB": "Bs", "GTQ": "Q", "CRC": "₡", "UYU": "$", "PYG": "₲", "DOP": "RD$"}
MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto",
         "septiembre", "octubre", "noviembre", "diciembre"]
DIAS = ["lunes", "martes", "miércoles", "jueves", "viernes", "sábado", "domingo"]
NBSP = "\u00a0"
DESCRIPCION_DISENO = "Tabla de diseño"

RE_DELATOR = re.compile(r"\*\*|__\w|^#{1,6}\s|`|^\s*[-*•]\s|\u2014|[\U0001F300-\U0001FAFF\u2600-\u2712\u2714-\u2716\u2718-\u27BF\u2B50\uFE0F]")


class ErrorEspecificacion(Exception):
    pass


# --------------------------------------------------------------------------
# Utilidades generales
# --------------------------------------------------------------------------

def fusionar(base: dict, extra: dict) -> dict:
    salida = copy.deepcopy(base)
    for clave, valor in (extra or {}).items():
        if isinstance(valor, dict) and isinstance(salida.get(clave), dict):
            salida[clave] = fusionar(salida[clave], valor)
        else:
            salida[clave] = valor
    return salida


def rgb(hexa: str) -> RGBColor:
    return RGBColor.from_string(hexa.strip().lstrip("#").upper())


def hexa(valor: str) -> str:
    return valor.strip().lstrip("#").upper()


class Regional:
    """Formato de cifras y fechas según la configuración regional de la marca."""

    def __init__(self, cfg: dict):
        self.dec = cfg.get("separador_decimal", ",")
        self.mil = cfg.get("separador_miles", ".")
        self.moneda = cfg.get("moneda", "COP")
        self.patron_fecha = cfg.get("formato_fecha", "d 'de' MMMM 'de' yyyy")
        self.idioma = cfg.get("idioma", "es-CO")

    def numero(self, valor, decimales: int = 0) -> str:
        texto = f"{abs(valor):,.{decimales}f}"
        texto = texto.replace(",", "\0").replace(".", self.dec).replace("\0", self.mil)
        redondeado = round(valor, decimales)
        return ("-" if redondeado < 0 else "") + texto

    def dinero(self, valor, decimales: int = 0) -> str:
        simbolo = SIMBOLOS_MONEDA.get(self.moneda, self.moneda)
        cuerpo = self.numero(abs(valor), decimales)
        return ("-" if valor < 0 else "") + simbolo + NBSP + cuerpo

    def porcentaje(self, valor, decimales: int = 1) -> str:
        return self.numero(valor, decimales) + NBSP + "%"

    def fecha(self, valor) -> str:
        """Acepta una fecha ISO (2026-10-05); cualquier otro texto se deja como viene."""
        if not isinstance(valor, str):
            return "" if valor is None else str(valor)
        try:
            f = dt.date.fromisoformat(valor.strip())
        except ValueError:
            return valor
        fichas = {
            "yyyy": f"{f.year:04d}", "yy": f"{f.year % 100:02d}",
            "MMMM": MESES[f.month - 1], "MMM": MESES[f.month - 1][:3],
            "MM": f"{f.month:02d}", "M": str(f.month),
            "dd": f"{f.day:02d}", "d": str(f.day), "EEEE": DIAS[f.weekday()],
        }
        salida, i, patron = [], 0, self.patron_fecha
        while i < len(patron):
            if patron[i] == "'":
                fin = patron.find("'", i + 1)
                fin = len(patron) if fin == -1 else fin
                salida.append(patron[i + 1:fin])
                i = fin + 1
                continue
            for ficha in ("yyyy", "MMMM", "EEEE", "MMM", "yy", "MM", "dd", "M", "d"):
                if patron.startswith(ficha, i):
                    salida.append(fichas[ficha])
                    i += len(ficha)
                    break
            else:
                salida.append(patron[i])
                i += 1
        return "".join(salida)

    def celda(self, valor, columna: dict) -> str:
        tipo = columna.get("tipo", "texto")
        if valor is None:
            return ""
        if isinstance(valor, bool) or not isinstance(valor, (int, float)):
            return self.fecha(valor) if tipo == "fecha" else str(valor)
        if tipo == "moneda":
            return self.dinero(valor, columna.get("decimales", 0))
        if tipo == "porcentaje":
            return self.porcentaje(valor, columna.get("decimales", 1))
        if tipo == "entero":
            return self.numero(valor, 0)
        if tipo == "numero":
            return self.numero(valor, columna.get("decimales", 0 if isinstance(valor, int) else 1))
        return str(valor)


TIPOS_NUMERICOS = {"numero", "entero", "moneda", "porcentaje"}


# --------------------------------------------------------------------------
# Utilidades de XML de Word
# --------------------------------------------------------------------------

def hijo(padre, etiqueta: str, **atributos):
    el = OxmlElement(etiqueta)
    for k, v in atributos.items():
        el.set(qn("w:" + k), str(v))
    padre.append(el)
    return el


def campo(parrafo, instruccion: str, valor: str = "1", sucio: bool = False):
    """Inserta un campo de Word (PAGE, NUMPAGES, SEQ) con un valor en caché."""
    r = parrafo.add_run()
    inicio = hijo(r._r, "w:fldChar", fldCharType="begin")
    if sucio:
        inicio.set(qn("w:dirty"), "true")
    r = parrafo.add_run()
    it = hijo(r._r, "w:instrText")
    it.set(qn("xml:space"), "preserve")
    it.text = f" {instruccion} "
    r = parrafo.add_run()
    hijo(r._r, "w:fldChar", fldCharType="separate")
    parrafo.add_run(valor)
    r = parrafo.add_run()
    hijo(r._r, "w:fldChar", fldCharType="end")


def borde_parrafo(estilo, lado: str, color: str, grosor_octavos: int = 6, espacio: int = 4):
    pPr = estilo.element.get_or_add_pPr()
    bordes = pPr.find(qn("w:pBdr"))
    if bordes is None:
        bordes = OxmlElement("w:pBdr")
        pPr.insert_element_before(bordes, "w:shd", "w:tabs", "w:suppressAutoHyphens", "w:kinsoku",
                                  "w:wordWrap", "w:overflowPunct", "w:topLinePunct", "w:autoSpaceDE",
                                  "w:autoSpaceDN", "w:bidi", "w:adjustRightInd", "w:snapToGrid",
                                  "w:spacing", "w:ind", "w:contextualSpacing", "w:mirrorIndents",
                                  "w:suppressOverlap", "w:jc", "w:textDirection", "w:textAlignment",
                                  "w:textboxTightWrap", "w:outlineLvl", "w:divId", "w:cnfStyle",
                                  "w:rPr", "w:sectPr", "w:pPrChange")
    previo = bordes.find(qn("w:" + lado))
    if previo is not None:
        bordes.remove(previo)
    el = OxmlElement("w:" + lado)
    for k, v in (("val", "single"), ("sz", grosor_octavos), ("space", espacio), ("color", color)):
        el.set(qn("w:" + k), str(v))
    orden = ["top", "left", "bottom", "right", "between", "bar"]
    posteriores = [qn("w:" + o) for o in orden[orden.index(lado) + 1:]]
    for existente in bordes:
        if existente.tag in posteriores:
            existente.addprevious(el)
            break
    else:
        bordes.append(el)


def fuente(estilo, nombre: str):
    """Fija la fuente del estilo y quita las referencias a fuentes del tema."""
    estilo.font.name = nombre
    rPr = estilo.element.get_or_add_rPr()
    rf = rPr.find(qn("w:rFonts"))
    for attr in list(rf.attrib):
        if attr.endswith("Theme"):
            del rf.attrib[attr]
    for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
        rf.set(qn("w:" + attr), nombre)


# --------------------------------------------------------------------------
# Constructor del documento
# --------------------------------------------------------------------------

class Constructor:
    def __init__(self, spec: dict, marca: dict, base_spec: Path, base_marca: Path,
                 plantilla: Path | None = None, paginas: dict | None = None):
        self.spec = spec
        self.marca = marca
        self.base_spec = base_spec
        self.base_marca = base_marca
        self.usa_plantilla = plantilla is not None
        self.paginas = paginas
        self.tipo = spec["tipo"]
        self.cfg = TIPOS[self.tipo]
        self.meta = spec.get("metadatos", {})
        self.opc = spec.get("opciones", {})
        self.reg = Regional(marca["regional"])
        self.col = {k: hexa(v) for k, v in marca["colores"].items()}
        self.n_tabla = 0
        self.n_figura = 0
        self.contadores = [0, 0, 0]
        self.titulos: list[tuple[int, str, str]] = []  # nivel, número, texto
        self.avisos: list[str] = []
        self.doc = Document(str(plantilla)) if plantilla else Document()
        if self.usa_plantilla:
            self._vaciar_cuerpo()
            self._colores_de_plantilla()
        else:
            self._pagina()
        sec = self.doc.sections[0]
        self.ancho_texto = sec.page_width - sec.left_margin - sec.right_margin
        self.numerar = (not self.usa_plantilla) and self.opc.get("numerar_titulos", self.cfg["numerar"])
        self._estilos()
        self._numeracion()
        self._propiedades()

    # ---- preparación -----------------------------------------------------

    def _vaciar_cuerpo(self):
        cuerpo = self.doc.element.body
        for el in list(cuerpo):
            if el.tag != qn("w:sectPr"):
                cuerpo.remove(el)

    def _colores_de_plantilla(self):
        """Con plantilla, tablas y acentos toman el color de su Título 1, no el de la marca."""
        try:
            color = self.doc.styles["Heading 1"].font.color
            if color is not None and color.rgb is not None:
                tono = str(color.rgb)
                for clave in ("primario", "secundario", "acento", "fondo_tabla_encabezado"):
                    self.col[clave] = tono
        except (KeyError, AttributeError):
            pass

    def _pagina(self):
        pag = self.marca["pagina"]
        ancho, alto = TAMANOS_CM.get(str(pag.get("tamano", "carta")).lower(), TAMANOS_CM["carta"])
        m = pag["margenes_cm"]
        for sec in self.doc.sections:
            sec.orientation = WD_ORIENT.PORTRAIT
            sec.page_width, sec.page_height = Cm(ancho), Cm(alto)
            sec.top_margin, sec.bottom_margin = Cm(m["superior"]), Cm(m["inferior"])
            sec.left_margin, sec.right_margin = Cm(m["izquierdo"]), Cm(m["derecho"])
            sec.header_distance = Cm(1.25)
            sec.footer_distance = Cm(1.25)

    def _propiedades(self):
        cp = self.doc.core_properties
        cp.title = self.meta.get("titulo", "") or self.meta.get("asunto", "")
        cp.author = self.meta.get("autor", "") or self.marca.get("organizacion", "")
        cp.last_modified_by = cp.author
        cp.subject = self.cfg["etiqueta"]
        cp.comments = ""
        cp.keywords = ""
        cp.language = self.reg.idioma
        cp.created = cp.modified = dt.datetime.now().replace(microsecond=0)

    def _estilo(self, nombre: str, base: str | None = "Normal", tipo=WD_STYLE_TYPE.PARAGRAPH):
        """Devuelve (estilo, es_nuevo). Con plantilla, los estilos existentes no se tocan."""
        estilos = self.doc.styles
        try:
            est = estilos[nombre]
            return est, False
        except KeyError:
            est = estilos.add_style(nombre, tipo)
            if base:
                try:
                    est.base_style = estilos[base]
                except KeyError:
                    pass
            est.hidden = False
            est.quick_style = True
            return est, True

    def _configurable(self, nombre, base="Normal", tipo=WD_STYLE_TYPE.PARAGRAPH):
        """Estilo que se puede configurar: todos sin plantilla, solo los nuevos con plantilla."""
        est, nuevo = self._estilo(nombre, base, tipo)
        return est if (nuevo or not self.usa_plantilla) else None

    def _estilos(self):
        c, tip = self.col, self.marca["tipografia"]
        cuerpo_pt = float(tip.get("tamano_cuerpo_pt", 11))
        f_tit, f_cue = tip["titulos"], tip["cuerpo"]
        con_marca = not self.usa_plantilla
        justificar = self.opc.get("justificar", True)

        if con_marca:
            # Idioma de revisión: sin esto Word subraya todo el texto como error.
            rpr_def = self.doc.styles.element.find(qn("w:docDefaults")).find(qn("w:rPrDefault")).find(qn("w:rPr"))
            lang = rpr_def.find(qn("w:lang"))
            if lang is None:
                lang = hijo(rpr_def, "w:lang")
            lang.set(qn("w:val"), self.reg.idioma)
            lang.set(qn("w:eastAsia"), self.reg.idioma)

            normal = self.doc.styles["Normal"]
            fuente(normal, f_cue)
            normal.font.size = Pt(cuerpo_pt)
            normal.font.color.rgb = rgb(c["texto"])
            pf = normal.paragraph_format
            pf.space_before, pf.space_after, pf.line_spacing = Pt(0), Pt(8), 1.15
            pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY if justificar else WD_ALIGN_PARAGRAPH.LEFT
            pf.widow_control = True

            for nombre, pt, color, antes, despues in (
                ("Heading 1", cuerpo_pt + 5, c["primario"], 20, 8),
                ("Heading 2", cuerpo_pt + 2, c["primario"], 14, 6),
                ("Heading 3", cuerpo_pt + 0.5, c["secundario"], 10, 4),
            ):
                h = self.doc.styles[nombre]
                fuente(h, f_tit)
                h.font.size, h.font.bold, h.font.italic = Pt(pt), True, False
                h.font.color.rgb = rgb(color)
                pf = h.paragraph_format
                pf.space_before, pf.space_after, pf.line_spacing = Pt(antes), Pt(despues), 1.0
                pf.keep_with_next, pf.alignment = True, WD_ALIGN_PARAGRAPH.LEFT

        def nuevo(nombre, base="Normal", pt=None, color=None, negrita=None, cursiva=None, antes=None,
                  despues=None, alin=None, interlineado=None, con_siguiente=None, fuente_=None,
                  izq=None, sangria=None, versalitas=None):
            est = self._configurable(nombre, base)
            if est is None:
                return None
            if fuente_ and con_marca:
                fuente(est, fuente_)
            if pt is not None:
                est.font.size = Pt(pt)
            if color is not None and con_marca:
                est.font.color.rgb = rgb(color)
            if negrita is not None:
                est.font.bold = negrita
            if cursiva is not None:
                est.font.italic = cursiva
            if versalitas:
                est.font.all_caps = True
                rPr = est.element.get_or_add_rPr()
                hijo(rPr, "w:spacing", val=20)
            pf = est.paragraph_format
            if antes is not None:
                pf.space_before = Pt(antes)
            if despues is not None:
                pf.space_after = Pt(despues)
            if alin is not None:
                pf.alignment = alin
            if interlineado is not None:
                pf.line_spacing = interlineado
            if con_siguiente is not None:
                pf.keep_with_next = con_siguiente
            if izq is not None:
                pf.left_indent = Cm(izq)
            if sangria is not None:
                pf.first_line_indent = Cm(sangria)
            return est

        IZQ, DER, CEN = WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.CENTER
        chico = cuerpo_pt - 1.5

        nuevo("Title", pt=cuerpo_pt + 11, color=c["primario"], negrita=True, antes=14, despues=2,
              alin=IZQ, interlineado=1.0, fuente_=f_tit, con_siguiente=True)
        nuevo("Subtitle", pt=cuerpo_pt + 2, color=c["texto_suave"], negrita=False, cursiva=False,
              antes=0, despues=14, alin=IZQ, interlineado=1.1, fuente_=f_tit, con_siguiente=True)
        if con_marca:
            for nombre in ("Title", "Subtitle"):
                est = self.doc.styles[nombre]
                pPr = est.element.get_or_add_pPr()
                for viejo in pPr.findall(qn("w:pBdr")):
                    pPr.remove(viejo)
                rPr = est.element.get_or_add_rPr()
                for etiqueta in ("w:spacing", "w:kern"):
                    for viejo in rPr.findall(qn(etiqueta)):
                        rPr.remove(viejo)
        nuevo("Caption", pt=chico, color=c["primario"], negrita=True, cursiva=False, antes=10, despues=4,
              alin=IZQ, interlineado=1.0, con_siguiente=True)
        nuevo("Fuente", pt=chico - 1, color=c["texto_suave"], antes=4, despues=12, alin=IZQ, interlineado=1.0)
        nuevo("Figura", antes=8, despues=2, alin=CEN, interlineado=1.0, con_siguiente=True)
        nuevo("Tabla texto", pt=chico, antes=0, despues=0, alin=IZQ, interlineado=1.0)
        nuevo("Tabla número", base="Tabla texto", alin=DER)
        nuevo("Tabla encabezado", base="Tabla texto", negrita=True, color="FFFFFF")
        nuevo("Tabla encabezado número", base="Tabla encabezado", alin=DER)
        nota = nuevo("Nota", pt=chico, color=c["texto_suave"], antes=4, despues=10, alin=IZQ, izq=0.4)
        if nota is not None:
            borde_parrafo(nota, "left", c["acento"], 18, 8)
        if con_marca:
            est, _ = self._estilo("TOC Heading")
            est.base_style = self.doc.styles["Normal"]
        nuevo("TOC Heading", pt=cuerpo_pt + 5, color=c["primario"], negrita=True, antes=0, despues=14,
              alin=IZQ, fuente_=f_tit, con_siguiente=True)

        # Índice: tabulación derecha con puntos de relleno.
        for nivel, izq, antes, negrita in ((1, 0, 6, True), (2, 0.6, 1, False), (3, 1.2, 0, False)):
            est = nuevo(f"TOC {nivel}", antes=antes, despues=2, alin=IZQ, izq=izq, negrita=negrita,
                        interlineado=1.0)
            if est is not None:
                self._tabs(est, [(self.ancho_texto, WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)])

        # Portada.
        nuevo("Portada organización", pt=cuerpo_pt + 2, color=c["primario"], negrita=True, antes=0,
              despues=0, alin=IZQ, fuente_=f_tit)
        nuevo("Portada área", pt=cuerpo_pt - 0.5, color=c["texto_suave"], antes=0, despues=0, alin=IZQ)
        regla = nuevo("Portada regla", pt=4, antes=150, despues=0, alin=IZQ, interlineado=1.0)
        if regla is not None:
            borde_parrafo(regla, "top", c["acento"], 24, 0)
            regla.paragraph_format.right_indent = self.ancho_texto - Cm(2.4)
        nuevo("Portada tipo", pt=cuerpo_pt + 1, color=c["acento"], negrita=True, antes=4,
              despues=10, alin=IZQ, fuente_=f_tit, versalitas=True)
        nuevo("Portada título", pt=cuerpo_pt + 21, color=c["primario"], negrita=True, antes=0, despues=10,
              alin=IZQ, interlineado=1.0, fuente_=f_tit)
        nuevo("Portada subtítulo", pt=cuerpo_pt + 5, color=c["texto_suave"], antes=0, despues=0,
              alin=IZQ, interlineado=1.1, fuente_=f_tit)
        datos = nuevo("Portada datos", pt=cuerpo_pt, antes=0, despues=3, alin=IZQ, interlineado=1.1)
        if datos is not None:
            self._tabs(datos, [(Cm(3.4), WD_TAB_ALIGNMENT.LEFT, WD_TAB_LEADER.SPACES)])
            datos.paragraph_format.left_indent = Cm(3.4)
            datos.paragraph_format.first_line_indent = Cm(-3.4)

        # Membrete y bloque de datos de memorandos y actas.
        nuevo("Membrete", pt=cuerpo_pt + 1, color=c["primario"], negrita=True, antes=0, despues=0,
              alin=IZQ, fuente_=f_tit)
        area = nuevo("Membrete área", pt=chico, color=c["texto_suave"], antes=0, despues=18, alin=IZQ)
        if area is not None:
            borde_parrafo(area, "bottom", c["primario"], 8, 6)
        for nombre, despues in (("Dato", 3), ("Dato final", 16)):
            est = nuevo(nombre, antes=0, despues=despues, alin=IZQ, interlineado=1.1,
                        base="Normal" if nombre == "Dato" else "Dato")
            if est is not None and nombre == "Dato":
                self._tabs(est, [(Cm(2.6), WD_TAB_ALIGNMENT.LEFT, WD_TAB_LEADER.SPACES)])
                est.paragraph_format.left_indent = Cm(2.6)
                est.paragraph_format.first_line_indent = Cm(-2.6)
            if est is not None and nombre == "Dato final":
                borde_parrafo(est, "bottom", c["borde"], 6, 10)
        nuevo("Cierre", antes=6, despues=0, alin=IZQ, con_siguiente=True)
        firma = nuevo("Firma nombre", negrita=True, antes=38, despues=0, alin=IZQ, interlineado=1.0,
                      con_siguiente=True)
        if firma is not None:
            borde_parrafo(firma, "top", c["texto_suave"], 4, 4)
        nuevo("Firma cargo", pt=chico, color=c["texto_suave"], antes=0, despues=0, alin=IZQ, interlineado=1.0,
              con_siguiente=True)
        nuevo("Control", pt=chico - 1, color=c["texto_suave"], antes=0, despues=0, alin=IZQ, interlineado=1.0,
              con_siguiente=True)
        nuevo("Cifra valor", pt=cuerpo_pt + 9, color=c["primario"], negrita=True, antes=4, despues=0,
              alin=IZQ, interlineado=1.0, fuente_=f_tit)
        nuevo("Cifra etiqueta", pt=chico, color=c["texto_suave"], antes=0, despues=4, alin=IZQ, interlineado=1.0)

        # Estilos de carácter.
        for nombre, attr in (("Strong", "bold"), ("Emphasis", "italic")):
            est, es_nuevo = self._estilo(nombre, None, WD_STYLE_TYPE.CHARACTER)
            if es_nuevo:
                setattr(est.font, attr, True)
        est = self._configurable("Etiqueta", None, WD_STYLE_TYPE.CHARACTER)
        if est is not None:
            est.font.bold = True
            if con_marca:
                est.font.color.rgb = rgb(c["primario"])

        # Encabezado y pie.
        if con_marca:
            for nombre, lado in (("Header", "bottom"), ("Footer", "top")):
                est, _ = self._estilo(nombre)
                est.font.size = Pt(chico - 1)
                est.font.color.rgb = rgb(c["texto_suave"])
                pf = est.paragraph_format
                pf.space_before = pf.space_after = Pt(0)
                pf.alignment, pf.line_spacing = IZQ, 1.0
                self._tabs(est, [(self.ancho_texto, WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.SPACES)])
                borde_parrafo(est, lado, c["borde"], 4, 6)

        self._estilos_tabla()

    def _tabs(self, estilo, paradas):
        pPr = estilo.element.get_or_add_pPr()
        for viejo in pPr.findall(qn("w:tabs")):
            pPr.remove(viejo)
        for pos, alin, relleno in paradas:
            estilo.paragraph_format.tab_stops.add_tab_stop(pos, alin, relleno)

    def _estilos_tabla(self):
        c = self.col
        estilos = self.doc.styles.element
        existentes = {s.get(qn("w:styleId")) for s in estilos.findall(qn("w:style"))}
        base = "TableNormal" if "TableNormal" in existentes else None
        if base is None:
            for s in estilos.findall(qn("w:style")):
                if s.get(qn("w:type")) == "table" and s.get(qn("w:default")) == "1":
                    base = s.get(qn("w:styleId"))
        basado = f'<w:basedOn w:val="{base}"/>' if base else ""
        ns = nsdecls("w")
        # Hasta el modo de compatibilidad 14, Word desplaza la tabla hacia la izquierda el
        # margen de celda; la sangría lo compensa para que el borde coincida con el texto.
        modo = 12
        for cs in self.doc.settings.element.iter(qn("w:compatSetting")):
            if cs.get(qn("w:name")) == "compatibilityMode":
                modo = int(cs.get(qn("w:val"), "12"))
        ind_tabla, ind_cifras = (110, 140) if modo < 15 else (0, 0)
        if "BettyTabla" not in existentes:
            estilos.append(parse_xml(f"""
<w:style {ns} w:type="table" w:customStyle="1" w:styleId="BettyTabla">
  <w:name w:val="Betty Tabla"/>{basado}<w:uiPriority w:val="59"/><w:qFormat/>
  <w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>
  <w:tblPr>
    <w:tblStyleRowBandSize w:val="1"/><w:tblStyleColBandSize w:val="1"/><w:tblInd w:w="{ind_tabla}" w:type="dxa"/>
    <w:tblBorders>
      <w:top w:val="single" w:sz="8" w:space="0" w:color="{c['fondo_tabla_encabezado']}"/>
      <w:bottom w:val="single" w:sz="8" w:space="0" w:color="{c['fondo_tabla_encabezado']}"/>
      <w:insideH w:val="single" w:sz="4" w:space="0" w:color="{c['borde']}"/>
    </w:tblBorders>
    <w:tblCellMar><w:top w:w="70" w:type="dxa"/><w:left w:w="110" w:type="dxa"/>
      <w:bottom w:w="70" w:type="dxa"/><w:right w:w="110" w:type="dxa"/></w:tblCellMar>
  </w:tblPr>
  <w:tcPr><w:vAlign w:val="center"/></w:tcPr>
  <w:tblStylePr w:type="firstRow">
    <w:rPr><w:b/><w:color w:val="FFFFFF"/></w:rPr>
    <w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="{c['fondo_tabla_encabezado']}"/><w:vAlign w:val="center"/></w:tcPr>
  </w:tblStylePr>
  <w:tblStylePr w:type="lastRow">
    <w:rPr><w:b/></w:rPr>
    <w:tcPr><w:tcBorders><w:top w:val="single" w:sz="8" w:space="0" w:color="{c['fondo_tabla_encabezado']}"/></w:tcBorders>
      <w:shd w:val="clear" w:color="auto" w:fill="FFFFFF"/></w:tcPr>
  </w:tblStylePr>
  <w:tblStylePr w:type="band2Horz">
    <w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="{c['fondo_tabla_alterno']}"/></w:tcPr>
  </w:tblStylePr>
</w:style>"""))
        if "BettyDiseno" not in existentes:
            estilos.append(parse_xml(f"""
<w:style {ns} w:type="table" w:customStyle="1" w:styleId="BettyDiseno">
  <w:name w:val="Betty Diseño"/>{basado}<w:uiPriority w:val="59"/>
  <w:tblPr><w:tblInd w:w="0" w:type="dxa"/>
    <w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/>
      <w:bottom w:w="0" w:type="dxa"/><w:right w:w="340" w:type="dxa"/></w:tblCellMar>
  </w:tblPr>
</w:style>"""))
        if "BettyCifras" not in existentes:
            estilos.append(parse_xml(f"""
<w:style {ns} w:type="table" w:customStyle="1" w:styleId="BettyCifras">
  <w:name w:val="Betty Cifras"/>{basado}<w:uiPriority w:val="59"/>
  <w:tblPr><w:tblInd w:w="{ind_cifras}" w:type="dxa"/>
    <w:tblBorders>
      <w:top w:val="single" w:sz="12" w:space="0" w:color="{c['primario']}"/>
      <w:bottom w:val="single" w:sz="4" w:space="0" w:color="{c['borde']}"/>
      <w:insideV w:val="single" w:sz="4" w:space="0" w:color="{c['borde']}"/>
    </w:tblBorders>
    <w:tblCellMar><w:top w:w="80" w:type="dxa"/><w:left w:w="140" w:type="dxa"/>
      <w:bottom w:w="80" w:type="dxa"/><w:right w:w="140" w:type="dxa"/></w:tblCellMar>
  </w:tblPr>
</w:style>"""))

    def _numeracion(self):
        """Define viñetas, listas numeradas y numeración de títulos en numbering.xml."""
        num = self.doc.part.numbering_part.element
        usados = [int(a.get(qn("w:abstractNumId"))) for a in num.findall(qn("w:abstractNum"))]
        self._abs_libre = max(usados + [0]) + 1
        self._num_libre = max([int(n.get(qn("w:numId"))) for n in num.findall(qn("w:num"))] + [0]) + 1
        ns = nsdecls("w")

        def abstracto(niveles_xml: str) -> int:
            ident = self._abs_libre
            self._abs_libre += 1
            el = parse_xml(f'<w:abstractNum {ns} w:abstractNumId="{ident}">'
                           f'<w:multiLevelType w:val="multilevel"/>{niveles_xml}</w:abstractNum>')
            primero = num.find(qn("w:num"))
            if primero is not None:
                primero.addprevious(el)
            else:
                num.append(el)
            return ident

        def nivel(i, fmt, texto, izq, colgante, estilo=None, sufijo=None):
            ps = f'<w:pStyle w:val="{estilo}"/>' if estilo else ""
            sf = f'<w:suff w:val="{sufijo}"/>' if sufijo else ""
            return (f'<w:lvl w:ilvl="{i}"><w:start w:val="1"/><w:numFmt w:val="{fmt}"/>{ps}{sf}'
                    f'<w:lvlText w:val="{texto}"/><w:lvlJc w:val="left"/>'
                    f'<w:pPr><w:ind w:left="{izq}" w:hanging="{colgante}"/></w:pPr></w:lvl>')

        self._abs_vinetas = abstracto(nivel(0, "bullet", "•", 454, 284) + nivel(1, "bullet", "–", 851, 284)
                                      + nivel(2, "bullet", "·", 1247, 284))
        self._abs_numeros = abstracto(nivel(0, "decimal", "%1.", 454, 340) + nivel(1, "lowerLetter", "%2)", 851, 340)
                                      + nivel(2, "lowerRoman", "%3.", 1247, 340))
        self._num_vinetas = self._nuevo_num(self._abs_vinetas)

        # Estilos de lista: con plantilla se respetan los que ya traiga.
        for nombre in ("List Bullet", "List Bullet 2", "List Number", "List Number 2"):
            est = self._configurable(nombre)
            if est is None:
                continue
            pf = est.paragraph_format
            pf.space_before, pf.space_after = Pt(0), Pt(4)
            pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
            pPr = est.element.get_or_add_pPr()
            for viejo in pPr.findall(qn("w:numPr")) + pPr.findall(qn("w:ind")) + pPr.findall(qn("w:contextualSpacing")):
                pPr.remove(viejo)

        if self.numerar:
            ids = {n: self.doc.styles[f"Heading {n}"].style_id for n in (1, 2, 3)}
            ident = abstracto(nivel(0, "decimal", "%1.", 0, 0, ids[1], "space")
                              + nivel(1, "decimal", "%1.%2", 0, 0, ids[2], "space")
                              + nivel(2, "decimal", "%1.%2.%3", 0, 0, ids[3], "space"))
            numid = self._nuevo_num(ident)
            for n in (1, 2, 3):
                pPr = self.doc.styles[f"Heading {n}"].element.get_or_add_pPr()
                for viejo in pPr.findall(qn("w:numPr")):
                    pPr.remove(viejo)
                numPr = OxmlElement("w:numPr")
                hijo(numPr, "w:ilvl", val=n - 1)
                hijo(numPr, "w:numId", val=numid)
                self._insertar_numpr(pPr, numPr)

    @staticmethod
    def _insertar_numpr(pPr, numPr):
        previos = ("w:pStyle", "w:keepNext", "w:keepLines", "w:pageBreakBefore", "w:framePr", "w:widowControl")
        ancla = None
        for el in pPr:
            if el.tag in [qn(p) for p in previos]:
                ancla = el
        if ancla is not None:
            ancla.addnext(numPr)
        else:
            pPr.insert(0, numPr)

    def _nuevo_num(self, abstracto: int, reiniciar: bool = False) -> int:
        num = self.doc.part.numbering_part.element
        ident = self._num_libre
        self._num_libre += 1
        el = OxmlElement("w:num")
        el.set(qn("w:numId"), str(ident))
        hijo(el, "w:abstractNumId", val=abstracto)
        if reiniciar:
            for i in range(3):
                ov = hijo(el, "w:lvlOverride", ilvl=i)
                hijo(ov, "w:startOverride", val=1)
        num.append(el)
        return ident

    # ---- piezas de contenido ---------------------------------------------

    def _revisar(self, texto: str):
        if RE_DELATOR.search(texto):
            self.avisos.append(f"posible delator de IA en el texto: «{texto[:60]}»")

    def texto(self, parrafo, contenido):
        """Escribe texto plano o una lista de fragmentos con énfasis por estilo de carácter."""
        if contenido is None:
            return
        if isinstance(contenido, (str, int, float)):
            contenido = [str(contenido)]
        for frag in contenido:
            if isinstance(frag, str):
                self._revisar(frag)
                parrafo.add_run(frag)
                continue
            t = str(frag.get("texto", ""))
            self._revisar(t)
            estilo = {"negrita": "Strong", "cursiva": "Emphasis", "etiqueta": "Etiqueta"}.get(frag.get("estilo"))
            parrafo.add_run(t, style=estilo)

    def parrafo(self, contenido=None, estilo: str | None = None):
        p = self.doc.add_paragraph(style=estilo)
        self.texto(p, contenido)
        return p

    def dato(self, etiqueta: str, valor, estilo: str = "Dato", parrafo=None):
        p = parrafo if parrafo is not None else self.doc.add_paragraph(style=estilo)
        if parrafo is not None:
            p.style = estilo
        p.add_run(etiqueta + ":", style="Etiqueta")
        p.add_run("\t")
        self.texto(p, valor)
        return p

    def titulo(self, texto: str, nivel: int = 1):
        nivel = max(1, min(3, nivel))
        self._revisar(texto)
        numero = ""
        if self.numerar:
            self.contadores[nivel - 1] += 1
            for i in range(nivel, 3):
                self.contadores[i] = 0
            numero = ".".join(str(n) for n in self.contadores[:nivel]) + ("." if nivel == 1 else "")
        self.titulos.append((nivel, numero, texto))
        return self.doc.add_paragraph(texto, style=f"Heading {nivel}")

    def lista(self, bloque: dict):
        ordenada = bool(bloque.get("ordenada"))
        numid = self._nuevo_num(self._abs_numeros, reiniciar=True) if ordenada else self._num_vinetas
        base = "List Number" if ordenada else "List Bullet"

        def poner(items, nivel):
            for item in items:
                sub = None
                if isinstance(item, dict) and "subitems" in item:
                    sub, item = item["subitems"], item.get("texto")
                estilo = base if nivel == 0 else f"{base} 2"
                p = self.parrafo(item, estilo)
                if not self.usa_plantilla or ordenada:
                    pPr = p._p.get_or_add_pPr()
                    numPr = OxmlElement("w:numPr")
                    hijo(numPr, "w:ilvl", val=nivel)
                    hijo(numPr, "w:numId", val=numid)
                    self._insertar_numpr(pPr, numPr)
                if sub:
                    poner(sub, min(nivel + 1, 2))

        poner(bloque.get("items", []), 0)

    def _leyenda(self, etiqueta: str, secuencia: str, numero: int, titulo):
        p = self.doc.add_paragraph(style="Caption")
        p.add_run(f"{etiqueta} ")
        campo(p, f"SEQ {secuencia} \\* ARABIC", str(numero))
        p.add_run(". ")
        self.texto(p, titulo)
        return p

    def _fuente_y_nota(self, bloque: dict):
        nota, origen = bloque.get("nota"), bloque.get("fuente")
        if not origen:
            self.avisos.append(f"{bloque.get('tipo', 'bloque')} «{bloque.get('titulo', '')}» sin fuente")
        if not (nota or origen):
            return
        p = self.doc.add_paragraph(style="Fuente")
        if nota:
            p.add_run("Nota: ")
            self.texto(p, nota)
        if nota and origen:
            p.add_run().add_break(WD_BREAK.LINE)
        if origen:
            p.add_run("Fuente: ")
            self.texto(p, origen)

    def _anchos(self, columnas, filas_texto) -> list[int]:
        """Reparte el ancho del texto entre columnas según su contenido (en EMU)."""
        total = int(self.ancho_texto)
        fijos = [Cm(c["ancho_cm"]) if c.get("ancho_cm") else None for c in columnas]
        pesos = []
        for j, col in enumerate(columnas):
            largos = [len(f[j]) for f in filas_texto if j < len(f)] or [0]
            palabra = max((len(w) for w in str(col["titulo"]).split()), default=0)
            if col.get("tipo", "texto") in TIPOS_NUMERICOS:
                pesos.append(max(max(largos), palabra, 6) + 3)
            else:
                pesos.append(min(max(max(largos), palabra + 2, 8), 46) + 3)
        libre = total - sum(f for f in fijos if f)
        suma = sum(p for p, f in zip(pesos, fijos) if not f) or 1
        anchos = [int(f) if f else int(libre * p / suma) for p, f in zip(pesos, fijos)]
        anchos[-1] += total - sum(anchos)
        return anchos

    def _tabla_base(self, filas: int, cols: int, estilo: str, anchos: list[int], mirada: dict):
        tabla = self.doc.add_table(rows=filas, cols=cols)
        try:
            tabla.style = self.doc.styles[estilo]
        except KeyError:
            pass
        tabla.autofit = False
        tblPr = tabla._tbl.tblPr
        for viejo in tblPr.findall(qn("w:tblW")):
            tblPr.remove(viejo)
        ancho = OxmlElement("w:tblW")
        ancho.set(qn("w:w"), str(int(sum(anchos) / 635)))
        ancho.set(qn("w:type"), "dxa")
        tblPr.find(qn("w:tblStyle")).addnext(ancho) if tblPr.find(qn("w:tblStyle")) is not None else tblPr.insert(0, ancho)
        look = tblPr.find(qn("w:tblLook"))
        if look is None:
            look = hijo(tblPr, "w:tblLook")
        bits = {"firstRow": 0x20, "lastRow": 0x40, "firstColumn": 0x80, "lastColumn": 0x100,
                "noHBand": 0x200, "noVBand": 0x400}
        valor = 0
        for nombre, bit in bits.items():
            activo = bool(mirada.get(nombre))
            look.set(qn("w:" + nombre), "1" if activo else "0")
            valor |= bit if activo else 0
        look.set(qn("w:val"), f"{valor:04X}")
        for j, col in enumerate(tabla.columns):
            col.width = Emu(anchos[j])
        for fila in tabla.rows:
            for j, celda in enumerate(fila.cells):
                celda.width = Emu(anchos[j])
            trPr = fila._tr.get_or_add_trPr()
            hijo(trPr, "w:cantSplit")
        return tabla

    def _marcar_diseno(self, tabla, detalle: str):
        tblPr = tabla._tbl.tblPr
        desc = OxmlElement("w:tblDescription")
        desc.set(qn("w:val"), f"{DESCRIPCION_DISENO}: {detalle}")
        ancla = tblPr.find(qn("w:tblLook"))
        ancla.addnext(desc) if ancla is not None else tblPr.append(desc)

    def tabla(self, bloque: dict):
        columnas = [c if isinstance(c, dict) else {"titulo": str(c)} for c in bloque.get("columnas", [])]
        if not columnas:
            raise ErrorEspecificacion("una tabla necesita la lista 'columnas'")
        filas = bloque.get("filas", [])
        total = bloque.get("fila_total")
        todas = filas + ([total] if total else [])
        for i, fila in enumerate(todas, 1):
            if len(fila) != len(columnas):
                raise ErrorEspecificacion(
                    f"tabla «{bloque.get('titulo', '')}»: la fila {i} tiene {len(fila)} celdas y hay {len(columnas)} columnas")
        textos = [[self.reg.celda(v, columnas[j]) for j, v in enumerate(f)] for f in todas]
        if bloque.get("titulo"):
            self.n_tabla += 1
            self._leyenda("Tabla", "Tabla", self.n_tabla, bloque["titulo"])
        else:
            self.avisos.append("tabla sin título")
        estilo = self.opc.get("estilo_tabla", "Betty Tabla")
        tabla = self._tabla_base(len(todas) + 1, len(columnas), estilo, self._anchos(columnas, textos),
                                 {"firstRow": True, "lastRow": bool(total), "noVBand": True})
        numerica = [c.get("tipo", "texto") in TIPOS_NUMERICOS for c in columnas]
        encabezado = tabla.rows[0]
        marca_enc = OxmlElement("w:tblHeader")
        encabezado._tr.get_or_add_trPr().append(marca_enc)
        for j, col in enumerate(columnas):
            p = encabezado.cells[j].paragraphs[0]
            p.style = "Tabla encabezado número" if numerica[j] else "Tabla encabezado"
            self.texto(p, col["titulo"])
        for i, fila in enumerate(textos, 1):
            for j, valor in enumerate(fila):
                p = tabla.rows[i].cells[j].paragraphs[0]
                p.style = "Tabla número" if numerica[j] else "Tabla texto"
                self._revisar(valor)
                es_total = total and i == len(textos)
                p.add_run(valor, style="Strong" if es_total else None)
        if len(todas) <= 14:  # una tabla corta no se parte entre páginas
            for fila in tabla.rows[:-1]:
                for celda in fila.cells:
                    for p in celda.paragraphs:
                        p.paragraph_format.keep_with_next = True
        self._fuente_y_nota(bloque)
        if not (bloque.get("fuente") or bloque.get("nota")):
            self.parrafo(None, "Fuente")
        return tabla

    def figura(self, bloque: dict):
        ruta = Path(bloque.get("archivo", ""))
        if not ruta.is_absolute():
            ruta = self.base_spec / ruta
        if not ruta.is_file():
            raise ErrorEspecificacion(f"no existe el archivo de la figura: {ruta}")
        if not bloque.get("titulo"):
            raise ErrorEspecificacion(f"la figura {ruta.name} necesita 'titulo': una imagen sin título no se entrega")
        ancho = min(Cm(bloque.get("ancho_cm", 15)), self.ancho_texto)
        p = self.doc.add_paragraph(style="Figura")
        forma = p.add_run().add_picture(str(ruta), width=ancho)
        docpr = forma._inline.docPr
        docpr.set("descr", str(bloque.get("texto_alternativo") or bloque["titulo"]))
        self.n_figura += 1
        self._leyenda("Figura", "Figura", self.n_figura, bloque["titulo"])
        self._fuente_y_nota(bloque)
        if not (bloque.get("fuente") or bloque.get("nota")):
            self.doc.paragraphs[-1].paragraph_format.keep_with_next = False

    def cifras(self, bloque: dict):
        items = bloque.get("items", [])[:4]
        if not items:
            return
        ancho = int(self.ancho_texto / len(items))
        tabla = self._tabla_base(1, len(items), "Betty Cifras", [ancho] * len(items), {})
        self._marcar_diseno(tabla, "cifras clave")
        for celda, item in zip(tabla.rows[0].cells, items):
            p = celda.paragraphs[0]
            p.style = "Cifra valor"
            self.texto(p, item.get("valor"))
            q = celda.add_paragraph(style="Cifra etiqueta")
            self.texto(q, item.get("etiqueta"))
            if item.get("detalle"):
                q.add_run(" (")
                self.texto(q, item["detalle"])
                q.add_run(")")
        self.parrafo(None, "Fuente") if not bloque.get("fuente") else self._fuente_y_nota(bloque)

    def bloques(self, contenido):
        for bloque in contenido or []:
            if isinstance(bloque, (str, list)):
                self.parrafo(bloque)
                continue
            tipo = bloque.get("tipo", "parrafo")
            if tipo == "parrafo":
                self.parrafo(bloque.get("texto"))
            elif tipo == "lista":
                self.lista(bloque)
            elif tipo == "tabla":
                self.tabla(bloque)
            elif tipo == "figura":
                self.figura(bloque)
            elif tipo == "nota":
                self.parrafo(bloque.get("texto"), "Nota")
            elif tipo == "cifras":
                self.cifras(bloque)
            elif tipo == "salto_pagina":
                self.doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
            else:
                raise ErrorEspecificacion(f"tipo de bloque desconocido: {tipo}")

    def secciones(self, lista, nivel: int = 1):
        for sec in lista or []:
            if sec.get("titulo"):
                self.titulo(sec["titulo"], nivel)
            self.bloques(sec.get("contenido"))
            self.secciones(sec.get("subsecciones"), nivel + 1)

    # ---- encabezado, pie, portada, índice --------------------------------

    def _logo(self) -> Path | None:
        logo = self.marca.get("logo")
        if not logo:
            return None
        ruta = Path(logo)
        if not ruta.is_absolute():
            ruta = self.base_marca / ruta
        if not ruta.is_file():
            self.avisos.append(f"no se encontró el logo {ruta}; se usa el nombre de la organización")
            return None
        return ruta

    def _poner_logo(self, estilo: str, alto_cm: float):
        ruta = self._logo()
        if not ruta:
            return False
        p = self.doc.add_paragraph(style=estilo)
        forma = p.add_run().add_picture(str(ruta), height=Cm(alto_cm))
        forma._inline.docPr.set("descr", f"Logotipo de {self.marca.get('organizacion', '')}".strip())
        return True

    def encabezado_y_pie(self):
        if self.usa_plantilla:
            return  # la plantilla manda: se conservan su encabezado y su pie
        sec = self.doc.sections[0]
        sec.different_first_page_header_footer = True
        org = self.marca.get("organizacion", "")
        corto = self.meta.get("titulo_corto") or self.cfg["etiqueta"]
        if self.tipo in ("memorando", "acta") and self.meta.get("numero"):
            corto = f"{self.cfg['etiqueta']} n.º {self.meta['numero']}"

        enc = sec.header
        enc.is_linked_to_previous = False
        p = enc.paragraphs[0]
        p.style = "Header"
        p.add_run(f"{org}\t{corto}" if org else f"\t{corto}")

        def pie(contenedor):
            contenedor.is_linked_to_previous = False
            p = contenedor.paragraphs[0]
            p.style = "Footer"
            partes = [self.marca.get("pie_de_pagina", "")]
            if self.meta.get("codigo"):
                partes.append(f"Código {self.meta['codigo']}")
            if self.meta.get("version"):
                partes.append(f"Versión {self.meta['version']}")
            p.add_run(" | ".join(x for x in partes if x) + "\tPágina ")
            campo(p, "PAGE", "1")
            p.add_run(" de ")
            campo(p, "NUMPAGES", "1")

        pie(sec.footer)
        sec.first_page_header.is_linked_to_previous = False
        sec.first_page_footer.is_linked_to_previous = False
        sec.first_page_header.paragraphs[0].style = "Normal"
        sec.first_page_footer.paragraphs[0].style = "Normal"
        if not self._lleva_portada():
            pie(sec.first_page_footer)  # la primera página no repite el membrete pero sí se numera
        else:
            # Los datos de la portada van en el pie de la primera página: así quedan
            # anclados al margen inferior sin párrafos vacíos ni cuadros de texto.
            primero = sec.first_page_footer.paragraphs[0]
            for i, (etiqueta, valor) in enumerate(self._datos_portada()):
                self.dato(etiqueta, valor, "Portada datos",
                          primero if i == 0 else sec.first_page_footer.add_paragraph())

    def _lleva_portada(self) -> bool:
        return bool(self.opc.get("portada", self.cfg["portada"]))

    def _lleva_indice(self) -> bool:
        pedido = self.opc.get("indice", self.cfg["indice"])
        if pedido == "auto":
            return len([s for s in self.spec.get("secciones", []) if s.get("titulo")]) >= 5
        return bool(pedido)

    def portada(self):
        m = self.meta
        if self.usa_plantilla:
            self.doc.add_paragraph(m.get("titulo", ""), style="Title")
            if m.get("subtitulo"):
                self.doc.add_paragraph(m["subtitulo"], style="Subtitle")
            for etiqueta, valor in self._datos_portada():
                self.dato(etiqueta, valor, "Portada datos")
            self.doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
            return
        if not self._poner_logo("Portada organización", 1.8) and self.marca.get("organizacion"):
            self.parrafo(self.marca["organizacion"], "Portada organización")
        if self.marca.get("area"):
            self.parrafo(self.marca["area"], "Portada área")
        self.parrafo(None, "Portada regla")
        self.parrafo(self.cfg["etiqueta"], "Portada tipo")
        self.parrafo(m.get("titulo", ""), "Portada título")
        if m.get("subtitulo"):
            self.parrafo(m["subtitulo"], "Portada subtítulo")
        self.doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

    def _datos_portada(self):
        m = self.meta
        autor = m.get("autor", "")
        if autor and m.get("cargo"):
            autor = f"{autor}, {m['cargo']}"
        pares = (("Periodo", m.get("periodo")), ("Presentado a", m.get("destinatario")),
                 ("Elaborado por", autor), ("Fecha", self.reg.fecha(m.get("fecha"))),
                 ("Versión", m.get("version")))
        return [(e, v) for e, v in pares if v]

    def indice(self, entradas):
        """Índice como campo TOC real, con las entradas ya escritas para que se vea sin actualizar."""
        self.doc.add_paragraph("Contenido", style="TOC Heading")
        sin_paginas = self.paginas is None
        primero = True
        ultimo = None
        for nivel, numero, texto in entradas:
            p = self.doc.add_paragraph(style=f"TOC {nivel}")
            if primero:
                r = p.add_run()
                inicio = hijo(r._r, "w:fldChar", fldCharType="begin")
                if sin_paginas:
                    inicio.set(qn("w:dirty"), "true")
                r = p.add_run()
                it = hijo(r._r, "w:instrText")
                it.set(qn("xml:space"), "preserve")
                it.text = ' TOC \\o "1-3" \\h \\z \\u '
                r = p.add_run()
                hijo(r._r, "w:fldChar", fldCharType="separate")
                primero = False
            etiqueta = f"{numero} {texto}" if numero else texto
            pagina = "" if sin_paginas else str(self.paginas.get((nivel, texto), ""))
            p.add_run(f"{etiqueta}\t{pagina}")
            ultimo = p
        if ultimo is not None:
            r = ultimo.add_run()
            hijo(r._r, "w:fldChar", fldCharType="end")
        self.doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

    def firmas(self):
        firmas = self.spec.get("firmas") or []
        if not firmas:
            return
        # La firma nunca viaja sola a otra página: el último párrafo la acompaña.
        if self.doc.paragraphs and self.doc.element.body[-2].tag == qn("w:p"):
            self.doc.paragraphs[-1].paragraph_format.keep_with_next = True
        if self.tipo == "memorando":
            self.parrafo(self.meta.get("despedida", "Atentamente,"), "Cierre")
        mitad = int(self.ancho_texto / 2)
        filas = (len(firmas) + 1) // 2
        tabla = self._tabla_base(filas, 2, "Betty Diseño", [mitad, int(self.ancho_texto) - mitad], {})
        self._marcar_diseno(tabla, "firmas")
        for i, firma in enumerate(firmas):
            celda = tabla.rows[i // 2].cells[i % 2]
            p = celda.paragraphs[0]
            p.style = "Firma nombre"
            self.texto(p, firma.get("nombre"))
            for clave in ("cargo", "rol"):
                if firma.get(clave):
                    self.texto(celda.add_paragraph(style="Firma cargo"), firma[clave])
        if len(firmas) % 2:
            tabla.rows[-1].cells[1].paragraphs[0].style = "Firma cargo"
        self.parrafo(None, "Control")

    def control(self):
        m = self.meta
        for etiqueta, clave in (("Anexos", "anexos"), ("Copia", "copia"), ("Elaboró", "elaboro"),
                                ("Revisó", "reviso"), ("Aprobó", "aprobo")):
            valor = m.get(clave)
            if not valor:
                continue
            if isinstance(valor, list):
                valor = "; ".join(str(v) for v in valor)
            p = self.doc.add_paragraph(style="Control")
            p.add_run(f"{etiqueta}: ")
            self.texto(p, valor)

    # ---- diseños por tipo -------------------------------------------------

    def _membrete(self):
        if self.usa_plantilla:
            return
        if not self._poner_logo("Membrete", 1.3) and self.marca.get("organizacion"):
            self.parrafo(self.marca["organizacion"], "Membrete")
        self.parrafo(self.marca.get("area") or self.cfg["etiqueta"], "Membrete área")

    def _datos(self, pares):
        pares = [(e, v) for e, v in pares if v]
        for i, (etiqueta, valor) in enumerate(pares):
            self.dato(etiqueta, valor, "Dato final" if i == len(pares) - 1 else "Dato")

    def _persona(self, valor):
        if isinstance(valor, dict):
            return ", ".join(x for x in (valor.get("nombre"), valor.get("cargo")) if x)
        if isinstance(valor, list):
            return "; ".join(self._persona(v) for v in valor)
        return valor

    def construir(self):
        m = self.meta
        self.encabezado_y_pie()
        if self.tipo == "memorando":
            self._membrete()
            self.doc.add_paragraph("Memorando", style="Title")
            self.doc.add_paragraph(f"N.º {m['numero']}" if m.get("numero") else "Comunicación interna",
                                   style="Subtitle")
            self._datos([("Para", self._persona(m.get("para"))), ("De", self._persona(m.get("de"))),
                         ("Fecha", self.reg.fecha(m.get("fecha"))), ("Asunto", m.get("asunto"))])
            self.bloques(self.spec.get("cuerpo"))
            self.secciones(self.spec.get("secciones"))
        elif self.tipo == "acta":
            self._membrete()
            titulo = "Acta de reunión" + (f" n.º {m['numero']}" if m.get("numero") else "")
            self.doc.add_paragraph(titulo, style="Title")
            self.doc.add_paragraph(m.get("titulo", ""), style="Subtitle")
            horario = " a ".join(x for x in (m.get("hora_inicio"), m.get("hora_fin")) if x)
            self._datos([("Fecha", self.reg.fecha(m.get("fecha"))), ("Hora", horario),
                         ("Lugar", m.get("lugar")), ("Convoca", self._persona(m.get("convoca")))])
            asistentes = m.get("asistentes") or []
            if asistentes:
                self.titulo("Asistentes", 1)
                self.tabla({"tipo": "tabla", "titulo": "Asistentes a la reunión",
                            "fuente": m.get("fuente_asistencia", "lista de asistencia firmada"),
                            "columnas": [{"titulo": "Nombre"}, {"titulo": "Cargo o dependencia"},
                                         {"titulo": "Asistencia", "ancho_cm": 2.6}],
                            "filas": [[a.get("nombre", ""), a.get("cargo", ""),
                                       "Presente" if a.get("asistio", True) else "Ausente"] for a in asistentes]})
            if m.get("orden_del_dia"):
                self.titulo("Orden del día", 1)
                self.lista({"ordenada": True, "items": m["orden_del_dia"]})
            if self.spec.get("secciones"):
                self.titulo("Desarrollo", 1)
                self.secciones(self.spec["secciones"], 2)
            compromisos = self.spec.get("compromisos") or []
            if compromisos:
                self.titulo("Compromisos", 1)
                self.tabla({"tipo": "tabla", "titulo": "Compromisos adquiridos",
                            "fuente": "acuerdos de la reunión",
                            "columnas": [{"titulo": "Compromiso"}, {"titulo": "Responsable"},
                                         {"titulo": "Fecha límite", "tipo": "fecha", "ancho_cm": 4.0}],
                            "filas": [[c.get("compromiso", ""), c.get("responsable", ""), c.get("fecha", "")]
                                      for c in compromisos]})
            if m.get("proxima_reunion"):
                p = self.parrafo(None)
                p.add_run("Próxima reunión: ", style="Strong")
                self.texto(p, self.reg.fecha(m["proxima_reunion"]))
        else:
            if self._lleva_portada():
                self.portada()
            else:
                self._membrete()
                self.doc.add_paragraph(m.get("titulo", ""), style="Title")
                linea = " | ".join(x for x in (m.get("subtitulo"), m.get("periodo"),
                                                self.reg.fecha(m.get("fecha"))) if x)
                self.doc.add_paragraph(linea or self.cfg["etiqueta"], style="Subtitle")
                if m.get("destinatario") or m.get("autor"):
                    self._datos([("Para", m.get("destinatario")), ("De", self._persona(
                        {"nombre": m.get("autor"), "cargo": m.get("cargo")}))])
            if self._lleva_indice():
                self.indice(self._entradas_indice())
            self.bloques(self.spec.get("resumen"))
            self.bloques(self.spec.get("cuerpo"))
            self.secciones(self.spec.get("secciones"))
        self.firmas()
        self.control()
        self._limpiar_final()
        return self.doc

    def _entradas_indice(self):
        """Recorre las secciones en seco para conocer títulos y numeración antes de escribirlas."""
        entradas, cont = [], [0, 0, 0]

        def andar(lista, nivel):
            for sec in lista or []:
                if sec.get("titulo") and nivel <= 3:
                    numero = ""
                    if self.numerar:
                        cont[nivel - 1] += 1
                        for i in range(nivel, 3):
                            cont[i] = 0
                        numero = ".".join(str(n) for n in cont[:nivel]) + ("." if nivel == 1 else "")
                    entradas.append((nivel, numero, sec["titulo"]))
                andar(sec.get("subsecciones"), nivel + 1)

        andar(self.spec.get("secciones"), 1)
        return entradas

    def _limpiar_final(self):
        """Quita párrafos vacíos que hayan quedado al final del cuerpo."""
        cuerpo = self.doc.element.body
        while True:
            hijos = [e for e in cuerpo if e.tag != qn("w:sectPr")]
            if not hijos:
                break
            ultimo = hijos[-1]
            if ultimo.tag == qn("w:p") and not "".join(ultimo.itertext()).strip() \
                    and ultimo.find(".//" + qn("w:drawing")) is None and ultimo.find(".//" + qn("w:br")) is None:
                anterior = hijos[-2] if len(hijos) > 1 else None
                if anterior is not None and anterior.tag == qn("w:tbl"):
                    break  # Word exige un párrafo después de una tabla
                cuerpo.remove(ultimo)
            else:
                break


# --------------------------------------------------------------------------
# Números de página del índice
# --------------------------------------------------------------------------

def paginas_de_titulos(docx: Path, titulos) -> dict | None:
    """Convierte a PDF con LibreOffice y ubica en qué página cae cada título."""
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    pdftotext = shutil.which("pdftotext")
    if not soffice or not pdftotext:
        return None
    with tempfile.TemporaryDirectory(prefix="betty_") as tmp:
        tmp = Path(tmp)
        perfil = (tmp / "perfil").as_uri()
        try:
            subprocess.run([soffice, f"-env:UserInstallation={perfil}", "--headless", "--convert-to", "pdf",
                            "--outdir", str(tmp), str(docx)], check=True, capture_output=True, timeout=240)
            pdf = tmp / (docx.stem + ".pdf")
            salida = subprocess.run([pdftotext, "-layout", str(pdf), "-"], check=True,
                                    capture_output=True, timeout=120).stdout.decode("utf-8", "replace")
        except (subprocess.SubprocessError, OSError):
            return None
    limpiar = lambda s: re.sub(r"\s+", " ", s).strip()
    sin_numero = lambda s: re.sub(r"^\d+(\.\d+)*\.?\s+", "", s)
    paginas = [[sin_numero(limpiar(l)) for l in pag.splitlines() if l.strip()] for pag in salida.split("\f")]
    mapa, desde = {}, 0
    for nivel, _numero, texto in titulos:
        objetivo = limpiar(texto)
        for n in range(desde, len(paginas)):
            if any(l == objetivo or (len(l) >= 30 and objetivo.startswith(l)) for l in paginas[n]):
                mapa[(nivel, texto)] = n + 1
                desde = n
                break
    return mapa if len(mapa) == len(titulos) else (mapa or None)


# --------------------------------------------------------------------------
# Entrada
# --------------------------------------------------------------------------

def validar(spec: dict):
    if not isinstance(spec, dict):
        raise ErrorEspecificacion("la especificación debe ser un objeto JSON")
    tipo = spec.get("tipo")
    if tipo not in TIPOS:
        raise ErrorEspecificacion(f"'tipo' debe ser uno de: {', '.join(TIPOS)}")
    meta = spec.get("metadatos") or {}
    if tipo == "memorando":
        faltan = [k for k in ("para", "de", "asunto", "fecha") if not meta.get(k)]
    elif tipo == "acta":
        faltan = [k for k in ("titulo", "fecha") if not meta.get(k)]
    else:
        faltan = [k for k in ("titulo",) if not meta.get(k)]
    if faltan:
        raise ErrorEspecificacion(f"faltan metadatos obligatorios para {tipo}: {', '.join(faltan)}")
    if not (spec.get("secciones") or spec.get("cuerpo")):
        raise ErrorEspecificacion("el documento no tiene contenido: falta 'secciones' o 'cuerpo'")


def generar(spec: dict, marca: dict, salida: Path, base_spec: Path, base_marca: Path,
            plantilla: Path | None = None, paginar_indice: bool = True) -> list[str]:
    validar(spec)
    marca = fusionar(MARCA_BASE, marca)
    c = Constructor(spec, marca, base_spec, base_marca, plantilla)
    doc = c.construir()
    salida.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(salida))
    avisos = list(c.avisos)
    if c._lleva_indice() and c.cfg["indice"] is not False or (c._lleva_indice() and c.opc.get("indice")):
        paginas = paginas_de_titulos(salida, c._entradas_indice()) if paginar_indice else None
        if paginas:
            c2 = Constructor(spec, marca, base_spec, base_marca, plantilla, paginas=paginas)
            c2.construir().save(str(salida))
        else:
            avisos.append("el índice quedó sin números de página: ábralo en Word y actualice el campo "
                          "(clic derecho sobre el índice, Actualizar campo)")
    return avisos


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="Genera un .docx administrativo desde una especificación JSON.")
    ap.add_argument("especificacion", type=Path, help="archivo JSON con el contenido del documento")
    ap.add_argument("--marca", type=Path, help="JSON de identidad (colores, tipografía, márgenes, regional)")
    ap.add_argument("--plantilla", type=Path, help="plantilla .docx del usuario; se usan sus estilos, encabezado y pie")
    ap.add_argument("-o", "--salida", type=Path, help="ruta del .docx de salida")
    ap.add_argument("--sin-paginar-indice", action="store_true",
                    help="no calcular con LibreOffice los números de página del índice")
    args = ap.parse_args(argv)
    try:
        spec = json.loads(args.especificacion.read_text(encoding="utf-8"))
        marca, base_marca = {}, Path.cwd()
        if args.marca:
            marca = json.loads(args.marca.read_text(encoding="utf-8"))
            base_marca = args.marca.resolve().parent
        if args.plantilla and not args.plantilla.is_file():
            raise ErrorEspecificacion(f"no existe la plantilla {args.plantilla}")
        salida = args.salida or args.especificacion.with_suffix(".docx")
        avisos = generar(spec, marca, salida, args.especificacion.resolve().parent, base_marca,
                         args.plantilla, not args.sin_paginar_indice)
    except (ErrorEspecificacion, json.JSONDecodeError, OSError) as e:
        print(f"Error: {e}", file=sys.stderr)
        return 2
    for aviso in dict.fromkeys(avisos):
        print(f"Aviso: {aviso}", file=sys.stderr)
    print(f"Documento generado: {salida}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
