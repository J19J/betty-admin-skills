#!/usr/bin/env python3
"""Pruebas de cotejar_cifras.py. Ejecutar con: python test_cotejar_cifras.py

Solo biblioteca estándar. Las pruebas con .xlsx se omiten si falta openpyxl.
"""

import sys
import tempfile
import unittest
import zipfile
from decimal import Decimal as D
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import cotejar_cifras as cc

try:
    import openpyxl
except ImportError:
    openpyxl = None


def valores(texto, formato="auto", entregable=True):
    cifras = cc.extraer_cifras(cc.Fragmento("x", texto), formato, "auto",
                               {"es": 0, "en": 0}, entregable, [])
    return [(c.tipo, [v for v, _, _ in c.candidatos] or c.claves) for c in cifras]


class Interpretar(unittest.TestCase):
    def uno(self, crudo, formato="auto"):
        cands, evid, amb = cc.interpretar_numero(crudo, formato)
        return [v for v, _ in cands], evid, amb

    def test_dos_separadores(self):
        self.assertEqual(self.uno("1.234,5"), ([D("1234.5")], "es", False))
        self.assertEqual(self.uno("1,234.5"), ([D("1234.5")], "en", False))
        self.assertEqual(self.uno("12.345.678,90"), ([D("12345678.90")], "es", False))
        self.assertEqual(self.uno("12,345,678.90"), ([D("12345678.90")], "en", False))

    def test_varios_grupos(self):
        self.assertEqual(self.uno("1.234.567"), ([D(1234567)], "es", False))
        self.assertEqual(self.uno("1,234,567"), ([D(1234567)], "en", False))

    def test_un_separador_dudoso(self):
        self.assertEqual(self.uno("1.234"), ([D(1234), D("1.234")], None, True))
        self.assertEqual(self.uno("1,234"), ([D(1234), D("1.234")], None, True))
        self.assertEqual(self.uno("1.234", "es")[0], [D(1234)])
        self.assertEqual(self.uno("1.234", "en")[0], [D("1.234")])
        self.assertEqual(self.uno("1,234", "es")[0], [D("1.234")])
        self.assertEqual(self.uno("1,234", "en")[0], [D(1234)])

    def test_un_separador_claro(self):
        self.assertEqual(self.uno("12,5"), ([D("12.5")], "es", False))
        self.assertEqual(self.uno("12.5"), ([D("12.5")], "en", False))
        self.assertEqual(self.uno("0,125"), ([D("0.125")], "es", False))
        self.assertEqual(self.uno("0.125"), ([D("0.125")], "en", False))
        self.assertEqual(self.uno("1234.567"), ([D("1234.567")], "en", False))
        self.assertEqual(self.uno("1234,5678"), ([D("1234.5678")], "es", False))

    def test_espacios_y_apostrofos(self):
        for crudo in ("1 234 567,5", "1\u00a0234\u00a0567,5", "1\u202f234\u202f567,5", "1\u2009234\u2009567,5"):
            self.assertEqual(self.uno(crudo)[0], [D("1234567.5")], crudo)
        self.assertEqual(self.uno("1'234.50")[0], [D("1234.50")])
        self.assertEqual(self.uno("1 234,567")[0], [D("1234.567")])
        self.assertEqual(self.uno("12 500")[0], [D(12500)])

    def test_ilegible(self):
        self.assertEqual(self.uno("1.234.56")[0], [])


class Extraer(unittest.TestCase):
    def test_montos_y_porcentajes(self):
        self.assertEqual(valores("Costo: $ 1.250.000 y US$1,250.50"),
                         [("monto", [D(1250000)]), ("monto", [D("1250.50")])])
        self.assertEqual(valores("subió 12,5 % y luego 12.5% y 15 por ciento"),
                         [("porcentaje", [D("12.5")]), ("porcentaje", [D("12.5")]), ("porcentaje", [D(15)])])
        self.assertEqual(valores("pagó 3.400 pesos y 20 EUR")[0][0], "monto")
        self.assertEqual(valores("pagó 3.400 pesos y 20 EUR")[1][0], "monto")

    def test_escalas(self):
        self.assertEqual(valores("ventas de 1,2 millones")[0][1], [D(1200000), D("1.2")])
        self.assertEqual(valores("deuda de 3 mil millones")[0][1], [D(3) * 10 ** 9, D(3)])
        self.assertEqual(valores("unos 120k usuarios")[0][1], [D(120000), D(120)])
        self.assertEqual(valores("COP 5 M")[0][1], [D(5000000), D(5000), D(5)])
        self.assertEqual(valores("2 billones")[0][1], [D(2) * 10 ** 12, D(2)])

    def test_no_son_cifras(self):
        self.assertEqual(valores("En el T3 y el Q4, formato A4, artículo 1.º y 2.ª sesión"), [])
        self.assertEqual(valores("ver https://ejemplo.org/a/2025/123 o ana99@ejemplo.org"), [])
        self.assertEqual(valores("versión 1.2.3 del sistema"), [])
        self.assertEqual(valores("1. Primer punto"), [])
        self.assertEqual(valores("## 3.2 Resultados"), [])
        self.assertEqual(valores("12) Segundo punto con 40 casos"), [("numero", [D(40)])])
        self.assertEqual(valores("falta [DATO PENDIENTE: ventas de 2025]"), [])

    def test_numeracion_solo_en_entregable(self):
        self.assertEqual(valores("1. Primer punto", entregable=False), [("numero", [D(1)])])

    def test_fechas(self):
        self.assertEqual(valores("el 2026-03-15"), [("fecha", ["2026-03-15"])])
        self.assertEqual(valores("el 15/03/2026"), [("fecha", ["2026-03-15"])])
        self.assertEqual(valores("el 15.03.2026 y el 15-03-2026"),
                         [("fecha", ["2026-03-15"]), ("fecha", ["2026-03-15"])])
        self.assertEqual(valores("el 03/04/2026"), [("fecha", ["2026-04-03", "2026-03-04"])])
        self.assertEqual(valores("el 15/03/26"), [("fecha", ["2026-03-15"])])
        self.assertEqual(valores("el 15 de marzo de 2026"), [("fecha", ["2026-03-15"])])
        self.assertEqual(valores("el 1.º de Setiembre del 2026"), [("fecha", ["2026-09-01"])])
        self.assertEqual(valores("el 15 de marzo"), [("fecha_parcial", ["--03-15"])])
        self.assertEqual(valores("en marzo de 2026 y abril 2026"),
                         [("mes_anio", ["2026-03"]), ("mes_anio", ["2026-04"])])
        self.assertEqual(valores("a las 9:05 y a las 18:30"), [("hora", ["09:05"]), ("hora", ["18:30"])])
        self.assertEqual(valores("el 31/02/2026")[0][0], "numero")  # fecha imposible

    def test_rangos_y_puntuacion(self):
        self.assertEqual(valores("entre 10-12 personas."), [("numero", [D(10)]), ("numero", [D(12)])])
        self.assertEqual(valores("Total: 12.500.", "es"), [("numero", [D(12500)])])
        self.assertEqual(valores("(1.234,50)"), [("numero", [D("1234.50")])])
        self.assertEqual(valores("en 2025 120 unidades"), [("numero", [D(2025)]), ("numero", [D(120)])])


class Cotejo(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def archivo(self, nombre, texto):
        p = self.dir / nombre
        p.write_text(texto, encoding="utf-8")
        return p

    def faltantes(self, r):
        return [h["cifra"] for h in r["sin_coincidencia"]]

    def test_formatos_cruzados(self):
        e = self.archivo("e.md", "Ventas de 1.234,5 y costo de 12.345.678,90. Margen 12,5 %.\n")
        f = self.archivo("f.csv", "concepto,valor\nventas,1234.5\ncosto,\"12,345,678.90\"\nmargen,0.125\n")
        r = cc.cotejar(e, [f])
        self.assertEqual(r["entregable"]["formato"], "es")
        self.assertEqual(r["fuentes"][0]["formato"], "en")
        self.assertEqual(self.faltantes(r), [])
        self.assertEqual(r["resumen"]["coinciden"], 3)

    def test_cifra_alterada_y_fecha_alterada(self):
        e = self.archivo("e.md", "Se vendieron 1.243 unidades el 16 de marzo de 2026.\n")
        f = self.archivo("f.txt", "Unidades: 1.234,00\nFecha: 15/03/2026\n")
        r = cc.cotejar(e, [f])
        self.assertEqual(self.faltantes(r), ["1.243", "16 de marzo de 2026"])
        self.assertEqual(r["sin_coincidencia"][1]["fecha_cercana_en_fuentes"], "2026-03-15")

    def test_redondeo_y_escala(self):
        e = self.archivo("e.md", "Ingresos de 1,2 millones; ticket medio de 45,7; cumplimiento del 88 %.\n")
        f = self.archivo("f.csv", "a;b;c\n1.234.500;45,68;87,6\n")
        r = cc.cotejar(e, [f])
        self.assertEqual(self.faltantes(r), [])
        self.assertEqual([h["cifra"] for h in r["coinciden_por_redondeo"]],
                         ["1,2 millones", "45,7", "88 %"])
        self.assertEqual(r["coinciden_por_redondeo"][0]["valor_fuente"], "1.234.500")

    def test_redondeo_mal_hecho_no_coincide(self):
        e = self.archivo("e.md", "Ingresos de 1,3 millones y ticket de 45,6.\n")
        f = self.archivo("f.csv", "a;b\n1.234.500;45,68\n")
        self.assertEqual(self.faltantes(cc.cotejar(e, [f], con_calculos=False)), ["1,3 millones", "45,6"])

    def test_calculo_legitimo_se_lista_con_pista(self):
        e = self.archivo("e.md", "Total de 600, un 25,0 % más que antes.\n")
        f = self.archivo("f.csv", "mes;monto;previo\nene;100;80\nfeb;200;160\nmar;300;240\n")
        r = cc.cotejar(e, [f])
        self.assertEqual(self.faltantes(r), ["600", "25,0 %"])
        self.assertTrue(any("suma de la columna «monto»" in p for p in r["sin_coincidencia"][0]["posibles_calculos"]))
        self.assertTrue(any("alza de" in p for p in r["sin_coincidencia"][1]["posibles_calculos"]))

    def test_numero_dudoso_sin_indicios(self):
        e = self.archivo("e.md", "Fueron 1.234 casos.\n")
        r = cc.cotejar(e, [self.archivo("f.txt", "casos: 1234\n")])
        self.assertEqual(self.faltantes(r), [])
        r = cc.cotejar(e, [self.archivo("g.txt", "casos: 1.234 (promedio 1.5)\n")])  # fuente en: 1,234
        self.assertEqual(self.faltantes(r), [])
        r = cc.cotejar(e, [self.archivo("g.txt", "casos: 1.234 (promedio 1.5)\n")], formato_entregable="es")
        self.assertEqual(self.faltantes(r), ["1.234"])

    def test_formatos_mezclados_avisa(self):
        e = self.archivo("e.md", "Sube 12,5 % y baja 3.75 %.\n")
        r = cc.cotejar(e, [self.archivo("f.txt", "12.5 3.75\n")])
        self.assertTrue(any("mezcla formatos" in a for a in r["avisos"]))

    def test_marcadores(self):
        e = self.archivo("e.md", "Meta: [DATO PENDIENTE: meta 2027]. Firma: [COMPLETAR]. Tel: XXXX.\n[dato pendiente]\n")
        r = cc.cotejar(e, [self.archivo("f.txt", "nada 1\n")])
        self.assertEqual(r["resumen"]["marcadores_pendientes"], 2)
        self.assertEqual(r["resumen"]["otros_marcadores"], 2)
        self.assertEqual(self.faltantes(r), [])

    def test_anio_de_fecha_y_fecha_parcial(self):
        e = self.archivo("e.md", "En 2026, el 15 de marzo, y también en marzo de 2026.\n")
        r = cc.cotejar(e, [self.archivo("f.txt", "corte 2026-03-15\n")])
        self.assertEqual(self.faltantes(r), [])

    def test_union_por_espacio_dudosa(self):
        e = self.archivo("e.md", "Según la tabla 3 250 unidades quedaron fuera.\n")
        r = cc.cotejar(e, [self.archivo("f.txt", "tabla 3\nunidades: 250\n")])
        self.assertEqual(self.faltantes(r), [])
        r = cc.cotejar(e, [self.archivo("g.txt", "unidades: 3250\n")])
        self.assertEqual(self.faltantes(r), [])

    def test_ignorar_enteros(self):
        e = self.archivo("e.md", "Hay 3 sedes y 47 personas.\n")
        f = self.archivo("f.txt", "sin datos 99\n")
        self.assertEqual(self.faltantes(cc.cotejar(e, [f], con_calculos=False)), ["3", "47"])
        self.assertEqual(self.faltantes(cc.cotejar(e, [f], ignorar_enteros_hasta=9, con_calculos=False)), ["47"])

    def test_docx_a_mano(self):
        ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
        cuerpo = (
            f'<w:document {ns}><w:body>'
            '<w:p><w:r><w:t>Ventas de 1.2</w:t></w:r><w:r><w:t>34,5 en total</w:t></w:r></w:p>'
            '<w:p><w:del><w:r><w:delText>Antes decía 999</w:delText></w:r></w:del>'
            '<w:r><w:t>Ahora dice 777</w:t></w:r></w:p>'
            '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Norte</w:t></w:r></w:p></w:tc>'
            '<w:tc><w:p><w:r><w:t>45,7 %</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
            '</w:body></w:document>'
        )
        pie = f'<w:ftr {ns}><w:p><w:r><w:t>Actualizado el 15/03/2026</w:t></w:r></w:p></w:ftr>'
        p = self.dir / "e.docx"
        with zipfile.ZipFile(p, "w") as z:
            z.writestr("word/document.xml", cuerpo)
            z.writestr("word/footer1.xml", pie)
        r = cc.cotejar(p, [self.archivo("f.txt", "1234.5\n")], con_calculos=False)
        self.assertEqual(self.faltantes(r), ["777", "45,7 %", "15/03/2026"])
        self.assertEqual(r["sin_coincidencia"][2]["ubicacion"], "pie de página, párrafo 1")
        self.assertEqual(r["resumen"]["coinciden"], 1)

    @unittest.skipUnless(openpyxl, "openpyxl no está instalado")
    def test_xlsx(self):
        from datetime import datetime
        libro = openpyxl.Workbook()
        h = libro.active
        h.title = "Datos"
        h.append(["mes", "ventas", "margen", "cierre"])
        h.append(["enero", 1234.5, 0.125, datetime(2026, 1, 31)])
        h.append(["febrero", 2000, 0.2, datetime(2026, 2, 28)])
        h["C2"].number_format = "0.0%"
        h["C3"].number_format = "0.0%"
        h["B5"] = "=SUM(B2:B3)"   # sin valor guardado: openpyxl no calcula
        h["A6"] = "Nota: tope de 1.500,75 por pedido"
        p = self.dir / "f.xlsx"
        libro.save(p)
        e = self.archivo("e.md", "Enero: 1.234,5 con margen de 12,5 %. Cierre el 31 de enero de 2026. "
                                 "Tope de 1.500,75. Total 3.234,5. Febrero: 20 % y 2.100.\n")
        r = cc.cotejar(e, [p])
        self.assertEqual(self.faltantes(r), ["3.234,5", "2.100"])
        self.assertTrue(any("suma de la columna «ventas»" in x for x in r["sin_coincidencia"][0]["posibles_calculos"]))
        self.assertTrue(any("fórmula" in a for a in r["avisos"]))

    def test_ejemplo_del_repositorio(self):
        ej = Path(__file__).resolve().parent.parent / "ejemplos"
        r = cc.cotejar(ej / "informe_t3.md", cc._expandir([ej / "fuentes"]))
        self.assertEqual(cc.informe_texto(r) + "\n", (ej / "salida_esperada.txt").read_text(encoding="utf-8"))
        self.assertIn("597.850", self.faltantes(r))   # cifra alterada 1
        self.assertIn("68.420", self.faltantes(r))    # cifra alterada 2

    def test_cli_codigos_de_salida(self):
        import contextlib
        import io
        e = self.archivo("e.md", "Fueron 40 casos.\n")
        bien = self.archivo("f.txt", "casos 40\n")
        mal = self.archivo("g.txt", "casos 41\n")
        with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
            self.assertEqual(cc.main([str(e), str(bien)]), 0)
            self.assertEqual(cc.main([str(e), str(mal)]), 1)
            self.assertEqual(cc.main([str(e), str(self.dir / "no_existe.txt")]), 2)
            self.assertEqual(cc.main([str(e), str(e)]), 2)


if __name__ == "__main__":
    unittest.main()
