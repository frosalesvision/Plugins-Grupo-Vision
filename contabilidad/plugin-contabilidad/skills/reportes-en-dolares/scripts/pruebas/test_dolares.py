# -*- coding: utf-8 -*-
"""Pruebas del paso a dólares con reportes INVENTADOS (nunca datos reales en el repo).

Correr:  python contabilidad/plugin-contabilidad/skills/reportes-en-dolares/scripts/pruebas/test_dolares.py
No usan internet: el tipo de cambio va con --tc o se prueban solo los lectores de la respuesta.
"""
import datetime as dt
import hashlib
import pathlib
import re
import subprocess
import sys
import tempfile
import unittest

import openpyxl
from openpyxl.styles import Font

AQUI = pathlib.Path(__file__).resolve().parent
sys.path.insert(0, str(AQUI.parent))

import convertir_a_dolares as cd  # noqa: E402
import tipo_cambio  # noqa: E402

SCRIPT = AQUI.parent / "convertir_a_dolares.py"
TC = 500.0


def reporte_cxc(ruta):
    """Como el de cuentas por cobrar: corte en la misma fila, una columna de saldo y columnas que no son montos."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Cuentas por cobrar detalle"
    ws["G2"] = "Cuentas Por Cobrar Historico - Detallado"
    ws["G2"].font = Font(size=14, bold=True)
    ws.merge_cells("G2:M2")
    ws["H4"] = "EMPRESA\\usuario"
    ws["H6"] = dt.datetime(2026, 12, 4, 9, 30)  # fecha de impresión: no es la de corte
    ws["H9"] = "Fecha de corte :"
    ws.merge_cells("H9:J9")
    ws["L9"] = dt.datetime(2026, 11, 30)
    for col, enc in zip("BCDIJKL", ["Clase", "IdCliente", "Documento", "Fecha", "Saldo", "Días vencidos",
                                    "% del total"]):
        ws[f"{col}14"] = enc
    filas = [("01", "0001", "FAC-1", "01-11-2026", 1000000.0, 29, 0.4),
             ("01", "0002", "FAC-2", "05-10-2026", -250000.5, 56, -0.1),
             ("02", "0003", "FAC-3", "07-09-2026", 1750000.25, 84, 0.7)]
    for i, (cl, idc, doc, fe, saldo, dias, pct) in enumerate(filas, start=15):
        ws[f"B{i}"], ws[f"C{i}"], ws[f"D{i}"], ws[f"I{i}"] = cl, idc, doc, fe
        ws[f"J{i}"], ws[f"K{i}"], ws[f"L{i}"] = saldo, dias, pct
        ws[f"J{i}"].number_format = "#,##0.00;\\(#,##0.00\\)"
    ws["B18"] = "Total"
    ws["J18"] = "=SUM(J15:J17)"
    ws.print_title_rows = "1:10"
    ws.freeze_panes = "A11"
    wb.save(ruta)


def reporte_cxp(ruta):
    """Como el de cuentas por pagar: etiqueta de corte y fecha en filas distintas, columnas de antigüedad."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Ctas por pagar con antiguedad"
    ws["M2"] = "Cuentas Por Pagar Historico Con Antiguedades"
    ws["M2"].font = Font(size=16, bold=True)
    ws["N12"] = dt.datetime(2026, 11, 30)
    ws.merge_cells("N12:P13")
    ws["I13"] = "Fecha de corte:"
    ws.merge_cells("I13:K13")
    for col, enc in zip("BCDGJKOV", ["Id. Clase", "Id. Prov", "Tipo Doc", "Doc Num", "Corriente", "31 a 60 días",
                                     "61 a 90 días", "Total"]):
        ws[f"{col}15"] = enc
    ws["D16"], ws["G16"], ws["J16"], ws["K16"], ws["O16"], ws["V16"] = "Factura", "123", 1000.0, 2000.0, 0, 3000.0
    ws["D17"], ws["G17"], ws["J17"], ws["K17"], ws["O17"], ws["V17"] = "Nota", "124", -500.0, 0, 750.0, ""
    ws["B18"], ws["J18"], ws["K18"], ws["O18"], ws["V18"] = "Total", 500.0, 2000.0, 750.0, 3250.0
    wb.save(ruta)


def resultado(f, ruta_orig, celda):
    """Calcula una fórmula ='hoja'!X/$Y$n como lo haría Excel, para revisar sin abrir Excel."""
    wb = openpyxl.load_workbook(f)
    usd = wb.worksheets[0]
    m = re.fullmatch(r"='(.+)'!([A-Z]+\d+)/\$([A-Z]+)\$(\d+)", usd[celda].value)
    hoja, ref, ctc, ftc = m.groups()
    origen = wb[hoja.replace("''", "'")][ref].value
    return origen / usd[f"{ctc}{ftc}"].value


def sha(ruta):
    return hashlib.sha256(pathlib.Path(ruta).read_bytes()).hexdigest()


class PasoADolares(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = pathlib.Path(self.tmp.name)
        self.cxc = self.dir / "REPORTE CXC NOV.xlsx"
        self.cxp = self.dir / "REPORTE CXP NOV.xlsx"
        reporte_cxc(self.cxc)
        reporte_cxp(self.cxp)

    def tearDown(self):
        self.tmp.cleanup()

    def test_cxc_convierte_solo_montos(self):
        antes = sha(self.cxc)
        salida, plan, lugar = cd.convertir(self.cxc, TC, dt.date(2026, 11, 30))
        self.assertEqual(sha(self.cxc), antes, "el reporte de entrada no se toca")
        self.assertEqual(salida.name, "REPORTE_CXC_NOV_USD.xlsx")
        wb = openpyxl.load_workbook(salida)
        self.assertEqual(wb.sheetnames, ["Cuentas por cobrar detalle USD", "Cuentas por cobrar detalle"])
        usd, crc = wb.worksheets
        self.assertEqual(wb.active.title, usd.title)
        self.assertEqual([ws.views.sheetView[0].tabSelected for ws in wb.worksheets], [True, False])
        self.assertTrue(wb.calculation.fullCalcOnLoad)
        # el tipo de cambio va debajo de la fecha de corte, con la misma forma
        self.assertEqual((lugar["fila"], cd.celda_tipo_cambio(lugar)), (10, "L10"))
        self.assertEqual(usd["H10"].value, "T.C. venta BCCR 30/11/2026:")
        self.assertIn("H10:J10", [str(r) for r in usd.merged_cells.ranges])
        self.assertEqual(usd["L10"].value, TC)
        self.assertEqual(usd["B10"].value, cd.TEXTO_MONTOS)
        self.assertEqual(usd["G2"].value, "Cuentas Por Cobrar Historico - Detallado (US$)")
        # montos (incluido el total con fórmula) -> fórmula a la hoja en colones
        for fila in range(15, 19):
            self.assertEqual(usd[f"J{fila}"].value, f"='Cuentas por cobrar detalle'!J{fila}/$L$10")
            self.assertEqual(usd[f"J{fila}"].number_format, cd.FORMATO_PARENTESIS)
        self.assertAlmostEqual(resultado(salida, self.cxc, "J16"), -250000.5 / TC)
        # días, porcentajes, códigos y textos: igual que en colones
        self.assertEqual((usd["K15"].value, usd["L16"].value, usd["C15"].value), (29, -0.1, "0001"))
        self.assertEqual([c.letra for c in plan.columnas], ["J"])
        self.assertEqual({c.letra: c.razon for c in plan.excluidas},
                         {"K": "son días, no un monto", "L": "es un porcentaje"})
        # la hoja en colones queda como estaba
        self.assertEqual(crc["J16"].value, -250000.5)
        self.assertEqual(crc["J18"].value, "=SUM(J15:J17)")
        self.assertEqual(crc["G2"].value, "Cuentas Por Cobrar Historico - Detallado")
        self.assertIsNone(crc["L10"].value)
        # vista y títulos de impresión copiados
        self.assertEqual(usd.freeze_panes, "A11")
        self.assertEqual(usd.print_title_rows, "$1:$10")

    def test_cxp_corte_en_dos_filas(self):
        salida, plan, lugar = cd.convertir(self.cxp, TC, dt.date(2026, 12, 4))
        self.assertEqual(plan.fecha_corte, dt.date(2026, 11, 30))
        self.assertEqual([c.letra for c in plan.columnas], ["J", "K", "O", "V"])  # "31 a 60 días" sí es monto
        usd = openpyxl.load_workbook(salida).worksheets[0]
        self.assertEqual((usd["I14"].value, usd["N14"].value), ("T.C. venta BCCR 04/12/2026:", TC))
        rangos = [str(r) for r in usd.merged_cells.ranges]
        self.assertIn("I14:K14", rangos)
        self.assertIn("N14:P14", rangos)
        self.assertIn(usd["V17"].value, (None, ""))  # celda con texto vacío: se deja (vacía)
        self.assertEqual(usd["G16"].value, "123")
        self.assertEqual(usd["V18"].value, "='Ctas por pagar con antiguedad'!V18/$N$14")
        self.assertEqual(usd["J17"].number_format, cd.FORMATO_MENOS)
        self.assertAlmostEqual(resultado(salida, self.cxp, "V18"), 3250.0 / TC)

    def test_nunca_pisa(self):
        a, _, _ = cd.convertir(self.cxc, TC, dt.date(2026, 11, 30))
        b, _, _ = cd.convertir(self.cxc, TC, dt.date(2026, 11, 30))
        self.assertEqual((a.name, b.name), ("REPORTE_CXC_NOV_USD.xlsx", "REPORTE_CXC_NOV_USD_V2.xlsx"))

    def test_rechaza_archivo_ya_convertido(self):
        a, _, _ = cd.convertir(self.cxc, TC, dt.date(2026, 11, 30))
        with self.assertRaisesRegex(cd.ErrorReporte, "ya tiene una hoja en dólares"):
            cd.analizar(a)

    def test_sin_montos(self):
        wb = openpyxl.Workbook()
        wb.active["B2"] = "Solo texto"
        ruta = self.dir / "vacio.xlsx"
        wb.save(ruta)
        with self.assertRaises(cd.ErrorReporte):
            cd.analizar(ruta)

    def test_excluir_y_solo(self):
        plan = cd.analizar(self.cxp, excluir=["V"])
        self.assertEqual([c.letra for c in plan.columnas], ["J", "K", "O"])
        plan = cd.analizar(self.cxc, solo=["J", "K"])
        self.assertEqual([c.letra for c in plan.columnas], ["J", "K"])

    def test_encabezados(self):
        convertir = ["Saldo", "Corriente", "31 a 60 días", "Mas de 361 días", "Total", "Monto ₡", "Saldo colones"]
        no = ["IdCliente", "Id. Clase", "Documento", "No. Factura", "% del total", "Cantidad", "Días vencidos",
              "Tipo de cambio", "Monto US$", "Saldo dólares", "Número"]
        self.assertEqual([h for h in convertir if cd.razon_excluir(h)], [])
        self.assertEqual([h for h in no if not cd.razon_excluir(h)], [])

    def test_cli_vista_previa_no_escribe(self):
        r = subprocess.run([sys.executable, "-I", str(SCRIPT), str(self.cxc), str(self.cxp), "--tc", "447,41",
                            "--fecha", "corte", "--vista-previa"], capture_output=True, text=True, encoding="utf-8")
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertIn("447,41 = venta BCCR del 30/11/2026", r.stdout)
        self.assertIn("J  Saldo", r.stdout)
        self.assertEqual(sorted(p.name for p in self.dir.iterdir()), ["REPORTE CXC NOV.xlsx", "REPORTE CXP NOV.xlsx"])

    def test_cli_escribe_en_salida(self):
        out = self.dir / "dolares"
        r = subprocess.run([sys.executable, "-I", str(SCRIPT), str(self.cxc), "--tc", "500", "--fecha",
                            "2026-11-30", "--salida", str(out)], capture_output=True, text=True, encoding="utf-8")
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertTrue((out / "REPORTE_CXC_NOV_USD.xlsx").exists())

    def test_cli_errores(self):
        r = subprocess.run([sys.executable, "-I", str(SCRIPT), str(self.cxc), "--tc", "4.4741"],
                           capture_output=True, text=True, encoding="utf-8")
        self.assertEqual(r.returncode, 1)
        self.assertIn("no parece de colones por dólar", r.stderr)
        r = subprocess.run([sys.executable, "-I", str(SCRIPT), str(self.dir / "no-existe.xlsx"), "--tc", "500"],
                           capture_output=True, text=True, encoding="utf-8")
        self.assertEqual(r.returncode, 1)

    def test_leer_tc(self):
        self.assertEqual([cd.leer_tc(x) for x in ("447.41", "447,41", "1.447,41", "1,447.41")],
                         [447.41, 447.41, 1447.41, 1447.41])

    def test_montos_en_pantalla(self):
        self.assertEqual(cd.montos(-26270289.2, "₡"), "-₡26.270.289,20")


class TipoDeCambio(unittest.TestCase):
    def test_respuesta_de_hoy(self):
        datos = {"venta": {"fecha": "2026-12-04 00:00:00", "valor": 444.44},
                 "compra": {"fecha": "2026-12-04 00:00:00", "valor": 439.27}}
        self.assertEqual(tipo_cambio.leer_hoy(datos), (444.44, dt.date(2026, 12, 4)))
        self.assertEqual(tipo_cambio.leer_hoy(datos, "compra")[0], 439.27)

    def test_respuesta_historica(self):
        datos = [{"fecha": "2026-11-29", "venta": 448.0, "compra": 442.0},
                 {"fecha": "2026-11-30", "venta": 447.41, "compra": 441.9}]
        self.assertEqual(tipo_cambio.leer_historico(datos, dt.date(2026, 11, 30)), (447.41, dt.date(2026, 11, 30)))
        with self.assertRaises(tipo_cambio.SinTipoDeCambio):
            tipo_cambio.leer_historico(datos, dt.date(2026, 11, 28))


if __name__ == "__main__":
    unittest.main(verbosity=1)
