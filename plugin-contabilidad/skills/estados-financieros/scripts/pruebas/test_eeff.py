# -*- coding: utf-8 -*-
"""Pruebas del núcleo con una empresa INVENTADA (nunca datos reales en el repo).

Correr:  python plugin-contabilidad/skills/estados-financieros/scripts/pruebas/test_eeff.py
"""
import copy
import json
import pathlib
import subprocess
import sys
import tempfile
import unittest

import openpyxl

sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent.parent))

from eeff.balanza import balanza_vacia, leer_balanza  # noqa: E402
from eeff.calculo import calcular  # noqa: E402
from eeff.comparativo import guardar_json, leer_json  # noqa: E402
from eeff.excel import escribir_excel  # noqa: E402
from eeff.perfil import ErrorPerfil, validar_perfil  # noqa: E402
from eeff.proponer import completar_y_validar, proponer  # noqa: E402

DESC = {
    "01": "ACTIVO", "01-01": "ACTIVO CORRIENTE", "01-01-01": "EFECTIVO", "01-01-04": "INVERSIONES",
    "01-01-07": "CUENTAS POR COBRAR", "01-02": "ACTIVO NO CORRIENTE", "01-02-01": "PROPIEDAD PLANTA Y EQUIPO",
    "01-02-01-001": "EQUIPO", "01-02-01-001-001": "VALOR ORIGINAL EQUIPO",
    "01-02-01-001-003": "DEPRECIACION ACUMULADA EQUIPO",
    "02": "PASIVO", "02-01": "PASIVO CORRIENTE", "02-01-01": "CUENTAS POR PAGAR",
    "03": "PATRIMONIO", "03-01": "PATRIMONIO", "03-01-01": "CAPITAL SOCIAL", "03-01-16": "RESULTADOS ACUMULADOS",
    "04": "INGRESOS", "06": "GASTOS", "06-01": "GASTO POR DEPRECIACION",
}
# Saldos con signo de balanza (deudor +, acreedor -). Las cuentas de agrupación se suman solas.
HOJAS = {"01-01-01", "01-01-04", "01-01-07", "01-02-01-001-001", "01-02-01-001-003", "02-01-01",
         "03-01-01", "03-01-16", "04", "06-01"}
ANTERIOR = {"01-01-01": 1000, "01-01-07": 500, "01-02-01-001-001": 800, "01-02-01-001-003": -200,
            "02-01-01": -300, "03-01-01": -1000, "03-01-16": -400, "04": -900, "06-01": 500}
HACE_DOS = {"01-01-01": 500, "01-01-07": 400, "01-02-01-001-001": 800, "01-02-01-001-003": -100,
            "02-01-01": -200, "03-01-01": -1000, "03-01-16": -100, "04": -800, "06-01": 500}
ACTUAL = {"01-01-01": 1200, "01-01-07": 700, "01-02-01-001-001": 1000, "01-02-01-001-003": -350,
          "02-01-01": -250, "03-01-01": -1000, "03-01-16": -800, "04": -1200, "06-01": 700}

PERFIL = {
    "id": "ejemplo",
    "empresa": {"nombre": "Empresa Ejemplo S.A.", "subtitulo": ""},
    "clases": {"activo": "01", "pasivo": "02", "patrimonio": "03", "resultados": ["04", "06"]},
    "efectivo": ["01-01-01"],
    "depreciacion": {"dentro_de": ["01-02-01"], "descripcion_contiene": "depreciacion acumulada", "gasto": ["06-01"]},
    "lineas": [
        {"id": "resultado", "etiqueta": "Resultado", "tipo": "resultado"},
        {"id": "depreciacion", "etiqueta": "Depreciaciones", "tipo": "depreciacion"},
        {"id": "ajuste", "etiqueta": "Otros movimientos de patrimonio", "tipo": "patrimonio"},
        {"id": "aportes", "etiqueta": "Aportes", "tipo": "patrimonio"},
        {"id": "cxc", "etiqueta": "Cuentas por cobrar", "cuentas": ["01-01-07"]},
        {"id": "ppe", "etiqueta": "Propiedad, planta y equipo", "tipo": "activo_depreciable", "cuentas": ["01-02-01"]},
        {"id": "cxp", "etiqueta": "Cuentas por pagar", "cuentas": ["02-01-01"]},
    ],
    "patrimonio": {
        "hoja": "Patrimonio", "titulo": "Cambios en el patrimonio", "subtitulo": "",
        "componentes": [
            {"id": "capital", "etiqueta": "Capital", "cuentas": ["03-01-01"], "otros_en": "aportes"},
            {"id": "acumulados", "etiqueta": "Acumulados", "cuentas": ["03-01-16"], "otros_en": "ajuste",
             "recibe_traslado": True},
        ],
        "etiqueta_resultado": "Resultado",
        "filas": {"inicial": "Saldo al {fecha_anterior}", "traslado": "Traslado", "resultado": "Resultado",
                  "final": "Saldo al {fecha}"},
        "filas_otros": [{"id": "aportes", "etiqueta": "Aportes"}, {"id": "ajuste", "etiqueta": "Otros"}],
        "orden_filas": ["inicial", "otros:aportes", "traslado", "resultado", "otros:ajuste", "final"],
    },
    "formatos": [{"id": "uno", "hoja": "Flujo", "titulo": "Flujo de efectivo", "secciones": [
        {"titulo": "Operación", "lineas": ["resultado", "depreciacion", "ajuste", "cxc", "cxp"], "subtotal": "Neto operación"},
        {"titulo": "Inversión", "lineas": ["ppe"], "subtotal": "Neto inversión"},
        {"titulo": "Financiamiento", "lineas": ["aportes"], "subtotal": "Neto financiamiento"}]}],
    "textos": {"fecha": "Al {fecha}", "flujo_neto": "Flujo neto", "saldo_inicial": "Saldo inicial",
               "saldo_final": "Saldo final", "segun_balanza": "Según balanza", "diferencia": "Diferencia"},
}


def _con_padres(saldos: dict) -> dict:
    total = {c: 0.0 for c in DESC}
    for c, v in saldos.items():
        assert c in HOJAS, c
        partes = c.split("-")
        for n in range(1, len(partes) + 1):
            total["-".join(partes[:n])] += v
    return total


def escribir_balanza(ruta, anio: int, saldos: dict, huecos: dict | None = None,
                     meses=("November", "December")) -> None:
    """Formato del reporte: año arriba, 'Numero de Cuenta | Descripcion | November | December'."""
    total = _con_padres(saldos)
    for c, v in (huecos or {}).items():  # monto en un total que no está en sus subcuentas
        total[c] += v
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["B1"] = "BALANZA DE COMPROBACION"
    ws["C5"], ws["D5"] = str(anio), str(anio)
    ws["A6"], ws["B6"], ws["C6"], ws["D6"] = "Numero de Cuenta", "Descripcion", *meses
    for i, c in enumerate(DESC, start=7):
        ws.cell(i, 1, c)
        ws.cell(i, 2, DESC[c])
        ws.cell(i, 3, 999999.0)  # noviembre: basura, no se debe usar
        ws.cell(i, 4, total[c] if total[c] else None)
    wb.save(ruta)


class PruebasEEFF(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = pathlib.Path(self.tmp.name)
        validar_perfil(PERFIL)

    def tearDown(self):
        self.tmp.cleanup()

    def correr(self, actual=ACTUAL, anterior=ANTERIOR, huecos=None):
        a, b = self.dir / "actual.xlsx", self.dir / "anterior.xlsx"
        escribir_balanza(a, 2025, actual, huecos)
        escribir_balanza(b, 2024, anterior)
        return calcular(PERFIL, leer_balanza(a), leer_balanza(b))

    def test_lee_diciembre_y_el_anio(self):
        b = self.dir / "b.xlsx"
        escribir_balanza(b, 2025, ACTUAL)
        bal = leer_balanza(b)
        self.assertEqual((bal.anio, bal.mes), (2025, 12))
        self.assertEqual(bal.saldo("01-01-01"), 1200)
        self.assertEqual(leer_balanza(b, columna="C").saldo("01-01-01"), 999999.0)

    def test_flujo_cuadra_y_lineas(self):
        r = self.correr()
        self.assertEqual(r.errores, [])
        esperado = {"resultado": 500, "depreciacion": 150, "ajuste": 0, "aportes": 0,
                    "cxc": -200, "ppe": -200, "cxp": -50}
        for k, v in esperado.items():
            self.assertAlmostEqual(r.lineas[k], v, places=2, msg=k)
        self.assertAlmostEqual(r.efectivo_inicial + r.flujo_neto, r.efectivo_final, places=2)

    def test_patrimonio(self):
        p = self.correr().patrimonio
        self.assertAlmostEqual(p["total_inicial"], 1800)
        self.assertAlmostEqual(p["total_final"], 2300)
        self.assertAlmostEqual(p["traslado"]["acumulados"], 400)
        self.assertAlmostEqual(p["otros"]["ajuste"]["acumulados"], 0)

    def test_cuenta_sin_clasificar_frena(self):
        act = dict(ACTUAL, **{"01-01-04": 300, "01-01-01": 900})
        r = self.correr(actual=act)
        nombres = {v.nombre for v in r.errores}
        self.assertIn("Cuentas clasificadas", nombres)
        self.assertIn("Flujo cuadra con el efectivo", nombres)

    def test_dividendos_se_avisan_y_cuadran(self):
        act = dict(ACTUAL, **{"03-01-16": -700, "01-01-01": 1100})
        r = self.correr(actual=act)
        self.assertEqual(r.errores, [])
        self.assertAlmostEqual(r.lineas["ajuste"], -100)
        self.assertTrue(any(v.nombre == "Movimientos de patrimonio" and v.nivel == "aviso" for v in r.verificaciones))

    def test_hueco_en_subcuentas_se_avisa(self):
        act = dict(ACTUAL, **{"01-01-01": 1150})
        r = self.correr(actual=act, huecos={"01-02-01-001": 50, "01-02-01": 50, "01-02": 50, "01": 50})
        self.assertEqual(r.errores, [])
        self.assertTrue(any(v.nombre == "Totales vs subcuentas" and v.nivel == "aviso" for v in r.verificaciones))
        self.assertAlmostEqual(r.lineas["ppe"], -250)

    def test_dentro_del_mismo_anio(self):
        # Noviembre -> diciembre del mismo año: resultado = diferencia del acumulado, sin traslado.
        nov = {"01-01-01": 1160, "01-01-07": 650, "01-02-01-001-001": 1000, "01-02-01-001-003": -340,
               "02-01-01": -260, "03-01-01": -1000, "03-01-16": -800, "04": -1100, "06-01": 690}
        a, b = self.dir / "dic.xlsx", self.dir / "nov.xlsx"
        escribir_balanza(a, 2025, ACTUAL)
        escribir_balanza(b, 2025, nov, meses=("October", "November"))
        r = calcular(PERFIL, leer_balanza(a), leer_balanza(b))
        self.assertEqual(r.errores, [])
        self.assertTrue(r.mismo_anio)
        esperado = {"resultado": 90, "depreciacion": 10, "cxc": -50, "ppe": 0, "cxp": -10, "ajuste": 0}
        for k, v in esperado.items():
            self.assertAlmostEqual(r.lineas[k], v, places=2, msg=k)
        self.assertAlmostEqual(r.patrimonio["traslado"]["acumulados"], 0)
        self.assertFalse(any(v.nivel == "aviso" and v.nombre == "Depreciación = gasto del período"
                             for v in r.verificaciones))

    def test_empresa_nueva(self):
        a = self.dir / "actual.xlsx"
        escribir_balanza(a, 2025, ACTUAL)
        r = calcular(PERFIL, leer_balanza(a), balanza_vacia())
        self.assertEqual(r.errores, [])
        self.assertTrue(r.empresa_nueva)
        self.assertEqual(r.efectivo_inicial, 0)
        self.assertAlmostEqual(r.lineas["aportes"], 1000)  # el capital aportado es financiamiento
        self.assertAlmostEqual(r.flujo_neto, 1200)
        self.assertTrue(any(v.nombre == "Empresa nueva" for v in r.verificaciones))
        escribir_excel(r, self.dir / "nueva.xlsx")
        wb = openpyxl.load_workbook(self.dir / "nueva.xlsx")
        textos = [c.value for f in wb["Patrimonio"].iter_rows() for c in f if isinstance(c.value, str)]
        self.assertIn("Saldo al inicio de operaciones", textos)

    def test_comparativo_calculado_desde_balanzas(self):
        b, c = self.dir / "anterior.xlsx", self.dir / "hace_dos.xlsx"
        escribir_balanza(b, 2024, ANTERIOR)
        escribir_balanza(c, 2023, HACE_DOS)
        prev = calcular(PERFIL, leer_balanza(b), leer_balanza(c))
        self.assertEqual(prev.errores, [])
        for k, v in {"resultado": 400, "depreciacion": 100, "cxc": -100, "ppe": 0, "cxp": 100, "ajuste": 0}.items():
            self.assertAlmostEqual(prev.lineas[k], v, places=2, msg=k)

    def test_linea_de_comandos(self):
        perfil = self.dir / "perfil.json"
        perfil.write_text(json.dumps(PERFIL, ensure_ascii=False), encoding="utf-8")
        a, b, c = self.dir / "a.xlsx", self.dir / "b.xlsx", self.dir / "c.xlsx"
        escribir_balanza(a, 2025, ACTUAL)
        escribir_balanza(b, 2024, ANTERIOR)
        escribir_balanza(c, 2023, HACE_DOS)
        cli = str(pathlib.Path(__file__).resolve().parent.parent / "generar_estados.py")
        correr = lambda *args: subprocess.run([sys.executable, "-I", cli, "--perfil", str(perfil), "--balanza", str(a),
                                               *args, "--vista-previa"], capture_output=True, text=True, encoding="utf-8")
        r = correr("--anterior", str(b), "--comparativo-balanza", str(c))
        self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
        self.assertIn("Comparativo calculado", r.stdout)
        r = correr("--sin-anterior")
        self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
        self.assertIn("Empresa nueva", r.stdout)
        r = correr("--sin-anterior", "--comparativo-balanza", str(c))
        self.assertEqual(r.returncode, 1)
        r = correr()
        self.assertEqual(r.returncode, 1)

    def test_proponer_perfil_desde_la_balanza(self):
        a, b = self.dir / "actual.xlsx", self.dir / "anterior.xlsx"
        escribir_balanza(a, 2025, dict(ACTUAL, **{"01-01-04": 100, "01-01-01": 1100}))
        escribir_balanza(b, 2024, ANTERIOR)
        perfil, filas, pendientes = proponer(leer_balanza(a))
        perfil = completar_y_validar(perfil, "Empresa Ejemplo S.A.", "")
        self.assertEqual(pendientes, [])
        dest = {f["codigo"]: f["destino"] for f in filas}
        self.assertEqual(dest["01-01-01"], "efectivo")
        self.assertEqual(dest["01-01-04"], "inversiones")
        self.assertEqual(dest["01-02-01"], "ppe")
        self.assertEqual(dest["03-01-16"], "acumulados")
        self.assertEqual(perfil["depreciacion"]["gasto"], ["06-01"])
        r = calcular(perfil, leer_balanza(a), leer_balanza(b))
        self.assertEqual(r.errores, [])
        self.assertAlmostEqual(r.lineas["inversiones"], -100)
        self.assertAlmostEqual(r.lineas["depreciacion"], 150)

    def test_proponer_pide_decidir_lo_desconocido(self):
        DESC["01-01-05"] = "CUENTA RARA"
        HOJAS.add("01-01-05")
        try:
            a = self.dir / "rara.xlsx"
            escribir_balanza(a, 2025, dict(ACTUAL, **{"01-01-05": 50, "01-01-01": 1150}))
            perfil, filas, pendientes = proponer(leer_balanza(a))
            self.assertTrue(any("01-01-05" in p for p in pendientes))
            perfil, filas, pendientes = proponer(leer_balanza(a), asignar={"01-01-05": "otros_activos"})
            self.assertEqual(pendientes, [])
            with self.assertRaises(ValueError):
                proponer(leer_balanza(a), asignar={"01-01-05": "no-existe"})
        finally:
            del DESC["01-01-05"]
            HOJAS.discard("01-01-05")

    def test_perfil_con_cuenta_repetida_falla(self):
        malo = copy.deepcopy(PERFIL)
        malo["lineas"][4]["cuentas"] = ["01-01"]  # contiene al efectivo
        with self.assertRaises(ErrorPerfil):
            validar_perfil(malo)

    def test_excel_y_json(self):
        r = self.correr()
        x, j = self.dir / "salida.xlsx", self.dir / "salida.json"
        escribir_excel(r, x)
        guardar_json(r, j)
        wb = openpyxl.load_workbook(x)
        self.assertEqual(wb.sheetnames, ["Flujo", "Patrimonio", "Variaciones", "Verificaciones"])
        celdas = [c.value for fila in wb["Flujo"].iter_rows() for c in fila if isinstance(c.value, str)]
        self.assertTrue(any('SUMIFS(Variaciones!$F:$F,Variaciones!$G:$G,"cxc")' in v for v in celdas))
        comp = leer_json(j)
        self.assertEqual(comp["anio"], 2025)
        self.assertAlmostEqual(comp["lineas"]["ppe"], -200)
        self.assertAlmostEqual(comp["efectivo_final"], 1200)


if __name__ == "__main__":
    unittest.main(verbosity=2)
