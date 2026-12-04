# -*- coding: utf-8 -*-
"""Cruce opcional contra los estados oficiales exportados (estado de
resultados y balance de situación): confirma que lo calculado desde la
balanza da lo mismo que esos reportes. Las etiquetas a buscar están en el
perfil (sección "cruces")."""
from __future__ import annotations

import openpyxl

from .balanza import MESES, normalizar
from .calculo import TOL, Verificacion


def _dato(res, nombre: str) -> float:
    return {
        "resultado_periodo": res.resultado_periodo,
        "resultado_neto": res.resultado_periodo,
        "efectivo_final": res.efectivo_final,
        "patrimonio_final": res.patrimonio["total_final"],
    }[nombre]


def cruzar(res, ruta, config: dict, nombre_reporte: str) -> list:
    wb = openpyxl.load_workbook(ruta, data_only=True)
    ws = wb.worksheets[0]
    fila_enc, cols_mes, col_nombrada = None, {}, None
    for fila in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 30)):
        meses = {c.column: c for c in fila if normalizar(c.value) in MESES}
        if meses:
            fila_enc, cols_mes = fila[0].row, meses
            if config.get("columna"):
                for c in fila:
                    if normalizar(c.value) == normalizar(config["columna"]):
                        col_nombrada = c.column
            break
    if not fila_enc:
        return [Verificacion(f"Cruce con {nombre_reporte}", "aviso", "No encontré los encabezados de meses en el reporte.")]
    col = col_nombrada or max(cols_mes)

    salida = []
    for item in config["lineas"]:
        objetivo = normalizar(item["etiqueta"])
        fila = next((r for r in range(fila_enc + 1, ws.max_row + 1)
                     if normalizar(ws.cell(r, 1).value) == objetivo), None)
        nombre = f"Cruce con {nombre_reporte}: {item['etiqueta'].strip()}"
        if fila is None:
            salida.append(Verificacion(nombre, "aviso", "No encontré esa fila en el reporte."))
            continue
        v = ws.cell(fila, col).value
        if not isinstance(v, (int, float)):
            salida.append(Verificacion(nombre, "aviso", f"La celda no tiene un número ({v!r})."))
            continue
        calc = _dato(res, item["dato"])
        if abs(v - calc) > TOL:
            salida.append(Verificacion(nombre, "error",
                                       f"El reporte dice {v:,.2f} y lo calculado desde la balanza da {calc:,.2f}."))
        else:
            salida.append(Verificacion(nombre, "ok", f"{v:,.2f} en ambos."))
    return salida
