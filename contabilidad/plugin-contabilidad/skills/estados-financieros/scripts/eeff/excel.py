# -*- coding: utf-8 -*-
"""Escribe el resultado en un Excel auditable.

Las cifras de los estados son FÓRMULAS que apuntan a la hoja "Variaciones"
(la balanza anterior y la actual, cuenta por cuenta, con la línea a la que va
cada una). Así contabilidad o el auditor pueden seguir cualquier número hasta
la cuenta de donde sale, y si corrigen algo en "Variaciones" los estados se
recalculan solos.
"""
from __future__ import annotations

import calendar
from datetime import datetime

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from . import __version__

NUM = "#,##0.00;-#,##0.00"
VAR = "Variaciones"
MESES_ES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto",
            "septiembre", "octubre", "noviembre", "diciembre"]
NEGRITA = Font(bold=True)
TITULO = Font(bold=True, size=12)
CURSIVA = Font(italic=True, color="555555")
GRIS = PatternFill("solid", fgColor="F2F2F2")
COLORES = {"ok": "C6EFCE", "aviso": "FFEB9C", "error": "FFC7CE", "nota": "E7E6E6"}
ESTADOS = {"ok": "OK", "aviso": "REVISAR", "error": "ERROR", "nota": "NOTA"}


def fecha_larga(anio, mes) -> str:
    if not anio:
        return "(fecha desconocida)"
    mes = mes or 12
    return f"{calendar.monthrange(anio, mes)[1]} de {MESES_ES[mes - 1]} de {anio}"


def _suma_refs(col: str, filas: list, hoja: str | None = None, signo: str = "") -> str:
    pref = f"{hoja}!" if hoja else ""
    if not filas:
        return "=0"
    return f"={signo}(" + "+".join(f"{pref}{col}{r}" for r in filas) + ")"


def _encabezado(ws, res, titulo: str, extra: str | None = None) -> int:
    p = res.perfil
    ws["A1"] = p["empresa"]["nombre"]
    ws["A1"].font = TITULO
    ws["A2"] = p["empresa"].get("subtitulo", "")
    ws["A3"] = titulo
    ws["A3"].font = NEGRITA
    ws["A4"] = p["textos"]["fecha"].format(fecha=fecha_larga(res.anio, res.mes))
    fila = 5
    if extra:
        ws.cell(fila, 1, extra).font = CURSIVA
        fila += 1
    return fila + 1


def _variaciones(ws, res) -> dict:
    ws["A1"] = "Variaciones de la balanza de comprobación"
    ws["A1"].font = TITULO
    ws["A2"] = f"Saldo anterior: {res.origen_anterior}"
    ws["A3"] = f"Saldo actual: {res.origen_actual}"
    enc = ["Código", "Descripción", "Saldo inicial (empresa nueva)" if res.empresa_nueva else f"Saldo {res.anio_anterior or 'anterior'}", f"Saldo {res.anio or 'actual'}",
           "Variación", "Efecto en efectivo", "Línea"]
    for i, t in enumerate(enc, 1):
        ws.cell(5, i, t).font = NEGRITA
    fila_de: dict = {}
    efectivo, r = [], 6
    sinteticas = []
    for f in res.variaciones:
        if f.tipo in ("cuenta", "efectivo"):
            ws.cell(r, 1, f.codigo)
            ws.cell(r, 2, f.descripcion)
            ws.cell(r, 3, f.anterior).number_format = NUM
            ws.cell(r, 4, f.actual).number_format = NUM
            ws.cell(r, 5, f"=D{r}-C{r}").number_format = NUM
            if f.linea:
                ws.cell(r, 6, f"=-E{r}").number_format = NUM
                ws.cell(r, 7, f.linea)
            if f.tipo == "efectivo":
                ws.cell(r, 7, "(efectivo)")
                efectivo.append(r)
            fila_de[f.codigo] = r
            r += 1
        else:
            sinteticas.append(f)
    r += 1
    ws.cell(r, 1, "Ajustes que no son cuentas (no son efectivo):").font = NEGRITA
    r += 1
    fila_sint = {}
    for f in sinteticas:
        refs = [fila_de[c] for c in f.refs if c in fila_de]
        if f.tipo == "resultado":  # dentro del mismo año: solo lo que cambió el acumulado
            formula = _suma_refs("E" if res.mismo_anio else "D", refs, signo="-")
        elif f.tipo == "traslado":
            formula = _suma_refs("C", refs)
        else:  # ajuste_depreciacion: devuelve la depreciación que ya estaba en la variación del activo
            formula = _suma_refs("E", refs)
        ws.cell(r, 1, f.codigo).font = CURSIVA
        ws.cell(r, 2, f.descripcion).font = CURSIVA
        ws.cell(r, 6, formula).number_format = NUM
        ws.cell(r, 7, f.linea)
        for c in range(1, 8):
            ws.cell(r, c).fill = GRIS
        fila_sint[f.tipo] = r
        r += 1
    ws.column_dimensions["A"].width = 18
    ws.column_dimensions["B"].width = 50
    for c in "CDEF":
        ws.column_dimensions[c].width = 18
    ws.column_dimensions["G"].width = 16
    ws.freeze_panes = "C6"
    return {"fila": fila_de, "efectivo": efectivo, "resultado": fila_sint.get("resultado"),
            "clases_resultado": [fila_de[c] for c in res.perfil["clases"]["resultados"] if c in fila_de]}


def _flujo(ws, res, formato: dict, vr: dict) -> None:
    p = res.perfil
    t = p["textos"]
    comp = res.comparativo
    r = _encabezado(ws, res, formato["titulo"], formato.get("nota"))
    ws.cell(r, 3, str(res.anio or "")).font = NEGRITA
    if comp:
        ws.cell(r, 4, str(comp["anio"])).font = NEGRITA
    r += 1
    etiquetas = {l["id"]: l["etiqueta"] for l in p["lineas"]}
    etiquetas.update(formato.get("etiquetas", {}))
    subtotales = []
    for s in formato["secciones"]:
        if s.get("titulo"):
            ws.cell(r, 1, s["titulo"]).font = NEGRITA
            r += 1
        primera = r
        for lid in s["lineas"]:
            ws.cell(r, 1, etiquetas[lid])
            ws.cell(r, 3, f'=SUMIFS({VAR}!$F:$F,{VAR}!$G:$G,"{lid}")').number_format = NUM
            if comp:
                ws.cell(r, 4, comp["lineas"].get(lid, 0.0)).number_format = NUM
            r += 1
        ws.cell(r, 1, s["subtotal"]).font = NEGRITA
        for col in ("C", "D") if comp else ("C",):
            c = ws[f"{col}{r}"]
            c.value = f"=SUM({col}{primera}:{col}{r - 1})"
            c.number_format, c.font = NUM, NEGRITA
        subtotales.append(r)
        r += 2
    cols = ("C", "D") if comp else ("C",)
    fila_neto, fila_ini, fila_fin, fila_bal, fila_dif = r, r + 1, r + 2, r + 4, r + 5
    for fila, texto in ((fila_neto, t["flujo_neto"]), (fila_ini, t["saldo_inicial"]), (fila_fin, t["saldo_final"]),
                        (fila_bal, t["segun_balanza"]), (fila_dif, t["diferencia"])):
        ws.cell(fila, 1, texto).font = NEGRITA if fila in (fila_neto, fila_fin) else Font()
    for col in cols:
        ws[f"{col}{fila_neto}"] = "=" + "+".join(f"{col}{s}" for s in subtotales)
        ws[f"{col}{fila_fin}"] = f"={col}{fila_neto}+{col}{fila_ini}"
        ws[f"{col}{fila_dif}"] = f"={col}{fila_fin}-{col}{fila_bal}"
    ws[f"C{fila_ini}"] = _suma_refs("C", vr["efectivo"], VAR)
    ws[f"C{fila_bal}"] = _suma_refs("D", vr["efectivo"], VAR)
    if comp:
        ws[f"D{fila_ini}"] = comp["efectivo_inicial"]
        ws[f"D{fila_bal}"] = comp["efectivo_final"]
    for fila in (fila_neto, fila_ini, fila_fin, fila_bal, fila_dif):
        for col in cols:
            ws[f"{col}{fila}"].number_format = NUM
            if fila in (fila_neto, fila_fin):
                ws[f"{col}{fila}"].font = NEGRITA
    for fila in (fila_bal, fila_dif):
        for col in "ACD":
            ws[f"{col}{fila}"].font = CURSIVA
    ws.column_dimensions["A"].width = 58
    ws.column_dimensions["B"].width = 2
    ws.column_dimensions["C"].width = 20
    ws.column_dimensions["D"].width = 20


def _patrimonio(ws, res, vr: dict) -> None:
    p = res.perfil
    pc = p["patrimonio"]
    r0 = _encabezado(ws, res, pc["titulo"], pc.get("subtitulo"))
    comps = pc["componentes"]
    col_c = {c["id"]: get_column_letter(2 + i) for i, c in enumerate(comps)}
    col_res = get_column_letter(2 + len(comps))
    col_tot = get_column_letter(3 + len(comps))
    ws.cell(r0, 1, "Descripción").font = NEGRITA
    for c in comps:
        ws[f"{col_c[c['id']]}{r0}"] = c["etiqueta"]
    ws[f"{col_res}{r0}"] = pc["etiqueta_resultado"]
    ws[f"{col_tot}{r0}"] = "TOTAL"
    for col in list(col_c.values()) + [col_res, col_tot]:
        ws[f"{col}{r0}"].font = NEGRITA
        ws[f"{col}{r0}"].alignment = Alignment(wrap_text=True, horizontal="center")

    orden = pc["orden_filas"]
    fila = {clave: r0 + 1 + i for i, clave in enumerate(orden)}
    fila_bal, fila_dif = fila[orden[-1]] + 2, fila[orden[-1]] + 3
    textos = {**pc["filas"], **{"otros:" + f["id"]: f["etiqueta"] for f in pc["filas_otros"]}}
    if res.empresa_nueva:
        textos["inicial"] = pc["filas"].get("inicial_empresa_nueva", "Saldo al inicio de operaciones")
    fechas = {"fecha": fecha_larga(res.anio, res.mes), "fecha_anterior": fecha_larga(res.anio_anterior, res.mes_anterior)}
    ri, rt = fila["inicial"], fila["traslado"]
    refs = lambda c: [vr["fila"][x] for x in c["cuentas"] if x in vr["fila"]]

    for clave in orden:
        rr = fila[clave]
        ws.cell(rr, 1, textos[clave].format(**fechas))
        for c in comps:
            col = col_c[c["id"]]
            if clave == "inicial":
                v = _suma_refs("C", refs(c), VAR, "-")
            elif clave == "traslado":
                v = f"={col_res}{ri}" if c.get("recibe_traslado") and not res.mismo_anio else 0
            elif clave.startswith("otros:"):
                v = f"={col}{fila_bal}-{col}{ri}-{col}{rt}" if "otros:" + c["otros_en"] == clave else 0
            elif clave == "resultado":
                v = 0
            else:  # final
                v = f"=SUM({col}{ri}:{col}{rr - 1})"
            ws[f"{col}{rr}"] = v
        if clave == "inicial":
            vres = _suma_refs("C", vr["clases_resultado"], VAR, "-")
        elif clave == "traslado":
            vres = 0 if res.mismo_anio else f"=-{col_res}{ri}"
        elif clave == "resultado":
            vres = f"={VAR}!F{vr['resultado']}"
        elif clave == "final":
            vres = f"=SUM({col_res}{ri}:{col_res}{rr - 1})"
        else:
            vres = 0
        ws[f"{col_res}{rr}"] = vres
        ws[f"{col_tot}{rr}"] = f"=SUM({col_c[comps[0]['id']]}{rr}:{col_res}{rr})"
        if clave in ("inicial", "final"):
            for col in ["A"] + list(col_c.values()) + [col_res, col_tot]:
                ws[f"{col}{rr}"].font = NEGRITA

    ws.cell(fila_bal, 1, f"Según la balanza al {fechas['fecha']}").font = CURSIVA
    ws.cell(fila_dif, 1, p["textos"]["diferencia"]).font = CURSIVA
    for c in comps:
        col = col_c[c["id"]]
        ws[f"{col}{fila_bal}"] = _suma_refs("D", refs(c), VAR, "-")
        ws[f"{col}{fila_dif}"] = f"={col}{fila[orden[-1]]}-{col}{fila_bal}"
    ws[f"{col_res}{fila_bal}"] = f"={VAR}!F{vr['resultado']}"
    ws[f"{col_res}{fila_dif}"] = f"={col_res}{fila[orden[-1]]}-{col_res}{fila_bal}"
    for rr in (fila_bal, fila_dif):
        ws[f"{col_tot}{rr}"] = f"=SUM({col_c[comps[0]['id']]}{rr}:{col_res}{rr})"
    for rr in list(fila.values()) + [fila_bal, fila_dif]:
        for col in list(col_c.values()) + [col_res, col_tot]:
            ws[f"{col}{rr}"].number_format = NUM
            if rr in (fila_bal, fila_dif):
                ws[f"{col}{rr}"].font = CURSIVA
    ws.column_dimensions["A"].width = 48
    for col in list(col_c.values()) + [col_res, col_tot]:
        ws.column_dimensions[col].width = 19
    ws.row_dimensions[r0].height = 30


def _verificaciones(ws, res) -> None:
    ws["A1"] = "Verificaciones"
    ws["A1"].font = TITULO
    for i, t in enumerate(("Estado", "Verificación", "Detalle"), 1):
        ws.cell(3, i, t).font = NEGRITA
    r = 4
    for v in res.verificaciones:
        ws.cell(r, 1, ESTADOS[v.nivel]).fill = PatternFill("solid", fgColor=COLORES[v.nivel])
        ws.cell(r, 2, v.nombre)
        ws.cell(r, 3, v.detalle).alignment = Alignment(wrap_text=True, vertical="top")
        ws.cell(r, 2).alignment = Alignment(vertical="top")
        ws.cell(r, 1).alignment = Alignment(vertical="top")
        r += 1
    r += 1
    datos = [("Generado", datetime.now().strftime("%Y-%m-%d %H:%M")),
             ("Balanza actual", res.origen_actual), ("Balanza anterior", res.origen_anterior),
             ("Comparativo", res.comparativo["origen"] if res.comparativo else "(sin comparativo)"),
             ("Perfil", res.perfil.get("id", "")), ("Núcleo eeff", __version__)]
    for k, v in datos:
        ws.cell(r, 2, k).font = NEGRITA
        ws.cell(r, 3, v)
        r += 1
    ws.column_dimensions["A"].width = 10
    ws.column_dimensions["B"].width = 38
    ws.column_dimensions["C"].width = 110


def escribir_excel(res, ruta) -> None:
    p = res.perfil
    wb = Workbook()
    wb.remove(wb.active)
    vr = _variaciones(wb.create_sheet(VAR), res)
    for f in p["formatos"]:
        _flujo(wb.create_sheet(f["hoja"]), res, f, vr)
    _patrimonio(wb.create_sheet(p["patrimonio"]["hoja"]), res, vr)
    _verificaciones(wb.create_sheet("Verificaciones"), res)
    orden = [f["hoja"] for f in p["formatos"]] + [p["patrimonio"]["hoja"], VAR, "Verificaciones"]
    wb._sheets = [wb[n] for n in orden]
    wb.active = 0
    wb.calculation.fullCalcOnLoad = True
    wb.save(ruta)
