# -*- coding: utf-8 -*-
"""Escribe el resultado en un Excel auditable.

Las cifras de los estados son FÓRMULAS que apuntan a la hoja "Variaciones"
(la balanza anterior y la actual, cuenta por cuenta, con la línea a la que va
cada una). Así contabilidad o el auditor pueden seguir cualquier número hasta
la cuenta de donde sale, y si corrigen algo en "Variaciones" los estados se
recalculan solos. Con columna del mes, sus cifras salen de "Variaciones del
mes" (cierre del mes anterior contra el del mes). La hoja "Flujo mensual" (si
se pide) trae los meses en columnas, el total y su diferencia contra el
acumulado.
"""
from __future__ import annotations

from datetime import datetime

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from . import __version__
from .presentacion import (MESES_CORTOS, bloques_patrimonio, columna, columnas_de, fecha_larga, filas_flujo)

NUM = "#,##0.00;-#,##0.00"
VAR = "Variaciones"
VAR_MES = "Variaciones del mes"
NEGRITA = Font(bold=True)
TITULO = Font(bold=True, size=12)
CURSIVA = Font(italic=True, color="555555")
GRIS = PatternFill("solid", fgColor="F2F2F2")
COLORES = {"ok": "C6EFCE", "aviso": "FFEB9C", "error": "FFC7CE", "nota": "E7E6E6"}
ESTADOS = {"ok": "OK", "aviso": "REVISAR", "error": "ERROR", "nota": "NOTA"}
COL_VAR = {"actual": "D", "anterior": "C", "variacion": "E"}


def _q(hoja: str) -> str:
    return f"'{hoja}'"


def _suma_refs(col: str, filas: list, hoja: str | None = None, signo: str = "") -> str:
    pref = f"{_q(hoja)}!" if hoja else ""
    if not filas:
        return "=0"
    return f"={signo}(" + "+".join(f"{pref}{col}{r}" for r in filas) + ")"


def _encabezado(ws, res, titulo: str, extra: str | None = None, preparado_para: str | None = None) -> int:
    p = res.perfil
    ws["A1"] = p["empresa"]["nombre"]
    ws["A1"].font = TITULO
    ws["A2"] = p["empresa"].get("subtitulo", "")
    ws["A3"] = titulo
    ws["A3"].font = NEGRITA
    ws["A4"] = p["textos"]["fecha"].format(fecha=fecha_larga(res.anio, res.mes))
    fila = 5
    if preparado_para:
        ws.cell(fila, 1, f"Preparado para: {preparado_para}")
        fila += 1
    if extra:
        ws.cell(fila, 1, extra).font = CURSIVA
        fila += 1
    return fila + 1


def _variaciones(ws, res, hoja: str) -> dict:
    ws["A1"] = "Variaciones de la balanza de comprobación" + (" (del mes)" if hoja == VAR_MES else "")
    ws["A1"].font = TITULO
    ws["A2"] = f"Saldo anterior: {res.origen_anterior}"
    ws["A3"] = f"Saldo actual: {res.origen_actual}"
    if res.empresa_nueva:
        t_ant = "Saldo inicial (empresa nueva)"
    elif res.mismo_anio:
        t_ant = f"Saldo {MESES_CORTOS[(res.mes_anterior or 1) - 1]} {res.anio_anterior}"
    else:
        t_ant = f"Saldo {res.anio_anterior or 'anterior'}"
    t_act = f"Saldo {MESES_CORTOS[(res.mes or 12) - 1]} {res.anio}" if res.mes and res.mes != 12 else f"Saldo {res.anio or 'actual'}"
    enc = ["Código", "Descripción", t_ant, t_act, "Variación", "Efecto en efectivo", "Línea"]
    for i, t in enumerate(enc, 1):
        ws.cell(5, i, t).font = NEGRITA
    cuentas = [f for f in res.variaciones if f.tipo in ("cuenta", "efectivo")]
    sinteticas = [f for f in res.variaciones if f.tipo == "sintetica"]
    fila_de = {f.codigo: 6 + i for i, f in enumerate(cuentas)}
    efectivo = []
    for f in cuentas:
        r = fila_de[f.codigo]
        ws.cell(r, 1, f.codigo)
        ws.cell(r, 2, f.descripcion)
        ws.cell(r, 3, f.anterior).number_format = NUM
        ws.cell(r, 4, f.actual).number_format = NUM
        ws.cell(r, 5, f"=D{r}-C{r}").number_format = NUM
        if f.tipo == "efectivo":
            ws.cell(r, 7, "(efectivo)")
            efectivo.append(r)
        elif f.linea:
            # el rubro menos las subcuentas que van a otra línea
            ws.cell(r, 6, f"=-E{r}" + "".join(f"+E{fila_de[h]}" for h in f.resta if h in fila_de)).number_format = NUM
            ws.cell(r, 7, f.linea)
    r = 6 + len(cuentas) + 1
    ws.cell(r, 1, "Partidas que no son cuentas de balance (no son efectivo):").font = NEGRITA
    r += 1
    fila_resultado = None
    for f in sinteticas:
        refs = [fila_de[c] for c in f.refs if c in fila_de]
        ws.cell(r, 1, f.codigo).font = CURSIVA
        ws.cell(r, 2, f.descripcion).font = CURSIVA
        ws.cell(r, 6, _suma_refs(COL_VAR[f.columna], refs, signo="-" if f.signo < 0 else "")).number_format = NUM
        ws.cell(r, 7, f.linea)
        for c in range(1, 8):
            ws.cell(r, c).fill = GRIS
        if f.codigo == "(resultado)" and fila_resultado is None:
            fila_resultado = r
        r += 1
    ws.column_dimensions["A"].width = 18
    ws.column_dimensions["B"].width = 60
    for c in "CDEF":
        ws.column_dimensions[c].width = 18
    ws.column_dimensions["G"].width = 22
    ws.freeze_panes = "C6"
    return {"hoja": hoja, "fila": fila_de, "efectivo": efectivo, "resultado": fila_resultado,
            "clases_resultado": [fila_de[c] for c in res.perfil["clases"]["resultados"] if c in fila_de]}


def _flujo(ws, res, formato: dict, vrs: dict, preparado_para: str | None) -> tuple:
    """Devuelve ({índice de fila de presentación: fila de Excel}, letra de la columna del acumulado)."""
    cols = columnas_de(res)
    filas = filas_flujo(res.perfil, formato, cols)
    r = _encabezado(ws, res, formato["titulo"], formato.get("nota"), preparado_para)
    letras = [get_column_letter(3 + j) for j in range(len(cols))]
    for j, c in enumerate(cols):
        ws[f"{letras[j]}{r}"] = c["titulo"]
        ws[f"{letras[j]}{r}"].font = NEGRITA
        ws[f"{letras[j]}{r}"].alignment = Alignment(horizontal="right")
    r += 1
    fila_xl = {}
    for i, f in enumerate(filas):
        k = f["k"]
        if k in ("neto", "balanza"):
            r += 1
        fila_xl[i] = r
        ws.cell(r, 1, f["texto"])
        if k != "titulo":
            for j, L in enumerate(letras):
                vr = vrs.get(cols[j]["fuente"])
                celda = ws[f"{L}{r}"]
                if k in ("linea", "efecto"):
                    celda.value = (f'=SUMIFS({_q(vr["hoja"])}!$F:$F,{_q(vr["hoja"])}!$G:$G,"{f["id"]}")'
                                   if vr else f["vals"][j])
                elif k in ("subtotal", "neto", "final"):
                    celda.value = "=" + "+".join(f"{L}{fila_xl[x]}" for x in f["suma"])
                elif k == "inicial":
                    celda.value = _suma_refs("C", vr["efectivo"], vr["hoja"]) if vr else f["vals"][j]
                elif k == "balanza":
                    celda.value = _suma_refs("D", vr["efectivo"], vr["hoja"]) if vr else f["vals"][j]
                elif k == "diferencia":
                    a, b = f["ref"]
                    celda.value = f"={L}{fila_xl[a]}-{L}{fila_xl[b]}"
                celda.number_format = NUM
        if k in ("titulo", "subtotal", "neto", "final"):
            for L in ["A"] + letras:
                ws[f"{L}{r}"].font = NEGRITA
        if k in ("balanza", "diferencia"):
            for L in ["A"] + letras:
                ws[f"{L}{r}"].font = CURSIVA
        r += 1
        if k == "subtotal":
            r += 1
    ws.column_dimensions["A"].width = 60
    ws.column_dimensions["B"].width = 2
    for L in letras:
        ws.column_dimensions[L].width = 20
    letra_acum = next(letras[j] for j, c in enumerate(cols) if c["fuente"] == "acumulado")
    return fila_xl, letra_acum


def _flujo_mensual(ws, res, formato: dict, mensual: list, hoja_anual: str, fila_anual: dict, letra_anual: str) -> None:
    cols = [columna(MESES_CORTOS[(m.mes or 1) - 1], m.lineas, m.efectivo_inicial, m.efectivo_final) for m in mensual]
    filas = filas_flujo(res.perfil, formato, cols)
    r = _encabezado(ws, res, formato["titulo"] + " — por mes",
                    "Cada mes contra el cierre del mes anterior (enero contra el cierre del año anterior). "
                    "La columna Total debe dar lo mismo que el acumulado del año.")
    n = len(cols)
    letras = [get_column_letter(2 + j) for j in range(n)]
    L_tot, L_anual, L_dif = (get_column_letter(2 + n + k) for k in range(3))
    for j, c in enumerate(cols):
        ws[f"{letras[j]}{r}"] = c["titulo"]
    ws[f"{L_tot}{r}"], ws[f"{L_anual}{r}"], ws[f"{L_dif}{r}"] = "Total", "Acumulado", "Diferencia"
    for L in letras + [L_tot, L_anual, L_dif]:
        ws[f"{L}{r}"].font = NEGRITA
        ws[f"{L}{r}"].alignment = Alignment(horizontal="right")
    r += 1
    fila_xl = {}
    ref_anual = f"{_q(hoja_anual)}!{letra_anual}"
    for i, f in enumerate(filas):
        k = f["k"]
        if k in ("neto", "balanza"):
            r += 1
        fila_xl[i] = r
        ws.cell(r, 1, f["texto"])
        if k != "titulo":
            for j, L in enumerate(letras):
                c = ws[f"{L}{r}"]
                if k in ("subtotal", "neto", "final"):
                    c.value = "=" + "+".join(f"{L}{fila_xl[x]}" for x in f["suma"])
                elif k == "diferencia":
                    a, b = f["ref"]
                    c.value = f"={L}{fila_xl[a]}-{L}{fila_xl[b]}"
                else:
                    c.value = f["vals"][j]
                c.number_format = NUM
            tot = ws[f"{L_tot}{r}"]
            if k in ("linea", "efecto", "subtotal", "neto"):
                tot.value = f"=SUM({letras[0]}{r}:{letras[-1]}{r})"
            elif k == "inicial":
                tot.value = f"={letras[0]}{r}"
            elif k == "final":
                tot.value = "=" + "+".join(f"{L_tot}{fila_xl[x]}" for x in f["suma"])
            elif k == "balanza":
                tot.value = f"={letras[-1]}{r}"
            elif k == "diferencia":
                a, b = f["ref"]
                tot.value = f"={L_tot}{fila_xl[a]}-{L_tot}{fila_xl[b]}"
            tot.number_format = NUM
            tot.font = NEGRITA
            if k in ("linea", "efecto", "subtotal", "neto", "inicial", "final") and i in fila_anual:
                ws[f"{L_anual}{r}"] = f"={ref_anual}{fila_anual[i]}"
                ws[f"{L_dif}{r}"] = f"={L_tot}{r}-{L_anual}{r}"
                ws[f"{L_anual}{r}"].number_format = NUM
                ws[f"{L_dif}{r}"].number_format = NUM
                ws[f"{L_dif}{r}"].font = CURSIVA
        if k in ("titulo", "subtotal", "neto", "final"):
            ws.cell(r, 1).font = NEGRITA
        r += 1
        if k == "subtotal":
            r += 1
    ws.column_dimensions["A"].width = 52
    for L in letras + [L_tot, L_anual, L_dif]:
        ws.column_dimensions[L].width = 16
    ws.freeze_panes = "B8"


def _tabla_patrimonio(ws, res, vr: dict, r0: int) -> int:
    """Escribe una tabla de cambios en el patrimonio desde la fila r0; devuelve la siguiente fila libre."""
    p = res.perfil
    pc = p["patrimonio"]
    hoja = vr["hoja"]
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
    ws.row_dimensions[r0].height = 30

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
                v = _suma_refs("C", refs(c), hoja, "-")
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
            vres = _suma_refs("C", vr["clases_resultado"], hoja, "-")
        elif clave == "traslado":
            vres = 0 if res.mismo_anio else f"=-{col_res}{ri}"
        elif clave == "resultado":
            vres = f"={_q(hoja)}!F{vr['resultado']}"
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
        ws[f"{col}{fila_bal}"] = _suma_refs("D", refs(c), hoja, "-")
        ws[f"{col}{fila_dif}"] = f"={col}{fila[orden[-1]]}-{col}{fila_bal}"
    ws[f"{col_res}{fila_bal}"] = _suma_refs("D", vr["clases_resultado"], hoja, "-")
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
    return fila_dif + 2


def _patrimonio(ws, res, vrs: dict, preparado_para: str | None) -> None:
    pc = res.perfil["patrimonio"]
    r = _encabezado(ws, res, pc["titulo"], pc.get("subtitulo"), preparado_para)
    for titulo, rb in bloques_patrimonio(res):
        if titulo:
            ws.cell(r, 1, titulo).font = NEGRITA
            r += 1
        r = _tabla_patrimonio(ws, rb, vrs["mes" if rb is res.del_mes else "acumulado"], r)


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
             ("Mes", res.del_mes.origen_anterior if res.del_mes is not None else "(sin columna del mes)"),
             ("Comparativo", res.comparativo["origen"] if res.comparativo else "(sin comparativo)"),
             ("Perfil", res.perfil.get("id", "")), ("Núcleo eeff", __version__)]
    for k, v in datos:
        ws.cell(r, 2, k).font = NEGRITA
        ws.cell(r, 3, v)
        r += 1
    ws.column_dimensions["A"].width = 10
    ws.column_dimensions["B"].width = 38
    ws.column_dimensions["C"].width = 110


def escribir_excel(res, ruta, mensual: list | None = None, preparado_para: str | None = None) -> None:
    p = res.perfil
    wb = Workbook()
    wb.remove(wb.active)
    vrs = {"acumulado": _variaciones(wb.create_sheet(VAR), res, VAR)}
    if res.del_mes is not None:
        vrs["mes"] = _variaciones(wb.create_sheet(VAR_MES), res.del_mes, VAR_MES)
    principal = p["formatos"][0]
    filas_anual, letra_anual = {}, "C"
    for f in p["formatos"]:
        fx, letra = _flujo(wb.create_sheet(f["hoja"]), res, f, vrs, preparado_para)
        if f is principal:
            filas_anual, letra_anual = fx, letra
    orden = [f["hoja"] for f in p["formatos"]]
    if mensual:
        hoja_m = "Flujo mensual"
        _flujo_mensual(wb.create_sheet(hoja_m), res, principal, mensual, principal["hoja"], filas_anual, letra_anual)
        orden.append(hoja_m)
    _patrimonio(wb.create_sheet(p["patrimonio"]["hoja"]), res, vrs, preparado_para)
    _verificaciones(wb.create_sheet("Verificaciones"), res)
    orden += [p["patrimonio"]["hoja"], VAR] + ([VAR_MES] if res.del_mes is not None else []) + ["Verificaciones"]
    wb._sheets = [wb[n] for n in orden]
    wb.active = 0
    wb.calculation.fullCalcOnLoad = True
    wb.save(ruta)
