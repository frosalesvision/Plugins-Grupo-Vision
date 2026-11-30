# -*- coding: utf-8 -*-
"""Columna comparativa del año anterior.

Cada corrida guarda su resultado en un JSON (`guardar_json`); el año
siguiente ese JSON es la columna comparativa (`leer_json`). Para el primer
año, cuando todavía no existe ese JSON, `importar_de_libro` toma la columna
del año anterior del estado de flujo que contabilidad armó a mano, buscando
las líneas por su etiqueta.
"""
from __future__ import annotations

import json
import pathlib
from datetime import date, datetime

import openpyxl

from . import __version__
from .balanza import normalizar

TOL = 0.005


def guardar_json(res, ruta) -> None:
    datos = {
        "formato": "eeff-resultado",
        "version_nucleo": __version__,
        "perfil": res.perfil.get("id"),
        "anio": res.anio,
        "mes": res.mes,
        "lineas": {k: round(v, 2) for k, v in res.lineas.items()},
        "efectivo_inicial": round(res.efectivo_inicial, 2),
        "efectivo_final": round(res.efectivo_final, 2),
        "flujo_neto": round(res.flujo_neto, 2),
        "resultado_periodo": round(res.resultado_periodo, 2),
        "patrimonio": {
            "inicial": {k: round(v, 2) for k, v in res.patrimonio["inicial"].items()},
            "final": {k: round(v, 2) for k, v in res.patrimonio["final"].items()},
            "total_inicial": round(res.patrimonio["total_inicial"], 2),
            "total_final": round(res.patrimonio["total_final"], 2),
        },
        "verificaciones": [{"nombre": v.nombre, "nivel": v.nivel, "detalle": v.detalle} for v in res.verificaciones],
        "origen": {"actual": res.origen_actual, "anterior": res.origen_anterior},
    }
    pathlib.Path(ruta).write_text(json.dumps(datos, ensure_ascii=False, indent=2), encoding="utf-8")


def leer_json(ruta) -> dict:
    d = json.loads(pathlib.Path(ruta).read_text(encoding="utf-8"))
    if d.get("formato") != "eeff-resultado":
        raise ValueError(f"{ruta} no es un resultado guardado por esta herramienta.")
    return {"anio": d["anio"], "lineas": d["lineas"], "efectivo_inicial": d["efectivo_inicial"],
            "efectivo_final": d["efectivo_final"], "flujo_neto": d["flujo_neto"], "origen": str(ruta)}


def _anio(v):
    if isinstance(v, (datetime, date)):
        return v.year
    if isinstance(v, (int, float)) and 1900 < v < 2200:
        return int(v)
    if isinstance(v, str) and v.strip().isdigit() and len(v.strip()) == 4:
        return int(v.strip())
    return None


def importar_de_libro(ruta, perfil: dict, anio: int, hoja: str | None = None):
    """Devuelve (comparativo, avisos) leyendo la columna `anio` del flujo hecho a mano."""
    wb = openpyxl.load_workbook(ruta, data_only=True)
    if hoja is None:
        candidatas = [h for h in wb.sheetnames if normalizar(h) == "flujo de efectivo"] or \
                     [h for h in wb.sheetnames if "flujo de efectivo" in normalizar(h)]
        if not candidatas:
            raise ValueError(f"No encuentro una hoja de flujo de efectivo en {ruta}.")
        hoja = candidatas[0]
    ws = wb[hoja]

    col = fila_enc = None
    for fila in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 20)):
        for c in fila:
            if _anio(c.value) == anio:
                col, fila_enc = c.column, c.row
                break
        if col:
            break
    if not col:
        raise ValueError(f"No encuentro la columna del año {anio} en la hoja '{hoja}'.")

    etiquetas = {normalizar(l["etiqueta"]): l["id"] for l in perfil["lineas"]}
    for f in perfil["formatos"]:
        for lid, et in f.get("etiquetas", {}).items():
            etiquetas.setdefault(normalizar(et), lid)
    t = perfil["textos"]
    especiales = {normalizar(t["flujo_neto"]): "flujo_neto", normalizar(t["saldo_inicial"]): "efectivo_inicial",
                  normalizar(t["saldo_final"]): "efectivo_final"}
    subtotales = {normalizar(s.get("subtotal")) for f in perfil["formatos"] for s in f["secciones"]} | \
                 {normalizar(s.get("titulo")) for f in perfil["formatos"] for s in f["secciones"]}

    comp = {"anio": anio, "lineas": {l["id"]: 0.0 for l in perfil["lineas"]},
            "efectivo_inicial": None, "efectivo_final": None, "flujo_neto": None,
            "origen": f"{ruta} | hoja '{hoja}'"}
    avisos, vistas = [], set()
    for r in range(fila_enc + 1, ws.max_row + 1):
        et = normalizar(ws.cell(r, 1).value)
        if not et:
            continue
        v = ws.cell(r, col).value
        v = float(v) if isinstance(v, (int, float)) else 0.0
        if et in especiales:
            if comp[especiales[et]] is None:
                comp[especiales[et]] = v
        elif et in etiquetas:
            lid = etiquetas[et]
            if lid in vistas:
                continue
            vistas.add(lid)
            comp["lineas"][lid] = v
        elif et not in subtotales and abs(v) > TOL:
            avisos.append(f"La fila '{ws.cell(r, 1).value}' ({v:,.2f}) no corresponde a ninguna línea del perfil.")
        if comp["efectivo_final"] is not None:
            break

    suma = sum(comp["lineas"].values())
    if comp["flujo_neto"] is not None and abs(suma - comp["flujo_neto"]) > TOL:
        avisos.append(f"Las líneas importadas suman {suma:,.2f} y el flujo neto del libro dice {comp['flujo_neto']:,.2f}.")
    if None not in (comp["efectivo_inicial"], comp["efectivo_final"]) and \
            abs(comp["efectivo_inicial"] + suma - comp["efectivo_final"]) > TOL:
        avisos.append("En la columna importada, saldo inicial + flujo no da el saldo final.")
    for k in ("efectivo_inicial", "efectivo_final", "flujo_neto"):
        if comp[k] is None:
            comp[k] = 0.0
            avisos.append(f"No encontré '{k}' en la columna importada.")
    return comp, avisos
