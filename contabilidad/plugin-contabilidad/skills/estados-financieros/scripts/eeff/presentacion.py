# -*- coding: utf-8 -*-
"""Cómo se presentan los estados: las filas del flujo (títulos, líneas,
subtotales, flujo neto, efecto del tipo de cambio, saldos) y del patrimonio,
con sus valores por columna.

Lo usan la vista previa, el Excel y el PDF, para que los tres muestren lo
mismo. Una sección con "acumula": true suma el subtotal de la sección anterior
(ej. "Efectivo generado por las operaciones" y, debajo, el impuesto pagado para
llegar a "Efectivo neto de actividades de operación").

Columnas: el mes (si se pidió), el acumulado del año y el año anterior (si hay
comparativo). Cada columna dice de dónde salen sus cifras ("fuente"): del mes,
del acumulado o valores fijos del comparativo.
"""
from __future__ import annotations

import calendar

MESES_ES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto",
            "septiembre", "octubre", "noviembre", "diciembre"]
MESES_CORTOS = ["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Set", "Oct", "Nov", "Dic"]


def fecha_larga(anio, mes) -> str:
    if not anio:
        return "(fecha desconocida)"
    mes = mes or 12
    return f"{calendar.monthrange(anio, mes)[1]} de {MESES_ES[mes - 1]} de {anio}"


def _r(v: float) -> float:
    return 0.0 if abs(v) < 0.005 else v


def etiquetas(perfil: dict, formato: dict) -> dict:
    e = {l["id"]: l["etiqueta"] for l in perfil["lineas"]}
    e.update(formato.get("etiquetas", {}))
    return e


def columna(titulo: str, lineas: dict, efectivo_inicial: float, efectivo_final: float, fuente: str = "valores") -> dict:
    return {"titulo": titulo, "lineas": lineas, "efectivo_inicial": efectivo_inicial,
            "efectivo_final": efectivo_final, "fuente": fuente}


def titulo_acumulado(res) -> str:
    if res.del_mes is not None or (res.mes and res.mes != 12):
        return f"Ene–{MESES_CORTOS[(res.mes or 12) - 1]} {res.anio or ''}".strip()
    return str(res.anio or "")


def columnas_de(res) -> list:
    """Mes (si hay), acumulado del año y, si hay, el comparativo del año anterior."""
    cols = []
    if res.del_mes is not None:
        m = res.del_mes
        cols.append(columna(f"{MESES_CORTOS[(m.mes or 1) - 1]} {m.anio or ''}".strip(), m.lineas,
                            m.efectivo_inicial, m.efectivo_final, "mes"))
    cols.append(columna(titulo_acumulado(res), res.lineas, res.efectivo_inicial, res.efectivo_final, "acumulado"))
    if res.comparativo:
        c = res.comparativo
        cols.append(columna(str(c["anio"]), c["lineas"], c["efectivo_inicial"], c["efectivo_final"], "valores"))
    return cols


def filas_flujo(perfil: dict, formato: dict, columnas: list) -> list:
    """Lista de filas: {k, texto, id?, suma? (índices de filas que suma), ref?, vals (uno por columna)}.

    k: titulo | linea | subtotal | neto | efecto | inicial | final | balanza | diferencia
    """
    et = etiquetas(perfil, formato)
    t = perfil["textos"]
    n = len(columnas)
    filas: list = []
    neto_de: list = []
    prev_sub = None

    def suma(indices):
        return [_r(sum(filas[i]["vals"][j] for i in indices)) for j in range(n)]

    for s in formato["secciones"]:
        if s.get("titulo"):
            filas.append({"k": "titulo", "texto": s["titulo"], "vals": [None] * n})
        idx = []
        for lid in s["lineas"]:
            filas.append({"k": "linea", "texto": et[lid], "id": lid,
                          "vals": [c["lineas"].get(lid, 0.0) for c in columnas]})
            idx.append(len(filas) - 1)
        de = idx + ([prev_sub] if s.get("acumula") and prev_sub is not None else [])
        filas.append({"k": "subtotal", "texto": s["subtotal"], "suma": de, "vals": suma(de)})
        if s.get("acumula") and neto_de and neto_de[-1] == prev_sub:
            neto_de.pop()  # el subtotal anterior ya está dentro de este
        prev_sub = len(filas) - 1
        neto_de.append(prev_sub)
    filas.append({"k": "neto", "texto": t["flujo_neto"], "suma": neto_de, "vals": suma(neto_de)})
    i_neto = len(filas) - 1
    al_final = [i_neto]
    if formato.get("efecto_cambiario"):
        lid = formato["efecto_cambiario"]
        filas.append({"k": "efecto", "texto": et[lid], "id": lid, "vals": [c["lineas"].get(lid, 0.0) for c in columnas]})
        al_final.append(len(filas) - 1)
    filas.append({"k": "inicial", "texto": t["saldo_inicial"], "vals": [c["efectivo_inicial"] for c in columnas]})
    al_final.append(len(filas) - 1)
    filas.append({"k": "final", "texto": t["saldo_final"], "suma": al_final,
                  "vals": [sum(filas[i]["vals"][j] for i in al_final) for j in range(n)]})
    i_fin = len(filas) - 1
    filas.append({"k": "balanza", "texto": t["segun_balanza"], "vals": [c["efectivo_final"] for c in columnas]})
    filas.append({"k": "diferencia", "texto": t["diferencia"], "ref": [i_fin, len(filas) - 1],
                  "vals": [_r(filas[i_fin]["vals"][j] - filas[-1]["vals"][j]) for j in range(n)]})
    return filas


def filas_patrimonio(res) -> tuple:
    """(encabezados, filas) del estado de cambios en el patrimonio: filas = [(texto, [valores], total, negrita)]."""
    pc = res.perfil["patrimonio"]
    pt = res.patrimonio
    comps = pt["componentes"]
    enc = [c["etiqueta"] for c in comps] + [pc["etiqueta_resultado"], "TOTAL"]
    textos = {**pc["filas"], **{"otros:" + f["id"]: f["etiqueta"] for f in pc["filas_otros"]}}
    if res.empresa_nueva:
        textos["inicial"] = pc["filas"].get("inicial_empresa_nueva", "Saldo al inicio de operaciones")
    fechas = {"fecha": fecha_larga(res.anio, res.mes), "fecha_anterior": fecha_larga(res.anio_anterior, res.mes_anterior)}
    filas = []
    for clave in pc["orden_filas"]:
        if clave == "inicial":
            vals = [pt["inicial"][c["id"]] for c in comps] + [pt["resultado"]["inicial"]]
        elif clave == "traslado":
            vals = [pt["traslado"][c["id"]] for c in comps] + [pt["resultado"]["traslado"]]
        elif clave == "resultado":
            vals = [0.0 for _ in comps] + [pt["resultado"]["periodo"]]
        elif clave.startswith("otros:"):
            vals = [pt["otros"][clave[6:]][c["id"]] for c in comps] + [0.0]
        else:
            vals = [pt["final"][c["id"]] for c in comps] + [pt["resultado"]["final"]]
        filas.append((textos[clave].format(**fechas), vals, sum(vals), clave in ("inicial", "final")))
    return enc, filas


def bloques_patrimonio(res) -> list:
    """[(título del bloque o None, resultado)]: con mes, primero el del mes y después el acumulado."""
    if res.del_mes is None:
        return [(None, res)]
    m = res.del_mes
    nombre_mes = f"{MESES_ES[(m.mes or 1) - 1]} de {m.anio}"
    return [(f"Movimiento del mes de {nombre_mes}", m),
            (f"Acumulado del 1 de enero al {fecha_larga(res.anio, res.mes)}", res)]
