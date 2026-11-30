# -*- coding: utf-8 -*-
"""Perfil de empresa: qué cuentas van a qué línea y cómo se presentan.

Todo lo propio de una empresa (nombre, catálogo de cuentas, etiquetas, orden
de las líneas, formatos de presentación) vive en un JSON de perfil. El código
del núcleo no conoce ninguna empresa: otra empresa = otro perfil.
"""
from __future__ import annotations

import json
import pathlib

TIPOS_LINEA = {"cuentas", "resultado", "depreciacion", "patrimonio", "activo_depreciable"}


class ErrorPerfil(Exception):
    pass


def _es_ancestro(a: str, b: str) -> bool:
    """True si la cuenta a contiene a la b (a = 01-02, b = 01-02-01-003)."""
    return b.startswith(a + "-")


def cargar_perfil(ruta) -> dict:
    p = json.loads(pathlib.Path(ruta).read_text(encoding="utf-8"))
    validar_perfil(p)
    return p


def tipo_linea(linea: dict) -> str:
    return linea.get("tipo", "cuentas")


def validar_perfil(p: dict) -> None:
    for clave in ("empresa", "clases", "efectivo", "depreciacion", "lineas", "patrimonio", "formatos", "textos"):
        if clave not in p:
            raise ErrorPerfil(f"Al perfil le falta la sección '{clave}'.")

    ids = [l["id"] for l in p["lineas"]]
    if len(ids) != len(set(ids)):
        raise ErrorPerfil("Hay líneas del flujo con el mismo id.")
    for l in p["lineas"]:
        if tipo_linea(l) not in TIPOS_LINEA:
            raise ErrorPerfil(f"Línea '{l['id']}': tipo desconocido '{l.get('tipo')}'.")
        if tipo_linea(l) in ("cuentas", "activo_depreciable") and "cuentas" not in l:
            raise ErrorPerfil(f"Línea '{l['id']}': le falta la lista de cuentas.")
    for t in ("resultado", "depreciacion"):
        if sum(1 for l in p["lineas"] if tipo_linea(l) == t) != 1:
            raise ErrorPerfil(f"Debe haber exactamente una línea de tipo '{t}'.")

    lineas_patr = {l["id"] for l in p["lineas"] if tipo_linea(l) == "patrimonio"}
    comps = p["patrimonio"]["componentes"]
    if sum(1 for c in comps if c.get("recibe_traslado")) != 1:
        raise ErrorPerfil("Exactamente un componente del patrimonio debe recibir el traslado del resultado anterior.")
    for c in comps:
        if c["otros_en"] not in lineas_patr:
            raise ErrorPerfil(f"Componente '{c['id']}': otros_en='{c['otros_en']}' no es una línea de tipo patrimonio.")
    filas_otros = {f["id"] for f in p["patrimonio"]["filas_otros"]}
    if lineas_patr != filas_otros:
        raise ErrorPerfil("Las filas de 'otros movimientos' del patrimonio deben ser las mismas líneas de tipo patrimonio del flujo.")

    # Ninguna cuenta puede quedar en dos lugares (ni una cuenta y su subcuenta).
    asignadas = [(c, "efectivo") for c in p["efectivo"]]
    for l in p["lineas"]:
        asignadas += [(c, l["id"]) for c in l.get("cuentas", [])]
    for comp in comps:
        asignadas += [(c, "patrimonio:" + comp["id"]) for c in comp["cuentas"]]
    for i, (a, la) in enumerate(asignadas):
        for b, lb in asignadas[i + 1:]:
            if a == b or _es_ancestro(a, b) or _es_ancestro(b, a):
                raise ErrorPerfil(f"La cuenta {a} ({la}) y la {b} ({lb}) se cuentan dos veces.")

    orden = p["patrimonio"]["orden_filas"]
    esperadas = {"inicial", "traslado", "resultado", "final"} | {"otros:" + i for i in filas_otros}
    if set(orden) != esperadas or len(orden) != len(esperadas) or orden[0] != "inicial" or orden[-1] != "final":
        raise ErrorPerfil(f"patrimonio.orden_filas debe empezar en 'inicial', terminar en 'final' y tener una vez "
                          f"cada una de: {sorted(esperadas)}.")
    for clave in ("fecha", "flujo_neto", "saldo_inicial", "saldo_final", "segun_balanza", "diferencia"):
        if clave not in p["textos"]:
            raise ErrorPerfil(f"Falta textos.{clave}.")

    todas = set(ids)
    for f in p["formatos"]:
        if any(not s.get("subtotal") for s in f["secciones"]):
            raise ErrorPerfil(f"Formato '{f['id']}': cada sección necesita su subtotal.")
        usadas = [i for s in f["secciones"] for i in s["lineas"]]
        faltan, sobran = todas - set(usadas), set(usadas) - todas
        repetidas = {i for i in usadas if usadas.count(i) > 1}
        if faltan or sobran or repetidas:
            raise ErrorPerfil(f"Formato '{f['id']}': cada línea debe aparecer una vez "
                              f"(faltan {sorted(faltan)}, sobran {sorted(sobran)}, repetidas {sorted(repetidas)}).")
