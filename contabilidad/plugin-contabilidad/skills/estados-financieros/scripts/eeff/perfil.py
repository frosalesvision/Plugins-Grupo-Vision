# -*- coding: utf-8 -*-
"""Perfil de empresa: qué cuentas van a qué línea y cómo se presentan.

Todo lo propio de una empresa (nombre, catálogo de cuentas, etiquetas, orden
de las líneas, formatos de presentación) vive en un JSON de perfil. El código
del núcleo no conoce ninguna empresa: otra empresa = otro perfil.
"""
from __future__ import annotations

import json
import pathlib

TIPOS_LINEA = {"cuentas", "resultado", "depreciacion", "patrimonio", "activo_depreciable", "impuesto_renta",
               "ajuste_tipo_cambio", "efecto_tipo_cambio"}
MODOS_DEPRECIACION = {"gasto", "variacion"}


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
        if tipo_linea(l) in ("cuentas", "activo_depreciable", "impuesto_renta") and "cuentas" not in l:
            raise ErrorPerfil(f"Línea '{l['id']}': le falta la lista de cuentas.")
        if tipo_linea(l) == "impuesto_renta" and not l.get("gasto"):
            raise ErrorPerfil(f"Línea '{l['id']}': el impuesto sobre la renta necesita su cuenta de gasto ('gasto').")
    if sum(1 for l in p["lineas"] if tipo_linea(l) == "impuesto_renta") > 1:
        raise ErrorPerfil("Solo puede haber una línea de impuesto sobre la renta.")
    # Tipo de cambio (NIIF 7.13): un ajuste en operación y su línea de efecto, siempre juntos
    aj = [l for l in p["lineas"] if tipo_linea(l) == "ajuste_tipo_cambio"]
    ef = [l for l in p["lineas"] if tipo_linea(l) == "efecto_tipo_cambio"]
    if len(aj) > 1 or len(ef) > 1 or len(aj) != len(ef):
        raise ErrorPerfil("El efecto del tipo de cambio lleva exactamente una línea 'ajuste_tipo_cambio' y una 'efecto_tipo_cambio'.")
    if aj and not aj[0].get("cuentas_resultado"):
        raise ErrorPerfil(f"Línea '{aj[0]['id']}': faltan las cuentas de diferencial cambiario ('cuentas_resultado').")
    modo = p["depreciacion"].get("modo", "variacion")
    if modo not in MODOS_DEPRECIACION:
        raise ErrorPerfil(f"depreciacion.modo debe ser uno de {sorted(MODOS_DEPRECIACION)}.")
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

    # Una cuenta no puede estar en dos lugares. Una SUBcuenta de un rubro asignado sí puede ir a otra línea
    # (ej. el ISR por pagar dentro de "impuestos por pagar"): el rubro se queda con el resto.
    asignadas = [(c, "efectivo") for c in p["efectivo"]]
    for l in p["lineas"]:
        asignadas += [(c, l["id"]) for c in l.get("cuentas", [])]
    for comp in comps:
        asignadas += [(c, "patrimonio:" + comp["id"]) for c in comp["cuentas"]]
    vistas: dict = {}
    for c, donde in asignadas:
        if c in vistas and vistas[c] != donde:
            raise ErrorPerfil(f"La cuenta {c} está en dos lugares: {vistas[c]} y {donde}.")
        if c in vistas:
            raise ErrorPerfil(f"La cuenta {c} está dos veces en {donde}.")
        vistas[c] = donde
    for c, donde in asignadas:
        for e in p["efectivo"]:
            if donde != "efectivo" and _es_ancestro(e, c):
                raise ErrorPerfil(f"La cuenta {c} ({donde}) está dentro del efectivo ({e}).")
            if donde != "efectivo" and _es_ancestro(c, e):
                raise ErrorPerfil(f"La cuenta {c} ({donde}) contiene al efectivo ({e}).")

    orden = p["patrimonio"]["orden_filas"]
    esperadas = {"inicial", "traslado", "resultado", "final"} | {"otros:" + i for i in filas_otros}
    if set(orden) != esperadas or len(orden) != len(esperadas) or orden[0] != "inicial" or orden[-1] != "final":
        raise ErrorPerfil(f"patrimonio.orden_filas debe empezar en 'inicial', terminar en 'final' y tener una vez "
                          f"cada una de: {sorted(esperadas)}.")
    for clave in ("fecha", "flujo_neto", "saldo_inicial", "saldo_final", "segun_balanza", "diferencia"):
        if clave not in p["textos"]:
            raise ErrorPerfil(f"Falta textos.{clave}.")

    id_efecto = ef[0]["id"] if ef else None
    todas = set(ids) - ({id_efecto} if id_efecto else set())
    for f in p["formatos"]:
        if id_efecto and f.get("efecto_cambiario") != id_efecto:
            raise ErrorPerfil(f"Formato '{f['id']}': falta \"efecto_cambiario\": \"{id_efecto}\" (va aparte, antes del saldo inicial).")
        if any(not s.get("subtotal") for s in f["secciones"]):
            raise ErrorPerfil(f"Formato '{f['id']}': cada sección necesita su subtotal.")
        if f["secciones"] and f["secciones"][0].get("acumula"):
            raise ErrorPerfil(f"Formato '{f['id']}': la primera sección no puede acumular una anterior.")
        usadas = [i for s in f["secciones"] for i in s["lineas"]]
        faltan, sobran = todas - set(usadas), set(usadas) - todas
        repetidas = {i for i in usadas if usadas.count(i) > 1}
        if faltan or sobran or repetidas:
            raise ErrorPerfil(f"Formato '{f['id']}': cada línea debe aparecer una vez "
                              f"(faltan {sorted(faltan)}, sobran {sorted(sobran)}, repetidas {sorted(repetidas)}).")
