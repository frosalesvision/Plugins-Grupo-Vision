# -*- coding: utf-8 -*-
"""Propone el perfil de una empresa a partir de su balanza de comprobación.

Lee los rubros del balance (por defecto, las cuentas de nivel 2: 01-01-07) y,
por las palabras de su descripción, sugiere a qué línea del flujo o a qué
columna del patrimonio va cada uno. Es solo una PROPUESTA: contabilidad la
confirma o la corrige (`asignar`) antes de escribir el perfil.

También completa un perfil existente: con `base`, solo propone las cuentas con
saldo que ese perfil todavía no asigna (por ejemplo, una cuenta nueva).
"""
from __future__ import annotations

import copy
import json
import pathlib
import re

from .balanza import Balanza, normalizar
from .perfil import tipo_linea, validar_perfil

PLANTILLA = pathlib.Path(__file__).resolve().parent.parent.parent / "perfiles" / "plantilla-niif.json"

# Orden importa: gana la primera regla que coincide.
REGLAS = {
    "activo": [
        ("efectivo", ["efectivo", "caja", "banco", "equivalente"]),
        ("cxc", ["por cobrar", "cliente", "incobrable", "deudor"]),
        ("inventario", ["inventario", "mercaderia", "mercancia", "existencia", "materia prima", "transito"]),
        ("proyectos", ["proyecto", "obra", "en proceso"]),
        ("anticipados", ["anticip", "prepagad"]),
        ("depositos", ["deposito", "garantia"]),
        ("inversiones", ["inversion", "valores negociables"]),
        ("intangibles", ["intangible", "software", "licencia", "plusvalia"]),
        ("ppe", ["propiedad", "planta", "equipo", "mobiliario", "vehiculo", "edificio", "terreno", "maquinaria",
                 "activo fijo"]),
    ],
    "pasivo": [
        ("impuestos", ["impuesto", "renta", "iva", "tribut", "retencion"]),
        ("relacionadas", ["relacionad", "afiliad", "casa matriz", "compania", "socio", "accionista"]),
        ("prestamos", ["prestamo", "financier", "bancari", "hipotec", "obligacion", "credito"]),
        ("provisiones", ["provision"]),
        ("cxp", ["por pagar", "proveedor", "acreedor", "diferido", "anticipo", "recibido", "acumulado", "salario",
                 "planilla", "vacaciones", "aguinaldo", "cargas sociales"]),
    ],
    "patrimonio": [
        ("resultado_periodo", ["resultado del periodo", "resultados del periodo", "utilidad del periodo",
                               "resultado del ejercicio", "utilidad del ejercicio", "perdida del ejercicio"]),
        ("aportes_adicionales", ["aport"]),
        ("capital", ["capital"]),
        ("reservas", ["reserva"]),
        ("acumulados", ["acumulad", "retenid", "ejercicios anteriores", "no distribuid"]),
        ("otras_partidas", ["superavit", "revaluacion", "transicion", "niif", "integral"]),
    ],
}
SIN = "sin asignar"


def _clase(desc: str) -> str:
    d = normalizar(desc)
    if d.startswith("activo"):
        return "activo"
    if d.startswith("pasivo"):
        return "pasivo"
    if "patrimonio" in d or d.startswith("capital"):
        return "patrimonio"
    return "resultados"


def _ancestro(a: str, b: str) -> bool:
    return b.startswith(a + "-")


def destinos(perfil: dict) -> dict:
    """id -> qué es: línea del flujo, columna del patrimonio, efectivo o ninguna."""
    d = {"efectivo": "efectivo", "ninguna": "no asignar"}
    for l in perfil["lineas"]:
        if tipo_linea(l) in ("cuentas", "activo_depreciable", "impuesto_renta"):
            d[l["id"]] = f"línea: {l['etiqueta']}"
    for c in perfil["patrimonio"]["componentes"]:
        d[c["id"]] = f"patrimonio: {c['etiqueta']}"
    return d


def _asignados(perfil: dict) -> dict:
    out = {c: "efectivo" for c in perfil.get("efectivo", [])}
    for l in perfil["lineas"]:
        for c in l.get("cuentas", []):
            out[c] = l["id"]
    for comp in perfil["patrimonio"]["componentes"]:
        for c in comp["cuentas"]:
            out[c] = comp["id"]
    return out


def proponer(bal: Balanza, base: dict | None = None, nivel: int = 2, asignar: dict | None = None):
    """Devuelve (perfil, filas, pendientes).

    filas: una por rubro del balance, con la sugerencia y el motivo.
    pendientes: textos con lo que contabilidad tiene que decidir antes de escribir.
    """
    nuevo = base is None
    perfil = copy.deepcopy(base) if base else json.loads(PLANTILLA.read_text(encoding="utf-8"))
    asignar = dict(asignar or {})
    validos = destinos(perfil)
    for cod, dest in asignar.items():
        if dest not in validos:
            raise ValueError(f"'{dest}' no es un destino válido para {cod}. Válidos: {', '.join(sorted(validos))}")

    # Clases y si cada grupo es corriente o no corriente
    nivel0 = {c: _clase(cta.descripcion) for c, cta in bal.cuentas.items() if "-" not in c}
    if nuevo:
        por_clase = {}
        for c, k in nivel0.items():
            por_clase.setdefault(k, []).append(c)
        faltan = [k for k in ("activo", "pasivo", "patrimonio") if len(por_clase.get(k, [])) != 1]
        if faltan:
            raise ValueError(f"No reconozco una sola cuenta de primer nivel para: {', '.join(faltan)}. "
                             f"Primer nivel encontrado: {', '.join(f'{c} {bal.descripcion(c)}' for c in nivel0)}")
        perfil["clases"] = {"activo": por_clase["activo"][0], "pasivo": por_clase["pasivo"][0],
                            "patrimonio": por_clase["patrimonio"][0], "resultados": sorted(por_clase.get("resultados", []))}
    clases = perfil["clases"]
    clase_de = {clases["activo"]: "activo", clases["pasivo"]: "pasivo", clases["patrimonio"]: "patrimonio"}

    ya = _asignados(perfil) if not nuevo else {}
    filas, pendientes = [], []
    for cod, cta in bal.cuentas.items():
        partes = cod.split("-")
        if len(partes) != nivel + 1 or partes[0] not in clase_de:
            continue
        if any(cod == a or _ancestro(a, cod) or _ancestro(cod, a) for a in ya):
            continue  # el perfil base ya la cubre
        clase = clase_de[partes[0]]
        grupo = bal.descripcion("-".join(partes[:2]))
        no_corriente = "no corriente" in normalizar(grupo)
        d = normalizar(cta.descripcion)
        sug, motivo, conf = SIN, "ninguna palabra conocida", "decidir"
        for dest, palabras in REGLAS[clase]:
            hit = next((p for p in palabras if p in d), None)
            if hit:
                sug, motivo, conf = dest, f"dice '{hit}'", "alta"
                break
        if clase == "pasivo" and no_corriente and sug in ("cxp", SIN) and "por pagar" in d:
            sug, motivo, conf = "prestamos", "por pagar a largo plazo: ¿préstamo o compañía relacionada?", "revisar"
        if sug == "resultado_periodo":
            sug, motivo, conf = SIN, "resultado del período: normalmente en cero en la balanza", "decidir" if cta.saldo else "info"
        if sug not in validos and sug != SIN:
            motivo, sug, conf = f"sería '{sug}', pero ese perfil no tiene esa línea", SIN, "decidir"
        if cod in asignar:
            sug, motivo, conf = asignar.pop(cod), "asignada a mano", "confirmada"
        if sug == SIN and not cta.saldo and conf == "decidir":
            conf = "info"  # sin saldo: puede quedar sin línea; si algún día tiene saldo, el cálculo avisa
        filas.append({"codigo": cod, "descripcion": cta.descripcion, "saldo": cta.saldo, "clase": clase,
                      "grupo": grupo, "destino": sug, "motivo": motivo, "confianza": conf})
    for cod, dest in asignar.items():  # asignaciones a cuentas que no son rubro (otro nivel)
        if cod not in bal.cuentas:
            raise ValueError(f"La cuenta {cod} no está en la balanza.")
        filas.append({"codigo": cod, "descripcion": bal.descripcion(cod), "saldo": bal.saldo(cod),
                      "clase": clase_de.get(cod.split("-")[0], "?"), "grupo": "", "destino": dest,
                      "motivo": "asignada a mano", "confianza": "confirmada"})

    # Volcar las asignaciones al perfil
    lineas = {l["id"]: l for l in perfil["lineas"]}
    comps = {c["id"]: c for c in perfil["patrimonio"]["componentes"]}
    for f in filas:
        dest = f["destino"]
        if dest in (SIN, "ninguna"):
            if f["confianza"] == "decidir":
                pendientes.append(f"{f['codigo']} {f['descripcion']} (saldo {f['saldo']:,.2f}): {f['motivo']}.")
            continue
        if dest == "efectivo":
            perfil["efectivo"].append(f["codigo"])
        elif dest in lineas:
            lineas[dest]["cuentas"].append(f["codigo"])
        else:
            comps[dest]["cuentas"].append(f["codigo"])

    if nuevo:
        _impuesto_renta(perfil, bal)
        _podar(perfil)
        _depreciacion(perfil, bal)
    if not perfil["efectivo"]:
        pendientes.append("No encontré la cuenta de efectivo (caja y bancos): ¿cuál es?")
    if not any(c.get("recibe_traslado") and c["cuentas"] for c in perfil["patrimonio"]["componentes"]):
        pendientes.append("No encontré la cuenta de resultados acumulados (recibe el resultado de cada cierre): ¿cuál es?")
    return perfil, filas, pendientes


def _podar(perfil: dict) -> None:
    """Saca las líneas y columnas que no quedaron con ninguna cuenta (perfil nuevo)."""
    pc = perfil["patrimonio"]
    pc["componentes"] = [c for c in pc["componentes"] if c["cuentas"] or c.get("recibe_traslado")]
    usadas = {c["otros_en"] for c in pc["componentes"]}
    vivas = []
    for l in perfil["lineas"]:
        t = tipo_linea(l)
        if t in ("cuentas", "activo_depreciable") and not l["cuentas"]:
            continue
        if t == "impuesto_renta" and not (l["cuentas"] and l.get("gasto")):
            continue
        if t == "patrimonio" and l["id"] not in usadas:
            continue
        vivas.append(l)
    perfil["lineas"] = vivas
    ids = {l["id"] for l in vivas}
    pc["filas_otros"] = [f for f in pc["filas_otros"] if f["id"] in ids]
    pc["orden_filas"] = [o for o in pc["orden_filas"] if not o.startswith("otros:") or o[6:] in ids]
    for f in perfil["formatos"]:
        for s in f["secciones"]:
            s["lineas"] = [i for i in s["lineas"] if i in ids]
        f["secciones"] = [s for s in f["secciones"] if s["lineas"]]


def _mas_altas(cands: list) -> list:
    return [c for c in cands if not any(_ancestro(o, c) for o in cands)]


def _depreciacion(perfil: dict, bal: Balanza) -> None:
    """Gasto por depreciación (y amortización) del estado de resultados, por línea de activo.

    Con gasto, el flujo usa el gasto (NIIF) y avisa si la depreciación acumulada se movió distinto
    (bajas o ventas). Sin gasto identificable, usa la variación de la depreciación acumulada.
    """
    dep = perfil["depreciacion"]
    activos = [l for l in perfil["lineas"] if tipo_linea(l) == "activo_depreciable"]
    dep["dentro_de"] = [c for l in activos for c in l["cuentas"]]
    resultados = perfil["clases"]["resultados"]
    cands = _mas_altas([c for c, cta in bal.cuentas.items()
                        if c.split("-")[0] in resultados and "-" in c
                        and re.search(r"depreciac|amortizac", normalizar(cta.descripcion))])
    dep["gasto"] = cands
    if not cands:
        dep["modo"] = "variacion"
        return
    if len(activos) > 1:
        intang = next((l for l in activos if l["id"] == "intangibles"), None)
        for l in activos:
            if l is intang:
                l["gasto_depreciacion"] = [c for c in cands if "amortiz" in normalizar(bal.descripcion(c))]
            else:
                l["gasto_depreciacion"] = [c for c in cands if "amortiz" not in normalizar(bal.descripcion(c))]


ISR = r"impuesto (sobre|de) (la )?renta|\bisr\b"
ISR_NO = r"emplead|salari|retenc|dieta|remesa|diferid"
# Pagos a cuenta del ISR (Costa Rica): pagos parciales (art. 22 LISR) y retención del 2 % del Estado (art. 23 g)
ISR_ANTICIPO = r"pagos? parcial|anticipo.*renta|pago a cuenta|renta.*anticip|parciales.*(isr|renta)|retencion.*(gobierno|estado|2 ?%)"


def _impuesto_renta(perfil: dict, bal: Balanza) -> None:
    """NIIF 7.17: el ISR pagado va aparte. Busca el gasto por ISR y sus cuentas de balance
    (ISR por pagar y pagos parciales); si no encuentra gasto y por pagar, la línea se quita."""
    linea = next((l for l in perfil["lineas"] if tipo_linea(l) == "impuesto_renta"), None)
    if not linea:
        return
    cl = perfil["clases"]
    desc = {c: normalizar(cta.descripcion) for c, cta in bal.cuentas.items()}
    gasto = _mas_altas([c for c, d in desc.items() if "-" in c and c.split("-")[0] in cl["resultados"]
                        and re.search(ISR, d) and not re.search(ISR_NO, d)])
    pasivo = _mas_altas([c for c, d in desc.items() if "-" in c and c.split("-")[0] == cl["pasivo"]
                         and re.search(ISR, d) and not re.search(ISR_NO, d)])
    activo = _mas_altas([c for c, d in desc.items() if "-" in c and c.split("-")[0] == cl["activo"]
                         and re.search(ISR_ANTICIPO, d)])
    if gasto and pasivo:
        linea["gasto"] = gasto
        linea["cuentas"] = pasivo + activo
        res = next(l for l in perfil["lineas"] if tipo_linea(l) == "resultado")
        res["etiqueta"] = "Resultado antes de impuesto sobre la renta"


def slug(texto: str) -> str:
    return re.sub(r"[^a-z0-9]+", "-", normalizar(texto)).strip("-") or "empresa"


def completar_y_validar(perfil: dict, empresa: str | None, subtitulo: str | None) -> dict:
    if empresa:
        perfil["empresa"]["nombre"] = empresa
        perfil["id"] = perfil.get("id") or slug(empresa)
    if subtitulo is not None:
        perfil["empresa"]["subtitulo"] = subtitulo
    validar_perfil(perfil)
    return perfil
