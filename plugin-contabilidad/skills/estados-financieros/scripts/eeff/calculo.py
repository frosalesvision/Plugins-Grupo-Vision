# -*- coding: utf-8 -*-
"""Estado de flujo de efectivo (método indirecto) y estado de cambios en el
patrimonio a partir de dos balanzas: la del cierre anterior y la actual.

Regla de fondo: el efecto en efectivo de cualquier cuenta de balance que no
sea efectivo es -(saldo actual - saldo anterior), con el signo de la balanza
(deudor +, acreedor -). Si todas las cuentas de balance quedan asignadas a una
línea, la suma de las líneas más el resultado da exactamente la variación del
efectivo; si alguna queda sin asignar, el flujo no cuadra y se avisa cuál.
"""
from __future__ import annotations

from dataclasses import dataclass, field

from .balanza import Balanza, normalizar
from .perfil import tipo_linea

TOL = 0.005  # medio céntimo


@dataclass
class FilaVariacion:
    codigo: str
    descripcion: str
    anterior: float | None
    actual: float | None
    linea: str | None
    efecto: float
    tipo: str = "cuenta"  # cuenta | efectivo | ajuste_depreciacion | traslado | resultado
    refs: list = field(default_factory=list)  # filas sintéticas: cuentas de las que sale el monto


@dataclass
class Verificacion:
    nombre: str
    nivel: str  # ok | aviso | error | nota
    detalle: str


@dataclass
class Resultado:
    perfil: dict
    anio: int | None
    mes: int | None
    anio_anterior: int | None
    mes_anterior: int | None
    mismo_anio: bool
    empresa_nueva: bool
    origen_actual: str
    origen_anterior: str
    lineas: dict
    efectivo_inicial: float
    efectivo_final: float
    flujo_neto: float
    resultado_periodo: float
    resultado_anterior: float
    depreciacion: float
    patrimonio: dict
    variaciones: list
    verificaciones: list = field(default_factory=list)
    comparativo: dict | None = None

    @property
    def errores(self) -> list:
        return [v for v in self.verificaciones if v.nivel == "error"]


def _ancestro(a: str, b: str) -> bool:
    return b.startswith(a + "-")


def _padres(codigos) -> dict:
    """Padre de cada cuenta = la cuenta existente más cercana que la contiene."""
    existentes = set(codigos)
    padre = {}
    for c in codigos:
        partes = c.split("-")
        padre[c] = None
        for n in range(len(partes) - 1, 0, -1):
            cand = "-".join(partes[:n])
            if cand in existentes:
                padre[c] = cand
                break
    return padre


def _fmt(v: float) -> str:
    return f"{v:,.2f}"


def calcular(perfil: dict, actual: Balanza, anterior: Balanza, comparativo: dict | None = None) -> Resultado:
    ver: list[Verificacion] = []
    clases = perfil["clases"]
    clases_balance = [clases["activo"], clases["pasivo"], clases["patrimonio"]]
    codigos = list(actual.cuentas) + [c for c in anterior.cuentas if c not in actual.cuentas]
    delta = {c: actual.saldo(c) - anterior.saldo(c) for c in codigos}
    desc = {c: actual.descripcion(c) or anterior.descripcion(c) for c in codigos}
    lineas_def = {l["id"]: l for l in perfil["lineas"]}
    id_resultado = next(l["id"] for l in perfil["lineas"] if tipo_linea(l) == "resultado")
    id_deprec = next(l["id"] for l in perfil["lineas"] if tipo_linea(l) == "depreciacion")

    # --- Período ---------------------------------------------------------
    # Mismo año (ej. noviembre -> diciembre): las cuentas de resultados son acumuladas del año, así que el
    # resultado del período es la diferencia y no hay traslado a resultados acumulados.
    empresa_nueva = not anterior.cuentas
    mismo_anio = bool(actual.anio and anterior.anio and actual.anio == anterior.anio) and not empresa_nueva
    if mismo_anio:
        if actual.mes and anterior.mes and actual.mes <= anterior.mes:
            ver.append(Verificacion("Períodos", "error",
                                    f"La balanza 'anterior' (mes {anterior.mes}) no es anterior a la actual (mes {actual.mes})."))
        else:
            ver.append(Verificacion("Períodos", "nota",
                                    f"Flujo dentro de {actual.anio}: del cierre del mes {anterior.mes} al del mes {actual.mes}."))
    elif actual.anio and anterior.anio and actual.anio != anterior.anio + 1:
        ver.append(Verificacion("Períodos", "aviso",
                                f"La balanza actual es de {actual.anio} y la anterior de {anterior.anio}; "
                                f"se esperaba el cierre de {actual.anio - 1}."))
    elif actual.mes and actual.mes != 12:
        ver.append(Verificacion("Períodos", "nota",
                                f"La balanza actual es al mes {actual.mes}: el flujo es acumulado del año hasta ese mes."))

    # --- Asignación de cuentas -------------------------------------------
    asignacion: dict[str, tuple[str | None, str]] = {}
    for c in perfil["efectivo"]:
        asignacion[c] = (None, "efectivo")
    for l in perfil["lineas"]:
        for c in l.get("cuentas", []):
            asignacion[c] = (l["id"], "cuenta")
    for comp in perfil["patrimonio"]["componentes"]:
        for c in comp["cuentas"]:
            asignacion[c] = (comp["otros_en"], "cuenta")

    dep_cfg = perfil["depreciacion"]
    frases = dep_cfg["descripcion_contiene"]
    frases = [normalizar(f) for f in ([frases] if isinstance(frases, str) else frases)]
    dep_cands = [c for c in codigos
                 if any(_ancestro(d, c) for d in dep_cfg["dentro_de"]) and any(f in normalizar(desc[c]) for f in frases)]
    dep_ctas = [c for c in dep_cands if not any(_ancestro(o, c) for o in dep_cands)]
    for c in dep_ctas:
        asignacion[c] = (id_deprec, "cuenta")
    depreciables = {l["id"]: l["cuentas"] for l in perfil["lineas"] if tipo_linea(l) == "activo_depreciable"}
    dep_por_linea = {lid: [] for lid in depreciables}
    for c in dep_ctas:
        dueno = [lid for lid, ctas in depreciables.items() if any(_ancestro(a, c) for a in ctas)]
        if not dueno:
            ver.append(Verificacion("Depreciación", "error",
                                    f"La cuenta {c} ({desc[c]}) es depreciación acumulada pero no está dentro de "
                                    f"ninguna línea de activo depreciable: se contaría dos veces."))
        else:
            dep_por_linea[dueno[0]].append(c)

    # --- Filas de variaciones (todas las cuentas, para auditar) ----------
    filas: list[FilaVariacion] = []
    for c in codigos:
        linea, tipo = asignacion.get(c, (None, "cuenta"))
        efecto = -delta[c] if (linea is not None) else 0.0
        filas.append(FilaVariacion(c, desc[c], anterior.saldo(c), actual.saldo(c), linea, efecto, tipo))

    # Resultado del período (no es una cuenta de balance: sale de las clases de resultados)
    res_act = -sum(actual.saldo(c) for c in clases["resultados"])
    res_ant = -sum(anterior.saldo(c) for c in clases["resultados"])
    res_per = res_act - res_ant if mismo_anio else res_act
    traslado = 0.0 if mismo_anio else res_ant
    filas.append(FilaVariacion("(resultado)", "Resultado del período: clases " + ", ".join(clases["resultados"])
                               + (" (variación dentro del año)" if mismo_anio else ""),
                               None, None, id_resultado, res_per, "resultado", list(clases["resultados"])))
    # La depreciación ya está dentro de la variación neta del activo: se le resta para dejar solo compras/ventas
    dep_total = 0.0
    for lid, ctas in dep_por_linea.items():
        d = -sum(delta[c] for c in ctas)
        dep_total += d
        filas.append(FilaVariacion("(ajuste)", f"Depreciación incluida en {lineas_def[lid]['etiqueta']}",
                                   None, None, lid, -d, "ajuste_depreciacion", list(ctas)))
    # El traslado del resultado anterior a resultados acumulados no es efectivo
    comp_traslado = next(c for c in perfil["patrimonio"]["componentes"] if c.get("recibe_traslado"))
    if not mismo_anio:
        filas.append(FilaVariacion("(traslado)", f"Traslado del resultado {anterior.anio or 'anterior'} a "
                                   f"{comp_traslado['etiqueta']} (no es efectivo)",
                                   None, None, comp_traslado["otros_en"], -res_ant, "traslado",
                                   list(clases["resultados"])))

    lineas = {l["id"]: 0.0 for l in perfil["lineas"]}
    for f in filas:
        if f.linea is not None:
            lineas[f.linea] += f.efecto

    ef_ini = sum(anterior.saldo(c) for c in perfil["efectivo"])
    ef_fin = sum(actual.saldo(c) for c in perfil["efectivo"])
    neto = sum(lineas.values())

    # --- Patrimonio ------------------------------------------------------
    comps = perfil["patrimonio"]["componentes"]
    ini = {c["id"]: -sum(anterior.saldo(x) for x in c["cuentas"]) for c in comps}
    fin = {c["id"]: -sum(actual.saldo(x) for x in c["cuentas"]) for c in comps}
    tras = {c["id"]: (traslado if c.get("recibe_traslado") else 0.0) for c in comps}
    otros = {c["id"]: fin[c["id"]] - ini[c["id"]] - tras[c["id"]] for c in comps}
    otros_fila = {f["id"]: {c["id"]: (otros[c["id"]] if c["otros_en"] == f["id"] else 0.0) for c in comps}
                  for f in perfil["patrimonio"]["filas_otros"]}
    patrimonio = {
        "componentes": [{"id": c["id"], "etiqueta": c["etiqueta"], "cuentas": c["cuentas"]} for c in comps],
        "inicial": ini, "traslado": tras, "otros": otros_fila, "final": fin,
        "resultado": {"inicial": res_ant, "traslado": -traslado if traslado else 0.0, "periodo": res_per, "final": res_act},
        "total_inicial": sum(ini.values()) + res_ant,
        "total_final": sum(fin.values()) + res_act,
    }

    # --- Verificaciones --------------------------------------------------
    if empresa_nueva:
        ver.append(Verificacion("Empresa nueva", "nota",
                                "Sin saldos anteriores: todo empieza en cero. El capital aportado aparece como aporte "
                                "(financiamiento) y el efectivo inicial es 0."))
    for nombre, b in (("actual", actual),) + ((() if empresa_nueva else (("anterior", anterior),))):
        nivel0 = [c for c in b.cuentas if "-" not in c]
        s = sum(b.saldo(c) for c in nivel0)
        if not nivel0:
            ver.append(Verificacion(f"Balanza {nombre} cuadra", "aviso", "No trae cuentas de primer nivel; no se pudo comprobar."))
        elif abs(s) > TOL:
            ver.append(Verificacion(f"Balanza {nombre} cuadra", "error",
                                    f"La suma de las clases da {_fmt(s)} en vez de 0: la balanza no cuadra."))
        else:
            ver.append(Verificacion(f"Balanza {nombre} cuadra", "ok", "Débitos = créditos."))

    mapeadas = set(asignacion)
    sin_linea = []
    for c in codigos:
        if c.split("-")[0] not in clases_balance or "-" not in c:
            continue
        if abs(actual.saldo(c)) <= TOL and abs(anterior.saldo(c)) <= TOL:
            continue
        cubierta = c in mapeadas or any(_ancestro(m, c) for m in mapeadas)
        agrupa = any(_ancestro(c, m) for m in mapeadas)
        if not cubierta and not agrupa:
            sin_linea.append(c)
    if sin_linea:
        ver.append(Verificacion("Cuentas clasificadas", "error",
                                "Estas cuentas de balance tienen saldo y no están asignadas a ninguna línea "
                                "(hay que decir a cuál van en el perfil): "
                                + "; ".join(f"{c} {desc[c]} (ant. {_fmt(anterior.saldo(c))}, act. {_fmt(actual.saldo(c))})"
                                            for c in sin_linea)))
    else:
        ver.append(Verificacion("Cuentas clasificadas", "ok", "Todas las cuentas de balance con saldo tienen línea."))

    dif = ef_ini + neto - ef_fin
    if abs(dif) > TOL:
        ver.append(Verificacion("Flujo cuadra con el efectivo", "error",
                                f"Inicial {_fmt(ef_ini)} + flujo {_fmt(neto)} = {_fmt(ef_ini + neto)}, "
                                f"pero el efectivo de la balanza es {_fmt(ef_fin)} (diferencia {_fmt(dif)})."))
    else:
        ver.append(Verificacion("Flujo cuadra con el efectivo", "ok",
                                f"{_fmt(ef_ini)} + {_fmt(neto)} = {_fmt(ef_fin)}."))

    gasto = sum(actual.saldo(c) - (anterior.saldo(c) if mismo_anio else 0.0) for c in dep_cfg.get("gasto", []))
    if dep_cfg.get("gasto"):
        if abs(gasto - dep_total) > TOL:
            ver.append(Verificacion("Depreciación = gasto del período", "aviso",
                                    f"La variación de las depreciaciones acumuladas da {_fmt(dep_total)} y el gasto "
                                    f"por depreciación es {_fmt(gasto)} (diferencia {_fmt(dep_total - gasto)}). "
                                    f"Puede haber ventas o bajas de activos: confirmar con contabilidad."))
        else:
            ver.append(Verificacion("Depreciación = gasto del período", "ok", f"{_fmt(dep_total)} en ambos."))

    movidos = [(f["etiqueta"], c["etiqueta"], otros_fila[f["id"]][c["id"]])
               for f in perfil["patrimonio"]["filas_otros"] for c in comps
               if abs(otros_fila[f["id"]][c["id"]]) > TOL]
    if movidos:
        ver.append(Verificacion("Movimientos de patrimonio", "aviso",
                                "Hay movimientos de patrimonio aparte del resultado y su traslado; confirmar qué son "
                                "(aportes, dividendos, ajustes de períodos anteriores): "
                                + "; ".join(f"{e} / {c}: {_fmt(v)}" for e, c, v in movidos)))
    else:
        ver.append(Verificacion("Movimientos de patrimonio", "ok", "Solo el resultado del período y el traslado del anterior."))
    if not mismo_anio and not empresa_nueva and abs(res_ant) <= TOL:
        ver.append(Verificacion("Balanza anterior", "nota",
                                "Las cuentas de resultados de la balanza anterior están en cero: parece tomada después "
                                "del cierre. El traslado del resultado anterior sale en 0."))

    padre = _padres(codigos)
    hijos: dict[str, list] = {}
    for c, p in padre.items():
        if p:
            hijos.setdefault(p, []).append(c)
    huecos = []
    for nombre, b in (("actual", actual), ("anterior", anterior)):
        for p, hs in hijos.items():
            dif_h = b.saldo(p) - sum(b.saldo(h) for h in hs)
            if abs(dif_h) > TOL:
                huecos.append(f"{p} {desc[p]} ({nombre}): {_fmt(dif_h)} no está en ninguna subcuenta")
    if huecos:
        ver.append(Verificacion("Totales vs subcuentas", "aviso",
                                "El cálculo usa los totales de cada rubro, así que no afecta las cifras, pero en el "
                                "reporte hay montos que no aparecen en ninguna subcuenta (¿cuentas nuevas que el reporte "
                                "no lista?): " + "; ".join(huecos)))
    else:
        ver.append(Verificacion("Totales vs subcuentas", "ok", "Cada total coincide con la suma de sus subcuentas."))

    for n in perfil.get("notas", []):
        ver.append(Verificacion("Pendiente con contabilidad", "nota", n))

    return Resultado(
        perfil=perfil, anio=actual.anio, mes=actual.mes, anio_anterior=anterior.anio, mes_anterior=anterior.mes,
        origen_actual=actual.origen, origen_anterior=anterior.origen,
        lineas=lineas, efectivo_inicial=ef_ini, efectivo_final=ef_fin, flujo_neto=neto,
        resultado_periodo=res_per, resultado_anterior=res_ant, depreciacion=dep_total, mismo_anio=mismo_anio, empresa_nueva=empresa_nueva,
        patrimonio=patrimonio, variaciones=filas, verificaciones=ver, comparativo=comparativo,
    )
