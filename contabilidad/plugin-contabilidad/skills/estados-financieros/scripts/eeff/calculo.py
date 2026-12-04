# -*- coding: utf-8 -*-
"""Estado de flujo de efectivo (método indirecto) y estado de cambios en el
patrimonio a partir de dos balanzas: la del cierre anterior y la actual.

Regla de fondo: el efecto en efectivo de cualquier cuenta de balance que no
sea efectivo es -(saldo actual - saldo anterior), con el signo de la balanza
(deudor +, acreedor -). Si todas las cuentas de balance quedan asignadas a una
línea, la suma de las líneas más el resultado da exactamente la variación del
efectivo; si alguna queda sin asignar, el flujo no cuadra y se avisa cuál.

Una subcuenta puede ir a otra línea que su rubro (ej. el ISR por pagar, dentro
de "impuestos por pagar", va a "impuesto sobre la renta pagado"): el rubro se
queda con su variación menos la de esa subcuenta.

Partidas que no son cuentas de balance (filas "sintéticas", todas visibles en
la hoja Variaciones del Excel):
- el resultado del período (clases de resultados);
- con modo de depreciación "gasto" (NIIF): el gasto por depreciación del
  estado de resultados se suma en operación y se resta del activo;
- con línea de impuesto sobre la renta (NIIF 7.17): el gasto por ISR se suma
  al resultado (queda "antes de impuesto") y se resta en la línea de ISR
  pagado, que así muestra lo pagado en efectivo;
- el traslado del resultado anterior a resultados acumulados.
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
    tipo: str = "cuenta"  # cuenta | efectivo | sintetica
    refs: list = field(default_factory=list)    # sintéticas: cuentas de las que sale el monto
    resta: list = field(default_factory=list)   # cuentas: subcuentas que van a otra línea
    columna: str | None = None                  # sintéticas: actual | anterior | variacion
    signo: int = 1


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
    isr_gasto: float
    patrimonio: dict
    variaciones: list
    verificaciones: list = field(default_factory=list)
    comparativo: dict | None = None
    efecto_cambiario: float = 0.0          # ganancia (+) o pérdida (-) por tipo de cambio sobre el efectivo
    del_mes: "Resultado | None" = None     # el flujo solo del último mes, junto al acumulado del año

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


def _limpio(v: float) -> float:
    return 0.0 if abs(v) < TOL else v


def calcular(perfil: dict, actual: Balanza, anterior: Balanza, comparativo: dict | None = None,
             notas: bool = True) -> Resultado:
    ver: list[Verificacion] = []
    clases = perfil["clases"]
    clases_balance = [clases["activo"], clases["pasivo"], clases["patrimonio"]]
    codigos = list(actual.cuentas) + [c for c in anterior.cuentas if c not in actual.cuentas]
    delta = {c: actual.saldo(c) - anterior.saldo(c) for c in codigos}
    desc = {c: actual.descripcion(c) or anterior.descripcion(c) for c in codigos}
    lineas_def = {l["id"]: l for l in perfil["lineas"]}
    id_resultado = next(l["id"] for l in perfil["lineas"] if tipo_linea(l) == "resultado")
    id_deprec = next(l["id"] for l in perfil["lineas"] if tipo_linea(l) == "depreciacion")
    linea_isr = next((l for l in perfil["lineas"] if tipo_linea(l) == "impuesto_renta"), None)
    linea_tc = next((l for l in perfil["lineas"] if tipo_linea(l) == "ajuste_tipo_cambio"), None)
    linea_ef = next((l for l in perfil["lineas"] if tipo_linea(l) == "efecto_tipo_cambio"), None)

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

    col_res = "variacion" if mismo_anio else "actual"   # de dónde sale lo del período en cuentas de resultados

    def del_periodo(cuentas) -> float:
        return sum(actual.saldo(c) - (anterior.saldo(c) if mismo_anio else 0.0) for c in cuentas)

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
    modo_dep = dep_cfg.get("modo", "variacion")
    frases = dep_cfg["descripcion_contiene"]
    frases = [normalizar(f) for f in ([frases] if isinstance(frases, str) else frases)]
    dep_cands = [c for c in codigos
                 if any(_ancestro(d, c) for d in dep_cfg["dentro_de"]) and any(f in normalizar(desc[c]) for f in frases)]
    dep_ctas = [c for c in dep_cands if not any(_ancestro(o, c) for o in dep_cands)]
    depreciables = {l["id"]: l for l in perfil["lineas"] if tipo_linea(l) == "activo_depreciable"}
    dep_por_linea = {lid: [] for lid in depreciables}
    for c in dep_ctas:
        dueno = [lid for lid, l in depreciables.items() if any(_ancestro(a, c) for a in l["cuentas"])]
        if not dueno:
            ver.append(Verificacion("Depreciación", "error",
                                    f"La cuenta {c} ({desc[c]}) es depreciación acumulada pero no está dentro de "
                                    f"ninguna línea de activo depreciable."))
        else:
            dep_por_linea[dueno[0]].append(c)
    gasto_por_linea = {}
    for lid, l in depreciables.items():
        g = l.get("gasto_depreciacion") or (dep_cfg.get("gasto", []) if len(depreciables) == 1 else [])
        gasto_por_linea[lid] = g if modo_dep == "gasto" else []
        if modo_dep == "variacion" or not g:
            if modo_dep == "gasto":
                ver.append(Verificacion("Depreciación", "nota",
                                        f"{l['etiqueta']}: sin cuenta de gasto por depreciación en el perfil; se usa la "
                                        f"variación de la depreciación acumulada."))
            for c in dep_por_linea[lid]:
                asignacion[c] = (id_deprec, "cuenta")

    # Subcuentas asignadas dentro de otra cuenta asignada: el padre se queda con el resto
    mapeadas = set(asignacion)
    hijos_asig: dict[str, list] = {}
    for c in mapeadas:
        partes = c.split("-")
        for n in range(len(partes) - 1, 0, -1):
            p = "-".join(partes[:n])
            if p in mapeadas:
                hijos_asig.setdefault(p, []).append(c)
                break

    # --- Filas de variaciones (todas las cuentas, para auditar) ----------
    filas: list[FilaVariacion] = []
    for c in codigos:
        linea, tipo = asignacion.get(c, (None, "cuenta"))
        resta = sorted(h for h in hijos_asig.get(c, []) if h in delta) if linea is not None else []
        efecto = -(delta[c] - sum(delta[h] for h in resta)) if linea is not None else 0.0
        filas.append(FilaVariacion(c, desc[c], anterior.saldo(c), actual.saldo(c), linea, efecto, tipo, resta=resta))

    def sintetica(codigo, texto, linea, efecto, refs, columna, signo):
        filas.append(FilaVariacion(codigo, texto, None, None, linea, efecto, "sintetica", list(refs), [], columna, signo))

    res_act = -sum(actual.saldo(c) for c in clases["resultados"])
    res_ant = -sum(anterior.saldo(c) for c in clases["resultados"])
    res_per = res_act - res_ant if mismo_anio else res_act
    traslado = 0.0 if mismo_anio else res_ant
    sintetica("(resultado)", "Resultado del período: clases " + ", ".join(clases["resultados"])
              + (" (variación dentro del año)" if mismo_anio else ""), id_resultado, res_per,
              clases["resultados"], col_res, -1)

    isr_gasto = 0.0
    if linea_isr:
        isr_gasto = del_periodo(linea_isr["gasto"])
        sintetica("(impuesto)", "Gasto por impuesto sobre la renta del período: se suma al resultado (no es efectivo)",
                  id_resultado, isr_gasto, linea_isr["gasto"], col_res, 1)
        sintetica("(impuesto)", f"Gasto por impuesto sobre la renta del período: se resta en '{linea_isr['etiqueta']}'",
                  linea_isr["id"], -isr_gasto, linea_isr["gasto"], col_res, -1)

    # Tipo de cambio (NIIF 7.13): si el diferencial cambiario solo se registra contra el efectivo en moneda
    # extranjera, no es un flujo: se quita del resultado y se muestra aparte como efecto sobre el efectivo.
    efecto_tc = 0.0
    if linea_tc:
        perdida = del_periodo(linea_tc["cuentas_resultado"])  # signo de balanza: + = pérdida neta
        efecto_tc = -perdida
        sintetica("(tipo de cambio)", "Diferencial cambiario del período: no es efectivo, se quita del resultado",
                  linea_tc["id"], perdida, linea_tc["cuentas_resultado"], col_res, 1)
        sintetica("(tipo de cambio)", "Efecto del tipo de cambio sobre el efectivo en moneda extranjera",
                  linea_ef["id"], -perdida, linea_tc["cuentas_resultado"], col_res, -1)

    dep_total, dep_var_total = 0.0, 0.0
    for lid in depreciables:
        dep_var = -sum(delta[c] for c in dep_por_linea[lid])
        dep_var_total += dep_var
        g_ctas = gasto_por_linea[lid]
        if g_ctas:
            g = del_periodo(g_ctas)
            dep_total += g
            sintetica("(depreciación)", f"Gasto por depreciación del período ({lineas_def[lid]['etiqueta']}): no es efectivo",
                      id_deprec, g, g_ctas, col_res, 1)
            sintetica("(depreciación)", f"Depreciación del período, ya incluida en la variación de '{lineas_def[lid]['etiqueta']}'",
                      lid, -g, g_ctas, col_res, -1)
        else:
            dep_total += dep_var

    comp_traslado = next(c for c in perfil["patrimonio"]["componentes"] if c.get("recibe_traslado"))
    if not mismo_anio:
        sintetica("(traslado)", f"Traslado del resultado {anterior.anio or 'anterior'} a "
                  f"{comp_traslado['etiqueta']} (no es efectivo)", comp_traslado["otros_en"], -res_ant,
                  clases["resultados"], "anterior", 1)

    lineas = {l["id"]: 0.0 for l in perfil["lineas"]}
    for f in filas:
        if f.linea is not None:
            lineas[f.linea] += f.efecto
    lineas = {k: _limpio(v) for k, v in lineas.items()}

    ef_ini = sum(anterior.saldo(c) for c in perfil["efectivo"])
    ef_fin = sum(actual.saldo(c) for c in perfil["efectivo"])
    neto = sum(lineas.values())

    # --- Patrimonio ------------------------------------------------------
    comps = perfil["patrimonio"]["componentes"]
    ini = {c["id"]: -sum(anterior.saldo(x) for x in c["cuentas"]) for c in comps}
    fin = {c["id"]: -sum(actual.saldo(x) for x in c["cuentas"]) for c in comps}
    tras = {c["id"]: (traslado if c.get("recibe_traslado") else 0.0) for c in comps}
    otros = {c["id"]: _limpio(fin[c["id"]] - ini[c["id"]] - tras[c["id"]]) for c in comps}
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

    ctas_gasto = sorted(set(dep_cfg.get("gasto", [])) | {c for g in gasto_por_linea.values() for c in g})
    if ctas_gasto:
        gasto = del_periodo(ctas_gasto)
        if abs(gasto - dep_var_total) > TOL:
            if modo_dep == "gasto":
                ver.append(Verificacion("Depreciación = gasto del período", "aviso",
                                        f"El gasto por depreciación del período es {_fmt(gasto)} y la depreciación acumulada "
                                        f"varió {_fmt(dep_var_total)}: {_fmt(gasto - dep_var_total)} de depreciación acumulada "
                                        f"salió por bajas o ventas de activos (o el gasto incluye algo que no es depreciación). "
                                        f"El flujo usa el gasto (NIIF) y esa diferencia queda dentro de la línea del activo. "
                                        f"Si hubo venta, el ingreso va en inversión y la ganancia o pérdida se resta en "
                                        f"operación: confirmar con contabilidad."))
            else:
                ver.append(Verificacion("Depreciación = gasto del período", "aviso",
                                        f"La variación de las depreciaciones acumuladas da {_fmt(dep_var_total)} y el gasto "
                                        f"por depreciación es {_fmt(gasto)} (diferencia {_fmt(dep_var_total - gasto)}). "
                                        f"Puede haber ventas o bajas de activos: confirmar con contabilidad."))
        else:
            ver.append(Verificacion("Depreciación = gasto del período", "ok", f"{_fmt(gasto)} en ambos."))

    if linea_isr and linea_isr.get("tasa") and not mismo_anio:
        excluye = set(linea_isr.get("base_excluye", []))
        base = -sum(actual.saldo(c) for c in clases["resultados"] if c not in excluye)
        esperado = linea_isr["tasa"] * base
        tol = linea_isr.get("tolerancia", 1.0)
        detalle = (f"gasto por ISR {_fmt(isr_gasto)}; {linea_isr['tasa']:.0%} de la base "
                   f"(utilidad antes de las clases {', '.join(sorted(excluye)) or '-'}: {_fmt(base)}) = {_fmt(esperado)}")
        if abs(isr_gasto - esperado) <= tol:
            ver.append(Verificacion("Impuesto sobre la renta", "ok", detalle + f" (diferencia {_fmt(isr_gasto - esperado)})."))
        else:
            ver.append(Verificacion("Impuesto sobre la renta", "aviso",
                                    detalle + f": la diferencia es {_fmt(isr_gasto - esperado)}. ¿Falta un asiento de "
                                    f"cierre del impuesto o cambió la base?"))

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

    if notas:
        for n in perfil.get("notas", []):
            ver.append(Verificacion("Pendiente con contabilidad", "nota", n))

    return Resultado(
        perfil=perfil, anio=actual.anio, mes=actual.mes, anio_anterior=anterior.anio, mes_anterior=anterior.mes,
        mismo_anio=mismo_anio, empresa_nueva=empresa_nueva,
        origen_actual=actual.origen, origen_anterior=anterior.origen,
        lineas=lineas, efectivo_inicial=ef_ini, efectivo_final=ef_fin, flujo_neto=neto,
        resultado_periodo=res_per, resultado_anterior=res_ant, depreciacion=dep_total, isr_gasto=isr_gasto,
        patrimonio=patrimonio, variaciones=filas, verificaciones=ver, comparativo=comparativo,
        efecto_cambiario=_limpio(efecto_tc),
    )


def calcular_mensual(perfil: dict, meses: dict, cierre_anterior: Balanza) -> list:
    """Un flujo por mes: enero contra el cierre anterior, cada mes siguiente contra el anterior."""
    salida, previo = [], cierre_anterior
    for m in sorted(meses):
        salida.append(calcular(perfil, meses[m], previo, notas=False))
        previo = meses[m]
    return salida
