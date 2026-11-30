# -*- coding: utf-8 -*-
"""Genera el estado de flujo de efectivo y el de cambios en el patrimonio.

Uso típico (primer año, con el libro que contabilidad armó a mano el año
anterior como fuente del cierre anterior y de la columna comparativa):

    python -I generar_estados.py --perfil ../perfiles/grupo-vision.json ^
        --balanza "03 BALANCE DE COMPROBACION.xlsx" ^
        --anterior "ESTADO FLUJO DE EFECTIVO 2025.xlsx" --anterior-hoja VARIACIONES --anterior-columna O ^
        --comparativo-libro "ESTADO FLUJO DE EFECTIVO 2025.xlsx" ^
        --estado-resultados "01 ... Estado Resultado.xlsx" --balance "02 BALANCE SITUACION.xlsx" ^
        --salida "C:\\...\\carpeta de salida" --vista-previa

Años siguientes: --anterior = la balanza (03) del año anterior (toma diciembre)
y --comparativo = el JSON que dejó la corrida del año anterior.

Empresa nueva (primer período): --sin-anterior, sin comparativo.
Cliente nuevo con historia y sin JSON: --anterior = balanza del cierre anterior
y --comparativo-balanza = balanza del cierre de hace dos años (o
--comparativo-primer-anio si el año anterior fue el primero de la empresa).

--vista-previa solo muestra el resumen y no escribe nada. Sin esa opción
escribe el Excel y el JSON en --salida, sin pisar archivos que ya existan.
Nunca modifica los archivos de entrada.

Salida: 0 = listo; 2 = hay errores en las verificaciones (no se escribe nada);
1 = no se pudo leer algún archivo o el perfil.
"""
import argparse
import pathlib
import sys

sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent))

from eeff.balanza import ErrorBalanza, balanza_vacia, leer_balanza  # noqa: E402
from eeff.calculo import Verificacion, calcular  # noqa: E402
from eeff.comparativo import guardar_json, importar_de_libro, leer_json  # noqa: E402
from eeff.cruce import cruzar  # noqa: E402
from eeff.excel import escribir_excel  # noqa: E402
from eeff.perfil import ErrorPerfil, cargar_perfil  # noqa: E402

MARCA = {"ok": "[OK]     ", "aviso": "[REVISAR]", "error": "[ERROR]  ", "nota": "[NOTA]   "}


def libre(ruta: pathlib.Path) -> pathlib.Path:
    """Si el archivo ya existe, agrega ' V2', ' V3'... (nunca se pisa nada)."""
    if not ruta.exists():
        return ruta
    n = 2
    while True:
        cand = ruta.with_name(f"{ruta.stem} V{n}{ruta.suffix}")
        if not cand.exists():
            return cand
        n += 1


def imprimir(res) -> None:
    p = res.perfil
    comp = res.comparativo
    f = p["formatos"][0]
    etiquetas = {l["id"]: l["etiqueta"] for l in p["lineas"]}
    etiquetas.update(f.get("etiquetas", {}))
    ancho = 58
    cab = f"{'':{ancho}} {res.anio or 'actual':>18}"
    if comp:
        cab += f" {comp['anio']:>18}"
    print(f"\n{p['empresa']['nombre']} - {f['titulo']} ({f['hoja']})")
    print(cab)
    for s in f["secciones"]:
        if s.get("titulo"):
            print(s["titulo"])
        for lid in s["lineas"]:
            linea = f"  {etiquetas[lid]:{ancho - 2}} {res.lineas[lid]:>18,.2f}"
            if comp:
                linea += f" {comp['lineas'].get(lid, 0.0):>18,.2f}"
            print(linea)
        sub = sum(res.lineas[l] for l in s["lineas"])
        linea = f"{s['subtotal']:{ancho}} {sub:>18,.2f}"
        if comp:
            linea += f" {sum(comp['lineas'].get(l, 0.0) for l in s['lineas']):>18,.2f}"
        print(linea + "\n")
    t = p["textos"]
    filas = [(t["flujo_neto"], res.flujo_neto, comp and comp["flujo_neto"]),
             (t["saldo_inicial"], res.efectivo_inicial, comp and comp["efectivo_inicial"]),
             (t["saldo_final"], res.efectivo_inicial + res.flujo_neto, comp and comp["efectivo_final"]),
             (t["segun_balanza"], res.efectivo_final, None)]
    for texto, v, vc in filas:
        linea = f"{texto:{ancho}} {v:>18,.2f}"
        if comp and vc is not None:
            linea += f" {vc:>18,.2f}"
        print(linea)

    pt = res.patrimonio
    print(f"\n{p['patrimonio']['titulo']}")
    print(f"{'':30}" + "".join(f"{c['etiqueta'][:16]:>18}" for c in pt["componentes"])
          + f"{'Resultado':>18}{'TOTAL':>18}")
    filas_p = [("Saldo inicial", pt["inicial"], pt["resultado"]["inicial"]),
               ("Traslado", pt["traslado"], pt["resultado"]["traslado"]),
               ("Resultado del periodo", {}, pt["resultado"]["periodo"])]
    filas_p += [(fo["etiqueta"][:28], pt["otros"][fo["id"]], 0.0) for fo in p["patrimonio"]["filas_otros"]]
    filas_p += [("Saldo final", pt["final"], pt["resultado"]["final"])]
    for nombre, valores, vres in filas_p:
        tot = sum(valores.values()) + vres
        print(f"{nombre:30}" + "".join(f"{valores.get(c['id'], 0.0):>18,.2f}" for c in pt["componentes"])
              + f"{vres:>18,.2f}{tot:>18,.2f}")

    print("\nVerificaciones:")
    for v in res.verificaciones:
        print(f"  {MARCA[v.nivel]} {v.nombre}: {v.detalle}")


def main() -> int:
    for flujo in (sys.stdout, sys.stderr):
        try:
            flujo.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass
    ap = argparse.ArgumentParser(description="Flujo de efectivo y cambios en el patrimonio desde la balanza.")
    ap.add_argument("--perfil", required=True)
    ap.add_argument("--balanza", required=True, help="Balanza de comprobación del período (ej. 03 BALANCE DE COMPROBACION.xlsx)")
    ap.add_argument("--balanza-hoja")
    ap.add_argument("--balanza-columna", help="Letra de la columna (por defecto, el último mes)")
    ap.add_argument("--anterior", help="Balanza al cierre del año anterior")
    ap.add_argument("--sin-anterior", action="store_true",
                    help="Empresa nueva (primer período): todos los saldos iniciales en cero")
    ap.add_argument("--anterior-hoja")
    ap.add_argument("--anterior-columna")
    ap.add_argument("--comparativo", help="JSON que dejó la corrida del año anterior")
    ap.add_argument("--comparativo-libro", help="Libro de flujo hecho a mano del que se toma la columna del año anterior")
    ap.add_argument("--comparativo-hoja")
    ap.add_argument("--comparativo-balanza",
                    help="Balanza al cierre de hace dos años: el comparativo se calcula contra --anterior")
    ap.add_argument("--comparativo-balanza-hoja")
    ap.add_argument("--comparativo-balanza-columna")
    ap.add_argument("--comparativo-primer-anio", action="store_true",
                    help="El año anterior fue el primero de la empresa: su flujo se calcula desde cero")
    ap.add_argument("--estado-resultados", help="(opcional) estado de resultados exportado, para cruzar")
    ap.add_argument("--balance", help="(opcional) balance de situación exportado, para cruzar")
    ap.add_argument("--salida", help="Carpeta donde escribir el Excel y el JSON")
    ap.add_argument("--vista-previa", action="store_true", help="Solo mostrar el resumen; no escribe nada")
    a = ap.parse_args()

    if bool(a.anterior) == bool(a.sin_anterior):
        print("Indicá --anterior (balanza del cierre anterior) o --sin-anterior (empresa nueva), uno de los dos.")
        return 1
    fuentes_comp = [x for x in (a.comparativo, a.comparativo_libro, a.comparativo_balanza, a.comparativo_primer_anio) if x]
    if len(fuentes_comp) > 1 or (a.sin_anterior and fuentes_comp):
        print("Una sola fuente de comparativo, y ninguna si la empresa es nueva (no hay año anterior).")
        return 1
    try:
        perfil = cargar_perfil(a.perfil)
        actual = leer_balanza(a.balanza, a.balanza_hoja, a.balanza_columna)
        anterior = (balanza_vacia() if a.sin_anterior
                    else leer_balanza(a.anterior, a.anterior_hoja, a.anterior_columna))
    except (ErrorPerfil, ErrorBalanza, FileNotFoundError, KeyError) as e:
        print(f"No se pudo leer: {e}")
        return 1

    comparativo, avisos_comp, prev = None, [], None
    try:
        if a.comparativo_balanza or a.comparativo_primer_anio:
            base = (balanza_vacia() if a.comparativo_primer_anio else
                    leer_balanza(a.comparativo_balanza, a.comparativo_balanza_hoja, a.comparativo_balanza_columna))
            prev = calcular(perfil, anterior, base)
            comparativo = {"anio": anterior.anio, "lineas": prev.lineas, "efectivo_inicial": prev.efectivo_inicial,
                           "efectivo_final": prev.efectivo_final, "flujo_neto": prev.flujo_neto,
                           "origen": f"calculado: {anterior.origen} contra {base.origen}"}
        elif a.comparativo:
            comparativo = leer_json(a.comparativo)
        elif a.comparativo_libro:
            anio_comp = (actual.anio - 1) if actual.anio else None
            if anio_comp is None:
                raise ValueError("No sé el año de la balanza actual para buscar la columna comparativa.")
            comparativo, avisos_comp = importar_de_libro(a.comparativo_libro, perfil, anio_comp, a.comparativo_hoja)
    except (ValueError, FileNotFoundError, KeyError, ErrorBalanza) as e:
        print(f"No se pudo leer el comparativo: {e}")
        return 1

    res = calcular(perfil, actual, anterior, comparativo)
    if prev is not None:  # lo que falle al calcular el año comparativo también frena
        for v in prev.verificaciones:
            if v.nivel in ("error", "aviso"):
                res.verificaciones.append(Verificacion(f"Comparativo {prev.anio or ''}: {v.nombre}", v.nivel, v.detalle))
    for av in avisos_comp:
        res.verificaciones.append(Verificacion("Comparativo importado", "aviso", av))
    if comparativo and not avisos_comp:
        res.verificaciones.append(Verificacion("Comparativo " + ("calculado" if prev is not None else "importado"), "ok",
                                               f"Año {comparativo['anio']}, {comparativo['origen']}."))
    cruces = perfil.get("cruces", {})
    for ruta, clave, nombre in ((a.estado_resultados, "estado_resultados", "el estado de resultados"),
                                (a.balance, "balance", "el balance de situación")):
        if ruta and clave in cruces:
            res.verificaciones.extend(cruzar(res, ruta, cruces[clave], nombre))

    imprimir(res)
    if res.errores:
        print(f"\nHay {len(res.errores)} error(es): no se genera nada hasta resolverlos.")
        return 2
    if a.vista_previa:
        print("\nVista previa: no se escribió ningún archivo.")
        return 0
    if not a.salida:
        print("\nFalta --salida (carpeta donde escribir).")
        return 1
    carpeta = pathlib.Path(a.salida)
    if not carpeta.is_dir():
        print(f"\nLa carpeta de salida no existe: {carpeta}")
        return 1
    xlsx = libre(carpeta / f"Flujo de efectivo y patrimonio {res.anio}.xlsx")
    js = libre(carpeta / f"flujo-efectivo-{res.anio}.json")
    escribir_excel(res, xlsx)
    guardar_json(res, js)
    print(f"\nEscrito:\n  {xlsx}\n  {js}  (guardar: es el comparativo del año que viene)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
