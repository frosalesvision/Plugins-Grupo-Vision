# -*- coding: utf-8 -*-
"""Genera el estado de flujo de efectivo y el de cambios en el patrimonio.

Año normal (lo de siempre desde 2026):

    python -I generar_estados.py --perfil ../perfiles/grupo-vision.json ^
        --balanza "<03 del año>" --anterior "<03 del año anterior>" ^
        --comparativo "<flujo-efectivo-<año anterior>.json>" ^
        --estado-resultados "<01>" --balance "<02>" --mensual --salida "<carpeta>" --vista-previa

Grupo Visión 2025 (primer año): --anterior = el 03 de 2024 y el comparativo se
calcula con el cierre de 2023, que está en el libro de flujo 2024 de
contabilidad: --comparativo-balanza "<libro 2024>" --comparativo-balanza-hoja
VARIACIONES --comparativo-balanza-columna O.

Empresa nueva (primer período): --sin-anterior, sin comparativo.
Cliente nuevo con historia y sin JSON: --anterior = balanza del cierre anterior
y --comparativo-balanza = balanza del cierre de hace dos años (o
--comparativo-primer-anio si el año anterior fue el primero de la empresa).

Cierre del mes + acumulado (lo que pidió contabilidad): si la balanza trae
columnas de meses, los estados salen con la columna del último mes con saldos
(o el de --mes) y la del acumulado del año; en diciembre, además, el año
anterior. --mensual agrega el anexo con todos los meses en columnas (cada mes
contra el anterior); su total tiene que dar el acumulado.

--vista-previa solo muestra el resumen y no escribe nada. Sin esa opción
escribe el Excel, el PDF (salvo --sin-pdf) y el JSON en --salida, sin pisar
archivos que ya existan. Nunca modifica los archivos de entrada.

Salida: 0 = listo; 2 = hay errores en las verificaciones (no se escribe nada);
1 = no se pudo leer algún archivo o el perfil.
"""
import argparse
import pathlib
import sys

sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent))

from eeff.balanza import ErrorBalanza, balanza_vacia, leer_balanza, leer_meses  # noqa: E402
from eeff.calculo import TOL, Verificacion, calcular, calcular_mensual  # noqa: E402
from eeff.comparativo import guardar_json, importar_de_libro, leer_json  # noqa: E402
from eeff.cruce import cruzar  # noqa: E402
from eeff.excel import escribir_excel  # noqa: E402
from eeff.perfil import ErrorPerfil, cargar_perfil  # noqa: E402
from eeff.presentacion import (MESES_CORTOS, bloques_patrimonio, columna, columnas_de, filas_flujo,  # noqa: E402
                               filas_patrimonio)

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
    f = p["formatos"][0]
    cols = columnas_de(res)
    ancho = 58
    print(f"\n{p['empresa']['nombre']} - {f['titulo']} ({f['hoja']})")
    print(f"{'':{ancho}}" + "".join(f" {c['titulo']:>18}" for c in cols))
    for fila in filas_flujo(p, f, cols):
        k = fila["k"]
        if k == "titulo":
            print(fila["texto"])
            continue
        texto = ("  " + fila["texto"]) if k == "linea" else fila["texto"]
        vals = fila["vals"] if k != "diferencia" else fila["vals"][:1]
        print(f"{texto[:ancho]:{ancho}}" + "".join(f" {v:>18,.2f}" for v in vals))
        if k == "subtotal":
            print()

    print(f"\n{p['patrimonio']['titulo']}")
    for titulo, rb in bloques_patrimonio(res):
        enc, filas = filas_patrimonio(rb)
        if titulo:
            print(titulo)
        print(f"{'':40}" + "".join(f"{e[:16]:>18}" for e in enc))
        for texto, vals, total, _ in filas:
            print(f"{texto[:39]:40}" + "".join(f"{v:>18,.2f}" for v in vals) + f"{total:>18,.2f}")

    print("\nVerificaciones:")
    for v in res.verificaciones:
        print(f"  {MARCA[v.nivel]} {v.nombre}: {v.detalle}")


def imprimir_mensual(res, mensual) -> None:
    p = res.perfil
    f = p["formatos"][0]
    cols = [columna(MESES_CORTOS[(m.mes or 1) - 1], m.lineas, m.efectivo_inicial, m.efectivo_final) for m in mensual]
    print(f"\nFlujo por mes (en miles):")
    print(f"{'':44}" + "".join(f"{c['titulo']:>10}" for c in cols) + f"{'Total':>12}")
    for fila in filas_flujo(p, f, cols):
        if fila["k"] in ("subtotal", "neto", "efecto", "final"):
            total = sum(fila["vals"]) if fila["k"] != "final" else fila["vals"][-1]
            print(f"{fila['texto'][:43]:44}" + "".join(f"{v / 1000:>10,.0f}" for v in fila["vals"]) + f"{total / 1000:>12,.0f}")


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
    ap.add_argument("--balanza-columna", help="Letra de la columna (por defecto, el último mes con saldos)")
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
    ap.add_argument("--mes", type=int, help="Mes del cierre (1-12); por defecto, el último con saldos")
    ap.add_argument("--solo-acumulado", action="store_true", help="Sin la columna del mes")
    ap.add_argument("--mensual", action="store_true", help="Agregar el anexo con todos los meses en columnas")
    ap.add_argument("--preparado-para", help="Para quién es (banco, accionistas...): sale en el encabezado")
    ap.add_argument("--sin-pdf", action="store_true", help="No generar el PDF")
    ap.add_argument("--salida", help="Carpeta donde escribir el Excel, el PDF y el JSON")
    ap.add_argument("--vista-previa", action="store_true", help="Solo mostrar el resumen; no escribe nada")
    a = ap.parse_args()

    if bool(a.anterior) == bool(a.sin_anterior):
        print("Indicá --anterior (balanza del cierre anterior) o --sin-anterior (empresa nueva), uno de los dos.")
        return 1
    fuentes_comp = [x for x in (a.comparativo, a.comparativo_libro, a.comparativo_balanza, a.comparativo_primer_anio) if x]
    if len(fuentes_comp) > 1 or (a.sin_anterior and fuentes_comp):
        print("Una sola fuente de comparativo, y ninguna si la empresa es nueva (no hay año anterior).")
        return 1
    if (a.mensual or a.mes) and a.balanza_columna:
        print("--mes y --mensual usan las columnas de meses de la balanza: no se combinan con --balanza-columna.")
        return 1
    try:
        perfil = cargar_perfil(a.perfil)
        anterior = (balanza_vacia() if a.sin_anterior
                    else leer_balanza(a.anterior, a.anterior_hoja, a.anterior_columna))
        meses = None
        if not a.balanza_columna:
            try:
                meses = leer_meses(a.balanza, a.balanza_hoja)
            except ErrorBalanza:
                meses = None
        if a.mes:
            if not meses or a.mes not in meses:
                raise ErrorBalanza(f"La balanza no trae saldos del mes {a.mes}.")
            actual = meses[a.mes]
            meses = {m: b for m, b in meses.items() if m <= a.mes}
        else:
            actual = leer_balanza(a.balanza, a.balanza_hoja, a.balanza_columna)
    except (ErrorPerfil, ErrorBalanza, FileNotFoundError, KeyError) as e:
        print(f"No se pudo leer: {e}")
        return 1

    comparativo, avisos_comp, prev = None, [], None
    try:
        if a.comparativo_balanza or a.comparativo_primer_anio:
            base = (balanza_vacia() if a.comparativo_primer_anio else
                    leer_balanza(a.comparativo_balanza, a.comparativo_balanza_hoja, a.comparativo_balanza_columna))
            prev = calcular(perfil, anterior, base, notas=False)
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

    cierre_anual = not actual.mes or actual.mes == 12
    if comparativo and not cierre_anual:
        comparativo = None  # el comparativo es del año completo: solo tiene sentido en diciembre
        avisos_comp = []
        prev = None
        nota_comp = True
    else:
        nota_comp = False
    res = calcular(perfil, actual, anterior, comparativo)
    if nota_comp:
        res.verificaciones.append(Verificacion("Comparativo", "nota",
                                               "El año anterior se muestra solo en el cierre de diciembre."))
    # Columna del mes: el cierre del mes anterior contra el del mes (enero: contra el cierre del año anterior)
    if meses and actual.mes in meses and not a.solo_acumulado and not (actual.anio and anterior.anio == actual.anio):
        previo = meses.get(actual.mes - 1, anterior) if actual.mes > 1 else anterior
        res.del_mes = calcular(perfil, actual, previo, notas=False)
        for v in res.del_mes.errores:
            res.verificaciones.append(Verificacion(f"Mes {actual.mes}: {v.nombre}", "error", v.detalle))
    if prev is not None:  # lo que falle al calcular el año comparativo también frena
        for v in prev.verificaciones:
            if v.nivel in ("error", "aviso"):
                res.verificaciones.append(Verificacion(f"Comparativo {prev.anio or ''}: {v.nombre}", v.nivel, v.detalle))
    for av in avisos_comp:
        res.verificaciones.append(Verificacion("Comparativo importado", "aviso", av))
    if comparativo and not avisos_comp:
        res.verificaciones.append(Verificacion("Comparativo " + ("calculado" if prev is not None else "importado"), "ok",
                                               f"Año {comparativo['anio']}, {comparativo['origen']}."))

    mensual = None
    if meses and a.mensual:
        mensual = calcular_mensual(perfil, meses, anterior)
        for m in mensual:
            for v in m.errores:
                res.verificaciones.append(Verificacion(f"Mes {m.mes}: {v.nombre}", "error", v.detalle))
        difs = [lid for lid in res.lineas if abs(sum(m.lineas[lid] for m in mensual) - res.lineas[lid]) > TOL * 12]
        if mensual[-1].mes != actual.mes:
            res.verificaciones.append(Verificacion("Flujo mensual", "error",
                                                   f"El último mes de la balanza ({mensual[-1].mes}) no es el del estado ({actual.mes})."))
        elif difs:
            res.verificaciones.append(Verificacion("Flujo mensual", "error",
                                                   "La suma de los meses no da el estado anual en: " + ", ".join(difs)))
        else:
            res.verificaciones.append(Verificacion("Flujo mensual", "ok",
                                                   f"{len(mensual)} meses; la suma de cada línea da el estado anual."))

    cruces = perfil.get("cruces", {})
    for ruta, clave, nombre in ((a.estado_resultados, "estado_resultados", "el estado de resultados"),
                                (a.balance, "balance", "el balance de situación")):
        if ruta and clave in cruces:
            res.verificaciones.extend(cruzar(res, ruta, cruces[clave], nombre))

    imprimir(res)
    if mensual:
        imprimir_mensual(res, mensual)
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
    periodo = f"{res.anio}" if cierre_anual else f"{res.anio}-{res.mes:02d}"
    xlsx = libre(carpeta / f"Flujo de efectivo y patrimonio {periodo}.xlsx")
    escribir_excel(res, xlsx, mensual, a.preparado_para)
    escritos = [str(xlsx)]
    if not a.sin_pdf:
        from eeff.pdf import escribir_pdf  # reportlab solo hace falta para el PDF
        pdf = libre(xlsx.with_suffix(".pdf"))
        escribir_pdf(res, pdf, mensual, a.preparado_para)
        escritos.append(str(pdf))
    js = libre(carpeta / f"flujo-efectivo-{periodo}.json")
    guardar_json(res, js)
    escritos.append(f"{js}" + ("  (guardar: es el comparativo del año que viene)" if cierre_anual else ""))
    print("\nEscrito:\n  " + "\n  ".join(escritos))
    return 0


if __name__ == "__main__":
    sys.exit(main())
