# -*- coding: utf-8 -*-
"""Propone (y con --salida escribe) el perfil de una empresa desde su balanza.

Empresa nueva para la herramienta (perfil desde cero, formato NIIF):
    python -I proponer_perfil.py --balanza "<balanza.xlsx>" --empresa "Nombre S.A."

Corregir lo que propuso (se puede repetir --asignar):
    ... --asignar 02-02-01=relacionadas --asignar 01-01-04=inversiones

Completar un perfil que ya existe con cuentas nuevas que no tiene:
    python -I proponer_perfil.py --balanza "<balanza.xlsx>" --base "<perfil.json>"

Sin --salida solo muestra la propuesta. Con --salida escribe el JSON (sin pisar
uno que exista), pero solo si no queda nada por decidir.
Salida: 0 = listo; 2 = quedan cuentas por decidir; 1 = no se pudo leer algo.
"""
import argparse
import json
import pathlib
import sys

sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent))

from eeff.balanza import ErrorBalanza, balanza_vacia, leer_balanza  # noqa: E402
from eeff.calculo import calcular  # noqa: E402
from eeff.perfil import ErrorPerfil, cargar_perfil  # noqa: E402
from eeff.proponer import PLANTILLA, completar_y_validar, destinos, proponer  # noqa: E402
from generar_estados import libre  # noqa: E402

ORDEN = {"decidir": 0, "revisar": 1, "alta": 2, "confirmada": 3, "info": 4}
MARCA = {"decidir": "DECIDIR ", "revisar": "REVISAR ", "alta": "        ", "confirmada": "a mano  ", "info": "sin saldo"}


def main() -> int:
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except (AttributeError, ValueError):
        pass
    ap = argparse.ArgumentParser(description="Propone el perfil de una empresa desde su balanza.")
    ap.add_argument("--balanza", required=True)
    ap.add_argument("--hoja")
    ap.add_argument("--columna")
    ap.add_argument("--empresa", help="Nombre de la empresa (perfil nuevo)")
    ap.add_argument("--subtitulo")
    ap.add_argument("--base", help="Perfil existente a completar con las cuentas que le falten")
    ap.add_argument("--nivel", type=int, default=2, help="Nivel de los rubros (01-01-07 = 2)")
    ap.add_argument("--asignar", action="append", default=[], metavar="CUENTA=DESTINO")
    ap.add_argument("--salida", help="Dónde escribir el perfil (.json)")
    a = ap.parse_args()

    if bool(a.empresa) == bool(a.base):
        print("Indicá --empresa (perfil nuevo) o --base (completar uno existente), uno de los dos.")
        return 1
    try:
        bal = leer_balanza(a.balanza, a.hoja, a.columna)
        base = cargar_perfil(a.base) if a.base else None
        asignar = dict(x.split("=", 1) for x in a.asignar)
        perfil, filas, pendientes = proponer(bal, base, a.nivel, {k.strip(): v.strip() for k, v in asignar.items()})
        perfil = completar_y_validar(perfil, a.empresa, a.subtitulo)
    except (ErrorBalanza, ErrorPerfil, ValueError, FileNotFoundError) as e:
        print(f"No se pudo: {e}")
        return 1

    print(f"Balanza: {bal.origen}")
    if base:
        print(f"Completando el perfil '{perfil.get('id')}': solo cuentas que todavía no tiene.")
    if not filas:
        print("No hay cuentas nuevas: el perfil ya cubre todos los rubros de esta balanza.")
    grupo = None
    for f in sorted(filas, key=lambda f: (f["clase"] != "activo", f["clase"] != "pasivo", f["codigo"])):
        if f["grupo"] != grupo:
            grupo = f["grupo"]
            print(f"\n{grupo}")
        print(f"  {MARCA[f['confianza']]} {f['codigo']:<14} {f['descripcion'][:42]:<42} {f['saldo']:>18,.2f}  "
              f"-> {f['destino']:<20} ({f['motivo']})")

    print("\nDestinos posibles para --asignar CUENTA=DESTINO:")
    for k, v in destinos(base or json.loads(PLANTILLA.read_text(encoding="utf-8"))).items():
        print(f"  {k:<22} {v}")

    # Prueba: con este perfil, ¿queda alguna cuenta con saldo sin línea (también en otros niveles)?
    prueba = calcular(perfil, bal, balanza_vacia())
    for v in prueba.verificaciones:
        if v.nombre == "Cuentas clasificadas" and v.nivel == "error":
            pendientes.append(v.detalle)
    if pendientes:
        print("\nFalta decidir antes de escribir el perfil:")
        for p in pendientes:
            print(f"  - {p}")
        return 2
    print("\nTodas las cuentas con saldo tienen destino.")
    if not a.salida:
        print("Propuesta: no se escribió nada (falta --salida).")
        return 0
    destino = libre(pathlib.Path(a.salida))
    destino.write_text(json.dumps(perfil, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(f"Perfil escrito: {destino}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
