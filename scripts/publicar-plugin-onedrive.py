# -*- coding: utf-8 -*-
"""Copia un plugin, tal como esta commiteado, a su carpeta de OneDrive.

Existe porque la "Opcion A" de instalacion (sin GitHub, la que usa el equipo)
lee el plugin de una carpeta compartida de OneDrive, y esa carpeta no se
actualiza sola: el 2026-10-26 la de preventa seguia en la version del 7 de
septiembre, sin dos skills ni nada de octubre.

Copia solo lo trackeado en git de la carpeta del plugin, en su version de
HEAD: nunca `recursos-originales/`, `material-video/` ni nada sin commitear (lo
de otra sesion a medio hacer no se publica). Por eso se corre DESPUES del
commit.

Uso (desde la raiz del repo):
    python scripts/publicar-plugin-onedrive.py [preventa|contabilidad]            (solo compara)
    python scripts/publicar-plugin-onedrive.py [preventa|contabilidad] --copiar   (copia y verifica)
Sin nombre de plugin publica preventa (asi se usaba antes de 2026-11-30).

Cada carpeta de OneDrive tiene su propio catalogo (.claude-plugin/marketplace.json)
con UN solo plugin, que este script genera a partir del catalogo del repo, y el
plugin en `plugin-<area>/`. Desde 2026-11-30 el repo esta ordenado por area
(preventa/plugin-preventa, contabilidad/plugin-contabilidad) pero la carpeta de
preventa en OneDrive quedo exactamente igual: mismo catalogo
"preventa-automation" y misma carpeta plugin-preventa/, asi que la instalacion
del equipo (`/plugin install preventa@preventa-automation`) no cambia.

No borra nada de la carpeta compartida: lo que sobre alli solo se informa.
Despues de copiar, esperar a que OneDrive suba (estado 2 en
System.StorageProviderState); si se traba, abrir y cerrar el archivo, nunca
reiniciar OneDrive.
"""
import hashlib, json, os, pathlib, subprocess, sys

REPO = pathlib.Path(__file__).resolve().parent.parent
ONEDRIVE = (pathlib.Path(os.environ["USERPROFILE"]) / "OneDrive - GRUPO VISION - DYNAMIC"
            / "Archivos de Info Costa Rica - Automatizaciones IA")
CATALOGO = ".claude-plugin/marketplace.json"
PLUGINS = {
    # origen en el repo, carpeta compartida en OneDrive, nombre del catalogo que ve el equipo
    "preventa": {"origen": "preventa/plugin-preventa", "carpeta": "Plugin_preventas_IA_automation",
                 "catalogo": "preventa-automation"},
    # Carpeta creada el 2026-11-30 junto a la de preventa (hereda los permisos de "Automatizaciones IA").
    "contabilidad": {"origen": "contabilidad/plugin-contabilidad", "carpeta": "Plugin_contabilidad_IA_automation",
                     "catalogo": "contabilidad-grupo-vision"},
}


def git(*a):
    return subprocess.run(["git", "-C", str(REPO), *a], capture_output=True, check=True).stdout


def catalogo_de(nombre: str, cfg: dict) -> bytes:
    """El catalogo de la carpeta de OneDrive: el del repo, con solo este plugin."""
    repo = json.loads(git("show", f"HEAD:{CATALOGO}").decode("utf-8"))
    entrada = next(p for p in repo["plugins"] if p["name"] == nombre)
    carpeta_plugin = cfg["origen"].rsplit("/", 1)[-1]
    uno = {"name": cfg["catalogo"], "owner": repo["owner"],
           "plugins": [{"name": nombre, "source": "./" + carpeta_plugin, "description": entrada["description"]}]}
    return (json.dumps(uno, ensure_ascii=False, indent=2) + "\n").encode("utf-8")


def main():
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    copiar = "--copiar" in sys.argv
    nombre = args[0] if args else "preventa"
    if nombre not in PLUGINS:
        print(f"No conozco el plugin '{nombre}'. Opciones: {', '.join(PLUGINS)}")
        return 1
    cfg = PLUGINS[nombre]
    if not cfg["carpeta"]:
        print(f"'{nombre}' todavia no tiene carpeta de OneDrive: crearla, compartirla con su equipo y "
              f"ponerla en PLUGINS de este script.")
        return 1
    destino = ONEDRIVE / cfg["carpeta"]
    if not destino.is_dir():
        print(f"No encuentro la carpeta compartida: {destino}")
        return 1
    origen = cfg["origen"]
    carpeta_plugin = origen.rsplit("/", 1)[-1]
    sucio = git("status", "--porcelain", "--", origen, ".claude-plugin").decode("utf-8").rstrip()
    if sucio:
        print("Aviso: hay cambios sin commitear que NO se van a publicar:\n" + sucio + "\n")

    # La lista sale de HEAD, no del indice: un archivo preparado (git add) y sin commitear no
    # existe en HEAD, y con ls-files el "git show HEAD:" de abajo fallaba (2026-11-10).
    rutas = [r for r in git("ls-tree", "-r", "-z", "--name-only", "HEAD", "--", origen).decode("utf-8").split("\0") if r]
    if not rutas:
        print(f"HEAD no tiene archivos en {origen}.")
        return 1
    nuevo = {carpeta_plugin + r[len(origen):]: git("show", f"HEAD:{r}") for r in rutas}
    nuevo[CATALOGO] = catalogo_de(nombre, cfg)
    assert not any("recursos-originales" in r for r in nuevo)
    h = lambda b: hashlib.sha256(b).hexdigest()
    viejo = {p.relative_to(destino).as_posix(): p for p in destino.rglob("*") if p.is_file()}

    agregar = sorted(set(nuevo) - set(viejo))
    cambiar = sorted(r for r in set(nuevo) & set(viejo) if h(nuevo[r]) != h(viejo[r].read_bytes()))
    print(f"{nombre} -> {destino}")
    print(f"HEAD {git('rev-parse', '--short', 'HEAD').decode().strip()}: {len(nuevo)} archivos")
    print(f"nuevos: {len(agregar)}  cambian: {len(cambiar)}  iguales: {len(nuevo) - len(agregar) - len(cambiar)}")
    for r in agregar:
        print("  + " + r)
    for r in cambiar:
        print("  ~ " + r)
    for r in sorted(set(viejo) - set(nuevo)):
        print("  sobra en OneDrive (no se toca): " + r)
    if not copiar:
        print("\nSolo compare. Para copiar: --copiar")
        return 0
    for r in agregar + cambiar:
        d = destino / r
        d.parent.mkdir(parents=True, exist_ok=True)
        d.write_bytes(nuevo[r])
    malos = [r for r in nuevo if h(nuevo[r]) != h((destino / r).read_bytes())]
    print(f"\ncopiados: {len(agregar) + len(cambiar)}; distintos despues de copiar: {malos or 'ninguno'}")
    return 1 if malos else 0


if __name__ == "__main__":
    sys.exit(main())
