# Plugins Grupo Visión

Automatizaciones de Grupo Visión (Costa Rica) hechas como plugins de Claude
Code: **un plugin por área**, todos en este repo. Cada persona instala solo el
de su área.

| Área | Plugin | Qué hace | Detalle |
|---|---|---|---|
| Preventa | `preventa` | Cotizaciones de sistemas de seguridad y cámaras: catálogo, matriz, PDF, correos, comparación contra pliegos. | [`preventa/plugin-preventa/README.md`](preventa/plugin-preventa/README.md) |
| Contabilidad | `contabilidad` | Estado de flujo de efectivo y de cambios en el patrimonio desde la balanza de comprobación; reportes en colones pasados a dólares (tipo de cambio de venta del BCCR). | [`contabilidad/plugin-contabilidad/README.md`](contabilidad/plugin-contabilidad/README.md) |

## Estructura

```
.claude-plugin/marketplace.json   → catálogo del repo: qué plugins hay y en qué carpeta está cada uno
scripts/publicar-plugin-onedrive.py → publica un plugin en su carpeta de OneDrive (instalación sin GitHub)
preventa/
  plugin-preventa/                → el plugin (skills, machote)
  docs/                           → reglas de negocio, pruebas, notas del proceso, pendientes
  scripts/                        → verificador del catálogo, mediciones, pruebas de punta a punta
contabilidad/
  plugin-contabilidad/            → el plugin (skills, núcleo de cálculo, perfiles)
sandbox-pruebas/                  → réplica de carpetas de preventa para probar (queda en la raíz:
                                    dentro de preventa/ pasaría el límite de 260 caracteres de Windows)
```

Lo que trabaja con datos reales (`recursos-originales/`, `material-video/`,
mediciones) existe solo en la computadora y nunca entra al repo (ver
`.gitignore`).

## Qué es el catálogo (`marketplace.json`)

Es la "lista de plugins" que lee Claude Code: dice cómo se llama el catálogo,
qué plugins trae y en qué carpeta está cada uno. `/plugin marketplace add`
registra el catálogo una vez; `/plugin install <plugin>@<catálogo>` instala
uno de sus plugins.

Hay dos formas de instalar:

- **Sin GitHub (la del equipo):** cada área tiene una carpeta compartida de
  OneDrive con su propio catálogo de un solo plugin, que arma
  `scripts/publicar-plugin-onedrive.py`. Preventa: carpeta
  `Plugin_preventas_IA_automation`, `/plugin install preventa@preventa-automation`
  (no cambió con la reorganización del repo). Contabilidad: carpeta
  `Plugin_contabilidad_IA_automation`, `/plugin install contabilidad@contabilidad-grupo-vision`.
- **Con GitHub (quien mantiene los plugins):**
  ```
  /plugin marketplace add frosalesvision/Plugins-Grupo-Vision
  /plugin install preventa@plugins-grupo-vision
  /plugin install contabilidad@plugins-grupo-vision
  ```

## Publicar un cambio

1. Commit (solo Fabián commitea y hace push; ver abajo).
2. Desde la raíz: `python scripts/publicar-plugin-onedrive.py preventa`
   (compara) y luego con `--copiar`. Igual con `contabilidad`.

## Reglas del repo

- Es **privado** y así se queda: nunca información real de clientes, precios,
  estados financieros ni credenciales.
- Todo el contenido de los plugins está en español.
- **Permisos de GitHub:** solo el dueño (Fabián) con rol de escritura; los
  demás colaboradores con rol **Read** (alcanza para instalar con
  `/plugin marketplace add`).
- Un área no usa los archivos de otra. Si dos áreas necesitan conectarse (por
  ejemplo, una cotización aprobada que pasa a operaciones), se conectan por
  datos compartidos (un archivo o un registro con formato fijo), no
  llamándose un plugin al otro.
