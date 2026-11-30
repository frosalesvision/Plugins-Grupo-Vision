# Plugin `contabilidad` (Grupo Visión)

Automatiza trabajo manual del área contable. Versión 0.1: **estado de flujo de
efectivo** y **estado de cambios en el patrimonio** a partir de la balanza de
comprobación.

| Skill | Qué hace | Estado |
|---|---|---|
| `estados-financieros` | Arma el flujo de efectivo (método indirecto) y el estado de cambios en el patrimonio desde dos balanzas (cierre anterior y actual), con verificaciones y un Excel auditable. También flujos mensuales o trimestrales, y empresas nuevas sin cierre anterior. | Funcional, validado con el cierre 2025; faltan respuestas de contabilidad (abajo) |
| `configurar-empresa` | Arma el perfil de una empresa (qué cuenta va a qué línea) proponiéndolo desde los nombres de las cuentas de su balanza; contabilidad confirma o corrige. También completa un perfil cuando aparece una cuenta nueva. | Funcional: con la balanza de Grupo Visión propone lo mismo que el perfil hecho a mano |

## Cómo se usa

Pedirle a Claude, por ejemplo: *"armá el flujo de efectivo y el estado de
patrimonio de 2025"*. El skill pide los archivos, muestra una **vista previa**
con las cifras y las verificaciones, y solo con el "sí" genera el Excel.

Archivos que necesita (el skill tiene la tabla completa por caso):

| Caso | Pide |
|---|---|
| Año normal | el `03` del año, el `03` del año anterior y el JSON que dejó la corrida pasada |
| Grupo Visión 2025 | el `03` de 2025 y el libro de flujo hecho a mano (de ahí salen diciembre 2024 y la columna comparativa) |
| Primer año con la herramienta, sin nada hecho a mano | el `03` del año, el del año anterior y el de hace dos años (el comparativo se calcula) |
| Empresa nueva (sin cierre anterior) | solo el `03` del período: todo empieza en cero, sin comparativo |

En todos los casos, opcional y recomendado: el estado de resultados (`01`) y el
balance de situación (`02`), para cruzar contra los reportes oficiales. Si es
otra empresa, primero `configurar-empresa` arma su perfil.

Lo que entrega: un Excel con las hojas *Flujo de efectivo* (formato actual de
contabilidad), *Flujo NIIF (propuesta)*, *Cambios en el patrimonio*,
*Variaciones* (las dos balanzas cuenta por cuenta, con la línea a la que va
cada una) y *Verificaciones*; y un JSON que es el comparativo del año siguiente.
Las cifras de los estados son fórmulas que llevan a la hoja *Variaciones*.

**Requisitos:** Python 3.12 con `openpyxl` (lo mismo que preventa).

## Validación hecha (cierre 2025)

Con el `03` de 2025 más la columna de diciembre 2024 del libro hecho a mano, la
herramienta reproduce **al céntimo** el flujo de efectivo (todas las líneas, el
flujo neto, los saldos y la columna comparativa 2024) y el estado de cambios en
el patrimonio de contabilidad. Además cruza bien contra el `01` (utilidad neta)
y el `02` (efectivo y total patrimonio). El Excel se abrió en Excel: las fórmulas
dan las mismas cifras y todas las diferencias dan 0. Ningún dato real quedó en
el repo: las pruebas usan una empresa inventada.

## Decisiones tomadas (cambiar solo con el OK de contabilidad)

1. La hoja principal reproduce **el formato que ya usa contabilidad**, con sus
   etiquetas y su agrupación. La versión NIIF va al lado, marcada como propuesta.
2. Se usan **los totales de cada rubro** de la balanza (como hace contabilidad),
   no la suma de subcuentas.
3. La cuenta 02-02-01 (por pagar a largo plazo) se presenta como "Préstamos por
   pagar", como en el flujo de contabilidad.
4. La utilidad neta se toma tal cual sale de la balanza (ya incluye el impuesto
   registrado).
5. Sin redondeos: las cifras van con céntimos, para que todo cuadre exacto.
6. El subtítulo del patrimonio dice "(Expresados en colones costarricenses)": el
   del libro hecho a mano dice "sin céntimos", pero sus cifras llevan céntimos.

## Preguntas abiertas para contabilidad

- **Clasificación:** en su formato, cuentas por cobrar, inventario, proyectos y
  gastos anticipados están bajo "inversión", y cuentas por pagar e impuestos
  bajo "financiamiento". NIIF para las PYMES (sección 7) los pone en operación.
  El flujo neto no cambia, pero los subtotales sí. ¿Cuál se entrega?
- **02-02-01:** ¿préstamo o compañía relacionada? (su hoja de prueba lo pone
  como relacionada).
- **Impuesto sobre la renta:** el libro hecho a mano trae un cálculo aparte del
  30 %. ¿El impuesto registrado es el definitivo o falta un asiento de cierre?
- **Montos fuera de subcuentas:** en diciembre 2025 el reporte trae montos en
  "Otros equipos" (01-02-01-008) y en "Impuestos por pagar" (02-01-04-001) que
  no están en ninguna subcuenta. ¿Son cuentas nuevas que el reporte no lista?
- **Tipo de cambio:** ¿hace falta mostrar aparte el efecto del tipo de cambio
  sobre el efectivo en dólares? Requiere el detalle del diferencial cambiario.
- **Nota:** el libro hecho a mano pone "Nota 12" en el saldo final del
  patrimonio. ¿Se agrega? (cambia si se renumeran las notas).
- ¿De qué sistema salen los reportes y puede exportar la balanza con saldo
  inicial, débitos y créditos?

## Pensado para poder venderse más adelante

El cálculo está separado en `skills/estados-financieros/scripts/eeff/`, un
núcleo que **no depende de Claude, del plugin ni de Grupo Visión**:

- Todo lo propio de la empresa vive en un **perfil JSON**
  (`perfiles/grupo-vision.json`): qué cuenta va a qué línea, etiquetas,
  formatos de presentación y preguntas pendientes. Otra empresa = otro perfil,
  y ese perfil **se propone solo** desde la balanza del cliente
  (`eeff/proponer.py` + plantilla NIIF): dar de alta un cliente es confirmar
  una tabla, no programar.
- La lectura de la balanza está aislada (`eeff/balanza.py`): otro sistema
  contable = otro lector que devuelva lo mismo.
- El resultado sale como Excel **y** como JSON, así que una aplicación web
  podría usar el mismo núcleo sin cambios.
- Es determinista y auditable: la IA solo guía el proceso y explica; nunca
  calcula cifras.

Lo que faltaría para un producto: lectores para otros sistemas contables, una
interfaz web, manejo de varias empresas, seguridad de datos de clientes y
licencias. Antes de venderlo hay que aclarar con Grupo Visión de quién es la
propiedad intelectual.

## Pruebas

```
python contabilidad/plugin-contabilidad/skills/estados-financieros/scripts/pruebas/test_eeff.py
```

Empresa inventada (14 pruebas): flujo y patrimonio, cuenta sin clasificar
(frena), dividendos (avisa y cuadra), montos fuera de subcuentas, flujo dentro
del mismo año, empresa nueva, comparativo calculado desde balanzas, la línea de
comandos, propuesta de perfil (y que pida decidir lo desconocido), perfil
inválido, Excel y JSON.

## Instalación

- **Con GitHub** (quien mantiene los plugins):
  `/plugin marketplace add frosalesvision/Plugins-Grupo-Vision` y
  `/plugin install contabilidad@plugins-grupo-vision`.
- **Sin GitHub (el equipo de contabilidad):** el plugin está copiado en la
  carpeta compartida de OneDrive `Automatizaciones IA` →
  `Plugin_contabilidad_IA_automation` (junto a la de preventa). Con esa carpeta
  sincronizada, copiar su ruta completa desde la barra de direcciones del
  Explorador (es distinta para cada persona) y en Claude Code:
  ```
  /plugin marketplace add "<ruta de la carpeta>"
  /plugin install contabilidad@contabilidad-grupo-vision
  ```
  Necesita Python 3.12 con `openpyxl` (`python -m pip install --user openpyxl`).
  Para actualizarla después de un commit: `python scripts/publicar-plugin-onedrive.py
  contabilidad --copiar` desde la raíz del repo.
