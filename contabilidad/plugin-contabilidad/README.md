# Plugin `contabilidad` (Grupo Visión)

Automatiza trabajo manual del área contable. Versión 0.3: **estado de flujo de
efectivo** (NIIF para las PYMES, sección 7) y **estado de cambios en el
patrimonio**, con el **cierre del mes y el acumulado del año**, a partir de la
balanza de comprobación, en Excel y PDF con firmas.

| Skill | Qué hace | Estado |
|---|---|---|
| `estados-financieros` | Arma el flujo de efectivo (método indirecto) y el estado de cambios en el patrimonio desde dos balanzas (cierre anterior y actual), con verificaciones, un Excel auditable, un PDF y el flujo por mes. También empresas nuevas sin cierre anterior. | Funcional, validado al céntimo con los cierres 2023, 2024 y 2025 |
| `configurar-empresa` | Arma el perfil de una empresa (qué cuenta va a qué línea, cuentas del impuesto sobre la renta, gasto por depreciación) proponiéndolo desde los nombres de las cuentas de su balanza; contabilidad confirma o corrige. También completa un perfil cuando aparece una cuenta nueva. | Funcional: con la balanza de Grupo Visión propone lo mismo que el perfil hecho a mano |

## Cómo se usa

Pedirle a Claude, por ejemplo: *"armá el flujo de efectivo y el estado de
patrimonio de 2025"*. El skill pide los archivos, muestra una **vista previa**
con las cifras y las verificaciones, y solo con el "sí" genera el Excel y el PDF.

Archivos que necesita (el skill tiene la tabla completa por caso):

| Caso | Pide |
|---|---|
| Año normal | el `03` del año, el `03` del año anterior y el JSON que dejó la corrida pasada |
| Grupo Visión 2025 | el `03` de 2025, el `03` de 2024 y el libro de flujo 2024 de contabilidad (de ahí sale el cierre 2023 para calcular el comparativo) |
| Primer año con la herramienta, otra empresa | el `03` del año, el del año anterior y el de hace dos años (el comparativo se calcula) |
| Empresa nueva (sin cierre anterior) | solo el `03` del período: todo empieza en cero, sin comparativo |

En todos los casos, opcional y recomendado: el estado de resultados (`01`) y el
balance de situación (`02`), para cruzar contra los reportes oficiales. Si es
otra empresa, primero `configurar-empresa` arma su perfil.

Lo que entrega:
- **Excel**: *Flujo de efectivo* (columnas: mes, acumulado del año y, en
  diciembre, año anterior), *Flujo mensual* (anexo opcional con los meses en
  columnas), *Cambios en el patrimonio* (del mes y acumulado), *Variaciones* y
  *Variaciones del mes* (las balanzas cuenta por cuenta, con la línea a la que va
  cada una) y *Verificaciones*. Las cifras son fórmulas que llevan a las hojas de
  variaciones.
- **PDF**: el flujo (vertical) y el patrimonio, cada uno con líneas de firma, y
  el anexo por mes si se pidió. Opcional: "Preparado para" (banco, accionistas).
- **JSON**: el comparativo del año siguiente.

**Requisitos:** Python 3.12 con `openpyxl` y `reportlab` (el PDF).

## Validación hecha

- Con los archivos de contabilidad de 2024 y 2025, la herramienta reproduce **al
  céntimo** sus flujos de efectivo y estados de patrimonio de **2023, 2024 y
  2025** (cada línea, flujo neto y saldos), y cruza con el `01` y el balance de
  cada año. La balanza de diciembre 2024 exportada en 2024 coincide en las 477
  cuentas con la que usó 2025: los años encadenan sin pegar nada a mano.
- Con el formato NIIF, los totales siguen siendo los mismos; solo cambia la
  agrupación y el impuesto pagado sale aparte.
- El Excel recalculado en Excel no tiene celdas con error y todas sus
  diferencias (51 en el cierre de diciembre 2025, incluidas las del anexo
  mensual) dan 0. El cierre de cada mes cuadra con el efectivo de la balanza.
- Ningún dato real quedó en el repo: las pruebas usan una empresa inventada.

## Decisiones (respuestas de contabilidad, 2026-12-04)

1. **Formato NIIF para las PYMES, sección 7.** Operación, inversión y
   financiamiento; el formato anterior de la plantilla de contabilidad ya no se
   genera.
2. **02-02-01 = préstamos con compañías relacionadas**, una sola línea en
   financiamiento.
3. **Impuesto sobre la renta:** el flujo parte del resultado antes de impuesto y
   el ISR pagado va en su línea (NIIF 7.17): el gasto por ISR más la variación
   del ISR por pagar y de los pagos parciales. Se revisa sola que el gasto sea el
   30 % de la utilidad antes de gastos no deducibles (lo que explicó
   contabilidad; 2023 a 2025 cuadran).
4. **Depreciación = gasto del estado de resultados** (NIIF). Si la depreciación
   acumulada se mueve distinto, hubo bajas o ventas de activos y se avisa
   (pasó en 2023: bajas de mobiliario y otros equipos totalmente depreciados).
5. **Excel y PDF.** El PDF lleva firmas (Elaborado / Revisado / Aprobado) y,
   si se indica, para quién es.
6. **Cierre del mes + acumulado del año**, igual todos los meses; en diciembre,
   más el año anterior (respuesta de contabilidad, 2026-12-04).
7. **Retención del 2 % del Estado en el ISR pagado:** es pago a cuenta del ISR
   (art. 23 inc. g de la Ley del ISR) y se acredita en la D-101; en los datos se
   ve: cada marzo baja junto con los pagos parciales y el ISR por pagar.
8. **Efecto del tipo de cambio aparte (NIIF 7.13):** el diferencial cambiario se
   registra solo contra los bancos en dólares (contabilidad), así que el
   diferencial neto es el efecto sobre el efectivo.
9. Se usan los totales de cada rubro de la balanza, sin redondeos.

## Temas resueltos sin cargar a contabilidad

- **Montos fuera de subcuentas** del 03 (aviso REVISAR): el resumen de balanza
  del sistema muestra que son `01-02-01-008-999 CUENTA TRASPASO DE ACTIVOS
  FIJOS` (compras de activos que al mes siguiente pasan a su cuenta; al
  cierre de 2025 quedaba una compra de diciembre ahí) y `02-01-04-001-010 IVA POR INVERSION
  SUJETO A PASIVO` (IVA). El 03 tiene filas fijas y no las lista; los cálculos
  usan los totales de rubro, así que no cambia nada. Si algún día se agregan esas
  filas al reporte, el aviso desaparece.

## Opcional, para más adelante

- **Préstamos recibidos y pagados por separado** (NIIF 7.10, presentación bruta):
  hoy van por su variación neta. Solo haría falta si un banco o el auditor lo
  piden: con el "Resumen de balance de comprobación" del sistema por el año
  completo, en Excel.
- Nombres de quienes firman en el perfil (`"firmas"`).

## Impuestos de Costa Rica en el flujo

| Cuenta | Qué es | Dónde va |
|---|---|---|
| ISR por pagar, pagos parciales (art. 22 LISR), retención 2 % del Estado (art. 23 inc. g LISR) | Impuesto sobre las utilidades de la empresa y sus pagos a cuenta | Impuesto sobre la renta pagado (NIIF 7.17) |
| IVA ventas / IVA compras (13 % y tarifas reducidas), IVA por inversión del sujeto pasivo | IVA: la empresa lo cobra y lo acredita | Variación en impuestos por pagar / gastos anticipados (operación) |
| Retención remesas al exterior, impuesto al salario de empleados | Retenciones que la empresa hace por cuenta de otros | Variación en impuestos por pagar (operación) |

La tarifa general de renta de personas jurídicas es 30 %; empresas pequeñas
(renta bruta bajo el umbral del decreto anual) pagan por tramos de 5 % a 20 %:
la revisión del ISR de cada perfil lleva su propia `"tasa"`. Fuentes: Ley del
Impuesto sobre la Renta (Ley 7092) arts. 22 y 23; Ley 9635 (IVA); guías de
firmas (Deloitte, PwC, EY, KPMG) consultadas el 2026-12-04.

## Pensado para poder venderse más adelante

El cálculo está separado en `skills/estados-financieros/scripts/eeff/`, un
núcleo que **no depende de Claude, del plugin ni de Grupo Visión**:

- Todo lo propio de la empresa vive en un **perfil JSON**
  (`perfiles/grupo-vision.json`): qué cuenta va a qué línea, etiquetas,
  formato, revisiones (como la del 30 % del ISR). Otra empresa = otro perfil, y
  ese perfil **se propone solo** desde la balanza del cliente
  (`eeff/proponer.py` + `perfiles/plantilla-niif.json`): dar de alta un cliente
  es confirmar una tabla, no programar.
- La lectura de la balanza está aislada (`eeff/balanza.py`): otro sistema
  contable = otro lector que devuelva lo mismo.
- La presentación (`eeff/presentacion.py`) es una sola para la vista previa, el
  Excel y el PDF; el PDF se arma sin Excel (reportlab), así que corre en un
  servidor.
- El resultado sale como Excel, PDF **y** JSON, así que una aplicación web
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

Empresa inventada (20 pruebas): flujo y patrimonio, cuenta sin clasificar
(frena), dividendos (avisa y cuadra), montos fuera de subcuentas, flujo dentro
del mismo año, empresa nueva, comparativo calculado desde balanzas, la línea de
comandos, ISR pagado aparte con subcuentas dentro de su rubro, depreciación
desde el gasto con bajas, efecto del tipo de cambio, cierre del mes +
acumulado (Excel, PDF, firmas y "preparado para"), que un mes cuya balanza
anterior no cuadra frene, anexo mensual que suma el anual,
propuesta de perfil (y que pida decidir lo desconocido), perfiles inválidos.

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
  Necesita Python 3.12 con `openpyxl` y `reportlab`
  (`python -m pip install --user openpyxl reportlab`).
  Para actualizarla después de un commit: `python scripts/publicar-plugin-onedrive.py
  contabilidad --copiar` desde la raíz del repo.
