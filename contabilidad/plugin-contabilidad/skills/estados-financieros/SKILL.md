---
name: estados-financieros
description: Arma el estado de flujo de efectivo (método indirecto, NIIF para las PYMES sección 7) y el estado de cambios en el patrimonio a partir de la balanza de comprobación, con el cierre del mes y el acumulado del año, con verificaciones de cuadre, un Excel auditable (cada cifra es una fórmula que lleva a la cuenta de donde sale) y un PDF para entregar. Usar cuando contabilidad pide "el flujo de efectivo", "el estado de cambios en el patrimonio", "los estados financieros del cierre", "el flujo de 2025", "el flujo mensual", o pregunta por qué no cuadra el efectivo o el patrimonio.
---

# Estados financieros: flujo de efectivo y cambios en el patrimonio

Quien lo usa es de contabilidad: hablarle en términos contables, sin
tecnicismos de programación. Los montos los calcula **solo** el script; nunca
calcular, redondear ni "corregir" cifras a mano en la conversación.

## Reglas que no se rompen

- **Los archivos de entrada no se modifican nunca** (balanzas, libros hechos a
  mano, el 01 y el 02). Solo se leen.
- **Los datos financieros no salen de la computadora** ni se copian al repo del
  plugin. La salida va a la carpeta que diga la persona.
- **Nada se pisa**: si el Excel o el PDF ya existen, el script crea " V2", " V3".
- **Primero vista previa, después archivos** (mismo flujo que en preventa):
  mostrar el resumen, esperar el "sí", y recién ahí generar.
- Si el script da **ERROR**, no se genera nada. Explicar el error en palabras
  simples y preguntar; nunca "arreglarlo" cambiando el perfil por cuenta
  propia (ver paso 4).
- El formato es el de **NIIF para las PYMES, sección 7** (lo eligió contabilidad
  el 2026-12-04). No cambiar etiquetas ni la agrupación sin que ella lo pida.

## Paso 1. Reunir los archivos

Antes de pedir nada, preguntar **de qué empresa** es y si es la primera vez
que se usa con ella. Si no tiene perfil, primero el skill `configurar-empresa`.
El de Grupo Visión es `perfiles/grupo-vision.json`.

Qué archivos pedir según el caso (siempre también la **carpeta de salida**):

| Caso | Balanza del período | Cierre anterior | Columna comparativa |
|---|---|---|---|
| **Año normal** (ya se usó el año pasado) | el 03 del año | el 03 del año anterior (toma diciembre) | el JSON `flujo-efectivo-<año anterior>.json` que dejó la corrida pasada |
| **Grupo Visión 2025** (primer año con la herramienta) | el 03 de 2025 | el 03 de 2024 (`BALANCE DE COMPROBACION.xlsx` de 2024) | se calcula con el cierre de 2023, que está en el libro de flujo 2024 de contabilidad: hoja `VARIACIONES`, columna O (`--comparativo-balanza`) |
| **Primer año con la herramienta, otra empresa** | el 03 del año | el 03 del año anterior | el 03 de **hace dos años**: el comparativo se calcula (`--comparativo-balanza`) |
| **El año anterior fue el primero de la empresa** | el 03 del año | el 03 del año anterior | se calcula desde cero (`--comparativo-primer-anio`) |
| **Empresa nueva** (primer período, no hay cierre anterior) | el 03 del período | ninguno: todo empieza en cero (`--sin-anterior`) | ninguna (no hay año anterior) |

Opcional en todos los casos, y recomendado: el **estado de resultados (01)** y
el **balance de situación (02)** exportados, para cruzar que lo calculado da lo
mismo que los reportes oficiales. (En los archivos de 2024 los nombres cambian:
el balance de situación se llama "03 GVCR - Balance General anual" y la balanza
"BALANCE DE COMPROBACION".)

Si la empresa existía pero el sistema no le da la balanza del cierre anterior,
no se puede armar el flujo de este año: casi todo sistema contable genera la
balanza a cualquier fecha (al 31 de diciembre del año anterior); pedírsela así.
Sin ella, como mucho se arma el patrimonio, no el flujo.

Para saber qué columna es qué mes y año (los libros hechos a mano mezclan
años), correr:

```
python -I scripts/ver_columnas.py "<archivo.xlsx>"
```

**Cierre del mes + acumulado (lo que pidió contabilidad):** si la balanza trae
columnas de meses, los estados salen **solos** con dos columnas: el mes (cierre
del mes anterior contra el del mes) y el acumulado del año (cierre del año
anterior contra el mes). Sirve igual todos los meses; en diciembre sale además
la columna del año anterior. Por defecto toma el último mes con saldos; para
otro mes, `--mes N`. El patrimonio sale en dos bloques: movimiento del mes y
acumulado del año. `--mensual` agrega el anexo con todos los meses en columnas.
`--solo-acumulado` quita la columna del mes.

## Paso 2. Vista previa

Año normal:

```
python -I scripts/generar_estados.py --perfil perfiles/grupo-vision.json --balanza "<03 del año>" --anterior "<03 del año anterior>" --comparativo "<flujo-efectivo-<año anterior>.json>" --estado-resultados "<01>" --balance "<02>" --mensual --vista-previa
```

Grupo Visión 2025 (confirmar con `ver_columnas.py` que la columna O de
VARIACIONES del libro 2024 es diciembre 2023):

```
python -I scripts/generar_estados.py --perfil perfiles/grupo-vision.json --balanza "<03 de 2025>" --anterior "<03 de 2024>" --comparativo-balanza "<libro de flujo 2024>" --comparativo-balanza-hoja VARIACIONES --comparativo-balanza-columna O --estado-resultados "<01 de 2025>" --balance "<02 de 2025>" --mensual --vista-previa
```

Los otros casos cambian solo esas opciones: `--comparativo-balanza "<03 de hace
dos años>"`, `--comparativo-primer-anio`, o `--sin-anterior` (sin `--anterior`
ni comparativo).

Mostrarle a la persona, en una tabla:
- el flujo con sus columnas (mes, acumulado y, en diciembre, año anterior):
  operación hasta "Efectivo generado por las operaciones", el impuesto sobre la
  renta pagado, inversión, financiamiento, aumento neto, efecto del tipo de
  cambio y saldos;
- el estado de cambios en el patrimonio (del mes y acumulado);
- el resumen del anexo mensual, si se pidió;
- las verificaciones: primero las que dicen **ERROR** o **REVISAR**, explicadas
  en una frase cada una; las **NOTA** son temas pendientes con contabilidad,
  mencionarlas sin alarmar.

Preguntar si se generan los archivos. No generar nada sin el "sí".

## Paso 3. Generar

El mismo comando, sin `--vista-previa` y con `--salida "<carpeta>"`. Si
dicen para quién es (banco, accionistas...), agregar `--preparado-para "<quién>"`.
Deja (en meses que no son diciembre el nombre lleva `<año>-<mes>`):
- `Flujo de efectivo y patrimonio <año>.xlsx` con las hojas: Flujo de efectivo,
  Flujo mensual (si se pidió), Cambios en el patrimonio, Variaciones (acumulado:
  las dos balanzas cuenta por cuenta y la línea a la que va cada una),
  Variaciones del mes y Verificaciones.
- `Flujo de efectivo y patrimonio <año>.pdf`: el flujo (vertical) y el
  patrimonio, cada uno con sus líneas de firma (Elaborado / Revisado / Aprobado,
  según el perfil), y el anexo por mes si se pidió (`--sin-pdf` si no lo quieren).
- `flujo-efectivo-<año>.json`: **hay que guardarlo**, es el comparativo del año
  que viene.

Decir dónde quedaron los archivos. Las filas y la columna "Diferencia" del
Excel tienen que dar 0; si alguien edita la hoja Variaciones, los estados se
recalculan solos.

## Paso 4. Si sale un error o un REVISAR

- **"Cuentas clasificadas"** (error): apareció una cuenta de balance con saldo
  que el perfil no asigna a ninguna línea (por ejemplo, una cuenta nueva). Usar
  el skill `configurar-empresa`, "Completar un perfil que ya existe": propone a
  qué línea va, contabilidad confirma, y se escribe una copia del perfil en la
  carpeta de trabajo para correr con `--perfil` apuntando a esa copia. Si es el
  de Grupo Visión, avisarle a Fabián para que lo suba al plugin.
- **"Flujo cuadra con el efectivo"** (error): casi siempre es consecuencia de lo
  anterior. Si no, revisar que las dos balanzas sean de las fechas correctas.
- **"Balanza ... cuadra"** (error): la balanza exportada no suma cero; pedir que
  la vuelvan a exportar.
- **"Cruce con ..."** (error): lo calculado no coincide con el 01 o el 02;
  revisar que sean del mismo período y la misma versión del cierre.
- **"Depreciación = gasto del período"** (revisar): la depreciación acumulada se
  movió distinto del gasto: hubo bajas o ventas de activos. Preguntar si hubo
  venta (ingreso y ganancia o pérdida); el flujo usa el gasto, como pide NIIF.
- **"Impuesto sobre la renta"** (revisar): el gasto por ISR no es el 30 % de la
  utilidad antes de gastos no deducibles; preguntar si falta un asiento de
  cierre del impuesto.
- **"Movimientos de patrimonio"** (revisar): hubo aportes, dividendos o ajustes
  de períodos anteriores; preguntar qué fueron.
- **"Mes N: ..."** (error): el problema está en la columna del mes (por ejemplo,
  la balanza del mes anterior no cuadra). Revisar esa columna de la balanza.

## Qué hay detrás (por si preguntan)

- `scripts/eeff/`: el núcleo de cálculo. No depende de Claude ni de Grupo
  Visión; todo lo propio de la empresa está en el perfil (qué cuenta va a qué
  línea, etiquetas, formato, revisiones como la del 30 % del ISR).
- Método: el efecto en efectivo de cada cuenta de balance es la variación de
  su saldo con el signo cambiado; si todas las cuentas tienen línea, la suma da
  exactamente la variación del efectivo. Se usan los totales de cada rubro (el
  reporte a veces trae montos en un total que no aparecen en ninguna subcuenta;
  eso se avisa como REVISAR). Una subcuenta puede ir a otra línea que su rubro:
  el ISR por pagar y los pagos parciales de ISR van a "Impuesto sobre la renta
  pagado" y el rubro se queda con el resto.
- El flujo parte del resultado **antes** de impuesto; el gasto por ISR se resta
  en "Impuesto sobre la renta pagado", que así muestra lo pagado en efectivo
  (NIIF 7.17). La depreciación es la del estado de resultados.
- **Impuestos de Costa Rica:** en "Impuesto sobre la renta pagado" van el ISR por
  pagar, los pagos parciales (art. 22 de la Ley del ISR) y la retención del 2 %
  del Estado (art. 23 inc. g: pago a cuenta que se acredita en la D-101). El IVA
  (13 % y tarifas reducidas, incluido el IVA por inversión del sujeto pasivo),
  la retención de remesas al exterior y el impuesto al salario de los empleados
  son impuestos que la empresa cobra o retiene por cuenta de otros: van en
  "Variación en impuestos por pagar".
- **Tipo de cambio (NIIF 7.13):** el diferencial cambiario se registra solo contra
  los bancos en dólares (lo confirmó contabilidad), así que el diferencial neto
  del período se quita de operación (no es flujo) y se muestra aparte como
  "Efecto de las variaciones en el tipo de cambio sobre el efectivo".
- Validado al céntimo con los cierres 2023, 2024 y 2025 de Grupo Visión.
- Pruebas: `python scripts/pruebas/test_eeff.py` (empresa inventada).
