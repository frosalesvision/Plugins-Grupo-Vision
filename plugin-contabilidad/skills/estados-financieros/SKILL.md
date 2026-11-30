---
name: estados-financieros
description: Arma el estado de flujo de efectivo (método indirecto) y el estado de cambios en el patrimonio a partir de la balanza de comprobación, con verificaciones de cuadre y un Excel auditable (cada cifra es una fórmula que lleva a la cuenta de donde sale). Usar cuando contabilidad pide "el flujo de efectivo", "el estado de cambios en el patrimonio", "los estados financieros del cierre", "el flujo de 2025", un flujo mensual o trimestral, o pregunta por qué no cuadra el efectivo o el patrimonio.
---

# Estados financieros: flujo de efectivo y cambios en el patrimonio

Quien lo usa es de contabilidad: hablarle en términos contables, sin
tecnicismos de programación. Los montos los calcula **solo** el script; nunca
calcular, redondear ni "corregir" cifras a mano en la conversación.

## Reglas que no se rompen

- **Los archivos de entrada no se modifican nunca** (balanzas, el libro hecho a
  mano, el 01 y el 02). Solo se leen.
- **Los datos financieros no salen de la computadora** ni se copian al repo del
  plugin. La salida va a la carpeta que diga la persona.
- **Nada se pisa**: si el Excel ya existe, el script crea " V2", " V3".
- **Primero vista previa, después archivos** (mismo flujo que en preventa):
  mostrar el resumen, esperar el "sí", y recién ahí generar.
- Si el script da **ERROR**, no se genera nada. Explicar el error en palabras
  simples y preguntar; nunca "arreglarlo" cambiando el perfil por cuenta
  propia (ver paso 4).
- No cambiar la presentación que usa contabilidad sin que ella lo apruebe. La
  hoja "Flujo NIIF (propuesta)" es solo una propuesta al lado de la suya.

## Paso 1. Reunir los archivos

Antes de pedir nada, preguntar **de qué empresa** es y si es la primera vez
que se usa con ella. Si no tiene perfil, primero el skill `configurar-empresa`.
El de Grupo Visión es `perfiles/grupo-vision.json`.

Qué archivos pedir según el caso (siempre también la **carpeta de salida**):

| Caso | Balanza del período | Cierre anterior | Columna comparativa |
|---|---|---|---|
| **Año normal** (ya se usó el año pasado) | el 03 del año | el 03 del año anterior (toma diciembre) | el JSON `flujo-efectivo-<año anterior>.json` que dejó la corrida pasada |
| **Primer año con la herramienta, con el flujo hecho a mano del año anterior** (Grupo Visión en 2025) | el 03 del año | el libro hecho a mano, hoja `VARIACIONES`, columna de diciembre del año anterior | el mismo libro (hoja "FLUJO DE EFECTIVO") |
| **Primer año con la herramienta, sin nada hecho a mano** | el 03 del año | el 03 del año anterior | el 03 de **hace dos años**: el comparativo se calcula (`--comparativo-balanza`) |
| **El año anterior fue el primero de la empresa** | el 03 del año | el 03 del año anterior | se calcula desde cero (`--comparativo-primer-anio`) |
| **Empresa nueva** (primer período, no hay cierre anterior) | el 03 del período | ninguno: todo empieza en cero (`--sin-anterior`) | ninguna (no hay año anterior) |

Opcional en todos los casos, y recomendado: el **estado de resultados (01)** y
el **balance de situación (02)** exportados, para cruzar que lo calculado da lo
mismo que los reportes oficiales.

Si la empresa existía pero el sistema no le da la balanza del cierre anterior,
no se puede armar el flujo de este año: casi todo sistema contable genera la
balanza a cualquier fecha (al 31 de diciembre del año anterior); pedírsela así.
Sin ella, como mucho se arma el patrimonio, no el flujo.

Para saber qué columna es qué mes y año (los libros hechos a mano mezclan
años), correr:

```
python -I scripts/ver_columnas.py "<archivo.xlsx>"
```

Para un **flujo mensual o trimestral** se usa la misma balanza dos veces: como
actual (columna del mes final) y como anterior (columna del mes de cierre
anterior). El script detecta que es el mismo año y calcula el resultado del
período como la diferencia del acumulado.

## Paso 2. Vista previa

Año normal:

```
python -I scripts/generar_estados.py --perfil perfiles/grupo-vision.json --balanza "<03 del período>" --anterior "<03 del año anterior>" --comparativo "<flujo-efectivo-<año anterior>.json>" --estado-resultados "<01>" --balance "<02>" --vista-previa
```

Grupo Visión 2025 (libro hecho a mano; confirmar con `ver_columnas.py` que la
columna O de VARIACIONES es diciembre del año anterior):

```
python -I scripts/generar_estados.py --perfil perfiles/grupo-vision.json --balanza "<03 del período>" --anterior "<libro hecho a mano>" --anterior-hoja VARIACIONES --anterior-columna O --comparativo-libro "<libro hecho a mano>" --estado-resultados "<01>" --balance "<02>" --vista-previa
```

Los otros casos cambian solo esas opciones: `--comparativo-balanza "<03 de hace
dos años>"`, `--comparativo-primer-anio`, o `--sin-anterior` (sin `--anterior`
ni comparativo).

Mostrarle a la persona, en una tabla:
- el flujo en su formato (líneas, subtotales, flujo neto, saldo inicial y final),
  con la columna comparativa si la hay;
- el estado de cambios en el patrimonio (saldo inicial, movimientos, saldo final);
- las verificaciones: primero las que dicen **ERROR** o **REVISAR**, explicadas
  en una frase cada una; las **NOTA** son preguntas pendientes con
  contabilidad, mencionarlas sin alarmar.

Preguntar si se genera el Excel. No generar nada sin el "sí".

## Paso 3. Generar

El mismo comando, sin `--vista-previa` y con `--salida "<carpeta>"`. Deja:
- `Flujo de efectivo y patrimonio <año>.xlsx` con las hojas: Flujo de efectivo
  (su formato), Flujo NIIF (propuesta), Cambios en el patrimonio, Variaciones
  (las dos balanzas cuenta por cuenta y la línea a la que va cada una) y
  Verificaciones.
- `flujo-efectivo-<año>.json`: **hay que guardarlo**, es el comparativo del año
  que viene.

Decir dónde quedaron los dos archivos. Las filas "Diferencia (debe ser 0)" del
Excel tienen que dar 0; si alguien edita la hoja Variaciones, los estados se
recalculan solos.

## Paso 4. Si sale un error

- **"Cuentas clasificadas"**: apareció una cuenta de balance con saldo que el
  perfil no asigna a ninguna línea (por ejemplo, una cuenta nueva). Usar el
  skill `configurar-empresa`, "Completar un perfil que ya existe": propone a
  qué línea va, contabilidad confirma, y se escribe una copia del perfil en la
  carpeta de trabajo para correr con `--perfil` apuntando a esa copia. Si es el
  de Grupo Visión, avisarle a Fabián para que lo suba al plugin.
- **"Flujo cuadra con el efectivo"**: casi siempre es consecuencia de lo
  anterior. Si no, revisar que las dos balanzas sean de las fechas correctas.
- **"Balanza ... cuadra"**: la balanza exportada no suma cero; pedir que la
  vuelvan a exportar.
- **"Cruce con ..."**: lo calculado no coincide con el 01 o el 02; revisar que
  sean del mismo período y la misma versión del cierre.

## Qué hay detrás (por si preguntan)

- `scripts/eeff/`: el núcleo de cálculo. No depende de Claude ni de Grupo
  Visión; todo lo propio de la empresa está en `perfiles/grupo-vision.json`
  (qué cuenta va a qué línea, etiquetas, formatos, preguntas pendientes).
- Método: el efecto en efectivo de cada cuenta de balance es la variación de
  su saldo con el signo cambiado; si todas las cuentas tienen línea, la suma da
  exactamente la variación del efectivo. Se usan los totales de cada rubro, no
  la suma de subcuentas (el reporte a veces trae montos en un total que no
  aparecen en ninguna subcuenta; eso se avisa como REVISAR).
- Pruebas: `python scripts/pruebas/test_eeff.py` (empresa inventada).
