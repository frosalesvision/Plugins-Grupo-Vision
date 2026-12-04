---
name: configurar-empresa
description: Arma (o completa) el perfil de una empresa para los estados financieros, es decir, a qué línea del flujo de efectivo y a qué columna del patrimonio va cada rubro de su balanza. Propone todo a partir de los nombres de las cuentas y contabilidad solo confirma o corrige. Usar con una empresa o cliente nuevo ("configurá la empresa X", "armá el perfil", "es la primera vez que usamos esto con esta empresa"), o cuando el skill estados-financieros frena porque una cuenta con saldo no tiene línea (cuenta nueva).
---

# Configurar una empresa (perfil de cuentas)

El perfil es un archivo JSON que dice qué cuenta de la balanza va a qué línea
del flujo de efectivo y a qué columna del patrimonio, más las etiquetas y el
formato. **No lleva montos**, solo la estructura del catálogo de cuentas. Lo
usa el skill `estados-financieros`.

Nadie lo escribe a mano: el script lee la balanza y propone; la persona de
contabilidad confirma o corrige en una tabla.

## Reglas

- Es una **propuesta** hasta que contabilidad la confirma. No escribir el perfil
  con cuentas en "DECIDIR" ni dar por buenas las "REVISAR" sin preguntar.
- La balanza no se modifica; solo se lee.
- **Dónde se guarda el perfil:** el de Grupo Visión vive en el plugin
  (`../estados-financieros/perfiles/grupo-vision.json`) y solo Fabián lo
  actualiza. El de cualquier otra empresa va a la carpeta de trabajo de esa
  empresa, **nunca al repo del plugin** (su catálogo de cuentas es información
  del cliente).

## Paso 1. Empresa nueva para la herramienta

Pedir la balanza de comprobación más reciente (con todas sus cuentas) y el
nombre legal de la empresa. Si no se sabe qué columna es el último mes:
`python -I ../estados-financieros/scripts/ver_columnas.py "<balanza>"`.

```
python -I ../estados-financieros/scripts/proponer_perfil.py --balanza "<balanza>" --empresa "<Nombre S.A.>"
```

Muestra cada rubro del balance (activo corriente, no corriente, pasivos,
patrimonio) con su saldo, a dónde lo mandaría y por qué ("dice 'por cobrar'").
Mostrarle a la persona una tabla con eso, en este orden:

1. **DECIDIR**: cuentas con saldo que no reconoce. Hay que decir a dónde van.
2. **REVISAR**: lo propuso por contexto, no por el nombre (por ejemplo, una
   cuenta por pagar a largo plazo: ¿préstamo o compañía relacionada?).
3. El resto, para que lo confirme de un vistazo.

El formato del flujo es el de NIIF para las PYMES, sección 7 (operación,
inversión, financiamiento). Las líneas que no tienen cuentas no aparecen.
Además busca solo:
- las cuentas del **impuesto sobre la renta** (gasto, ISR por pagar y pagos
  parciales): si las encuentra, el flujo parte del resultado antes de impuesto
  y muestra el ISR pagado aparte (NIIF 7.17). Confirmarlas con contabilidad; la
  revisión del porcentaje (ej. 30 %) se agrega a mano en el perfil (`"tasa"`);
- el **gasto por depreciación** del estado de resultados: el flujo usa ese gasto
  y avisa si hubo bajas de activos. Si no lo encuentra, usa la variación de la
  depreciación acumulada.

En Costa Rica, junto al ISR por pagar busca también los pagos parciales y la
retención del 2 % del Estado (son pagos a cuenta del ISR). El **efecto del tipo
de cambio** no se propone solo: depende de cómo registre la empresa el
diferencial cambiario. Si lo registra solo contra los bancos en moneda
extranjera (como Grupo Visión), se agregan a mano dos líneas como las de
`perfiles/grupo-vision.json` (`ajuste_tipo_cambio` y `efecto_tipo_cambio`).

## Paso 2. Corregir y escribir

Cada corrección es un `--asignar CUENTA=DESTINO` (los destinos posibles salen
al final de la propuesta, por ejemplo `cxc`, `prestamos`, `relacionadas`,
`capital`, `acumulados`, `ninguna`). Volver a correr con las correcciones y,
cuando no quede nada por decidir, agregar `--salida "<carpeta de la empresa>\perfil-<empresa>.json"`.
El script no escribe mientras quede algo en DECIDIR y nunca pisa un perfil
existente (crea " V2").

## Paso 3. Probarlo

Pasar al skill `estados-financieros` con `--perfil` apuntando al perfil nuevo
y `--vista-previa`. Si todo cuadra, el perfil sirve. Si la empresa nunca tuvo
cierre anterior, ver "Empresa nueva" en ese skill.

## Completar un perfil que ya existe (cuenta nueva)

Cuando `estados-financieros` frena con "Cuentas clasificadas" porque apareció
una cuenta con saldo sin línea:

```
python -I ../estados-financieros/scripts/proponer_perfil.py --balanza "<balanza>" --base "<perfil actual>"
```

Solo muestra las cuentas que ese perfil todavía no tiene. Con el OK de
contabilidad: `--asignar` y `--salida` a una **copia** en la carpeta de trabajo
(el perfil original no se toca). Si es el de Grupo Visión, avisarle a Fabián
para que lo suba al plugin.

## Formato propio (como el de Grupo Visión)

Si la empresa ya presenta su flujo con otra agrupación y quiere mantenerla, el
perfil admite más de un formato (el de Grupo Visión tiene el suyo y la
propuesta NIIF). Eso se arma a mano a partir del perfil propuesto: pedírselo a
Fabián.
