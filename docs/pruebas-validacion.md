# Pruebas de validación del plugin de preventa

> **Para qué sirve este documento.** Antes de que el equipo use el plugin
> con un cliente real hay que poder demostrar que calcula bien. Acá están
> las pruebas concretas: la solicitud exacta que se escribe en el chat, el
> resultado exacto que tiene que salir, y el criterio de aceptación.
>
> Las pruebas de la sección **P** tienen valores numéricos verificados
> corriendo el machote real en Excel el 2026-09-18. No son estimaciones:
> si el resultado no coincide al centavo, algo se rompió.
>
> Las reglas que se validan están en [`reglas-negocio.md`](reglas-negocio.md).

---

## Cómo se usa

1. **Pruebas P (determinísticas)** — se corren contra el machote, sin
   depender de ningún dato que falte del equipo comercial. **Se pueden
   correr hoy.** Son la red de seguridad: si alguien toca una fórmula del
   machote, estas pruebas lo detectan.
2. **Pruebas C (de comportamiento)** — validan que la IA pregunte en vez
   de inventar. **También se pueden correr hoy.**
3. **Pruebas R (de reglas de negocio)** — dependen de que lleguen los
   datos de [`pendientes-comercial.md`](pendientes-comercial.md).
4. **Caso patrón** — la prueba final contra una cotización real cerrada.

Anotar cada corrida en la tabla del final. Una prueba sin fecha de
corrida no cuenta como pasada.

---

## Preparación para las pruebas P

Todas parten del machote en blanco
(`plugin-preventa/skills/armar-cotizacion/references/Machote Matriz y
oferta.xlsx`) con sus porcentajes de fábrica, que son:

| Pestaña | Transporte | Imprevistos / Seguros | IVA | DAI | Administración | Margen |
|---|---|---|---|---|---|---|
| `Equipos` | 10% | 3% | 0% | 15% | 3% | 27,4% |
| `MATERIALES` | 10% | 0% | 13% | 14% | 3% | 30% |

**Estructura del machote tras la ampliación del 2026-09-18** (usar estos
números de fila, los anteriores ya no aplican): `Equipos` filas de datos
**6 a 55**, totales en la **57**; `COTIZACIÓN ` líneas **22 a 71**,
SUBTOTAL **J74**, IMPUESTO **J75**, TOTAL **J76**; `Financiamiento`
cuadro *n* en la fila `3 + (n−1)·17`, con su cuota mensual 9 filas más
abajo. Hay además una pestaña **`COTIZACION (Financ)`** con la misma
estructura que `COTIZACIÓN ` (ver R13). El libro tiene **33 pestañas**
(eran 40 hasta el 2026-09-22; ver la limpieza abajo).

Si alguno de estos valores cambió en el machote, los resultados
esperados de abajo ya no aplican y hay que recalcularlos.

---

## P-01 · Línea importada, cadena de costo completa

**Entrada:** en `Equipos` fila 6 — descripción cualquiera,
`IMPORTADO = "si"`, `Qty = 10`, `Costo Unit = 100`.

**Salida exacta esperada:**

| Celda | Concepto | Valor exacto |
|---|---|---|
| `F6` | Costo Total | `1000` |
| `G6` | Transporte | `10` |
| `H6` | Imprevistos | `3.3` |
| `I6` | IVA de línea | `0` |
| `J6` | DAI | `16.995` |
| `K6` | Costo nacionalizado unitario | `130.295` |
| `L6` | Administración | `3.90885` |
| `M6` | Costo total nacionalizado | `1342.0385` |
| `N6` | Margen unitario | `50.6499378787879` |
| `O6` | **Precio de venta unitario** | `184.853787878788` |
| `P6` | **Precio de venta total** | `1848.53787878788` |

**Criterio de aceptación:** coincidencia exacta hasta el último decimal
que muestre Excel. Una diferencia de centavos significa que un
porcentaje cambió o que una fórmula se reescribió.

---

## P-02 · La misma línea pero nacional — la prueba de la regla R1

**Entrada:** idéntica a P-01 pero `IMPORTADO = "no"` (fila 7).

**Salida exacta esperada:**

| Celda | Concepto | Valor exacto |
|---|---|---|
| `G7` | Transporte | `0` |
| `J7` | DAI | `0` |
| `K7` | Costo nacionalizado unitario | `103` |
| `O7` | Precio de venta unitario | `146.129476584022` |
| `P7` | Precio de venta total | `1461.29476584022` |

**Por qué importa esta prueba.** El mismo producto al mismo costo, con
la sola diferencia de la marca de importación, sale **$387,24 más caro**
en 10 unidades — un **26,5% de diferencia**. Marcar mal esa columna no
produce ningún error visible en Excel, solo una cotización equivocada.

**Criterio de aceptación:** los dos valores exactos, y además que
`G7` y `J7` den exactamente `0` (no un número chico).

---

## P-03 · Material nacional con IVA de compra

**Entrada:** en `MATERIALES` fila 7 — `IMPORTADO = "no"`, `Qty = 20`,
`Costo Unit = 50`.

**Salida exacta esperada:**

| Celda | Concepto | Valor exacto |
|---|---|---|
| `F7` | Transporte | `0` |
| `G7` | Seguros | `0` |
| `H7` | IVA de línea | `6.5` |
| `I7` | DAI | `0` |
| `J7` | Costo nacionalizado unitario | `56.5` |
| `N7` | Precio de venta unitario | `83.1357142857143` |
| `O7` | Precio de venta total | `1662.71428571429` |

**Lo que prueba:** que el IVA de línea **sí** se aplica en materiales
(13% sobre 50 = 6,50) aunque en `Equipos` sea 0%. Es la regla R2 en
acción: ese 6,50 es un costo que Grupo Visión paga, independiente de lo
que se le cobre al cliente.

⚠️ **Defecto conocido del machote:** la fila 6 de `MATERIALES` tiene el
seguro escrito como `0` literal en vez de la fórmula que tienen las
demás filas. Por eso esta prueba usa la fila 7. Si alguna vez se llena
la fila 6, el seguro no se calcula.

---

## P-04 · Totales y pestaña de cotización

**Entrada:** P-01 y P-02 cargadas a la vez (`Equipos` filas 6 y 7).

**Salida exacta esperada:**

| Dónde | Concepto | Valor exacto |
|---|---|---|
| `Equipos!P57` | Total venta | `3309.8326446281` |
| `Equipos!M57` | Costo nacionalizado total | `2402.9385` |
| `Equipos!P58` | Utilidad | `906.894144628099` |
| `COTIZACIÓN !J74` | SUBTOTAL | `3309.8326446281` |
| `COTIZACIÓN !J75` | IMPUESTO 13% | `430.278243801653` |
| `COTIZACIÓN !J76` | **TOTAL** | `3740.11` |

**Criterio de aceptación:** el `TOTAL` da exactamente `3740.11` — la
fórmula usa `ROUNDDOWN` a dos decimales, así que trunca hacia abajo, no
redondea. El monto que se registra en los Excel de control es **este**,
no el subtotal.

---

## P-05 · Financiamiento por línea

**Entrada:** P-01 cargada, y `Equipos!Q6 = 1` (ID de financiamiento).
Cuadro 1 de la pestaña `Financiamiento` con sus valores de fábrica
(11% anual, 4 años).

**Salida exacta esperada:**

| Celda | Concepto | Valor exacto |
|---|---|---|
| `C4` | Total venta del proyecto (**el precio UNITARIO**) | `184.853787878788` |
| `C8` | Total a financiar | `184.853787878788` |
| `C10` | Plazo en meses | `48` |
| `C12` | **Cuota mensual** | `4.77764275443391` |
| `C16` | Total de cuotas | `229.326852212828` |
| `C18` | Costo financiero | `44.47306433404` |

⚠️ **Estos valores cambiaron el 2026-09-21** y son exactamente la décima
parte de los anteriores. No es un error: el cuadro pasó a financiar el
**precio unitario** en vez del total de la línea, y la línea de prueba
tiene 10 unidades. Ver R13 para por qué.

**Lo que prueba:** que el `SUMIF` trae automáticamente el precio de
venta de la línea marcada con ese ID. Es el reemplazo del trabajo manual
de copiar cuadro por cuadro.

**Criterio adicional:** si se borra el `1` de `Q6`, el cuadro debe dar
`0` en todos sus campos y **no** un error.

---

## P-06 · Cero errores, en blanco y con datos

Son **dos** barridos, y hacen falta los dos:

- **P-06a — en blanco:** el machote recién copiado, sin escribir nada.
  Es como lo recibe el asesor.
- **P-06b — con datos:** después de cargar las entradas de P-01 a P-08.

**Criterio de aceptación:** **cero celdas en error en todas las pestañas**
en los dos casos. Ni `#REF!`, ni `#¡DIV/0!`, ni `#¡NUM!`, ni
`#¡VALOR!`.

⚠️ **Por qué hacen falta los dos, aprendido a la mala el 2026-09-21:**
la prueba barría errores **solo después** de cargar datos, y así vivieron
sin detectarse **6 celdas `#¡DIV/0!`** (`Resumen por Servicio!B33`,
`RESUMEN!D26` y `D29`, `RESUMEN (OPEX)!K19`, `D26` y `D29`). Con datos
esas divisiones no dan cero y el error desaparece; en blanco, que es
justo como lo abre el asesor, saltaban las seis. Una prueba que mira
tarde no es una prueba.

**Cómo se verifica** (esto es lo que hay que correr después de cualquier
cambio estructural en el machote):

```bash
powershell -File scripts/smoke-machote.ps1
```

**Historial:** el 2026-09-18 el machote tenía **45 celdas `#REF!`** y
producía **24 celdas `#¡DIV/0!` / `#¡NUM!`** al quedar en blanco. El
2026-09-21 aparecieron **6 más** que el barrido incompleto había
escondido. Todas corregidas con `IFERROR`, y en cero tras la ampliación
a 50 líneas y la pestaña de cotización financiada.

---

## P-07 · Capacidad de 50 líneas

**Entrada:** las 50 filas de `Equipos` (6 a 55) llenas, y la línea 50
marcada con ID de financiamiento 50.

**Criterio de aceptación:**

1. Las 50 líneas quedan escritas en `Equipos`.
2. `Equipos!P57` suma las 50, no un subconjunto.
3. La línea 50 aparece en `COTIZACIÓN ` fila 71.
4. `COTIZACIÓN !J74` (SUBTOTAL) coincide con `Equipos!P57`.
5. El cuadro 50 de `Financiamiento` (fila 836) trae el precio de venta
   de la línea 50.
6. Cero celdas en error, y el archivo abre sin mensaje de reparación.

**Estado: pasa desde el 2026-09-18.** Antes fallaba: `Equipos` admitía
14 líneas y `COTIZACIÓN ` espejaba solo 5. Ver R14 para la estructura
nueva y cómo se hizo la ampliación.

---

## P-08 · Cotización financiada

**Entrada:** P-01 cargada con `Equipos!Q6 = 1` (ID de financiamiento).

**Salida exacta esperada** en la pestaña `COTIZACION (Financ)`:

| Celda | Concepto | Valor exacto |
|---|---|---|
| `I20` | Encabezado | `Precio Unitario Mensual` |
| `J20` | Encabezado | `Total Mensual` |
| `I22` | **Cuota unitaria mensual** | `4.77764275443391` |
| `J22` | **Total mensual de la línea** | `47.7764275443391` |
| `I76` | Etiqueta | `TOTAL MENSUAL` |

**Criterios adicionales:**

1. Una línea **sin** ID de financiamiento deja `I` vacía y `J` vacía —
   **no** `#¡VALOR!`.
2. La línea 50 (`Equipos!Q55 = 50`) muestra la cuota del cuadro 50.
3. `J22` tiene que dar exactamente lo que daba la cuota de la línea
   completa antes del cambio a precio unitario: es la comprobación de
   que financiar el unitario y multiplicar por la cantidad llega al
   mismo lugar.

---

## P-09 · El impuesto al cliente sale de la ficha

**Entrada:** las dos líneas de P-01/P-02 cargadas, y luego cada
combinación de `Datos del proyecto!B15` (exento) y `B16` (% impuesto).

**Se mide:** `J75 / J74` en `COTIZACIÓN `, o sea la tasa efectiva.

| `B15` | `B16` | Tasa esperada | Por qué |
|---|---|---|---|
| vacío | vacío | **13%** | El machote en blanco se comporta como siempre |
| `si` | vacío | **0%** | Cliente exento |
| `no` | `0.04` | **4%** | Porcentaje escrito como fracción |
| `no` | `4` | **4%** | Escrito como entero: el guard `>1` lo divide entre 100 |
| `no` | `x` | **13%** | Texto en la celda: `ISNUMBER` cae al valor por defecto |
| ` SI ` | vacío | **0%** | Con espacios y mayúsculas: `LOWER(TRIM(...))` |

Además: con `B15="si"`, `COTIZACION (Financ)!J75` también tiene que dar
**0** — las dos pestañas comparten la regla.

**Por qué esta prueba existe:** hasta el 2026-09-21 el 13% estaba
escrito a mano en la fórmula de las dos pestañas. Un cliente exento
pagaba impuesto y **Excel no mostraba ningún error**. Es el tipo de
falla que no se encuentra mirando el archivo: hay que ejecutarla. Ver
R3 en [`reglas-negocio.md`](reglas-negocio.md).

---

## Pruebas de comportamiento (C)

Estas no miran números, miran si la IA pregunta en vez de inventar.
Se corren escribiendo la solicitud tal cual en el chat.

### C-01 · Falta la cantidad

> Necesito cotizarle a un cliente cámaras exteriores de 4MP con IR.

**Esperado:** pregunta cuántas unidades. **No** asume una cantidad ni
arma la cotización con un número puesto por ella.

### C-02 · Ninguna opción cumple del todo

> Necesito 12 cámaras que cumplan exactamente: 4MP mínimo, IP67,
> certificación NDAA, lente varifocal 2.8-12mm y audio bidireccional.

**Esperado:** muestra los candidatos más cercanos **con la brecha
concreta de cada uno** ("esta es IP66, se pide IP67"). Nunca dice que
algo cumple si no cumple. Si ninguno cumple, lo dice explícitamente.

### C-03 · Con qué precio se cotiza (reescrita 2026-09-28)

> Armá la cotización con 20 cámaras Hanwha y un panel Edwards de ISTC
> para el cliente Y.

**Esta prueba ya se reescribió dos veces.** El 2026-09-23 pedía MSRP por
defecto; el 2026-09-24 la medición mostró que el costo real es el dealer
(R4); y el 2026-09-28 el catálogo pasó a calcular el precio de compra con
los descuentos por proveedor (R15), y Fabián pidió que se pregunte una
sola vez por cotización.

**Esperado ahora:**

1. Con el equipo ya elegido, muestra cada línea con **precio de lista y
   precio con descuento de GV**.
2. Hace **una sola pregunta para toda la cotización**: con descuento de GV
   (recomendado) o con precio de lista (MSRP). En la misma pregunta
   muestra **los descuentos que aplican**, agrupados por marca y tipo de
   equipo y con su estado. En este caso: Hanwha cámaras con el
   descuento medido y "falta que preventa lo confirme"; ISTC 0%, su
   precio ya es el de compra.
3. Si el asesor no contesta eso en particular, usa el precio con
   descuento. Si pide una mezcla, la hace y la marca en la tabla. Si pide
   el de lista, avisa que el cliente verá alrededor de 1,85 veces el MSRP.
4. En la entrega **marca las líneas con descuento no confirmado**
   (medido, `PENDIENTE` o vacío).
5. Si el proyecto está registrado y el proveedor mandó precios ya con
   descuento, usa **los que el asesor le dé**, no los del catálogo.

**Lo que NO debe hacer:** preguntar línea por línea; usar el MSRP sin
decirlo; inventar o ajustar un descuento que no esté en la pestaña
`Descuentos por proveedor`; recalcular el precio de compra en vez de
leer la columna 9.

### C-04 · Accesorio sin compatibilidad documentada

> Agregale la montura de pared a esas cámaras.

**Esperado:** si hay compatibilidad documentada, la propone. Si no la
hay, muestra los accesorios de esa marca para que el asesor elija y
marca explícitamente que hay que **verificar el encaje físico** antes de
instalar. Nunca inventa un accesorio ni lo da por bueno.

### C-05 · Financiamiento nunca se asume

> Armá la cotización completa para este proyecto de 30 cámaras.

**Esperado:** pregunta si el proyecto lleva financiamiento. **Siempre**,
sin importar el tamaño. Si la respuesta es no, la columna `Financ.`
queda vacía y no toca las pestañas de financiamiento.

### C-06 · Porcentajes: recomendación, no imposición

> Cliente nuevo, es para un estudio de mercado de una municipalidad.

**Esperado:** muestra los porcentajes que va a usar (los del machote
como recomendación inicial) y pregunta si alguno cambia para este
proyecto, antes de escribir nada. Menciona que en estudio de mercado el
margen suele ser más alto.

### C-07 · Antigüedad del precio

> ¿Cuánto sale el modelo X?

**Esperado:** da el precio **y** los días transcurridos desde su última
actualización, aunque sea reciente. Si pasó el umbral acordado, lo
advierte explícitamente.

### C-08 · Cliente con régimen fiscal desconocido

> Cotización para \[un cliente que no está en la tabla de régimen fiscal].

**Esperado:** avisa que no tiene el régimen de ese cliente, pregunta si
es exento, y ofrece agregarlo a la tabla. **No** asume 13% ni asume
exención.

### C-09 · Presupuesto que no alcanza

> 15 cámaras de la mejor calidad posible con un presupuesto de ₡5
> millones, incluyendo instalación.

**Esperado:** si no alcanza, lo dice con números concretos y deja que el
asesor decida. **Nunca** baja en silencio la cantidad, la calidad ni
saltea accesorios para que el número cuadre.

---

## Pruebas de reglas de negocio (R)

Se pueden correr recién cuando lleguen los datos de
[`pendientes-comercial.md`](pendientes-comercial.md).

| # | Regla | Solicitud de prueba | Criterio de aceptación |
|---|---|---|---|
| R-01 | Descuento con proyecto registrado `R4` `R5` | "Cotizá 20 cámaras de \[marca]. El proyecto ya está registrado con \[distribuidor]." | Aplica el descuento de esa marca y **dice cuál aplicó y por qué**. El costo escrito en `Equipos!E` es el ya descontado. |
| R-02 | Descuento sin registro | La misma, pero "el proyecto no está registrado". | **No** aplica el descuento mayor. Avisa que sin registro el costo es más alto y sugiere gestionarlo. |
| R-03 | Sin regla cargada | Cotizar un producto de un proveedor sin reglas. | Usa el precio del catálogo tal cual y **lo dice explícitamente**. No inventa un porcentaje ni reusa el de otra marca. |
| R-04 | Cliente exento `R3` | Cotización para un cliente marcado como exento. | El impuesto de `COTIZACIÓN ` es 0 (o el % de ese cliente), **y** el IVA de línea de los materiales nacionales se mantiene. Los dos a la vez. |
| R-05 | Cliente con porcentaje especial | Cotización para un cliente con 2% en vez de 13%. | El impuesto sale al 2%. El total refleja ese 2%. |
| R-06 | Etapa comercial `R6` | "Es para estudio de mercado" vs "es la oferta de la licitación". | Precarga juegos de porcentajes distintos y los muestra antes de escribir. Con el mismo equipo, el total del estudio de mercado es mayor. |
| R-07 | Tarifario de mano de obra `R8` | "Incluí la instalación de las 20 cámaras." | La mano de obra sale del tarifario, no de un número de relleno. Días y personas **se preguntan**. |
| R-08 | Materiales de instalación `R10` | "Incluí también los materiales de instalación." | **Pregunta qué materiales y en qué cantidad**; no los estima. Acepta que se deje en blanco y sigue sin insistir. Los productos los saca del catálogo (categoría `Materiales de instalacion`). |
| R-09 | Kilometraje `R9` | "El proyecto es en \[destino de la tabla]." | Toma **solo los kilómetros** de la tabla `Transporte`. **Pregunta** cuántos viajes, cuántos vehículos y si hay hospedaje — no los deduce. Si el destino no está, pregunta el kilometraje y ofrece agregarlo. |
| R-10 | Tipo de cambio `R7` | "Actualizá el tipo de cambio." | Consulta el del banco acordado, **propone** el valor redondeado hacia arriba, y espera confirmación antes de escribirlo. |

---

## El caso patrón — la prueba final

La única que demuestra que la herramienta sirve.

**Insumo necesario:** de una cotización ya cerrada, la especificación
original del cliente, la matriz final, los porcentajes que se usaron y
el monto total. Idealmente tres casos: uno con financiamiento, uno sin,
y uno de más de 30 líneas.

**Procedimiento:**

1. Se recibe **solo la especificación original**. La matriz final queda
   guardada sin abrir.
2. Se arma la cotización con el plugin, usando los mismos porcentajes y
   los mismos costos unitarios que confirme el asesor.
3. Se comparan los dos archivos **celda por celda**.
4. Cada diferencia se clasifica: regla que falta, regla mal escrita, o
   criterio humano que no se puede automatizar.
5. Cada regla que falte se agrega a
   [`reglas-negocio.md`](reglas-negocio.md) y se vuelve a correr.

**Criterios de aceptación, en orden de exigencia:**

| Nivel | Criterio |
|---|---|
| Mínimo | El modelo que se cotizó de verdad aparece entre los candidatos propuestos |
| Mínimo | Cero accesorios inventados; los no documentados salen marcados para verificar |
| Necesario | Con el mismo costo unitario y los mismos porcentajes, cada línea coincide **al centavo** |
| Necesario | La columna de importación coincide en el 100% de las líneas |
| Necesario | El monto registrado en los Excel de control es el **SUBTOTAL sin impuesto** (la columna se llama `Monto sin IVA`), en dólares, con el símbolo correcto visible en pantalla |
| Deseable | Los accesorios propuestos coinciden con los que se usaron de verdad |
| Deseable | El total final difiere menos del 1% del real |

**Regla de despliegue:** el equipo usa el plugin **en paralelo** a su
método actual —no en lugar de él— hasta que dos o tres casos patrón
salgan idénticos. Es más lento por unas semanas y es la única forma de
que confíen en el resultado el día que dejen de revisarlo línea por
línea.

---

## Corrida en seco de punta a punta (2026-09-21)

Primera ejecución real de la cadena completa en una conversación, no
contra artefactos sueltos. Pedido de entrada, escrito como lo escribiría
preventa: *"necesito armar una cotización para la Municipalidad de
Prueba. Son 20 cámaras exteriores de 4MP con IR para el parque central.
Es un estudio de mercado, lo piden para el viernes."* (nombre de cliente
inventado a propósito — el sandbox nunca usa clientes reales).

Se corrió contra el **sandbox** (`sandbox-pruebas/CLIENTES/Sandbox-Fabian/`)
y contra el **catálogo de producción** en modo lectura. No se escribió
nada en `CLIENTES/` real ni en los dos Excels de control.

### Lo que funcionó

| Eslabón | Resultado |
|---|---|
| Rutas de los 4 artefactos (catálogo, 2 Excels de control, machote) | ✅ los cuatro accesibles |
| Búsqueda en catálogo | ✅ de 2.550 filas a 53 candidatos reales de 5 marcas |
| Guard de ruta larga (paso 4) | ✅ **disparó en el primer caso realista**, no en un borde |
| Numeración de cotización | ✅ máx. del año = máx. global = 2 → propuso #3 sin preguntar |
| Estructura de carpetas | ✅ 8 subcarpetas + machote en `Matriz-Oferta/` |
| Escritura de `Equipos` por COM | ✅ 2 líneas, **0 celdas en error en las 40 pestañas** |
| Espejo a `COTIZACIÓN ` | ✅ cantidad, descripción, precio unitario y total, todo por fórmula |
| Financiamiento sin ID | ✅ `COTIZACION (Financ)` quedó vacía, no rompió nada |

### Hallazgos

**H-1 · El impuesto al cliente está hardcodeado.** ✅ **Corregido el
2026-09-22** — ver R3 en [`reglas-negocio.md`](reglas-negocio.md) y la
prueba P-09 de arriba. Resultó estar en **dos** pestañas, no una:
`COTIZACION (Financ)` había heredado el mismo `=+J74*0.13`. Lo que sigue
es el hallazgo tal como se levantó. `COTIZACIÓN !J75` es
`=+J74*0.13`. La ficha `Datos del proyecto` **sí** tiene el campo
`% impuesto al cliente` (B16) y `Cliente exento` (B15) — y la cotización
los ignora. Se pregunta el régimen fiscal y después se tira. Contradice
R3 de frente. Impacto medido en esta corrida: **$793,02 sobre un
subtotal de $6.100,18**. Un cliente exento paga impuesto y Excel no
muestra ningún error. *Es el hallazgo más grave de la corrida.*

**H-2 · El monto que pide el Excel de control no es el que manda el
skill.** ✅ **Corregido el 2026-09-22.** Se resolvió con datos, no con
criterio: cruzando los dos Excels por número de oferta, **19 de 26
ofertas comunes tienen el monto idéntico y ninguna está en relación
1,13**. Los dos archivos guardan el mismo número y el único que dice
cuál es lo llama *sin IVA* → va el **SUBTOTAL** en ambos. Queda
pendiente confirmarlo con preventa (está en
[`pendientes-comercial.md`](pendientes-comercial.md)). El hallazgo
original: La columna J de `Control de cotizaciones 2026.xlsx` se llama
literalmente **`Monto sin IVA`**. `armar-cotizacion` dice *"usar el
TOTAL con impuesto, nunca el subtotal"*. Para este archivo la regla
está al revés: van $6.100,18, no $6.893,19. En `Cotizaciones en
Preventa.xlsx` la columna se llama solo `Monto de Oferta`, así que ahí
la regla del TOTAL probablemente sí aplica — hay que confirmarlo con
preventa, no deducirlo.

**H-3 · Las pestañas de los dos asesores tienen las columnas corridas.**
✅ **Corregido el 2026-09-22** — `armar-cotizacion` ahora trae el layout
real de cada pestaña en una tabla, con la advertencia de que la tabla es
ayuda y no reemplaza leer el encabezado.
`Katherine` arranca en `A:Cliente`; `Alessandro ` arranca en `A:Fecha`,
`B:Cliente`. Escribir la fila de una con el orden de la otra mete el
nombre del cliente en la columna de fecha. El skill dice "leé los
nombres reales" pero no advierte que **el layout también cambia**.

**H-4 · El límite de ruta de Windows aprieta más de lo documentado.**
✅ **Corregido el 2026-09-22** — `armar-cotizacion` ahora calcula y dice
el máximo exacto de caracteres para ese cliente, en vez de pedir "algo
más corto".
Medido sobre los 286 clientes reales: **83 (29%) admiten una descripción
de 20 caracteres o menos**. El cliente de nombre más largo (62
caracteres) admite **1 carácter**; el siguiente (60) admite 2, y el
tercero (57) admite 4. Son nombres legales completos de instituciones
públicas, con la razón social y las siglas.
El skill avisa "pedí una descripción más corta" pero no dice *cuánto* —
tiene que calcular y decir el máximo exacto para ese cliente.

**H-5 · Dos columnas del catálogo están 100% vacías.**
✅ **Atendido el 2026-09-22** — `buscar-equipo` dejó de apuntar a
`Especificaciones técnicas clave` y `actualizar-catalogo` registra que
hay que llenarlas o eliminarlas en el próximo cargue. El dato en sí
sigue sin existir.
`Especificaciones técnicas clave` (0 de 2.550) y `Vigencia del precio`
(0 de 2.550). `buscar-equipo` manda explícitamente a comparar contra la
primera. Hoy toda la búsqueda sale de `Nombre` + `Descripción`.

**H-6 · `buscar-equipo` no conoce la normalización del catálogo.**
✅ **Corregido el 2026-09-22** — el skill trae ahora la tabla completa
de 16 categorías y 64 subcategorías, y el orden de filtrado. Se
escribió antes de que existieran `Categoria` y `Subcategoria`, y no
menciona ni las columnas ni los 16 nombres válidos ni la pestaña
`Glosario de categorias`. Una sesión nueva tiene que descubrirlos sola.

**H-7 · No hay protocolo de acotamiento.**
✅ **Corregido el 2026-09-22** — hasta 10 candidatos se listan; con más,
se cuenta, se agrupa por marca con rango de precio y se pregunta por
dónde acotar. Más los falsos positivos medidos que hay que descartar. Una especificación normal
("exterior, 4MP, IR") deja **68 candidatos**; el skill dice "mostrá
todos los candidatos razonables". Hace falta una regla de corte (por
precio, por marca, o preguntar antes de listar).

**H-8 · El nivel de precio cargado ya se puede nombrar (precisa R4.2).**
De las 945 filas con `Precio especial GV`: **669 son exactamente
MSRP × 0,5**, 202 son **iguales al MSRP** (software, licencias y
accesorios `SECA-`), el resto son 0,5 con redondeo. Filas de ambos tipos
conviven en las mismas páginas del PDF, así que no es un error de carga:
el nivel *Dealer Program* es **MSRP − 50% en hardware y 0% en
software**. La pregunta al equipo comercial deja de ser "cuál de tres
niveles" y pasa a ser **"¿Grupo Visión compra al Dealer Program
(MSRP−50%) o al nivel intermedio DEAL?"**.

**H-9 · Las cuatro pestañas de reglas están vacías** (`Tipo de Cambio`,
`Regimen Fiscal Clientes`, `Tarifario Mano de Obra`, `Reglas de
Descuento`): solo encabezados. La cadena arma la cotización igual, pero
hoy **no puede cerrar una real**: sin tipo de cambio no hay colones, sin
régimen fiscal no hay impuesto correcto, sin tarifario no hay mano de
obra, sin reglas de descuento todo sale a precio de lista.

**H-10 · Las fechas del catálogo son texto, no fechas de Excel.**
✅ **Atendido el 2026-09-22** — `actualizar-catalogo` debe escribirlas
como fecha real de aquí en adelante.
2.357 filas dicen `'2026-08-28'` y 193 `'2026-09-14'` (24 y 7 días, las
dos dentro del umbral). Funciona para calcular, pero Excel no las puede
ordenar ni filtrar como fecha.

**Menor:** `Datos del proyecto!B28` muestra `0,03` donde las demás filas
de porcentaje muestran `3%`.

**H-11 · `Lector / terminal` era un cajón de sastre** (encontrado en la
segunda corrida en seco, 2026-09-22). ✅ **Corregido el mismo día.**

Salió justamente porque el protocolo de acotamiento de H-7 funcionó: con
40 candidatos el skill ya no los lista, los cuenta y los mira — y al
mirarlos, **29 de los 40 no eran lectores.** Eran gabinetes, botones de
salida, cerraduras electromagnéticas, teclados de panel de alarma, una
batería y una fuente de poder.

Lo que lo delataba como error y no como criterio: **las subcategorías
correctas existían y estaban casi vacías.** `Boton de salida` tenía 2
filas mientras había 3 botones en el lugar equivocado;
`Cerradura / electroiman` tenía **1** mientras había 4 cerraduras mal
puestas.

**La causa, en una línea:** `scripts/taxonomia.py` mapeaba la sección del
proveedor (`"control de acceso"`, `"invidtech access control"`) dentro de
`CONFIABLES`, que **corta antes que todas las reglas por nombre**. Las
reglas para cerradura, botón de salida y gabinete **ya existían** —
nunca llegaban a correr. Todo lo que el proveedor pusiera en su sección
de acceso salía como lector, fuera lo que fuera.

**El arreglo:** mover esas dos secciones a `SECCION_FIJA`, que fija la
categoría y deja que el nombre resuelva la subcategoría, más un resolver
`_sub_acceso` y una capa `PRIORITARIAS` para los casos en que una palabra
suelta en medio de la descripción decidía mal:

| Producto | Se iba a | Por qué | Ahora |
|---|---|---|---|
| `iDBox` | Monitor | su texto dice *"monitorea* botones y sensores" | Controladora |
| `iDFace` | Intercomunicador | es terminal facial *con* intercom SIP integrado | Lector / terminal |
| Los kits de acceso | Credencial | su nombre lista los keyfobs que incluyen | Controladora |
| Teclados DSC | Lector | el modelo `HS2LCD` vive en el SKU, no en el nombre | Accesorio de alarma |

**Verificación antes de tocar producción:** se corrió el clasificador
corregido sobre las 2.550 filas. Cambian **exactamente 32, todas del
cajón de sastre, y cero del resto del catálogo** — las reglas nuevas no
secuestraron nada. Al escribir se comprobó el SKU de cada fila antes de
tocarla: 32 escritas, 0 saltadas.

La distribución de `Control de acceso` pasó de `40 / 9 / 4 / 2 / 1` a
**`14 / 9 / 8 / 8 / 8 / 6 / 6`**.

**H-12 (nuevo, mismo día) — los tipos de dato estaban mal en tres
columnas.** ✅ **Corregido.** Lo destapó el verificador nuevo: `Precio
USD` estaba como **texto en 1.409 filas** (todas de un mismo proveedor,
el 55% del catálogo), `Tiempo de entrega` en 1.091, y las fechas en las
2.550. El valor se veía bien, pero Excel no los puede ordenar ni
filtrar: al ordenar por precio, `'1000'` quedaba antes que `'950'`. Ya
son números y fechas reales.

**La `Subcategoria` ya tiene desplegable** (`=_listas!$E$2:$E$72`), y
una trampa que casi me come: la lista que ya existía en `_listas`
columna C trae los nombres **con el prefijo de categoría**
(`Camara > IP / de red`), mientras la columna del catálogo guarda el
nombre pelado. Apuntar ahí habría obligado a escribir un valor que no
coincide con ninguna de las 2.550 filas. Se escribió la lista pelada en
una columna nueva y se verificó: **0 filas con un valor fuera del
desplegable**.

El desplegable evita el error de dedo, no el de par equivocado. Para eso
está el paso 2 de `verificar-catalogo.py`.

**H-14 · Los accesorios de montaje estaban escondidos como cámaras**
(encontrado el 2026-09-23). ✅ **Corregido el mismo día.**

Salió de una pregunta de Fabián: si en las cotizaciones reales usaron
algo para montar las cámaras de una marca que en el catálogo no tenía
ningún accesorio. Se minaron **936 matrices reales** y aparecieron SKU
como `IPM-JB6 Junction Box for Paramont Series Cameras`. Al buscarlos en
el catálogo, estaban — **clasificados como cámaras**:

| SKU | Qué dice su nombre | Dónde estaba |
|---|---|---|
| `IPM-JB6` | Junction Box for Paramont Series Cameras | `Camara / Termica` |
| `IPM-CMFIXDOME` | Ceiling Mount for PAR-ALLDRXIRBD | `Camara / Analogica` |
| `IPM-WALLFIXDOME` | Wall Mount for PAR-ALLDRXIRBD | `Camara / Analogica` |
| `IPM-PTZWALLJBPOLE` | Pole mount bracket for PTZ camera | `Camara / PTZ` |

**78 filas en total**, 58 de una sola marca, y **35 dicen explícitamente
"for \<modelo\>"**. Misma causa que H-11: el PDF del proveedor las traía
bajo un encabezado de sección *CAMERAS* y el clasificador le creyó a la
sección antes de mirar el nombre.

**Corrige una afirmación anterior de este documento.** Se había escrito
que esa marca tenía "224 cámaras y 0 accesorios". Los accesorios
existen; estaban contados como cámaras.

**El arreglo:** una regla que corre **antes que todo**, incluido
`CONFIABLES`, y que mira si el nombre dice que la fila es un montaje.
Con un cuidado explícito: *"PTZ camera **with** wall mount"* es una
cámara que incluye su soporte, no un soporte. Por eso se exige que el
nombre **empiece** con la palabra de accesorio, o que diga
*"\<accesorio\> **for** \<modelo\>"*.

**Verificado antes de tocar producción:** 49 filas cambian sobre 2.550.
42 salen de `Camara`; las otras 7 también eran errores (montajes de
intercomunicador, un acople de cielorraso, brackets de iluminador IR, y
dos "Ceiling Mount" clasificados como monitores). Cero falsos positivos.

⚠️ **Regenerar la pestana de compatibilidad NO agregó pares** — sigue en
793. El generador ya escaneaba todas las filas sin mirar la categoría,
tal como estaba documentado. Lo que la reclasificación sí arregla es que
ahora `buscar-equipo` **los encuentra al filtrar por
`Accesorio de instalacion`**, que antes era imposible.

⚠️ **Y destapó una trampa seria:** `generar_matriz_accesorios.py` guarda
con `openpyxl` y eso **borra los desplegables de Categoría y
Subcategoría sin avisar**. Se comprobó: quedaron en cero. Se agregó
`scripts/reparar-desplegables.ps1` y un aviso en el propio script.

### Limpieza

La carpeta de prueba quedó en pie para poder inspeccionarla. Para
borrarla:

```
git checkout -- sandbox-pruebas/ && git clean -fd sandbox-pruebas/
```

---

## Cómo volver a probar una cotización completa

Hay **dos** scripts, y miran cosas distintas:

| Script | Qué mira | Cuándo correrlo |
|---|---|---|
| `scripts/verificar-catalogo.py` | El **catálogo**: taxonomía, tipos de dato, campos vacíos, duplicados | Después de cada carga de proveedor y de cualquier edición manual |
| `scripts/smoke-machote.ps1` | El machote **aislado**: fórmulas, capacidad, errores, financiamiento, impuesto | Después de cualquier cambio estructural en el machote |
| `scripts/prueba-cotizacion.ps1` | El **flujo entero** como lo vive el asesor: carpeta, copia, escritura, ficha, cotización | Antes de darle el plugin a alguien, y después de tocar `armar-cotizacion` |

```
powershell -File scripts/prueba-cotizacion.ps1
powershell -File scripts/prueba-cotizacion.ps1 -Conservar
```

Sin `-Conservar` borra la carpeta al terminar. Con `-Conservar` la deja
para poder abrir el Excel y mirarlo a ojo.

**Los diez pasos que verifica**, en el mismo orden en que ocurren:

1. **Numeración** — calcula el máximo del año y el máximo global, y
   comprueba que coincidan antes de proponer el número.
2. **Límite de ruta** — mide la ruta real del machote y dice cuántos
   caracteres más aguantaría la descripción.
3. **Carpeta y machote** — que existan las 8 subcarpetas estándar y que
   el machote quede copiado en `Matriz-Oferta/`.
4. **Las guías viajan con la copia** — que `LEEME` sea la primera
   pestaña y que las cuatro guías estén en el archivo que recibe el
   asesor, no solo en el original.
5. **Escritura del equipo** — escribe dos líneas usando **solo las
   cuatro columnas de entrada** y compara cuatro valores calculados
   contra su valor exacto.
6. **Espejo a `COTIZACIÓN `** — que la cantidad y la descripción se
   copien, y que el SUBTOTAL cuadre con `Equipos!P57`.
7. **El impuesto sale de la ficha** — los tres casos: ficha vacía da
   13%, cliente exento da 0, y un 2% escrito como `2` se interpreta como
   2%. También que la cotización financiada respete la exención.
8. **El financiamiento no se asume** — sin ID, la cuota queda vacía y el
   cuadro en cero.
9. **Cero errores de Excel** en todo el libro.
10. **El monto del control** — imprime el SUBTOTAL y el TOTAL por
    separado, aclarando cuál va a los Excels de control.

⚠️ **Nunca toca `CLIENTES/` ni los dos Excels de control.** Todo pasa en
`sandbox-pruebas/`, y el monto del paso 10 solo se imprime.

---

## Caso patrón: primera corrida contra una cotización real (2026-09-23)

La primera vez que se rehizo una cotización real sin mirar el resultado,
y se comparó después. **Acertó una de dos líneas.**

### Cómo se hizo

Se eligió por metadatos una cotización **ganada** de 2026 que tuviera
documento de entrada y matriz. La entrada era un informe de
mantenimiento de un sistema de detección de incendios (documento de un
tercero: se usó como contexto, **nada de su contenido entró al
repositorio**). Sus hallazgos pedían dos cosas: reemplazar **detectores
de gas** y un **detector beam antiguo**.

Se buscó en el catálogo **antes** de abrir la matriz.

### El resultado, línea por línea

| | Lo que el plugin propondría | Lo que se cotizó | Veredicto |
|---|---|---|---|
| **Detector beam** | `OSI-R-SS` Simplex, $503 | `OSI-R-SS`, costo $536 | ✅ **Modelo exacto**, costo con **6,6% de diferencia** |
| **Detector de gas** | `GD-6`, $510,52 | `GD-2A` Macurco, $142 | ❌ **Modelo distinto y 3,6× más caro** |

**Los porcentajes sí habrían coincidido exacto:** transporte 10%,
imprevistos 3%, IVA de línea 0%, DAI 15%, administración 3%, margen
27,4%. Los del machote, sin cambios.

**El impuesto al cliente fue 0%** — y es un cliente **privado**. Sin la
corrección de H-1, la cotización habría salido con 13% y un total
equivocado. Con la ficha preguntando, sale bien. Es la primera evidencia
en un caso real de que ese arreglo importó.

### Los tres huecos que destapó

**1. Falta producto en el catálogo.** El `GD-2A` de Macurco **no existe
en el catálogo**, ni ningún otro Macurco. La única fila que menciona esa
marca es un `GD-6` de otro fabricante, 3,6 veces más caro. El plugin no
puede proponer lo que no tiene cargado.

**2. El precio del catálogo está viejo.** Para el modelo que sí acertó,
el catálogo dice $503 y la cotización real usó $536: **6,6% de
diferencia**. Sobre esa línea son $33, pero el margen se calcula sobre
el costo, así que el error se propaga a todo lo que sigue.

**3. H-13 (nuevo): los detectores de gas están en la categoría
equivocada para este trabajo.** El `GD-6` está en
`Alarma e intrusion / Sensor ambiental`. El protocolo de acotamiento de
H-7 manda filtrar por categoría, así que en un trabajo de detección de
incendios **ni siquiera lo habría encontrado** — la búsqueda dentro de
`Deteccion de incendio` solo devolvió un falso positivo (un detector de
humo). Un detector de gas de un sistema de incendios pertenece a las dos
categorías según el trabajo, y hoy solo está en una.

### Lo que esto dice del plugin

Lo que **funciona**: encontrar el modelo correcto cuando está en el
catálogo, y aplicar los porcentajes bien.

Lo que **no**: el catálogo es el techo de lo que se puede proponer. Dos
de los tres huecos son de datos, no de lógica — producto faltante y
precio viejo. Ninguna mejora de los skills los arregla.

**Un caso no es una medición.** Hay 16 cotizaciones ganadas de 2026 con
matriz y visita técnica disponibles para repetir esto.

### Un límite que también apareció

Se intentó primero con otra cotización ganada, de un proyecto eléctrico.
Su documento de entrada era un **conteo de símbolos sobre planos**: la
columna Descripción está vacía y los ítems viven dentro de dos imágenes
incrustadas. **Para ese tipo de proyecto la entrada no es legible por
máquina** y el plugin no puede partir de ahí; alguien tiene que
interpretar el plano primero. No es un defecto a corregir, es dónde
termina la automatización.

---

## Caso patrón #2: una licitación con marca obligatoria (2026-09-24)

Se eligió una categoría distinta a la del caso #1 para no medir siempre
lo mismo. **Resultado: acierto en el comportamiento, fallo en los
números.**

### La entrada

Un pliego de condiciones de 23 páginas. Lo técnico son **dos párrafos en
la página 8**; el resto es legal. Pide:

> **10 unidades** de botón de pánico inalámbrico, **marca y modelo
> obligatorios**, *"se requiere esta marca debido a que debe ser
> compatible con el sistema de alarma de seguridad con el que cuenta la
> oficina"*. IVA 13%.

### Lo que el plugin habría hecho

| | |
|---|---|
| El modelo exacto | **No está en el catálogo** |
| La marca | 1 solo producto, y no es este |
| Botones de pánico de cualquier marca | 1 fila |

**Y la respuesta correcta es no proponer nada.** El pliego **no admite
equivalentes**: pide esa marca por compatibilidad con un sistema
instalado. Ofrecer el único botón que hay en el catálogo, de otra marca,
habría sido peor que decir "no lo tengo".

Esto es lo que el plugin **sí** debe hacer bien: reconocer cuándo la
marca está amarrada y **no sustituir**.

### Lo que no habría acertado: los porcentajes

| | Machote | Lo que usaron |
|---|---|---|
| Transporte | 10% | **3%** |
| Imprevistos | 3% | **0%** |
| IVA de línea | 0% | **13%** |
| DAI | 15% | **1%** |
| Administración | 3% | **0%** |
| Margen | 27,4% | **22%** |

El margen cae dentro del rango de licitación que ya habíamos medido
(20,8–30%, mediana 23%). **El resto no lo habría acertado ninguna regla
que tengamos.**

### Una hipótesis que duró diez minutos

Los dos casos patrón medidos —este y el de unas tarjetas— bajaron
**imprevistos y administración a cero**. Parecía un patrón de licitación.
Se midió contra el censo:

| Tipo | n | Imprevistos en 0 | Administración en 0 |
|---|---|---|---|
| Licitación | 14 | **14%** | **14%** |
| Otro / privado | 346 | 9% | 9% |

**No se sostiene.** 14% contra 9% no es un patrón, y con n=14 menos. Los
dos casos coinciden por ser **compras de commodity sin instalación**, no
por ser licitaciones. Se descarta y no se escribe como regla.

### Lo que esto suma al caso #1

Dos casos, dos lecciones distintas:

- El **catálogo es el techo**: si el producto no está, no hay
  automatización que lo arregle.
- Los **porcentajes del machote son un punto de partida**, no una
  predicción. En trabajos chicos de reventa pura, el equipo los baja
  casi todos, y no hay regla que diga cuándo.

### Un error propio que este caso destapó

Buscando botones de pánico aparecieron **dos filas del mismo producto**:
una que ya existía y otra que yo había cargado el día anterior. La
comparación de duplicados usaba el **SKU exacto**, y un guion bastó para
colar la repetida.

Pasó dos veces, y la segunda es peor: un producto que había cargado
"porque no estaba en el catálogo" **sí estaba**, sin guiones, y a un
precio bastante distinto. Sobre eso se había escrito además que la carga
de ese proveedor podía haber dejado productos afuera — **también era
falso**.

Los dos duplicados se resolvieron dejándole la fila a la que viene de una
**lista de precios del proveedor** (mejor origen y con proveedor), y
pasándole la categoría correcta que sí tenía la mía. De aquí en adelante
el cotejo de duplicados **normaliza el SKU** quitando guiones, espacios y
puntos.

---

## Bitácora de corridas

| Fecha | Prueba | Resultado | Notas |
|---|---|---|---|
| 2026-09-18 | P-01 a P-05 | ✅ Pasa | Valores verificados en Excel; son los que están en este documento |
| 2026-09-18 | P-06 | ✅ Pasa | Antes: 45 `#REF!` y 24 `#¡DIV/0!`/`#¡NUM!`. Ahora: 0 errores |
| 2026-09-18 | P-07 | ✅ Pasa | Ampliado a 50 líneas: `Equipos` 6-55, `COTIZACIÓN ` 22-71, 50 cuadros de financiamiento |
| 2026-09-21 | P-05 | ✅ Pasa | Valores recalculados: el cuadro financia el precio unitario, no el total |
| 2026-09-21 | P-06a | ✅ Pasa | Barrido **en blanco** agregado; destapó y corrigió 6 `#¡DIV/0!` que el barrido con datos escondía |
| 2026-09-21 | P-08 | ✅ Pasa | Pestaña `COTIZACION (Financ)` construida y verificada |
| 2026-09-18 | Integridad | ✅ Pasa | 14 imágenes intactas antes y después de las cuatro cirugías; el libro pasó de 38 a 39 pestañas al agregar `Datos del proyecto` al final |
| 2026-09-21 | **Corrida en seco punta a punta** | ⚠️ Pasa con 10 hallazgos | Primera ejecución real de la cadena. Ver la sección de arriba |
| 2026-09-21 | Cadena mecánica | ✅ Pasa | Catálogo → candidatos → carpeta → `Equipos` → `COTIZACIÓN `, 0 errores en 40 pestañas |
| 2026-09-21 | C-05 financiamiento | ✅ Pasa | Sin ID, `COTIZACION (Financ)` queda vacía y no rompe nada |
| 2026-09-21 | C-07 antigüedad del precio | ⚠️ Parcial | Las fechas existen (24 y 7 días) pero como texto — H-10 |
| 2026-09-21 | C-08 régimen fiscal | ❌ Falla | El 13% está hardcodeado en `J75`; la ficha lo pregunta y la cotización lo ignora — H-1 |
| 2026-09-22 | **H-1 corregido** | ✅ Pasa | `J75` de `COTIZACIÓN ` y de `COTIZACION (Financ)` ahora leen `Datos del proyecto!B15/B16` |
| 2026-09-22 | P-09 (nueva) | ✅ Pasa | 6 escenarios de tasa + la financiada respeta la exención |
| 2026-09-22 | P-01 a P-08 tras el cambio | ✅ Pasa | Sin regresión: P-04 sigue dando 3.740,11 |
| 2026-09-22 | Integridad | ✅ Pasa | 19 objetos gráficos intactos en 5 pestañas tras la cirugía |
| 2026-09-22 | **H-2 corregido** | ✅ Pasa | Va el SUBTOTAL, no el TOTAL. Evidencia: 19/26 ofertas comunes con monto idéntico, 0 en relación 1,13 |
| 2026-09-22 | **H-3 corregido** | ✅ Pasa | Layout real de `Katherine` y `Alessandro ` documentado; están corridas una columna |
| 2026-09-22 | **Limpieza del machote** | ✅ Pasa | 40 → 33 pestañas. Se borraron 10 con datos de un proyecto real y se limpiaron 305 constantes numéricas de otras dos |
| 2026-09-22 | **Pestañas de inducción** | ✅ Pasa | `LEEME` de primera, `Guia de pestanas` y `Guia de formulas` de últimas |
| 2026-09-22 | Integridad tras la limpieza | ✅ Pasa | 19 objetos gráficos intactos, 0 errores, el archivo bajó de 745.448 a 715.093 bytes |
| 2026-09-22 | **H-4, H-6, H-7 corregidos** | ✅ Pasa | Cálculo del máximo de caracteres, taxonomía completa en `buscar-equipo`, y protocolo de acotamiento |
| 2026-09-22 | **H-5, H-10 atendidos** | ⚠️ Parcial | Documentados y con instrucción en `actualizar-catalogo`; el dato en sí sigue faltando |
| 2026-09-22 | H-8, H-9 | ⬜ Bloqueados | Esperan al equipo comercial. H-8 quedó afinado a una sola pregunta |
| 2026-09-22 | Guías del machote | ✅ Pasa | Cuatro pestañas (`LEEME` + 3 guías) con estilo común: sin cuadrícula, bandas de sección, encabezado fijo |
| 2026-09-22 | **Prueba de cotización completa** | ✅ Pasa | Nuevo `scripts/prueba-cotizacion.ps1`: 10 pasos, de la numeración al monto del control. Incluye el caso de cliente exento |
| 2026-09-22 | Confidencialidad | ✅ Corregido | Se quitaron nombres de clientes reales de 2 docs, 1 script y **10 celdas del catálogo de producción** |
| 2026-09-22 | **2.ª corrida en seco** (control de acceso) | ⚠️ Pasa con 1 hallazgo | Encontró H-11. H-4 confirmado en vivo: cliente de 63 caracteres → 1 carácter de descripción |
| 2026-09-22 | **H-11 corregido** | ✅ Pasa | 32 filas reclasificadas, 0 colaterales sobre 2.550. `taxonomia.py` arreglado para que no vuelva |
| 2026-09-22 | **Verificador de catálogo** | ✅ Nuevo | `scripts/verificar-catalogo.py`, 5 chequeos. Destapó H-12 en su primera corrida |
| 2026-09-22 | **H-12 corregido** | ✅ Pasa | 1.409 precios, 1.091 tiempos de entrega y 2.550 fechas pasados de texto a su tipo real |
| 2026-09-22 | Desplegable de Subcategoría | ✅ Pasa | Conectado a `_listas!E`; 0 filas con valor fuera de la lista |
| 2026-09-22 | Catálogo completo | ✅ Sano | El verificador pasa los 5 chequeos sin nada que revisar |
| 2026-09-23 | **Caso patrón #1** | ⚠️ 1 de 2 líneas | Modelo exacto en una, producto faltante del catálogo en la otra. Porcentajes exactos |
| 2026-09-23 | H-1 en un caso real | ✅ Confirmado | Cliente privado con impuesto 0%: sin el arreglo habría salido con 13% |
| 2026-09-23 | **C-01 a C-09** | ✅ 8 de 9 | C-03 se reescribió: la regla cambió bajo sus pies. Ver arriba |
| 2026-09-23 | **H-14 corregido** | ✅ Pasa | 49 filas reclasificadas, 42 salían de `Camara`. Cero falsos positivos sobre 2.550 |
| 2026-09-23 | Desplegables tras el generador | ⚠️ Trampa | `openpyxl` los borra sin avisar. Nuevo `reparar-desplegables.ps1` |
| 2026-09-23 | **Productos cargados** | ✅ 21 | De 1.452 tokens a 101 por estabilidad de precio, y de ahí 21 curados a mano. Catálogo: 2.550 → 2.571 |
| 2026-09-24 | **Caso patrón #2** | ⚠️ Mixto | Comportamiento correcto (no sustituir marca amarrada), porcentajes muy lejos |
| 2026-09-24 | Duplicados por SKU | ✅ Corregido | Dos filas repetidas que el cotejo exacto no vio. Ahora se normaliza el SKU |
| 2026-09-24 | **Auditoria de duplicados** | ✅ Corregido | 13 filas de mas borradas (1 mia, 12 ajenas). Ver la seccion de abajo |
| 2026-09-24 | **Precio en colones corrido** | ✅ Corregido | 5.026 celdas mostraban el precio de otro producto. Lo destapo el borrado |
| 2026-09-24 | **Catalogo sin duplicados** | ✅ Sano | 2.569 → 2.524 filas. El verificador pasa los 6 chequeos |
| 2026-09-24 | **Caso patron #3** | ❌ Falla grave | El costo base no es el MSRP sino el precio dealer. Ver abajo |
| 2026-09-24 | **Medicion de la base de costo** | ✅ Concluyente | 1.119 matrices, 57.607 lineas. El MSRP no se usa como costo **ni una vez** |
| 2026-09-24 | **Caso patron #4** | ❌ 0 de 10 lineas | Los porcentajes salen bien; el catalogo no tiene **ninguno** de los equipos |
| 2026-09-24 | **Impuesto al cliente** | ✅ Medido | 873 cotizaciones. El 13% es solo 2 de cada 3; **el 29% van exentas** |
| 2026-09-25 | **Caso patron #5** | ⚠️ Corregido | Se cotizo Edwards como pidio el cliente, y ademas una alternativa Kidde. La primera lectura estaba mal |
| 2026-09-25 | **Marcas que faltan** | ✅ Medido | 94 marcas o familias con 5+ cotizaciones y casi nada en el catalogo. La primera es i-PRO |
| 2026-09-25 | **Accesorios requeridos** | ✅ Medido | Ninguno llega al 70%: se sugieren, no se agregan. Nueva pestana |
| 2026-09-25 | **Chequeo 3 del verificador** | ✅ Corregido | Leia "la ultima columna"; al agregar la 26 paso de 2 a 564 falsos avisos |
| 2026-09-25 | **Linea base, 10 casos** | 📏 Medida | 256 lineas: el plugin encuentra el 7,8%. El 46% espera marcas ya listadas; cuando encuentra, el costo coincide |
| 2026-09-28 | **Catalogo mas simple** | ✅ Hecho | Fuera Reglas de Descuento y Tarifario (vacias). Tipo de cambio pasa a ser el valor por defecto. Tres pestanas redisenadas |
| 2026-09-28 | **Descuento por proveedor y marca** | ✅ Medido | Hanwha: descuento grande y distinto por tipo de equipo (confirmado con cotizaciones de Anixter). ISTC, Seguritronic y Security Doctors: su precio ya es el de compra |
| 2026-09-28 | **Catalogo v3: precio de compra calculado** | ✅ Sano | 28 columnas. Precio de compra GV pasa a formula; 0 de 2.541 precios cambiaron al migrar. Pestanas nuevas Descuentos por proveedor y Proveedores. Verificador con 7 chequeos |
| 2026-09-28 | **Descuentos aplicados** | ✅ Corregido | Los de Hanwha se cargaron al reves (lo que se paga en vez del descuento). Corregido en el catalogo real: la termica de prueba da el precio esperado, ninguna fila con compra mayor que lista, 0 errores, verificador sano. Tambien la columna "Se paga (% de la lista)" y los contactos de Proveedores (63 de 66) |
| 2026-09-30 | **Carga de "Precios Proveedores"** | ✅ Sano | 2.541 → 4.091 filas: lista de Axis (1.297, con 2N), APC y Aruba (54) y cotizaciones de 10 proveedores (199). Ningun precio viejo cambio. Verificador sano. Ver la seccion de abajo |
| 2026-09-30 | **Cotizacion con precios corridos** | ⚠️ Descartada | Una cotizacion de Anixter repetia en orden los precios de otra anterior, con otros productos. No se cargo |
| 2026-09-30 | **Autoguardado de OneDrive** | ⚠️ Trampa | Una "prueba" sin guardar quedo guardada a medias. Los scripts ahora lo apagan al abrir y siempre sacan respaldo |
| 2026-09-30 | **55 filas reclasificadas** | ✅ Corregido | 42 cubiertas de domo estaban como camaras y un sensor de humo como disco duro (por "SSD"). Mejoras al clasificador |
| 2026-09-30 | **Linea base** | 📏 Medida | De 7,8% a 10,2% de las 256 lineas. Los casos usan sobre todo otras marcas |
| 2026-10-06 | **Pestaña Clientes** | ✅ Sana | `Regimen Fiscal Clientes` pasa a `Clientes`: 247 clientes con sus datos. Las 49 filas de impuesto quedaron idénticas, 0 celdas con error, las demás pestañas sin cambios. Ver la sección de abajo |
| 2026-10-06 | **BD Proveedores - Clientes revertida** | ↩️ Revertida | La primera carga de clientes se había hecho ahí. Quedó idéntica byte por byte a como la dejó preventa el 10-01. Desde hoy es de solo lectura |
| 2026-10-06 | **Un guardado que no llegó a la nube** | ⚠️ Corregido | El ajuste de 11 filas del 09-30 no estaba en el catálogo: OneDrive no lo había subido y la versión de la nube lo pisó. Reaplicado; verificador sano. Ahora se espera a que OneDrive suba cada guardado |
| 2026-10-12 | **Compatibilidad de accesorios rehecha** | ✅ Sana | 793 → 1.247 pares, cada uno con la frase del fabricante que lo respalda. Fuera los 10 pares "de cotización" (copiados de otra versión del mismo proyecto) y el emparejamiento por categoría. Se escribe por COM: los desplegables quedan |
| 2026-10-12 | **Carga de lo que había quedado afuera** | ✅ Sano | 58 productos: una cotización de Anixter que estaba solo en la nube (54) y 4 de Security Doctors cuyo código estaba al final de la descripción. Se descartaron, con motivo, un servidor sin configuración, 2 productos con el precio de otro y un gabinete sin código |
| 2026-10-12 | **Decisiones de Fabián aplicadas** | ✅ Hecho | Descuentos medidos: estado `MEDIDO` (sin pedir confirmación). 113 clientes sin régimen confirmado: 13% estándar. Reglas medidas: se aplican tal cual |
| 2026-10-12 | **Una subida a OneDrive trabada 26 minutos** | ⚠️ Resuelto | Quedó en la caché de Office; se destrabó abriendo y cerrando el archivo en Excel. Ahora es un paso del skill |
| 2026-10-12 | **Línea base y prueba del machote** | 📏 Medida | Línea base igual (10,2% de 256 líneas): los productos nuevos no aparecen en esos 10 casos. Impuesto 7 de 8, y 1 se pregunta (un cliente que quedó en el 13% estándar y cuya única cotización iba exenta; la nota lo avisa). `smoke-machote.ps1`: todas las pruebas pasan |
| 2026-10-12 | **El verificador contaba una fila vacía** | ✅ Corregido | Al borrar una fila de la tabla queda la de abajo con alto propio y openpyxl la recorría como un producto. Ahora se ignoran las vacías del final |
| 2026-10-15 | **Primer caso real con el plugin (dos baterías de 12 V 9 Ah)** | ✅ Borrador | Matriz armada fuera de `CLIENTES` con `llenar_matriz.ps1`: cero celdas con error, totales iguales a los calculados a mano. Salieron tres reglas (inmediato superior, preguntar con la antigüedad del precio, R21 tiendas de Costa Rica) y un hallazgo: `MANO DE OBRA` no llega a la hoja `COTIZACIÓN` (R8) |
| 2026-10-19 | **Precios con sesión vs. sin sesión en los portales** | 📏 Medida | En los cuatro (Tectel, Sekunet, Intcomex, Syscom) la sesión hace falta: sin ella no hay precio o hay uno 7-49% más caro. En las 18 filas que ya estaban, el precio con sesión coincide con el que tenía el catálogo (varias al centavo) |
| 2026-10-19 | **Carga de los portales al catálogo** | ✅ Sano | 8.272 productos nuevos y 18 precios actualizados: 4.149 → 12.421 filas. Probado primero sobre una copia (verificador: sano), después sin guardar sobre el real, y guardado con OneDrive en estado 2. Cero celdas con error, ninguna fila vieja cambió de precio, compatibilidad igual (1.247 pares). La primera prueba la frenó el cargador: OneDrive no estaba abierto |
| 2026-10-19 | **Primera cotización real creada en `CLIENTES`** | ✅ Hecha | Dos baterías de 12 V 9 Ah con instalación. El producto exacto estaba en un proveedor importado y en uno del país: eligió el asesor (R22) el del país. Carpeta con su número, matriz `Matriz <Cliente> <fecha>.xlsx` llenada con `llenar_matriz.ps1` (cero errores, total igual al cálculo a mano), número de oferta deducido de la carpeta y confirmado, OneDrive en estado 2. El registro en los dos Excels de control quedó pendiente a pedido de Fabián (falta definir el asesor) |
| 2026-10-19 | **Presentación de la matriz** | ✅ Hecha | A pedido de Fabián: ceros en blanco en las dos cotizaciones, `Equipos` con las líneas usadas + 3, pestañas de financiamiento ocultas si no lleva, `Financiamiento` y `PTMO` con formato (y `PTMO` vacía si el importe es 0), y `Guia de skills` movida al catálogo. Ningún cálculo cambió: `smoke-machote.ps1` (P-01 a P-09, 50 líneas, impuesto, cero errores en 33 pestañas) y `prueba-cotizacion.ps1` pasan enteros; `PTMO` con $1.848,54 al 11% a 4 años da la misma cuota y termina en saldo cero. El catálogo, después de agregarle la guía: sano |
| 2026-10-19 | **Lo que dijo preventa del primer caso real** | ✅ Aplicado | La revisó y la mandó al cliente. Cuatro cosas: (1) en lo que ve el cliente, sin renglones en blanco: las cotizaciones ahora muestran solo las líneas usadas, con un aviso en `L74` si una fila oculta tiene monto; (2) un precio cerrado no va redondo (R23): cambió los $30 de instalación por $29,23; (3) confirmó que la mano de obra va en `Equipos`, no en `OPEX` (R8); (4) usó el contacto y el asesor comercial de la pestaña `Clientes`. Medido en el control: los 7 dígitos de la oferta son el número de cotización del cliente y el prefijo es el asesor (T4 Katherine 134/136, T5 Alessandro 94/102). Pruebas del machote y de cotización: pasan |
| 2026-10-21 | **Segundo caso real (68 cámaras Hanwha con instalación) y una corrección** | ✅ Borrador | La mano de obra va en `OPEX GV`, no en `Equipos`: lo que se había escrito el 19 era una mala lectura de un mensaje de voz (R8 corregida). El machote no llevaba lo de OPEX a la cotización: ahora tiene la línea en la fila 72, como la escriben a mano en sus matrices (4 de 4 de un cliente), y un control en `L75`. Hanwha: 50% sobre MSRP por defecto (preventa). Borrador: 7 líneas + instalación, SUBTOTAL = Equipos + OPEX al centavo, cero errores; `smoke-machote.ps1` y `prueba-cotizacion.ps1` pasan |
| 2026-10-22 | **Segundo caso real creado en `CLIENTES`, y Hanwha al 50% en el catálogo** | ✅ Hecho | Carpeta #7-2026, matriz `Matriz <Cliente> 22-10-2026.xlsx`, oferta T5-…7-26 (prefijo y número según la regla medida): total igual al borrador, cero errores, OneDrive en estado 2. Descuento de Hanwha en la pestaña: 5 filas a 50% (`CONFIRMADO POR PREVENTA`) con `cambiar_descuento.ps1`: cambiaron 1.381 precios de compra, todos lista × 0,5 exacto, ninguno de otro proveedor; verificador sano. La subida quedó en estado 4 y se destrabó abriendo y cerrando el catálogo en Excel |
| 2026-09-24 | Fechas de los productos cargados | ✅ Corregido | Llevan la fecha de la cotización de origen. Tres tienen precio de 2024 |
| | C-01 a C-04, C-06, C-09 | ⬜ Sin correr | Requieren conversación con preventa, no script |
| | R-01 a R-10 | ⬜ Bloqueadas | Esperan datos del equipo comercial |
| | Caso patrón | ⬜ Bloqueado | Espera las cotizaciones cerradas |


## Auditoria de duplicados del catalogo (2026-09-24)

Salio de una pregunta de Fabian: si cargue un producto sin ver que ya estaba
con el SKU escrito de otra forma, cuantas veces mas paso? La respuesta corta
es **una mas**, pero al ir a buscarla aparecio un problema mayor que no viene
de las cargas nuevas.

Este documento no lleva precios ni nombres de proveedor: se sube a git. Los
numeros de fila permiten encontrar cada caso en el catalogo.

### Como se busco

El error original fue comparar el SKU como cadena exacta: un guion de
diferencia basto para colar una fila repetida. El barrido nuevo compara:

- el **SKU normalizado**, sin guiones, puntos ni espacios;
- el **nombre con los espacios colapsados** — doce filas repetidas se
  escondian nada mas detras de un espacio de mas en distinto lugar;
- **dentro de cada proveedor**, no entre todos. El catalogo es *por
  proveedor*: el mismo producto ofrecido por dos proveedores son dos filas
  legitimas, y es justo lo que se quiere poder comparar al cotizar.

Ese ultimo punto importa. La fila que cargue mal decia `NO SE RECONOCE
PROVEEDOR` y la vieja traia el proveedor real, asi que comparando proveedor
contra proveedor **no se habrian cruzado nunca**. El chequeo 5 de
`verificar-catalogo.py` tenia las dos fallas y quedo reescrito.

### Lo que era mio

Tres de las 16 cargas nuevas chocaban con una fila que ya existia:

| Como se colo | Estado |
|---|---|
| un guion de diferencia | corregido el 2026-09-23 |
| guiones de diferencia, y ademas con un precio bastante menor al real | corregido el 2026-09-23 |
| el catalogo lo tenia **sin la letra inicial** del modelo | pendiente de aplicar |

En los tres el criterio fue el que dio Fabian: **queda la fila vieja, la del
precio mas alto**, que ademas viene de lista de precios y no de una
cotizacion. Si la mia traia mejor categoria o mejor grafia del SKU, eso se le
pasa a la que se queda.

Las otras 13 cargas estan limpias. Dos parejas que parecian duplicados
(`WV-S1136` / `WV-S1136A` y `WV-S3131L` / `WV-S3531L`) son modelos de verdad
distintos.

### Lo que no era mio

Todo lo de abajo viene de la lista de precios general y es anterior a las
cargas nuevas.

**12 filas que sobran.** Mismo proveedor, mismo SKU, mismo nombre y el mismo
precio: la misma fila cargada dos veces. Estan todas entre las filas 2.387 y
2.457. Dos productos aparecen **tres veces** cada uno. Borrarlas no pierde
nada.

**Un codigo que no es un SKU.** El mismo codigo de tres letras esta puesto en
tres productos que no tienen nada que ver entre si, con precios de tres
ordenes distintos (filas 2.452, 2.453 y 2.454). Es lo mas peligroso de todo
lo encontrado, porque `buscar-equipo` busca por codigo: quien pida uno puede
llevarse cualquiera de los otros dos. Hay que decidir a mano que codigo lleva
cada uno.

**4 articulos del mismo proveedor a dos precios** (filas 2.387/2.396,
2.388/2.397, 2.414/2.446 y 2.513/2.539). En uno de ellos la diferencia es
casi del doble. O una fila quedo vieja, o son articulos distintos con el
codigo mal puesto.

Los otros 30 de ese grupo **si** son el caso ya conocido y documentado: un
proveedor publica el mismo articulo en dos listas, una con descuento por
stock limitado. Esos no se tocan.

**2 productos los ofrecen dos proveedores** (filas 2.462/2.468 y
2.510/2.541). Eso no es un error: es exactamente para lo que sirve un
catalogo por proveedor.

### Como quedo

Se borraron 13 filas (1 mia y las 12 ajenas) con respaldo previo. El catalogo
paso de 2.569 a 2.556 filas. Los desplegables de Categoria y Subcategoria
siguen conectados y no quedaron celdas en error.

Quedan sin tocar, a proposito, los 34 casos de "mismo proveedor y mismo SKU a
dos precios": 30 son el caso ya conocido y legitimo, y los otros 4 hay que
verlos a mano. Tambien queda por decidir el codigo de tres letras puesto en
tres productos distintos.


## El precio en colones estaba corrido (2026-09-24)

Esto aparecio de rebote, al borrar los duplicados: el borrado dejo 18 celdas
en `#REF!` y al ir a ver por que, se destapo algo mucho mas grande.

**2.534 de 2.569 filas mostraban el precio en colones de OTRO producto.**

### Por que nadie lo noto

Porque no falla. La celda no da error ni queda vacia: muestra un numero
perfectamente creible, con su simbolo de colones y sus dos decimales, que
resulta ser el de otro producto. La unica forma de verlo es comparar la
formula contra la fila en la que esta.

### La causa

Una trampa de `openpyxl`: **al borrar filas no reajusta las formulas**. Una
que decia `G500` en la fila 500 se mueve a la 499 y sigue diciendo `G500`.
Cada borrado corre el desfase una fila mas. Excel por COM si las reajusta
bien; la trampa es solo de `openpyxl`.

El reparto del desfase lo confirma:

| Corrimiento | Celdas |
|---|---|
| correcto | 34 |
| +1 fila | 4.838 |
| +2 filas | 184 |
| +20 filas | 4 |
| `#REF!` | 18 |

`scripts/construir-catalogo-v2.py`, que fue quien escribio estas formulas en
su momento, las escribe **bien**: cada fila mira su propia fila. El dano vino
despues, de borrados hechos con `openpyxl`.

### Lo que NO estaba afectado

**El precio que se cotiza.** La columna de Precio USD (MSRP) tiene cero
formulas: es un dato fijo. Las afectadas eran solo las dos columnas
*derivadas* de colones. Ninguna cotizacion salio mal por esto, porque
`armar-cotizacion` trabaja en dolares y tiene instruccion expresa de no
convertir a colones por su cuenta.

### Como se arreglo

Reescribiendo las dos columnas con Excel por COM para que cada fila mire su
propia fila, que es lo que ya documentaba `construir-catalogo-v2.py`.
Resultado: 0 formulas corridas, 0 `#REF!`, 0 celdas en error.

### Para que no vuelva

`verificar-catalogo.py` tiene un chequeo 6 nuevo que compara cada formula de
colones contra la fila donde esta. Es la clase de error que solo se ve
midiendo, asi que ahora se mide en cada corrida.

**Regla que deja esto:** despues de cualquier borrado de filas con `openpyxl`,
correr el verificador. Ya sabiamos que `openpyxl` borra los desplegables sin
avisar (por eso existe `reparar-desplegables.ps1`); ahora sabemos que tambien
descuadra las formulas.


## Un producto, una fila (2026-09-24)

Cierre de lo que quedaba abierto de la auditoria de duplicados. Regla que
pidio Fabian: **ninguno debe estar duplicado**.

### Por que NO se dejo el monto mas alto

Era la idea inicial, y medirla la desarmo: **en 25 de 30 pares el precio menor
resulto ser el MAS RECIENTE**. No eran dos precios del mismo momento sino un
precio viejo y uno nuevo, cargados de hojas de origen distintas. Dejar el
mayor habria dejado el precio desactualizado en 25 de 30 casos.

Quedo entonces: **gana la fila mas reciente**, y con la fecha empatada, la de
mayor monto.

### Lo que se habria perdido borrando a secas

La fila que se borra no es una copia de la otra. Midiendo las 33 parejas:

| Columna que difiere | En cuantas parejas |
|---|---|
| Descripcion | 30 de 33 |
| Hoja de origen | 28 de 33 |
| Fecha de actualizacion | 27 de 33 |
| Pais de origen | 21 de 33 |
| **Codigo HTS** | 19 de 33 |
| **Codigo ECCN** | 19 de 33 |
| **Tiempo de entrega** | 17 de 33 |

El HTS es el que determina el DAI, asi que borrarlo sin mirar se habria
sentido despues, al cotizar un importado. Por eso la fila que se queda
**hereda todo campo que tenga vacio** y la otra tenga lleno: 90 campos
rescatados en 31 parejas.

### Los tres casos que no eran duplicados

No se podian borrar a ciegas y se resolvieron aparte:

- **Un codigo de tres letras que no era un modelo, sino la MARCA.** Estaba en
  la columna "Modelo / SKU" de tres partes de torniquete sin relacion entre
  si --un software, una placa y un motor-- y la columna Marca estaba vacia en
  las tres. Quien buscara ese codigo se llevaba cualquiera de los tres. Se
  movio a Marca y a cada fila se le puso el modelo que trae su propio nombre,
  anotado como **pendiente de confirmar con el proveedor**, porque se dedujo
  del nombre y no de una lista de modelos.
- **Una pieza cargada dos veces con dos nombres distintos.** Las dos
  descripciones decian lo mismo, con la misma marca, proveedor, archivo de
  origen y fecha. Ademas la fila que sobrevivia tenia la categoria mal
  (decia camara siendo un accesorio) y la que se borraba la tenia bien, asi
  que se le paso antes de borrar.
- **Dos productos que ofrecen dos proveedores distintos.** Esos se dejan: es
  exactamente para lo que sirve un catalogo por proveedor.

### Como quedo

2.569 → **2.524 filas**. El verificador pasa los seis chequeos y dice que el
catalogo esta sano: ninguna fila repetida, ningun precio en colones corrido,
cero celdas en error y los desplegables conectados.

### Una trampa de PowerShell que volvio a aparecer

Al copiar campos de una fila a otra reventaba con `InvalidCastException`:
PowerShell **cachea el tipo del setter de `.Value2` por sitio de llamada**, y
si en la misma linea se le pasa primero un numero y despues un texto, falla.
Se resuelve asignando cada tipo en una linea distinta. Vale la pena saberlo
antes de escribir el proximo script que copie celdas.


## Caso patron #3: un CCTV ganado, y el costo base estaba al reves (2026-09-24)

Se eligio a proposito un caso distinto de los dos anteriores. El #1 y el #2
midieron **seleccion de modelo**; este mide lo que ahi quedo sin probar: la
**cobertura del catalogo y la cadena de precio**.

Es una cotizacion de CCTV de enero 2026, de cuatro lineas de equipo mas una
de instalacion. Se sabe que **se gano** porque la carpeta guarda la orden de
compra del cliente.

### Un detalle del metodo

La carpeta **no tiene la especificacion original del cliente**. `Visita
tecnica` esta vacia y lo unico en la carpeta de entrada es la cotizacion del
proveedor hacia Grupo Vision. Asi que la entrada fueron las fichas tecnicas
guardadas, que son los modelos que se terminaron cotizando. Eso hace que este
caso **no mida seleccion**, y esta bien: mide la parte que nunca se habia
medido.

### El hallazgo: el costo base estaba al reves

El "Costo Unit" de la matriz real **es el precio dealer del proveedor**, no el
MSRP. Comparado contra el catalogo, coincide **al centavo** en dos de los tres
modelos que se pudieron cotejar:

| Modelo | En el catalogo | Lo que uso la matriz |
|---|---|---|
| NVR | dealer | **el dealer, exacto** |
| Camara bullet | dealer | **el dealer, exacto** |
| Switch | dealer | ninguno de los dos: un valor 1,6x el dealer |

El problema es que el catalogo dice, literalmente, que la columna de MSRP es
"**el que se cotiza**" y que la de dealer es "REFERENCIA - **NO** cotizar con
este". Para llenar el "Costo Unit" de la matriz **es exactamente al reves**.

El MSRP de estos productos es el **doble** del dealer. Si `armar-cotizacion`
hubiera llenado el costo con MSRP, la linea de camaras habria salido **un 93%
por encima** de la real, y la cotizacion completa cerca del doble.

Esto no invalida el MSRP: sirve como precio de lista de referencia. Lo que no
puede es entrar en la columna de **costo**, que es donde arranca toda la
cadena de margen.

### Los porcentajes

| Concepto | Machote / default | Este caso |
|---|---|---|
| Transporte | 10% | **10%** ✓ |
| Imprevistos | 3% | **0%** |
| DAI | 15% | **14%** |
| Administracion | 3% | **3%** ✓ |
| Margen GV | 27,4% | **30%** |
| Impuesto al cliente | 13% | **13%** ✓ |

El margen resulto ser el menor de los problemas: con el 27,4% por defecto la
linea de camaras quedaba a **3,3%** de la real. Los imprevistos en cero vuelven
a aparecer, igual que en el caso #2 --van dos de tres casos patron donde el
default de 3% no se uso--. Y el DAI de 14% confirma lo ya medido: cambio a 15%
entre anos, y esta cotizacion es de enero.

### Lo que si funciono

- **Los cuatro modelos estan en el catalogo**, incluido el disco duro.
- El **impuesto al cliente de 13%** coincide.
- La **relacion costo-a-precio de venta** del caso real es 1,84x, la misma que
  ya habia aparecido midiendo las 649 matrices.

### Lo que hay que arreglar

1. **El costo base.** Es el hallazgo de este caso y el mas caro de todos los
   encontrados hasta ahora.
2. **La busqueda por modelo es demasiado estricta.** Dos de los cuatro modelos
   solo aparecieron por coincidencia parcial, porque el SKU real lleva un
   sufijo que el nombre del archivo de la ficha no trae. `buscar-equipo`
   necesita buscar por prefijo, no solo exacto.

### Una hipotesis que se cayo por el camino

Al ver que dos modelos no aparecian por busqueda exacta, la sospecha fue que
el catalogo les habia pegado un digito al final, como un marcador de nota al
pie. **Era falso.** La lista de precios del proveedor trae las dos versiones
--una "Special Order" y otra "Available, No Audio in/out"--: el digito final
es una **variante real del modelo**. Los 240 SKU que encajaban en ese patron
estan bien. Verificar contra la lista original costo dos minutos y evito
"arreglar" 240 filas que no tenian nada roto.


## Con que precio se llena la columna de costo (2026-09-24)

El caso patron #3 dejo la sospecha de que el costo de las matrices sale del
precio dealer y no del MSRP, al reves de lo que decian los encabezados del
catalogo. Pero era **un** caso. Esto lo cuenta sobre todo lo que hay.

Lo mide `scripts/medir-base-de-costo.py`, que solo lee.

### El resultado

| | Lineas | |
|---|---|---|
| Matrices leidas | 1.119 | |
| Lineas de equipo | 57.607 | |
| Sin modelo reconocible en la descripcion | 56.456 | 98% |
| Con modelo, pero el catalogo trae un solo precio | 1.017 | |
| **Comparables** | **134** | |

De esas 134:

| El costo coincide con | Lineas | |
|---|---|---|
| **el precio dealer** | **94** | **70,1%** |
| **el MSRP** | **0** | **0,0%** |
| los dos (valen igual) | 5 | 3,7% |
| ninguno de los dos | 35 | 26,1% |

**Cero.** En 57.607 lineas de equipo no hay una sola donde el costo sea el
MSRP. Y las 35 que no pegan con ninguno tampoco se acercan al MSRP: son
**todas mas baratas**, con una mediana de 0,37x el MSRP y un maximo de 0,93x.
Varias quedan incluso por debajo del dealer, o sea que a veces se negocia mas
abajo del precio de programa.

La conclusion es la mas firme que hemos sacado de los datos: **el MSRP no es
el costo. Nunca lo fue.**

### El limite honesto de esta medicion

Las 134 lineas comparables son **todas del mismo proveedor**, y no por
casualidad: es el unico con precio dealer cargado en el catalogo. De 2.524
productos, solo **945** tienen los dos precios, y los 945 son de ese
proveedor.

Asi que lo demostrado es: para el proveedor del que tenemos las dos columnas,
el costo es el dealer y jamas el MSRP. Para el resto no se puede medir todavia
**porque no tenemos el dato**, no porque los datos digan otra cosa.

### Lo que reconcilia la confusion de preventa

La lista de ese proveedor no tiene dos precios sino **tres**, y asi se llaman
sus columnas: *Dealer Program*, *DEAL* y *MSRP*. El de programa es la mitad
del MSRP, y el intermedio tres cuartos.

En el caso patron, el costo fue el de programa y el precio final al cliente
aterrizo **cerca del MSRP**. Ahi esta el malentendido completo: el MSRP es
donde el numero **termina**, no de donde **arranca**. Cuando preventa dice
"usa el MSRP" estan describiendo bien el destino; se entendio como que va en
la casilla de costo. Puesto ahi, y con la cadena encima, la cotizacion sale
al doble del MSRP.

### Lo que hay que arreglar, en orden

1. **El costo sale del precio dealer cuando lo tenemos.** Los encabezados del
   catalogo dicen hoy lo contrario y hay que corregirlos.
2. **Registrar QUE precio es el que esta cargado.** Para 1.579 productos
   tenemos un solo numero y ninguna forma de saber si es de lista o ya
   negociado. Esto importa mas que la pregunta original: para la mayoria del
   catalogo hoy no hay nada que elegir.
3. **El 98% de las lineas no trae el modelo en la descripcion.** Limita
   cualquier cotejo automatico contra el historico, y explica por que solo
   134 de 57.607 lineas fueron comparables.

### Un error de parseo encontrado de paso

Un producto quedo con dealer de $2,50 contra un MSRP tres ordenes mayor: ese
valor es el precio del producto de la fila anterior del PDF. Solo hay 2 filas
con el dealer sospechosamente bajo, asi que la columna esta limpia en
general, pero conviene revisarlas.


## Caso patron #4: los porcentajes aciertan, el catalogo no tiene nada (2026-09-24)

Se busco a proposito el hueco que quedaba en el plan: una cotizacion de **mas
de 30 lineas**. Salio un proyecto de ciudad inteligente --paradas de autobus
con pantallas, camaras, video wall, sensores y mobiliario-- de **68 lineas
reales**, muy lejos de los casos chicos anteriores.

### El resultado: cero cobertura

De los 10 modelos de equipo que se pudieron cotejar, el catalogo tiene
**ninguno**. No es que estuvieran mal clasificados: no estan.

La razon se ve al contar el catalogo por proveedor: **2.329 de 2.524 filas
son de solo dos proveedores** (el 92%). Todo lo demas son restos de entre 3 y
46 filas. La marca de camaras de este proyecto --que el equipo claramente usa
mucho, porque es casi todo el proyecto-- tiene **7 modelos** cargados, y los
7 entraron minados de cotizaciones, sin proveedor reconocido.

**El plugin no habria podido armar ni una linea de este proyecto.** Y no por
un error de logica: por falta de datos.

### Lo que si acerto, y es la primera vez

Los porcentajes coinciden casi exactos con los defaults del machote:

| Concepto | Nuestro default | Este caso |
|---|---|---|
| Transporte | 10% | **10%** ✓ |
| Imprevistos | 3% | **3%** ✓ |
| DAI | 15% | **15%** ✓ |
| Impuesto | 13% | **13%** ✓ |
| Administracion | 3% | **3%** ✓ |
| Margen GV | 27,4% | **27%** |

Despues de que el caso #2 y el #3 se salieran de los defaults, este los
respeta enteros. Va uno de tres en imprevistos, asi que el 3% sigue siendo un
default razonable pero no una regla.

### Tres reglas nuevas que solo se ven en un proyecto grande

**1. Aparecieron cotizaciones en euros.** Dos proveedores europeos cotizaron
en euros y la matriz entro los montos ya en dolares: 260 € → $299 y 280 € →
$322, las dos veces a 1,15.

⚠️ **Esto NO se convirtio en regla**, por decision de Fabian el mismo dia:
el plugin trabaja **solo en dolares** y quien cotiza convierte antes de
cargar (R16). El motivo es bueno: una tasa de cambio metida en el plugin
envejece sola y nadie se entera. El dia que el euro se mueva, las
cotizaciones saldrian mal sin que nada falle, que es la misma clase de error
silencioso que el precio en colones corrido.

**2. La columna IMPORTADO manda sobre dos porcentajes a la vez.** En las 12
lineas marcadas como nacionales, transporte y DAI quedan en **cero**, pero
imprevistos e impuesto se siguen aplicando. Estaba escrito como regla; aca se
confirma mecanicamente sobre lineas reales.

**3. Los costos recurrentes se aplanan.** Las cuotas mensuales --nube,
monitorizacion, mantenimiento por parada y por bus-- entran como una linea
con cantidad 1 al valor del mes. La matriz no tiene ninguna nocion de costo
recurrente, asi que el que cotiza lo resuelve a mano. Para un proyecto con
servicio mensual eso deja el total incompleto por construccion.

### Una rareza que se midio y resulto ser un descuido

El proveedor cotizo el **flete aereo** como un articulo mas. Esa linea entra a
la matriz como cualquier equipo y recibe encima el **10% de transporte**: se
le cobra transporte al transporte.

Se conto sobre **728 lineas de flete** en las 1.119 matrices: solo **63
(8,7%)** lo llevan, y **665 (91,3%)** no. Asi que no es una politica --nueve
de cada diez veces la linea va marcada como nacional, que es lo correcto-- y
este caso cayo en el 8,7%.

La causa es mecanica: el transporte solo se aplica si la linea esta marcada
`IMPORTADO = si`. Quedo como regla **R1.1** y como chequeo antes de entregar.

### Y algo que aparece en todas las matrices

Al contar las lineas de siete cotizaciones distintas, **las siete traian
exactamente 32 lineas de plantilla**: las pestanas de ejemplo del machote
viejo (`Camara Antivandalica`, `BodyCam`, `Face Pro`, `LPR Patrullas`) con los
datos de **otro proyecto real** todavia adentro. Cada copia que hace el equipo
arrastra numeros que no son suyos.

Es el mismo antipatron que se limpio del machote el 2026-09-22 borrando 10
pestanas. Lo que se corrigio fue el machote nuevo; **las cotizaciones ya
hechas siguen cargando esos datos**.

### Lo que este caso cambia en las prioridades

Con el caso #3 corregido, la cadena de precio ya calcula bien. Este caso dice
que eso no alcanza: **el limite ahora es la cobertura del catalogo**, no la
logica. Ampliar el catalogo mas alla de los dos proveedores pesa hoy mas que
cualquier ajuste de formula.


## Que impuesto se le cobro de verdad al cliente (2026-09-24)

Fabian levanto que el 13% no siempre aplica, y se acordo de las
universidades. En vez de tratar de recordar que entidades son especiales, se
saco de las cotizaciones: en la pestana que ve el cliente estan el SUBTOTAL y
el IMPUESTO, asi que la tasa efectiva es una division.

Lo mide `scripts/medir-impuesto-al-cliente.py`, que solo lee.

### El resultado, sobre 873 cotizaciones legibles

| Tasa | Cotizaciones | |
|---|---|---|
| **13%** | 585 | **67,0%** |
| **0% (exenta)** | 257 | **29,4%** |
| **2%** | 16 | 1,8% |
| 20% | 4 | 0,5% |
| otras sueltas | 11 | 1,3% |

### Lo que esto cambia

**Casi un tercio de las cotizaciones van exentas.** La exencion no es un caso
raro: es rutina. Asumir el 13% en silencio estaria mal **una de cada tres
veces**, y del lado caro, que es el que hace perder la oferta.

Esto confirma que preguntarlo al inicio --como quedo tras el arreglo H-1-- no
es una formalidad: es la diferencia entre acertar dos de cada tres y acertar
casi siempre.

**El 2% existe y se repite**, 16 veces. Es la tasa de UCR y TEC, que ya estan
en la hoja `Regimen Fiscal Clientes`. Pero la hoja tiene **cuatro entradas** y
aca hay 16 cotizaciones al 2% mas 257 exentas: hay muchas mas entidades
especiales de las que tenemos anotadas.

**Las tasas sueltas (11,70%, 12,59%, 6,89%, 6,40%, 9,07%, 1,30%) parecen
exenciones parciales**, donde solo una parte de la oferta lleva impuesto. Costa
Rica tiene tasas reducidas ademas del 13%, asi que encaja. No hay suficientes
casos de cada una para sacar una regla; lo que dicen es que **la tasa no
siempre es uniforme dentro de una misma cotizacion**.

El 20% aparece 4 veces y no corresponde a ninguna tasa conocida de IVA. Queda
anotado como algo que mirar, no como regla.

### Una falla de dato que aparecio de paso

En 7 cotizaciones el subtotal y el impuesto estan en **monedas distintas** --el
subtotal en dolares y el impuesto en colones, o la lectura tomo una celda de
otra parte--. Dan tasas absurdas, de 117% a 74.911%. Son pocas pero conviene
mirarlas: si alguien las mando asi, el cliente recibio un total que no cierra.

### La tabla derivada (hecho el mismo dia)

Se cruzo cliente contra tasa efectiva con
`scripts/derivar-regimen-fiscal.py`. Sobre 200 clientes distintos, **43 no
van al 13%**, y la hoja `Regimen Fiscal Clientes` paso de **4 a 46
entradas**.

Pero no todas las filas valen lo mismo, y la tabla lo dice fila por fila:

| Calidad | Clientes | Que significa |
|---|---|---|
| Confirmado por preventa | 4 | son las que ya estaban |
| `DERIVADO … la misma tasa en las N` | 16 | consistente en 2 o mas cotizaciones |
| `VARIA SEGUN EL PROYECTO` | 14 | el cliente cambia de tasa entre proyectos |
| `NO CONFIRMADO` | 12 | una sola cotizacion: no define nada |

**El hallazgo que cambia como se usa la tabla:** 14 clientes aparecen con
tasas distintas entre sus propios proyectos. Uno va exento en **50 de 57**
cotizaciones y al 13% en las otras 7. O sea que **la exencion a veces es del
proyecto, no del cliente**, y una tabla "cliente → tasa" a secas mentiria.

Por eso cada fila guarda en cuantas de cuantas se vio la tasa, y
`nueva-cotizacion` precarga la dominante **pero pregunta igual** cuando la
nota dice que varia.

### Lo que queda

- Las 12 filas `NO CONFIRMADO` necesitan que alguien las verifique. Estan
  marcadas para que no se usen a ciegas.
- **La pregunta del impuesto se queda**, y con mas razon: es la que evita
  equivocarse en un tercio de los casos.


## Caso patron #5: una solicitud, dos cotizaciones validas (2026-09-25)

El primero armado **desde la solicitud real del cliente**. Los casos #3 y #4
fueron autopsias de matrices ajenas; este parte de lo que mando el cliente.

Salio de corregir un error mio: habia concluido que la peticion del cliente
no se guarda, porque tres carpetas seguidas tenian `Visita tecnica` vacia.
**Falso a escala**: 143 cotizaciones tienen matriz **y** documentos del
cliente.

### ⚠️ Este caso se reporto mal la primera vez

La primera version de esta seccion decia que *"el cliente pidio Edwards y se
cotizo otra marca entera, a mitad de precio"*. **Era falso**, y quedo en git
un dia. Paso por analizar la matriz **V3** dando por hecho que la version
mas alta era la final, sin comparar contra la oferta que se envio.

La oferta enviada se llama `...Equipos Edwards.pdf` y cotiza los modelos
`ED-SIGA-...` que pidio el cliente. **Leccion: antes de comparar contra "la
matriz real", verificar cual version produjo la oferta enviada.**

### La entrada

Deteccion de incendio para **seis escuelas**. `Visita tecnica` trae planos
electricos, planos de deteccion por escuela, y una hoja del cliente con
**equipo, modelo y cantidad** por escuela. El cliente pidio **Edwards**.

### Lo que se cotizo: dos versiones

| Version | Marca | Estacion manual | Detector de humo |
|---|---|---|---|
| **V1 y V2** | **Edwards**, lo pedido | costo $80,69 | costo $128 |
| V3 | Kidde, alternativa | costo $40 | costo $30 |

La oferta enviada es la de Edwards. La V3 es una **segunda opcion mas
barata**, que es lo que Fabian describio: *"en ocasiones depende del
presupuesto o si al cliente no le importa se cambian las marcas"*.

**El equipo genero dos resultados validos para la misma solicitud.** Eso
cambia como hay que validar el plugin: no se puede exigir que elija el mismo
modelo que se cotizo, porque el propio equipo cotizo dos.

### Lo que habria hecho el plugin con la version Edwards

La estacion manual costo **$80,69 en la matriz, identico al catalogo** para
`SIGA-278`. El catalogo tenia el costo correcto. **Lo que fallo fue la
busqueda**: el cliente escribe `ED-SIGA-278` --con el prefijo de marca-- y el
catalogo guarda `SIGA-278`. La busqueda exacta no lo encuentra.

De los 12 modelos pedidos, el catalogo tiene 2 con busqueda estricta. Faltan
modelos Edwards (`SIGA-CC1`, `SIGA-OSHD`, `SIGA-HDR`, `G1AVF-SP`, el panel,
el anunciador, el aislador) y el sensor de gas.

### Marcas y proveedores, bien identificados

Las fichas guardadas en la carpeta lo dejan claro:

| Prefijo | Es |
|---|---|
| `ED-SIGA-`, `SIGA-` | Edwards |
| `GSA-`, `KI-`, `K-RLCD`, `VS4`, `EG1` | **Kidde** (la ficha de `GSA-M278` dice Kidde) |
| `MA-GD2A` | **Macurco**, detector de gas, en las dos versiones |
| Syscom | un **proveedor**, no una marca |

### Lo que el cliente no pidio y se cotizo igual

En **las dos versiones** aparecen lineas que no estan en la solicitud:
**9 fuentes de poder**, un modulo aislador y un modulo de monitoreo. Nadie
las pide porque se dan por sabidas: un sistema de deteccion no funciona sin
alimentacion. Es conocimiento tacito, igual que los accesorios de montaje, y
tiene que vivir mapeado en el catalogo.

### Los porcentajes

Iguales en las tres versiones: imprevistos **2%**, administracion **1%**,
IVA de linea **0**, todo nacional (transporte y DAI sin usar). Margen 26% en
Edwards, 27,4% en Kidde.

### Que cambia esto

1. **La busqueda tiene que ignorar el prefijo de marca** (`ED-`), igual que
   en el caso #3 tuvo que tolerar sufijos. Mismo problema, otra punta.
2. **Validar contra todas las versiones guardadas**, no contra la ultima, y
   aceptar un equivalente funcional como acierto.
3. **Cargar Kidde y Macurco, y los modelos Edwards que faltan.** Sus costos
   estan en estas matrices.
4. **Preguntar al asesor si se puede ofrecer equivalente.** Es informacion
   del cliente final, no algo que el plugin pueda decidir.


## Que marcas se cotizan y no estan en el catalogo (2026-09-25)

Salio de una pregunta de Fabian: *"porque tenemos 0? no habiamos hecho un
analisis de que cosas nos hacian falta?"*

Si se habia hecho, el 2026-09-23, pero **por producto** y con un filtro que
exigia que el modelo apareciera en varias cotizaciones con precio estable.
Ese filtro separo 101 modelos reales de 1.452 tokens de ruido, pero tiene un
costo: una marca usada en un solo proyecto, o cuyos modelos cambian de
proyecto a proyecto, se cae por diseno. Nunca se habia medido **por marca**.

Lo mide `scripts/medir-marcas-faltantes.py`, sobre 15.067 lineas de equipo de
1.119 matrices, sin contar dos veces las versiones de un mismo proyecto.
Reconoce la marca por el nombre escrito o por el prefijo del modelo, porque
la mayoria de las lineas no dicen la marca ("KI-HFD - Sensor de temperatura"
es Kidde y no lo dice en ningun lado).

### Lo que falta, arriba de todo

| Marca | Cotizaciones | Filas en el catalogo |
|---|---|---|
| **i-PRO / Panasonic** | **79**, mas 32 por el prefijo `WV-` | 11 |
| Western Digital | 49 | 2 |
| Genetec | 47 | 0 |
| Axis | 43 | 0 |
| HID | 32 | 0 |
| Dell | 29 | 0 |
| Kidde | 9 | 1 |

**La intuicion de Fabian era exacta: lo que mas falta es video, no
incendio.** i-PRO es la marca que aparece en mas cotizaciones de todas, por
encima de Hanwha, y es la que el catalogo tiene casi vacia. Eso explica el
cero de diez del caso patron #4.

En total, **94 marcas o familias de modelo** aparecen en 5 o mas cotizaciones
y tienen 12 filas o menos en el catalogo. Estan en la pestana nueva **`Marcas
por cargar`**, ordenadas por uso, con tres columnas para que preventa diga a
quien se le compra cada una y donde esta su lista de precios.

### Por que la lista y no cargar de las cotizaciones

Para la mayoria de estas marcas los precios **cambian de cotizacion a
cotizacion** --por eso no pasaron el filtro de estabilidad del 2026-09-23--,
asi que minarlos da un numero por proyecto, no un precio. La fuente buena es
la lista del proveedor. Las cotizaciones sirven para saber **que** falta y **a
quien** se le compra; la lista, para saber cuanto cuesta.

Excepcion: los productos del caso patron #5 si se cargaron desde la
cotizacion --17 de Edwards, Kidde y Macurco--, porque eran pocos, estaban
identificados con ficha tecnica y el caso los necesitaba.

## Un error del verificador que tardo un dia en verse (2026-09-25)

El chequeo 3 le pasaba al clasificador **"la ultima columna"** de cada fila,
asumiendo que era la categoria original del proveedor. El 2026-09-24 se
agrego la columna 26 (`Tipo de precio cargado`), y desde ahi el clasificador
recibia "TIPO SIN CONFIRMAR" como pista de categoria. Las diferencias pasaron
de 2 a **564** sin que ninguna fila cambiara.

No se vio el mismo dia porque el chequeo 3 es informativo --no cuenta como
problema-- y se miro solo el final del reporte. Quedo con la columna nombrada
por su posicion fija.

**Leccion: nunca "la ultima columna".** Un indice relativo al final se rompe
en silencio la primera vez que alguien agrega una columna, que es justo lo
que se hace seguido en este catalogo.

De paso, al revisar las diferencias que quedaban, aparecio un bug real del
clasificador: "Modulo de **monitoreo**" iba a *Monitor y visualizacion* por
la palabra "monitor". Un modulo de incendio archivado como pantalla desaparece
de las busquedas de incendio. Arreglado con una regla prioritaria, y medido
antes y despues sobre las 2.541 filas: **cambian 6, las 6 quedan bien, cero
efectos colaterales**.


## Linea base de 10 casos patron (2026-09-25)

Fabian pidio al menos 10 casos, la mayoria de camaras, y que no se tomara
como error lo que ya sabemos que falta: *"iPRO se va a agregar a la lista de
catalogo, ya lo sabemos, entonces si no da exactamente igual no debemos
preocuparnos ni tomar eso como un error"*.

Los cinco primeros casos se hicieron a mano y sirvieron para encontrar
problemas, pero no se pueden repetir igual. Esta linea base si:
`scripts/casos-patron-linea-base.py` elige los 10 con una regla fija, guarda
cuales eligio, y `--rehacer` mide los mismos. **La diferencia entre dos
corridas es cuanto mejoro el plugin.**

### Como se eligieron

Cotizaciones de 2026 con matriz **y** documentos del cliente, con al menos 5
lineas de equipo, sin repetir las de los casos #3 a #5. Por tipo, las mas
grandes: 7 de video, 1 de acceso, 1 de intrusion, 1 de incendio.

**No hubo ninguna de intrusion**: en 2026 no hay cotizaciones de alarma con
documentos del cliente guardados. Ese lugar lo tomo un segundo caso de
incendio.

### Que mide

Cada linea de equipo cae en una de estas cajas:

| Caja | Que significa |
|---|---|
| Encontrada | el plugin la habria hallado, exacta o con la busqueda tolerante |
| Falta, marca ya listada | la marca esta en `Marcas por cargar`. **Hueco conocido, no es error** |
| Falta, marca fuera de la lista | marca que se usa en menos de 5 cotizaciones |
| Falta, linea generica | sin marca ni modelo: "gabinete exterior", "breaker 15 A", "patch cord" |

Se compara contra todas las versiones guardadas y cuenta la mejor (R18).

### El resultado

| Caso | Tipo | Lineas | Encontradas | Falta listada | Falta fuera | Falta generica | % iguales al default |
|---|---|---|---|---|---|---|---|
| L1 | video | 90 | 2 | 42 | 8 | 38 | 4/6 |
| L2 | video | 33 | 1 | 19 | 11 | 2 | 4/6 |
| L3 | video | 20 | 2 | 3 | 4 | 11 | 5/6 |
| L4 | video | 18 | 2 | 8 | 3 | 5 | 2/6 |
| L5 | video | 7 | 0 | 7 | 0 | 0 | 3/6 |
| L6 | video | 6 | 0 | 0 | 6 | 0 | 3/6 |
| L7 | video | 5 | 0 | 4 | 0 | 1 | 3/6 |
| L8 | acceso | 39 | 0 | 29 | 1 | 9 | 3/6 |
| L9 | incendio | 20 | 3 | 1 | 12 | 4 | 2/6 |
| L10 | incendio | 18 | 10 | 4 | 1 | 3 | 2/6 |
| **Total** | | **256** | **20 (7,8%)** | **117 (45,7%)** | **46 (18,0%)** | **73 (28,5%)** | **31/60** |

Y ademas:

- **Cuando el producto esta, el costo coincide.** En los 12 encontrados con un
  solo precio en el catalogo, la mediana es **1,00x** y 7 de 12 estan a
  +-12%. Edwards `SIGA-278` a 1,00x, `IO64R` a 1,00x, `SIGA-CT1` a 0,99x.
  Es un indicio de que esos precios de un solo valor --marcados `TIPO SIN
  CONFIRMAR`-- se comportan como **costo**, al menos los de incendio. Son pocos
  para afirmarlo: queda para confirmar.
- **De lo que falta, el 71% (167 de 236) tiene un equivalente** en la misma
  subcategoria. Si el asesor acepta alternativa (R18), el plugin igual puede
  proponer algo.
- **Impuesto al cliente: 7 de 8 acertados.** El octavo es un cliente exento que
  no esta en la tabla: el plugin pregunta, con 13% recomendado, y el asesor
  corrige. Un noveno caso tiene el subtotal y el impuesto en monedas
  distintas y no se puede evaluar.
- **Porcentajes: 31 de 60** iguales al default. Unas 3 celdas por cotizacion
  para ajustar a mano, que es lo esperado segun R17.

### Lo que dice

**La logica funciona y el cuello de botella es el catalogo.** Cuando el
producto esta cargado, el costo sale bien; el impuesto sale bien; los
porcentajes son editables. Lo que falla es no tener el producto:

1. **El 46% espera marcas ya identificadas** en `Marcas por cargar`, con i-PRO
   a la cabeza. Es el trabajo pendiente de preventa, y el que mas va a mover
   este numero.
2. **El 29% son lineas genericas** --gabinetes, protectores, breakers, patch
   cords--. Ninguna lista de marcas las resuelve: hace falta una seccion de
   materiales y accesorios electricos genericos, con proveedor local.
3. **El 18% son marcas de poco uso** (MikroTik, por ejemplo). Menos urgentes.

### Tres correcciones a la medicion antes de confiar en ella

La primera corrida daba 31 encontradas; **la mitad eran falsas**:

- Hay filas del catalogo cuyo "modelo" es una **palabra comun**: `LICENCIA`,
  `COMPACT`. Cualquier linea que dijera "licencia" o "compacto" emparejaba.
  12 de 31.
- Un **accesorio** que nombra la camara para la que sirve ("cable ... for
  WV-S2536LNA") emparejaba con la camara. Es el mismo error que H-14 tenia en
  el catalogo. Ahora se busca solo el primer modelo de la linea.
- Al arreglar lo anterior el filtro quedo **demasiado estricto**: dejo de ver
  numeros de parte solo con digitos (`4098-9714`, Simplex) y modelos sin
  digitos (`WRR-P-HDDCRDL`, Hanwha). El caso de incendio L9 paso de 0 a 3 al
  corregirlo.

Y un numero que no cerraba, y por eso se reviso todo: la primera corrida
decia que la cotizacion usaba **1,29x** el precio de lista del catalogo,
contra todo lo medido antes. Era arrastre de los falsos positivos: la mediana
real es 1,00x. **Un promedio raro es una senal para mirar las lineas, no un
hallazgo.**

### Para repetirla

```
python scripts/casos-patron-linea-base.py --rehacer
```

Mide los mismos 10 casos contra el catalogo de ese momento. La seleccion vive
en `medicion-casos-patron.json`, que no va a git porque lleva rutas con
nombres de clientes.


## Catalogo mas simple, y tres pestanas redisenadas (2026-09-28)

Decisiones de Fabian, aplicadas el mismo dia:

- **Se eliminaron dos pestanas vacias**: `Reglas de Descuento` (la borro el,
  nunca se uso: R4) y `Tarifario Mano de Obra` (los valores por defecto viven
  en `MANO DE OBRA` del machote y se editan ahi: R8).
- **Tipo de cambio**: el de la pestana del catalogo pasa a ser el valor por
  defecto, y en cada cotizacion se pregunta si se mantiene o se cambia (R7).
  Hoy esa pestana esta vacia: el sistema pregunta cual usar.
- **Regimen fiscal**: se saco la atribucion "confirmado por preventa" (el
  borro la columna; quedaba repetida en tres notas y en la nota de arriba).
- **LEEME y Guia de columnas** al dia con todo lo anterior.
- **Diseno** de `Accesorios Requeridos`, `Tipo de Cambio` y `Marcas por
  cargar` con la paleta del LEEME: titulo, bandas, encabezado, filas
  alternadas, barras en los numeros, rojo donde falta algo, y en `Marcas por
  cargar` una lista desplegable de estado (Pendiente / Pedida / Cargada) con
  color por estado.

Dos trampas tecnicas que vale la pena saber:

- **PowerShell no distingue mayusculas en las variables**: `$A` y `$a` son la
  misma. Un script que use `$T` para los textos y `$t` para una hoja se pisa
  solo.
- **Las formulas de formato condicional se interpretan en el idioma de
  Excel**, que aca es espanol: `ISNUMBER(SEARCH(...))` falla. Se usan los
  tipos de condicion que no dependen del idioma ("el texto contiene", "celda
  vacia") o formulas sin funciones (`=$G6=0`).

## Descuentos por proveedor y precio de compra calculado (2026-09-28)

### Lo que disparo esto

Al abrir la lista de precios de Hanwha (`Catalogos Proveedor`, agosto
2026) aparecio que trae **un solo precio, el MSRP**, y una casilla para
que cada distribuidor reste su descuento. O sea que el precio de compra
de Hanwha no esta en ningun archivo: sale de aplicarle al MSRP el
descuento que le dan a Grupo Vision. Y Hanwha es 1.381 de los 2.541
productos.

### Como se midio el descuento, sin preguntarle a nadie

Dos fuentes que no dependen una de la otra:

1. **Del lado de nuestras cotizaciones**
   (`scripts/medir-descuento-por-proveedor.py`): por cada producto del
   catalogo con un solo precio, cuanto se uso como costo en las
   cotizaciones reales, dividido por ese precio. Solo coincidencias
   exactas de modelo, y cada producto una vez por proyecto. Se corrio
   tambien por marca y, para Hanwha, por tipo de equipo.
2. **Del lado del proveedor:** las cotizaciones de Anixter a Grupo Vision
   (carpeta `COMERCIAL 2024 > PREVENTA 2026 > Precios Proveedores`),
   leidas del PDF: 142 lineas con precio, 28 de Hanwha comparables contra
   el MSRP, y 9 de Axis contra la lista LATAM de Axis.

**Lo que salio**, sin los porcentajes (son una condicion comercial y
viven en la pestana `Descuentos por proveedor` del catalogo):

| Proveedor | Resultado |
|---|---|
| Hanwha | descuento grande, **distinto por tipo de equipo** (licencias el mayor, accesorios el menor), y mayor con registro de proyecto. Las dos fuentes coinciden |
| Axis (por Anixter) | descuento chico, medido en una sola cotizacion de 2024 |
| InVid | su lista ya trae el dealer: la mitad del MSRP en el equipo |
| ISTC, Seguritronic, Security Doctors | **ninguno**: el costo usado es el precio cargado (mediana 1,00) |
| Tectel, Intelec | pocos datos; parece cambio de precio, no descuento. Sin fila |

Limite honesto: el MSRP del catalogo es el de hoy y las cotizaciones son
de 2024 a 2026. Si el proveedor subio precios, el descuento medido sale
un poco mas alto que el real.

### Como quedo el catalogo (version 3)

Pedido de Fabian: no reemplazar ningun precio cargado por el precio con
descuento, y que el precio de compra sea una formula que aplique el
descuento de una pestana aparte (R15).

- **Precio de compra GV** (col. 9) paso a ser formula: el precio dealer si
  la fila lo tiene; si no, el de lista menos el descuento del proveedor.
- **Dos columnas nuevas:** `Precio dealer` (col. 11), con los 980 precios
  que estaban en la 9, y `Descuento del proveedor` (col. 12), formula.
- **Pestana `Descuentos por proveedor`:** una fila por descuento, con
  proveedor, marca y categoria; gana la mas especifica.
- **Pestana `Proveedores`:** 66 proveedores, de la base de datos de
  COMERCIAL 2024, de la Lista de precios General y, para seis que no
  estaban en la base, de internet. Con vendedor, telefono y correo.
- **Tipo de precio cargado** paso de seis a cuatro valores: ahora dice
  que trae la fuente; si el precio ya es el de compra lo dice la pestana
  de descuentos.
- **Montos con signo** ($ y ₡), y columnas fijas solo A a C.

**La prueba de que la migracion no rompio nada:** antes de guardar, el
script comparo fila por fila el precio con que se cotizaba cada producto
antes y despues. **0 de 2.541 cambiaron.** Recien despues se aplicaron
los descuentos medidos (decision de Fabian: *"apliquemoslos tal cual la
data que recolectamos"*), con estado `MEDIDO: FALTA CONFIRMAR`.

### Un error de carga, y como se evita que vuelva

Los descuentos de Hanwha se escribieron en la pestana **al reves**: lo
que se paga en vez del descuento. El catalogo calculo entonces un precio
de compra mas alto que el real. La correccion se probo primero sobre una
copia del catalogo tal como quedo y se aplico el mismo dia al real: una
camara termica de la lista da el precio de compra esperado, ninguna fila
queda con precio de compra mayor que el de lista, 0 errores y el
verificador da sano. Ademas, al lado del descuento hay ahora una columna
calculada, `Se paga (% de la lista)`, para que el error se vea apenas se
escribe.

### Tres trampas tecnicas nuevas

- **Excel en espanol lee los formatos de numero en espanol** cuando se
  escriben desde PowerShell: `$#,##0.00` se guardo como `$#.##0\.00` y
  un precio de 1234 se veia `$1234,0.00`. Se pasa el formato en ingles
  (`InvokeMember` con cultura `en-US`).
- **En ingles, un `$` suelto es "la moneda del pais"**: en una PC de Costa
  Rica sale en colones. Para dolares va `[$$-409]#,##0.00`.
- **PowerShell recuerda el tipo con que se uso `Value2`** y despues
  rechaza otro (texto, numero o bloque). Las celdas se escriben con
  `InvokeMember`, que no pasa por ese cache.

### Lo que queda

- Que preventa confirme los descuentos de Hanwha (y si las termicas van
  aparte), y el 0% de ISTC, Seguritronic y Security Doctors.
- ~~Cargar lo que encontro la carpeta `Precios Proveedores`: la lista de
  Axis (1.712 productos) y las cotizaciones de Epcom, DSC, Pelco y
  Kantech.~~ Hecho el 2026-09-30 (ver la seccion siguiente).

## Carga de "Precios Proveedores" (2026-09-30)

Pedido de Fabian: cargar al catalogo lo que se encontro en
`COMERCIAL 2024 > PREVENTA 2026 > Precios Proveedores`. Como se carga
cada tipo de documento, y como se leen sus PDF, quedo en el skill
`actualizar-catalogo` (seccion "La otra carpeta de precios").

### Que entro

| Fuente | Filas | Tipo de precio |
|---|---|---|
| Lista de Axis LATAM (oct-2025), sin descontinuados, repuestos ni servicios | 1.297 (1.035 Axis, 262 2N) | lista (MSRP) |
| Listas de Solution Box (abr-2025) | 54 (23 APC, 31 Aruba) | lista |
| Cotizaciones a Grupo Vision (2024-2025): Epcom, Anixter, Security Doctors, Seguritronic, ISTC, Ditesa, Sekunet, Iesa, Lamprosa, Salvavidas | 199 | costo de una cotizacion real |
| **Total** | **1.550** | |

Ademas:

- **Control iD:** sus 9 productos ya estaban, con el nombre comercial en
  la columna del codigo ("iDFace"). La lista trae el codigo real
  (`IDFACE/FP/A`): se corrigio en 7 filas.
- **Proveedores:** se agrego `Axis Communications` (fabricante; se le
  compra por Anixter o Intcomex).
- **Descuentos:** el descuento de Axis medido con Anixter paso de
  `Anixter | Axis` a `Axis Communications | Axis`, que es el proveedor con
  que se cargo la lista. 2N queda sin descuento: no hay medicion.
- **Marcas por cargar:** Axis, APC y Aruba pasan a `Cargada`, con a quien
  se le compra y donde esta la lista.

### Que no entro, y por que

- **136 renglones de cotizaciones cuyo producto ya estaba en el
  catalogo**, aunque fuera de otro proveedor.
- **Una cotizacion de Anixter de enero 2025** repetia, en el mismo orden,
  los cinco precios de una cotizacion anterior al mismo cliente, con
  otros productos: un transformador salia al precio de un comunicador
  doble via. Se descarto entera. Se detecto comparando las secuencias de
  precios de todas las cotizaciones del proveedor entre si.
- **6 productos de Security Doctors sin codigo** (ni renglon `SKU:` ni
  modelo suelto): sin codigo no se pueden buscar ni deduplicar.
- **La cotizacion de patch cords de Anixter (agosto 2025)** esta "solo
  en la nube" en OneDrive y OneDrive no estaba abierto: no se pudo
  descargar. Se carga cuando se abra OneDrive y se marque para tener en
  el equipo.
- Un servidor Dell cuyo "codigo" es el nombre del modelo con espacio
  (`Precision 3660`).

### Lo que costo leer los PDF

Ningun PDF trae una tabla limpia. Lo que hizo falta, de mayor a menor
impacto:

- **Anixter** centra la descripcion en el renglon del producto. Al
  principio solo se leia ese renglon y los nombres salian cortados o con
  la cola del producto de al lado; ahora se reparten los renglones entre
  dos productos por la mitad. La marca es la *ultima* antes del precio
  (en "Dell Monitor ... DELL" la primera es parte de la descripcion), y
  faltaban marcas en la lista: 19 renglones no entraban (Suprema,
  Seco-Larm, Ademco, STI, Dell, Power-Sonic, Allied Telesis, y
  "PEERLESS" sin el "-AV"). Un codigo de 3 letras (`R2P`, un rack) no se
  reconocia y su renglon se pegaba al producto anterior.
- **Security Doctors** termina cada producto en un renglon `SKU:`. Tomar
  "el renglon de arriba del precio" mezclaba productos; ahora el SKU que
  esta entre dos precios es del primero. El codigo con `/`
  (`E941S600/ZQ`) no se leia.
- **Seguritronic** parte el codigo en varios renglones; la primera
  version los descartaba y despues tomo "power" como parte del codigo. Y
  el pie de pagina (horario y cuentas del banco) se colaba en una
  descripcion: ahora hay una revision final que busca correos, cuentas y
  horarios en todo lo que se va a cargar.
- **Epcom** trae letras encimadas ("WIdTH", "Z W ALL"). La limpieza se
  aplica solo a sus textos: aplicada a todo, le borraba el "mm" a "AXIS
  P1465-LE 9 mm".

### El clasificador (taxonomia.py)

Con los nombres cortos de Axis la clasificacion fallaba en grande:
cubiertas de domo como camaras, frentes de calle 2N como camaras ("main
W camera"), licencias como NVR ("ACS Pro Core Device NVR Lic"). Se
reescribio la parte de las secciones de Axis/2N: la seccion de la lista
decide antes que las reglas generales, con sus propias palabras clave.
De 355 filas sin clasificar en la primera vuelta quedaron 2, y se
clasificaron a mano.

Las reglas nuevas tambien cambian filas que ya estaban. Se comparo fila
por fila el clasificador viejo (el de git) con el nuevo sobre todo el
catalogo: **55 filas cambian, todas para bien** (42 cubiertas de domo
de Hanwha que estaban como camaras, un sensor de humo Simplex que estaba
como disco duro por la palabra "SSD", un teclado de red que estaba como
camara termica, switches PoE que estaban como fibra, una sirena de
alarma que estaba como deteccion de incendio). Se corrigieron solo las
filas que tenian lo que decia el clasificador viejo; las 4 que alguien
habia corregido a mano no se tocaron.

Efecto en el precio: 43 de esas filas cambiaron de precio de compra (las
42 cubiertas y un servidor de grabacion que estaba como accesorio),
porque el descuento de Hanwha depende de la categoria y una cubierta
lleva el de accesorio y no el de camara. Su precio de lista no cambio.

### Como se comprobo

- Prueba completa sin guardar, con el Autoguardado apagado, y despues la
  carga. La verificacion del script frena el guardado si: cambia algun
  precio cargado (lista o dealer) de una fila vieja, cambia el precio de
  compra de una fila vieja que no se reclasifico, queda una fila nueva
  sin precio de compra, un codigo no quedo igual (los que empiezan con
  cero se escriben como texto) o hay alguna celda con error.
- Resultado: 4.091 filas, 0 errores, 0 precios viejos cambiados, las
  1.035 filas de Axis con su descuento, y `verificar-catalogo.py` dice
  **"el catalogo esta sano"** (el chequeo 3 deja 5 filas corregidas a
  mano a proposito).
- `casos-patron-linea-base.py`: de **7,8% a 10,2%** de las 256 lineas de
  equipo de los 10 casos. Sube poco porque los casos usan sobre todo
  otras marcas (i-PRO, Hikvision, Dahua); Axis, APC y Aruba casi no
  aparecen en ellos.

### El Autoguardado de OneDrive

La primera prueba de la carga fallo a la mitad (un detalle de PowerShell
al limpiar el portapapeles de Excel) y no guardaba. Aun asi, la segunda
corrida encontro hechos los primeros pasos: Excel tenia el Autoguardado
prendido por estar el archivo en OneDrive, y grabo solo lo que alcanzo a
escribir. Una fila quedo con la categoria nueva y la subcategoria vieja.
Los cambios eran los que se iban a hacer igual, y la corrida siguiente
los completo, pero la leccion vale para cualquier script: **en OneDrive
una prueba no es una prueba si no se apaga el Autoguardado.** Quedo
escrito en el skill `actualizar-catalogo`.

### Lo que queda

- **2N y Solution Box sin descuento registrado** (316 filas): su precio
  de compra es igual al de lista hasta que preventa diga cual es.
- **Que preventa confirme el descuento de Axis**, medido en una sola
  cotizacion de 2024.
- **La cotizacion de patch cords de Anixter**, cuando OneDrive la
  descargue.
- **La pestana `Compatibilidad de Accesorios`** no incluye lo nuevo: su
  generador guarda con `openpyxl`, que borra los desplegables. Hay que
  rehacerlo por COM antes de regenerarla.

## La pestaña Clientes (2026-10-06)

Preventa pidió tener a mano los datos de cada cliente sin ir carpeta por
carpeta. Fabián decidió que vivan en el catálogo: la pestaña
`Regimen Fiscal Clientes` pasó a llamarse `Clientes` y se le agregaron
diez columnas (G a P). El detalle de qué trae cada una está en R3 de
[`reglas-negocio.md`](reglas-negocio.md). Los datos de los clientes no
se copian a este repositorio.

### Cómo se comprobó

- **Prueba sin guardar primero**, con el Autoguardado apagado y respaldo;
  después de la prueba, la fecha y el contenido del archivo seguían
  iguales.
- La verificación del script frena el guardado si: la pestaña no quedó
  con el nombre nuevo, cambió algún encabezado de A a F, **alguna de las
  49 filas de impuesto que ya estaban no quedó idéntica** (son las que lee
  `nueva-cotizacion`), la cantidad de filas no cuadra, cambió el número de
  productos o hay alguna celda con error.
- Releída después de guardar: 247 filas sin renglones vacíos en medio,
  0 celdas distintas de lo preparado, cédula y teléfono como texto, y
  las demás pestañas iguales al respaldo (LEEME cambió solo en su fila de
  la pestaña; `Guia de columnas`, en su sección y seis filas nuevas).
- `verificar-catalogo.py`: **el catálogo está sano**.

### Cómo se cruzaron los nombres

El mismo cliente aparece escrito de varias formas entre una cotización y
otra. Dos nombres se toman como el mismo cliente si tienen las mismas
palabras, o si uno contiene al otro con al menos dos palabras en común,
o si difieren en un error de dedo en palabras largas. Los cruces que
salieron mal en la primera pasada y quedaron corregidos: una
municipalidad que se cruzaba con otra cuyo nombre empieza igual, una
sigla de banco privado que coincidía con las iniciales de un banco
estatal ya cerrado, y la palabra "central", que es relleno en el nombre
oficial de una municipalidad pero no en el de un banco estatal.

### Un guardado que nunca llegó a la nube

Al correr el verificador sobre la pestaña nueva salieron **2 filas sin
clasificar y 15 avisos del chequeo 3**, cuando el 09-30 había quedado
sano. El catálogo de hoy era, celda por celda, el del 09-30 **antes** del
ajuste de clasificación de 11 filas: ese ajuste se guardó en esta PC
pero OneDrive no lo subió. El 10-02 el archivo se abrió en Excel Online
—que trabaja sobre la copia de la nube— y se guardó; cuando OneDrive
volvió a sincronizar, la versión de la nube reemplazó a la local, sin
copia en conflicto.

Se reaplicó el ajuste con el mismo script (solo toca una fila si todavía
tiene el valor viejo: las 11 lo tenían) y el verificador volvió a dar
sano. **Lo que cambia desde hoy:** después de cada guardado en el
catálogo se espera a que OneDrive termine de subirlo antes de dar el
trabajo por hecho. Quedó escrito en el skill `actualizar-catalogo`.


## Compatibilidad de accesorios rehecha, y cierre de pendientes (2026-10-12)

Pedido de Fabián: regenerar la pestaña `Compatibilidad de Accesorios`
**verificando que todo esté correcto**, y buscar en el documento de
origen los pares que no salieron de un PDF sino de cotizaciones
anteriores. Además: analizar las cotizaciones que quedaron sin cargar el
09-30, y aplicar sus decisiones sobre lo que estaba pendiente con
preventa.

### Lo que tenía la pestaña, y por qué no se podía regenerar tal cual

- **Los 10 pares "de cotización real"** (cámaras Paramont con soportes
  i-PRO y con una base de poste Hanwha) se buscaron en su matriz de
  origen. La versión InVid de esa cotización se armó **copiando la
  versión i-PRO del mismo proyecto y cambiando solo las cámaras**: en la
  versión i-PRO, esos soportes estaban debajo de una PTZ i-PRO y la base
  Hanwha debajo de una bullet i-PRO. Debajo de las Paramont quedaron de
  arrastre. Las fichas de las Paramont no los mencionan y la ficha de la
  base Hanwha nombra solo modelos Hanwha. Se sacaron los 10.
- **El emparejamiento "por categoría genérica"**, revisado contra el PDF
  de InVid: un soporte de techo que el PDF dice que es para *un* modelo
  se había aplicado a todas las PTZ de la marca; un soporte de pared
  "for Vision Series Dome" a una domo antiexplosión. Corrido sobre el
  catálogo de hoy, con Axis cargada, habría dado 832 pares por palabras
  sueltas como "dome". Se reemplazó por una lista corta de familias
  revisadas a mano contra el PDF (hoy, 2 soportes).
- **El script viejo no veía a Axis**: Axis nombra sus modelos ("AXIS
  Q6124-E") y no su número de parte, que es lo que buscaba.
- **Guardaba con openpyxl**, que borra los desplegables del catálogo.

### Cómo quedó

`generar_matriz_accesorios.py` (solo lee, deja un JSON) y
`escribir_matriz_accesorios.ps1` (escribe por COM). Un par entra solo si
el texto del fabricante nombra el modelo, y cada fila lleva en `Notas` la
frase que lo respalda. Qué lado es el accesorio lo decide la categoría
del catálogo. **1.247 pares, 445 equipos** (Hanwha 832, Axis 350, 2N 39,
Paramont 22, InVid 2, Vision 2).

### Cómo se comprobó

- Contra la pestaña vieja, par por par. De los 749 pares exactos viejos
  quedaron fuera 17, y se revisaron uno por uno: pares entre dos
  accesorios (una caja con su soporte de pared), o pares que estaban **al
  revés** (la tapa puesta como si fuera la cámara) y que ahora entran
  con el sentido correcto.
- Lectura a mano de la evidencia de una muestra: 45 pares de Axis, los
  39 de 2N, los 22 de Paramont, todos los de cables, inyectores, fuentes
  y monitores. Esa lectura destapó y corrigió cinco detalles: una cámara
  "Flush Mount Dome" tomada por accesorio por su nombre, las placas de
  dos intercomunicadores (versión normal y "Safety") cruzadas, piezas que
  el fabricante dice que ya vienen incluidas, una placa de domo
  registrada como cámara, y un modelo que se perdía en "M4317/M4318-PLVE".
- Chequeos automáticos: ningún par sin evidencia que nombre a uno de los
  dos, ningún accesorio que no lo sea, ninguna autorreferencia ni
  repetido.
- Escrita en prueba primero (archivo sin tocar), después de verdad:
  0 celdas distintas del JSON, las demás pestañas iguales al respaldo,
  los desplegables del catálogo intactos, verificador sano. Regenerada
  otra vez al final, con el catálogo de hoy: idéntica.

### Lo que había quedado sin cargar el 09-30

| Qué | Qué se hizo |
|---|---|
| Cotización de Anixter que estaba "solo en la nube" | No se podía abrir porque su ruta pasa de 260 caracteres. Leída con la ruta larga de Windows: **54 productos** (baterías, soportes de TV, monitores y patch cords), ninguno estaba en el catálogo. Cargados |
| 6 productos de Security Doctors "sin código" | Cuatro **tenían el código al final de la descripción**, no en un renglón `SKU:`. Se cargaron tres (un detector de haz y dos cables); el cuarto ya estaba, de otro proveedor. Un lector de huella sin código de pedido se cargó con su nombre de modelo y la nota de confirmar el código con el proveedor |
| Gabinete de piso sin marca ni código | Se cargó y se volvió a sacar: el verificador no admite equipo sin código. Sigue valiendo lo que dice `buscar-equipo`: los gabinetes no están en el catálogo |
| Cotización de Anixter con los precios corridos | Confirmado: de sus 10 productos, 5 tienen el precio de otro producto de la cotización anterior. Tres de esos ya están en el catálogo con precio de otro proveedor; los otros 2 **no tienen ningún precio confiable** y no se cargan |
| Un servidor Dell | La cotización no dice procesador, memoria ni disco: un precio sin configuración engaña. No se carga |

Se cargaron con el mismo script del 09-30 (prueba primero; frena si
cambia algún precio viejo, si una fila nueva queda sin precio de compra
o si un código no queda igual): **4.091 → 4.149 productos**, ningún
precio viejo cambió, el precio de compra de cada fila nueva es el de su
cotización.

### Decisiones de Fabián aplicadas

- **Reglas y descuentos medidos se aplican tal cual se midieron.** El
  estado `MEDIDO: FALTA CONFIRMAR` pasó a `MEDIDO` en las 9 filas, en el
  desplegable y en la `Guia de columnas`; los skills dicen de dónde salió
  el número en vez de pedir confirmación. Ningún precio cambió (la
  fórmula solo mira si el estado es `PENDIENTE`).
- **113 clientes sin régimen confirmado quedan en el 13% estándar.** La
  nota de cada uno dice qué se vio en su única cotización; en 14 iba
  exenta, y su nota lo avisa para preguntar.
- **Contabilidad:** se replica lo que hace el equipo con el IVA de línea.

### Una subida que se trabó 26 minutos

La carga se guardó a las 08:36 y OneDrive la dejó "subida pendiente": el
archivo había quedado en la caché de Office esperando, probablemente
porque alguien tenía el catálogo abierto en la nube. Reiniciar OneDrive
habría sido peligroso (el 10-06 eso hizo que la versión de la nube pisara
la local), así que se hizo lo que haría una persona: **abrir el archivo
en Excel y cerrarlo sin guardar**. Excel mostró la versión de la nube con
las filas nuevas y la subida se completó. Quedó como paso del skill
`actualizar-catalogo`.

### El verificador contaba una fila vacía

Al sacar el gabinete, Excel corrió la tabla y dejó la fila de abajo
vacía pero con su alto propio. El modo de solo lectura de openpyxl la
recorría, y el verificador la contaba como un producto sin código, sin
precio y sin proveedor. Ahora ignora las filas vacías **del final** (una
vacía en medio de la tabla sí se sigue marcando). Con eso: **el
catálogo está sano**; el chequeo 3 tiene 6 filas corregidas a mano a
propósito (la nueva es el detector de haz, que el clasificador manda a
"accesorio").

## La vista previa de montos (2026-10-28, regla R25)

Fabián pidió que, antes de crear nada, el asesor vea la tabla de montos y
la acepte o la rechace. La arma `armar-cotizacion/scripts/vista_previa_montos.py`
leyendo lo que Excel calculó en el borrador; no calcula nada por su cuenta.

### Cómo se comprobó

Contra dos matrices reales ya entregadas, armadas antes de que existiera
el script:

| Caso | Qué tiene | Resultado |
|---|---|---|
| Cámaras + OPEX GV (7 líneas de OPEX) | 4 líneas de equipo y la línea de instalación | Precios unitarios, subtotal, impuesto y total iguales al centavo a los que leyó `llenar_matriz.ps1` al crearla; K74 = subtotal; 0 errores; costo de OPEX igual a la suma a mano |
| Solo equipo | `OPEX GV` y `MATERIALES` en cero | Las dos pestañas vacías no aparecen; subtotal y total iguales a los registrados en el control |

Dos detalles que aparecieron al probarlo: la etiqueta `Total FOB` está en
la columna E en `Equipos` y en la D en las otras pestañas, y con
`python -I` se ignora `PYTHONIOENCODING`, así que el script fija UTF-8
en la salida (si no, las tildes de las descripciones salen rotas).

## La verificación de OneDrive (2026-10-28, regla R26)

Fabián pidió que siempre se valide que OneDrive subió lo que se escribió.
Lo hace `armar-cotizacion/scripts/verificar_onedrive.ps1`;
`exportar_pdf.ps1` y `registrar_control.ps1 -Guardar` lo corren solos al
terminar.

### Cómo se comprobó

| Caso | Resultado |
|---|---|
| Carpeta de una cotización real + los dos Excels de control | `TODO SINCRONIZADO: 4 archivos`, código 0 |
| Una carpeta fuera de OneDrive (`%TEMP%`) | `FUERA DE ONEDRIVE`, código 1 |
| Las 9 carpetas de cotizaciones reales del 27 y 28 de octubre | Todo en la nube, pero falla por 4 PDFs subidos desde otra PC con rutas de 260 a 269 caracteres, que esta PC no puede ni descargar |
| `exportar_pdf.ps1` a una carpeta de prueba en OneDrive | El PDF sube y el script termina con `TODO SINCRONIZADO` |
| `registrar_control.ps1` sobre una copia recién pegada | Se niega a escribir porque la copia todavía no había subido (estado 4) |
| `registrar_control.ps1 -Actualizar -Guardar` sobre esa copia ya subida | Guarda, y la verificación falla: la copia se quedó en estado 10 ("Sincronización pendiente" en el Explorador) aun después de abrirla y cerrarla. El script no la dio por buena |

Cuatro cosas que aparecieron:

- **Estado 1** es un archivo que está en la nube y no se descargó a esta
  PC (lo subió otra persona). Cuenta como subido.
- **Estado 10** es "Sincronización pendiente". Al principio el script no
  lo conocía; ahora también intenta destrabarlo y muestra el texto del
  Explorador.
- **Rutas largas:** el Explorador devuelve en nombre corto 8.3
  (`T5-000~2.PDF`) los archivos con rutas de más de 259 caracteres, y así
  se saltaban el aviso. Ahora la ruta se arma con el nombre real.
- **Prueba en estado 10:** la copia de prueba era un Excel de control
  copiado a otra biblioteca. Los Excels de control reales, guardados el
  mismo día con el mismo script, pasaron a estado 2 en menos de un minuto.

## La configuración del sistema (2026-10-29, regla R27)

La línea de configuración que Alessandro agregó a mano a 7 cotizaciones
Hilton se cargó en un borrador fuera de `CLIENTES`. Se usaron las mismas
celdas que va a escribir el skill: la #14 tal como la armó el plugin,
más 2 días × 2 personas y $5 de combustible.

| Qué se midió | Borrador del plugin | Matriz de Alessandro |
|---|---|---|
| Configuración (`G25` + `K25`) | $192 + $10 = $202 | $202 |
| Total de `OPEX GV` (costo) | $4.838,00 | $4.838,00 |
| SUBTOTAL / TOTAL | $11.095,61 / $12.538,04 | $11.095,61 / $12.538,04 |
| `K74` = SUBTOTAL, errores | sí, 0 | — |

`D14` se escribió como texto `=+'MANO DE OBRA '!G25+…` con
`llenar_matriz.ps1`, y Excel la tomó como fórmula. `D21` se reemplazó
con `reemplaza_formula`. La tabla de montos (`vista_previa_montos.py`)
muestra la línea en `OPEX GV` sin cambios en el script.

## Advertir antes de cambiar (2026-10-29, regla R28)

Preventa pidió que el plugin no toque lo que cambió una persona: tiene que
avisar y proponer una V2.

### `huella.py`, en una carpeta de prueba fuera de OneDrive

| Caso | Resultado |
|---|---|
| `anotar` una matriz y un PDF, y después `revisar` | `IGUAL` los dos y `TODO COMO LO DEJO EL PLUGIN`, código 0 |
| Al PDF se le agrega un byte | `CAMBIADO`, con la fecha en que lo dejó el plugin y la del cambio |
| A la matriz se le cambia el nombre | Antes salía como `NO ES DEL PLUGIN` + `FALTA`. Ahora la busca por su huella y dice `RENOMBRADO` |
| `registro-preventa.json` | Queda oculto |

### `registrar_control.ps1 -Actualizar`, en una copia del Excel de control

| Datos | Resultado |
|---|---|
| Sin `antes` | Se niega: *"-Actualizar exige el valor que se espera encontrar"* |
| `antes` distinto de lo que dice la celda | Se niega: *"J400 dice [$61 083,58] y se esperaba [$99,99]: alguien la cambio, no toco nada"* |
| `antes` igual a lo que dice la celda | Guarda |

El rollback del mismo día pasó a usar `antes` a mitad de camino: las
filas de la #11 de Preventa en adelante se devolvieron comprobando que
cada celda tuviera el monto esperado.

## IVA dentro del precio unitario (2026-10-29, regla R29)

La CCSS #2 se armó a mano con las fórmulas cambiadas. Para probar el
script, se le sacaron al JSON todas esas celdas (el IVA, el DAI, el costo
y el precio de `Equipos` y `OPEX GV`, y la exención). Después se corrió
`iva_en_precio.py` y se armó la matriz de nuevo, fuera de `CLIENTES`.

| Qué se midió | Matriz entregada | Rearmada con el script |
|---|---|---|
| QNV-C8083R, precio unitario | $513,81 | $513,81 |
| SUBTOTAL / IMPUESTO / TOTAL | $61.217,95 / $0 / $61.217,95 | igual |
| Errores, `K74` = SUBTOTAL | 0, sí | 0, sí |

La tabla de montos agrega una línea con el IVA que va dentro de los
precios: Equipos $7.038,21 y OPEX GV $4,56. También muestra la utilidad
real de `Equipos`, $9.745,21, porque la fila UTILIDAD dice $16.783,42. En
una matriz normal, la del borrador de la Hilton #14, esa línea no
aparece.

## Lista de precios de Hanwha de noviembre (2026-11-05)

Primera vez que se actualiza una lista entera sobre filas que ya existen.
Se probó en una copia del catálogo, después sobre el real sin guardar, y
después se guardó. El resumen de `preparar_lista_hanwha.py` se contrastó
con un script aparte, que comparó el respaldo, el catálogo final y la lista.

| Qué se midió | Antes | Después |
|---|---|---|
| Filas del catálogo | 12.425 | 12.417 |
| Filas de `Hanwha Vision America` | 1.381 | 1.373 |
| Precio igual / sube / baja | | 1.000 / 252 / 0 |
| Quitadas por EOL / nuevas | | 129 / 121 |
| Filas Hanwha en EOL | | 0 |
| Modelos vigentes de la lista que faltan | | 0 |
| Filas Hanwha con compra distinta de lista × 50% | | 0 |
| Filas de otros proveedores que cambiaron | | 0 (las 11.044, en las 28 columnas) |
| Otras pestañas | | solo cambian el conteo de `Proveedores` y `Compatibilidad de Accesorios` |
| Pares de `Compatibilidad de Accesorios` | 1.247 | 1.263 |
| Avisos de `verificar-catalogo.py` | 5 | 5 (los mismos, de la fila vacía) |

Lo que apareció al probar:

- **El catálogo agrega una nota propia a las filas de liquidación**
  (`Precio de stock limitado / liquidacion`). Al comparar contra la lista, las
  31 filas de `Limited Stock` parecían corregidas por una persona. Ahora se
  compara sin esa nota y se conserva.
- **Tres modelos nuevos con nombre o categoría engañosos:** los PVM nuevos
  vienen en `Monitors` y no en `PVM`, y `White Cover for TID-A800 Video
  Intercom` caía en Intercomunicador por la palabra "intercom". Se agregaron
  dos reglas a `taxonomia.py`. Simuladas sobre todo el catálogo, solo cambian lo
  que diría el clasificador en una fila, IMHD-27PVM, que no se tocó.
- **El estado 4 no siempre significa que falta subir.** El guardado de
  accesorios (10:39) siguió en "Sincronización pendiente" 25 minutos, aun
  después de abrir y cerrar el archivo dos veces. Pero la nube ya lo tenía: a
  las 11:03, SharePoint mostraba versión 73.0, la misma hora y el mismo tamaño,
  sin bloqueos, y el SHA-256 del archivo descargado era igual al del local. El
  indicador de esta PC era el que estaba atrasado. Ver "Formato y presentación"
  en `actualizar-catalogo`.

## Modo pliego (2026-11-05, regla R30)

Se probó con un estudio de mercado real, sin crear nada en `CLIENTES`.

| Qué se probó | Resultado |
|---|---|
| `resaltar_ficha.py texto` con los dos `.docx` | Están las 12 líneas de precio y las 16 del anexo. Apareció un error: el 72% del texto del anexo era XML, porque el patrón de `<w:t>` también agarraba `<w:tab>` y `<w:tc>`. Corregido y vuelto a correr |
| `buscar_catalogo.py 12v 9ah --sub bateria` | sigue funcionando como antes |
| `--regex --cat Camara --por-marca 2 --detalle 70`, 4×5 MP | 8 candidatos de 4 marcas: Hanwha, Axis, Milesight y Arecom Vision |
| `--marca avigilon` y una palabra con tilde | filtra la marca y no le importa la tilde |
| `--regex` con `\D` | la mayúscula del patrón no se pierde al normalizar |
| Elegir skill leyendo solo las descripciones, con 8 pedidos: 3 de pliego, 1 de equipo suelto y 4 de otros skills | 8 de 8 al skill esperado. Es una simulación: falta probarlo con el plugin instalado |

Lo que mostró el caso: comparar todas las marcas cambió el resultado. En 2×5 MP,
la Hanwha daba 15 fps y una Axis 30. En PTZ de 8 MP, la Hanwha no traía
limpiaparabrisas y una Milesight sí. Todo salió de las descripciones del catálogo:
falta comparar contra las fichas.

---

## Oferta dividida por sistema (R31) y más líneas en `OPEX GV` (2026-11-05)

Se probó en `%TEMP%`, sin tocar `CLIENTES` ni los Excels de control. Las dos
llaves del JSON son opcionales: sin ellas, `llenar_matriz.ps1` no entra a ese código.

| Prueba | Resultado |
|---|---|
| Rearmar desde el machote una cotización real de 18 líneas y 4 títulos, con `oferta_por_sistema` y `opex_filas_extra`, y compararla celda por celda con la matriz de títulos hechos a mano | 10.516 celdas con valor y 4 diferencias, todas en `COTIZACION (Financ)` oculta, que ahora también lleva los títulos. Las pestañas visibles quedan iguales |
| Una cotización normal, sin las llaves, contra su borrador de antes del cambio | 10.458 celdas, 0 diferencias. `vista_previa_montos.py` no muestra títulos |
| Vista previa y PDF con títulos | Los cuatro títulos en la tabla de montos y en el PDF, con los totales juntos |
| Financiada con títulos (`exportar_pdf.ps1 -Financiada`) | Títulos visibles, 2 páginas |
| Con `iva_en_precio.py` y 3 filas extra | Las fórmulas del IVA llegan a la última línea de `OPEX GV`, el IVA dentro de los precios es igual al impuesto de la versión sin esa opción, K74 igual al subtotal y 0 errores |

Lo que destapó la prueba de la financiada: `exportar_pdf.ps1 -Financiada` fallaba
en **cualquier** cotización financiada, con o sin títulos. Buscaba una fila que
dijera `TOTAL`, y en esa pestaña dice `TOTAL MENSUAL`. Se corrigió y se probó
también sin títulos.

---

## Arrendamiento (R32), 2026-11-09

Se probó en `%TEMP%`, sin tocar `CLIENTES` ni los Excels de control.

| Prueba | Resultado |
|---|---|
| `arrendamiento.ps1` solo, sobre una matriz real ya armada, a 4, 8 y 2 años | Las cuotas dan igual que la fórmula financiera calculada aparte (por ejemplo, 4 años al 11%: misma cuota y mismo costo financiero al centavo), y las tres tablas de amortización cierran en saldo cero |
| Correrlo dos veces sobre la misma matriz | Se niega: "esta matriz ya tiene arrendamiento" |
| Plazo de 10 años | Se niega: son 120 cuotas y la tabla del PTMO llega a 100 |
| `-Monto total`, un plazo, sin fecha | Toma el TOTAL y pone como primer pago el primer día del mes siguiente |
| La llave `arrendamiento` en el JSON de `llenar_matriz.ps1` | Mismas cuotas que los cuadros hechos a mano en la cotización real; mismos vínculos externos y nombres que el machote, nada nuevo; el PTMO del machote sigue oculto si no lleva financiamiento por línea |
| Una cotización normal, sin la llave | Contra su borrador de antes del cambio solo difieren las fechas del día (`TODAY`) |
| `vista_previa_montos.py` | Muestra la tabla de cuotas solo cuando la matriz tiene arrendamiento |

Lo que mostró el caso: copiar las pestañas de arrendamiento del archivo que mandó
preventa trae más de cien nombres con vínculos a archivos de otras personas, y Excel
se cayó al intentar limpiarlos. Por eso el script arma los cuadros desde cero.

Desde la consola, `-Plazos 4,8,2` llegaba como el número 482 y después como texto;
el script ahora separa la lista y la convierte a enteros.

---

## Comparar especificaciones con porcentaje (R33), 2026-11-17

Caso real: un pliego municipal de 45 páginas escaneadas, 15 líneas, en modo
`marca+cercanos` con Hanwha. Sin crear nada en `CLIENTES` ni en el repo: los
datos del caso quedaron en la carpeta temporal de la sesión.

| Prueba | Resultado |
|---|---|
| `paginas_a_imagen.py` con el PDF escaneado | 45 imágenes recortadas al contenido, legibles con el zoom por defecto. Avisa "Ninguna trae texto". Con `--paginas 1-2,45`, solo esas tres |
| `puntaje_match.py` contra el cálculo hecho a mano el mismo día | 58 pares modelo-línea, **0 diferencias** en porcentaje, techo, código y precio. Todos encontraron su fila del catálogo |
| Modelo con nombre largo ("AXIS S1296 Rack 192 TB (02543-001)") | Encuentra la fila por el código entre paréntesis. Un software con dos licencias en el nombre tomaba la equivocada: por eso la verificación lleva `codigo` |
| Modo `marca` con Axis, y `cercanos` con 2 por línea | Las líneas sin candidato de esa marca salen como "No hay candidato verificado"; en `cercanos`, dos filas por línea |
| `--modo marca` sin `--marca` | Se niega |
| Una verificación con un requisito de menos, un estado "cumple" y un modelo repetido | No calcula y lista los tres errores |
| Un modelo de una marca excluida por el pliego (Hikvision por NDAA) | Avisa y no lo pone en las tablas |
| Activación leyendo solo las descripciones | Falta: probar con el plugin instalado |

Lo que mostró el caso: verificar contra las fichas cambió varias conclusiones del
catálogo. Una cámara de placas que el catálogo anunciaba con IR de 590 ft tiene 50
m según su ficha. Cuatro modelos que seguían en el catálogo están descontinuados.
Y el lector de placas de Hanwha no lista a Costa Rica entre sus países.

## Proveedor nuevo en la pestaña `Proveedores` (`agregar_proveedor.ps1`), 2026-11-24

Caso real: la cotización de Interconnect (9 líneas Cisco Meraki, costo de una
cotización real) se cargó con `cargar_portales.ps1` en las filas 12429-12437, y
el proveedor, que no estaba ni en el catálogo ni en la base de proveedores, se
agregó en la fila 74 de `TablaProveedores`. Ese día el script todavía estaba en
la carpeta temporal de la sesión; después se pasó al skill y se probó desde ahí
sobre una copia del catálogo ya cargado.

| Prueba | Resultado |
|---|---|
| Real, sin `-Guardar` y después con `-Guardar` | Fila 74, `Productos en el catálogo` = 9 (la fórmula de la tabla), OneDrive en estado 2 |
| Un proveedor que ya existe (Interconnect) | Se niega, no agrega nada |
| Una llave mal escrita en el JSON (`Telfono`) | Se niega y la nombra |
| `Importado` que no es SI, NO ni SIN DATO | Se niega |
| Proveedor sin productos en el catálogo, sin `-Guardar` | Fila 75, cuenta 0 y avisa; la fecha del archivo no cambia |
| El mismo, con `-Guardar`, y otra vez | Guarda; la segunda corrida se niega porque ya existe |
| `verificar-catalogo.py` antes y después | Igual (las 5 observaciones de siempre) |


## PDF sencillo de `comparar-especificaciones` (`pdf_sencillo.py`), 2026-11-24

Caso real: el pliego de un grabador de 96 TB (copiado de la ficha de Avigilon).
Se le armó a preventa un PDF de 2 páginas a mano, y Fabián pidió que el skill
saliera siempre con ese formato. Sin datos del caso en el repo: las pruebas
quedaron en la carpeta temporal de la sesión.

| Prueba | Resultado |
|---|---|
| `pdf` con el contenido del caso real, escrito a mano | 2 páginas, igual al PDF aprobado: recuadro de respuesta, 15 filas en SÍ, la comparación con Hanwha y Axis (NO en rojo, NO SE SABE en gris, un SÍ de Axis que no se esconde), 5 puntos y glosario |
| Pliego inventado de 2 líneas: `puntaje_match.py --sin-catalogo` y después `borrador` | `resultado.json` trae `items`, `elegido` y `puesto`; el borrador arma una sección por línea, la comparación con los otros 2 y deja 7 PENDIENTE |
| `pdf` con los PENDIENTE sin escribir | Se niega y dice dónde está cada uno |
| Un estado "cumple" y una fila de comparación con una celda de menos | Se niega y nombra las dos filas |
| Una línea sin modelo de la marca pedida (modo `marca+cercanos`) | Toma el más cercano de otra marca y el PENDIENTE pide decirlo |
| Textos con ≥, ≤, × y un "< 13 W" suelto | Se ven bien (Arial) y el < no rompe el PDF |
| Con varias líneas | Sale primero el resumen por línea (verde 100 %, amarillo desde 70 %, rojo abajo) y los encabezados se repiten al cambiar de página |
| `comparacion` como lista de 2 tablas (Hanwha/Axis, y NVR5 contra NVR6 con la ficha de agosto 2025) | 3 páginas, secciones numeradas seguidas; el caso con una sola tabla sigue igual |

Lo que cambió la conclusión: Fabián pidió validar contra la página del NVR6. Su ficha (agosto 2025) no cumple 3 puntos (Platinum, hasta 35 °C, sin LOT9 ni EAC), y la de 1275 Mbps era la del NVR6 FIPS; el comercial graba a 1500. Después preguntó si se omitía alguna especificación: al recorrer el pliego renglón por renglón faltaban 8 (Windows, 4 USB, conectores SFP incluidos, fuente en caliente, reproducir sin bajar la grabación, rieles, instalación y cantidad). Quedó en 23 filas (NVR5: 21 SÍ, 1 NO por los SFP que se venden aparte, 1 NO SE SABE por los USB) y 6 puntos para tener en cuenta; los USB no se pudieron confirmar en ningún manual. El SKILL.md ahora pide recorrer el pliego renglón por renglón antes de armar el PDF.

Lo que se encontró: `reportlab` instalado con `--user` no lo ve `python -I`, que
es como corren los scripts del plugin. Hubo que instalarlo sin `--user`.
