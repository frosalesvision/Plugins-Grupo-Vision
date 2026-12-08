---
name: reportes-en-dolares
description: Pasa a dólares reportes contables que vienen en colones (cuentas por cobrar, cuentas por pagar, antigüedad de saldos y otros reportes del sistema exportados a Excel) con el tipo de cambio de VENTA de referencia del BCCR. Deja un Excel nuevo con la hoja en dólares primero (mismo formato y logo, cada monto es una fórmula colones / tipo de cambio) y la hoja original en colones intacta. Usar cuando contabilidad pide "pasá este reporte a dólares", "el reporte de CxC / CxP en dólares", "convertí a dólares con el tipo de cambio del Banco Central", "los reportes del mes en US$".
---

# Reportes en dólares (tipo de cambio de venta del BCCR)

Quien lo usa es de contabilidad: hablarle en términos contables, sin
tecnicismos. Se usa todos los meses con los reportes del cierre. Los montos
los calcula **solo** el script; nunca calcular, redondear ni "corregir"
cifras a mano en la conversación.

## Reglas que no se rompen

- **El reporte en colones no se modifica nunca.** El script crea un archivo
  nuevo `<nombre>_USD.xlsx` al lado del reporte (o en la carpeta que digan).
- **Nada se pisa**: si el archivo ya existe, crea `_V2`, `_V3`.
- **Los datos no salen de la computadora** ni se copian al repo del plugin.
  Lo único que se consulta en internet es el tipo de cambio.
- **Siempre el tipo de cambio de VENTA** de referencia del BCCR (lo pidió
  contabilidad). El de compra no se usa.
- **Primero vista previa, después el archivo** (mismo flujo que los demás
  skills): mostrar el resumen, esperar el "sí" y recién ahí generar.

## Paso 1. Reunir los reportes

Pedir el o los reportes en colones, tal como salen del sistema en Excel
(`.xlsx`; si viene en `.xls`, que lo abran y lo guarden como Libro de Excel).
Pueden ser varios a la vez (CxC y CxP del mes). Preguntar si los quieren en
otra carpeta; si no, quedan al lado de cada reporte.

**Qué tipo de cambio:** por defecto el de **hoy** (el "actual" del BCCR). Si
el reporte tiene fecha de corte (por ejemplo el 30/11) y no es hoy, la vista
previa lo avisa: preguntar si lo quieren con el de hoy o con el del día del
corte (`--fecha corte`). No decidirlo por ellos.

## Paso 2. Vista previa

Desde la carpeta del skill:

```
python -I scripts/convertir_a_dolares.py "<reporte CxC.xlsx>" "<reporte CxP.xlsx>" --vista-previa
```

Con el tipo de cambio del día del corte: agregar `--fecha corte`. De otro día:
`--fecha AAAA-MM-DD`.

Mostrarle a la persona, en una tabla corta:
- el tipo de cambio: cuánto, de qué día y de dónde salió;
- por reporte: las columnas que pasan a dólares con su encabezado y la última
  cifra (casi siempre el total) en colones y en dólares, tal como las da el
  script;
- las columnas que se dejan igual y por qué (días, porcentajes, números de
  documento...);
- los avisos (fecha de corte distinta del tipo de cambio, documentos que
  parecen estar ya en dólares, fecha de corte no encontrada).

Preguntar si se genera. No generar nada sin el "sí".

## Paso 3. Generar

El mismo comando sin `--vista-previa` (y con `--salida "<carpeta>"` si la
pidieron). Si en la vista previa el tipo de cambio salió de internet, para
que el archivo use **exactamente** el mismo número, pasarlo con `--tc <valor>
--fecha <AAAA-MM-DD>` (el BCCR podría publicar otro mientras tanto).

Decir dónde quedó cada archivo y explicar en una frase:
- la **primera hoja** es la de dólares (mismo diseño, el título dice "(US$)"
  y arriba dice "T.C. venta BCCR dd/mm/aaaa:" con el tipo de cambio);
- la **segunda hoja** es el reporte en colones, igual que el original;
- cada monto en dólares es una fórmula que lleva al monto en colones: si
  quieren otro tipo de cambio, se cambia esa celda y todo se recalcula;
- Excel calcula al abrir el archivo; si al cerrarlo pregunta si guardar los
  cambios, es por eso (puede decir que sí).

## Paso 4. Si sale un error o un aviso

- **"No pude obtener el tipo de cambio"**: el servicio de Hacienda no
  respondió (pasa sobre todo con fechas pasadas). Pedirle a la persona el
  tipo de cambio de venta de ese día de la página del BCCR
  (https://gee.bccr.fi.cr/indicadoreseconomicos/Cuadros/frmVerCatCuadro.aspx?idioma=1&CodCuadro=%20400)
  o, si ella está de acuerdo, abrir esa página en el navegador y leerlo
  mostrándole de dónde sale. Correr con `--tc <valor> --fecha <AAAA-MM-DD>`.
- **"Ya tiene una hoja en dólares"**: le dieron el archivo que ya se generó;
  pedir el reporte original en colones.
- **"Varias hojas"**: preguntar cuál es el reporte y pasar `--hoja "<nombre>"`.
- **"No encontré la fila de encabezados" o "no encontré montos"**: preguntar
  en qué fila están los títulos de las columnas y pasar `--fila-encabezado N`.
- **Una columna que no debía convertirse (o al revés)**: `--excluir K,M` la
  deja igual; `--solo J,K` convierte solo esas. Confirmarlo con la persona.
- **"Documentos marcados como dólares"**: el reporte mezcla monedas; preguntar
  si esos montos están en colones antes de generar (si ya estuvieran en
  dólares, se dividirían otra vez).

## Qué hay detrás (por si preguntan)

- `scripts/tipo_cambio.py`: trae el tipo de cambio de referencia del BCCR
  desde la API pública del Ministerio de Hacienda (el mismo que usa la
  factura electrónica). No pide registro ni datos de nadie.
- `scripts/convertir_a_dolares.py`: busca la tabla (la fila de encabezados con
  montos debajo), la fecha de corte ("Fecha de corte") y las columnas de
  montos; copia la hoja con su formato, logo, filas fijas y títulos de
  impresión; pone el tipo de cambio debajo de la fecha de corte y cambia cada
  monto por la fórmula. Formato de los montos: `$` con dos decimales,
  negativos entre paréntesis si el reporte los mostraba así.
- Validado con los reportes de CxC y CxP de noviembre 2026 que se habían
  pasado a mano: mismas celdas convertidas, mismas fórmulas y mismos valores
  (Excel los recalculó sin errores).
- Pruebas: `python scripts/pruebas/test_dolares.py` (reportes inventados).
