# Preventa

Área de preventa de Grupo Visión (Costa Rica) dentro del repo
[Plugins Grupo Visión](../README.md).

## Qué es esto

El equipo de preventa arma cotizaciones de sistemas de seguridad/cámaras
de forma manual, en Excel. El plugin de Claude Code `preventa`
(`plugin-preventa/`) automatiza partes de ese flujo: verificar qué
accesos hay listos, armar cotizaciones, redactar seguimientos por correo,
generar el PDF para el cliente, comparar equipos contra un pliego y (más
adelante) sincronizar con Bitrix24.

Ver [`docs/notas-proceso.md`](docs/notas-proceso.md) para el detalle
completo del proceso de negocio, y [`plugin-preventa/README.md`](plugin-preventa/README.md)
para el detalle de cada skill y la instalación (con o sin GitHub).

## Estructura

```
plugin-preventa/                  → el plugin en sí (skills, machote, .mcp.json)
docs/reglas-negocio.md            → las reglas de negocio, con un índice al principio
docs/pendientes-comercial.md      → lo que falta que conteste preventa o contabilidad
docs/pruebas-validacion.md        → pruebas, casos patrón, mediciones y bitácora
docs/notas-proceso.md             → contexto del proceso de negocio
scripts/                          → verificador del catálogo, mediciones y línea base
```

El sandbox de pruebas (`sandbox-pruebas/`) está en la raíz del repo: dentro
de esta carpeta sus rutas pasarían el límite de 260 caracteres de Windows.

Si es la primera vez que ves esto, empezá por
[`plugin-preventa/README.md`](plugin-preventa/README.md): qué hace cada
skill, cómo se instala y cómo se arma la primera cotización.

## Importante

- Nunca se sube información real de clientes, precios ni credenciales (ver
  `.gitignore` en la raíz).
- Todo el contenido del plugin está en español.
