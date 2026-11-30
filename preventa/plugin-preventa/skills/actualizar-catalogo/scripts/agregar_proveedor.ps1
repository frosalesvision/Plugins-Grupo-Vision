# Agrega un proveedor nuevo a la pestana Proveedores del catalogo (tabla
# TablaProveedores), por Excel (COM). Se usa al cargar productos de un
# proveedor que todavia no tiene fila ahi (actualizar-catalogo, seccion
# "Las pestanas Descuentos por proveedor y Proveedores").
#
#   powershell -NoProfile -ExecutionPolicy Bypass -File agregar_proveedor.ps1 -Ruta "<catalogo.xlsx>" -Datos "<proveedor.json>" [-Guardar]
#
# Sin -Guardar es una prueba: escribe, verifica y cierra sin guardar.
#
# <proveedor.json> (UTF-8), una sola fila. Las llaves son las 12 columnas de
# texto de la tabla; "Productos en el catalogo" es formula y la pone la tabla:
#   { "Proveedor": "...",      <- igual que en la columna Proveedor del catalogo
#     "NombreBase": "...",     <- como figura en la base de proveedores, o "No esta en la base de proveedores"
#     "QueVende": "...", "Vendedor": "...", "Telefono": "...", "Correo": "...",
#     "Importado": "SI|NO|SIN DATO", "Donde": "...", "Web": "...",
#     "Precios": "...",        <- donde estan sus precios y cotizaciones
#     "Fuente": "...",         <- de donde sale este dato
#     "Notas": "..." }
# El JSON lleva contactos de personas: va en una carpeta de trabajo, nunca en el repo.
#
# Reglas de seguridad (las mismas de cargar_portales.ps1): OneDrive corriendo y
# el archivo sincronizado antes de escribir, respaldo siempre, Autoguardado
# apagado, se niega si el proveedor ya existe o si la tabla cambio de forma,
# y despues de guardar espera a que OneDrive lo suba. Nunca reiniciar OneDrive.
param(
    [Parameter(Mandatory = $true)][string]$Ruta,
    [Parameter(Mandatory = $true)][string]$Datos,
    [switch]$Guardar
)
$ErrorActionPreference = "Stop"
function Poner($celda, $valor) { [void][System.__ComObject].InvokeMember("Value2", [System.Reflection.BindingFlags]::SetProperty, $null, $celda, @(, $valor)) }
function EstadoNube($ruta) {
    $sh = New-Object -ComObject Shell.Application
    $it = $sh.Namespace((Split-Path -Parent $ruta)).ParseName((Split-Path -Leaf $ruta))
    return $it.ExtendedProperty("System.StorageProviderState")
}

$D = Get-Content -LiteralPath $Datos -Raw -Encoding UTF8 | ConvertFrom-Json
$llaves = @("Proveedor", "NombreBase", "QueVende", "Vendedor", "Telefono", "Correo", "Importado", "Donde", "Web", "Precios", "Fuente", "Notas")
$sobran = @($D.PSObject.Properties.Name | Where-Object { $llaves -notcontains $_ })
if ($sobran.Count -gt 0) { throw ("llaves que no conozco en el JSON: {0}" -f ($sobran -join ", ")) }
if (-not $D.Proveedor -or "$($D.Proveedor)".Trim() -eq "") { throw "falta Proveedor" }
$imp = "$($D.Importado)".Trim()
if (@("SI", "NO", "SIN DATO", "") -notcontains $imp) { throw ("Importado tiene que ser SI, NO o SIN DATO, no '{0}'" -f $imp) }

$enOneDrive = $Ruta -like "*OneDrive*"
if ($enOneDrive) {
    if (-not (Get-Process OneDrive -ErrorAction SilentlyContinue)) { throw "OneDrive no esta corriendo: no escribo" }
    $st = EstadoNube $Ruta
    if ($st -ne 2) { throw ("el catalogo no esta sincronizado (estado {0}): no escribo" -f $st) }
    Write-Output "OneDrive corriendo y catalogo sincronizado"
}
$bak = Join-Path $env:TEMP ("catalogo_antes_proveedor_{0}.xlsx" -f (Get-Date -Format "yyyyMMdd_HHmmss"))
Copy-Item -LiteralPath $Ruta $bak
Write-Output ("respaldo: {0}" -f $bak)
$mtime0 = (Get-Item -LiteralPath $Ruta).LastWriteTimeUtc

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false; $excel.DisplayAlerts = $false
try {
    $wb = $excel.Workbooks.Open($Ruta)
    $auto = $null; try { $auto = $wb.AutoSaveOn } catch { }
    if ($auto -eq $true) {
        [void][System.__ComObject].InvokeMember("AutoSaveOn", [System.Reflection.BindingFlags]::SetProperty, $null, $wb, @($false))
        if ($wb.AutoSaveOn -ne $false) { throw "no pude apagar el Autoguardado: no sigo" }
        Write-Output "Autoguardado apagado para esta corrida"
    }
    $h = $wb.Worksheets.Item("Proveedores")
    $lo = $h.ListObjects.Item("TablaProveedores")
    $encab = @(); foreach ($c in $lo.ListColumns) { $encab += $c.Name }
    # "Productos en el catalogo" lleva tilde: va como [char] para no depender de la codificacion del .ps1
    if ($encab.Count -ne 13 -or $encab[0] -ne "Proveedor" -or $encab[10] -ne "Productos en el cat$([char]0xE1)logo") { throw ("la pestana Proveedores cambio de forma: {0}" -f ($encab -join " | ")) }
    foreach ($v in $lo.ListColumns.Item(1).DataBodyRange.Value2) { if ("$v".Trim() -ieq "$($D.Proveedor)".Trim()) { throw ("ya existe el proveedor {0}: no se agrega otra fila" -f $D.Proveedor) } }
    $n0 = $lo.ListRows.Count
    $fila = $lo.ListRows.Add()
    $r = $fila.Range.Row
    $vals = @($D.Proveedor, $D.NombreBase, $D.QueVende, $D.Vendedor, $D.Telefono, $D.Correo, $imp, $D.Donde, $D.Web, $D.Precios, $null, $D.Fuente, $D.Notas)
    for ($i = 0; $i -lt 13; $i++) {
        if ($i -eq 10) { continue }   # K = formula de la tabla
        $v = $vals[$i]; if ($v -ne $null -and "$v".Trim() -eq "") { $v = $null }
        Poner ($h.Cells.Item($r, $i + 1)) $v
    }
    $excel.CalculateFull()
    $f = [string]$h.Cells.Item($r, 11).Formula
    $cnt = $h.Cells.Item($r, 11).Value2
    Write-Output ("fila {0}: {1} | Productos en el catalogo: {2} ({3})" -f $r, $h.Cells.Item($r, 1).Value2, $cnt, $f)
    $mal = @()
    if ($lo.ListRows.Count -ne $n0 + 1) { $mal += "la tabla no crecio exactamente una fila" }
    if ($f -notlike "=COUNTIF(TablaCatalogo*") { $mal += "la formula de Productos en el catalogo no se copio" }
    if (-not ($cnt -is [double])) { $mal += "Productos en el catalogo no dio un numero" }
    if ($mal.Count -gt 0) { foreach ($x in $mal) { Write-Output ("  MAL: " + $x) }; throw "quedo algo mal, NO se guarda" }
    if ($cnt -eq 0) { Write-Output "AVISO: el catalogo no tiene productos con ese proveedor (revisar que se escriba igual)" }
    if ($Guardar) { $wb.Save(); Write-Output "GUARDADO" } else { Write-Output "prueba: no se guarda" }
    $wb.Close($false)
}
finally {
    $excel.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
if (-not $Guardar) {
    if ((Get-Item -LiteralPath $Ruta).LastWriteTimeUtc -ne $mtime0) { Write-Output "AVISO: la prueba cambio la fecha del archivo" } else { Write-Output "la prueba no toco el archivo" }
}
if ($Guardar -and $enOneDrive) {
    for ($s = 0; $s -lt 24; $s++) { Start-Sleep -Seconds 5; $st = EstadoNube $Ruta; if ($st -eq 2) { break } }
    Write-Output ("OneDrive: estado {0} ({1})" -f $st, $(if ($st -eq 2) { "subido" } else { "todavia subiendo: abrir y cerrar el catalogo en Excel, nunca reiniciar OneDrive" }))
}
