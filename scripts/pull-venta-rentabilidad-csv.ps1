<#
Arma/actualiza el dataset de la Pizarra de Rentabilidad a partir de un archivo
"Detallado de venta extendido" exportado manualmente desde Gescom (CSV con ;
como separador, codificacion Windows-1252), en vez de consultar la API en
vivo. Se uso porque la API (ventas/api/v2/get) mostro ser poco confiable en
consultas anchas: omitia ventas reales de forma inconsistente entre corridas
(confirmado con casos concretos). El export de Gescom es la fuente de verdad.

Reglas de negocio:
  - excluye SOLO los vendedores 1176 y 43: se confirmo contra la tabla
    dinamica nativa de Gescom (sin filtro de vendedor) que estos dos
    codigos se usan para renglones sin proveedor real (ej. articulo
    "DESCUENTO", ajustes) -- ningun renglon de 1176/43 tiene proveedor
    asignado, asi que excluirlos no afecta ninguna venta real.
  - a diferencia de los reportes agrupados por vendedor (Cobertura
    General, Potenciales, Seguimiento Di Giorno), ACA NO se excluyen los
    vendedores 16 y 37: se confirmo con un caso concreto (LCB) que casi
    toda su venta de septiembre estaba atribuida al vendedor "16"
    (deposito/logistica) y es venta real con proveedor asignado -- la
    tabla dinamica nativa de Gescom si la cuenta.
  - excluye items con PrecioCosto=1 (servicios/transporte) y las lineas
    "Productos varios" con PrecioCosto=0 (tampoco son mercaderia)
  - el mes de una fila lo define FechaComprobante (fecha de factura) -- ya
    NO se exige que coincida con FechaEntrega. Se probo esa igualdad antes
    (a pedido de la usuaria) pero se confirmo con su propia tabla dinamica
    de Gescom (filtro FechaEntrega en "Todas") que descartaba ventas reales
    cuya entrega se registra unos dias despues de la factura -- un caso
    concreto (LCB) mostro solo 1/7 parte de la venta real por esta razon
  - ImporteNetoItem ya viene con el signo correcto en el archivo (negativo
    para devoluciones/notas de credito, no hay que invertirlo)
  - items sin proveedor asignado: se agrupan en "_SIN_PROVEEDOR_" (no se excluyen)
  - CMV = PrecioCosto tal cual viene (en este archivo es el costo total de
    la linea, no hay que multiplicarlo por CantBase) EXCEPTO para los
    proveedores de $PROVEEDORES_PESABLES_POR_GRAMO (RIOSMA, LINEA DORADA S.A):
    ahi los articulos son pesables, PrecioCosto viene por GRAMO pero
    escalado por CantBase (no es el costo total de la linea ni un puro
    costo por gramo) -- para esos proveedores, con PesoKgReal<>0:
      CMV = (PrecioCosto / CantBase) x PesoKgReal x 1000
    (verificado fila por fila: con esta formula el margen de RIOSMA da ~14%
    de forma consistente y el de LINEA DORADA (quesos) pasa de ~100% -- CMV
    casi cero, mismo bug -- a ~12%; otros proveedores tambien completan
    PesoKg/PesoKgReal para logistica (ej. ILOLAY con leche por litro) pero
    ahi PrecioCosto SI es el costo total ya calculado, por eso el ajuste NO
    se generaliza a todos, solo a los que se confirmen caso por caso)
  - descuentos = valorDescuento, solo para filas de tipo "Venta" (no devoluciones)
  - agrupa por proveedor y por proveedor+familia
  - el mes que arma queda determinado por el mes de las fechas del archivo
    (si el archivo mezclara mas de un mes, se separan automaticamente)

Uso:
  powershell -File pull-venta-rentabilidad-csv.ps1 -CsvPath "C:\...\venta 4092026.csv"
#>
param(
    [Parameter(Mandatory=$true)][string]$CsvPath,
    [string]$DocsDir = (Join-Path $PSScriptRoot "../docs/rentabilidad"),
    [string]$OutPath = (Join-Path $DocsDir "data.json"),
    [string]$TemplatePath = (Join-Path $PSScriptRoot "venta-rentabilidad-template.html"),
    [switch]$SobrescribirMesesCerrados
)
$ErrorActionPreference = "Stop"
function Write-Log($m) { Write-Host "$(Get-Date -Format 'HH:mm:ss')  $m" }
function ToNum($s) { if ([string]::IsNullOrWhiteSpace($s)) { return 0.0 }; return [double]($s -replace ',', '.') }
$FORMATOS_FECHA = @("d/M/yyyy","yyyy-MM-dd","dd-MM-yyyy","d-M-yyyy","M/d/yyyy")
function ToFecha($s) {
    # Gescom (o Excel al re-guardar el CSV) no siempre usa el mismo formato de
    # fecha en todas las columnas del mismo archivo -- FechaComprobante puede
    # venir "yyyy-MM-dd" mientras FechaEntrega viene "dd-MM-yyyy" en la misma
    # fila. Se prueban varios formatos conocidos en vez de asumir uno solo.
    $fecha = [datetime]::MinValue
    foreach ($fmt in $FORMATOS_FECHA) {
        if ([datetime]::TryParseExact($s, $fmt, [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::None, [ref]$fecha)) {
            return $fecha
        }
    }
    throw "No se pudo interpretar la fecha '$s' con ninguno de los formatos conocidos ($($FORMATOS_FECHA -join ', '))."
}
function Read-AllLinesCompartido($path, $encoding) {
    # el CSV puede estar abierto en Excel u otro proceso al mismo tiempo -- se
    # abre con acceso compartido de lectura/escritura en vez de exclusivo
    $fs = [System.IO.File]::Open($path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
    try {
        $sr = New-Object System.IO.StreamReader($fs, $encoding)
        $lineas = New-Object System.Collections.Generic.List[string]
        while (-not $sr.EndOfStream) { $lineas.Add($sr.ReadLine()) }
        return $lineas
    } finally {
        $fs.Dispose()
    }
}

$EXCLUDED_VENDEDOR = @("1176","43")

# Proveedores cuyos articulos son pesables y vienen con el mismo problema que
# RIOSMA: PrecioCosto viene por GRAMO pero escalado por CantBase (no es el
# costo total de la linea) -- confirmado con LINEA DORADA (quesos, el mismo
# patron que RIOSMA) el 22/09: sin este ajuste el margen daba ~100% (CMV casi
# cero), con el ajuste da ~12%, en linea con el resto de los proveedores.
$PROVEEDORES_PESABLES_POR_GRAMO = @("RIOSMA","LINEA DORADA S.A")

Write-Log "Leyendo $CsvPath ..."
$enc = [System.Text.Encoding]::GetEncoding(1252)
$lines = Read-AllLinesCompartido $CsvPath $enc
$header = $lines[0] -split ';'
$col = @{}
for ($i = 0; $i -lt $header.Count; $i++) { $col[$header[$i]] = $i }
foreach ($req in @("FechaComprobante","FechaEntrega","ImporteNetoItem","ImporteItem","CodVendedor","PrecioCosto","CantBase","Descuento","valorDescuento","Proveedor","Familia","TipoDeVenta","NumeroVenta","PesoKgReal","Articulo")) {
    if (-not $col.ContainsKey($req)) { throw "El CSV no tiene la columna esperada '$req'. Encabezado: $($header -join ', ')" }
}
Write-Log "Filas de datos: $($lines.Count - 1)"

# --- agregacion por mes (por si el archivo mezcla mas de un mes) ---
$porMes = @{}
$totalFilas = 0
$totalCalifican = 0
$catArticulos = @{}
$productosVariosExcluidos = 0
$productosVariosNeto = 0.0
for ($i = 1; $i -lt $lines.Count; $i++) {
    $f = $lines[$i] -split ';'
    $totalFilas++
    if ($f.Count -ne $header.Count) {
        Write-Log "Aviso: fila $i tiene $($f.Count) campos (se esperaban $($header.Count)), se omite por formato invalido."
        continue
    }
    if ($EXCLUDED_VENDEDOR -contains $f[$col['CodVendedor']]) { continue }
    $precioCosto = ToNum $f[$col['PrecioCosto']]
    if ($precioCosto -eq 1.0) { continue }
    # "Productos varios" con costo 0 es una linea que no es mercaderia (igual que
    # los servicios con costo 1): inflaba el margen (100%) -- se excluye tambien
    # su nota de credito para que no queden descompensadas.
    if ($precioCosto -eq 0.0 -and $f[$col['Articulo']].Trim() -eq 'Productos varios') {
        $productosVariosExcluidos++
        $productosVariosNeto += (ToNum $f[$col['ImporteNetoItem']])
        continue
    }
    $fecha = ToFecha $f[$col['FechaComprobante']]
    $mesKey = $fecha.ToString("yyyy-MM")
    $totalCalifican++

    if (-not $porMes.ContainsKey($mesKey)) { $porMes[$mesKey] = @{ agg = @{}; dias = @{}; inicioMes = (Get-Date -Year $fecha.Year -Month $fecha.Month -Day 1); minFecha = $fecha; maxFecha = $fecha } }
    $m = $porMes[$mesKey]
    if ($fecha -lt $m.minFecha) { $m.minFecha = $fecha }
    if ($fecha -gt $m.maxFecha) { $m.maxFecha = $fecha }

    $prov = $f[$col['Proveedor']]
    $fam = $f[$col['Familia']]
    # categoria de cada articulo (la usa el tablero Compras - Stock y Pedidos; la base compartida no la tiene)
    if ($fam -and $col.ContainsKey('Codigo') -and $f[$col['Codigo']]) { $catArticulos[$f[$col['Codigo']].Trim()] = $fam.Trim() }
    if (-not $prov) { $prov = "_SIN_PROVEEDOR_"; $fam = "_SIN_FAMILIA_" }
    elseif (-not $fam) { $fam = "_SIN_FAMILIA_" }

    $neto = ToNum $f[$col['ImporteNetoItem']]
    $conImp = ToNum $f[$col['ImporteItem']]
    $pesoKgReal = ToNum $f[$col['PesoKgReal']]
    $cantidad = ToNum $f[$col['CantBase']]
    $esPesablePorGramo = $PROVEEDORES_PESABLES_POR_GRAMO -contains $prov
    $cmvItem = if ($esPesablePorGramo -and $pesoKgReal -ne 0 -and $cantidad -ne 0) { ($precioCosto / $cantidad) * $pesoKgReal * 1000 } else { $precioCosto }
    $esVenta = $f[$col['TipoDeVenta']] -eq "Venta"
    $desc = if ($esVenta) { ToNum $f[$col['valorDescuento']] } else { 0.0 }

    $key = "$prov|$fam"
    if (-not $m.agg.ContainsKey($key)) { $m.agg[$key] = @{ prov=$prov; fam=$fam; ventaNeta=0.0; ventaConImp=0.0; cmv=0.0; descuentos=0.0 } }
    $m.agg[$key].ventaNeta += $neto
    $m.agg[$key].ventaConImp += $conImp
    $m.agg[$key].cmv += $cmvItem
    $m.agg[$key].descuentos += $desc
    # mismo agregado, por dia (desplegable "dia" de la pizarra)
    $diaKey = $fecha.ToString("yyyy-MM-dd")
    if (-not $m.dias.ContainsKey($diaKey)) { $m.dias[$diaKey] = @{} }
    $ad = $m.dias[$diaKey]
    if (-not $ad.ContainsKey($key)) { $ad[$key] = @{ prov=$prov; fam=$fam; ventaNeta=0.0; ventaConImp=0.0; cmv=0.0; descuentos=0.0 } }
    $ad[$key].ventaNeta += $neto
    $ad[$key].ventaConImp += $conImp
    $ad[$key].cmv += $cmvItem
    $ad[$key].descuentos += $desc
}
Write-Log "Filas leidas: $totalFilas | filas que califican (vendedor no ficticio, no servicio): $totalCalifican"
if ($productosVariosExcluidos -gt 0) { Write-Log "Excluidas $productosVariosExcluidos lineas 'Productos varios' con costo 0 (neto $productosVariosNeto): no son mercaderia." }

# --- cargar historico existente y fusionar cada mes del archivo ---
$meses = [ordered]@{}
# Tablero protegido: si esta el historico cifrado pero no el data.json en claro, arrancar
# sin historico borraria todos los meses anteriores (paso el 7/10/2026). Mejor frenar.
$encPath = Join-Path (Split-Path $OutPath -Parent) "data.enc.json"
if (-not (Test-Path $OutPath) -and (Test-Path $encPath)) {
    throw "Existe $encPath pero no el data.json en claro: correr antes protect-tableros.ps1 -Modo Descifrar (si no, se pierde el historico)."
}
try {
    if (Test-Path $OutPath) {
        $rawText = [System.IO.File]::ReadAllText($OutPath, [System.Text.Encoding]::UTF8)
        $prev = $rawText | ConvertFrom-Json
        if ($prev.meses) {
            foreach ($prop in $prev.meses.PSObject.Properties) { $meses[$prop.Name] = $prop.Value }
            Write-Log "Historico cargado desde $OutPath : $($meses.Keys -join ', ')"
        }
    } else {
        Write-Log "No existe data.json previo en $OutPath, se arranca sin historico."
    }
} catch {
    Write-Log "Aviso: no se pudo leer el data.json existente, se arranca sin historico previo ($($_.Exception.Message))"
}

function Armar-Proveedores($agg) {
    $porProveedor = @{}
    foreach ($k in $agg.Keys) {
        $row = $agg[$k]
        if (-not $porProveedor.ContainsKey($row.prov)) {
            $porProveedor[$row.prov] = @{ ventaNeta=0.0; ventaConImp=0.0; cmv=0.0; descuentos=0.0; familias=@() }
        }
        $porProveedor[$row.prov].ventaNeta += $row.ventaNeta
        $porProveedor[$row.prov].ventaConImp += $row.ventaConImp
        $porProveedor[$row.prov].cmv += $row.cmv
        $porProveedor[$row.prov].descuentos += $row.descuentos
        if ($row.ventaNeta -ne 0 -or $row.cmv -ne 0) {
            $porProveedor[$row.prov].familias += [pscustomobject]@{
                codigo = $row.fam
                nombre = if ($row.fam -eq "_SIN_FAMILIA_") { "Sin familia asignada" } else { $row.fam }
                ventaNeta = [math]::Round($row.ventaNeta,2)
                cmv = [math]::Round($row.cmv,2)
            }
        }
    }
    $proveedoresOut = foreach ($cod in $porProveedor.Keys) {
        $p = $porProveedor[$cod]
        $nombre = if ($cod -eq "_SIN_PROVEEDOR_") { "Sin proveedor asignado" } else { $cod }
        [pscustomobject]@{
            codigo = $cod
            nombre = $nombre
            ventaNeta = [math]::Round($p.ventaNeta,2)
            ventaConImp = [math]::Round($p.ventaConImp,2)
            cmv = [math]::Round($p.cmv,2)
            descuentos = [math]::Round($p.descuentos,2)
            familias = @($p.familias | Sort-Object ventaNeta -Descending)
        }
    }
    $totales = [pscustomobject]@{
        ventaNeta = [math]::Round((($proveedoresOut | Measure-Object ventaNeta -Sum).Sum),2)
        ventaConImp = [math]::Round((($proveedoresOut | Measure-Object ventaConImp -Sum).Sum),2)
        cmv = [math]::Round((($proveedoresOut | Measure-Object cmv -Sum).Sum),2)
        descuentos = [math]::Round((($proveedoresOut | Measure-Object descuentos -Sum).Sum),2)
    }
    return @{ proveedores = @($proveedoresOut | Sort-Object ventaNeta -Descending); totales = $totales }
}

$hoy = (Get-Date).Date
foreach ($mesKey in $porMes.Keys) {
    $m = $porMes[$mesKey]
    $inicioMes = $m.inicioMes
    $esMesActual = ($inicioMes.Year -eq $hoy.Year -and $inicioMes.Month -eq $hoy.Month)
    # Un export puede traer renglones sueltos de un mes ya cerrado (ej. el export
    # del 2/10 traia unos pocos comprobantes del 30/9 por la fecha de entrega) y
    # pisarian el cierre completo con un parcial (se vio: sept $1.007M -> $3,7M).
    # Un mes cerrado que ya esta en el historico solo se reemplaza a pedido.
    if (-not $esMesActual -and $meses.Contains($mesKey) -and -not $SobrescribirMesesCerrados) {
        Write-Log "Aviso: el archivo trae $($m.maxFecha.ToString('yyyy-MM-dd')) y anteriores de $mesKey, mes ya cerrado en el historico -- se conserva tal cual (usar -SobrescribirMesesCerrados para reemplazarlo)."
        continue
    }

    $arm = Armar-Proveedores $m.agg
    $totales = $arm.totales
    $proveedoresOut = $arm.proveedores
    $diasOut = [ordered]@{}
    foreach ($d in ($m.dias.Keys | Sort-Object)) {
        $ad = Armar-Proveedores $m.dias[$d]
        $diasOut[$d] = [pscustomobject]@{ totales = $ad.totales; proveedores = $ad.proveedores }
    }
    $mesData = [pscustomobject]@{
        periodoDesde = $inicioMes.ToString("yyyy-MM-dd")
        periodoHasta = $m.maxFecha.ToString("yyyy-MM-dd")
        cerrado = -not $esMesActual
        totales = $totales
        proveedores = @($proveedoresOut | Sort-Object ventaNeta -Descending)
        dias = $diasOut
    }
    foreach ($k in @($meses.Keys)) {
        if ($k -ne $mesKey -and -not $meses[$k].cerrado) { $meses[$k] | Add-Member -NotePropertyName cerrado -NotePropertyValue $true -Force }
    }
    $meses[$mesKey] = $mesData
    Write-Log "Mes $mesKey ($($inicioMes.ToString('yyyy-MM-dd')) a $($m.maxFecha.ToString('yyyy-MM-dd'))) -> Venta neta: $($totales.ventaNeta) | CMV: $($totales.cmv) | Descuentos: $($totales.descuentos) | Proveedores: $($proveedoresOut.Count)"
}

$out = [pscustomobject]@{
    generatedAt = (Get-Date).ToString("o")
    mesActual = (Get-Date -Format "yyyy-MM")
    fuente = "csv:$([System.IO.Path]::GetFileName($CsvPath))"
    meses = $meses
}
if (-not (Test-Path $DocsDir)) { New-Item -ItemType Directory -Path $DocsDir -Force | Out-Null }
$jsonText = $out | ConvertTo-Json -Depth 10 -Compress
[System.IO.File]::WriteAllText($OutPath, $jsonText, (New-Object System.Text.UTF8Encoding $false))
Copy-Item $TemplatePath (Join-Path $DocsDir "index.html") -Force
Write-Log "Guardado: $OutPath"

# --- mapa articulo -> categoria (para Compras - Stock y Pedidos): se completa con cada CSV cargado ---
if ($catArticulos.Count -gt 0) {
    $catPath = Join-Path (Split-Path -Parent $TemplatePath) "categorias-articulos.json"
    $catTodo = [ordered]@{}
    if (Test-Path $catPath) { foreach ($p in ([System.IO.File]::ReadAllText($catPath, (New-Object System.Text.UTF8Encoding $false)) | ConvertFrom-Json).PSObject.Properties) { $catTodo[$p.Name] = [string]$p.Value } }
    $antes = $catTodo.Count
    foreach ($k in $catArticulos.Keys) { $catTodo[$k] = $catArticulos[$k] }
    [System.IO.File]::WriteAllText($catPath, (ConvertTo-Json -InputObject $catTodo -Compress), (New-Object System.Text.UTF8Encoding $false))
    Write-Log "Categorias de articulos: $($catTodo.Count) (antes $antes) -> $catPath"
}
