<#
Compras: stock, dias de stock, sugerido de pedido y rotacion, por producto.
Alimenta el tablero docs/compras-stock (protegido con contrasena: los datos se publican cifrados).

Todo sale de la base compartida de Lucas (datos-gescom), asi que se actualiza solo todos los dias:
  - Stock: deposito PRI (el principal; el 2 es CAMBIOS y no cuenta).
  - Venta: facturas y notas de debito menos rechazos (VEN + DEB - DEV-RE) por producto, en una ventana movil
    de hasta 90 dias que termina AYER (hoy esta incompleto). La base empieza el 3/8/2026: hasta que junte 90
    dias de historia se completa con el bloque de julio de scripts/compras-stock/julio.json (sacado del export
    de Gescom), que va saliendo solo de la ventana y desaparece cuando la base ya tiene los 90 dias.
  - Unidades: las mismas que usa el stock. Los productos que se pesan vienen en gramos (unidades_bulto 1000).
  - Costo: costo_bulto / unidades_bulto, sin impuestos.
  - Categoria: la "familia" de Gescom; no esta en la base, sale de scripts/categorias-articulos.json, que se
    completa cada vez que se carga el CSV de ventas (pull-venta-rentabilidad-csv.ps1).
  - Clase ABC por proveedor (Pareto de la venta neta de la ventana): A hasta el 80%, B hasta el 95%, C el resto.
  - Compras: ingresos cargados (remitos y facturas de compra, sin notas de credito/debito ni liquidaciones).
Los parametros (plazos, dias de seguridad, umbrales) se cambian en el propio tablero.

Sugerido de pedido (desde 3/12/2026):
  - Se excluyen de la venta los vendedores falsos (1176, 43, 16, 37) y las operaciones excepcionales: lineas de
    los vendedores 038 y 3 de $2M o mas sin IVA (pallets de Gancia/Fernet/Dr Lemon, Higienol). No son demanda que
    se repita y inflan la venta diaria.
  - v3 = unidades de los ultimos 30 dias (misma regla) y ventana.dias30 = dias con operacion en esos 30 dias:
    el tablero usa la venta mas alta entre 90 y 30 dias (tendencia).
  - q = fraccion de dias sin stock en Digip (digip_analitico, stock_disponible vacio) dentro de la ventana: el
    tablero divide la venta diaria por (1 - q), con tope en Parametros, porque sin stock no se pudo vender.
  - params.est = estacionalidad del mes por proveedor (la misma de los objetivos), editable en el tablero.
#>
param(
    [string]$ConfigPath = (Join-Path $PSScriptRoot "panel-config.json"),
    [string]$DocsDir = (Join-Path $PSScriptRoot "../docs/compras-stock"),
    [string]$OutPath = (Join-Path $DocsDir "data.json"),
    [string]$TemplatePath = (Join-Path $PSScriptRoot "compras-stock-template.html"),
    [string]$SuplementoPath = (Join-Path $PSScriptRoot "compras-stock/julio.json"),
    [string]$CategoriasPath = (Join-Path $PSScriptRoot "categorias-articulos.json"),
    [int]$VentanaDias = 90,
    # Rotacion de inventario: periodo movil. El inventario inicial sale de la foto del stock que este mismo tablero
    # publico hace $RotacionDias dias (historial de git de docs/compras-stock/data.enc.json, descifrado al vuelo).
    [int]$RotacionDias = 30,
    [string[]]$VendedoresExcluidos = @('1176', '43', '16', '37'),
    [string[]]$VendedoresExcepcionales = @('038', '3'),
    [double]$NetoExcepcional = 2000000
)
$ErrorActionPreference = "Stop"
$config = Get-Content $ConfigPath -Raw | ConvertFrom-Json
function Write-Log($m) { Write-Host "$(Get-Date -Format 'HH:mm:ss')  $m" }
function Invoke-PanelSql([string]$Sql) {
    $uri = "$($config.baseUrl)/consulta?sql=" + [uri]::EscapeDataString($Sql)
    $headers = @{ Authorization = "Bearer $($config.clave)" }
    $r = Invoke-RestMethod -Uri $uri -Headers $headers -Method Get
    if ($r.truncado) { Write-Log "AVISO: la consulta vino truncada (mas de 20000 filas) -- revisar y acotar." }
    return $r.filas
}
$inv = [Globalization.CultureInfo]::InvariantCulture
$utf8 = New-Object System.Text.UTF8Encoding $false
$hoy = (Get-Date).Date
$ayer = $hoy.AddDays(-1)
$sinCat = "Sin categor" + [string][char]0xED + "a"

# --- ventana ---
$baseDesdeTxt = ([string](Invoke-PanelSql "SELECT MIN(fecha) AS d FROM ventas")[0].d).Substring(0, 10)
$baseDesde = [datetime]::ParseExact($baseDesdeTxt, "yyyy-MM-dd", $inv)
$w = $ayer.AddDays(-($VentanaDias - 1))
$desde = if ($w -gt $baseDesde) { $w } else { $baseDesde }
Write-Log "Ventana de venta: $($desde.ToString('yyyy-MM-dd')) a $($ayer.ToString('yyyy-MM-dd')) (la base empieza el $baseDesdeTxt)"
$desdeTxt = $desde.ToString("yyyy-MM-dd"); $hastaTxt = $ayer.ToString("yyyy-MM-dd")
$inicioMes = (Get-Date -Year $hoy.Year -Month $hoy.Month -Day 1).Date.ToString("yyyy-MM-dd")
$d30Txt = $ayer.AddDays(-29).ToString("yyyy-MM-dd")
$lista = { param($xs) ($xs | ForEach-Object { "'" + $_ + "'" }) -join ',' }
$condExcep = "(v.vendedor IN ($(& $lista $VendedoresExcepcionales)) AND i.neto >= $NetoExcepcional)"
$filtroV = "AND v.vendedor NOT IN ($(& $lista $VendedoresExcluidos)) AND NOT $condExcep"
# estacionalidad del mes por proveedor (igual que en los objetivos del mes); el tablero la deja editar
$EST = @{ 12 = @{ 'CEPAS ARGENTINAS S.A' = 1.30; 'ILOLAY' = 1.15; 'GRUPO AYUDIN ARGENTINA S.A' = 1.15; 'GEORGALOS' = 1.15 } }

Write-Log "Descargando catalogo, stock, ventas y compras..."
$arts = Invoke-PanelSql "SELECT codigo, descripcion, proveedor, unidades_bulto, costo_bulto FROM articulos"
$provNombre = @{}; foreach ($p in (Invoke-PanelSql "SELECT codigo, nombre FROM proveedores")) { $provNombre[[string]$p.codigo] = [string]$p.nombre }
$stock = @{}; foreach ($s in (Invoke-PanelSql "SELECT articulo, SUM(cantidad) AS cantidad FROM stock WHERE deposito = 'PRI' GROUP BY articulo")) { $stock[[string]$s.articulo] = [double]$s.cantidad }
$ventas = Invoke-PanelSql "SELECT i.articulo AS articulo, v.tipo AS tipo, SUM(i.cantidad * i.factor) AS unidades, SUM(i.neto) AS neto, MAX(v.fecha) AS ultima FROM venta_items i JOIN ventas v ON v.id = i.venta_id WHERE v.fecha >= '$desdeTxt' AND v.fecha <= '$hastaTxt' AND v.tipo IN ('VEN','DEB','DEV-RE') $filtroV GROUP BY i.articulo, v.tipo"
$v30 = @{}; foreach ($r in (Invoke-PanelSql "SELECT i.articulo AS articulo, SUM(CASE WHEN v.tipo = 'DEV-RE' THEN -1 ELSE 1 END * i.cantidad * i.factor) AS u FROM venta_items i JOIN ventas v ON v.id = i.venta_id WHERE v.fecha >= '$d30Txt' AND v.fecha <= '$hastaTxt' AND v.tipo IN ('VEN','DEB','DEV-RE') $filtroV GROUP BY i.articulo")) { $v30[[string]$r.articulo] = [double]$r.u }
$exc = (Invoke-PanelSql "SELECT COUNT(*) AS n, SUM(i.neto) AS neto FROM venta_items i JOIN ventas v ON v.id = i.venta_id WHERE v.fecha >= '$desdeTxt' AND v.fecha <= '$hastaTxt' AND v.tipo IN ('VEN','DEB') AND $condExcep")[0]
$qb = @{}; foreach ($r in (Invoke-PanelSql "SELECT articulo, COUNT(*) AS n, SUM(CASE WHEN stock_disponible IS NULL THEN 1 ELSE 0 END) AS q FROM digip_analitico WHERE dia >= '$desdeTxt' AND dia <= '$hastaTxt' GROUP BY articulo")) { if ([int]$r.n -ge 14) { $qb[[string]$r.articulo] = [math]::Round([double]$r.q / [double]$r.n, 3) } }
$ultVenta = @{}; foreach ($u in (Invoke-PanelSql "SELECT i.articulo AS articulo, MAX(v.fecha) AS ultima FROM venta_items i JOIN ventas v ON v.id = i.venta_id WHERE v.tipo IN ('VEN','DEB') GROUP BY i.articulo")) { $ultVenta[[string]$u.articulo] = ([string]$u.ultima).Substring(0, 10) }
$compras = @{}; foreach ($c in (Invoke-PanelSql "SELECT i.articulo AS articulo, MAX(c.carga) AS ultima, SUM(CASE WHEN c.carga >= '$inicioMes' THEN i.cantidad * i.factor ELSE 0 END) AS u_mes FROM compra_items i JOIN compras c ON c.clave = i.compra WHERE c.tipo NOT LIKE 'NCR%' AND c.tipo NOT LIKE 'NDB%' AND c.tipo NOT LIKE 'LIQ%' GROUP BY i.articulo")) { $compras[[string]$c.articulo] = $c }
$diasOp = Invoke-PanelSql "SELECT fecha, COUNT(*) AS n FROM ventas WHERE tipo = 'VEN' AND fecha >= '$desdeTxt' AND fecha <= '$hastaTxt' GROUP BY fecha"
$diasBase = @($diasOp | Where-Object { $_.n -ge 50 }).Count
$dias30 = @($diasOp | Where-Object { $_.n -ge 50 -and ([string]$_.fecha).Substring(0, 10) -ge $d30Txt }).Count
Write-Log ("Excepcionales fuera de la venta: {0} lineas por {1:N0} sin IVA | ultimos 30 dias: {2} dias con operacion | Digip con historial: {3} articulos" -f $exc.n, [double]$exc.neto, $dias30, $qb.Count)
Write-Log "Articulos: $($arts.Count) | con stock: $($stock.Count) | filas de venta: $($ventas.Count) | dias con operacion en la base: $diasBase"

$vb = @{}
foreach ($v in $ventas) {
    $k = [string]$v.articulo
    if (-not $vb.ContainsKey($k)) { $vb[$k] = @{ u = 0.0; n = 0.0 } }
    $sg = if ($v.tipo -eq 'DEV-RE') { -1.0 } else { 1.0 }
    $vb[$k].u += $sg * [double]$v.unidades; $vb[$k].n += $sg * [double]$v.neto
}

# --- bloque de julio (solo mientras la base no tenga los 90 dias) ---
$sup = $null; $fSup = 0.0; $supDias = 0.0
if (Test-Path $SuplementoPath) {
    $sup = [System.IO.File]::ReadAllText($SuplementoPath, $utf8) | ConvertFrom-Json
    $sd = [datetime]::ParseExact($sup.desde, "yyyy-MM-dd", $inv); $sh = [datetime]::ParseExact($sup.hasta, "yyyy-MM-dd", $inv)
    $ini = if ($w -gt $sd) { $w } else { $sd }
    if ($ini -le $sh) {
        $fSup = (($sh - $ini).Days + 1) / (($sh - $sd).Days + 1)
        $supDias = [double]$sup.dias * $fSup
    }
    Write-Log ("Bloque de julio: " + $(if ($fSup -gt 0) { "se usa el {0:P0} ({1:N1} dias de operacion)" -f $fSup, $supDias } else { "ya salio de la ventana" }))
}
$supArt = @{}; if ($sup) { foreach ($p in $sup.articulos.PSObject.Properties) { $supArt[$p.Name] = $p.Value } }
$pesConv = @{}; if ($sup) { foreach ($c in $sup.pesablesConvertidos) { $pesConv[[string]$c] = $true } }

# --- rotacion de inventario: foto del stock de hace $RotacionDias dias + costo de ventas del periodo ---
$rot = $null; $foto = @{}; $vr = @{}
try {
    $repo = (Resolve-Path (Join-Path $PSScriptRoot "..")).Path
    $limite = $hoy.AddDays(-$RotacionDias).ToString("yyyy-MM-dd") + " 23:59"
    $commit = (git -C $repo log -1 --before="$limite" --format="%H|%cI" -- docs/compras-stock/data.enc.json) | Select-Object -First 1
    if ($commit) {
        $h, $cuando = $commit.Split('|')
        $fotoFecha = ([datetimeoffset]::Parse($cuando, $inv)).ToOffset([timespan]::FromHours(-3)).Date
        $tmp = Join-Path ([IO.Path]::GetTempPath()) ("cs-foto-" + [guid]::NewGuid().ToString("N"))
        New-Item -ItemType Directory -Path (Join-Path $tmp "compras-stock") -Force | Out-Null
        $blob = (git -C $repo show "${h}:docs/compras-stock/data.enc.json") -join "`n"
        [System.IO.File]::WriteAllText((Join-Path $tmp "compras-stock/data.enc.json"), $blob, $utf8)
        & (Join-Path $PSScriptRoot "protect-tableros.ps1") -Modo Descifrar -DocsDir $tmp -ConfigPath $ConfigPath -Tableros compras-stock *>&1 | Out-Null
        $fj = Join-Path $tmp "compras-stock/data.json"
        if (Test-Path $fj) {
            foreach ($x in ([System.IO.File]::ReadAllText($fj, $utf8) | ConvertFrom-Json).articulos) { $foto[[string]$x.c] = @([double]$x.s, [double]$x.k) }
            $fdTxt = $fotoFecha.ToString("yyyy-MM-dd")
            foreach ($r in (Invoke-PanelSql "SELECT i.articulo AS articulo, SUM(CASE WHEN v.tipo = 'DEV-RE' THEN -1 ELSE 1 END * i.cantidad * i.factor) AS u FROM venta_items i JOIN ventas v ON v.id = i.venta_id WHERE v.fecha > '$fdTxt' AND v.fecha <= '$hastaTxt' AND v.tipo IN ('VEN','DEB','DEV-RE') GROUP BY i.articulo")) { $vr[[string]$r.articulo] = [double]$r.u }
            $rot = [ordered]@{ desde = $fdTxt; hasta = $hastaTxt; dias = ($ayer - $fotoFecha).Days; productosFoto = $foto.Count }
            Write-Log "Rotacion: foto del stock del $fdTxt ($($foto.Count) productos), costo de ventas hasta el $hastaTxt ($($rot.dias) dias)"
        } else { Write-Log "AVISO rotacion: no se pudo descifrar la foto del $($fotoFecha.ToString('yyyy-MM-dd')) (falta la clave?)" }
        Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue
    } else { Write-Log "AVISO rotacion: no hay foto del stock de hace $RotacionDias dias en el historial (git con fetch-depth 0?)" }
} catch { Write-Log "AVISO rotacion: $($_.Exception.Message)"; $rot = $null }

$cat = @{}
if (Test-Path $CategoriasPath) { foreach ($p in ([System.IO.File]::ReadAllText($CategoriasPath, $utf8) | ConvertFrom-Json).PSObject.Properties) { $cat[$p.Name] = [string]$p.Value } }

$filas = New-Object System.Collections.Generic.List[object]
foreach ($a in $arts) {
    $cod = [string]$a.codigo
    $st = if ($stock.ContainsKey($cod)) { $stock[$cod] } else { 0.0 }
    $u = 0.0; $n = 0.0
    if ($vb.ContainsKey($cod)) { $u = $vb[$cod].u; $n = $vb[$cod].n }
    $ubn = if ($null -ne $a.unidades_bulto -and [double]$a.unidades_bulto -gt 0) { [double]$a.unidades_bulto } else { 1.0 }
    $dias = [double]$diasBase
    if ($fSup -gt 0) {
        $esPes = ($ubn -ge 1000)
        if (-not $esPes -or $pesConv.ContainsKey($cod)) {
            $dias += $supDias
            if ($supArt.ContainsKey($cod)) { $u += [double]$supArt[$cod][0] * $fSup; $n += [double]$supArt[$cod][1] * $fSup }
        }
    }
    $f0 = if ($foto.ContainsKey($cod)) { $foto[$cod] } else { $null }
    $vrU = if ($vr.ContainsKey($cod)) { $vr[$cod] } else { 0.0 }
    if ($st -le 0 -and $u -eq 0 -and $n -eq 0 -and -not ($f0 -and $f0[0] -gt 0) -and $vrU -eq 0) { continue }
    $cb = if ($null -ne $a.costo_bulto) { [double]$a.costo_bulto } else { 0.0 }
    $cx = if ($compras.ContainsKey($cod)) { $compras[$cod] } else { $null }
    $filas.Add([pscustomobject]@{
        c = $cod; n = [string]$a.descripcion
        p = $(if ($provNombre.ContainsKey([string]$a.proveedor)) { $provNombre[[string]$a.proveedor] } else { "Proveedor " + [string]$a.proveedor })
        g = $(if ($cat.ContainsKey($cod)) { $cat[$cod] } else { $sinCat })
        u = $ubn; k = [math]::Round($cb / $ubn, 6); s = [math]::Round($st, 3)
        v = [math]::Round($u, 3); m = [math]::Round($n, 2); d = [math]::Round($dias, 1); a = "-"
        uv = $(if ($ultVenta.ContainsKey($cod)) { $ultVenta[$cod] } else { "" })
        uc = $(if ($cx) { ([string]$cx.ultima).Substring(0, 10) } else { "" })
        cm = $(if ($cx) { [math]::Round([double]$cx.u_mes, 3) } else { 0 })
        s0 = $(if ($f0) { [math]::Round($f0[0], 3) } else { 0 }); k0 = $(if ($f0) { [math]::Round($f0[1], 6) } else { [math]::Round($cb / $ubn, 6) })
        vr = [math]::Round($vrU, 3)
        v3 = $(if ($v30.ContainsKey($cod)) { [math]::Round($v30[$cod], 3) } else { 0 })
        q = $(if ($qb.ContainsKey($cod)) { $qb[$cod] } else { 0 })
    })
}
# clase ABC por proveedor
foreach ($g in ($filas | Group-Object p)) {
    $con = @($g.Group | Where-Object { $_.m -gt 0 } | Sort-Object m -Descending)
    $tot = 0.0; foreach ($x in $con) { $tot += $x.m }
    $cum = 0.0
    foreach ($x in $con) { $x.a = if (($cum / $tot) -lt 0.80) { "A" } elseif (($cum / $tot) -lt 0.95) { "B" } else { "C" }; $cum += $x.m }
}
$prov = @($filas | Select-Object -ExpandProperty p -Unique | Sort-Object)
$out = [ordered]@{
    generatedAt = (Get-Date).ToString("o")
    fechaCorte = $hoy.ToString("yyyy-MM-dd")
    inicioMes = $inicioMes
    ventana = [ordered]@{ desde = $(if ($fSup -gt 0) { $ini.ToString("yyyy-MM-dd") } else { $desdeTxt }); hasta = $hastaTxt; diasBase = $diasBase; diasJulio = [math]::Round($supDias, 1); usaJulio = ($fSup -gt 0); diasTotal = [math]::Round($diasBase + $supDias, 1); dias30 = $dias30
        excluido = [ordered]@{ lineas = [int]$exc.n; neto = [math]::Round([double]$exc.neto, 0); regla = "vendedores $($VendedoresExcluidos -join ', ') y lineas de los vendedores $($VendedoresExcepcionales -join ' y ') de `$$([math]::Round($NetoExcepcional / 1e6, 1))M o mas sin IVA" } }
    rotacion = $rot
    params = [ordered]@{ plazo = 7; segA = 7; segB = 5; segC = 2; ciclo = 14; tendencia = 1; quiebres = 1; quiebreMax = 2; alto = 60; muyLento = 120; reciente = 30
        est = $(if ($EST.ContainsKey($hoy.Month)) { $EST[$hoy.Month] } else { @{} }) }
    proveedores = $prov
    articulos = $filas
}
if (-not (Test-Path $DocsDir)) { New-Item -ItemType Directory -Path $DocsDir -Force | Out-Null }
[System.IO.File]::WriteAllText($OutPath, (ConvertTo-Json -InputObject $out -Depth 5 -Compress), $utf8)
if (Test-Path $TemplatePath) { Copy-Item $TemplatePath (Join-Path $DocsDir "index.html") -Force }
$sv = 0.0; foreach ($x in $filas) { $sv += $x.s * $x.k }
Write-Log ("Guardado: $OutPath | productos: {0} | proveedores: {1} | stock a costo: {2:N0} | ventana: {3} dias de operacion" -f $filas.Count, $prov.Count, $sv, ($diasBase + $supDias))
