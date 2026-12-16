<#
Acumulado anual (pedido de Gisela, 16/12/2026): dos tableros con la venta y los clientes con compra
de cada mes, abiertos por categoria, para ver donde crecimos y donde caimos.
  - docs/acumulado-empresas:   empresa (proveedor) -> categoria
  - docs/acumulado-vendedores: vendedor -> empresa -> categoria

Reglas:
  - Venta = VEN + DEB - devoluciones (DEV-RE / DEV-CA), CON IVA (los objetivos se miden con IVA),
    sin los vendedores 1176, 43, 16 y 37. Mismo criterio que el Tablero del Director.
  - Clientes con compra = clientes distintos con al menos un VEN/DEB de esa empresa/categoria en el mes.
    No se suman entre categorias (un cliente que compra dos categorias cuenta una vez en la empresa).
  - Categoria: la familia de Gescom (tabla familias). Si la empresa tiene una sola familia (Ilolay,
    Georgalos...) se usa la linea (tabla lineas), que la abre en yogures, quesos, Mantecol, etc.
  - El vendedor es el que cargo la venta (ventas.vendedor).
  - "Mes anterior al mismo dia" = del 1 del mes anterior hasta el mismo dia del corte, para comparar
    el mes en curso sin que pese que esta incompleto.
  - La base compartida empieza el 3/8/2026: el acumulado del anio arranca ahi.
#>
param(
    [string]$ConfigPath = (Join-Path $PSScriptRoot "panel-config.json"),
    [string]$DocsDir = (Join-Path $PSScriptRoot "../docs"),
    [string]$TemplatePath = (Join-Path $PSScriptRoot "acumulado-anual-template.html")
)
$ErrorActionPreference = "Stop"
$config = Get-Content $ConfigPath -Raw | ConvertFrom-Json
$EXCL = "'1176','43','043','16','016','37','037'"
$SIGNO = "CASE WHEN v.tipo IN ('VEN','DEB') THEN 1 WHEN v.tipo LIKE 'DEV%' THEN -1 ELSE 0 END"
$CLI = "COUNT(DISTINCT CASE WHEN v.tipo IN ('VEN','DEB') THEN v.cliente END)"
function Write-Log($m) { Write-Host "$(Get-Date -Format 'HH:mm:ss')  $m" }
$script:nq = 0
function Invoke-PanelSql([string]$Sql) {
    $uri = "$($config.baseUrl)/consulta?sql=" + [uri]::EscapeDataString($Sql)
    $r = Invoke-RestMethod -Uri $uri -Headers @{ Authorization = "Bearer $($config.clave)" } -Method Get
    $script:nq++
    if ($r.truncado) { throw "La consulta vino truncada (mas de 20000 filas): acotar. $Sql" }
    return $r.filas
}
function R0($x) { return [math]::Round([double]$x, 0) }
$inv = [Globalization.CultureInfo]::InvariantCulture

# --- 1) catalogos ---
$provNombre = @{}; foreach ($p in (Invoke-PanelSql "SELECT codigo, nombre FROM proveedores")) { $provNombre[[string]$p.codigo] = ([string]$p.nombre).Trim() }
$famNombre = @{}; foreach ($f in (Invoke-PanelSql "SELECT codigo, descripcion FROM familias")) { $famNombre[[string]$f.codigo] = ([string]$f.descripcion).Trim() }
$linNombre = @{}; foreach ($l in (Invoke-PanelSql "SELECT codigo, descripcion FROM lineas")) { $linNombre[[string]$l.codigo] = ([string]$l.descripcion).Trim() }
$vendNombre = @{}; foreach ($v in (Invoke-PanelSql "SELECT codigo, nombre FROM vendedores")) { $vendNombre[[string]$v.codigo] = ([string]$v.nombre).Trim() }
$porLinea = @()
foreach ($r in (Invoke-PanelSql "SELECT proveedor AS p, COUNT(DISTINCT NULLIF(familia,'')) AS nf, COUNT(DISTINCT NULLIF(linea,'')) AS nl FROM articulos GROUP BY proveedor")) {
    if ($r.p -and [int]$r.nf -le 1 -and [int]$r.nl -ge 2) { $porLinea += "'" + ([string]$r.p).Replace("'", "''") + "'" }
}
if (-not $porLinea.Count) { $porLinea = @("'-'") }
$CAT = "CASE WHEN r.proveedor IN ($($porLinea -join ',')) AND COALESCE(r.linea,'')<>'' THEN 'L'||r.linea ELSE 'F'||COALESCE(r.familia,'') END"
$PROV = "COALESCE(r.proveedor,'SIN')"
$FROM = "FROM ventas v JOIN venta_items i ON i.venta_id = v.id LEFT JOIN articulos r ON r.codigo = i.articulo"
Write-Log "Empresas abiertas por linea: $($porLinea -join ', ')"

function Nombre-Prov([string]$p) {
    if ($p -eq 'SIN') { return "Sin proveedor" }
    $n = if ($provNombre.ContainsKey($p)) { $provNombre[$p] } else { "Proveedor $p" }
    return ($n -replace '\s+(S\.?A\.?S?|S\.?R\.?L\.?|SRL|SA)\.?$', '').Trim()
}
function Nombre-Cat([string]$c, [string]$p) {
    $k = $c.Substring(1); $n = ""
    if ($c[0] -eq 'L') { $n = $linNombre[$k] } else { $n = $famNombre[$k] }
    if (-not $n) { return "Sin categoria" }
    $pn = (Nombre-Prov $p).Split(' ')[0]
    if ($pn.Length -ge 4) { $n = ($n -replace ("\s+" + [regex]::Escape($pn) + "$"), '') }
    return $n.Trim()
}

# --- 2) periodos ---
$corte = [datetime]::ParseExact(([string](Invoke-PanelSql "SELECT MAX(fecha) AS f FROM ventas WHERE tipo='VEN'")[0].f).Substring(0,10), 'yyyy-MM-dd', $inv)
$desde = [datetime]::ParseExact(([string](Invoke-PanelSql "SELECT MIN(fecha) AS f FROM ventas")[0].f).Substring(0,10), 'yyyy-MM-dd', $inv)
$anio = [datetime]::new($corte.Year, 1, 1)
$ini0 = if ($desde -gt $anio) { [datetime]::new($desde.Year, $desde.Month, 1) } else { $anio }
$periodos = [ordered]@{}
for ($m = $ini0; $m -le $corte; $m = $m.AddMonths(1)) { $periodos[$m.ToString('yyyy-MM')] = @($m, $m.AddMonths(1)) }
$iniAct = [datetime]::new($corte.Year, $corte.Month, 1)
$iniPrev = $iniAct.AddMonths(-1)
$diaPrev = [math]::Min($corte.Day, [datetime]::DaysInMonth($iniPrev.Year, $iniPrev.Month))
$finPrev = [datetime]::new($iniPrev.Year, $iniPrev.Month, $diaPrev)
$periodos['prev'] = @($iniPrev, $finPrev.AddDays(1))
$meses = @($periodos.Keys | Where-Object { $_ -ne 'prev' })

function Rango($k) { $a = $periodos[$k]; return "v.fecha >= '$($a[0].ToString('yyyy-MM-dd'))' AND v.fecha < '$($a[1].ToString('yyyy-MM-dd'))'" }
function Nodo { return [ordered]@{ m = [ordered]@{} } }
function Poner($nodo, $k, $t, $cl) { $nodo.m[$k] = @((R0 $t), [int]$cl) }

# --- 3) empresas (todas las ventas sin vendedores falsos) ---
$emp = @{}; $tot = Nodo
foreach ($k in $periodos.Keys) {
    Write-Log "Empresas $k..."
    $w = "$(Rango $k) AND COALESCE(v.vendedor,'') NOT IN ($EXCL)"
    foreach ($r in (Invoke-PanelSql "SELECT $PROV AS p, $CAT AS c, SUM($SIGNO * i.total) AS t, $CLI AS cl $FROM WHERE $w GROUP BY 1,2")) {
        $p = [string]$r.p; if (-not $emp.ContainsKey($p)) { $emp[$p] = Nodo; $emp[$p].cats = @{} }
        $c = [string]$r.c; if (-not $emp[$p].cats.ContainsKey($c)) { $emp[$p].cats[$c] = Nodo }
        Poner $emp[$p].cats[$c] $k $r.t $r.cl
    }
    foreach ($r in (Invoke-PanelSql "SELECT $PROV AS p, SUM($SIGNO * i.total) AS t, $CLI AS cl $FROM WHERE $w GROUP BY 1")) { Poner $emp[[string]$r.p] $k $r.t $r.cl }
    $r = (Invoke-PanelSql "SELECT SUM($SIGNO * i.total) AS t, $CLI AS cl $FROM WHERE $w")[0]; Poner $tot $k $r.t $r.cl
}

# --- 4) vendedores ---
$ven = @{}; $totV = Nodo
foreach ($k in $periodos.Keys) {
    Write-Log "Vendedores $k..."
    $w = "$(Rango $k) AND COALESCE(v.vendedor,'') NOT IN ($EXCL)"
    foreach ($r in (Invoke-PanelSql "SELECT COALESCE(v.vendedor,'') AS ve, $PROV AS p, $CAT AS c, SUM($SIGNO * i.total) AS t, $CLI AS cl $FROM WHERE $w GROUP BY 1,2,3")) {
        $ve = [string]$r.ve; if (-not $ven.ContainsKey($ve)) { $ven[$ve] = Nodo; $ven[$ve].emp = @{} }
        $p = [string]$r.p; if (-not $ven[$ve].emp.ContainsKey($p)) { $ven[$ve].emp[$p] = Nodo; $ven[$ve].emp[$p].cats = @{} }
        $c = [string]$r.c; if (-not $ven[$ve].emp[$p].cats.ContainsKey($c)) { $ven[$ve].emp[$p].cats[$c] = Nodo }
        Poner $ven[$ve].emp[$p].cats[$c] $k $r.t $r.cl
    }
    foreach ($r in (Invoke-PanelSql "SELECT COALESCE(v.vendedor,'') AS ve, $PROV AS p, SUM($SIGNO * i.total) AS t, $CLI AS cl $FROM WHERE $w GROUP BY 1,2")) { Poner $ven[[string]$r.ve].emp[[string]$r.p] $k $r.t $r.cl }
    foreach ($r in (Invoke-PanelSql "SELECT COALESCE(v.vendedor,'') AS ve, SUM($SIGNO * i.total) AS t, $CLI AS cl $FROM WHERE $w GROUP BY 1")) { Poner $ven[[string]$r.ve] $k $r.t $r.cl }
    Poner $totV $k ($tot.m[$k][0]) ($tot.m[$k][1])
}

# --- 5) armar salida ---
function Acum($nodo) { $s = 0.0; foreach ($k in $meses) { if ($nodo.m.Contains($k)) { $s += $nodo.m[$k][0] } }; return $s }
function Cats-Out($cats, [string]$p) {
    # categorias con el mismo nombre (dos familias iguales) se dejan separadas; se ordenan por acumulado
    return ,@($cats.Keys | ForEach-Object { [ordered]@{ n = (Nombre-Cat $_ $p); m = $cats[$_].m } } | Sort-Object { -(Acum $_) })
}
$empOut = @($emp.Keys | ForEach-Object { [ordered]@{ id = $_; n = (Nombre-Prov $_); m = $emp[$_].m; cats = (Cats-Out $emp[$_].cats $_) } } | Sort-Object { -(Acum $_) })
$venOut = @($ven.Keys | ForEach-Object {
    $ve = $_
    [ordered]@{
        id = $ve; n = $(if ($vendNombre.ContainsKey($ve)) { $vendNombre[$ve] } elseif ($ve) { "Vendedor $ve" } else { "Sin vendedor" }); m = $ven[$ve].m
        emp = @($ven[$ve].emp.Keys | ForEach-Object { [ordered]@{ id = $_; n = (Nombre-Prov $_); m = $ven[$ve].emp[$_].m; cats = (Cats-Out $ven[$ve].emp[$_].cats $_) } } | Sort-Object { -(Acum $_) })
    } } | Sort-Object { -(Acum $_) })

$comun = [ordered]@{
    generatedAt = (Get-Date).ToString("o")
    corte = $corte.ToString('yyyy-MM-dd')
    baseDesde = $desde.ToString('yyyy-MM-dd')
    meses = $meses
    mesActual = $iniAct.ToString('yyyy-MM')
    prevHasta = $finPrev.ToString('yyyy-MM-dd')
}
$enc = New-Object System.Text.UTF8Encoding $false
foreach ($modo in @('empresas','vendedores')) {
    $o = [ordered]@{}; foreach ($k in $comun.Keys) { $o[$k] = $comun[$k] }
    $o.modo = $modo
    if ($modo -eq 'empresas') { $o.total = $tot; $o.filas = $empOut } else { $o.total = $totV; $o.filas = $venOut; $et = [ordered]@{}; foreach ($e in $empOut) { $et[$e.id] = [ordered]@{ n = $e.n; m = $e.m } }; $o.empresas = $et }
    $dir = Join-Path $DocsDir "acumulado-$modo"
    if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    [System.IO.File]::WriteAllText((Join-Path $dir "data.json"), (ConvertTo-Json -InputObject $o -Depth 12 -Compress), $enc)
    if (Test-Path $TemplatePath) { Copy-Item $TemplatePath (Join-Path $dir "index.html") -Force }
}
Write-Log "Listo: $($empOut.Count) empresas, $($venOut.Count) vendedores, meses $($meses -join ', '), corte $($corte.ToString('dd/MM')) | consultas: $script:nq"
