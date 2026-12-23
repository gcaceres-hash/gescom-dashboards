<#
Seguimiento de premios de la fuerza de venta y supervisores (pedido de Gisela, 23/12/2026). Tablero PERSONAL.
Este script solo junta los datos (venta, objetivo, cobertura, rechazos); el premio lo calcula la pagina
(scripts/premios-template.html), asi se puede cambiar entre objetivo ideal y correcto sin recalcular nada.

Esquema (montos y escalas) y objetivos por vendedor x empresa: scripts/privado/premios/data.json, cifrado en el
repo con la clave personal; se arma con scripts/cargar-premios.py. NO escribir montos aca: el repo es publico.

Reglas (controladas contra la liquidacion de noviembre 2026):
  - Venta = VEN + DEB - devoluciones, CON IVA, por el vendedor que cargo la venta.
  - PNP = cobertura: clientes de la cartera del vendedor que compraron la empresa en el mes / cartera activa.
  - OTM = todo lo que no es Softys, Ayudin, Ilolay, Georgalos, Cepas ni Riosma.
  - Rechazos = DEV-RE / venta (VEN + DEB), netos de IVA, igual que el tablero de Rechazos.
  - Supervisores: total de preventa (los vendedores con objetivo).
Los primeros 10 dias de cada mes recalcula tambien el mes anterior, para que quede cerrado completo.
#>
param(
    [string]$ConfigPath = (Join-Path $PSScriptRoot "panel-config.json"),
    [string]$DocsDir = (Join-Path $PSScriptRoot "../docs/premios"),
    [string]$PrivadoDir = (Join-Path $PSScriptRoot "privado"),
    [string]$TemplatePath = (Join-Path $PSScriptRoot "premios-template.html"),
    [string]$Mes = ""
)
$ErrorActionPreference = "Stop"
$config = Get-Content $ConfigPath -Raw | ConvertFrom-Json
$u8 = New-Object System.Text.UTF8Encoding $false
$FERIADOS = @('2026-10-12','2026-11-23','2026-12-08','2026-12-25','2027-01-01')
$SIGNO = "CASE WHEN v.tipo IN ('VEN','DEB') THEN 1 WHEN v.tipo LIKE 'DEV%' THEN -1 ELSE 0 END"
$EMP = @{ '150'='softys'; '247'='ayudin'; '2'='ilolay'; '42'='georgalos'; '390'='cepas'; '8'='riosma' }
function Write-Log($m) { Write-Host "$(Get-Date -Format 'HH:mm:ss')  $m" }
function Invoke-PanelSql([string]$Sql) {
    $uri = "$($config.baseUrl)/consulta?sql=" + [uri]::EscapeDataString($Sql)
    $r = Invoke-RestMethod -Uri $uri -Headers @{ Authorization = "Bearer $($config.clave)" } -Method Get
    if ($r.truncado) { throw "La consulta vino truncada: acotarla." }
    return $r.filas
}
function Cod($v) { return ([string]$v).TrimStart('0') }
function Habiles([datetime]$a, [datetime]$b) { $n = 0; for ($d = $a; $d -le $b; $d = $d.AddDays(1)) { if ($d.DayOfWeek -notin 'Saturday','Sunday' -and $FERIADOS -notcontains $d.ToString('yyyy-MM-dd')) { $n++ } }; return $n }

$privPath = Join-Path $PrivadoDir "premios/data.json"
if (-not (Test-Path $privPath)) { & (Join-Path $PSScriptRoot "protect-tableros.ps1") -Modo Descifrar -DocsDir $PrivadoDir -Tableros premios }
if (-not (Test-Path $privPath)) { throw "Falta el esquema de premios (scripts/privado/premios)." }
$priv = [IO.File]::ReadAllText($privPath, $u8) | ConvertFrom-Json

# historico: los meses ya calculados se conservan
$outPath = Join-Path $DocsDir "data.json"
if (-not (Test-Path $outPath) -and (Test-Path (Join-Path $DocsDir "data.enc.json"))) { & (Join-Path $PSScriptRoot "protect-tableros.ps1") -Modo Descifrar -DocsDir (Split-Path $DocsDir) -Tableros (Split-Path $DocsDir -Leaf) }
$meses = [ordered]@{}
if (Test-Path $outPath) { foreach ($p in ([IO.File]::ReadAllText($outPath, $u8) | ConvertFrom-Json).meses.PSObject.Properties) { $meses[$p.Name] = $p.Value } }

$corteBase = [datetime]::ParseExact([string](Invoke-PanelSql "SELECT MAX(fecha) AS f FROM ventas WHERE tipo='VEN'")[0].f, 'yyyy-MM-dd', $null)
$aCalcular = @()
if ($Mes) { $aCalcular += $Mes } else {
    if ($corteBase.Day -le 10) { $aCalcular += $corteBase.AddDays(-$corteBase.Day).ToString('yyyy-MM') }
    $aCalcular += $corteBase.ToString('yyyy-MM')
}

$cart = Invoke-PanelSql "SELECT vendedor AS ve, COUNT(*) AS q FROM clientes WHERE activo = 1 AND COALESCE(vendedor,'') <> '' GROUP BY vendedor"
if (($cart | Measure-Object q -Sum).Sum -lt 1000) { throw "La base trae la cartera casi vacia: no se actualiza para no pisar el dato anterior." }
$nombres = @{}; Invoke-PanelSql "SELECT codigo, nombre FROM vendedores" | ForEach-Object { $nombres[[string]$_.codigo] = [string]$_.nombre }

foreach ($m in $aCalcular) {
    $obj = $priv.meses.$m
    if (-not $obj) { Write-Log "AVISO: no hay objetivos por vendedor y empresa para $m (correr cargar-premios.py)."; continue }
    $ini = [datetime]::ParseExact("$m-01", 'yyyy-MM-dd', $null); $fin = $ini.AddMonths(1).AddDays(-1)
    $corte = $(if ($corteBase -lt $fin) { $corteBase } else { $fin })
    $rango = "v.fecha >= '$($ini.ToString('yyyy-MM-dd'))' AND v.fecha <= '$($fin.ToString('yyyy-MM-dd'))'"
    $V = @{}
    foreach ($p in $obj.ideal.PSObject.Properties) { $V[$p.Name] = [ordered]@{ codigo=$p.Name; nombre="Vendedor $($p.Name)"; cartera=0; venta=@{}; clientes=@{}; vendido=0.0; rechazado=0.0 } }
    foreach ($c in $cart) { $k = Cod $c.ve; if ($V[$k]) { $V[$k].cartera += [int]$c.q; if ($nombres[[string]$c.ve]) { $V[$k].nombre = (Get-Culture).TextInfo.ToTitleCase($nombres[[string]$c.ve].ToLower()) } } }
    foreach ($x in (Invoke-PanelSql "SELECT v.vendedor AS ve, a.proveedor AS p, SUM($SIGNO * i.total) AS t FROM ventas v JOIN venta_items i ON i.venta_id = v.id LEFT JOIN articulos a ON a.codigo = i.articulo WHERE $rango GROUP BY v.vendedor, a.proveedor")) {
        $k = Cod $x.ve; if (-not $V[$k]) { continue }
        $e = $EMP[[string]$x.p]; if (-not $e) { $e = 'otm' }
        $V[$k].venta[$e] = [double]$V[$k].venta[$e] + [double]$x.t
    }
    foreach ($x in (Invoke-PanelSql "SELECT c.vendedor AS ve, a.proveedor AS p, COUNT(DISTINCT v.cliente) AS q FROM ventas v JOIN venta_items i ON i.venta_id = v.id JOIN articulos a ON a.codigo = i.articulo JOIN clientes c ON c.codigo = v.cliente WHERE $rango AND v.tipo IN ('VEN','DEB') AND c.activo = 1 AND a.proveedor IN ('150','247','2','42') GROUP BY c.vendedor, a.proveedor")) {
        $k = Cod $x.ve; if ($V[$k]) { $V[$k].clientes[$EMP[[string]$x.p]] = [int]$V[$k].clientes[$EMP[[string]$x.p]] + [int]$x.q }
    }
    foreach ($x in (Invoke-PanelSql "SELECT v.vendedor AS ve, SUM(CASE WHEN v.tipo IN ('VEN','DEB') THEN v.neto ELSE 0 END) AS n, SUM(CASE WHEN v.tipo = 'DEV-RE' THEN ABS(v.neto) ELSE 0 END) AS r FROM ventas v WHERE $rango GROUP BY v.vendedor")) {
        $k = Cod $x.ve; if ($V[$k]) { $V[$k].vendido += [double]$x.n; $V[$k].rechazado += [double]$x.r }
    }
    foreach ($k in @($V.Keys)) {
        $r = $V[$k]; foreach ($e in @($r.venta.Keys)) { $r.venta[$e] = [math]::Round($r.venta[$e]) }
        $r.vendido = [math]::Round($r.vendido); $r.rechazado = [math]::Round($r.rechazado)
    }
    $meses[$m] = [ordered]@{ corte=$corte.ToString('yyyy-MM-dd'); habTrans=(Habiles $ini $corte); habTotal=(Habiles $ini $fin); objetivos=$obj; vendedores=@($V.Values) }
    $tot = ($V.Values | ForEach-Object { $_.venta.Values } | Measure-Object -Sum).Sum
    Write-Log "$m al $($corte.ToString('dd/MM')): $($V.Count) vendedores, venta `$$([math]::Round($tot/1e6,1))M, $($meses[$m].habTrans)/$($meses[$m].habTotal) dias habiles"
}
if ($meses.Count -eq 0) { throw "Sin meses para mostrar." }
$out = [ordered]@{ generadoEn=(Get-Date).ToString("yyyy-MM-ddTHH:mm:sszzz"); esquema=$priv.esquema; supervisores=$priv.supervisores; meses=$meses }
if (-not (Test-Path $DocsDir)) { New-Item -ItemType Directory -Path $DocsDir -Force | Out-Null }
[IO.File]::WriteAllText($outPath, (ConvertTo-Json -InputObject $out -Depth 12 -Compress), $u8)
Copy-Item $TemplatePath (Join-Path $DocsDir "index.html") -Force
Write-Log "Guardado: $outPath"
