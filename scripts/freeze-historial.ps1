# Compacta historial-data.js → historial.json (sin padrón de jefes).
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$inJs = Join-Path $root 'js\historial-data.js'
$outJs = $inJs
$outJson = Join-Path $root 'js\historial.json'

if (-not (Test-Path $inJs)) {
  Write-Host 'No hay js\historial-data.js'
  exit 1
}

Write-Host 'Historial...'
$raw = [IO.File]::ReadAllText($inJs)
$json = $raw -replace '(?s)^window\.QB=window\.QB\|\|\{\};\s*QB\.historialData=', ''
$json = $json.Trim().TrimEnd(';')
$json = $json -replace 'semanaActual:', '"semanaActual":' -replace 'dias:', '"dias":' -replace ',p:', ',"p":' -replace 'bloque:', '"bloque":' -replace 'fijo:', '"fijo":'
$pack = $json | ConvertFrom-Json
$dias = @($pack.dias)
Write-Host ('dias=' + ($dias -join ', '))

$pJson = New-Object System.Text.StringBuilder
$jPretty = New-Object System.Text.StringBuilder
[void]$pJson.Append('{')
[void]$jPretty.AppendLine('{')
[void]$jPretty.AppendLine('  "semanaActual": ' + $pack.semanaActual + ',')
[void]$jPretty.AppendLine('  "fijo": true,')
[void]$jPretty.AppendLine('  "nota": "Snapshot Licapa I / II. Cada fila del Excel = 1 jarra (CI + fecha).",')
$diasLit = ($dias | ForEach-Object { '"' + $_ + '"' }) -join ', '
[void]$jPretty.AppendLine('  "dias": [' + $diasLit + '],')
[void]$jPretty.AppendLine('  "personas": {')

$firstP = $true
$nOk = 0
$props = $pack.p.PSObject.Properties
foreach ($prop in $props) {
  $dni = $prop.Name
  $src = $prop.Value
  $nombre = [string]$src.n
  $nEsc = ($nombre -replace '\\', '\\' -replace '"', '\"')
  if (-not $firstP) {
    [void]$pJson.Append(',')
    [void]$jPretty.AppendLine(',')
  }
  $firstP = $false
  [void]$pJson.Append('"' + $dni + '":{n:"' + $nEsc + '",x:{')
  [void]$jPretty.Append('    "' + $dni + '": {' + "`n" + '      "nombre": "' + $nEsc + '",' + "`n" + '      "dias": {')
  $firstD = $true
  $dayProps = $src.x.PSObject.Properties | Sort-Object Name
  foreach ($dp in $dayProps) {
    $fecha = $dp.Name
    $arr = @($dp.Value)
    $c = 0
    if ($arr.Count -gt 0) { $c = [int]$arr[0] }
    $lic = ''
    if ($arr.Count -gt 1) { $lic = [string]$arr[1] }
    $jefe = ''
    if ($arr.Count -gt 2 -and $arr[2]) { $jefe = [string]$arr[2] }
    $huerto = ''
    if ($arr.Count -gt 3) { $huerto = [string]$arr[3] }
    $variedad = ''
    if ($arr.Count -gt 4) { $variedad = [string]$arr[4] }
    $bloque = ''
    if ($arr.Count -gt 5) { $bloque = [string]$arr[5] }
    if (-not $bloque) { $bloque = 'i' }
    $gEsc = ($lic -replace '\\', '\\' -replace '"', '\"')
    $jEsc = ($jefe -replace '\\', '\\' -replace '"', '\"')
    $hEsc = ($huerto -replace '\\', '\\' -replace '"', '\"')
    $vEsc = ($variedad -replace '\\', '\\' -replace '"', '\"')
    $bEsc = ($bloque -replace '\\', '\\' -replace '"', '\"')
    if (-not $firstD) {
      [void]$pJson.Append(',')
      [void]$jPretty.Append(',')
    }
    $firstD = $false
    [void]$pJson.Append('"' + $fecha + '":[' + $c + ',"' + $gEsc + '","' + $jEsc + '","' + $hEsc + '","' + $vEsc + '","' + $bEsc + '"]')
    [void]$jPretty.Append("`n" + '        "' + $fecha + '": { "jarras": ' + $c + ', "lic": "' + $gEsc + '", "jefe": "' + $jEsc + '", "huerto": "' + $hEsc + '", "variedad": "' + $vEsc + '", "bloque": "' + $bEsc + '" }')
  }
  [void]$pJson.Append('}}')
  [void]$jPretty.Append("`n" + '      }' + "`n" + '    }')
  $nOk++
}
[void]$pJson.Append('}')
[void]$jPretty.AppendLine('')
[void]$jPretty.AppendLine('  }')
[void]$jPretty.Append('}')

$js = "window.QB=window.QB||{};`nQB.historialData={bloque:`"i`",semanaActual:" + $pack.semanaActual + ",fijo:1,dias:[" + $diasLit + "],p:" + $pJson.ToString() + "};"
[IO.File]::WriteAllText($outJs, $js, (New-Object System.Text.UTF8Encoding $false))
[IO.File]::WriteAllText($outJson, $jPretty.ToString(), (New-Object System.Text.UTF8Encoding $false))
Write-Host ('personas=' + $nOk)
Write-Host ('OK ' + $outJs)
Write-Host ('OK ' + $outJson)
