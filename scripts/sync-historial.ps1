# Sincroniza historial-in\Licapa I\LICAPA I.xlsx y Licapa II\LICAPA II.xlsx
# Valida TODAS las hojas (fecha + bloque). Solo carga las que aún no están
# en el historial para ese bloque. Las ya validadas no se vuelven a cargar.
# Uso:
#   powershell -NoProfile -ExecutionPolicy Bypass -File scripts\sync-historial.ps1
#   powershell -NoProfile -ExecutionPolicy Bypass -File scripts\sync-historial.ps1 -Force
param([switch]$Force)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$loader = Join-Path $PSScriptRoot 'cargar-historial.ps1'
$outJs = Join-Path $root 'js\historial-data.js'
$tmp = Join-Path $root '.tmp-xlsx-load'
New-Item -ItemType Directory -Force -Path $tmp | Out-Null

$vistoPath = Join-Path $tmp 'visto.txt'
$visto = @{}
if (Test-Path $vistoPath) {
  foreach ($line in @(Get-Content -LiteralPath $vistoPath)) {
    $parts = $line.Split('|')
    if ($parts.Count -eq 2) { $visto[$parts[0]] = [int64]$parts[1] }
  }
}
function Save-Visto {
  $lines = foreach ($k in $visto.Keys) { $k + '|' + $visto[$k] }
  [IO.File]::WriteAllLines($vistoPath, @($lines))
}
$dirs = @(
  (Join-Path $root 'historial-in\Licapa I'),
  (Join-Path $root 'historial-in\Licapa II')
)

function Get-FechasBloque([string]$outJs) {
  $yaI = @{}
  $yaII = @{}
  if (-not (Test-Path $outJs)) { return @{ i = $yaI; ii = $yaII } }
  $fs = [IO.File]::Open($outJs, 'Open', 'Read', 'ReadWrite')
  $sr = New-Object IO.StreamReader($fs)
  $all = $sr.ReadToEnd()
  $sr.Close()
  foreach ($m in [regex]::Matches($all, '"(\d{4}-\d{2}-\d{2})":\[[^\]]*?,"i"\]')) { $yaI[$m.Groups[1].Value] = 1 }
  foreach ($m in [regex]::Matches($all, '"(\d{4}-\d{2}-\d{2})":\[[^\]]*?,"ii"\]')) { $yaII[$m.Groups[1].Value] = 1 }
  return @{ i = $yaI; ii = $yaII }
}

function Get-HojasACargar([string]$path, [string]$outJs, [string]$bloqueHint = '') {
  Add-Type -AssemblyName System.IO.Compression.FileSystem
  $map = Get-FechasBloque $outJs
  $yaI = $map.i
  $yaII = $map.ii
  $vacio = (-not $yaI.Count -and -not $yaII.Count)
  if ($vacio) {
    Write-Host '  historial vacío · cargo TODAS las hojas del Excel'
  }
  $zip = [IO.Compression.ZipFile]::OpenRead($path)
  $nums = New-Object System.Collections.Generic.List[int]
  $okN = 0
  $faltaN = 0
  $sinN = 0
  try {
    $wbE = $zip.GetEntry('xl/workbook.xml')
    $rr = New-Object IO.StreamReader($wbE.Open()); $wbXml = $rr.ReadToEnd(); $rr.Close()
    $relE = $zip.GetEntry('xl/_rels/workbook.xml.rels')
    $rr = New-Object IO.StreamReader($relE.Open()); $relsXml = $rr.ReadToEnd(); $rr.Close()
    $sheetIndex = 0
    foreach ($tag in [regex]::Matches($wbXml, '<sheet\b[^>]*>')) {
      $sheetIndex++
      $nm = [regex]::Match($tag.Value, 'name="([^"]+)"').Groups[1].Value
      if ($nm -match '(?i)^_xlnm\.') { continue }
      $num = 0
      if ($nm -match '(?i)hoja\s*(\d+)') { $num = [int]$Matches[1] }
      if (-not $num) { $num = $sheetIndex }
      $id = [regex]::Match($tag.Value, 'r:id="([^"]+)"').Groups[1].Value
      $rel = [regex]::Match($relsXml, 'Id="' + [regex]::Escape($id) + '"[^>]*Target="([^"]+)"')
      if (-not $rel.Success) { $rel = [regex]::Match($relsXml, 'Target="([^"]+)"[^>]*Id="' + [regex]::Escape($id) + '"') }
      $t = ($rel.Groups[1].Value -replace '\\', '/')
      if ($t -notmatch '^xl/') { $t = 'xl/' + $t.TrimStart('/') }
      $e = $zip.GetEntry($t)
      if (-not $e) { continue }
      $sr = New-Object IO.StreamReader($e.Open())
      $buf = New-Object char[] 160000
      $n = $sr.Read($buf, 0, 160000)
      $sr.Close()
      $head = -join $buf[0..([Math]::Max(0, $n - 1))]
      $serial = 0.0
      $fecha = ''
      foreach ($pm in [regex]::Matches($head, '<c r="K\d+"[^>]*>\s*<v>([^<]+)</v>')) {
        if ([double]::TryParse($pm.Groups[1].Value, [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$serial) -and $serial -gt 40000) {
          $fecha = [DateTime]::FromOADate($serial).ToString('yyyy-MM-dd')
          break
        }
      }
      if (-not $fecha) { $sinN++; continue }
      $sheetText = $head
      $srAll = New-Object IO.StreamReader($e.Open())
      try { $sheetText = $srAll.ReadToEnd() } finally { $srAll.Close() }
      $hasMagic = $sheetText -match '(?i)magic'
      $hasSekoya = $sheetText -match '(?i)sekoya'
      $bloque = $bloqueHint
      if ($hasMagic -and $hasSekoya) { $bloque = 'mix' }
      elseif ($hasMagic) { $bloque = 'ii' }
      elseif ($hasSekoya) { $bloque = 'i' }
      elseif (-not $bloque) { $bloque = 'mix' }
      $yaCargada = $false
      if ($bloque -eq 'mix') { $yaCargada = $yaI.ContainsKey($fecha) -and $yaII.ContainsKey($fecha) }
      elseif ($bloque -eq 'ii') { $yaCargada = $yaII.ContainsKey($fecha) }
      else { $yaCargada = $yaI.ContainsKey($fecha) }
      if (-not $vacio -and $yaCargada) {
        $okN++
        continue
      }
      $faltaN++
      $nums.Add($num)
      Write-Host ('  FALTA Hoja ' + $num + ' · ' + $fecha + ' · ' + $bloque)
    }
  } finally { $zip.Dispose() }
  Write-Host ('  validadas=' + $okN + ' faltan=' + $faltaN + ' sin_fecha=' + $sinN)
  return (($nums | Select-Object -Unique) -join ',')
}

function Copy-Shared([string]$src, [string]$dst) {
  $fs = [IO.File]::Open($src, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite)
  try {
    $out = [IO.File]::Create($dst)
    try { $fs.CopyTo($out) } finally { $out.Close() }
  } finally { $fs.Close() }
}

$ran = 0
foreach ($dir in $dirs) {
  if (-not (Test-Path $dir)) { continue }
  # Un solo libro por bloque. Crece hoja por hoja: LICAPA I.xlsx y LICAPA II.xlsx.
  $leaf = Split-Path $dir -Leaf
  $nombre = if ($leaf -match '(?i)ii|2') { 'LICAPA II.xlsx' } else { 'LICAPA I.xlsx' }
  $uno = Get-Item -LiteralPath (Join-Path $dir $nombre) -ErrorAction SilentlyContinue
  $list = @()
  if ($uno -and $uno.Name -notlike '~$*') { $list = @($uno) }
  if (-not $list.Count) {
    Write-Host ('Sin Excel · ' + (Split-Path $dir -Leaf))
    continue
  }
  $pending = @($list | Where-Object {
      $Force -or -not $visto.ContainsKey($_.FullName) -or $_.LastWriteTime.Ticks -gt [int64]$visto[$_.FullName]
    })
  if (-not $pending.Count) {
    Write-Host ('OK al día · ' + (Split-Path $dir -Leaf) + ' · ' + $list[-1].Name)
    continue
  }
  foreach ($xlsx in $pending) {
    Write-Host ('SYNC · ' + $xlsx.Directory.Name + ' · ' + $xlsx.Name)
    $dest = Join-Path $tmp $xlsx.Name
    Copy-Shared $xlsx.FullName $dest
    $bloqueHint = if ($leaf -match '(?i)ii|2') { 'ii' } else { 'i' }
    $hojas = Get-HojasACargar $dest $outJs $bloqueHint
    if (-not $hojas) {
      Write-Host ('  sin hojas nuevas · ' + $xlsx.Name)
      $visto[$xlsx.FullName] = $xlsx.LastWriteTime.Ticks
      Save-Visto
      continue
    }
    Write-Host ('  hojas a cargar: ' + $hojas)
    & powershell -NoProfile -ExecutionPolicy Bypass -File $loader -Path $dest -Hojas $hojas
    if ($LASTEXITCODE -ne 0) { throw ('Falló carga: ' + $xlsx.FullName) }
    $ran++
    $visto[$xlsx.FullName] = $xlsx.LastWriteTime.Ticks
    Save-Visto
  }
}
$bump = Join-Path $PSScriptRoot 'bump-data-version.ps1'
if (-not $ran) {
  Write-Host 'Nada nuevo que cargar.'
  if (-not (Test-Path (Join-Path $root 'js\data-version.json'))) {
    & $bump
  }
} else {
  Write-Host ('Listo · ' + $ran + ' Excel(s) sincronizado(s). La UI toma los días nuevos sola.')
}
