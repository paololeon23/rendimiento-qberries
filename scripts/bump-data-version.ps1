# Sube js/data-version.json para que la UI detecte días nuevos sola.
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$outJs = Join-Path $root 'js\historial-data.js'
$verPath = Join-Path $root 'js\data-version.json'

$v = 1
$dias = @()
$semana = 0
if (Test-Path $verPath) {
  try {
    $old = Get-Content -Raw -Encoding UTF8 $verPath | ConvertFrom-Json
    if ($old.v) { $v = [int]$old.v + 1 }
  } catch {}
}

if (Test-Path $outJs) {
  $txt = [IO.File]::ReadAllText($outJs)
  $m = [regex]::Match($txt, 'semanaActual:(\d+)')
  if ($m.Success) { $semana = [int]$m.Groups[1].Value }
  $dm = [regex]::Match($txt, 'dias:\[([^\]]*)\]')
  if ($dm.Success) {
    $dias = @([regex]::Matches($dm.Groups[1].Value, '"(\d{4}-\d{2}-\d{2})"') | ForEach-Object { $_.Groups[1].Value })
  }
}

$payload = [ordered]@{
  v         = $v
  updated   = (Get-Date).ToString('o')
  semana    = $semana
  diasCount = $dias.Count
  lastDia   = $(if ($dias.Count) { $dias[-1] } else { '' })
  dias      = @($dias)
}
$json = ($payload | ConvertTo-Json -Compress)
[IO.File]::WriteAllText($verPath, $json, (New-Object System.Text.UTF8Encoding $false))
Write-Host ('data-version v' + $v + ' · dias=' + $dias.Count + ' · last=' + $payload.lastDia)
