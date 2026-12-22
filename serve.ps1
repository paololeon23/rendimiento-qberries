# Servidor local + sync automático + upload Excel desde la UI.
# Uso: powershell -NoProfile -ExecutionPolicy Bypass -File .\serve.ps1
$ErrorActionPreference = 'Stop'
$Port = 8790
$Root = $PSScriptRoot
$SyncScript = Join-Path $Root 'scripts\sync-historial.ps1'
$BumpScript = Join-Path $Root 'scripts\bump-data-version.ps1'

function Get-MimeType([string]$Path) {
  switch -Regex ([IO.Path]::GetExtension($Path)) {
    '\.html$' { return 'text/html; charset=utf-8' }
    '\.css$' { return 'text/css; charset=utf-8' }
    '\.js$' { return 'application/javascript; charset=utf-8' }
    '\.json$' { return 'application/json; charset=utf-8' }
    '\.png$' { return 'image/png' }
    '\.svg$' { return 'image/svg+xml' }
    default { return 'application/octet-stream' }
  }
}

function Get-ExcelDateRange([string]$Path) {
  Add-Type -AssemblyName System.IO.Compression.FileSystem
  $dates = New-Object 'System.Collections.Generic.HashSet[string]'
  $zip = [IO.Compression.ZipFile]::OpenRead($Path)
  try {
    foreach ($entry in $zip.Entries) {
      if ($entry.FullName -notmatch '^xl/worksheets/sheet\d+\.xml$') { continue }
      $sr = New-Object IO.StreamReader($entry.Open())
      try { $xml = $sr.ReadToEnd() } finally { $sr.Close() }
      foreach ($m in [regex]::Matches($xml, '<c\b[^>]*\br="K\d+"[^>]*>[\s\S]*?</c>')) {
        $cell = $m.Value
        $raw = ''
        if ($cell -match '<v>([^<]+)</v>') { $raw = $Matches[1] }
        elseif ($cell -match '<t[^>]*>([^<]+)</t>') { $raw = [System.Net.WebUtility]::HtmlDecode($Matches[1]) }
        if (-not $raw) { continue }
        $serial = 0.0
        if ([double]::TryParse($raw, [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$serial) -and $serial -gt 40000) {
          [void]$dates.Add([DateTime]::FromOADate($serial).ToString('yyyy-MM-dd'))
        } elseif ($raw -match '(\d{4})-(\d{2})-(\d{2})') {
          [void]$dates.Add($Matches[0])
        } elseif ($raw -match '^(\d{1,2})/(\d{1,2})/(\d{4})$') {
          [void]$dates.Add(('{0:d4}-{1:d2}-{2:d2}' -f [int]$Matches[3], [int]$Matches[2], [int]$Matches[1]))
        }
      }
    }
  } finally {
    $zip.Dispose()
  }
  $ordered = @($dates | Sort-Object)
  if (-not $ordered.Count) { return @{ desde = ''; hasta = ''; dias = @() } }
  return @{ desde = $ordered[0]; hasta = $ordered[-1]; dias = $ordered }
}

function Convert-DiasJson($Dias) {
  $list = @($Dias | Where-Object { $_ })
  return '[' + (($list | ForEach-Object { '"' + $_ + '"' }) -join ',') + ']'
}

function Write-UltimaCarga([string]$Archivo, [string]$Desde, [string]$Hasta, $Dias) {
  $path = Join-Path $Root 'js\ultima-carga.json'
  $json = '{"archivo":' + (ConvertTo-Json $Archivo -Compress) +
    ',"desde":' + (ConvertTo-Json $Desde -Compress) +
    ',"hasta":' + (ConvertTo-Json $Hasta -Compress) +
    ',"dias":' + (Convert-DiasJson $Dias) +
    ',"updated":' + (ConvertTo-Json ((Get-Date).ToString('o')) -Compress) + '}'
  [IO.File]::WriteAllText($path, $json, (New-Object System.Text.UTF8Encoding $false))
}

function Write-JsonResponse($res, [int]$code, $obj) {
  $json = ($obj | ConvertTo-Json -Compress -Depth 6)
  $bytes = [Text.Encoding]::UTF8.GetBytes($json)
  $res.StatusCode = $code
  $res.ContentType = 'application/json; charset=utf-8'
  $res.Headers['Cache-Control'] = 'no-store'
  $res.Headers['Access-Control-Allow-Origin'] = '*'
  $res.ContentLength64 = $bytes.Length
  $res.OutputStream.Write($bytes, 0, $bytes.Length)
  $res.Close()
}

function Get-HistorialStamp {
  $parts = @()
  foreach ($name in @('Licapa I\LICAPA I.xlsx', 'Licapa II\LICAPA II.xlsx')) {
    $p = Join-Path $Root ('historial-in\' + $name)
    if (Test-Path -LiteralPath $p) {
      $it = Get-Item -LiteralPath $p
      $parts += ($it.FullName + '|' + $it.LastWriteTimeUtc.Ticks + '|' + $it.Length)
    }
  }
  return ($parts -join ';')
}

$script:LastStamp = $null
$script:SyncBusy = $false
$script:LastSyncCheck = [datetime]::UtcNow

function Invoke-HistorialSync([string]$why) {
  if ($script:SyncBusy) { return }
  $script:SyncBusy = $true
  try {
    Write-Host ('[' + (Get-Date -Format 'HH:mm:ss') + '] sync · ' + $why)
    & powershell -NoProfile -ExecutionPolicy Bypass -File $SyncScript 2>&1 | ForEach-Object { Write-Host ('  ' + $_) }
    if (-not (Test-Path (Join-Path $Root 'js\data-version.json'))) {
      & powershell -NoProfile -ExecutionPolicy Bypass -File $BumpScript
    }
  } catch {
    Write-Host ('  ERROR sync: ' + $_.Exception.Message)
  } finally {
    $script:SyncBusy = $false
  }
}

function Maybe-SyncFromStamp {
  $now = [datetime]::UtcNow
  if (($now - $script:LastSyncCheck).TotalSeconds -lt 2) { return }
  $script:LastSyncCheck = $now
  $stamp = Get-HistorialStamp
  if (-not $stamp -or $stamp -eq $script:LastStamp) { return }
  Start-Sleep -Milliseconds 900
  $stamp2 = Get-HistorialStamp
  if ($stamp2 -ne $stamp) { return }
  $script:LastStamp = $stamp2
  Invoke-HistorialSync 'Excel actualizado'
}

function Handle-Upload($req, $res) {
  if ($req.HttpMethod -eq 'OPTIONS') {
    $res.StatusCode = 204
    $res.Headers['Access-Control-Allow-Origin'] = '*'
    $res.Headers['Access-Control-Allow-Methods'] = 'POST, OPTIONS'
    $res.Headers['Access-Control-Allow-Headers'] = 'Content-Type, X-File-Name'
    $res.Close()
    return
  }
  if ($req.HttpMethod -ne 'POST') {
    Write-JsonResponse $res 405 @{ error = 'Usa POST' }
    return
  }

  $rawName = [string]$req.Headers['X-File-Name']
  if ([string]::IsNullOrWhiteSpace($rawName)) { $rawName = 'carga.xlsx' }
  $safeName = [IO.Path]::GetFileName($rawName) -replace '[^\w\.\- áéíóúÁÉÍÓÚñÑ]', '_'
  if ($safeName -notmatch '(?i)\.(xlsx|xlsm)$') { $safeName = $safeName + '.xlsx' }
  $len = [int64]$req.ContentLength64
  if ($len -le 0) {
    Write-JsonResponse $res 400 @{ error = 'Archivo vacío' }
    return
  }
  if ($len -gt 400MB) {
    Write-JsonResponse $res 413 @{ error = 'Excel demasiado grande (máx 400 MB)' }
    return
  }

  $tmp = Join-Path $Root ('.tmp-xlsx-load\upload-' + [guid]::NewGuid().ToString('N') + '.xlsx')
  New-Item -ItemType Directory -Force -Path (Split-Path $tmp) | Out-Null
  $fs = [IO.File]::Create($tmp)
  try {
    $req.InputStream.CopyTo($fs)
  } finally {
    $fs.Close()
  }

  # Validar que sea zip/xlsx
  $okZip = $false
  try {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $z = [IO.Compression.ZipFile]::OpenRead($tmp)
    $z.Dispose()
    $okZip = $true
  } catch {
    $okZip = $false
  }
  if (-not $okZip) {
    Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue
    Write-JsonResponse $res 400 @{ error = 'No parece un .xlsx válido' }
    return
  }

  Write-Host ('[' + (Get-Date -Format 'HH:mm:ss') + '] upload · ' + $safeName + ' · ' + $len + ' bytes')

  $desde = ''
  $hasta = ''
  $dias = @()
  try {
    $rango = Get-ExcelDateRange $tmp
    $desde = [string]$rango.desde
    $hasta = [string]$rango.hasta
    $dias = @($rango.dias)
  } catch {
    Write-Host ('  aviso fechas: ' + $_.Exception.Message)
  }
  $archivo = [IO.Path]::GetFileName($rawName)
  Write-UltimaCarga $archivo $desde $hasta $dias

  $loader = Join-Path $Root 'scripts\cargar-historial.ps1'
  try {
    & powershell -NoProfile -ExecutionPolicy Bypass -File $loader -Path $tmp 2>&1 | ForEach-Object { Write-Host ('  ' + $_) }
    if ($LASTEXITCODE -ne 0) { throw 'No se pudo leer el Excel' }
  } catch {
    Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue
    Write-JsonResponse $res 500 @{ error = 'No se pudo cargar el Excel' }
    return
  }
  Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue

  $script:LastStamp = $null
  Invoke-HistorialSync 'upload UI'
  $script:LastStamp = Get-HistorialStamp

  Write-JsonResponse $res 200 @{
    ok      = $true
    bloque  = 'auto'
    archivo = $archivo
    desde   = $desde
    hasta   = $hasta
    dias    = @($dias)
    bytes   = $len
    sync    = $true
  }
}

New-Item -ItemType Directory -Force -Path (Join-Path $Root 'js'), (Join-Path $Root '.tmp-xlsx-load') | Out-Null
if (-not (Test-Path (Join-Path $Root 'js\data-version.json'))) {
  & powershell -NoProfile -ExecutionPolicy Bypass -File $BumpScript
}

$listener = [System.Net.HttpListener]::new()
$prefix = "http://127.0.0.1:$Port/"
$listener.Prefixes.Add($prefix)
try {
  $listener.Start()
} catch {
  Write-Host 'No pude abrir el puerto. Cierra otra ventana serve.ps1 o cambia $Port.'
  throw
}

Write-Host ''
Write-Host ('Rendimiento · http://127.0.0.1:' + $Port + '/')
Write-Host 'Upload local · /api/upload · detecta Licapa I / II solo'
Write-Host 'Vigila historial-in\Licapa I y Licapa II'
Write-Host 'Ctrl+C para salir'
Write-Host ''

$script:LastStamp = Get-HistorialStamp
Invoke-HistorialSync 'arranque'

try {
  while ($listener.IsListening) {
    $ctxTask = $listener.GetContextAsync()
    while (-not $ctxTask.AsyncWaitHandle.WaitOne(500)) {
      Maybe-SyncFromStamp
    }
    Maybe-SyncFromStamp
    $ctx = $ctxTask.Result
    $req = $ctx.Request
    $res = $ctx.Response
    try {
      $path = $req.Url.AbsolutePath.TrimEnd('/')
      if ([string]::IsNullOrWhiteSpace($path)) { $path = '/' }

      if ($path -eq '/api/upload') {
        Handle-Upload $req $res
        continue
      }

      $rel = [Uri]::UnescapeDataString($path.TrimStart('/'))
      if ([string]::IsNullOrWhiteSpace($rel)) { $rel = 'carga.html' }
      if ($rel -eq 'carga') { $rel = 'carga.html' }
      $rel = $rel -replace '/', [IO.Path]::DirectorySeparatorChar
      if ($rel.Contains('..')) {
        $res.StatusCode = 400
        $res.Close()
        continue
      }
      $full = Join-Path $Root $rel
      if (-not (Test-Path -LiteralPath $full) -or (Get-Item -LiteralPath $full).PSIsContainer) {
        $res.StatusCode = 404
        $bytes = [Text.Encoding]::UTF8.GetBytes('404')
        $res.OutputStream.Write($bytes, 0, $bytes.Length)
        $res.Close()
        continue
      }
      $bytes = [IO.File]::ReadAllBytes($full)
      $res.ContentType = Get-MimeType $full
      $res.Headers['Cache-Control'] = 'no-store'
      $res.ContentLength64 = $bytes.Length
      $res.OutputStream.Write($bytes, 0, $bytes.Length)
      $res.Close()
    } catch {
      Write-Host ('  ERROR request: ' + $_.Exception.Message)
      try { $res.StatusCode = 500; $res.Close() } catch {}
    }
  }
} finally {
  try { $listener.Stop() } catch {}
  try { $listener.Close() } catch {}
}
