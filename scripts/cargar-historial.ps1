# Carga un Excel de cosecha y lo mezcla al historial fijo.
# Uso: deja el .xlsx en historial-in\ y corre:
#   powershell -File scripts\cargar-historial.ps1
# O pasa la ruta:
#   powershell -File scripts\cargar-historial.ps1 -Path "C:\ruta\SEMANA.xlsx"
param(
  [string]$Path = '',
  [int]$Semana = 0,
  [string]$Hojas = '',
  [switch]$Reemplazar,
  # Por defecto carga TODAS las hojas. -Ultima = solo el día más reciente.
  [switch]$Ultima
)
$ErrorActionPreference = 'Stop'

$root = Split-Path -Parent $PSScriptRoot
$inDir = Join-Path $root 'historial-in'
$tmp = Join-Path $root '.tmp-semana'
$unzip = Join-Path $tmp 'unzip'
$outJs = Join-Path $root 'js\historial-data.js'
$jsonPath = Join-Path $root 'js\historial.json'
Add-Type -AssemblyName System.IO.Compression.FileSystem

New-Item -ItemType Directory -Force -Path $inDir, $tmp | Out-Null

function Bloque-DeCarpeta([string]$full) {
  # Carpeta (historial-in\Licapa II) o nombre del archivo (copia en .tmp-xlsx-load)
  $parent = Split-Path -Leaf (Split-Path -Parent $full)
  $file = Split-Path -Leaf $full
  $probe = "$parent|$file"
  if ($probe -match '(?i)licapa\s*(ii|2)\b') { return 'ii' }
  if ($probe -match '(?i)licapa\s*(i|1)\b') { return 'i' }
  return ''
}

function Read-ZipText($zip, [string]$name, [int]$maxChars = 0) {
  $entry = $zip.GetEntry($name)
  if (-not $entry) { return $null }
  $reader = New-Object IO.StreamReader($entry.Open())
  try {
    if ($maxChars -le 0) { return $reader.ReadToEnd() }
    $sb = New-Object System.Text.StringBuilder
    $buf = New-Object char[] 8192
    while ($sb.Length -lt $maxChars) {
      $want = [Math]::Min(8192, $maxChars - $sb.Length)
      $n = $reader.Read($buf, 0, $want)
      if ($n -le 0) { break }
      [void]$sb.Append($buf, 0, $n)
    }
    return $sb.ToString()
  } finally { $reader.Close() }
}

$xlsx = $null
if ($Path -and (Test-Path -LiteralPath $Path)) {
  $xlsx = Get-Item -LiteralPath $Path
} else {
  $xlsx = @(
    (Join-Path $inDir 'Licapa I\LICAPA I.xlsx'),
    (Join-Path $inDir 'Licapa II\LICAPA II.xlsx')
  ) | Where-Object { Test-Path -LiteralPath $_ } | ForEach-Object { Get-Item -LiteralPath $_ } |
    Sort-Object LastWriteTime -Descending |
    Select-Object -First 1
}
if (-not $xlsx) {
  Write-Host 'Pon el Excel en historial-in\Licapa I o historial-in\Licapa II.'
  exit 1
}
$bloqueExcel = Bloque-DeCarpeta $xlsx.FullName

Write-Host ('Excel: ' + $xlsx.FullName + $(if ($bloqueExcel) { ' · Licapa ' + $bloqueExcel.ToUpper() } else { '' }))
$zip = [IO.Compression.ZipFile]::OpenRead($xlsx.FullName)
$wbXml = Read-ZipText $zip 'xl/workbook.xml'
$relsXml = Read-ZipText $zip 'xl/_rels/workbook.xml.rels'
$sheetIds = [regex]::Matches($wbXml, '<sheet\b[^>]*r:id="(?<id>[^"]+)"')
if (-not $sheetIds.Count) {
  $zip.Dispose()
  Write-Host 'No hay hojas en el Excel.'
  exit 1
}
function Sheet-Target([string]$id, [int]$index) {
  $rel = [regex]::Match($relsXml, 'Id="' + [regex]::Escape($id) + '"[^>]*Target="(?<t>[^"]+)"')
  if (-not $rel.Success) {
    $rel = [regex]::Match($relsXml, 'Target="(?<t>[^"]+)"[^>]*Id="' + [regex]::Escape($id) + '"')
  }
  $t = ($rel.Groups['t'].Value -replace '\\', '/')
  if ($t -match '^\.\./') { $t = $t -replace '^\.\./', '' }
  if ($t -and $t -notmatch '^xl/') { $t = 'xl/' + $t.TrimStart('/') }
  if (-not $t) { $t = 'xl/worksheets/sheet' + $index + '.xml' }
  return $t
}

$isoWeek = {
  param($iso)
  $d = [DateTime]::ParseExact($iso, 'yyyy-MM-dd', $null)
  $cal = [Globalization.CultureInfo]::InvariantCulture.Calendar
  return $cal.GetWeekOfYear($d, [Globalization.CalendarWeekRule]::FirstFourDayWeek, [DayOfWeek]::Monday)
}

$hojaSet = @{}
foreach ($h in ($Hojas -split '[^0-9]+')) {
  if ($h) { $hojaSet[[int]$h] = 1 }
}
$targets = @()
$targetNames = @()
if ($hojaSet.Count) {
  $si = 0
  foreach ($tag in [regex]::Matches($wbXml, '<sheet\b[^>]*>')) {
    $si++
    $nm = [regex]::Match($tag.Value, 'name="([^"]+)"')
    $idm = [regex]::Match($tag.Value, 'r:id="([^"]+)"')
    $num = 0
    if ($nm.Success -and $nm.Groups[1].Value -match '(?i)hoja\s*(\d+)') { $num = [int]$Matches[1] }
    if (-not $num) { $num = $si }
    if (-not $hojaSet.ContainsKey($num)) { continue }
    $targets += (Sheet-Target $idm.Groups[1].Value $si)
    $targetNames += $nm.Groups[1].Value
    $hojaSet.Remove($num)
  }
  if ($hojaSet.Count) {
    Write-Host ('No encontré: ' + (($hojaSet.Keys | Sort-Object) -join ', '))
  }
  Write-Host ('Solo estas hojas: ' + ($targetNames -join ', '))
} else {
  for ($si = 0; $si -lt $sheetIds.Count; $si++) {
    $targets += (Sheet-Target $sheetIds[$si].Groups['id'].Value ($si + 1))
  }
  if ($Semana) {
    Write-Host ('Semana ' + $Semana + ' · reviso ' + $targets.Count + ' hojas')
  } elseif ($Ultima) {
    $targets = @($targets[$targets.Count - 1])
    Write-Host ('Solo última hoja: ' + $targets[0] + ' de ' + $sheetIds.Count)
  } else {
    Write-Host ('Todas las hojas: ' + $targets.Count + ' (automático · historial completo del Excel)')
  }
}
$ssXml = Read-ZipText $zip 'xl/sharedStrings.xml'
$ss = @()
if ($ssXml) {
  $ssHits = [regex]::Matches($ssXml, '<t[^>]*>(?<t>[\s\S]*?)</t>')
  $ss = New-Object string[] $ssHits.Count
  for ($i = 0; $i -lt $ssHits.Count; $i++) {
    $ss[$i] = [System.Net.WebUtility]::HtmlDecode($ssHits[$i].Groups['t'].Value)
  }
}

$people = @{}
$daySet = @{}

# Sin -Semana: solo la última hoja. Con -Semana: los días de esa semana.
foreach ($target in $targets) {
  if ($Semana) {
    $peekXml = Read-ZipText $zip $target 160000
    $serialPeek = 0.0
    $fechaPeek = ''
    $keep = $false
    foreach ($pm in [regex]::Matches($peekXml, '<c r="K\d+"[^>]*>\s*<v>(?<v>[^<]+)</v>')) {
      if (-not [double]::TryParse($pm.Groups['v'].Value, [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$serialPeek)) { continue }
      if ($serialPeek -le 40000) { continue }
      $fechaPeek = [DateTime]::FromOADate($serialPeek).ToString('yyyy-MM-dd')
      if ((& $isoWeek $fechaPeek) -eq $Semana) { $keep = $true }
      break
    }
    if (-not $keep) { continue }
    $sheetXml = Read-ZipText $zip $target
    if (-not $sheetXml) { continue }
    Write-Host ('Hoja ' + $target + ' · ' + $fechaPeek)
  } else {
    $sheetXml = Read-ZipText $zip $target
    if (-not $sheetXml) { continue }
    Write-Host ('Hoja ' + $target + ' ...')
  }
  $rows = $sheetXml.Split([string[]]@('<row'), [StringSplitOptions]::None)
  $n = 0
  foreach ($chunk in $rows) {
    # Produccion exporta "<row  r=...>" (doble espacio); SEMANA usa "<row r=...>"
    if ($chunk -notmatch '^\s*r="(?<rn>\d+)"') { continue }
    $rn = [int]$Matches['rn']
    if ($rn -lt 2) { continue }
    $ci = ''
    $fecha = ''
    $grupo = ''
    $ape = ''
    $nom = ''
    $huerto = ''
    $variedad = ''
    # Atributos en cualquier orden + sharedStrings o inlineStr
    foreach ($m in [regex]::Matches($chunk, '<c\b(?<a>[^>]*)>(?<inner>[\s\S]*?)</c>')) {
      $attrs = $m.Groups['a'].Value
      if ($attrs -notmatch 'r="(?<r>[A-Z]+)(?<row>\d+)"') { continue }
      $col = $Matches['r']
      $inner = $m.Groups['inner'].Value
      $val = ''
      if ($inner -match '<v>(?<v>[^<]*)</v>') { $val = $Matches['v'] }
      $txt = $val
      if ($attrs -match 't="inlineStr"' -or $inner -match '<is>') {
        if ($inner -match '<t[^>]*>(?<t>[\s\S]*?)</t>') {
          $txt = [System.Net.WebUtility]::HtmlDecode($Matches['t'])
        } else { $txt = '' }
      } elseif ($attrs -match 't="s"') {
        $idx = 0
        if ([int]::TryParse($val, [ref]$idx) -and $idx -ge 0 -and $idx -lt $ss.Count) { $txt = $ss[$idx] } else { $txt = '' }
      }
      switch ($col) {
        'B' { if ($txt) { $huerto = $txt.Trim() } }
        'E' { if ($txt) { $variedad = $txt.Trim() } }
        'F' { $grupo = $txt }
        'G' {
          if (-not $ci) {
            $d = ($txt -replace '\D', '')
            if ($d.Length -ge 7) { $ci = $d }
          }
        }
        'H' {
          $d = ($txt -replace '\D', '')
          if ($d.Length -ge 7) { $ci = $d }
        }
        'I' { $ape = $txt }
        'J' { $nom = $txt }
        'K' {
          $serial = 0.0
          if ([double]::TryParse($val, [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$serial) -and $serial -gt 40000) {
            $fecha = [DateTime]::FromOADate($serial).ToString('yyyy-MM-dd')
          } elseif ($txt -match '(\d{4})-(\d{2})-(\d{2})') {
            $fecha = $Matches[0]
          }
        }
      }
    }
    if (-not $ci -or -not $fecha) { continue }
    if ($Semana -and ((& $isoWeek $fecha) -ne $Semana)) { continue }
    if ($ci.Length -gt 9) { $ci = $ci.Substring(0, 9) }
    if ($ci.Length -ge 7 -and $ci.Length -lt 8) { $ci = $ci.PadLeft(8, '0') }
    $daySet[$fecha] = 1
    if (-not $people.ContainsKey($ci)) {
      $people[$ci] = @{ n = (($ape, $nom) | Where-Object { $_ }) -join ' '; x = @{} }
    } elseif (-not $people[$ci].n -and ($ape -or $nom)) {
      $people[$ci].n = (($ape, $nom) | Where-Object { $_ }) -join ' '
    }
    $lic = ([string]$grupo) -replace '(?i)^grupo\s+', ''
    # Variedad manda el bloque (Magica=ii, Sekoya=i), aunque el archivo esté en la otra carpeta
    $bloqueFila = $bloqueExcel
    if ($variedad -match '(?i)magic') { $bloqueFila = 'ii' }
    elseif ($variedad -match '(?i)sekoya') { $bloqueFila = 'i' }
    elseif ($huerto -match '(?i)licapa\s*(ii|2)\b') { $bloqueFila = 'ii' }
    elseif ($huerto -match '(?i)licapa\s*(i|1)\b' -or $huerto -match '(?i)^licapa$') { $bloqueFila = 'i' }
    if (-not $people[$ci].x.ContainsKey($fecha)) {
      $people[$ci].x[$fecha] = @{ c = 0; g = $lic; h = ''; v = ''; b = $bloqueFila }
    }
    $people[$ci].x[$fecha].c += 1
    if ($lic) { $people[$ci].x[$fecha].g = $lic }
    if ($huerto) { $people[$ci].x[$fecha].h = $huerto }
    if ($variedad) { $people[$ci].x[$fecha].v = $variedad }
    if ($bloqueFila) { $people[$ci].x[$fecha].b = $bloqueFila }
    $n++
  }
  Write-Host ('  filas utiles=' + $n)
}
$zip.Dispose()

$newDias = @($daySet.Keys | Sort-Object)
if (-not $newDias.Count) {
  Write-Host 'No leí fechas en ese Excel. Revisa que tenga CI y fecha.'
  exit 1
}
Write-Host ('Fechas nuevas/chancadas: ' + ($newDias -join ', ') + ' · personas=' + $people.Count)

# Mezcla con el snapshot actual (no borra días viejos)
$merged = @{}
$oldDias = @()
if (-not $Reemplazar -and (Test-Path $jsonPath)) {
  $old = Get-Content -Raw -Encoding UTF8 $jsonPath | ConvertFrom-Json
  $oldDias = @($old.dias)
  if ($old.personas) {
    $props = $old.personas.PSObject.Properties
    foreach ($prop in $props) {
      $dni = $prop.Name
      $src = $prop.Value
      $x = @{}
      if ($src.dias) {
        foreach ($dp in $src.dias.PSObject.Properties) {
          $day = $dp.Value
          $b = [string]$day.bloque
          if (-not $b) { $b = 'i' }
          $x[$dp.Name] = @{
            c = [int]$day.jarras
            g = [string]$day.lic
            j = [string]$day.jefe
            h = [string]$day.huerto
            v = [string]$day.variedad
            b = $b
          }
        }
      }
      $merged[$dni] = @{ n = [string]$src.nombre; x = $x }
    }
  }
}
if (-not $Reemplazar -and -not $merged.Count -and (Test-Path $outJs)) {
  $rawOld = [IO.File]::ReadAllText($outJs)
  $jsonOld = $rawOld -replace '(?s)^window\.QB=window\.QB\|\|\{\};\s*QB\.historialData=', ''
  $jsonOld = $jsonOld.Trim().TrimEnd(';')
  $jsonOld = $jsonOld -replace 'semanaActual:', '"semanaActual":' -replace 'dias:', '"dias":' -replace ',p:', ',"p":' -replace 'bloque:', '"bloque":' -replace 'fijo:', '"fijo":'
  $packOld = $jsonOld | ConvertFrom-Json
  $oldDias = @($packOld.dias)
  if ($packOld.p) {
    foreach ($prop in $packOld.p.PSObject.Properties) {
      $x = @{}
      if ($prop.Value.x) {
        foreach ($dp in $prop.Value.x.PSObject.Properties) {
          $arr = @($dp.Value)
          $x[$dp.Name] = @{
            c = $(if ($arr.Count -gt 0) { [int]$arr[0] } else { 0 })
            g = $(if ($arr.Count -gt 1) { [string]$arr[1] } else { '' })
            j = $(if ($arr.Count -gt 2) { [string]$arr[2] } else { '' })
            h = $(if ($arr.Count -gt 3) { [string]$arr[3] } else { '' })
            v = $(if ($arr.Count -gt 4) { [string]$arr[4] } else { '' })
            b = $(if ($arr.Count -gt 5 -and $arr[5]) { [string]$arr[5] } else { 'i' })
          }
        }
      }
      $merged[$prop.Name] = @{ n = [string]$prop.Value.n; x = $x }
    }
  }
}

foreach ($kv in $people.GetEnumerator()) {
  $dni = $kv.Key
  if (-not $merged.ContainsKey($dni)) {
    $merged[$dni] = @{ n = $kv.Value.n; x = @{} }
  } elseif ($kv.Value.n -and ($merged[$dni].n -match 'S/N|^\(|^\d+$' -or -not $merged[$dni].n)) {
    $merged[$dni].n = $kv.Value.n
  }
  foreach ($dk in $kv.Value.x.Keys) {
    $merged[$dni].x[$dk] = $kv.Value.x[$dk]
  }
}

# -Semana solo filtra qué hojas se LEEN. Nunca borra días más nuevos ya cargados.
$dias = @($oldDias + $newDias | Select-Object -Unique | Sort-Object)
$maxW = 0
foreach ($f in $dias) {
  $w = & $isoWeek $f
  if ($w -gt $maxW) { $maxW = $w }
}
$todayW = & $isoWeek ([DateTime]::Today.ToString('yyyy-MM-dd'))
$semanaActual = $maxW
if ($todayW -gt $semanaActual) { $semanaActual = $todayW }

$sb = New-Object System.Text.StringBuilder
[void]$sb.AppendLine('window.QB=window.QB||{};')
[void]$sb.Append('QB.historialData={bloque:"i",semanaActual:' + $semanaActual + ',dias:')
$diasJson = ($dias | ForEach-Object { '"' + $_ + '"' }) -join ','
[void]$sb.Append('[' + $diasJson + '],p:{')
$firstP = $true
foreach ($kv in $merged.GetEnumerator()) {
  if (-not $firstP) { [void]$sb.Append(',') }
  $firstP = $false
  $nEsc = ($kv.Value.n -replace '\\', '\\' -replace '"', '\"')
  [void]$sb.Append('"' + $kv.Key + '":{n:"' + $nEsc + '",x:{')
  $firstD = $true
  foreach ($dk in ($kv.Value.x.Keys | Sort-Object)) {
    if (-not $firstD) { [void]$sb.Append(',') }
    $firstD = $false
    $rec = $kv.Value.x[$dk]
    $gEsc = ([string]$rec.g -replace '\\', '\\' -replace '"', '\"')
    $jEsc = ([string]$rec.j -replace '\\', '\\' -replace '"', '\"')
    $hEsc = ([string]$rec.h -replace '\\', '\\' -replace '"', '\"')
    $vEsc = ([string]$rec.v -replace '\\', '\\' -replace '"', '\"')
    $bEsc = ([string]$rec.b -replace '\\', '\\' -replace '"', '\"')
    if ($hEsc -or $vEsc -or $bEsc) {
      [void]$sb.Append('"' + $dk + '":[' + $rec.c + ',"' + $gEsc + '","' + $jEsc + '","' + $hEsc + '","' + $vEsc + '","' + $bEsc + '"]')
    } else {
      [void]$sb.Append('"' + $dk + '":[' + $rec.c + ',"' + $gEsc + '"]')
    }
  }
  [void]$sb.Append('}}')
}
[void]$sb.Append('}};')
[IO.File]::WriteAllText($outJs, $sb.ToString(), (New-Object System.Text.UTF8Encoding $false))
Write-Host ('dias totales=' + ($dias -join ', '))
Write-Host ('OK ' + $outJs)

& (Join-Path $PSScriptRoot 'freeze-historial.ps1')
& (Join-Path $PSScriptRoot 'bump-data-version.ps1')

Write-Host 'Listo. Recarga la app (o espera el auto-refresh).'
