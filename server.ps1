param(
  [int]$Port = 8080,
  [string]$ExcelPath = (Join-Path $PSScriptRoot 'Encuestas Avanza.xlsx'),
  [switch]$JsonOnly
)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem
[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
$OutputEncoding = [Text.UTF8Encoding]::new($false)

function Remove-Diacritics {
  param([string]$Text)
  if ([string]::IsNullOrWhiteSpace($Text)) { return '' }
  $normalized = $Text.Normalize([Text.NormalizationForm]::FormD)
  $builder = New-Object Text.StringBuilder
  foreach ($ch in $normalized.ToCharArray()) {
    if ([Globalization.CharUnicodeInfo]::GetUnicodeCategory($ch) -ne [Globalization.UnicodeCategory]::NonSpacingMark) {
      [void]$builder.Append($ch)
    }
  }
  return ($builder.ToString().Normalize([Text.NormalizationForm]::FormC).ToLowerInvariant() -replace '\s+', ' ').Trim()
}

function Convert-ToNumber {
  param($Value)
  if ($null -eq $Value -or [string]::IsNullOrWhiteSpace([string]$Value)) { return 0 }
  $text = ([string]$Value).Replace(',', '.')
  $number = 0.0
  if ([double]::TryParse($text, [Globalization.NumberStyles]::Any, [Globalization.CultureInfo]::InvariantCulture, [ref]$number)) {
    return $number
  }
  return 0
}

function Get-ColumnIndex {
  param([string]$CellRef)
  $letters = [regex]::Match($CellRef, '^[A-Z]+').Value
  $index = 0
  foreach ($ch in $letters.ToCharArray()) {
    $index = ($index * 26) + ([int][char]$ch - [int][char]'A' + 1)
  }
  return $index - 1
}

function Read-XlsxRows {
  param(
    [string]$Path,
    [string]$SheetName
  )

  $zip = [IO.Compression.ZipFile]::OpenRead((Resolve-Path $Path))
  try {
    function ReadEntry([string]$Name) {
      $entry = $zip.GetEntry($Name)
      if ($null -eq $entry) { return $null }
      $reader = [IO.StreamReader]::new($entry.Open())
      try { return $reader.ReadToEnd() } finally { $reader.Dispose() }
    }

    [xml]$workbook = ReadEntry 'xl/workbook.xml'
    [xml]$rels = ReadEntry 'xl/_rels/workbook.xml.rels'

    $relMap = @{}
    foreach ($rel in $rels.Relationships.Relationship) {
      $relMap[$rel.Id] = $rel.Target
    }

    $wbNs = [Xml.XmlNamespaceManager]::new($workbook.NameTable)
    $wbNs.AddNamespace('x', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main')

    $sheet = $workbook.SelectNodes('//x:sheet', $wbNs) | Where-Object { $_.name -eq $SheetName } | Select-Object -First 1
    if ($null -eq $sheet) { throw "No se encontro la hoja '$SheetName'." }

    $rid = $sheet.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
    $target = $relMap[$rid]
    $sheetEntry = if ($target.StartsWith('/')) { $target.TrimStart('/') } else { 'xl/' + $target.TrimStart('/') }

    $sharedStrings = @()
    $sharedXmlText = ReadEntry 'xl/sharedStrings.xml'
    if ($sharedXmlText) {
      [xml]$sharedXml = $sharedXmlText
      $sstNs = [Xml.XmlNamespaceManager]::new($sharedXml.NameTable)
      $sstNs.AddNamespace('x', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main')
      foreach ($si in $sharedXml.SelectNodes('//x:si', $sstNs)) {
        $sharedStrings += (($si.SelectNodes('.//x:t', $sstNs) | ForEach-Object { $_.'#text' }) -join '')
      }
    }

    [xml]$sheetXml = ReadEntry $sheetEntry
    $sheetNs = [Xml.XmlNamespaceManager]::new($sheetXml.NameTable)
    $sheetNs.AddNamespace('x', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main')

    function Get-CellValue($Cell) {
      $type = $Cell.t
      if ($type -eq 's') { return $sharedStrings[[int]$Cell.v] }
      if ($type -eq 'inlineStr') {
        return (($Cell.is.t | ForEach-Object { $_.'#text' }) -join '')
      }
      if ($Cell.v) { return [string]$Cell.v }
      return ''
    }

    $rows = @()
    foreach ($row in $sheetXml.SelectNodes('//x:sheetData/x:row', $sheetNs)) {
      $values = @{}
      $max = 0
      foreach ($cell in $row.SelectNodes('x:c', $sheetNs)) {
        $index = Get-ColumnIndex $cell.r
        $values[$index] = Get-CellValue $cell
        if ($index -gt $max) { $max = $index }
      }

      $output = New-Object object[] ($max + 1)
      for ($i = 0; $i -le $max; $i++) {
        $output[$i] = if ($values.ContainsKey($i)) { $values[$i] } else { '' }
      }
      $rows += ,$output
    }

    return $rows
  }
  finally {
    $zip.Dispose()
  }
}

function Get-Progreso {
  if (-not (Test-Path $ExcelPath)) { throw "No existe el archivo Excel: $ExcelPath" }

  $avanceRows = Read-XlsxRows -Path $ExcelPath -SheetName 'Hoja2'
  $metaRows = Read-XlsxRows -Path $ExcelPath -SheetName 'Metas'
  if ($avanceRows.Count -lt 2) { throw 'Hoja2 no tiene datos suficientes.' }

  $headers = $avanceRows[0]
  $careerColumns = @()
  for ($i = 1; $i -lt $headers.Count; $i++) {
    $name = ([string]$headers[$i]).Trim()
    if (-not [string]::IsNullOrWhiteSpace($name)) {
      $careerColumns += [pscustomobject]@{ Name = $name; Index = $i }
    }
  }

  $goals = @{}
  foreach ($row in ($metaRows | Select-Object -Skip 1)) {
    if ($row.Count -lt 3) { continue }
    $areaText = ([string]$row[0]).Trim()
    $rawGoal = Convert-ToNumber $row[2]
    if ([string]::IsNullOrWhiteSpace($areaText) -or $rawGoal -le 0) { continue }

    foreach ($career in $careerColumns) {
      $areaKey = Remove-Diacritics $areaText
      $careerKey = Remove-Diacritics $career.Name
      if ($areaKey.StartsWith($careerKey) -or $areaKey.Contains($careerKey)) {
        $goals[$career.Name] = [math]::Ceiling($rawGoal)
      }
    }
  }

  $careers = @()
  foreach ($career in $careerColumns) {
    $count = 0
    foreach ($row in ($avanceRows | Select-Object -Skip 1)) {
      $label = if ($row.Count -gt 0) { ([string]$row[0]).Trim() } else { '' }
      if ([string]::IsNullOrWhiteSpace($label)) { continue }
      if ($row.Count -gt $career.Index) {
        $count += [int](Convert-ToNumber $row[$career.Index])
      }
    }

    $goal = if ($goals.ContainsKey($career.Name)) { [int]$goals[$career.Name] } else { 0 }
    $percent = if ($goal -gt 0) { [math]::Round(($count / $goal) * 100, 1) } else { 0 }
    $careers += [pscustomobject]@{
      name = $career.Name
      current = $count
      goal = $goal
      percent = $percent
      missing = [math]::Max(0, $goal - $count)
      reached = ($goal -gt 0 -and $count -ge $goal)
    }
  }

  $total = ($careers | Measure-Object -Property current -Sum).Sum
  $goalTotal = ($careers | Measure-Object -Property goal -Sum).Sum

  return [pscustomobject]@{
    generatedAt = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
    excelLastWrite = (Get-Item $ExcelPath).LastWriteTime.ToString('yyyy-MM-dd HH:mm:ss')
    total = [int]$total
    goalTotal = [int]$goalTotal
    overallPercent = if ($goalTotal -gt 0) { [math]::Round(($total / $goalTotal) * 100, 1) } else { 0 }
    reachedCount = @($careers | Where-Object { $_.reached }).Count
    careerCount = @($careers).Count
    careers = @($careers | Sort-Object @{ Expression = 'percent'; Descending = $true }, 'name')
  }
}

if ($JsonOnly) {
  Get-Progreso | ConvertTo-Json -Depth 6
  exit 0
}

function Write-Response {
  param(
    $Context,
    [int]$StatusCode,
    [string]$ContentType,
    [byte[]]$Bytes
  )
  $Context.Response.StatusCode = $StatusCode
  $Context.Response.ContentType = $ContentType
  $Context.Response.ContentLength64 = $Bytes.Length
  $Context.Response.OutputStream.Write($Bytes, 0, $Bytes.Length)
  $Context.Response.Close()
}

function Get-MimeType {
  param([string]$Path)
  switch ([IO.Path]::GetExtension($Path).ToLowerInvariant()) {
    '.html' { 'text/html; charset=utf-8' }
    '.css' { 'text/css; charset=utf-8' }
    '.js' { 'application/javascript; charset=utf-8' }
    '.json' { 'application/json; charset=utf-8' }
    default { 'application/octet-stream' }
  }
}

$listener = [Net.HttpListener]::new()
$listener.Prefixes.Add("http://localhost:$Port/")
$listener.Start()
Write-Host "Dashboard disponible en http://localhost:$Port/"
Write-Host "Leyendo: $ExcelPath"
Write-Host "Presiona Ctrl+C para detenerlo."

try {
  while ($listener.IsListening) {
    $context = $listener.GetContext()
    try {
      $path = $context.Request.Url.AbsolutePath.TrimStart('/')
      if ([string]::IsNullOrWhiteSpace($path)) { $path = 'index.html' }

      if ($path -eq 'api/progreso') {
        $json = Get-Progreso | ConvertTo-Json -Depth 6
        Write-Response $context 200 'application/json; charset=utf-8' ([Text.Encoding]::UTF8.GetBytes($json))
        continue
      }

      $safePath = $path -replace '/', [IO.Path]::DirectorySeparatorChar
      $filePath = Join-Path $PSScriptRoot $safePath
      $resolvedRoot = (Resolve-Path $PSScriptRoot).Path
      $resolvedFile = if (Test-Path $filePath) { (Resolve-Path $filePath).Path } else { $null }

      if ($resolvedFile -and $resolvedFile.StartsWith($resolvedRoot) -and (Test-Path $resolvedFile -PathType Leaf)) {
        Write-Response $context 200 (Get-MimeType $resolvedFile) ([IO.File]::ReadAllBytes($resolvedFile))
      }
      else {
        Write-Response $context 404 'text/plain; charset=utf-8' ([Text.Encoding]::UTF8.GetBytes('No encontrado'))
      }
    }
    catch {
      Write-Response $context 500 'text/plain; charset=utf-8' ([Text.Encoding]::UTF8.GetBytes($_.Exception.Message))
    }
  }
}
finally {
  $listener.Stop()
  $listener.Close()
}
