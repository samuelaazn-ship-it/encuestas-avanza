param(
  [string]$OutputPath = (Join-Path $PSScriptRoot 'data\progreso.json')
)

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
$OutputEncoding = [Text.UTF8Encoding]::new($false)

$outputDirectory = Split-Path -Parent $OutputPath
if (-not (Test-Path $outputDirectory)) {
  New-Item -ItemType Directory -Path $outputDirectory | Out-Null
}

$scriptPath = Join-Path $PSScriptRoot 'server.ps1'
$json = & powershell -NoProfile -ExecutionPolicy Bypass -File $scriptPath -JsonOnly
$data = $json | ConvertFrom-Json

$publicData = [pscustomobject]@{
  generatedAt = $data.generatedAt
  excelLastWrite = $data.excelLastWrite
  total = $data.total
  goalTotal = $data.goalTotal
  overallPercent = $data.overallPercent
  reachedCount = $data.reachedCount
  careerCount = $data.careerCount
  careers = $data.careers
}

$publicData | ConvertTo-Json -Depth 6 | Set-Content -Path $OutputPath -Encoding UTF8
Write-Host "Archivo generado: $OutputPath"
