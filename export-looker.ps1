param(
  [string]$OutputPath = (Join-Path $PSScriptRoot 'looker\avance_area_estudio.csv')
)

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.UTF8Encoding]::new($true)
$OutputEncoding = [Text.UTF8Encoding]::new($true)

$scriptPath = Join-Path $PSScriptRoot 'server.ps1'
$json = & powershell -NoProfile -ExecutionPolicy Bypass -File $scriptPath -JsonOnly
$data = $json | ConvertFrom-Json

$outputDirectory = Split-Path -Parent $OutputPath
if (-not (Test-Path $outputDirectory)) {
  New-Item -ItemType Directory -Path $outputDirectory | Out-Null
}

$rows = foreach ($area in $data.careers) {
  [pscustomobject]@{
    'Área de Estudio' = $area.name
    'Encuestas' = [int]$area.current
    'Meta' = [int]$area.goal
    'Avance (%)' = [double]$area.percent
    'Faltantes' = [int]$area.missing
    'Meta alcanzada' = if ($area.reached) { 'Sí' } else { 'No' }
    'Estado' = if ($area.reached) { 'Alcanzada' } else { 'En curso' }
    'Actualizado' = $data.generatedAt
  }
}

$rows | Export-Csv -Path $OutputPath -NoTypeInformation -Encoding UTF8
Write-Host "Archivo generado: $OutputPath"
