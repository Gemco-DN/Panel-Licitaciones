# Toma el Excel que OneDrive sincroniza desde SharePoint en este PC, regenera
# data/data.json y lo sube a GitHub si cambió. Lo ejecuta la tarea programada
# "Panel Licitaciones" (ver instalar_tarea.ps1). Deja registro en logs/actualizar.log.
param(
  [string]$Excel = ""
)
$ErrorActionPreference = "Stop"
$repo = Split-Path $PSScriptRoot -Parent
Set-Location $repo

# Ruta del Excel: parámetro, o la guardada en config_excel.txt por instalar_tarea.ps1
if (-not $Excel) { $Excel = (Get-Content (Join-Path $PSScriptRoot "config_excel.txt") -Encoding UTF8 -TotalCount 1).Trim() }

$logDir = Join-Path $repo "logs"
New-Item -ItemType Directory -Force $logDir | Out-Null
$log = Join-Path $logDir "actualizar.log"
function Write-Log($m) { "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')  $m" | Out-File $log -Append -Encoding utf8 }

try {
  if (-not (Test-Path -LiteralPath $Excel)) { throw "No existe el Excel: $Excel" }

  # Copia temporal: evita problemas si alguien lo tiene abierto
  $tmp = Join-Path $env:TEMP "licitaciones_panel.xlsx"
  Copy-Item -LiteralPath $Excel $tmp -Force

  git pull --quiet --rebase
  if ($LASTEXITCODE -ne 0) { throw "Falló git pull" }

  $salida = python scripts/build_data.py $tmp data/data.json
  if ($LASTEXITCODE -ne 0) { throw "Falló build_data.py" }

  git diff --quiet -I '"generado"' -- data/data.json
  if ($LASTEXITCODE -eq 0) {
    git checkout -- data/data.json   # descarta el cambio de solo la hora
    Write-Log "Sin cambios. $salida"
    exit 0
  }

  git add data/data.json
  git commit --quiet -m ("Datos actualizados " + (Get-Date -Format "yyyy-MM-dd HH:mm"))
  git push --quiet
  if ($LASTEXITCODE -ne 0) { throw "Falló git push" }
  Write-Log "Publicado. $salida"
}
catch {
  Write-Log "ERROR: $($_.Exception.Message)"
  exit 1
}
