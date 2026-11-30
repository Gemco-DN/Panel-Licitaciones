# Instala (o reinstala) la tarea programada que actualiza el panel cada 30 minutos.
# Uso:  powershell -ExecutionPolicy Bypass -File scripts\instalar_tarea.ps1 -Excel "C:\...\DN-PL-Licitaciones 2027-1.0.xlsx"
param(
  [Parameter(Mandatory = $true)][string]$Excel,
  [int]$Minutos = 30
)
$ErrorActionPreference = "Stop"
if (-not (Test-Path -LiteralPath $Excel)) { throw "No existe el Excel: $Excel" }

$script = Join-Path $PSScriptRoot "actualizar_local.ps1"
Set-Content -Path (Join-Path $PSScriptRoot "config_excel.txt") -Value $Excel -Encoding UTF8

$accion = New-ScheduledTaskAction -Execute "powershell.exe" `
  -Argument "-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File `"$script`""
$disparador = New-ScheduledTaskTrigger -Once -At (Get-Date).Date.AddHours(7) `
  -RepetitionInterval (New-TimeSpan -Minutes $Minutos)
$ajustes = New-ScheduledTaskSettingsSet -StartWhenAvailable -DontStopIfGoingOnBatteries -AllowStartIfOnBatteries `
  -ExecutionTimeLimit (New-TimeSpan -Minutes 10) -MultipleInstances IgnoreNew

Register-ScheduledTask -TaskName "Panel Licitaciones" -Action $accion -Trigger $disparador `
  -Settings $ajustes -Description "Actualiza data.json del panel de licitaciones desde el Excel de SharePoint" -Force | Out-Null

Write-Output "Tarea 'Panel Licitaciones' instalada: cada $Minutos min. Excel: $Excel"
Write-Output "Ejecutando una primera actualización..."
Start-ScheduledTask -TaskName "Panel Licitaciones"
