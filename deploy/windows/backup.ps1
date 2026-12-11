<#
  建コンナビ データのバックアップ（タスクスケジューラで毎日実行する想定）
    powershell -ExecutionPolicy Bypass -File deploy\windows\backup.ps1 -Dest \\NAS\backup\kenkon -Keep 30
#>
param([Parameter(Mandatory = $true)][string]$Dest, [int]$Keep = 30)
$ErrorActionPreference = "Stop"
$DataDir = [Environment]::GetEnvironmentVariable("KENKON_DATA_DIR", "Machine")
if (-not $DataDir) { throw "KENKON_DATA_DIR が設定されていません" }
New-Item -ItemType Directory -Force -Path $Dest | Out-Null
$zip = Join-Path $Dest ("kenkon-data_" + (Get-Date -Format "yyyyMMdd_HHmm") + ".zip")
Compress-Archive -Path "$DataDir\*" -DestinationPath $zip
Get-ChildItem $Dest -Filter "kenkon-data_*.zip" | Sort-Object Name -Descending | Select-Object -Skip $Keep | Remove-Item
Write-Host "バックアップしました：$zip"
