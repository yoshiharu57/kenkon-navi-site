<#
  建コンナビ データのバックアップ（タスクスケジューラで毎日実行する想定）
    powershell -ExecutionPolicy Bypass -File deploy\windows\backup.ps1 -DataDir D:\kenkon-data -Dest \\NAS\backup\kenkon -Keep 30
#>
param([Parameter(Mandatory = $true)][string]$Dest, [int]$Keep = 30, [string]$DataDir = "")
$ErrorActionPreference = "Stop"
if (-not $DataDir) { $DataDir = [Environment]::GetEnvironmentVariable("KENKON_DATA_DIR", "Machine") }
if (-not $DataDir) { throw "データの保存先がわかりません。-DataDir で指定してください" }
if (-not (Test-Path "$DataDir\users.json")) { throw "データフォルダが見つかりません（$DataDir）。-DataDir を確認してください" }
# バックアップには発注者資料・パスワードの照合用データが入る。保存先は管理者だけが読めるフォルダにすること
New-Item -ItemType Directory -Force -Path $Dest | Out-Null
$zip = Join-Path $Dest ("kenkon-data_" + (Get-Date -Format "yyyyMMdd_HHmm") + ".zip")
# logs\ は動作中のサーバーが書き込み中でZIPにできないことがあるため除く（ログはバックアップ対象外）
$items = Get-ChildItem -LiteralPath $DataDir -Force | Where-Object { $_.Name -ne "logs" }
Compress-Archive -LiteralPath $items.FullName -DestinationPath $zip
Get-ChildItem $Dest -Filter "kenkon-data_*.zip" | Sort-Object Name -Descending | Select-Object -Skip $Keep | Remove-Item
Write-Host "バックアップしました：$zip"
