<#
  建コンナビ 社内サーバー インストール（Windows Server）
  管理者権限の PowerShell で、リポジトリのフォルダから実行する：
    powershell -ExecutionPolicy Bypass -File deploy\windows\install.ps1 -DataDir D:\kenkon-data -Port 8080
  行うこと：
    1. Python 仮想環境（.venv）を作り、必要なライブラリを入れる
    2. データフォルダを作り、アクセス権を管理者と SYSTEM だけにする
    3. 最初の管理者を登録する（パスワードを聞かれる）
    4. Windows 起動時に自動で動くタスク「KenkonNavi」を登録する
    5. Windows ファイアウォールで社内LAN（ローカルサブネット）からの接続だけを許可する
#>
param(
  [string]$DataDir = "C:\kenkon-data",
  [int]$Port = 8080,
  [string]$Admin = "admin",
  [string]$Python = "py",
  [string]$Cert = "",
  [string]$Key = ""
)
$ErrorActionPreference = "Stop"
$Repo = (Resolve-Path "$PSScriptRoot\..\..").Path
Set-Location $Repo

Write-Host "1/5 Python 仮想環境を作成します（$Repo\.venv）"
if (-not (Test-Path ".venv")) { & $Python -3 -m venv .venv }
& .\.venv\Scripts\python.exe -m pip install --upgrade pip
& .\.venv\Scripts\python.exe -m pip install -r requirements.txt

Write-Host "2/5 データフォルダを準備します（$DataDir）"
New-Item -ItemType Directory -Force -Path "$DataDir\projects" | Out-Null
# 継承を切り、Administrators と SYSTEM だけがアクセスできるようにする（発注者資料の守秘）
icacls $DataDir /inheritance:r /grant:r "*S-1-5-32-544:(OI)(CI)F" "*S-1-5-18:(OI)(CI)F" | Out-Null
[Environment]::SetEnvironmentVariable("KENKON_DATA_DIR", $DataDir, "Machine")
$env:KENKON_DATA_DIR = $DataDir

Write-Host "3/5 最初の管理者「$Admin」を登録します"
if (-not (Test-Path "$DataDir\users.json")) {
  & .\.venv\Scripts\python.exe -m kenkon adduser $Admin --admin --display "管理者" --data-dir "$DataDir"
} else { Write-Host "  利用者は登録済みのため省略します" }

Write-Host "4/5 自動起動タスク「KenkonNavi」を登録します"
$taskArgs = "-m kenkon serve --host 0.0.0.0 --port $Port --data-dir `"$DataDir`""
if ($Cert -and $Key) { $taskArgs += " --cert `"$Cert`" --key `"$Key`"" }
$action = New-ScheduledTaskAction -Execute "$Repo\.venv\Scripts\python.exe" -Argument $taskArgs -WorkingDirectory $Repo
$trigger = New-ScheduledTaskTrigger -AtStartup
$settings = New-ScheduledTaskSettingsSet -RestartCount 3 -RestartInterval (New-TimeSpan -Minutes 1) -ExecutionTimeLimit ([TimeSpan]::Zero)
$principal = New-ScheduledTaskPrincipal -UserId "SYSTEM" -LogonType ServiceAccount -RunLevel Highest
Register-ScheduledTask -TaskName "KenkonNavi" -Action $action -Trigger $trigger -Settings $settings -Principal $principal -Force | Out-Null
Start-ScheduledTask -TaskName "KenkonNavi"

Write-Host "5/5 ファイアウォールで社内LANからの接続だけを許可します（TCP $Port）"
Remove-NetFirewallRule -DisplayName "KenkonNavi" -ErrorAction SilentlyContinue
New-NetFirewallRule -DisplayName "KenkonNavi" -Direction Inbound -Protocol TCP -LocalPort $Port -RemoteAddress LocalSubnet -Action Allow | Out-Null

$scheme = if ($Cert -and $Key) { "https" } else { "http" }
Write-Host ""
Start-Sleep -Seconds 5
if (-not ($Cert -and $Key)) {
  try { $null = Invoke-WebRequest -UseBasicParsing "http://localhost:$Port/healthz" -TimeoutSec 10; Write-Host "動作確認：OK（サーバーが応答しました）" }
  catch { Write-Host "動作確認：応答がありません。タスク スケジューラで KenkonNavi の状態を確認してください" -ForegroundColor Yellow }
}
Write-Host "完了しました。社内のパソコンのブラウザで $scheme://$(hostname):$Port/ を開いてください。"
Write-Host "データの保存先：$DataDir（バックアップ対象にしてください）"
