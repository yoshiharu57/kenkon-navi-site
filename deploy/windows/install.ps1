<#
  建コンナビ 社内サーバー インストール（Windows Server）
  管理者権限の PowerShell で、リポジトリのフォルダから実行する：
    powershell -ExecutionPolicy Bypass -File deploy\windows\install.ps1 -DataDir D:\kenkon-data -Port 8080
  行うこと：
    1. Python 仮想環境（.venv）を作り、必要なライブラリを入れる
    2. データフォルダを作り、アクセス権を管理者と SYSTEM だけにする
    3. 最初の管理者を登録する（パスワードを聞かれる）
    4. Windows 起動時に自動で動くタスク「KenkonNavi」を登録する
       （もう動いているときは、止めてから新しい版に入れ替える。業務・利用者のデータはそのまま残る）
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
# 外部コマンド（python・icacls）は失敗しても止まらないため、終了コードを確かめる
function Invoke-Checked([string]$What, [scriptblock]$Command) {
  & $Command
  if ($LASTEXITCODE -ne 0) { throw "$What に失敗しました（終了コード $LASTEXITCODE）。上のメッセージを確認してください" }
}
$Repo = (Resolve-Path "$PSScriptRoot\..\..").Path
Set-Location $Repo

# このタスクで動いているサーバーのプロセス（タスクに登録した起動の引数がそのまま入っているものだけ）
function Get-KenkonProcess {
  $t = Get-ScheduledTask -TaskName "KenkonNavi" -ErrorAction SilentlyContinue
  if (-not $t) { return }
  $line = [string]@($t.Actions)[0].Arguments
  if (-not $line) { return }
  Get-CimInstance Win32_Process -Filter "Name LIKE 'python%'" | Where-Object { $_.CommandLine -and $_.CommandLine.Contains($line) }
}
function Get-PortOwner { Get-NetTCPConnection -State Listen -LocalPort $Port -ErrorAction SilentlyContinue | Select-Object -ExpandProperty OwningProcess -Unique }

# ポートをほかのソフトが使っていれば、何も変えずに止まる
$running = @(Get-KenkonProcess)
$other = @(Get-PortOwner | Where-Object { $running.ProcessId -notcontains $_ })
if ($other) {
  $names = ($other | ForEach-Object { (Get-Process -Id $_ -ErrorAction SilentlyContinue).ProcessName }) -join "、"
  throw "ポート $Port は、ほかのソフト（$names）が使っています。-Port 8090 のように別の番号を指定してください（何も変更していません）"
}

# 動いている古い版を止める（止めないと、入れ替えた後も古い版が動き続ける）
$updating = [bool](Get-ScheduledTask -TaskName "KenkonNavi" -ErrorAction SilentlyContinue)
if ($updating) {
  Write-Host "動いている建コンナビを止めます（終わるまで画面は使えません）"
  Stop-ScheduledTask -TaskName "KenkonNavi" -ErrorAction SilentlyContinue
  for ($i = 0; $i -lt 20 -and @(Get-KenkonProcess); $i++) {
    if ($i -ge 5) { Get-KenkonProcess | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue } }
    Start-Sleep -Seconds 1
  }
  if (@(Get-KenkonProcess)) { throw "動いている建コンナビを止められませんでした。サーバーを再起動してから、もう一度実行してください" }
}

try {
Write-Host "1/5 Python 仮想環境を作成します（$Repo\.venv）"
if (-not (Test-Path ".venv")) {
  if ($Python -eq "py") { Invoke-Checked "仮想環境の作成" { & py -3 -m venv .venv } }
  else { Invoke-Checked "仮想環境の作成" { & $Python -m venv .venv } }
}
$Py = "$Repo\.venv\Scripts\python.exe"
Invoke-Checked "pip の更新" { & $Py -m pip install --upgrade pip }
Invoke-Checked "ライブラリのインストール" { & $Py -m pip install -r requirements.txt }

Write-Host "2/5 データフォルダを準備します（$DataDir）"
New-Item -ItemType Directory -Force -Path "$DataDir\projects" | Out-Null
# 継承を切り、Administrators と SYSTEM だけがアクセスできるようにする（発注者資料の守秘）
Invoke-Checked "アクセス権の設定" { icacls $DataDir /inheritance:r /grant:r "*S-1-5-32-544:(OI)(CI)F" "*S-1-5-18:(OI)(CI)F" | Out-Null }
[Environment]::SetEnvironmentVariable("KENKON_DATA_DIR", $DataDir, "Machine")
$env:KENKON_DATA_DIR = $DataDir

Write-Host "3/5 最初の管理者「$Admin」を登録します"
if (-not (Test-Path "$DataDir\users.json")) {
  Invoke-Checked "管理者の登録" { & $Py -m kenkon adduser $Admin --admin --display "管理者" --data-dir "$DataDir" }
} else { Write-Host "  利用者は登録済みのため省略します" }

Write-Host "4/5 自動起動タスク「KenkonNavi」を登録します"
# -X utf8：コンソールのないタスクでも日本語の出力で止まらないようにする
$taskArgs = "-X utf8 -m kenkon serve --host 0.0.0.0 --port $Port --data-dir `"$DataDir`" --log-file `"$DataDir\logs\server.log`""
if ($Cert -and $Key) { $taskArgs += " --cert `"$Cert`" --key `"$Key`"" }
$action = New-ScheduledTaskAction -Execute $Py -Argument $taskArgs -WorkingDirectory $Repo
$trigger = New-ScheduledTaskTrigger -AtStartup
$settings = New-ScheduledTaskSettingsSet -RestartCount 3 -RestartInterval (New-TimeSpan -Minutes 1) -ExecutionTimeLimit ([TimeSpan]::Zero)
$principal = New-ScheduledTaskPrincipal -UserId "SYSTEM" -LogonType ServiceAccount -RunLevel Highest
Register-ScheduledTask -TaskName "KenkonNavi" -Action $action -Trigger $trigger -Settings $settings -Principal $principal -Force | Out-Null
Start-ScheduledTask -TaskName "KenkonNavi"
} catch {
  if ($updating) {
    Write-Host "途中で失敗したため、建コンナビを起動し直します。下のエラーを直してから、もう一度実行してください" -ForegroundColor Yellow
    Start-ScheduledTask -TaskName "KenkonNavi" -ErrorAction SilentlyContinue
  }
  throw
}

Write-Host "5/5 ファイアウォールで社内LANからの接続だけを許可します（TCP $Port）"
Remove-NetFirewallRule -DisplayName "KenkonNavi" -ErrorAction SilentlyContinue
New-NetFirewallRule -DisplayName "KenkonNavi" -Direction Inbound -Protocol TCP -LocalPort $Port -RemoteAddress LocalSubnet -Action Allow | Out-Null

$scheme = if ($Cert -and $Key) { "https" } else { "http" }
Write-Host ""
if (-not ($Cert -and $Key)) {
  # 初回の起動は時間がかかることがあるため、最大60秒待つ
  $ok = $false
  for ($i = 0; $i -lt 12 -and -not $ok; $i++) {
    Start-Sleep -Seconds 5
    try { $null = Invoke-WebRequest -UseBasicParsing "http://127.0.0.1:$Port/healthz" -TimeoutSec 5; $ok = $true } catch { }
  }
  if ($ok) { Write-Host "動作確認：OK（サーバーが応答しました）" }
  else { Write-Host "動作確認：応答がありません。$DataDir\logs\server.log とタスク スケジューラの KenkonNavi の状態を確認してください" -ForegroundColor Yellow }
}
Write-Host "完了しました。社内のパソコンのブラウザで ${scheme}://$(hostname):${Port}/ を開いてください。"
Write-Host "データの保存先：$DataDir（バックアップ対象にしてください）"
Write-Host "サーバーのログ：$DataDir\logs\server.log"
