<#
  建コンナビ 社内サーバーの停止と登録解除（データフォルダは削除しない）
    powershell -ExecutionPolicy Bypass -File deploy\windows\uninstall.ps1
#>
$ErrorActionPreference = "Continue"
Stop-ScheduledTask -TaskName "KenkonNavi"
Unregister-ScheduledTask -TaskName "KenkonNavi" -Confirm:$false
Remove-NetFirewallRule -DisplayName "KenkonNavi"
Write-Host "自動起動とファイアウォール設定を解除しました。データフォルダ（KENKON_DATA_DIR）は残しています。"
