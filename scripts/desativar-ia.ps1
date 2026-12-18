param([switch]$Machine)
$log = Join-Path $PSScriptRoot 'desativar-ia.log'
function Set-Reg($k,$n,$v){
  try { if(-not (Test-Path $k)){ New-Item $k -Force | Out-Null }
        New-ItemProperty $k -Name $n -Value $v -PropertyType DWord -Force -EA Stop | Out-Null
        "OK   $k\$n=$v" | Add-Content $log }
  catch { "FAIL $k\$n : $($_.Exception.Message)" | Add-Content $log }
}
if (-not $Machine) {
  "=== usuario $(whoami) $(Get-Date)" | Set-Content $log
  Set-Reg 'HKCU:\Software\Policies\Microsoft\Windows\WindowsCopilot' TurnOffWindowsCopilot 1
  Set-Reg 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\Advanced' ShowCopilotButton 0
  Set-Reg 'HKCU:\Software\Policies\Microsoft\Windows\WindowsAI' DisableAIDataAnalysis 1
  Set-Reg 'HKCU:\Software\Policies\Microsoft\Windows\WindowsAI' DisableClickToDo 1
  Start-Process powershell -Verb RunAs -Wait -ArgumentList "-NoProfile -ExecutionPolicy Bypass -File `"$PSCommandPath`" -Machine"
  "=== fim" | Add-Content $log; Get-Content $log; return
}
"=== maquina $(whoami) $(Get-Date)" | Add-Content $log
$w='HKLM:\SOFTWARE\Policies\Microsoft\Windows'
Set-Reg "$w\WindowsCopilot" TurnOffWindowsCopilot 1
Set-Reg "$w\WindowsAI" DisableAIDataAnalysis 1
Set-Reg "$w\WindowsAI" AllowRecallEnablement 0
Set-Reg "$w\WindowsAI" DisableClickToDo 1
Set-Reg "$w\WindowsAI" DisableSettingsAgent 1
$p='HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\Paint'
Set-Reg $p DisableCocreator 1; Set-Reg $p DisableGenerativeFill 1; Set-Reg $p DisableImageCreator 1
Set-Reg 'HKLM:\SOFTWARE\Policies\WindowsNotepad' DisableAIFeatures 1
$e='HKLM:\SOFTWARE\Policies\Microsoft\Edge'
Set-Reg $e HubsSidebarEnabled 0
Set-Reg $e Microsoft365CopilotChatIconEnabled 0
Set-Reg $e CopilotPageContext 0
Set-Reg $e CopilotCDPPageContext 0
Set-Reg $e EdgeEntraCopilotPageContext 0
Set-Reg $e DiscoverPageContextEnabled 0
Set-Reg $e ComposeInlineEnabled 0
Set-Reg $e GenAILocalFoundationalModelSettings 1
Set-Reg $e EdgeHistoryAISearchEnabled 0
