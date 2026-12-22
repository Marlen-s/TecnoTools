<#
.SYNOPSIS
  Perfil de desempenho para notebooks Dell corporativos (Latitude / Precision / OptiPlex / Vostro com BIOS WMI).

.DESCRIPTION
  Na tomada: desempenho máximo. Na bateria: limite de frequência (padrão 2 GHz).
  Usa a interface WMI de BIOS da Dell (root\dcim\sysman\biosattributes), presente nos modelos
  comerciais desde ~2018, sem precisar instalar o Dell Command | Configure.

  O que faz (cada parte pode ser desligada por parâmetro):
   - BIOS: ThermalManagement = -PerfilTermico (padrão Optimized; UltraPerformance para quem precisa de mais desempenho)
   - BIOS: PowerOnLidOpen    = Disabled                 (não liga ao abrir a tampa; após reiniciar)
   - Windows, tomada: modo "Melhor desempenho", CPU mínimo 5% (padrão do Windows) e máximo 100%, turbo agressivo,
                      sem economia em PCIe, USB e disco
   - Windows, bateria: frequência máxima da CPU = -LimiteBateriaMHz
   - Desliga a hibernação (apaga hiberfil.sys e a Inicialização Rápida)

  Precisa rodar como administrador. Funciona também como SYSTEM (Intune, RMM, GPO de inicialização).

.PARAMETER SomenteLer
  Só mostra o estado atual, não muda nada.

.PARAMETER SenhaBios
  Senha de administrador da BIOS, se a máquina tiver uma. Sem ela, a BIOS recusa a mudança.

.EXAMPLE
  .\scripts\dell-desempenho.ps1 -SomenteLer
  .\scripts\dell-desempenho.ps1
  .\scripts\dell-desempenho.ps1 -LimiteBateriaMHz 2400 -ManterHibernacao
  .\scripts\dell-desempenho.ps1 -SenhaBios (Read-Host -AsSecureString 'Senha da BIOS')
#>
[CmdletBinding()]
param(
  [switch]$SomenteLer,
  [ValidateSet('Optimized','Cool','Quiet','UltraPerformance')]
  [string]$PerfilTermico = 'Optimized',
  # Em MHz (2 GHz = 2000; 0 = sem limite). "2" viraria 2 MHz e deixaria o notebook se arrastando na bateria
  [ValidateScript({ $_ -eq 0 -or ($_ -ge 800 -and $_ -le 9999) })]
  [int]$LimiteBateriaMHz = 2000,
  [switch]$ManterLigarAoAbrirTampa,
  [switch]$ManterHibernacao,
  [switch]$PularBios,
  [securestring]$SenhaBios
)

$ErrorActionPreference = 'Stop'
$ns = 'root\dcim\sysman\biosattributes'

function Test-Admin {
  ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

function Get-DellBios {
  try {
    Get-CimInstance -Namespace $ns -ClassName EnumerationAttribute -ErrorAction Stop |
      Where-Object AttributeName -in 'ThermalManagement','PowerOnLidOpen','LidSwitch','TurboMode','SpeedShift' |
      Select-Object AttributeName, CurrentValue, PossibleValue
  } catch { $null }
}

function Set-DellBios([string]$Nome, [string]$Valor) {
  $atual = (Get-CimInstance -Namespace $ns -ClassName EnumerationAttribute | Where-Object AttributeName -eq $Nome)
  if (-not $atual) { Write-Warning "BIOS: '$Nome' não existe neste modelo, pulando."; return }
  if ($atual.CurrentValue -eq $Valor) { "BIOS: $Nome já está em $Valor"; return }
  $i = Get-CimInstance -Namespace $ns -ClassName BIOSAttributeInterface
  $arg = @{ AttributeName = $Nome; AttributeValue = $Valor; SecType = [uint32]0; SecHndCount = [uint32]0; SecHandle = [byte[]]@() }
  if ($SenhaBios) {
    $ptr = [Runtime.InteropServices.Marshal]::SecureStringToGlobalAllocUnicode($SenhaBios)
    try { $bytes = [Text.Encoding]::ASCII.GetBytes([Runtime.InteropServices.Marshal]::PtrToStringUni($ptr)) }
    finally { [Runtime.InteropServices.Marshal]::ZeroFreeGlobalAllocUnicode($ptr) }   # apaga a senha da memoria
    $arg.SecType = [uint32]1; $arg.SecHndCount = [uint32]$bytes.Length; $arg.SecHandle = $bytes
  }
  $r = Invoke-CimMethod -InputObject $i -MethodName SetAttribute -Arguments $arg
  switch ($r.Status) {
    0 { "BIOS: $Nome -> $Valor (ok, vale após reiniciar)" }
    { $_ -in 2, 3 } { Write-Warning "BIOS: $Nome recusado - a BIOS tem senha. Use -SenhaBios." }   # 3 = acesso negado
    default { Write-Warning "BIOS: $Nome falhou, status $($r.Status)" }
  }
}

Add-Type -Namespace DellPerf -Name P -MemberDefinition @'
[DllImport("powrprof.dll")] public static extern uint PowerSetUserConfiguredACPowerMode(ref Guid g);
[DllImport("powrprof.dll")] public static extern uint PowerGetUserConfiguredACPowerMode(out Guid g);
[DllImport("powrprof.dll")] public static extern uint PowerGetUserConfiguredDCPowerMode(out Guid g);
'@ -ErrorAction SilentlyContinue

function Show-Estado {
  $cs = Get-CimInstance Win32_ComputerSystem
  "=== $($cs.Manufacturer) $($cs.Model) - $env:COMPUTERNAME"
  $b = Get-DellBios
  if ($b) { "--- BIOS Dell:"; $b | Format-Table -AutoSize | Out-String -Width 200 }
  else { "--- BIOS Dell: interface WMI indisponível (não é Dell comercial, ou falta rodar como administrador)" }
  $ac = [Guid]::Empty; $dc = [Guid]::Empty
  [void][DellPerf.P]::PowerGetUserConfiguredACPowerMode([ref]$ac); [void][DellPerf.P]::PowerGetUserConfiguredDCPowerMode([ref]$dc)
  $nomes = @{ 'ded574b5-45a0-4f42-8737-46345c09c238'='Melhor desempenho'; '961cc777-2547-4f9d-8174-7d86181b8a7a'='Melhor eficiência'; '00000000-0000-0000-0000-000000000000'='Equilibrado' }
  "--- Modo de energia: tomada = $($nomes["$ac"]) | bateria = $($nomes["$dc"])"
  # Plano ativo (nem sempre e o Equilibrado): e nele que o SCHEME_CURRENT grava
  $act = (powercfg /getactivescheme) -replace '.*:\s*([0-9a-f-]{36}).*', '$1'
  $k = "HKLM:\SYSTEM\CurrentControlSet\Control\Power\User\PowerSchemes\$act\54533251-82be-4824-96c1-47b60b740d00\75b0ae3f-bce0-45a7-8c89-c9611c25e100"
  $f = Get-ItemProperty $k -ErrorAction SilentlyContinue
  if ($f) { "--- Freq. máx. CPU (MHz, 0 = sem limite): tomada = $($f.ACSettingIndex) | bateria = $($f.DCSettingIndex)" }
  "--- hiberfil.sys presente: $([IO.File]::Exists("$env:SystemDrive\hiberfil.sys"))"
}

if ($SomenteLer) { Show-Estado; return }
if (-not (Test-Admin)) { throw 'Rode como administrador (ou como SYSTEM).' }

if (-not $PularBios) {
  if (Get-DellBios) {
    Set-DellBios 'ThermalManagement' $PerfilTermico
    if (-not $ManterLigarAoAbrirTampa) { Set-DellBios 'PowerOnLidOpen' 'Disabled' }
  } else { Write-Warning 'Interface WMI de BIOS da Dell não encontrada: só o Windows será configurado.' }
}

$S = 'SCHEME_CURRENT'
$g = [Guid]'ded574b5-45a0-4f42-8737-46345c09c238'
[void][DellPerf.P]::PowerSetUserConfiguredACPowerMode([ref]$g)
# Minimo 5% (padrao do Windows), igual a opcao 5 do TecnoTools: com 100% a CPU fica perto do maximo ate parada e esquenta
powercfg /setacvalueindex $S SUB_PROCESSOR PROCTHROTTLEMIN 5
powercfg /setacvalueindex $S SUB_PROCESSOR PROCTHROTTLEMAX 100
powercfg /setacvalueindex $S SUB_PROCESSOR PERFBOOSTMODE 2
powercfg /setacvalueindex $S SUB_PROCESSOR PROCFREQMAX 0
powercfg /setdcvalueindex $S SUB_PROCESSOR PROCFREQMAX $LimiteBateriaMHz
powercfg /setacvalueindex $S SUB_PCIEXPRESS ASPM 0
powercfg /setacvalueindex $S 2a737441-1930-4402-8d77-b2bebba308a3 48e6b7a6-50f5-4782-a5d4-53bb8f07e226 0
powercfg /setacvalueindex $S SUB_DISK DISKIDLE 0
powercfg /setactive $S
'Windows: tomada em desempenho máximo; bateria limitada a {0} MHz' -f $LimiteBateriaMHz

if (-not $ManterHibernacao) { powercfg /h off; 'Windows: hibernação desligada' }

''
Show-Estado
''
'Reinicie a máquina para as mudanças de BIOS valerem.'
