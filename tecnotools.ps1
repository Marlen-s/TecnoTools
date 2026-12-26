# TecnoTools v2 - diagnostico e otimizacao de notebooks (Dell, Lenovo e outros)
# Uso (PowerShell como administrador):
#   irm https://tecnotools.temlugar.dev | iex
#   (redireciona para https://raw.githubusercontent.com/Marlen-s/TecnoTools/estavel/tecnotools.ps1)
#   O ramo estavel so recebe o que ja foi testado no main: veja "Seguranca da distribuicao" no LEIAME.
# ou localmente:
#   powershell -ExecutionPolicy Bypass -File .\tecnotools.ps1
# Arquivo 100% ASCII de proposito: funciona igual via irm|iex e via arquivo em qualquer codificacao.
# Caracteres especiais (linhas, blocos) sao gerados em tempo de execucao com [char].
# Variaveis de ambiente opcionais:
#   TECNOTOOLS_SEM_MENU=1  carrega as funcoes sem abrir o menu (testes)
#   TECNOTOOLS_CORES=16    forca as 16 cores classicas do console
#   TECNOTOOLS_RAMO=main   baixa o removedor de Office do main em vez do estavel (testar antes de promover)

$ErrorActionPreference = 'Continue'
# Aberto de dentro do PowerShell 7, o 5.1 herda os modulos dele, e param o log, a conferencia da assinatura e as senhas
if ($PSVersionTable.PSEdition -ne 'Core') { $env:PSModulePath = @($env:PSModulePath -split ';' -notmatch '\\PowerShell\\|\\Microsoft\.PowerShell') -join ';' }
$TT_Versao  = '2.22.0'   # subir a cada envio ao GitHub: aparece no cabecalho, no log e no relatorio
$TT_Dir     = Join-Path $env:ProgramData 'TecnoTools'
$TT_Log     = Join-Path $TT_Dir 'tecnotools.log'
# Ramo de onde vem o removedor de Office (scripts extras). So aceita 'main' ou 'estavel': nada de URL vinda de fora.
$TT_Ramo    = if ($env:TECNOTOOLS_RAMO -eq 'main') { 'main' } else { 'estavel' }
$TT_UrlBase = "https://raw.githubusercontent.com/Marlen-s/TecnoTools/$TT_Ramo"
$TT_BiosNs  = 'root\dcim\sysman\biosattributes'
$TT_Scheme  = 'SCHEME_CURRENT'
$TT_Modos   = @{
  'ded574b5-45a0-4f42-8737-46345c09c238' = 'Melhor desempenho'
  '961cc777-2547-4f9d-8174-7d86181b8a7a' = 'Melhor eficiencia'
  '00000000-0000-0000-0000-000000000000' = 'Equilibrado'
}

# ---------- tela ----------
$E = [char]27
$TT_Paleta = @{
  fundo    = '8;15;26'      # #080F1A
  texto    = '201;209;217'
  dim      = '110;118;129'
  ok       = '63;185;80'
  aviso    = '227;179;65'
  erro     = '248;81;73'
  azul     = '61;107;192'   # #3D6BC0
  ciano    = '154;210;236'  # #9AD2EC
  destaque = '79;117;254'   # #4F75FE
}
$TT_Cor16 = @{ texto='Gray'; dim='DarkGray'; ok='Green'; aviso='Yellow'; erro='Red'; azul='Blue'; ciano='Cyan'; destaque='Cyan' }

if (-not ('TT.Con' -as [type])) {
  Add-Type -Namespace TT -Name Con -MemberDefinition @'
[DllImport("kernel32.dll")] public static extern IntPtr GetStdHandle(int n);
[DllImport("kernel32.dll")] public static extern bool GetConsoleMode(IntPtr h, out uint m);
[DllImport("kernel32.dll")] public static extern bool SetConsoleMode(IntPtr h, uint m);
[DllImport("dwmapi.dll")] public static extern int DwmSetWindowAttribute(IntPtr h, int a, ref int v, int n);
'@
}
if (-not ('TT.Power' -as [type])) {
  Add-Type -Namespace TT -Name Power -MemberDefinition @'
[DllImport("powrprof.dll")] public static extern uint PowerSetUserConfiguredACPowerMode(ref Guid g);
[DllImport("powrprof.dll")] public static extern uint PowerSetUserConfiguredDCPowerMode(ref Guid g);
[DllImport("powrprof.dll")] public static extern uint PowerGetUserConfiguredACPowerMode(out Guid g);
[DllImport("powrprof.dll")] public static extern uint PowerGetUserConfiguredDCPowerMode(out Guid g);
'@
}

function Enable-TTAnsi {
  if ($env:TECNOTOOLS_CORES -eq '16') { return $false }
  try {
    $h = [TT.Con]::GetStdHandle(-11); $m = [uint32]0
    if (-not [TT.Con]::GetConsoleMode($h, [ref]$m)) { return [bool]$Host.UI.SupportsVirtualTerminal }
    if ($m -band 4) { return $true }
    return [TT.Con]::SetConsoleMode($h, ($m -bor 4))
  } catch { return $false }
}
# Um clique na janela entra em "Selecionar" e congela tudo que escreve nela: o DISM ja parou 17 min assim, e pararia
# tambem o prazo que desfaz a mudanca de rede. A selecao com o mouse so fica ligada enquanto o menu espera uma resposta.
function Set-TTSelecao([bool]$Ligada) {
  if ($null -eq $script:TT_ModoJanela) { return }
  $m = if ($Ligada) { $script:TT_ModoJanela } else { ($script:TT_ModoJanela -bor 0xC0) -bxor 0x40 }   # 0x40 = selecao; 0x80 tem de ir junto
  [void][TT.Con]::SetConsoleMode([TT.Con]::GetStdHandle(-10), [uint32]$m)
}
$script:TT_Ansi = Enable-TTAnsi
$script:TT_Janela = $null   # preenchido enquanto uma opcao roda na janela (opcao J): as funcoes de tela abaixo escrevem nela
$TT_Linha = if ($script:TT_Ansi) { [string][char]0x2500 } else { '-' }

# Escreve um trecho colorido. Cores: texto, dim, ok, aviso, erro, azul, ciano, destaque.
# O [K pinta o resto da linha: quando a tela rola, o terminal cria a linha nova em preto.
function Write-TTSeg([string]$Texto, [string]$Cor = 'texto', [switch]$SemQuebra) {
  if ($script:TT_Janela) { $script:TT_Janela.Fila.Enqueue(@{ T = 'seg'; Texto = ConvertTo-TTAcento $Texto; Cor = $Cor; Quebra = -not $SemQuebra }); return }
  if ($script:TT_Ansi) {
    Write-Host ("{0}[48;2;{1}m{0}[K{0}[38;2;{2}m{3}" -f $E, $TT_Paleta.fundo, $TT_Paleta[$Cor], $Texto) -NoNewline:$SemQuebra
  } else {
    Write-Host $Texto -ForegroundColor $TT_Cor16[$Cor] -NoNewline:$SemQuebra
  }
}
function Clear-TTTela {
  if ($script:TT_Janela) { $script:TT_Janela.Fila.Enqueue(@{ T = 'limpa' }); return }
  if ($script:TT_Ansi) { Write-Host ("{0}[48;2;{1}m{0}[2J{0}[3J{0}[H" -f $E, $TT_Paleta.fundo) -NoNewline }
  else { Clear-Host }
}
function Reset-TTTela {
  if ($script:TT_Ansi) { Write-Host "$E[0m" -NoNewline; Clear-Host }
}

# Linha com tipo (ok/aviso/erro/titulo/texto/dim) e registro no log.
function Write-TT([string]$Msg, [string]$Tipo = 'texto') {
  $Tipo = switch ($Tipo) { 'Green' {'ok'} 'Yellow' {'aviso'} 'Red' {'erro'} 'Cyan' {'titulo'} 'Gray' {'texto'} default {$Tipo} }
  if ($script:TT_Janela) { $script:TT_Janela.Fila.Enqueue(@{ T = 'linha'; Texto = ConvertTo-TTAcento $Msg; Tipo = $Tipo }) }
  else { switch ($Tipo) {
    'ok'     { Write-TTSeg '  [ OK ] ' ok -SemQuebra;    Write-TTSeg $Msg texto }
    'aviso'  { Write-TTSeg '  [ !! ] ' aviso -SemQuebra; Write-TTSeg $Msg aviso }
    'erro'   { Write-TTSeg '  [ XX ] ' erro -SemQuebra;  Write-TTSeg $Msg erro }
    'titulo' { Write-TTSeg ''; Write-TTSeg '  :: ' azul -SemQuebra; Write-TTSeg $Msg destaque }
    default  { Write-TTSeg "  $Msg" $Tipo }
  } }
  # So grava depois que Initialize-TTPasta conferiu a pasta (ver abaixo)
  if ($script:TT_PastaSegura) { try { Add-Content -Path $TT_Log -Value ("{0:yyyy-MM-dd HH:mm:ss}  {1}" -f (Get-Date), $Msg) -ErrorAction Stop } catch {} }
}

# Aviso de que esta trabalhando: no terminal e uma linha; na janela, o texto da barra de baixo.
function Write-TTEspera([string]$Texto) {
  if ($script:TT_Janela) { $script:TT_Janela.Fila.Enqueue(@{ T = 'estado'; Texto = ConvertTo-TTAcento ($Texto -split '\.| \(')[0] }) } else { Write-TT $Texto dim }
}

# ProgramData deixa qualquer usuario criar pastas. Se alguem sem administrador criou C:\ProgramData\TecnoTools
# antes (ou colocou um atalho/juncao dentro dela), o log e os relatorios poderiam ser gravados em outro lugar.
# Por isso: dono tem de ser Administradores ou SYSTEM, nada dentro pode ser juncao/link, e so administradores gravam.
# Percorre na mao (sem -Recurse) para nunca entrar numa juncao. Direto no .NET: as ferramentas portateis passam de mil
# arquivos, e com o Get-Acl isto levaria 2 s a mais em cada abertura.
function Test-TTPastaConfiavel([string]$Caminho) {
  $fila = New-Object Collections.Generic.Stack[object]; $fila.Push((Get-Item -LiteralPath $Caminho -Force -ErrorAction SilentlyContinue))
  while ($fila.Count) {
    $i = $fila.Pop()
    if (-not $i -or ($i.Attributes -band [IO.FileAttributes]::ReparsePoint)) { return $false }
    try {
      $acl = if ($PSVersionTable.PSEdition -eq 'Core') { [IO.FileSystemAclExtensions]::GetAccessControl($i, 'Owner') } else { $i.GetAccessControl('Owner') }
      if ($acl.GetOwner([Security.Principal.SecurityIdentifier]).Value -notin 'S-1-5-32-544', 'S-1-5-18') { return $false }
      if ($i -is [IO.DirectoryInfo]) { foreach ($f in $i.GetFileSystemInfos()) { $fila.Push($f) } }
    } catch { $i.Refresh(); if ($i.Exists) { return $false } }   # sumiu no meio (temporario de uma ferramenta aberta): nao e suspeito
  }
  $true
}
# Cria a pasta, ou acerta a que existe: so administradores gravam. Sem $Leitura, usuario comum nem ve o que tem dentro.
function Protect-TTPasta([string]$Caminho, [switch]$Leitura) {
  New-Item -ItemType Directory -Path $Caminho -Force -ErrorAction Stop | Out-Null
  $acl = New-Object Security.AccessControl.DirectorySecurity
  $acl.SetAccessRuleProtection($true, $false)
  $acl.SetOwner((New-Object Security.Principal.SecurityIdentifier 'S-1-5-32-544'))
  $regras = @{ 'S-1-5-32-544' = 'FullControl'; 'S-1-5-18' = 'FullControl' }; if ($Leitura) { $regras['S-1-5-32-545'] = 'ReadAndExecute' }
  foreach ($s in $regras.Keys) {
    $acl.AddAccessRule((New-Object Security.AccessControl.FileSystemAccessRule (New-Object Security.Principal.SecurityIdentifier $s), $regras[$s], 'ContainerInherit, ObjectInherit', 'None', 'Allow'))
  }
  Set-Acl -LiteralPath $Caminho -AclObject $acl -ErrorAction Stop
}
function Add-TTLog([string]$Linha) {
  if ($script:TT_PastaSegura) { Add-Content -Path $TT_Log -Value $Linha -ErrorAction SilentlyContinue }
}
function Initialize-TTPasta {
  $script:TT_PastaSegura = $false
  if (Test-Path -LiteralPath $TT_Dir) {
    if (-not (Test-TTPastaConfiavel $TT_Dir)) {
      # Renomear e seguro mesmo com juncoes dentro (apagar poderia seguir a juncao)
      $novo = '{0}.suspeita-{1:yyyyMMdd-HHmmss}' -f $TT_Dir, (Get-Date)
      try { Rename-Item -LiteralPath $TT_Dir -NewName (Split-Path $novo -Leaf) -ErrorAction Stop }
      catch { Write-TT "A pasta $TT_Dir nao e confiavel e nao foi possivel move-la. Log e relatorios desativados nesta sessao." erro; return }
      Write-TT "A pasta $TT_Dir tinha dono ou atalho estranho e foi movida para $novo (confira o conteudo)." aviso
    }
  }
  try { Protect-TTPasta $TT_Dir -Leitura; $script:TT_PastaSegura = $true }
  catch { Write-TT "Nao foi possivel proteger $TT_Dir ($($_.Exception.Message)). Log e relatorios desativados nesta sessao." aviso }
}
# Linha "rotulo ..... valor" com o valor colorido.
function Write-TTValor([string]$Rotulo, $Valor, [string]$Cor = 'texto') {
  Write-TTSeg ("     {0,-25} " -f $Rotulo) dim -SemQuebra
  Write-TTSeg "$Valor" $Cor
}
# Antes de confirmar: o que vale agora e como vai ficar. $De nulo = o equipamento nao tem.
function Write-TTMuda([string]$Rotulo, $De, [string]$Para) {
  Write-TTValor $Rotulo $(if ($null -eq $De) { 'nao existe neste modelo' } elseif ($De -eq $Para) { "$Para (sem mudanca)" } else { "$De -> $Para" })
}

function Test-TTAdmin {
  ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}
function Read-TTLinha([switch]$Senha) {
  if ($script:TT_Janela) { throw 'esta pergunta nao tem tela na janela; use a opcao no menu de texto' }   # sem isto a janela esperaria para sempre
  Set-TTSelecao $true
  try { Read-Host -AsSecureString:$Senha } finally { Set-TTSelecao $false }
}
function Read-TT([string]$Pergunta) {
  Write-TTSeg "  $Pergunta " ciano -SemQuebra
  Write-TTSeg '> ' destaque -SemQuebra
  Read-TTLinha
}
# Nivel: leve (so le, abre ou mede), cuidado (muda, mas tem volta) ou perigo (nao tem volta, ou pode cortar o acesso de alguem).
# Efeito: o que acontece com o Sim, numa frase. Na janela, 'perigo' pede dois toques, e os botoes levam os nomes de Sim e Nao.
# "Nao" nunca vira "Cancelar": em varias perguntas o trabalho continua por outro caminho.
function Read-TTSimNao([string]$Pergunta, [string]$Nivel = 'leve', [string]$Efeito, [string]$Sim = 'Sim', [string]$Nao = 'Nao') {
  if ($script:TT_Janela) {
    return ((Read-TTResposta @{ T = 'pergunta'; Texto = ConvertTo-TTAcento ($Pergunta -replace ' Nao = .*'); Nivel = $Nivel; Efeito = ConvertTo-TTAcento $Efeito
      Sim = ConvertTo-TTAcento $Sim; Nao = ConvertTo-TTAcento $Nao }) -eq 's')
  }
  if ($Efeito) { Write-TTSeg "  $Efeito" $(if ($Nivel -eq 'perigo') { 'erro' } else { 'dim' }) }
  Write-TTSeg "  $Pergunta " aviso -SemQuebra
  Write-TTSeg '(s/n) > ' destaque -SemQuebra
  return ((Read-TTLinha) -match '^(s|sim|y|yes)$')
}
function Wait-TT {
  if ($script:TT_Janela) { [void](Read-TTResposta @{ T = 'continua' }); return }
  Write-TTSeg ''; Write-TTSeg '  Enter para voltar ao menu ' dim -SemQuebra; Read-TTLinha | Out-Null
}
function Invoke-PowerCfg { param([Parameter(ValueFromRemainingArguments)]$a) & powercfg.exe @a 2>$null | Out-Null }
# O que vale agora na tomada (AC) e na bateria (DC). O texto muda com o idioma do Windows, mas os dois ultimos 0x sao sempre eles.
function Get-TTEnergia([string]$Grupo, [string]$Item) {
  $v = @([regex]::Matches(((powercfg /qh $TT_Scheme $Grupo $Item 2>$null) -join ' '), '0x([0-9a-fA-F]+)') | ForEach-Object { [Convert]::ToInt64($_.Groups[1].Value, 16) })
  if ($v.Count -gt 1) { [pscustomobject]@{ AC = $v[-2]; DC = $v[-1] } }
}
$TT_AcoesTampa = 'Nada', 'Suspender', 'Hibernar', 'Desligar'   # na ordem do LIDACTION

# ---------- maquina ----------
function Get-TTMaquina {
  $cs  = Get-CimInstance Win32_ComputerSystem
  $csp = Get-CimInstance Win32_ComputerSystemProduct -ErrorAction SilentlyContinue
  $enc = Get-CimInstance Win32_SystemEnclosure -ErrorAction SilentlyContinue
  $fab = "$($cs.Manufacturer)".Trim()
  $marca = if ($fab -match 'Dell') { 'Dell' } elseif ($fab -match 'Lenovo') { 'Lenovo' } elseif ($fab -match '^(HP|Hewlett)') { 'HP' } else { 'Outra' }
  # Na Lenovo, Model e o codigo do tipo (ex.: 20XW); o nome comercial fica em Version
  $modelo = if ($marca -eq 'Lenovo' -and $csp.Version) { "$($csp.Version) ($($cs.Model))" } else { "$($cs.Model)".Trim() }
  $portatil = ($enc.ChassisTypes | Where-Object { $_ -in 8,9,10,11,14,30,31,32 }) -or [bool](Get-CimInstance Win32_Battery -ErrorAction SilentlyContinue)
  $bios = switch ($marca) { 'Dell' { Test-TTDellBios } 'Lenovo' { Test-TTLenovoBios } default { $false } }
  # Serie pela BIOS: com dock ou gabinete duplo, Win32_SystemEnclosure devolve mais de uma e elas sairiam coladas
  $serie = @((Get-CimInstance Win32_BIOS -ErrorAction SilentlyContinue).SerialNumber) + @($enc.SerialNumber) | Where-Object { "$_".Trim() } | Select-Object -First 1
  [pscustomobject]@{
    Marca = $marca; Fabricante = $fab; Modelo = $modelo; Equipamento = "$fab $modelo"
    Serie = "$serie".Trim(); Portatil = [bool]$portatil; BiosWmi = [bool]$bios
  }
}

# Ligado na tomada? BatteryStatus muda de sentido por modelo e, com duas baterias, uma delas pode dizer que nao.
function Test-TTNaTomada {
  Add-Type -AssemblyName System.Windows.Forms
  [Windows.Forms.SystemInformation]::PowerStatus.PowerLineStatus -eq 'Online'
}

# Donos do explorer.exe = quem esta logado (o PowerShell pode estar aberto com outra conta de administrador).
function Get-TTSidsLogados([int]$Sessao = -1) {
  @(Get-CimInstance Win32_Process -Filter "Name='explorer.exe'" -ErrorAction SilentlyContinue | Where-Object { $Sessao -lt 0 -or $_.SessionId -eq $Sessao } | ForEach-Object {
    (Invoke-CimMethod -InputObject $_ -MethodName GetOwnerSid -ErrorAction SilentlyContinue).Sid } | Where-Object { $_ } | Select-Object -Unique)
}
# Registro "do usuario": o de quem esta logado nesta sessao. Com o PowerShell aberto por outra conta de administrador,
# HKCU seria o dessa conta, e o ajuste apareceria como aplicado sem valer para o cliente.
function Get-TTRaizUsuario {
  $eu = [Security.Principal.WindowsIdentity]::GetCurrent().User.Value
  $sids = @(Get-TTSidsLogados (Get-Process -Id $PID).SessionId)
  if ($sids -and $sids -notcontains $eu -and (Test-Path "Registry::HKEY_USERS\$($sids[0])\Software")) { "Registry::HKEY_USERS\$($sids[0])" } else { 'HKCU:' }
}

# Programas instalados (chaves Uninstall), valor por valor. No Windows PowerShell 5.1, um unico valor gravado errado por um
# instalador (NoModify do NetBeans, por exemplo) faz o Get-ItemProperty abortar a lista inteira, mesmo com SilentlyContinue.
$TT_ChavesProgramas = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall', 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall'
function Get-TTProgramasRegistro([string[]]$Raizes = $TT_ChavesProgramas) {
  foreach ($k in @(Get-ChildItem -LiteralPath $Raizes -ErrorAction SilentlyContinue)) {
    $p = [ordered]@{ PSPath = $k.PSPath; PSChildName = $k.PSChildName }
    foreach ($n in 'DisplayName', 'DisplayVersion', 'SystemComponent', 'ParentKeyName', 'UninstallString', 'QuietUninstallString') { $p[$n] = $k.GetValue($n) }
    [pscustomobject]$p
  }
}

# ---------- BIOS Dell ----------
# Cada consulta a BIOS Dell leva 3 a 4 s, com filtro ou sem (Latitude 3420): le todos os atributos uma vez
# e guarda. Gravar uma opcao (Set-TTBios) limpa a copia, e a leitura seguinte busca de novo.
function Get-TTDellAtributos {
  if ($null -ne $script:TT_BiosDell) { return $script:TT_BiosDell }
  $t = @{}
  foreach ($c in 'EnumerationAttribute','IntegerAttribute') {
    try {
      foreach ($a in @(Get-CimInstance -Namespace $TT_BiosNs -ClassName $c -ErrorAction Stop)) {
        if ($a.AttributeName -and -not $t.ContainsKey($a.AttributeName)) { $t[$a.AttributeName] = $a }
      }
    } catch {}
  }
  if ($t.Count) { $script:TT_BiosDell = $t }   # vazio (falha ou sem BIOS WMI) nao fica guardado: tenta de novo depois
  $t
}
function Test-TTDellBios { (Get-TTDellAtributos).Count -gt 0 }
function Get-TTDellAtributo([string]$Nome) { (Get-TTDellAtributos)[$Nome] }
# Atributo da BIOS em formato unico (CurrentValue / PossibleValue) para Dell e Lenovo.
function Get-TTAtributoBios([string]$Nome) {
  if ($script:TT_Maq.Marca -ne 'Lenovo') { return Get-TTDellAtributo $Nome }
  $c = Get-TTLenovoConfig | Where-Object Nome -eq $Nome | Select-Object -First 1
  if ($c) { [pscustomobject]@{ CurrentValue = $c.Valor; PossibleValue = @(Get-TTLenovoOpcoes $c) } }
}
function Get-TTBiosValor([string]$Nome) {
  if ($script:TT_Maq.Marca -eq 'Lenovo') { return (Get-TTLenovoConfig | Where-Object Nome -eq $Nome | Select-Object -First 1).Valor }
  (Get-TTDellAtributo $Nome).CurrentValue
}
# Opcoes mostradas no resumo e no relatorio (so as que existem no modelo). Turbo/HT desligados = aviso.
function Get-TTBiosResumo {
  $nomes = if ($script:TT_Maq.Marca -eq 'Lenovo') {
    $cfg = @(Get-TTLenovoConfig)
    'AdaptiveThermalManagementAC', 'AdaptiveThermalManagementBattery', 'IntelTurboBoostTechnology', 'HyperThreadingTechnology', 'SecureBoot' |
      ForEach-Object { $n = $_; $c = $cfg | Where-Object Nome -eq $n | Select-Object -First 1; if ($c) { [pscustomobject]@{ Nome = $n; Valor = $c.Valor } } }
    [pscustomobject]@{ Nome = 'Opcoes disponiveis via WMI'; Valor = $cfg.Count }
  } else {
    'ThermalManagement', 'PowerOnLidOpen', 'TurboMode', 'SpeedShift', 'PeakShift', 'AdvBatteryChargeCfg', 'PrimaryBattChargeCfg' |
      ForEach-Object { $v = Get-TTBiosValor $_; if ($null -ne $v) { [pscustomobject]@{ Nome = $_; Valor = $v } } }
  }
  foreach ($x in $nomes) {
    $st = if ($x.Nome -in 'TurboMode', 'SpeedShift', 'IntelTurboBoostTechnology', 'HyperThreadingTechnology' -and $x.Valor -notin 'Enabled', 'Enable') { 'aviso' } else { 'texto' }
    [pscustomobject]@{ Nome = $x.Nome; Valor = "$($x.Valor)"; Status = $st }
  }
}
# Perfil termico por marca: nome da opcao e valor padrao (recomendado).
$TT_Termico = @{ Dell = @('ThermalManagement', 'Optimized'); Lenovo = @('AdaptiveThermalManagementAC', 'Balanced') }

# Senha da BIOS: pedida uma vez e mantida so na memoria desta sessao (SecureString).
function Read-TTSenhaBios {
  if ($script:TT_SenhaBios) { return $true }
  Write-TT 'BIOS: recusado. A BIOS deste equipamento tem senha de administrador.' dim
  if ($script:TT_Janela) { $s = Read-TTCampo 'Senha da BIOS' -Senha }
  else {
    Write-TTSeg '  Senha da BIOS (Enter para pular) ' ciano -SemQuebra; Write-TTSeg '> ' destaque -SemQuebra
    $s = Read-TTLinha -Senha
  }
  if (-not $s -or $s.Length -eq 0) { Write-TT 'BIOS nao alterada: faltou a senha.' aviso; return $false }
  $script:TT_SenhaBios = $s; $true
}
function ConvertFrom-TTSenhaBios {
  $ptr = [Runtime.InteropServices.Marshal]::SecureStringToGlobalAllocUnicode($script:TT_SenhaBios)
  try { [Runtime.InteropServices.Marshal]::PtrToStringUni($ptr) } finally { [Runtime.InteropServices.Marshal]::ZeroFreeGlobalAllocUnicode($ptr) }
}

function Set-TTBios([string]$Nome, [string]$Valor) {
  if ($script:TT_Maq.Marca -eq 'Lenovo') { return Set-TTLenovoBios $Nome $Valor }
  if (-not (Test-TTDellBios)) { Write-TT "BIOS: interface WMI da Dell nao encontrada neste equipamento." aviso; return $false }
  $atual = Get-TTBiosValor $Nome
  if ($null -eq $atual) { Write-TT "BIOS: opcao '$Nome' nao existe neste modelo." aviso; return $false }
  if ($atual -eq $Valor) { Write-TT "BIOS: $Nome ja esta em $Valor" ok; return $true }
  $i = Get-CimInstance -Namespace $TT_BiosNs -ClassName BIOSAttributeInterface
  $arg = @{ AttributeName = $Nome; AttributeValue = $Valor; SecType = [uint32]0; SecHndCount = [uint32]0; SecHandle = [byte[]]@() }
  $r = Invoke-CimMethod -InputObject $i -MethodName SetAttribute -Arguments $arg
  # Status da Dell: 0 ok, 1 falhou, 2 parametro invalido, 3 acesso negado (senha), 4 nao suportado
  if ($r.Status -in 1, 2, 3) {
    if (-not (Read-TTSenhaBios)) { return $false }
    $b = [Text.Encoding]::ASCII.GetBytes((ConvertFrom-TTSenhaBios))
    $arg.SecType = [uint32]1; $arg.SecHndCount = [uint32]$b.Length; $arg.SecHandle = $b
    $r = Invoke-CimMethod -InputObject $i -MethodName SetAttribute -Arguments $arg
    [Array]::Clear($b, 0, $b.Length)
    if ($r.Status -ne 0) { $script:TT_SenhaBios = $null }
  }
  $script:TT_BiosDell = $null   # tentou gravar: a proxima leitura busca de novo
  if ($r.Status -eq 0) { Write-TT "BIOS: $Nome -> $Valor (vale apos reiniciar)" ok; $script:TT_PrecisaReiniciar = $true; return $true }
  Write-TT "BIOS: $Nome falhou (status $($r.Status))" erro; return $false
}

$TT_DescTermico = @{
  Optimized        = 'padrao da Dell, equilibrado (recomendado)'
  UltraPerformance = 'maximo desempenho; esquenta e faz mais barulho'
  Cool             = 'carcaca mais fria (uso no colo); perde desempenho'
  Quiet            = 'ventoinha baixa; perde mais desempenho'
  Balanced            = 'padrao da Lenovo, equilibrado (recomendado)'
  MaximizePerformance = 'maximo desempenho; esquenta e faz mais barulho'
}
$TT_DescCarga = @{
  Adaptive      = 'a BIOS aprende o uso e ajusta a carga (recomendado)'
  Standard      = 'carga normal ate 100%'
  Express       = 'carga rapida; desgasta mais a bateria'
  ExpressCharge = 'carga rapida; desgasta mais a bateria'
  PrimAcUse     = 'vive na tomada: carrega menos para preservar'
  Custom        = 'voce define inicio e fim (ex.: 50% a 80%)'
}
# Luz do teclado Dell: numero no menu da BIOS = atributo e nome na tela
$TT_LuzTeclado = [ordered]@{
  '4' = 'KeyboardIllumination', 'Luz do teclado'
  '5' = 'KbdBacklightTimeoutAc', 'Luz na tomada apaga em'
  '6' = 'KbdBacklightTimeoutBatt', 'Luz na bateria apaga em'
}
$TT_DescLuz = @{ Disabled = 'desligada'; Dim = 'fraca'; Bright = 'forte'; Never = 'nunca apaga; na bateria, gasta mais' }
# Lista as opcoes que a BIOS aceita e devolve a escolhida ($null se invalida). Enter = $Padrao.
function Read-TTOpcaoBios([string]$Nome, [hashtable]$Desc, [string]$Padrao, [string]$Titulo) {
  $a = Get-TTAtributoBios $Nome
  if (-not $a) { return $null }
  $vals = @($a.PossibleValue | Where-Object { $_ })
  if ($vals.Count -eq 0) { Write-TT "A BIOS nao informou os valores aceitos para $Nome." aviso; return $null }
  if ($script:TT_Janela) {
    $at = 1..$vals.Count | Where-Object { $vals[$_ - 1] -eq $a.CurrentValue }
    $n = Read-TTUma "$(if ($Titulo) { $Titulo } else { $Nome })$(if (-not $at) { " (agora: $($a.CurrentValue))" })" @(for ($i = 0; $i -lt $vals.Count; $i++) { @{ Id = $i + 1; Nome = $vals[$i]; Detalhe = $Desc[$vals[$i]] } }) -Literal -Atual $at
    if ($n -eq '0') { return $null }
    return $vals[[int]$n - 1]
  }
  if ($Titulo) { Write-TT "${Titulo}:" dim }
  for ($i = 0; $i -lt $vals.Count; $i++) {
    $atual = if ($vals[$i] -eq $a.CurrentValue) { '  <- atual' } else { '' }
    Write-TTSeg ("     {0}  " -f ($i + 1)) destaque -SemQuebra
    Write-TTSeg ("{0,-18}" -f $vals[$i]) texto -SemQuebra
    Write-TTSeg ("{0}{1}" -f $Desc[$vals[$i]], $atual) dim
  }
  $n = Read-TT "Numero (Enter = $Padrao)"
  if (-not $n) { return $Padrao }
  if ($n -match '^\d{1,9}$' -and [int]$n -ge 1 -and [int]$n -le $vals.Count) { return $vals[[int]$n - 1] }
  return $null
}
function Read-TTPerfilTermico {
  $t = $TT_Termico[$script:TT_Maq.Marca]
  Read-TTOpcaoBios $t[0] $TT_DescTermico $t[1] 'Perfil termico da BIOS'
}

# Modo de carga da bateria; no Custom pede inicio e fim dentro dos limites da BIOS.
function Set-TTCargaBateria {
  $modo = Read-TTOpcaoBios 'PrimaryBattChargeCfg' $TT_DescCarga 'Adaptive' 'Modo de carga da bateria'
  if (-not $modo) { Write-TT 'Nada escolhido ou opcao invalida: nada alterado.' dim; return }
  if ($modo -eq 'Custom') {
    $ini = Get-TTDellAtributo 'CustomChargeStart'; $fim = Get-TTDellAtributo 'CustomChargeStop'
    if (-not $ini -or -not $fim) { Write-TT 'Este modelo nao aceita inicio/fim personalizados.' aviso; return }
    $le = { param($Txt, $At) $Txt = "$Txt em quantos % ($($At.LowerBound)-$($At.UpperBound), agora: $($At.CurrentValue))"; if ($script:TT_Janela) { Read-TTCampo $Txt "$($At.CurrentValue)" } else { Read-TT $Txt } }
    $a = & $le 'Comecar a carregar' $ini
    if ($null -eq $a) { return }
    $b = & $le 'Parar de carregar' $fim
    if ($null -eq $b) { return }
    if ($a -notmatch '^\d{1,9}$' -or $b -notmatch '^\d{1,9}$' -or [int]$a -lt $ini.LowerBound -or [int]$a -gt $ini.UpperBound -or
        [int]$b -lt $fim.LowerBound -or [int]$b -gt $fim.UpperBound -or ([int]$b - [int]$a) -lt 5) {
      Write-TT 'Valores invalidos (o fim precisa ser pelo menos 5 pontos acima do inicio). Nada alterado.' aviso; return
    }
    # Ordem importa: a BIOS recusa inicio >= fim atual
    if ([int]$a -ge [int]$fim.CurrentValue) { $ok = (Set-TTBios 'CustomChargeStop' $b) -and (Set-TTBios 'CustomChargeStart' $a) }
    else { $ok = (Set-TTBios 'CustomChargeStart' $a) -and (Set-TTBios 'CustomChargeStop' $b) }
    if (-not $ok) { return }
  }
  [void](Set-TTBios 'PrimaryBattChargeCfg' $modo)
}

# ---------- BIOS Lenovo (ThinkPad / ThinkCentre / ThinkStation) ----------
# shortcut: testado so com BIOS simulada; conferir nomes e senha num ThinkPad real antes de usar em cliente.
function Test-TTLenovoBios {
  try { $null = Get-CimInstance -Namespace 'root\wmi' -ClassName Lenovo_BiosSetting -ErrorAction Stop | Select-Object -First 1; $true } catch { $false }
}
# CurrentSetting vem como "Nome,Valor" ou, nos modelos novos, "Nome,Valor;[Optional:a,b,c]".
# Guardado como na Dell: Set-TTLenovoBios limpa a copia quando grava.
function Get-TTLenovoConfig {
  if ($null -ne $script:TT_BiosLenovo) { return $script:TT_BiosLenovo }
  try { $lista = @(Get-CimInstance -Namespace 'root\wmi' -ClassName Lenovo_BiosSetting -ErrorAction Stop) } catch { return }
  $r = @(foreach ($x in $lista) {
    if (-not $x.CurrentSetting) { continue }
    $p = $x.CurrentSetting -split ';', 2
    $nv = $p[0] -split ',', 2
    $ops = if ($p.Count -gt 1 -and $p[1] -match '\[Optional:([^\]]*)\]') { @($Matches[1] -split ',') } else { @() }
    [pscustomobject]@{ Nome = $nv[0]; Valor = $nv[1]; Opcoes = $ops }
  })
  if ($r.Count) { $script:TT_BiosLenovo = $r }
  $r
}
function Invoke-TTLenovoMetodo([string]$Classe, [string]$Metodo, [hashtable]$Arg) {
  $i = Get-CimInstance -Namespace 'root\wmi' -ClassName $Classe -ErrorAction Stop | Select-Object -First 1
  Invoke-CimMethod -InputObject $i -MethodName $Metodo -Arguments $Arg -ErrorAction Stop
}
# Modelos antigos nao trazem [Optional:...]; a lista vem de Lenovo_GetBiosSelections.
function Get-TTLenovoOpcoes($Config) {
  if ($Config.Opcoes.Count) { return $Config.Opcoes }
  try { @("$((Invoke-TTLenovoMetodo 'Lenovo_GetBiosSelections' 'GetBiosSelections' @{ Item = $Config.Nome }).Selections)" -split ',' | Where-Object { $_ }) } catch { @() }
}
# Grava (SetBiosSetting) e confirma (SaveBiosSettings). Com senha: "Nome,Valor,senha,ascii,us".
function Set-TTLenovoBios([string]$Nome, [string]$Valor) {
  $atual = Get-TTBiosValor $Nome
  if ($null -eq $atual) { Write-TT "BIOS: opcao '$Nome' nao existe neste modelo." aviso; return $false }
  if ($atual -eq $Valor) { Write-TT "BIOS: $Nome ja esta em $Valor" ok; return $true }
  $senha = $null
  try {
    $r = "$((Invoke-TTLenovoMetodo 'Lenovo_SetBiosSetting' 'SetBiosSetting' @{ parameter = "$Nome,$Valor" }).return)"
    if ($r -eq 'Access Denied') {
      if (-not (Read-TTSenhaBios)) { return $false }
      $senha = ConvertFrom-TTSenhaBios
      $r = "$((Invoke-TTLenovoMetodo 'Lenovo_SetBiosSetting' 'SetBiosSetting' @{ parameter = "$Nome,$Valor,$senha,ascii,us" }).return)"
    }
    if ($r -eq 'Success') {
      $sv = if ($senha) { "$senha,ascii,us" } else { '' }
      $r = "$((Invoke-TTLenovoMetodo 'Lenovo_SaveBiosSettings' 'SaveBiosSettings' @{ parameter = $sv }).return)"
    }
  } catch { $r = ($_.Exception.Message -replace '\s+', ' ').Trim() }
  finally { $senha = $null; $script:TT_BiosLenovo = $null }   # tentou gravar: a proxima leitura busca de novo
  if ($r -eq 'Success') { Write-TT "BIOS: $Nome -> $Valor (vale apos reiniciar)" ok; $script:TT_PrecisaReiniciar = $true; return $true }
  if ($r -eq 'Access Denied') { $script:TT_SenhaBios = $null }
  Write-TT "BIOS: $Nome falhou ($r)" erro; $false
}

# ---------- seguranca ----------
# Numero do ultimo ponto de restauracao (0 = nenhum); aumenta a cada ponto novo.
function Get-TTUltimoPonto {
  [int64](Get-CimInstance -Namespace root/default -ClassName SystemRestore -ErrorAction SilentlyContinue | Measure-Object SequenceNumber -Maximum).Maximum
}
function New-TTPontoRestauracao {
  try {
    Enable-ComputerRestore -Drive "$env:SystemDrive\" -ErrorAction Stop
    Write-TT 'Criando ponto de restauracao...' dim
    $antes = Get-TTUltimoPonto
    Checkpoint-Computer -Description "TecnoTools $TT_Versao" -RestorePointType MODIFY_SETTINGS -ErrorAction Stop -WarningAction SilentlyContinue
    # O Windows so cria um a cada 24 h. Quando recusa, nao da erro, so um aviso, e no PowerShell 7 nem o aviso chega aqui.
    $depois = Get-TTUltimoPonto
    if ($depois -gt $antes) { Write-TT 'Ponto de restauracao criado.' ok }
    elseif (-not $depois) { Write-TT 'Nao foi possivel confirmar se o ponto de restauracao foi criado. Seguindo.' aviso }
    else { Write-TT 'Ponto de restauracao nao criado: o Windows so faz um a cada 24 h e ja existe um recente. Seguindo.' dim }
  } catch { Write-TT "Ponto de restauracao nao criado ($($_.Exception.Message.Trim())). Seguindo." aviso }
}

# ---------- diagnostico ----------
# O arquivo da hibernacao, se ela estiver ligada. No Windows PowerShell 5.1, Get-Item e Test-Path nao enxergam esse
# arquivo (de sistema, em uso) e dariam a hibernacao como desligada.
function Get-TTHiberfil { $f = New-Object IO.FileInfo "$env:SystemDrive\hiberfil.sys"; if ($f.Exists) { $f } }
function Show-TTEnergia([switch]$SoCpu) {
  Write-TT 'Energia agora (Windows)' titulo
  $ac = [Guid]::Empty; $dc = [Guid]::Empty
  [void][TT.Power]::PowerGetUserConfiguredACPowerMode([ref]$ac); [void][TT.Power]::PowerGetUserConfiguredDCPowerMode([ref]$dc)
  Write-TTValor 'Modo de energia' "tomada = $($TT_Modos["$ac"])  |  bateria = $($TT_Modos["$dc"])"
  if ($f = Get-TTEnergia SUB_PROCESSOR PROCFREQMAX) { Write-TTValor 'Freq. maxima da CPU' "tomada = $(Format-TTLimite $f.AC)  |  bateria = $(Format-TTLimite $f.DC)" }
  if ($SoCpu) { return }
  if ($script:TT_Maq.Portatil -and ($l = Get-TTEnergia SUB_BUTTONS LIDACTION)) { Write-TTValor 'Ao fechar a tampa' "tomada = $($TT_AcoesTampa[$l.AC])  |  bateria = $($TT_AcoesTampa[$l.DC])" }
  $hib = Get-TTHiberfil
  if ($hib) { Write-TTValor 'Hibernacao' ("ligada (hiberfil.sys ocupa {0:N1} GB)" -f ($hib.Length/1GB)) }
  else { Write-TTValor 'Hibernacao' 'desligada' ok }
}
function Format-TTLimite($Mhz) { if ($Mhz) { "$Mhz MHz" } else { 'sem limite' } }
function Show-TTEstado {
  $m = $script:TT_Maq
  $cpu = (Get-CimInstance Win32_Processor | Select-Object -First 1).Name.Trim()
  $os = Get-CimInstance Win32_OperatingSystem
  $ram = [math]::Round((Get-CimInstance Win32_ComputerSystem).TotalPhysicalMemory / 1GB)
  $disco = Get-PSDrive ($env:SystemDrive.TrimEnd(':'))
  $livre = $disco.Free / 1GB; $total = ($disco.Used + $disco.Free) / 1GB

  Write-TT 'Equipamento' titulo
  Write-TTValor 'Fabricante / modelo' $m.Equipamento
  if ($m.Serie) { Write-TTValor 'Numero de serie' $m.Serie }
  Write-TTValor 'Nome' $env:COMPUTERNAME
  Write-TTValor 'Processador' $cpu
  Write-TTValor 'Memoria' "$ram GB"
  Write-TTValor 'Windows' "$($os.Caption) (build $($os.BuildNumber))"
  Write-TTValor "Disco $env:SystemDrive" ("{0:N0} GB livres de {1:N0} GB" -f $livre, $total) $(if ($livre / $total -lt 0.15) {'aviso'} else {'ok'})
  $bat = Get-CimInstance Win32_Battery -ErrorAction SilentlyContinue
  if ($bat) { Write-TTValor 'Bateria' ("{0}  ({1})" -f ((@($bat) | ForEach-Object { "$($_.EstimatedChargeRemaining)%" }) -join ' + '), $(if (Test-TTNaTomada) {'na tomada'} else {'na bateria'})) }

  Write-TT "BIOS ($($m.Marca))" titulo
  if ($m.BiosWmi) {
    foreach ($l in Get-TTBiosResumo) { Write-TTValor $l.Nome $l.Valor $l.Status }
  } elseif ($m.Marca -in 'Dell','Lenovo') {
    Write-TT 'Interface WMI da BIOS indisponivel (linha de consumo, BIOS antiga ou sem admin).' aviso
  } else {
    Write-TT "Ajustes de BIOS ainda nao suportados para $($m.Fabricante)." dim
  }

  Show-TTEnergia
}

# ---------- diagnostico completo ----------
# Os dados ficam em secoes (titulo + linhas rotulo/valor/status), usadas pela tela e pelo HTML.
function New-TTSecao([string]$Titulo) { [pscustomobject]@{ Titulo = $Titulo; Linhas = New-Object Collections.Generic.List[object] } }
function Add-TTLinha($Secao, [string]$Rotulo, $Valor, [string]$Status = 'texto') {
  $Secao.Linhas.Add([pscustomobject]@{ Rotulo = $Rotulo; Valor = "$Valor"; Status = $Status })
}
function Format-TTBytes([double]$b) {
  if ($b -ge 1GB) { '{0:N1} GB' -f ($b / 1GB) } elseif ($b -ge 1MB) { '{0:N0} MB' -f ($b / 1MB) } else { '{0:N0} KB' -f ($b / 1KB) }
}

function Get-TTTemperaturaAcpi {
  # Sensor ACPI: aproximado e ausente em muitos modelos (ex.: Dell Latitude). Valores absurdos sao descartados.
  try {
    $z = Get-CimInstance -Namespace root\wmi -ClassName MSAcpi_ThermalZoneTemperature -ErrorAction Stop
    $c = [math]::Round((($z | Measure-Object CurrentTemperature -Maximum).Maximum / 10) - 273.15)
    if ($c -gt 5 -and $c -lt 120) { return $c }
  } catch {}
  $null
}

# Locais de lixo: usados no diagnostico e na limpeza. Nunca inclui pastas pessoais.
function Get-TTAlvosLixo {
  $u = "$env:SystemDrive\Users\*\AppData\Local"
  # Padrao = entra quando o tecnico so aperta Enter. Aviso = aparece ao lado do item.
  $a = { param($Id, $Nome, $Caminhos, $Padrao, $Aviso) [pscustomobject]@{ Id = $Id; Nome = $Nome; Caminhos = @($Caminhos); Padrao = $Padrao; Aviso = $Aviso } }
  @(
    & $a 'temp-usuarios' 'Temporarios dos usuarios'            @("$u\Temp") $true ''
    & $a 'temp-windows'  'Temporarios do Windows'              @("$env:SystemRoot\Temp") $true ''
    & $a 'wu-cache'      'Downloads do Windows Update'         @("$env:SystemRoot\SoftwareDistribution\Download") $true 'o Windows baixa de novo se precisar'
    & $a 'wu-antigo'     'Windows Update antigo (apos reset)'  @("$env:SystemRoot\SoftwareDistribution.old-*", "$env:SystemRoot\System32\catroot2.old-*") $true 'copia guardada pela opcao W'
    & $a 'delivery'      'Otimizacao de entrega (cache)'       @("$env:SystemRoot\ServiceProfiles\NetworkService\AppData\Local\Microsoft\Windows\DeliveryOptimization\Cache") $true ''
    & $a 'dumps'         'Despejos de memoria (travamentos)'   @("$env:SystemRoot\Minidump", "$env:SystemRoot\MEMORY.DMP", "$u\CrashDumps") $false 'prova da tela azul: veja a opcao E antes de apagar'
    & $a 'wer'           'Relatorios de erro do Windows'       @("$env:ProgramData\Microsoft\Windows\WER\ReportArchive", "$env:ProgramData\Microsoft\Windows\WER\ReportQueue") $true ''
    & $a 'navegadores'   'Cache dos navegadores (Edge/Chrome)' @("$u\Microsoft\Edge\User Data\*\Cache", "$u\Google\Chrome\User Data\*\Cache") $true 'logins, senhas e historico ficam'
    & $a 'miniaturas'    'Cache de miniaturas'                 @("$u\Microsoft\Windows\Explorer\thumbcache_*.db") $true 'o Windows recria'
    & $a 'lixeira'       'Lixeira (todos os usuarios)'         @("$env:SystemDrive\`$Recycle.Bin\*") $false 'arquivos que o usuario apagou: confirme com ele'
    & $a 'windows-old'   'Windows anterior (Windows.old)'      @("$env:SystemDrive\Windows.old") $false 'impede voltar para a versao anterior do Windows'
  )
}
# Arquivo esparso ou comprimido ocupa menos do que o tamanho declarado: a Otimizacao de entrega cria o arquivo
# ja com o tamanho cheio e so depois baixa (12 GB declarados que no disco eram 1 ou 2).
function Get-TTTamanhoArquivo([IO.FileInfo]$Arq) {
  if (-not ([int]$Arq.Attributes -band 0xA00)) { return $Arq.Length }   # 0x200 = esparso, 0x800 = comprimido
  try {
    if (-not ('TT.Disco' -as [type])) { Add-Type -Namespace TT -Name Disco -MemberDefinition '[DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)] public static extern uint GetCompressedFileSizeW(string f, out uint alto);' }
    $alto = [uint32]0; $baixo = [TT.Disco]::GetCompressedFileSizeW($Arq.FullName, [ref]$alto)
    if ($baixo -eq [uint32]::MaxValue -and [Runtime.InteropServices.Marshal]::GetLastWin32Error()) { return $Arq.Length }
    ([int64]$alto -shl 32) + $baixo
  } catch { $Arq.Length }
}
# Percorre na mao: no Windows PowerShell 5.1, o Get-ChildItem -Recurse as vezes lanca erro terminal
# ("The system cannot find the file specified") quando algo some no meio (cache em uso, link quebrado),
# e o -ErrorAction nao segura. Aqui cada pasta tem seu try, e links/juncoes nao sao seguidos.
function Get-TTTamanhoPasta([string]$Pasta) {
  $total = [int64]0
  $pilha = New-Object Collections.Generic.Stack[string]
  $pilha.Push($Pasta)
  while ($pilha.Count) {
    $d = $pilha.Pop()
    try {
      foreach ($f in (New-Object IO.DirectoryInfo $d).EnumerateFileSystemInfos()) {
        if ($f.Attributes -band [IO.FileAttributes]::ReparsePoint) { continue }
        if ($f -is [IO.DirectoryInfo]) { $pilha.Push($f.FullName) } elseif ([int]$f.Attributes -band 0xA00) { $total += Get-TTTamanhoArquivo $f } else { $total += $f.Length }
      }
    } catch {}
  }
  $total
}
function Get-TTTamanhoCaminhos([string[]]$Caminhos) {
  $total = [int64]0
  foreach ($c in $Caminhos) {
    foreach ($item in @(Get-Item -Path $c -Force -ErrorAction SilentlyContinue)) {
      try {
        if ($item.Attributes -band [IO.FileAttributes]::ReparsePoint) { continue }
        if ($item.PSIsContainer) { $total += Get-TTTamanhoPasta $item.FullName } else { $total += Get-TTTamanhoArquivo $item }
      } catch {}
    }
  }
  $total
}

# Velocidade do disco do sistema com o WinSAT (leitura aleatoria, leitura e escrita sequencial).
function Invoke-TTWinSat {
  $out = & "$env:SystemRoot\System32\winsat.exe" disk -drive ($env:SystemDrive.TrimEnd(':')) 2>&1 | Out-String
  $r = [ordered]@{}
  foreach ($l in $out -split "`r?`n") {
    if ($l -match 'Disk\s+(Random 16\.0 Read|Sequential 64\.0 Read|Sequential 64\.0 Write)\s+([\d\.]+)\s+MB/s') {
      $tipo = $Matches[1]; $valor = [double]::Parse($Matches[2], [Globalization.CultureInfo]::InvariantCulture)
      $nome = if ($tipo -like 'Random*') { 'Leitura aleatoria (4K)' } elseif ($tipo -like '*Read') { 'Leitura sequencial' } else { 'Escrita sequencial' }
      $r[$nome] = $valor
    }
  }
  $r
}

function Get-TTDiagnostico([switch]$ComWinSat) {
  $m = $script:TT_Maq
  $secoes = New-Object Collections.Generic.List[object]
  $cs  = Get-CimInstance Win32_ComputerSystem
  $os  = Get-CimInstance Win32_OperatingSystem
  $cpu = Get-CimInstance Win32_Processor | Select-Object -First 1
  $bios = Get-CimInstance Win32_BIOS

  Write-TT 'Equipamento e Windows...' dim
  $s = New-TTSecao 'Equipamento'
  Add-TTLinha $s 'Fabricante / modelo' $m.Equipamento
  if ($m.Serie) { Add-TTLinha $s 'Numero de serie' $m.Serie }
  Add-TTLinha $s 'Nome do computador' $env:COMPUTERNAME
  $idadeBios = if ($bios.ReleaseDate) { ((Get-Date) - $bios.ReleaseDate).Days } else { 0 }   # maquina virtual pode nao informar a data
  Add-TTLinha $s 'BIOS' "$($bios.SMBIOSBIOSVersion)$(if ($bios.ReleaseDate) { ' de {0:dd/MM/yyyy}' -f $bios.ReleaseDate })" $(if ($idadeBios -gt 730) { 'aviso' } else { 'ok' })
  if ($idadeBios -gt 730) { Add-TTLinha $s '' 'BIOS com mais de 2 anos: verificar atualizacao do fabricante' aviso }
  $secoes.Add($s)

  $s = New-TTSecao 'Windows'
  $dv = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion' -ErrorAction SilentlyContinue).DisplayVersion
  Add-TTLinha $s 'Edicao' "$($os.Caption) $dv (build $($os.BuildNumber))"
  Add-TTLinha $s 'Instalado em' ('{0:dd/MM/yyyy}' -f $os.InstallDate)
  $lig = (Get-Date) - $os.LastBootUpTime
  Add-TTLinha $s 'Ligado ha' ('{0} dias e {1} h' -f $lig.Days, $lig.Hours) $(if ($lig.Days -ge 14) { 'aviso' } else { 'ok' })
  if ($lig.Days -ge 14) { Add-TTLinha $s '' 'Muito tempo sem reiniciar: atualizacoes podem estar pendentes' aviso }
  $lic = Get-CimInstance SoftwareLicensingProduct -Filter "ApplicationID='55c92734-d682-4d71-983e-d6ec3f16059f' AND PartialProductKey IS NOT NULL" -ErrorAction SilentlyContinue | Select-Object -First 1
  if ($lic) { Add-TTLinha $s 'Ativacao' $(if ($lic.LicenseStatus -eq 1) { 'ativado' } else { 'NAO ativado' }) $(if ($lic.LicenseStatus -eq 1) { 'ok' } else { 'erro' }) }
  $secoes.Add($s)

  Write-TT 'Processador, memoria e video...' dim
  $s = New-TTSecao 'Processador e memoria'
  Add-TTLinha $s 'Processador' $cpu.Name.Trim()
  Add-TTLinha $s 'Nucleos / threads' ("{0} / {1}  (base {2:N0} MHz)" -f $cpu.NumberOfCores, $cpu.NumberOfLogicalProcessors, (Get-TTFreqBase $cpu))
  $tipos = @{ 24 = 'DDR3'; 26 = 'DDR4'; 29 = 'LPDDR3'; 30 = 'LPDDR4'; 34 = 'DDR5'; 35 = 'LPDDR5' }
  $mods = @(Get-CimInstance Win32_PhysicalMemory)
  $slots = (Get-CimInstance Win32_PhysicalMemoryArray | Measure-Object MemoryDevices -Sum).Sum
  $ramGB = [math]::Round($cs.TotalPhysicalMemory / 1GB)
  Add-TTLinha $s 'Memoria' ("{0} GB  ({1} de {2} slots usados)" -f $ramGB, $mods.Count, $slots) $(if ($ramGB -lt 8) { 'aviso' } else { 'ok' })
  foreach ($md in $mods) {
    $tipo = $tipos[[int]$md.SMBIOSMemoryType]
    Add-TTLinha $s "  $($md.DeviceLocator)" ("{0} GB {1} {2} MHz" -f ($md.Capacity / 1GB), $tipo, $md.ConfiguredClockSpeed)
  }
  if ($ramGB -lt 8) { Add-TTLinha $s '' 'Menos de 8 GB: pouco para Windows 11 + Office + navegador' aviso }
  foreach ($v in @(Get-CimInstance Win32_VideoController)) { Add-TTLinha $s 'Placa de video' $v.Name }
  $t = Get-TTTemperaturaAcpi
  if ($null -ne $t) { Add-TTLinha $s 'Temperatura (aproximada, ACPI)' "$t C" $(if ($t -ge 90) { 'erro' } elseif ($t -ge 80) { 'aviso' } else { 'ok' }) }
  $secoes.Add($s)

  Write-TT 'Armazenamento...' dim
  $s = New-TTSecao 'Armazenamento'
  foreach ($pd in @(Get-PhysicalDisk -ErrorAction SilentlyContinue)) {
    $rc = $pd | Get-StorageReliabilityCounter -ErrorAction SilentlyContinue
    $saude = "$($pd.HealthStatus)"
    Add-TTLinha $s 'Disco' ("{0}  ({1} {2}, {3:N0} GB)" -f $pd.FriendlyName, $pd.MediaType, $pd.BusType, ($pd.Size / 1GB))
    Add-TTLinha $s '  Saude (SMART)' $(if ($saude -eq 'Healthy') { 'saudavel' } else { $saude }) $(if ($saude -eq 'Healthy') { 'ok' } else { 'erro' })
    if ($null -ne $rc.Wear) {
      $vida = 100 - [int]$rc.Wear
      Add-TTLinha $s '  Vida util restante' "$vida%" $(if ($vida -le 10) { 'erro' } elseif ($vida -le 20) { 'aviso' } else { 'ok' })
    }
    if ($rc.Temperature) { Add-TTLinha $s '  Temperatura' "$($rc.Temperature) C" $(if ($rc.Temperature -ge 70) { 'aviso' } else { 'ok' }) }
    if ($rc.PowerOnHours) { Add-TTLinha $s '  Horas ligado' ('{0:N0} h' -f $rc.PowerOnHours) }
    if ($rc.ReadErrorsUncorrected) { Add-TTLinha $s '  Erros de leitura' $rc.ReadErrorsUncorrected 'erro' }
  }
  $vol = Get-PSDrive ($env:SystemDrive.TrimEnd(':'))
  $tot = $vol.Used + $vol.Free; $pct = [math]::Round($vol.Free / $tot * 100)
  Add-TTLinha $s "Espaco livre em $env:SystemDrive" ("{0} de {1} ({2}%)" -f (Format-TTBytes $vol.Free), (Format-TTBytes $tot), $pct) $(if ($pct -lt 5) { 'erro' } elseif ($pct -lt 15) { 'aviso' } else { 'ok' })
  if ($ComWinSat) {
    Write-TTEspera 'Velocidade do disco (WinSAT)...'
    $w = Invoke-TTWinSat
    if ($w.Count -eq 0) { Add-TTLinha $s 'Velocidade (WinSAT)' 'nao foi possivel medir' aviso }
    foreach ($k in $w.Keys) {
      $mb = $w[$k]
      # Referencia: SATA ~500 MB/s sequencial; NVMe >= 1000. Aleatoria 4K abaixo de 20 MB/s indica HD ou SSD com problema.
      $st = if ($k -like 'Leitura aleatoria*') { if ($mb -lt 20) { 'erro' } elseif ($mb -lt 100) { 'aviso' } else { 'ok' } } else { if ($mb -lt 150) { 'erro' } elseif ($mb -lt 400) { 'aviso' } else { 'ok' } }
      Add-TTLinha $s "  $k" ('{0:N0} MB/s' -f $mb) $st
    }
  }
  $secoes.Add($s)

  if ($m.Portatil) {
    Write-TT 'Bateria...' dim
    $s = New-TTSecao 'Bateria'
    $xml = Join-Path $env:TEMP ("tt-bateria-{0}.xml" -f $PID)
    powercfg /batteryreport /xml /output "$xml" 2>$null | Out-Null
    $bats = @()
    try { $bats = @(([xml](Get-Content $xml -Raw -ErrorAction Stop)).BatteryReport.Batteries.Battery | Where-Object { $_ -and [int64]$_.DesignCapacity -gt 0 }) } catch {}
    Remove-Item $xml -Force -ErrorAction SilentlyContinue
    foreach ($b in $bats) {   # alguns ThinkPads tem duas
      $saudeB = [math]::Round([int64]$b.FullChargeCapacity / [int64]$b.DesignCapacity * 100)
      Add-TTLinha $s 'Bateria' ("{0} {1}" -f $b.Manufacturer, $b.Id).Trim()
      Add-TTLinha $s 'Capacidade de fabrica' ('{0:N0} mWh' -f [int64]$b.DesignCapacity)
      Add-TTLinha $s 'Capacidade atual (carga cheia)' ('{0:N0} mWh' -f [int64]$b.FullChargeCapacity)
      Add-TTLinha $s 'Saude' "$saudeB%" $(if ($saudeB -lt 60) { 'erro' } elseif ($saudeB -lt 80) { 'aviso' } else { 'ok' })
      if ($saudeB -lt 60) { Add-TTLinha $s '' 'Bateria desgastada: considerar troca' erro }
      if ([int]$b.CycleCount -gt 0) { Add-TTLinha $s 'Ciclos de carga' $b.CycleCount }
    }
    if (-not $bats) { Add-TTLinha $s 'Bateria' 'sem dados (bateria ausente ou nao informada)' aviso }
    if ($m.Marca -eq 'Dell' -and $m.BiosWmi) {
      $cfg = Get-TTBiosValor 'PrimaryBattChargeCfg'
      if ($cfg) { Add-TTLinha $s 'Modo de carga (BIOS)' $cfg }
    }
    $secoes.Add($s)
  }

  if ($m.BiosWmi) {
    $s = New-TTSecao "BIOS $($m.Marca)"
    foreach ($l in Get-TTBiosResumo) { Add-TTLinha $s $l.Nome $l.Valor $l.Status }
    $secoes.Add($s)
  }

  # So le: usa o BlueScreenView se ja estiver na maquina, nunca instala daqui
  Write-TT 'Telas azuis...' dim
  $r = Get-TTTelasAzuis
  $s = New-TTSecao "Telas azuis (ultimos $TT_BsodDias dias)"
  if (-not $r.Telas) { Add-TTLinha $s 'Telas azuis' 'nenhuma' ok }
  else {
    Add-TTLinha $s 'Telas azuis' $r.Telas.Count $(if ($r.Telas.Count -ge 3) { 'erro' } else { 'aviso' })
    foreach ($t in @($r.Telas | Select-Object -First 5)) {
      $v = ('{0} {1}' -f (Format-TTCodigoBsod $t.Codigo), $t.Nome).Trim()
      if ($t.Driver) { $v += " - driver $($t.Driver)" }
      Add-TTLinha $s ('  {0:dd/MM/yyyy HH:mm}' -f $t.Hora) $v
    }
    $rep = Get-TTDriverRepetido $r.Telas
    if ($rep) { Add-TTLinha $s '' ('O driver {0} aparece em {1} telas azuis: comece por ele' -f $rep.Name, $rep.Count) aviso }
    if (-not $r.LeuDespejos) { Add-TTLinha $s '' 'Driver provavel e o que fazer: opcao E do TecnoTools' }
  }
  if ($r.Desligamentos) { Add-TTLinha $s 'Desligamentos inesperados' ('{0}, sem tela azul (ultimo em {1:dd/MM/yyyy})' -f $r.Desligamentos.Count, $r.Desligamentos[0].Hora) aviso }
  $secoes.Add($s)

  Write-TT 'Levantando o lixo (pode levar um minuto)...' dim
  $s = New-TTSecao 'Lixo que pode ser apagado (nada foi apagado)'
  $totalLixo = [int64]0
  foreach ($a in Get-TTAlvosLixo) {
    $tam = Get-TTTamanhoCaminhos $a.Caminhos
    if ($tam -lt 1MB) { continue }
    $totalLixo += $tam
    Add-TTLinha $s $a.Nome (Format-TTBytes $tam) $(if ($tam -ge 5GB) { 'aviso' } else { 'texto' })
  }
  Add-TTLinha $s 'Total' (Format-TTBytes $totalLixo) $(if ($totalLixo -ge 5GB) { 'aviso' } else { 'ok' })
  $secoes.Add($s)

  if ($script:TT_UltimoEstresse) { $secoes.Add($script:TT_UltimoEstresse) }
  $secoes
}

# Pontos de atencao, iguais na tela e no relatorio. Linha sem rotulo so explica a de cima: nao conta de novo.
function Get-TTPendencias($Secoes) { $Secoes | ForEach-Object { $_.Linhas } | Where-Object { $_.Status -in 'aviso','erro' -and $_.Rotulo } }
function Show-TTSecoes($Secoes) {
  foreach ($s in $Secoes) {
    Write-TT $s.Titulo titulo
    foreach ($l in $s.Linhas) {
      $cor = if ($l.Status -in 'ok','aviso','erro') { $l.Status } else { 'texto' }
      Write-TTValor $l.Rotulo $l.Valor $cor
    }
  }
  $pend = @(Get-TTPendencias $Secoes)
  Write-TT 'Resumo' titulo
  if ($pend.Count -eq 0) { Write-TT 'Nenhum ponto de atencao.' ok }
  else {
    $err = @($pend | Where-Object Status -eq 'erro').Count
    Write-TT ("{0} ponto(s) de atencao, {1} critico(s)." -f $pend.Count, $err) $(if ($err) { 'erro' } else { 'aviso' })
  }
}

function ConvertTo-TTHtml($Secoes) {
  $enc = { param($t) [System.Net.WebUtility]::HtmlEncode("$t") }
  # Texto do TecnoTools ganha acento, como na janela. Valor sem cor costuma vir da maquina (modelo, disco, driver): fica como esta.
  $txt = { param($t) & $enc (ConvertTo-TTAcento "$t") }
  $val = { param($l) if ($l.Status -in 'ok','aviso','erro' -or -not $l.Rotulo) { & $txt $l.Valor } else { & $enc $l.Valor } }
  $m = $script:TT_Maq
  $pend = @(Get-TTPendencias $Secoes)
  $sb = New-Object Text.StringBuilder
  [void]$sb.Append(@"
<!DOCTYPE html><html lang="pt-BR"><head><meta charset="utf-8">
<title>Diagn&oacute;stico - $(& $enc $env:COMPUTERNAME)</title>
<style>
 body{background:#080F1A;color:#C9D1D9;font:14px/1.5 Consolas,'Cascadia Mono','Courier New',monospace;margin:0;padding:32px}
 .wrap{max-width:900px;margin:0 auto}
 h1{font-size:22px;margin:0;color:#4F75FE;letter-spacing:2px} h1 span{color:#9AD2EC}
 .sub{color:#6E7681;margin:4px 0 24px}
 h2{font-size:15px;color:#4F75FE;border-bottom:1px solid #3D6BC0;padding-bottom:4px;margin:28px 0 8px}
 h2:before{content:':: ';color:#3D6BC0}
 table{width:100%;border-collapse:collapse} td{padding:3px 8px;vertical-align:top} td.r{color:#6E7681;width:38%}
 tr:hover td{background:#0E1A2B}
 .ok{color:#3FB950} .aviso{color:#E3B341} .erro{color:#F85149}
 .resumo{border:1px solid #3D6BC0;padding:12px 16px;margin-top:8px}
 .rodape{color:#6E7681;margin-top:40px;font-size:12px;border-top:1px solid #1C2A3F;padding-top:8px}
 @media print{body{background:#fff;color:#000}.r{color:#555}tr:hover td{background:none}}
</style></head><body><div class="wrap">
<h1>TECNO<span>TOOLS</span></h1>
<div class="sub">Diagn&oacute;stico de $(& $enc $m.Equipamento) &middot; $(& $enc $env:COMPUTERNAME) &middot; $(Get-Date -Format 'dd/MM/yyyy HH:mm')</div>
<h2>Resumo</h2><div class="resumo">
"@)
  if ($pend.Count -eq 0) { [void]$sb.Append('<div class="ok">[ OK ] Nenhum ponto de aten&ccedil;&atilde;o.</div>') }
  foreach ($p in $pend) {
    $pref = if ($p.Status -eq 'erro') { '[ XX ]' } else { '[ !! ]' }
    [void]$sb.Append(("<div class=""{0}"">{1} {2}: {3}</div>" -f $p.Status, $pref, (& $txt $p.Rotulo.Trim()), (& $val $p)))
  }
  [void]$sb.Append('</div>')
  foreach ($s in $Secoes) {
    [void]$sb.Append("<h2>$(& $txt $s.Titulo)</h2><table>")
    foreach ($l in $s.Linhas) {
      $cls = if ($l.Status -in 'ok','aviso','erro') { " class=""$($l.Status)""" } else { '' }
      [void]$sb.Append(("<tr><td class=""r"">{0}</td><td{1}>{2}</td></tr>" -f (& $txt $l.Rotulo), $cls, (& $val $l)))
    }
    [void]$sb.Append('</table>')
  }
  [void]$sb.Append("<div class=""rodape"">Gerado pelo TecnoTools $TT_Versao. Somente leitura: nada foi alterado no equipamento.</div></div></body></html>")
  $sb.ToString()
}

function Invoke-TTDiagnostico {
  $winsat = Read-TTSimNao -Sim Medir -Nao Pular 'Medir tambem a velocidade do disco com o WinSAT (alguns segundos)?'
  $secoes = Get-TTDiagnostico -ComWinSat:$winsat
  Show-TTSecoes $secoes
  if (-not $script:TT_PastaSegura) { Write-TT "Relatorio HTML nao gravado: a pasta $TT_Dir nao pode ser protegida." aviso; return }
  $dir = Join-Path $TT_Dir 'relatorios'
  New-Item -ItemType Directory -Path $dir -Force | Out-Null
  $arq = Join-Path $dir ("diagnostico-{0}-{1:yyyyMMdd-HHmm}.html" -f $env:COMPUTERNAME, (Get-Date))
  [IO.File]::WriteAllText($arq, (ConvertTo-TTHtml $secoes), (New-Object Text.UTF8Encoding $false))
  Write-TTSeg ''
  Write-TT "Relatorio HTML: $arq" ok
  if (Read-TTSimNao -Sim Abrir -Nao 'Agora nao' 'Abrir o relatorio agora?') { Start-Process $arq }
}

# ---------- tela azul (BSOD) ----------
# Fontes: evento 1001 do log de Sistema (o Windows grava o codigo ao reiniciar depois da tela azul), evento 41
# (desligou sem fechar o Windows; codigo 0 = travou, faltou energia ou seguraram o botao) e os minidumps de
# C:\Windows\Minidump, lidos pelo BlueScreenView (NirSoft, gratuito) para apontar o driver provavel.
$TT_BsodDias = 180
$TT_BsodRef  = 'https://learn.microsoft.com/windows-hardware/drivers/debugger/bug-check-code-reference2'

# Erros mais comuns: nome, o que costuma ser e o que fazer. Os outros codigos: referencia da Microsoft ($TT_BsodRef).
# Caso resolvido na Tecnoporto que ensine algo novo: acrescente ou ajuste aqui.
function Get-TTCatalogoBsod {
  $c = @{}
  $n = { param([int64]$Cod, $Nome, $Causa, $Fazer) $c[$Cod] = [pscustomobject]@{ Nome = $Nome; Causa = $Causa; Fazer = $Fazer } }
  $drv = 'atualizar os drivers pela ferramenta do fabricante (Dell Command Update / Lenovo System Update), comecando pelo driver provavel'
  $mem = 'testar a memoria (Diagnostico de Memoria do Windows: mdsched)'
  $dsk = 'ver a saude do disco (opcao 2 ou CrystalDiskInfo) e o firmware do SSD'
  & $n 0x0A  'IRQL_NOT_LESS_OR_EQUAL' 'driver acessou a memoria na hora errada; as vezes a propria memoria' "$drv; se repetir, $mem"
  & $n 0x19  'BAD_POOL_HEADER' 'driver ou antivirus corrompeu a memoria do sistema' "$drv; testar sem antivirus de terceiros"
  & $n 0x1A  'MEMORY_MANAGEMENT' 'memoria RAM com defeito ou driver' "$mem; se passar, $drv"
  & $n 0x1E  'KMODE_EXCEPTION_NOT_HANDLED' 'driver com defeito' $drv
  & $n 0x24  'NTFS_FILE_SYSTEM' 'erro no sistema de arquivos do disco' "chkdsk C: /f; $dsk"
  & $n 0x3B  'SYSTEM_SERVICE_EXCEPTION' 'driver (video e antivirus sao os mais comuns)' "$drv; testar sem antivirus de terceiros"
  & $n 0x50  'PAGE_FAULT_IN_NONPAGED_AREA' 'driver, memoria RAM ou disco' "$drv; $mem; $dsk"
  & $n 0x7A  'KERNEL_DATA_INPAGE_ERROR' 'o disco nao conseguiu ler um dado do Windows' "$dsk; chkdsk C: /f"
  & $n 0x7B  'INACCESSIBLE_BOOT_DEVICE' 'o Windows nao acha o disco ao ligar: modo SATA trocado na BIOS (RAID/AHCI), driver de armazenamento ou disco' "conferir o modo SATA na BIOS; $dsk"
  & $n 0x7E  'SYSTEM_THREAD_EXCEPTION_NOT_HANDLED' 'driver com defeito' $drv
  & $n 0x9F  'DRIVER_POWER_STATE_FAILURE' 'driver nao respondeu ao suspender, hibernar ou acordar (Wi-Fi, video, dock USB-C)' "$drv; atualizar a BIOS e o firmware da dock"
  & $n 0xA0  'INTERNAL_POWER_ERROR' 'falha no gerenciamento de energia (bateria, suspensao)' "atualizar a BIOS; $drv"
  & $n 0xC2  'BAD_POOL_CALLER' 'driver usou a memoria do sistema de forma errada' $drv
  & $n 0xC4  'DRIVER_VERIFIER_DETECTED_VIOLATION' 'o Verificador de Driver esta ligado e pegou um driver com defeito' "anotar o driver e desligar o verificador: verifier /reset (reinicia); $drv"
  & $n 0xD1  'DRIVER_IRQL_NOT_LESS_OR_EQUAL' 'driver com defeito (rede e Wi-Fi sao os mais comuns)' $drv
  & $n 0xE2  'MANUALLY_INITIATED_CRASH' 'tela azul provocada de proposito (teclado ou ferramenta de teste)' 'nada, se foi teste; se ninguem provocou, investigar'
  & $n 0xEF  'CRITICAL_PROCESS_DIED' 'um processo essencial do Windows parou: arquivos do sistema corrompidos ou disco' "reparar o Windows (opcao W); $dsk"
  & $n 0xF4  'CRITICAL_OBJECT_TERMINATION' 'um processo essencial parou; muitas vezes o disco ou SSD falhando' "$dsk; reparar o Windows (opcao W)"
  & $n 0x101 'CLOCK_WATCHDOG_TIMEOUT' 'um nucleo do processador parou de responder: BIOS, superaquecimento ou processador' 'atualizar a BIOS; conferir temperatura e ventoinha (opcao 3); diagnostico de hardware do fabricante'
  & $n 0x116 'VIDEO_TDR_FAILURE' 'o video travou e nao se recuperou: driver de video, superaquecimento ou placa' 'atualizar o driver de video pelo fabricante do notebook; conferir temperatura'
  & $n 0x117 'VIDEO_TDR_TIMEOUT_DETECTED' 'o video travou e o Windows recuperou (tela piscando ou congelando)' 'atualizar o driver de video pelo fabricante do notebook'
  & $n 0x119 'VIDEO_SCHEDULER_INTERNAL_ERROR' 'erro no driver de video' 'atualizar o driver de video pelo fabricante do notebook'
  & $n 0x124 'WHEA_UNCORRECTABLE_ERROR' 'o proprio hardware avisou um erro (processador, memoria ou barramento), muitas vezes por calor' "atualizar a BIOS; conferir temperatura (opcao 3); $mem; diagnostico de hardware do fabricante (ePSA / Lenovo Diagnostics)"
  & $n 0x133 'DPC_WATCHDOG_VIOLATION' 'driver demorou demais (armazenamento e firmware do SSD sao os mais comuns)' "$drv; atualizar o firmware do SSD"
  & $n 0x139 'KERNEL_SECURITY_CHECK_FAILURE' 'driver corrompeu uma estrutura do Windows; as vezes memoria' "$drv; $mem"
  & $n 0x13A 'KERNEL_MODE_HEAP_CORRUPTION' 'driver corrompeu a memoria do sistema' $drv
  & $n 0x144 'BUGCODE_USB3_DRIVER' 'erro no USB 3 (dock, hub ou aparelho USB)' 'atualizar a BIOS, o driver do chipset e o firmware da dock; testar sem os aparelhos USB'
  & $n 0x154 'UNEXPECTED_STORE_EXCEPTION' 'falha ao ler a memoria comprimida: disco/SSD ou antivirus' "$dsk; testar sem antivirus de terceiros"
  $c
}

# Arquivo do driver -> o que e e o que fazer. A primeira regra que bate decide.
function Get-TTDriverBsod([string]$Arquivo) {
  $nuc = 'parte do proprio Windows: quase sempre e sintoma, nao a causa'
  $regras = @(   # a virgula antes de cada regra impede o PowerShell de juntar tudo numa lista so
    ,@('^myfault\.sys$', 'NotMyFault (Sysinternals): tela azul provocada de proposito', 'nada: foi um teste')
    ,@('^(ntoskrnl|ntkrnlmp|ntkrnlpa|hal)\.', "nucleo do Windows; $nuc", 'ver os outros codigos e drivers; se variar muito, testar a memoria')
    ,@('^nvlddmkm', 'video NVIDIA', 'atualizar o driver de video pelo fabricante do notebook')
    ,@('^(igdkmd|igfx|igdkmdn)', 'video Intel', 'atualizar o driver de video pelo fabricante do notebook')
    ,@('^(atikm|amdkm)', 'video AMD', 'atualizar o driver de video pelo fabricante do notebook')
    ,@('^(dxgkrnl|dxgmms|watchdog)\.', "video do Windows; $nuc", 'o culpado costuma ser o driver de video: atualizar')
    ,@('^(netwtw|netwlv|netwsw|netwbw)', 'Wi-Fi Intel', 'atualizar o driver de Wi-Fi')
    ,@('^(rtwlan|rtl8|rtwlane)', 'Wi-Fi Realtek', 'atualizar o driver de Wi-Fi')
    ,@('^(qcamain|athw|athr|qcwlan|ar6k)', 'Wi-Fi Qualcomm/Atheros', 'atualizar o driver de Wi-Fi')
    ,@('^(rt640x64|rt68|rtcx21|rtux64)', 'rede cabeada Realtek (inclui docks USB-C)', 'atualizar o driver de rede e o firmware da dock')
    ,@('^(e1d|e1i|e1r|e1c)', 'rede cabeada Intel', 'atualizar o driver de rede')
    ,@('^(dlkmd|dlidusb|displaylink|dlcdcncm)', 'DisplayLink (docks e adaptadores de video USB)', 'atualizar o DisplayLink e o firmware da dock')
    ,@('^(ibtusb|btfilter|qcbtuart|bthusb|bthport)', 'Bluetooth', 'atualizar o driver de Bluetooth')
    ,@('^iastor', 'Intel Rapid Storage (armazenamento)', 'atualizar o driver Intel RST e o firmware do SSD')
    ,@('^(stornvme|storport|storahci|disk|classpnp|partmgr|volmgr|nvme)', "armazenamento do Windows; $nuc", 'ver a saude do disco e o firmware do SSD')
    ,@('^(ntfs|fltmgr)\.', "arquivos do Windows; $nuc", 'chkdsk e saude do disco; ver antivirus e backup instalados')
    ,@('^(tcpip|ndis|netio|afd)\.', "rede do Windows; $nuc", 'o culpado costuma ser driver de rede, VPN ou antivirus')
    ,@('^(usbxhci|ucx01000|usbhub3|usbccgp|usbport)\.', "USB do Windows; $nuc", 'testar sem a dock e os aparelhos USB; atualizar BIOS e chipset')
    ,@('^(wdf01000|wdfldr)\.', "framework de drivers do Windows; $nuc", 'o culpado e outro driver: ver os outros codigos')
    ,@('^(dptf|esif|ipf_)', 'gerenciamento termico Intel (DPTF / Dynamic Tuning)', 'atualizar pelo fabricante do notebook')
    ,@('^(intcaudiobus|intcdaud|intcsst|rtkvhd|cmudax)', 'audio (Intel / Realtek)', 'atualizar o driver de audio')
    ,@('^(syntp|smbdrvi|etd|elan|i2chid)', 'touchpad (Synaptics / ELAN)', 'atualizar o driver do touchpad')
    ,@('^(klif|kneps|klhk|klwfp)', 'antivirus Kaspersky', 'atualizar o antivirus ou testar sem ele')
    ,@('^(ehdrv|epfw|eamonm|edevmon)', 'antivirus ESET', 'atualizar o antivirus ou testar sem ele')
    ,@('^(asw|aswsp|avgsp)', 'antivirus Avast/AVG', 'atualizar o antivirus ou testar sem ele')
    ,@('^(mfe|mfehidk)', 'antivirus McAfee', 'atualizar o antivirus ou remover (opcao A)')
    ,@('^(symefa|srtsp|symevnt|bhdrvx)', 'antivirus Norton/Symantec', 'atualizar o antivirus ou testar sem ele')
    ,@('^(bdselfpr|gzflt|trufos|avc3|avckf)', 'antivirus Bitdefender', 'atualizar o antivirus ou testar sem ele')
    ,@('^(sentinel|csagent|cyopt|cyvr)', 'protecao corporativa (SentinelOne / CrowdStrike / Cylance / Cortex)', 'falar com quem administra a protecao')
    ,@('^(wdfilter|wdnisdrv|wdboot)\.', 'Microsoft Defender', 'atualizar o Windows; se repetir, ver outros antivirus instalados')
    ,@('^(vsdatant|fortips|ftsvnic|pangpd|vpnva|acsock)', 'VPN (Check Point / FortiClient / GlobalProtect / Cisco)', 'atualizar o cliente de VPN')
  )
  foreach ($r in $regras) { if ($Arquivo -match $r[0]) { return [pscustomobject]@{ Descricao = $r[1]; Fazer = $r[2] } } }
  $null
}

# Evento do log -> tela azul. 1001: param1 = "0x0000009f (p1, p2, p3, p4)", param2 = arquivo de despejo.
# 41: BugcheckCode (decimal; 0 = desligou sem tela azul).
function ConvertFrom-TTEventoBsod($Evento) {
  $v = @($Evento.Properties | ForEach-Object { $_.Value })
  if ($Evento.Id -eq 1001) {
    if ("$($v[0])" -notmatch '0x([0-9a-fA-F]+)\s*\(([^)]*)\)') { return }
    return [pscustomobject]@{ Hora = $Evento.TimeCreated; Codigo = [Convert]::ToInt64($Matches[1], 16); Param = $Matches[2].Trim(); Despejo = "$($v[1])"; Fonte = 'tela azul' }
  }
  [pscustomobject]@{ Hora = $Evento.TimeCreated; Codigo = [int64]"$($v[0])"; Param = ''; Despejo = ''; Fonte = 'desligamento' }
}
function Get-TTEventosBsod {
  $f = @{ LogName = 'System'; Id = 1001, 41; StartTime = (Get-Date).AddDays(-$TT_BsodDias) }
  @(Get-WinEvent -FilterHashtable $f -ErrorAction SilentlyContinue |
    Where-Object { $_.ProviderName -in 'Microsoft-Windows-WER-SystemErrorReporting', 'Microsoft-Windows-Kernel-Power' } |
    ForEach-Object { ConvertFrom-TTEventoBsod $_ })
}

# XML do BlueScreenView -> uma linha por despejo. Os campos sao achados pelo nome (sem depender da ordem das colunas)
# e a codificacao pelo BOM; sem BOM tenta UTF-8 e cai para a pagina de codigo do Windows.
function ConvertFrom-TTXmlBlueScreenView([byte[]]$Bytes) {
  if (-not $Bytes -or $Bytes.Count -lt 4) { return }
  $txt = if ($Bytes[0] -eq 0xEF -and $Bytes[1] -eq 0xBB -and $Bytes[2] -eq 0xBF) { [Text.Encoding]::UTF8.GetString($Bytes, 3, $Bytes.Count - 3) }
    elseif ($Bytes[0] -eq 0xFF -and $Bytes[1] -eq 0xFE) { [Text.Encoding]::Unicode.GetString($Bytes, 2, $Bytes.Count - 2) }
    else {
      try { (New-Object Text.UTF8Encoding $false, $true).GetString($Bytes) }
      catch { try { [Text.Encoding]::GetEncoding([Globalization.CultureInfo]::CurrentCulture.TextInfo.ANSICodePage).GetString($Bytes) } catch { [Text.Encoding]::GetEncoding(28591).GetString($Bytes) } }
    }
  $doc = New-Object Xml.XmlDocument
  try { $doc.LoadXml(($txt -replace '^\s*<\?xml[^>]*\?>', '')) } catch { return }
  foreach ($it in @($doc.DocumentElement.ChildNodes)) {
    if ($it.NodeType -ne 'Element') { continue }
    $c = @{}
    foreach ($f in @($it.ChildNodes)) { if ($f.NodeType -eq 'Element') { $c[($f.LocalName -replace '[^A-Za-z0-9]', '').ToLower()] = $f.InnerText.Trim() } }
    if (-not $c['dumpfile']) { continue }
    $cod = if ($c['bugcheckcode'] -match '^(0x)?([0-9a-fA-F]+)$') { [Convert]::ToInt64($Matches[2], 16) } else { $null }
    [pscustomobject]@{
      Arquivo = $c['dumpfile']; Codigo = $cod; Nome = $c['bugcheckstring']; Driver = $c['causedbydriver']
      Descricao = $c['filedescription']; Produto = $c['productname']; Empresa = $c['company']; Versao = $c['fileversion']
    }
  }
}
function Read-TTBlueScreenView([string]$Exe, [string]$Pasta) {
  # Sem janela: le a pasta de minidumps e grava o XML (/sxml), que e lido e apagado em seguida
  $xml = Join-Path $env:TEMP ("tt-bsv-{0}.xml" -f $PID)
  Remove-Item -LiteralPath $xml -Force -ErrorAction SilentlyContinue
  try {
    $p = Start-Process -FilePath $Exe -ArgumentList @('/MiniDumpFolder', "`"$Pasta`"", '/sxml', "`"$xml`"") -WindowStyle Hidden -PassThru -ErrorAction Stop
    if (-not $p.WaitForExit(120000)) { try { $p.Kill() } catch {}; Write-TT 'O BlueScreenView nao respondeu em 2 minutos.' aviso; return }
    if (Test-Path -LiteralPath $xml) { ConvertFrom-TTXmlBlueScreenView ([IO.File]::ReadAllBytes($xml)) }
  } catch { Write-TT "BlueScreenView: $($_.Exception.Message)" aviso }
  finally { Remove-Item -LiteralPath $xml -Force -ErrorAction SilentlyContinue }
}

# Junta as fontes numa lista de telas azuis (mais recente primeiro). Cada evento 1001 pega o driver do minidump de
# mesmo nome; minidump sem evento (log apagado) entra sozinho; evento 41 com codigo so entra se nao houver 1001
# perto (o Windows grava os dois no reinicio). Evento 41 com codigo 0 nao e tela azul: fica de fora.
function Merge-TTTelasAzuis([array]$Eventos, [array]$Dumps, [array]$Arquivos) {
  $cat = Get-TTCatalogoBsod
  $hora = @{}; foreach ($a in $Arquivos) { $hora[$a.Name.ToLower()] = $a.LastWriteTime }
  $porArq = @{}; foreach ($d in $Dumps) { $porArq["$($d.Arquivo)".ToLower()] = $d }
  $usados = @{}
  $novo = { param($Hora, $Codigo, $Param, $Dump, $Despejo)
    $info = $cat[[int64]$Codigo]
    $nome = if ($Dump.Nome) { $Dump.Nome } elseif ($info) { $info.Nome } else { '' }
    [pscustomobject]@{ Hora = $Hora; Codigo = [int64]$Codigo; Nome = $nome; Param = $Param; Driver = "$($Dump.Driver)"
      DriverInfo = $(if ($Dump.Driver) { Get-TTDriverBsod $Dump.Driver }); Empresa = "$($Dump.Empresa)"; Produto = "$($Dump.Produto)"
      Info = $info; Despejo = $Despejo }
  }
  $telas = New-Object Collections.Generic.List[object]
  $bsod = @($Eventos | Where-Object Fonte -eq 'tela azul')
  foreach ($e in $bsod) {
    $leaf = if ($e.Despejo) { (Split-Path $e.Despejo -Leaf).ToLower() } else { '' }
    $d = if ($leaf) { $porArq[$leaf] }
    if ($d) { $usados[$leaf] = $true }
    $telas.Add((& $novo $e.Hora $e.Codigo $e.Param $d $e.Despejo))
  }
  foreach ($d in $Dumps) {
    $k = "$($d.Arquivo)".ToLower()
    if ($usados[$k] -or $null -eq $d.Codigo) { continue }
    $telas.Add((& $novo $hora[$k] $d.Codigo '' $d $d.Arquivo))
  }
  foreach ($e in @($Eventos | Where-Object { $_.Fonte -eq 'desligamento' -and $_.Codigo -ne 0 })) {
    $perto = @($telas | Where-Object { $_.Hora -and [Math]::Abs(($_.Hora - $e.Hora).TotalMinutes) -le 15 })
    if (-not $perto) { $telas.Add((& $novo $e.Hora $e.Codigo '' $null '')) }
  }
  @($telas | Sort-Object Hora -Descending)
}

function Get-TTBlueScreenView([switch]$Baixar) {
  $exe = (Find-TTFerramentas)['BlueScreenView']
  if (-not $exe -and $Baixar) { $exe = Save-TTFerramenta (Get-TTListaFerramentas | Where-Object { $_.Nome -eq 'BlueScreenView' }) }
  $exe
}
# Tudo junto: eventos + minidumps (com o BlueScreenView, se ja estiver na maquina ou se o tecnico aceitar baixar).
function Get-TTTelasAzuis([switch]$Perguntar) {
  $ev = @(Get-TTEventosBsod)
  $pasta = "$env:SystemRoot\Minidump"
  $arqs = @(Get-ChildItem -LiteralPath $pasta -Filter *.dmp -File -ErrorAction SilentlyContinue)
  $dumps = @()
  if ($arqs) {
    $exe = Get-TTBlueScreenView
    if (-not $exe -and $Perguntar) {
      Write-TT "Ha $($arqs.Count) arquivo(s) de despejo. O BlueScreenView (NirSoft, gratuito) le esses arquivos e aponta o driver provavel." texto
      if (Read-TTSimNao -Sim Baixar -Nao Pular 'Baixar o BlueScreenView? Ele nao e instalado.') { $exe = Get-TTBlueScreenView -Baixar }
    }
    if ($exe) { Write-TT 'Lendo os despejos com o BlueScreenView...' dim; $dumps = @(Read-TTBlueScreenView $exe $pasta) }
  }
  [pscustomobject]@{
    Telas = @(Merge-TTTelasAzuis $ev $dumps $arqs)
    Desligamentos = @($ev | Where-Object { $_.Fonte -eq 'desligamento' -and $_.Codigo -eq 0 } | Sort-Object Hora -Descending)
    Arquivos = $arqs.Count; LeuDespejos = ($dumps.Count -gt 0)
  }
}
# Driver que se repete (fora as partes do proprio Windows) e o melhor candidato.
function Get-TTDriverRepetido([array]$Telas) {
  $g = @($Telas | Where-Object { $_.Driver -and $_.Driver -notmatch '^(ntoskrnl|ntkrnlmp|hal)\.' } | Group-Object Driver | Sort-Object Count -Descending | Select-Object -First 1)
  if ($g -and $g[0].Count -ge 2) { $g[0] }
}
function Format-TTCodigoBsod([int64]$Codigo) { '0x{0:X8}' -f $Codigo }

function Invoke-TTTelaAzul {
  Write-TT "Tela azul (BSOD) nos ultimos $TT_BsodDias dias" titulo
  $r = Get-TTTelasAzuis -Perguntar
  $telas = $r.Telas
  if (-not $telas) { Write-TT 'Nenhuma tela azul registrada.' ok }
  foreach ($t in @($telas | Select-Object -First 10)) {
    Write-TTSeg ''
    Write-TTSeg ("   {0:dd/MM/yyyy HH:mm}  " -f $t.Hora) dim -SemQuebra
    Write-TTSeg ("{0}  {1}" -f (Format-TTCodigoBsod $t.Codigo), $(if ($t.Nome) { $t.Nome } else { '(codigo fora da tabela)' })) erro
    if ($t.Driver) {
      $quem = if ($t.DriverInfo) { $t.DriverInfo.Descricao } else { (@($t.Produto, $t.Empresa) | Where-Object { $_ }) -join ' - ' }
      Write-TTValor 'Driver provavel' ("{0}{1}" -f $t.Driver, $(if ($quem) { "  ($quem)" })) aviso
    }
    if ($t.Info) { Write-TTValor 'O que costuma ser' $t.Info.Causa; Write-TTValor 'O que fazer' $t.Info.Fazer }
    if ($t.DriverInfo -and $t.DriverInfo.Fazer -ne $t.Info.Fazer) { Write-TTValor 'Sobre o driver' $t.DriverInfo.Fazer }
  }
  if ($telas.Count -gt 10) { Write-TTSeg ''; Write-TT "Mais $($telas.Count - 10) tela(s) azul(is) antes dessas." dim }
  Write-TTSeg ''
  $rep = Get-TTDriverRepetido $telas
  if ($rep) { Write-TT ("O driver {0} aparece em {1} das {2} telas azuis: comece por ele." -f $rep.Name, $rep.Count, $telas.Count) erro }
  $codRep = @($telas | Group-Object Codigo | Where-Object Count -ge 2 | Sort-Object Count -Descending | Select-Object -First 1)
  if ($codRep -and -not $rep) { Write-TT ("O erro {0} se repetiu {1} vezes." -f (Format-TTCodigoBsod ([int64]$codRep[0].Name)), $codRep[0].Count) erro }
  if ($telas -and $r.Arquivos -eq 0) { Write-TT 'Os arquivos de despejo foram apagados (limpeza de disco?): da para ver o codigo, mas nao o driver.' dim }
  elseif ($r.Arquivos -and -not $r.LeuDespejos) { Write-TT 'Sem o BlueScreenView o driver provavel nao aparece; o codigo e a orientacao valem.' dim }
  if ($r.Desligamentos) {
    Write-TT ("Desligamentos inesperados sem tela azul: {0} (ultimo em {1:dd/MM/yyyy HH:mm}). Travou, faltou energia ou seguraram o botao." -f $r.Desligamentos.Count, $r.Desligamentos[0].Hora) aviso
  }
  if ($telas) { Write-TT "Todos os codigos (Microsoft): $TT_BsodRef" dim }
  $cc = 'HKLM:\SYSTEM\CurrentControlSet\Control\CrashControl'
  if ((Get-ItemProperty -LiteralPath $cc -ErrorAction SilentlyContinue).CrashDumpEnabled -eq 0) {
    Write-TT 'O Windows nao esta gravando despejos: a proxima tela azul nao vai deixar arquivo para analisar.'
    if (Read-TTSimNao -Sim Ligar 'Ligar o despejo pequeno (minidump, poucos MB por tela azul)?' leve 'O Windows passa a guardar um arquivo pequeno a cada tela azul.') {
      Set-ItemProperty -LiteralPath $cc -Name CrashDumpEnabled -Value 3 -Type DWord
      Write-TT 'Minidump ligado. Vale a partir da proxima tela azul.' ok
      Add-TTLog ("{0:yyyy-MM-dd HH:mm:ss}  Tela azul: minidump ligado (CrashDumpEnabled 0 -> 3)" -f (Get-Date))
    }
  }
}

# ---------- teste de estresse ----------
function Get-TTFreqBase($Cpu) {
  # MaxClockSpeed nem sempre e a base (ex.: 1382 num i5-1135G7 de 2,4 GHz); o nome Intel traz "@ 2.40GHz".
  if ($Cpu.Name -match '@\s*([\d\.]+)\s*GHz') { return [int]([double]::Parse($Matches[1], [Globalization.CultureInfo]::InvariantCulture) * 1000) }
  [int]$Cpu.MaxClockSpeed
}
function Get-TTFreqAtual {
  # Contadores via CIM (nomes nao traduzidos). MHz efetivo = frequencia nominal x % de desempenho.
  $p = Get-CimInstance Win32_PerfFormattedData_Counters_ProcessorInformation -Filter "Name='_Total'" -ErrorAction SilentlyContinue
  if ($p) { [pscustomobject]@{ MHz = [math]::Round($p.ProcessorFrequency * $p.PercentProcessorPerformance / 100); Uso = [int]$p.PercentProcessorTime } }
}

function Invoke-TTEstresse {
  if ($script:TT_Janela) {
    $min = Read-TTUma 'Por quanto tempo?' @(@{ Id = 1; Nome = '1 minuto' }, @{ Id = 2; Nome = '2 minutos'; Detalhe = 'recomendado' }, @{ Id = 3; Nome = '5 minutos' }, @{ Id = 4; Nome = '10 minutos' })
    if ($min -eq '0') { return }
    $min = "$(@(1, 2, 5, 10)[[int]$min - 1])"
  } else { $min = Read-TT 'Duracao em minutos (Enter = 2, maximo 10)' }
  if (-not $min) { $min = '2' }
  if ($min -notmatch '^\d{1,9}$' -or [int]$min -lt 1 -or [int]$min -gt 10) { Write-TT 'Duracao invalida.' aviso; return }
  $bat = Get-CimInstance Win32_Battery -ErrorAction SilentlyContinue
  if ($bat -and -not (Test-TTNaTomada)) {
    Write-TT 'Na bateria o resultado fica limitado pelo plano de energia. Ligue na tomada para um teste real.' aviso
    if (-not (Read-TTSimNao -Sim Continuar 'Continuar mesmo assim?')) { Write-TT 'Cancelado. O teste nao rodou.' dim; return }
  }
  Write-TT "Todos os nucleos em 100% por $min min. O equipamento vai esquentar e a ventoinha vai acelerar." aviso
  if (-not $script:TT_Janela) { Write-TT 'Para interromper: Ctrl+C (a carga para sozinha no fim do tempo).' dim }
  if (-not (Read-TTSimNao -Sim Iniciar 'Iniciar o teste?' cuidado 'O computador esquenta e fica lento ate o fim. Salve os arquivos abertos; da para parar a qualquer momento.')) { Write-TT 'Cancelado. O teste nao rodou.' dim; return }

  $seg = [int]$min * 60
  $n = [Environment]::ProcessorCount
  $cpu = Get-CimInstance Win32_Processor | Select-Object -First 1
  $base = Get-TTFreqBase $cpu
  $carga = { param($s) $fim = [DateTime]::UtcNow.AddSeconds($s); $x = 0.0; while ([DateTime]::UtcNow -lt $fim) { for ($i = 0; $i -lt 200000; $i++) { $x = [Math]::Sqrt($x + $i) } } }
  $pool = [runspacefactory]::CreateRunspacePool(1, $n); $pool.Open()
  $trab = for ($i = 0; $i -lt $n; $i++) { $p = [powershell]::Create(); $p.RunspacePool = $pool; [void]$p.AddScript($carga).AddArgument($seg); [pscustomobject]@{ P = $p; H = $p.BeginInvoke() } }
  $amostras = New-Object Collections.Generic.List[object]
  $cheio = if ($script:TT_Ansi) { [string][char]0x2588 } else { '#' }
  $vazio = if ($script:TT_Ansi) { [string][char]0x2591 } else { '.' }
  $escala = [math]::Max($base * 2, 1)
  $t0 = Get-Date
  Write-TT "Estresse iniciado: $n threads, $min min, base $base MHz" dim
  $parou = { $script:TT_Janela -and $script:TT_Janela.Parar }   # botao Parar
  if ($script:TT_Janela) { $script:TT_Janela.Fila.Enqueue(@{ T = 'parar' }) }
  try {
    while (((Get-Date) - $t0).TotalSeconds -lt $seg -and -not (& $parou)) {
      Start-Sleep -Seconds 2
      $f = Get-TTFreqAtual; if (-not $f) { continue }
      $temp = Get-TTTemperaturaAcpi
      $dec = [int]((Get-Date) - $t0).TotalSeconds
      $amostras.Add([pscustomobject]@{ Seg = $dec; MHz = $f.MHz; Uso = $f.Uso; Temp = $temp })
      $q = [math]::Min(20, [math]::Round($f.MHz / $escala * 20))
      $cor = if ($f.MHz -lt $base * 0.9) { 'erro' } elseif ($f.MHz -lt $base * 1.2) { 'aviso' } else { 'ok' }
      Write-TTSeg ("`r  {0,4}s/{1}s  " -f $dec, $seg) dim -SemQuebra
      Write-TTSeg ("{0,5:N0} MHz " -f $f.MHz) $cor -SemQuebra
      Write-TTSeg (($cheio * $q) + ($vazio * (20 - $q))) $cor -SemQuebra
      Write-TTSeg ("  uso {0,3}%" -f [math]::Min($f.Uso, 100)) texto -SemQuebra
      Write-TTSeg $(if ($null -ne $temp) { "  ~$temp C  " } else { '      ' }) texto -SemQuebra
    }
  } finally {
    foreach ($w in $trab) { try { $w.P.Stop(); $w.P.Dispose() } catch {} }
    $pool.Close(); $pool.Dispose()
    Write-TTSeg ''
  }
  if (& $parou) { $seg = [int]((Get-Date) - $t0).TotalSeconds; Write-TT "Interrompido aos $seg s." aviso }
  if ($amostras.Count -lt 5) { Write-TT 'Poucas amostras para avaliar.' aviso; return }

  $ini = ($amostras | Where-Object Seg -le 20 | Measure-Object MHz -Average).Average
  $ult = $amostras | Where-Object { $_.Seg -ge ($seg - 30) }
  $fim = ($ult | Measure-Object MHz -Average).Average
  $est = $amostras | Measure-Object MHz -Average -Minimum -Maximum
  $queda = if ($ini) { [math]::Round(($ini - $fim) / $ini * 100) } else { 0 }
  $tmax = ($amostras | Where-Object { $null -ne $_.Temp } | Measure-Object Temp -Maximum).Maximum

  $s = New-TTSecao ("Teste de estresse da CPU ({0} min, {1:dd/MM HH:mm})" -f $min, $t0)
  Add-TTLinha $s 'Frequencia base' ('{0:N0} MHz' -f $base)
  Add-TTLinha $s 'Inicio (primeiros 20 s)' ('{0:N0} MHz' -f $ini)
  Add-TTLinha $s 'Final (ultimos 30 s)' ('{0:N0} MHz' -f $fim) $(if ($fim -lt $base * 0.9) { 'erro' } elseif ($queda -gt 25) { 'aviso' } else { 'ok' })
  Add-TTLinha $s 'Minima / media / maxima' ('{0:N0} / {1:N0} / {2:N0} MHz' -f $est.Minimum, $est.Average, $est.Maximum)
  if ($tmax) { Add-TTLinha $s 'Temperatura maxima (aprox.)' "$tmax C" $(if ($tmax -ge 95) { 'erro' } elseif ($tmax -ge 85) { 'aviso' } else { 'ok' }) }
  if ($fim -lt $base * 0.9) {
    Add-TTLinha $s 'Veredito' 'CPU abaixo da frequencia base sob carga: provavel superaquecimento (limpeza, pasta termica) ou limite de energia' erro
  } elseif ($queda -gt 25) {
    Add-TTLinha $s 'Veredito' "Frequencia caiu $queda% durante o teste: limite termico ou de energia" aviso
  } else {
    Add-TTLinha $s 'Veredito' 'Desempenho estavel sob carga' ok
  }
  $script:TT_UltimoEstresse = $s
  Show-TTSecoes @($s)
  Write-TT 'O resultado entra no proximo relatorio HTML desta sessao (opcao 2).' dim
  # Bug do Windows confirmado pela Microsoft (atualizacoes de nov/dez 2026): o Gerenciador de Tarefas mostra a velocidade parada na base.
  Write-TT 'O Gerenciador de Tarefas pode mostrar a velocidade parada (bug do Windows desde nov/2026). A medicao acima e a real.' dim
}

# ---------- acoes ----------
# "2" (pensando em GHz) viraria 2 MHz e deixaria o notebook se arrastando na bateria: pergunta de novo.
function Read-TTLimiteBateria {
  $vale = Get-TTEnergia SUB_PROCESSOR PROCFREQMAX   # nao chamar de $e: esconderia o $E das cores do terminal
  $agora = $(if ($vale) { "agora: $(Format-TTLimite $vale.DC), " })
  if ($script:TT_Janela) {
    $at = $(if ($vale) { switch ($vale.DC) { 2000 { 1 } 1500 { 2 } 3000 { 3 } 0 { 4 } default { 5 } } })
    $r = Read-TTUma 'Velocidade maxima do processador na bateria (aplica ao escolher)' @(
      @{ Id = 1; Nome = '2000 MHz'; Detalhe = 'equilibrio entre duracao da bateria e velocidade (recomendado)' }
      @{ Id = 2; Nome = '1500 MHz'; Detalhe = 'a bateria dura mais, o computador fica mais lento' }
      @{ Id = 3; Nome = '3000 MHz'; Detalhe = 'mais rapido, gasta mais' }
      @{ Id = 4; Nome = 'Sem limite' }
      @{ Id = 5; Nome = 'Outro valor'; Detalhe = $(if ($at -eq 5) { "agora: $(Format-TTLimite $vale.DC); clique para digitar outro" } else { 'digitar em MHz' }) }) -Atual $at
    if ($r -eq '0') { return }
    if ($r -ne '5') { return @(2000, 1500, 3000, 0)[[int]$r - 1] }
  }
  while ($true) {
    if ($script:TT_Janela) { $v = Read-TTCampo "Limite em MHz, de 800 a 9999 ($($agora)0 = sem limite)" $(if ($at -eq 5) { "$($vale.DC)" } else { '2000' }); if ($null -eq $v) { return } }
    else { $v = Read-TT "Limite de frequencia na bateria em MHz ($($agora)Enter = 2000, 0 = sem limite)" }
    if (-not $v) { return 2000 }
    if ($v -match '^\d{1,4}$' -and ([int]$v -eq 0 -or [int]$v -ge 800)) { return [int]$v }
    Write-TT 'Use 0 ou um valor de 800 a 9999 (2 GHz = 2000).' aviso
  }
}
# Devolve $false se o tecnico cancelou no meio: quem chamou para por ali.
function Set-TTPerfilDesempenho {
  Show-TTEnergia -SoCpu
  $termico = $null
  $t = $TT_Termico[$script:TT_Maq.Marca]
  if ($t -and $script:TT_Maq.BiosWmi -and $null -ne (Get-TTBiosValor $t[0])) {
    $termico = Read-TTPerfilTermico
    if (-not $termico) { Write-TT 'Nada escolhido ou opcao invalida: o perfil de desempenho nao foi aplicado.' dim; return $false }
  }
  $lim = Read-TTLimiteBateria
  if ($null -eq $lim) { Write-TT 'Cancelado. O perfil de desempenho nao foi aplicado.' dim; return $false }
  New-TTPontoRestauracao
  if ($termico) { [void](Set-TTBios $t[0] $termico) }
  $g = [Guid]'ded574b5-45a0-4f42-8737-46345c09c238'
  [void][TT.Power]::PowerSetUserConfiguredACPowerMode([ref]$g)
  # Minimo 5% (padrao do Windows): com 100% a CPU fica perto do maximo ate parada, esquenta e nao ganha desempenho real.
  Invoke-PowerCfg /setacvalueindex $TT_Scheme SUB_PROCESSOR PROCTHROTTLEMIN 5
  Invoke-PowerCfg /setacvalueindex $TT_Scheme SUB_PROCESSOR PROCTHROTTLEMAX 100
  Invoke-PowerCfg /setacvalueindex $TT_Scheme SUB_PROCESSOR PERFBOOSTMODE 2
  Invoke-PowerCfg /setacvalueindex $TT_Scheme SUB_PROCESSOR PROCFREQMAX 0
  Invoke-PowerCfg /setdcvalueindex $TT_Scheme SUB_PROCESSOR PROCFREQMAX $lim
  Invoke-PowerCfg /setacvalueindex $TT_Scheme SUB_PCIEXPRESS ASPM 0
  Invoke-PowerCfg /setacvalueindex $TT_Scheme 2a737441-1930-4402-8d77-b2bebba308a3 48e6b7a6-50f5-4782-a5d4-53bb8f07e226 0
  Invoke-PowerCfg /setacvalueindex $TT_Scheme SUB_DISK DISKIDLE 0
  Invoke-PowerCfg /setactive $TT_Scheme
  Write-TT "Windows: tomada em desempenho maximo; bateria $(if ($lim) { "limitada a $lim MHz" } else { 'sem limite' })." ok
  $true
}

# O powercfg recusa sem dar erro (maquina virtual, firmware, politica): quem diz se funcionou e o arquivo.
function Switch-TTHibernacao([bool]$Ligar) {
  $como = if ($Ligar) { 'ligada' } else { 'desligada' }
  powercfg /h $(if ($Ligar) { 'on' } else { 'off' }) | Out-Null
  if ([bool](Get-TTHiberfil) -eq $Ligar) { Write-TT "Hibernacao $como." ok } else { Write-TT "A hibernacao nao foi $($como): o Windows recusou (maquina virtual, firmware ou politica)." erro }
}
function Set-TTHibernacao {
  if ($h = Get-TTHiberfil) {
    if (Read-TTSimNao -Sim Desligar "Hibernacao esta ligada e ocupa $(Format-TTBytes $h.Length). Desligar?" cuidado 'Apaga o hiberfil.sys, libera o espaco e desliga a Inicializacao Rapida. Para religar, use esta mesma opcao.') { Switch-TTHibernacao $false }
  } else {
    if (Read-TTSimNao -Sim Religar 'Hibernacao esta desligada. Religar?' leve 'Volta a ocupar alguns GB no disco. Para desligar, use esta mesma opcao.') { Switch-TTHibernacao $true }
  }
}

function Set-TTAcaoTampa {
  $l = Get-TTEnergia SUB_BUTTONS LIDACTION
  if ($script:TT_Janela) {
    $ops = @(for ($i = 0; $i -lt 4; $i++) { @{ Id = $i + 1; Nome = $TT_AcoesTampa[$i] } })
    $ac = [int](Read-TTUma 'Ao fechar a tampa NA TOMADA' $ops -Atual $(if ($l) { $l.AC + 1 })) - 1; if ($ac -lt 0) { return }
    $dc = [int](Read-TTUma 'Ao fechar a tampa NA BATERIA (aplica ao escolher)' $ops -Atual $(if ($l) { $l.DC + 1 })) - 1; if ($dc -lt 0) { return }
  } else {
    if ($l) { Write-TTValor 'Agora' "tomada = $($TT_AcoesTampa[$l.AC])  |  bateria = $($TT_AcoesTampa[$l.DC])" }
    Write-TT '0 = Nada   1 = Suspender   2 = Hibernar   3 = Desligar' dim
    $ac = Read-TT 'Ao fechar a tampa NA TOMADA'
    $dc = Read-TT 'Ao fechar a tampa NA BATERIA'
  }
  if ($ac -notmatch '^[0-3]$' -or $dc -notmatch '^[0-3]$') { Write-TT 'Valores invalidos, nada alterado.' aviso; return }
  if (($ac -eq '2' -or $dc -eq '2') -and -not (Get-TTHiberfil)) { Write-TT 'Hibernacao esta desligada; a opcao Hibernar nao vai funcionar.' aviso }
  Invoke-PowerCfg /setacvalueindex $TT_Scheme SUB_BUTTONS LIDACTION $ac
  Invoke-PowerCfg /setdcvalueindex $TT_Scheme SUB_BUTTONS LIDACTION $dc
  Invoke-PowerCfg /setactive $TT_Scheme
  Write-TT 'Acao da tampa configurada.' ok
}

# Apaga o CONTEUDO dos caminhos (a pasta fica). Trava de seguranca: nunca entra em pastas pessoais.
function Remove-TTConteudo([string[]]$Caminhos) {
  foreach ($c in $Caminhos) {
    foreach ($item in @(Get-Item -Path $c -Force -ErrorAction SilentlyContinue)) {
      # Pasta que e atalho (juncao) para outro lugar: apagar o conteudo apagaria o destino, que pode ser qualquer pasta
      if ($item.Attributes -band [IO.FileAttributes]::ReparsePoint) { Write-TT "Atalho para outra pasta, ignorado: $($item.FullName)" aviso; continue }
      if ($item.FullName -match '\\(Desktop|Documents|Documentos|Downloads|Pictures|Imagens|Videos|Music|Musicas|OneDrive[^\\]*)(\\|$)') {
        Write-TT "Protegido, ignorado: $($item.FullName)" aviso; continue
      }
      # try: arquivo em uso ou que some no meio nao pode derrubar a limpeza inteira
      if ($item.PSIsContainer) {
        foreach ($f in @(Get-ChildItem -LiteralPath $item.FullName -Force -ErrorAction SilentlyContinue)) {
          try { Remove-Item -LiteralPath $f.FullName -Recurse -Force -ErrorAction SilentlyContinue } catch {}
        }
      }
      else { try { Remove-Item -LiteralPath $item.FullName -Force -ErrorAction SilentlyContinue } catch {} }
    }
  }
}

function Clear-TTAlvo($Alvo) {
  switch ($Alvo.Id) {
    'wu-cache' {
      Stop-Service wuauserv, bits -Force -ErrorAction SilentlyContinue
      Remove-TTConteudo $Alvo.Caminhos
      Start-Service bits, wuauserv -ErrorAction SilentlyContinue
    }
    'delivery' {
      if (Get-Command Delete-DeliveryOptimizationCache -ErrorAction SilentlyContinue) {
        Delete-DeliveryOptimizationCache -Force -ErrorAction SilentlyContinue
        # O comando volta antes de o servico terminar de apagar: espera zerar, ou 5 s sem diminuir (no maximo 1 min)
        $fim = (Get-Date).AddSeconds(60); $menor = [int64]::MaxValue; $parado = 0
        while ($parado -lt 10 -and (Get-Date) -lt $fim -and ($t = Get-TTTamanhoCaminhos $Alvo.Caminhos) -ge 1MB) {
          if ($t -lt $menor) { $menor = $t; $parado = 0 } else { $parado++ }
          Start-Sleep -Milliseconds 500
        }
      }
      else { Stop-Service DoSvc -Force -ErrorAction SilentlyContinue; Remove-TTConteudo $Alvo.Caminhos; Start-Service DoSvc -ErrorAction SilentlyContinue }
    }
    'wu-antigo' {
      # Copias .old da opcao W: sai a pasta inteira, nao so o conteudo
      foreach ($d in @(Get-Item -Path $Alvo.Caminhos -Force -ErrorAction SilentlyContinue)) {
        try { Remove-Item -LiteralPath $d.FullName -Recurse -Force -ErrorAction SilentlyContinue } catch {}
      }
    }
    'windows-old' {
      # Jeito oficial: Limpeza de Disco com o item "Instalacoes anteriores" (as permissoes do Windows.old impedem apagar direto)
      $k = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\VolumeCaches\Previous Installations'
      if (Test-Path $k) {
        Set-ItemProperty $k -Name StateFlags0777 -Value 2 -Type DWord
        Start-Process cleanmgr.exe -ArgumentList '/sagerun:777' -Wait
        Remove-ItemProperty $k -Name StateFlags0777 -ErrorAction SilentlyContinue
      } else { Write-TT 'Limpeza de Disco do Windows indisponivel; Windows.old mantido.' aviso }
    }
    default { Remove-TTConteudo $Alvo.Caminhos }
  }
}

function Invoke-TTLimpeza {
  Write-TTEspera 'Levantando o que pode ser apagado. Nada sera apagado sem confirmar.'
  $alvos = @(foreach ($a in Get-TTAlvosLixo) {
    $t = Get-TTTamanhoCaminhos $a.Caminhos
    if ($t -ge 1MB) { $a | Add-Member -NotePropertyName Tamanho -NotePropertyValue $t -PassThru -Force }
  })
  if ($alvos.Count -eq 0) { Write-TT 'Nada relevante para limpar.' ok }

  if ($script:TT_Janela) {
    $n = 0
    $lista = @($alvos | ForEach-Object { $n++; @{ Id = $n; Nome = $_.Nome; Detalhe = $_.Aviso; Risco = -not $_.Padrao; Marcado = $_.Padrao; Estado = Format-TTBytes $_.Tamanho; Cor = $(if ($_.Tamanho -ge 1GB) { 'ciano' } else { 'texto' }) } })
    $lista += @{ Id = 'D'; Nome = 'Componentes antigos do Windows'; Detalhe = 'pode levar varios minutos'; Estado = 'tamanho so na execucao' }
    $esc = Read-TTMarcados $lista 'Limpar' 'Nada e apagado antes da sua confirmacao.'
  } else {
    Write-TT 'Encontrado' titulo
    for ($i = 0; $i -lt $alvos.Count; $i++) {
      $a = $alvos[$i]
      Write-TTSeg ("   {0,2}  " -f ($i + 1)) destaque -SemQuebra
      Write-TTSeg $(if ($a.Padrao) { '* ' } else { '  ' }) ok -SemQuebra
      Write-TTSeg ("{0,-38}" -f $a.Nome) texto -SemQuebra
      Write-TTSeg ("{0,10}" -f (Format-TTBytes $a.Tamanho)) $(if ($a.Tamanho -ge 1GB) { 'ciano' } else { 'texto' }) -SemQuebra
      Write-TTSeg $(if ($a.Aviso) { "   $($a.Aviso)" } else { '' }) $(if ($a.Padrao) { 'dim' } else { 'aviso' })
    }
    Write-TTSeg '    D    ' destaque -SemQuebra
    Write-TTSeg ("{0,-38}" -f 'Componentes antigos do Windows (DISM)') texto -SemQuebra
    Write-TTSeg '   tamanho so na execucao; pode levar varios minutos' dim
    Write-TTSeg ''
    Write-TTSeg '  * = recomendado (entra com Enter)' dim
    $esc = Read-TT 'Numeros separados por virgula (ex.: 1,3,D), Enter = recomendados, 0 = cancelar'
  }
  if ($esc -eq '0') { return }

  $sel = @(); $dism = $false
  if (-not $esc) { $sel = @($alvos | Where-Object Padrao) }
  else {
    foreach ($p in ($esc.ToUpper() -split '[,;\s]+' | Where-Object { $_ } | Select-Object -Unique)) {
      if ($p -eq 'D') { $dism = $true }
      elseif ($p -match '^\d{1,9}$' -and [int]$p -ge 1 -and [int]$p -le $alvos.Count) { $sel += $alvos[[int]$p - 1] }
      else { Write-TT "Opcao '$p' invalida. Nada foi apagado." aviso; return }
    }
  }
  if ($sel.Count -eq 0 -and -not $dism) { Write-TT 'Nada selecionado.' dim; return }

  $total = ($sel | Measure-Object Tamanho -Sum).Sum
  Write-TT 'Vai apagar' titulo
  foreach ($a in $sel) { Write-TTSeg ("     {0,-38}" -f $a.Nome) dim -SemQuebra; Write-TTSeg ("{0,10}" -f (Format-TTBytes $a.Tamanho)) $(if ($a.Padrao) { 'texto' } else { 'aviso' }) }
  if ($dism) { Write-TTSeg ("     {0,-38}" -f 'Componentes antigos (DISM)') dim -SemQuebra; Write-TTSeg ' tamanho so na execucao' }
  if ($sel | Where-Object Id -eq 'navegadores') {
    $abertos = @(Get-Process msedge, chrome -ErrorAction SilentlyContinue)
    if ($abertos) { Write-TT 'Edge ou Chrome aberto: feche para limpar o cache inteiro (o que estiver em uso fica).' aviso }
  }
  $semVolta = @($sel | Where-Object { -not $_.Padrao })
  $efeito = @(if ($semVolta) { "Nao tem volta: $(@($semVolta | ForEach-Object { "$($_.Nome)$(if ($_.Aviso) { " ($($_.Aviso))" })" }) -join '; ')." } elseif ($sel) { 'So temporarios e caches: o Windows recria o que precisar. Documentos e senhas ficam.' }
    if ($dism) { 'Os componentes antigos do Windows nao voltam: depois disso pode nao dar para desinstalar uma atualizacao.' }) -join ' '
  if (-not (Read-TTSimNao -Sim Apagar ("Apagar {0} item(ns){1}?" -f ($sel.Count + [int]$dism), $(if ($sel) { ", cerca de $(Format-TTBytes $total)" })) $(if ($semVolta) { 'perigo' } else { 'cuidado' }) $efeito)) { Write-TT 'Cancelado. Nada foi apagado.' dim; return }

  $soma = [int64]0
  Write-TT 'Limpando' titulo
  foreach ($a in $sel) {
    Write-TTSeg ("     {0,-38}" -f $a.Nome) dim -SemQuebra
    Clear-TTAlvo $a
    $resto = Get-TTTamanhoCaminhos $a.Caminhos
    $lib = [math]::Max([int64]$a.Tamanho - $resto, 0); $soma += $lib
    Write-TTSeg ("{0,10} liberados" -f (Format-TTBytes $lib)) ok -SemQuebra
    Write-TTSeg $(if ($resto -ge 1MB) { "   ($(Format-TTBytes $resto) em uso)" } else { '' }) dim
    Add-TTLog ("{0:yyyy-MM-dd HH:mm:ss}  Limpeza: {1} -> {2} liberados" -f (Get-Date), $a.Nome, (Format-TTBytes $lib))
  }
  if ($dism) {
    Write-TTEspera 'DISM: limpando componentes antigos (nao feche a janela)...'
    $livreAntes = (Get-PSDrive ($env:SystemDrive.TrimEnd(':'))).Free
    $cod = Invoke-TTNaTela "$env:SystemRoot\System32\Dism.exe" '/Online /Cleanup-Image /StartComponentCleanup'
    if ($cod -notin 0, 3010) { Write-TT "O DISM nao terminou (codigo $cod). O resto da limpeza foi feito." aviso }
    $soma += [math]::Max((Get-PSDrive ($env:SystemDrive.TrimEnd(':'))).Free - $livreAntes, 0)
  }
  Write-TTSeg ''
  Write-TT ("Limpeza concluida: {0} liberados." -f (Format-TTBytes $soma)) ok
}

# ---------- apps de fabrica ----------
# Ordem importa: a primeira regra que casar decide. 'nunca' vem primeiro e protege drivers e ferramentas uteis.
# C = nunca | remover (recomendado) | opcional (sem marcar) | atualizador (pode remover, com aviso). P = regex sobre o nome do programa ou do pacote.
function Get-TTCatalogoApps {
  @(
    @{ C = 'nunca'; P = 'Dell Command \| (Configure|Monitor|PowerShell)'; M = 'ferramenta de TI da Dell' }
    @{ C = 'nunca'; P = 'Dell Peripheral Manager|Dell Display Manager|Dell Pair'; M = 'usado por teclado, mouse ou monitor Dell' }
    @{ C = 'nunca'; P = 'Dell Trusted Device|Dell Encryption|Dell Data Guardian|Dell Security'; M = 'seguranca, pode ser exigido pela empresa' }
    @{ C = 'nunca'; P = 'Waves|MaxxAudio|Dolby|Realtek|Dell Audio|SmartByte'; M = 'audio ou rede' }
    @{ C = 'nunca'; P = 'Lenovo ?(Hotkeys|Pen|Power Management|PM Device|Intelligent Thermal|Utility|Fn)|LenovoUtility|LenovoHotkeys|ThinkPad'; M = 'teclas, caneta ou energia da Lenovo' }
    @{ C = 'nunca'; P = 'Driver(?! ?(Booster|Easy|Pack|Updater|Genius))|Firmware|BIOS|Chipset|Thunderbolt|Synaptics|\bELAN|Intel(?!li|bras)'; M = 'driver ou firmware' }
    @{ C = 'nunca'; P = '^Microsoft Edge (WebView2|Update)'; M = 'usado pelo Teams, pelo Outlook e por outros programas' }
    @{ C = 'remover'; P = 'SupportAssist'; M = 'suporte Dell para consumidor; pesado, roda em segundo plano' }
    @{ C = 'remover'; P = 'Dell ?Optimizer|Dell Core Services|Dell ?TechHub'; M = 'otimizador Dell; o TecnoTools faz os ajustes' }
    @{ C = 'remover'; P = 'Dell ?Digital ?Delivery|Dell ?Customer ?Connect|PartnerPromo|My ?Dell|Dell ?Mobile ?Connect'; M = 'propaganda e cadastro da Dell' }
    @{ C = 'remover'; P = 'Dell ?Power ?Manager'; M = 'as opcoes de bateria ficam no menu de BIOS (B)' }
    @{ C = 'remover'; P = 'Lenovo ?Now|Lenovo ?Welcome|Lenovo Service Bridge|Lenovo ?Companion ?Lite|LenovoWelcome'; M = 'propaganda e cadastro da Lenovo' }
    # O McAfee corporativo fica sem regra, como os outros antivirus de empresa: so sai pela opcao D, se escolhido
    @{ C = 'remover'; P = 'McAfee(?! (Agent|Endpoint|DLP|Data|Drive|Host|Active Response|Client Proxy|Policy|Management|File and|MOVE|Solid|Application|ePolicy|.*Enterprise))'; M = 'antivirus de teste; o Microsoft Defender assume' }
    @{ C = 'remover'; P = 'Norton|ExpressVPN|WildTangent|Booking\.com|Amazon\.com\.Amazon|Dropbox.*(Promo|Offer|Oferta)'; M = 'propaganda ou versao de teste' }
    # Apps de consumo do Windows (nomes exatos dos pacotes da Store); todos voltam pela Microsoft Store
    @{ C = 'remover'; P = '^Microsoft\.(MicrosoftSolitaireCollection|BingNews|BingWeather|GamingApp|XboxGamingOverlay|XboxSpeechToTextOverlay|Xbox\.TCUI|WindowsFeedbackHub|Windows\.DevHome)$|^Clipchamp\.Clipchamp$'; M = 'app de consumo do Windows (jogos, noticias, Xbox, Clipchamp)' }
    @{ C = 'opcional'; P = '^Microsoft\.OutlookForWindows$'; M = 'Outlook novo; o classico do Office continua' }
    @{ C = 'opcional'; P = '^Microsoft\.(Todos|PowerAutomateDesktop)$'; M = 'To Do / Power Automate: remova se o cliente nao usa' }
    @{ C = 'opcional'; P = '^Microsoft\.MicrosoftOfficeHub$|^aimgr$'; M = 'app "Copilot" do M365 e gerenciador de IA local do M365' }
    @{ C = 'opcional'; P = '^Microsoft Edge$'; M = 'navegador do Windows; fecha se estiver aberto, e volta pela opcao L' }
    @{ C = 'atualizador'; P = 'Dell Command \| Update|Dell ?Update|DellCommandUpdate'; M = 'atualiza drivers e BIOS da Dell' }
    @{ C = 'atualizador'; P = 'Lenovo System Update|Commercial Vantage|LenovoSettingsforEnterprise|Lenovo ?Vantage|LenovoCompanion'; M = 'atualiza drivers e BIOS da Lenovo' }
  )
}
# Apps da Store provisionados (instalam sozinhos em usuario novo). No PowerShell 7 o modulo Dism nativo trava
# uns 2 min e falha ("Classe nao registrada"): carrega antes o do Windows PowerShell, que responde na hora.
function Get-TTProvisionados {
  if ($PSVersionTable.PSEdition -eq 'Core' -and -not $script:TT_DismWinPS) {
    Import-Module Dism -UseWindowsPowerShell -ErrorAction Stop -WarningAction SilentlyContinue
    $script:TT_DismWinPS = $true
  }
  Get-AppxProvisionedPackage -Online -ErrorAction Stop
}
function Get-TTRegraApp([string]$Nome) {
  foreach ($r in Get-TTCatalogoApps) { if ($Nome -match $r.P) { return $r } }
  $null
}

# Sem -Todos: so o que casa com o catalogo (apps de fabrica). Com -Todos: tudo o que pode ser desinstalado (opcao D).
function Get-TTAppsFabrica([switch]$Todos) {
  $achados = New-Object Collections.Generic.List[object]
  # Programas (Win32) dos 3 lugares do registro; SystemComponent = escondidos do Painel de Controle
  $vistos = @{}
  foreach ($p in @(Get-TTProgramasRegistro ($TT_ChavesProgramas + "$(Get-TTRaizUsuario)\Software\Microsoft\Windows\CurrentVersion\Uninstall"))) {
    if (-not $p.DisplayName -or $p.SystemComponent -eq 1 -or $p.ParentKeyName -or $vistos[$p.DisplayName]) { continue }
    $r = Get-TTRegraApp $p.DisplayName
    if (-not $r -and -not ($Todos -and $p.UninstallString)) { continue }
    $vistos[$p.DisplayName] = $true
    # Entradas do usuario podem ser escritas por qualquer programa sem administrador: nunca vem marcadas
    $usuario = "$($p.PSPath)" -match 'HKEY_(CURRENT_USER|USERS)\\'
    $motivo = if ($usuario -and $r) { "$($r.M) [instalado so para o usuario: confira o desinstalador]" } else { $r.M }
    $achados.Add([pscustomobject]@{
      Nome = $p.DisplayName; Versao = "$($p.DisplayVersion)"; Tipo = 'Programa'; Categoria = $r.C; Motivo = $motivo; Padrao = ($r.C -eq 'remover' -and -not $usuario); Usuario = $usuario
      Desinstalar = $(if ($p.QuietUninstallString) { $p.QuietUninstallString } else { $p.UninstallString }); Silencioso = [bool]$p.QuietUninstallString
      Chave = $p.PSPath; Pacotes = @(); Provisionado = $null
    })
  }
  # Apps da Store: instalados para algum usuario e/ou provisionados (instalam sozinhos em usuario novo)
  $appx = @(); $prov = @()
  try { $appx = @(Get-AppxPackage -AllUsers -ErrorAction Stop) } catch {
    $erro = $_   # so o PowerShell 7 tem o segundo caminho; no 5.1 a mensagem tem de ser a do erro de verdade
    try { if ($PSVersionTable.PSEdition -ne 'Core') { throw $erro }; Import-Module Appx -UseWindowsPowerShell -ErrorAction Stop -WarningAction SilentlyContinue; $appx = @(Get-AppxPackage -AllUsers -ErrorAction Stop) } catch {
      Write-TT "Nao foi possivel ler os apps da Store ($(($_.Exception.Message -replace '\s+', ' ').Trim())). So os programas foram verificados." aviso
    }
  }
  try { $prov = @(Get-TTProvisionados) } catch {}
  # Componentes do sistema, frameworks e pacotes de idioma nunca entram na lista geral. A Microsoft Store tambem nao:
  # o Windows deixa remover, mas sem ela os outros apps nao voltam. O pacote do Edge sai junto com o programa.
  $sistema = @('Microsoft.WindowsStore', 'Microsoft.StorePurchaseApp', 'Microsoft.MicrosoftEdge.Stable') + @($appx | Where-Object { $_.IsFramework -or $_.IsResourcePackage -or $_.NonRemovable -or "$($_.SignatureKind)" -eq 'System' } | ForEach-Object Name)
  $nomes = @($appx.Name) + @($prov.DisplayName) | Where-Object { $_ } | Select-Object -Unique
  foreach ($n in $nomes) {
    $r = Get-TTRegraApp $n
    if (-not $r -and -not ($Todos -and $n -notin $sistema)) { continue }
    $pk = @($appx | Where-Object Name -eq $n)
    $pv = $prov | Where-Object DisplayName -eq $n | Select-Object -First 1
    $achados.Add([pscustomobject]@{
      Nome = $n; Versao = "$(($pk | Select-Object -First 1).Version)"; Tipo = 'App da Store'; Categoria = $r.C; Motivo = $r.M; Padrao = ($r.C -eq 'remover')
      Desinstalar = $null; Silencioso = $true; Chave = $null
      Pacotes = @($pk.PackageFullName | Select-Object -Unique); Provisionado = $(if ($pv) { $pv.PackageName })
    })
  }
  $achados
}

# Separa "programa.exe argumentos" (com ou sem aspas) para o Start-Process.
function Split-TTComando([string]$Linha) {
  $Linha = $Linha.Trim()
  if ($Linha -match '^"([^"]+)"\s*(.*)$') { return @($Matches[1], $Matches[2]) }
  if ($Linha -match '^(.+?\.exe)\s*(.*)$') { return @($Matches[1], $Matches[2]) }
  @($Linha, '')
}
# Devolve exe + argumentos para desinstalar. MSI vira msiexec /x silencioso.
function Get-TTComandoRemocao($App) {
  $u = "$($App.Desinstalar)"
  if (-not $u) { return $null }
  if ($u -match 'msiexec' -and $u -match '(\{[0-9A-Fa-f\-]{36}\})') { return @('msiexec.exe', "/x $($Matches[1]) /qn /norestart") }
  $c = Split-TTComando $u
  if ($App.Nome -eq 'Microsoft Edge' -and $c[1] -notmatch '--force-uninstall') { $c[1] = "$($c[1]) --force-uninstall".Trim() }
  $c
}
# Mostra o que vai rodar, para o tecnico conferir antes de confirmar.
function Show-TTComandoRemocao($App) {
  if ($App.Tipo -ne 'Programa') { return }
  $cmd = Get-TTComandoRemocao $App
  if ($cmd) { Write-TTSeg ("       executa{2}: {0} {1}" -f $cmd[0], $cmd[1], $(if ($App.Chave -match 'HKEY_USERS\\') { ' na conta de quem esta logado' })) $(if ($App.Usuario) { 'aviso' } else { 'dim' }) }
  if ($App.Nome -eq 'Microsoft Edge') {
    Write-TT 'O Edge aberto fecha na hora: salve antes. PDF que abria nele vai pedir outro programa.' aviso
    Write-TT 'Favoritos e senhas ficam no perfil. Uma atualizacao do Windows pode trazer o Edge de volta.' dim
  }
}

# Roda o desinstalador, espera ele e tudo o que ele abrir (muitos se copiam para a TEMP e o primeiro processo sai na hora)
# e devolve o codigo de saida. Alguns abrem o navegador no fim, e o Start-Process -Wait ficaria preso ate alguem fechar a
# pagina: por isso ele roda em outra thread e, com o programa fora da lista e o desinstalador encerrado, so espera mais $Sobra s.
function Start-TTDesinstalador([string]$Exe, [string]$Argumentos, [string]$Chave, [int]$Sobra = 30) {
  if ($Chave -match 'HKEY_USERS\\(S-1-[^\\]+)\\') { return Start-TTDesinstaladorUsuario $Matches[1] $Exe $Argumentos $Chave $Sobra }
  $saida = New-Object 'Management.Automation.PSDataCollection[psobject]'
  $ps = [PowerShell]::Create().AddScript({ param($e, $a) $ErrorActionPreference = 'Stop'
    $p = @{ FilePath = $e; Wait = $true; PassThru = $true }; if ($a) { $p.ArgumentList = $a }; Start-Process @p }).AddArgument($Exe).AddArgument($Argumentos)
  try {
    $fim = $ps.BeginInvoke((New-Object 'Management.Automation.PSDataCollection[psobject]'), $saida); $n = 0
    while (-not $fim.AsyncWaitHandle.WaitOne(500)) {
      if ($saida.Count -and $saida[0].HasExited -and -not (Test-Path -LiteralPath $Chave) -and ++$n -ge $Sobra * 2) { $ps.Stop(); break }
    }
    if ($ps.InvocationStateInfo.State -eq 'Failed') { throw $ps.InvocationStateInfo.Reason }   # ex.: o desinstalador nao existe mais
    if ($saida.Count) { $saida[0].ExitCode }
  } finally { $ps.Dispose() }
}
# Programa so de quem esta logado, com o TecnoTools aberto por outra conta: aqui o desinstalador mexeria no registro e nas
# pastas da conta errada. Uma tarefa agendada o roda na conta e na tela da pessoa (3 = so com ela logada), sem administrador.
function Start-TTDesinstaladorUsuario([string]$Sid, [string]$Exe, [string]$Argumentos, [string]$Chave, [int]$Sobra) {
  $aspas = { "'$([Management.Automation.Language.CodeGeneration]::EscapeSingleQuotedStringContent($args[0]))'" }
  $cod = "`$p = Start-Process $(& $aspas $Exe) $(if ($Argumentos) { "-ArgumentList $(& $aspas $Argumentos)" }) -Wait -PassThru -ErrorAction Stop; exit `$p.ExitCode"
  $ag = New-Object -ComObject Schedule.Service; $ag.Connect(); $raiz = $ag.GetFolder('\'); $nome = "TecnoTools - desinstalar $([guid]::NewGuid())"
  $d = $ag.NewTask(0); $d.Principal.UserId = $Sid; $d.Principal.LogonType = 3
  $d.Settings.DisallowStartIfOnBatteries = $false; $d.Settings.StopIfGoingOnBatteries = $false
  $x = $d.Actions.Create(0); $x.Path = "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe"
  $x.Arguments = "-NoProfile -WindowStyle Hidden -Command `"$($cod -replace '(\\*)"', '$1$1\"')`""
  $t = $raiz.RegisterTaskDefinition($nome, $d, 6, $null, $null, 3); $n = 0
  try {
    [void]$t.Run($null)
    do { Start-Sleep -Milliseconds 500 } while ($t.State -in 2, 4 -and ((Test-Path -LiteralPath $Chave) -or ++$n -lt $Sobra * 2))   # 2 = na fila, 4 = rodando
    $t.LastTaskResult
  } finally { $raiz.DeleteTask($nome, 0) }
}
# Tira o app da Store de todos os usuarios e da lista dos que se instalam sozinhos em usuario novo (provisionados).
# O Remove-AppxPackage -AllUsers ja costuma tirar dessa lista; ai o segundo comando para com "nao pode encontrar o arquivo",
# que o SilentlyContinue nao segura. So e falha se o app continuar na lista. Devolve $false nesse caso.
function Remove-TTAppx([string[]]$Pacotes, [string[]]$Provisionados) {
  $ok = $true
  foreach ($p in $Pacotes | Where-Object { $_ }) {
    try { Remove-AppxPackage -Package $p -AllUsers -ErrorAction SilentlyContinue }
    catch { Write-TT "${p}: $(($_.Exception.Message -replace '\s+', ' ').Trim())" aviso }
  }
  foreach ($p in $Provisionados | Where-Object { $_ }) {
    try { Remove-AppxProvisionedPackage -Online -PackageName $p -ErrorAction SilentlyContinue | Out-Null }
    catch {
      $erro = ($_.Exception.Message -replace '\s+', ' ').Trim()
      $fica = try { @(Get-TTProvisionados | Where-Object PackageName -eq $p).Count -gt 0 } catch { $true }
      if ($fica) { $ok = $false; Write-TT "Ainda se instala em usuario novo ($erro)" aviso }
    }
  }
  $ok
}
# Fora da Europa, o desinstalador do Edge so funciona (senao, codigo 93) quando acha o programa do Edge antigo: basta um
# arquivo vazio no lugar dele, que sai no fim. O WebView2 e outro programa e fica. Sem outro navegador, nao remove.
$TT_EdgeAntigo = "$env:SystemRoot\SystemApps\Microsoft.MicrosoftEdge_8wekyb3d8bbwe"
function Test-TTOutroNavegador {
  [bool]@(Get-ChildItem 'HKLM:\SOFTWARE\Clients\StartMenuInternet', "$(Get-TTRaizUsuario)\Software\Clients\StartMenuInternet" -ErrorAction SilentlyContinue | Where-Object PSChildName -notmatch '^(Microsoft Edge|IEXPLORE)')
}
function Remove-TTEdge($App) {
  if (-not (Test-TTOutroNavegador)) { Write-TT 'O Edge e o unico navegador desta maquina. Instale outro antes (o Chrome esta na opcao L).' aviso; return $false }
  $cmd = Get-TTComandoRemocao $App; $arq = "$TT_EdgeAntigo\MicrosoftEdge.exe"
  $pasta = Test-Path -LiteralPath $TT_EdgeAntigo; $tinha = Test-Path -LiteralPath $arq
  try {
    if (-not $pasta) { [void](New-Item $TT_EdgeAntigo -ItemType Directory -ErrorAction Stop) }
    if (-not $tinha) { [void](New-Item $arq -ItemType File -ErrorAction Stop) }
    $cod = Start-TTDesinstalador $cmd[0] $cmd[1] $App.Chave
    for ($i = 0; $i -lt 10 -and (Test-Path -LiteralPath $App.Chave); $i++) { Start-Sleep -Seconds 1 }
  } catch { Write-TT "Falha ao remover o Edge: $($_.Exception.Message)" erro }
  finally {
    if (-not $tinha) { Remove-Item -LiteralPath $arq -Force -ErrorAction SilentlyContinue }
    if (-not $pasta) { try { [IO.Directory]::Delete($TT_EdgeAntigo) } catch {} }   # so sai se ficou vazia
  }
  if (Test-Path -LiteralPath $App.Chave) { if ($cod) { Write-TT "O desinstalador do Edge parou com o codigo $cod." aviso }; return $false }
  [void](Remove-TTAppx @(Get-AppxPackage -AllUsers -Name Microsoft.MicrosoftEdge.Stable -ErrorAction SilentlyContinue).PackageFullName @())
  $true
}
function Remove-TTApp($App) {
  if ($App.Tipo -eq 'App da Store') {
    $ok = Remove-TTAppx $App.Pacotes $App.Provisionado
    $resta = @(Get-AppxPackage -AllUsers -Name $App.Nome -ErrorAction SilentlyContinue).Count
    return ($ok -and $resta -eq 0)
  }
  $cmd = Get-TTComandoRemocao $App
  if ($cmd -and $App.Nome -eq 'Microsoft Edge') { return Remove-TTEdge $App }
  if (-not $cmd) { Write-TT "Sem desinstalador registrado: $($App.Nome)" aviso; return $false }
  if ($cmd[0] -ne 'msiexec.exe' -and -not $App.Silencioso) { Write-TT 'O desinstalador do fabricante vai abrir: siga as telas dele.' dim }
  try {
    if ((Start-TTDesinstalador $cmd[0] $cmd[1] $App.Chave) -eq 3010) { $script:TT_PrecisaReiniciar = $true }
  } catch { Write-TT "Falha ao executar o desinstalador: $($_.Exception.Message)" erro; return $false }
  -not (Test-Path -LiteralPath $App.Chave)
}

function Invoke-TTAppsFabrica {
  Write-TTEspera 'Procurando apps de fabrica e de consumo (programas e apps da Store)...'
  $todos = @(Get-TTAppsFabrica)
  $alvos = @($todos | Where-Object Categoria -ne 'nunca' | Sort-Object @{ e = { $_.Categoria -ne 'remover' } }, Nome)
  $prot = @($todos | Where-Object Categoria -eq 'nunca')

  if ($prot.Count -and -not $script:TT_Janela) {
    Write-TT 'Protegidos (nunca sao removidos)' titulo
    foreach ($a in $prot) { Write-TTSeg ("     {0,-44}" -f $a.Nome) ok -SemQuebra; Write-TTSeg $a.Motivo dim }
  }
  if ($alvos.Count -eq 0) { Write-TT 'Nenhum app de fabrica dispensavel encontrado.' ok; return }
  foreach ($a in $alvos | Where-Object Categoria -eq 'atualizador') { $a.Motivo += ' (atualizador: so remova se tiver outro jeito de atualizar)' }
  if ($script:TT_Janela) {
    $n = 0
    $notas = @('Ja vem marcado o recomendado. Em amarelo: atualizadores do fabricante.')
    if ($prot.Count) { $notas += "Protegidos, nunca sao removidos: $($prot.Nome -join ', ')." }
    $esc = Read-TTMarcados @($alvos | ForEach-Object { $n++; @{ Id = $n; Nome = $_.Nome; Detalhe = $_.Motivo; Estado = $_.Tipo; Marcado = $_.Padrao; Risco = $_.Categoria -eq 'atualizador' } }) 'Remover' $notas -Literal
  } else {
    Write-TT 'Podem ser removidos' titulo
    for ($i = 0; $i -lt $alvos.Count; $i++) {
      $a = $alvos[$i]
      Write-TTSeg ("   {0,2}  " -f ($i + 1)) destaque -SemQuebra
      Write-TTSeg $(if ($a.Padrao) { '* ' } else { '  ' }) ok -SemQuebra
      Write-TTSeg ("{0,-44}" -f $a.Nome) $(if ($a.Categoria -eq 'atualizador') { 'aviso' } else { 'texto' }) -SemQuebra
      Write-TTSeg $a.Motivo dim
    }
    Write-TTSeg ''
    Write-TTSeg '  * = recomendado (entra com Enter). Sem *: so se voce escolher. Em amarelo: atualizadores do fabricante.' dim
    $esc = Read-TT 'Numeros separados por virgula, Enter = recomendados, 0 = cancelar'
  }
  if ($esc -eq '0') { return }
  $sel = @()
  if (-not $esc) { $sel = @($alvos | Where-Object Padrao) }
  else {
    foreach ($p in ($esc -split '[,;\s]+' | Where-Object { $_ } | Select-Object -Unique)) {
      if ($p -match '^\d{1,9}$' -and [int]$p -ge 1 -and [int]$p -le $alvos.Count) { $sel += $alvos[[int]$p - 1] }
      else { Write-TT "Opcao '$p' invalida. Nada foi removido." aviso; return }
    }
  }
  if ($sel.Count -eq 0) { Write-TT 'Nada selecionado.' dim; return }

  Write-TT 'Vai remover' titulo
  foreach ($a in $sel) { Write-TTValor $a.Tipo $a.Nome $(if ($a.Categoria -eq 'atualizador') { 'aviso' } else { 'texto' }); Show-TTComandoRemocao $a }
  if ($sel | Where-Object Categoria -eq 'atualizador') { Write-TT 'Atualizador selecionado: depois, drivers e BIOS terao de ser atualizados por outro meio.' aviso }
  $efeito = @('Sai para todos os usuarios, e so volta instalando de novo.'; if ($sel | Where-Object Nome -eq 'Microsoft Edge') { 'O Edge fecha na hora: salve antes o que estiver aberto nele.' }
    if ($sel | Where-Object Usuario) { 'Ha app instalado so para o usuario: confira acima o comando que vai rodar.' })
  if (-not (Read-TTSimNao -Sim Remover ("Remover {0} app(s)?" -f $sel.Count) $(if ($efeito.Count -gt 1 -or ($sel | Where-Object Tipo -eq 'Programa')) { 'perigo' } else { 'cuidado' }) ($efeito -join ' '))) { Write-TT 'Cancelado. Nada foi removido.' dim; return }

  New-TTPontoRestauracao
  Write-TT 'Removendo' titulo
  $ficou = @()
  foreach ($a in $sel) {
    Write-TTSeg ("     {0,-44}" -f $a.Nome) dim -SemQuebra
    $ok = Remove-TTApp $a; if (-not $ok) { $ficou += $a.Nome }
    Write-TTSeg $(if ($ok) { 'removido' } else { 'continua instalado' }) $(if ($ok) { 'ok' } else { 'aviso' })
    Add-TTLog ("{0:yyyy-MM-dd HH:mm:ss}  Apps: {1} ({2}) -> {3}" -f (Get-Date), $a.Nome, $a.Tipo, $(if ($ok) { 'removido' } else { 'falhou' }))
  }
  if ($ficou) { Write-TT "Continua instalado: $($ficou -join ', ')." erro }
  if ($script:TT_PrecisaReiniciar) { Write-TT 'Reinicie o computador para concluir as mudancas.' aviso }
}

# ---------- desinstalar aplicativos (qualquer um) ----------
function Invoke-TTDesinstalar {
  Write-TTEspera 'Lendo os aplicativos instalados...'
  $todos = @(Get-TTAppsFabrica -Todos | Where-Object Categoria -ne 'nunca' | Sort-Object Nome)
  $nota = 'Drivers, audio, seguranca e componentes do Windows nao aparecem aqui (protegidos).'
  if ($script:TT_Janela) {
    $lista = $todos; $n = 0
    $esc = Read-TTMarcados @($lista | ForEach-Object { $n++; @{ Id = $n; Nome = $_.Nome; Estado = "$($_.Tipo) $($_.Versao)" } }) 'Desinstalar' $nota -Busca -Literal
  } else {
    do {
      $filtro = Read-TT 'Parte do nome (ex.: Zoom, Xbox; Enter = todos, 0 = voltar)'
      if ($filtro -eq '0') { return }
      $lista = @($todos | Where-Object { -not $filtro -or $_.Nome -like "*$filtro*" })
      if ($lista.Count -eq 0) { Write-TT 'Nenhum aplicativo encontrado com esse nome.' aviso }
    } while ($lista.Count -eq 0)

    for ($i = 0; $i -lt $lista.Count; $i++) {
      $a = $lista[$i]
      Write-TTSeg ("   {0,3}  " -f ($i + 1)) destaque -SemQuebra
      Write-TTSeg ("{0,-50}" -f $a.Nome) $(if ($a.Categoria -eq 'atualizador') { 'aviso' } else { 'texto' }) -SemQuebra
      Write-TTSeg ("{0,-13}{1}" -f $a.Tipo, $a.Versao) dim
    }
    Write-TT $nota dim
    $esc = Read-TT 'Numeros separados por virgula (Enter ou 0 = cancelar)'
  }
  if (-not $esc -or $esc -eq '0') { return }
  $sel = @()
  foreach ($p in ($esc -split '[,;\s]+' | Where-Object { $_ } | Select-Object -Unique)) {
    if ($p -match '^\d{1,9}$' -and [int]$p -ge 1 -and [int]$p -le $lista.Count) { $sel += $lista[[int]$p - 1] }
    else { Write-TT "Opcao '$p' invalida. Nada foi removido." aviso; return }
  }

  Write-TT 'Vai desinstalar' titulo
  foreach ($a in $sel) { Write-TTValor $a.Tipo $a.Nome; Show-TTComandoRemocao $a }
  if (-not (Read-TTSimNao -Sim Desinstalar ("Desinstalar {0} aplicativo(s)?" -f $sel.Count) perigo 'O programa e as configuracoes dele saem, e ele so volta instalando de novo. Se for o acesso remoto em uso, a conexao cai.')) { Write-TT 'Cancelado. Nada foi removido.' dim; return }
  New-TTPontoRestauracao
  $ficou = @()
  foreach ($a in $sel) {
    Write-TTSeg ("     {0,-50}" -f $a.Nome) dim -SemQuebra
    $ok = Remove-TTApp $a; if (-not $ok) { $ficou += $a.Nome }
    Write-TTSeg $(if ($ok) { 'removido' } else { 'continua instalado' }) $(if ($ok) { 'ok' } else { 'aviso' })
    Add-TTLog ("{0:yyyy-MM-dd HH:mm:ss}  Desinstalar: {1} ({2}) -> {3}" -f (Get-Date), $a.Nome, $a.Tipo, $(if ($ok) { 'removido' } else { 'falhou' }))
  }
  if ($ficou) { Write-TT "Continua instalado: $($ficou -join ', ')." erro }
}

# ---------- remover Office (script a parte: scripts/remover-office/remover-office.ps1) ----------
# Fica num arquivo proprio (tem acentos, menu e testes dele). Rodando o TecnoTools pelo arquivo, usa a copia
# ao lado; pelo irm|iex, baixa do mesmo repositorio para a pasta protegida do TecnoTools e roda de la.
function Get-TTScriptOffice {
  if ($PSScriptRoot) {
    $local = Join-Path $PSScriptRoot 'scripts\remover-office\remover-office.ps1'
    if (Test-Path -LiteralPath $local) { return $local }
  }
  if (-not $script:TT_PastaSegura) { Write-TT "A pasta $TT_Dir nao pode ser protegida: o removedor de Office nao sera baixado." erro; return $null }
  $dest = Join-Path $TT_Dir 'remover-office.ps1'
  Write-TT "Baixando o removedor de Office do GitHub (ramo $TT_Ramo)..." dim
  try {
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    $txt = Invoke-RestMethod -Uri "$TT_UrlBase/scripts/remover-office/remover-office.ps1" -UseBasicParsing -ErrorAction Stop
  } catch { Write-TT "Nao foi possivel baixar: $($_.Exception.Message)" erro; return $null }
  $txt = "$txt".TrimStart([char]0xFEFF)   # o arquivo no GitHub ja tem BOM; sem isso ficariam dois
  if ($txt -notmatch 'SomenteOrfaos') { Write-TT 'O arquivo baixado nao parece o removedor de Office. Nada foi executado.' erro; return $null }
  # Com BOM: o Windows PowerShell 5.1 so le os acentos certo assim
  [IO.File]::WriteAllText($dest, "$txt", (New-Object Text.UTF8Encoding $true))
  $dest
}
# ---------- ferramentas (opcao F) ----------
# Todas portateis: um zip ou um executavel so, baixado do fabricante para a pasta protegida e aberto de la. Nada e instalado.
# Como rodam de administrador, cada uma e conferida antes. Assina = nome no certificado, para o link que sempre entrega a
# ultima versao. Sha = SHA256 do arquivo testado, para o link com versao (para atualizar, trocar o link e o Sha juntos).
# Dias = vence e e baixada de novo. Risco (amarelo) = pede licenca paga em empresa ou pode deixar aparelho sem driver.
# Ini = configuracao gravada ao lado do programa.
# Ficaram de fora: WizTree (pago em empresa) e as de senha da NirSoft (o antivirus bloqueia).
function Get-TTListaFerramentas {
  $ms = 'Microsoft Corporation'; $sys = 'https://download.sysinternals.com/files'; $sf = 'https://downloads.sourceforge.net/project'; $gh = 'https://github.com'
  @(
    @{ Grupo = 'Disco e arquivos'; Nome = 'CrystalDiskInfo'; Detalhe = 'saude do disco (SMART)'; Exe = 'DiskInfo64.exe'
      Url = "$sf/crystaldiskinfo/9.9.5/CrystalDiskInfo9_9_5.zip"; Sha = '1a4cb60b54f721acd878046fd248e911718662450ec843c717d2608a7b5ce4d7' }
    @{ Grupo = 'Disco e arquivos'; Nome = 'CrystalDiskMark'; Detalhe = 'velocidade do disco'; Exe = 'DiskMark64.exe'
      Url = "$sf/crystaldiskmark/9.0.3/CrystalDiskMark9_0_3.zip"; Sha = 'e0c1e76a8ca5df524ffb83b4553cc8f27e539feb3c2a692cc41189783c494b78' }
    @{ Grupo = 'Disco e arquivos'; Nome = 'WinDirStat'; Detalhe = 'o que ocupa o disco, em mapa'; Exe = 'x64\WinDirStat.exe'
      Url = "$gh/windirstat/windirstat/releases/latest/download/WinDirStat.zip"; Assina = 'Open Source Developer Bryan Berns' }
    # Sem o Ini ele continuaria na bandeja depois de fechado, como administrador, ao alcance de quem usa a maquina
    @{ Grupo = 'Disco e arquivos'; Nome = 'Everything'; Detalhe = 'acha qualquer arquivo pelo nome, na hora'; Exe = 'everything.exe'; Ini = "[Everything]`r`nrun_in_background=0"
      Url = 'https://www.voidtools.com/Everything-1.4.1.1032.x64.zip'; Sha = '698df475ec44e638f66f1b6a32d28fea613cec78d3b6310e6abe53431eeb940c' }
    @{ Grupo = 'Disco e arquivos'; Nome = 'PhotoRec'; Detalhe = 'recupera arquivos apagados; salve o resultado em outro disco'; Exe = 'testdisk-7.2\qphotorec_win.exe'
      Url = 'https://www.cgsecurity.org/testdisk-7.2.win64.zip'; Sha = 'e97e203ce77b6b1a3a37d01beccf069dc6c4632b579ffbb82ae739cdda229f38' }
    @{ Grupo = 'Hardware'; Nome = 'HWMonitor'; Detalhe = 'temperaturas, ventoinhas e bateria'; Exe = 'HWMonitor_x64.exe'
      Url = 'https://download.cpuid.com/hwmonitor/hwmonitor_1.68.zip'; Sha = '8888216170042c9be33771728521df046f6ceecbba397945c976e899570743a6' }
    @{ Grupo = 'Hardware'; Nome = 'CPU-Z'; Detalhe = 'processador, memoria e placa-mae'; Exe = 'cpuz_x64.exe'
      Url = 'https://download.cpuid.com/cpu-z/cpu-z_3.02.1-en.zip'; Sha = 'eed42dab7b8bd8a9b27ab7aedf4ab14d313bd6c9bbeed370b2eb0555b34faf18' }
    @{ Grupo = 'Hardware'; Nome = 'HWiNFO'; Detalhe = 'todos os sensores, em detalhe (empresa: licenca Pro)'; Exe = 'HWiNFO64.exe'; Risco = $true
      Url = "$sf/hwinfo/Windows_Portable/hwi_834.zip"; Sha = '42ee4be4d90be1e297228893dbc049a87daf99f3eb26f0a2ab0b7b666f45c85e' }
    # Engineer, e nao Extreme: a Extreme e so para uso domestico
    @{ Grupo = 'Hardware'; Nome = 'AIDA64 Engineer'; Detalhe = 'inventario completo e teste de estabilidade (30 dias de teste; depois, licenca)'; Exe = 'aida64.exe'; Risco = $true
      Dica = 'Ao terminar, use "Apagar as ferramentas baixadas": a licenca do AIDA64 nao deixa ele ficar na maquina do cliente.'
      Url = 'https://download.aida64.com/aida64engineer850.zip'; Sha = 'e1b7a3b8e04a71f000dcfe28df03346dfd487fc1dc02046e1034b0701b7e12b3' }
    # O fabricante nao tem zip portatil: o executavel dele pergunta entre instalar e so executar
    @{ Grupo = 'Rede'; Nome = 'Advanced IP Scanner'; Detalhe = 'aparelhos na rede; na tela dele, marque "Executar"'; Exe = 'advanced_ip_scanner.exe'; Arg = '/LANG=pt_br'
      Dica = 'Na tela do Advanced IP Scanner, marque "Executar" e clique em Avancar: assim ele abre sem instalar.'
      Url = 'https://download.advanced-ip-scanner.com/download/files/Advanced_IP_Scanner_2.5.4594.1.exe'; Sha = '26d5748ffe6bd95e3fee6ce184d388a1a681006dc23a0f08d53c083c593c193b' }
    @{ Grupo = 'Rede'; Nome = 'WinMTR'; Detalhe = 'em que ponto do caminho a conexao falha'; Exe = 'WinMTR.exe'
      Url = "$gh/leeter/WinMTR-refresh/releases/download/v0.99/WinMTR_x64.zip"; Sha = '384205137226365e0ea58481779d07aba88e1fcd16fe2cb39b7f419cfdf92252' }
    @{ Grupo = 'Rede'; Nome = 'TCPView'; Detalhe = 'que programa esta usando a rede'; Exe = 'tcpview64.exe'; Url = "$sys/TCPView.zip"; Assina = $ms }
    @{ Grupo = 'Rede'; Nome = 'PuTTY'; Detalhe = 'acesso a switch e roteador (SSH, Telnet, serial)'; Exe = 'putty.exe'
      Url = 'https://the.earth.li/~sgtatham/putty/latest/w64/putty.exe'; Assina = 'Simon Tatham' }
    @{ Grupo = 'Rede'; Nome = 'AnyDesk (sem instalar)'; Detalhe = 'acesso remoto so enquanto a janela dele ficar aberta (empresa: licenca paga)'; Exe = 'AnyDesk.exe'; Risco = $true
      Url = 'https://download.anydesk.com/AnyDesk.exe'; Assina = 'AnyDesk Software GmbH' }
    @{ Grupo = 'Windows'; Nome = 'Autoruns'; Detalhe = 'tudo o que inicia com o Windows'; Exe = 'Autoruns64.exe'; Url = "$sys/Autoruns.zip"; Assina = $ms }
    @{ Grupo = 'Windows'; Nome = 'Process Explorer'; Detalhe = 'processos em detalhe (quem trava o arquivo)'; Exe = 'procexp64.exe'; Url = "$sys/ProcessExplorer.zip"; Assina = $ms }
    @{ Grupo = 'Windows'; Nome = 'Process Monitor'; Detalhe = 'grava o que cada programa le e muda, para achar erro'; Exe = 'Procmon64.exe'; Url = "$sys/ProcessMonitor.zip"; Assina = $ms }
    @{ Grupo = 'Windows'; Nome = 'ShellExView'; Detalhe = 'desliga extensoes que travam o Explorador e o botao direito'; Exe = 'shexview.exe'
      Url = 'https://www.nirsoft.net/utils/shexview-x64.zip'; Assina = 'Nir Sofer' }
    @{ Grupo = 'Windows'; Nome = 'BlueScreenView'; Detalhe = 'telas azuis em detalhe (a opcao E ja le sozinha)'; Exe = 'BlueScreenView.exe'
      Url = 'https://www.nirsoft.net/utils/bluescreenview-x64.zip'; Assina = 'Nir Sofer' }
    @{ Grupo = 'Windows'; Nome = 'Microsoft Safety Scanner'; Detalhe = 'procura virus sem instalar nada (230 MB; vence em 10 dias)'; Exe = 'msert.exe'; Dias = 10
      Url = 'https://go.microsoft.com/fwlink/?LinkId=212732'; Assina = $ms }
    @{ Grupo = 'Windows'; Nome = 'Rufus'; Detalhe = 'pendrive para instalar o Windows (apaga o pendrive)'; Exe = 'rufus-4.16p.exe'   # o "p" no fim liga o modo portatil dele
      Url = "$gh/pbatard/rufus/releases/download/v4.16/rufus-4.16p.exe"; Sha = '8351a56c134aa6dd26a930d702cc3fd57f11ef90b17e55a8de960d5a73d46cfc' }
    @{ Grupo = 'Windows'; Nome = 'Media Creation Tool'; Detalhe = 'pendrive ou ISO do Windows 11, direto da Microsoft (apaga o pendrive)'; Exe = 'MediaCreationTool.exe'
      Url = 'https://go.microsoft.com/fwlink/?linkid=2156295'; Assina = $ms }
    @{ Grupo = 'Windows'; Nome = 'DriverStore Explorer'; Detalhe = 'drivers antigos guardados; tirar o errado deixa aparelho sem driver'; Exe = 'Rapr.exe'; Risco = $true
      Url = "$gh/lostindark/DriverStoreExplorer/releases/download/v1.0.75/DriverStoreExplorer-v1.0.75.zip"; Sha = 'a3c4a37a27b07981187f5932db48ddc4299eebe5a102a90f95d04aeb8afc2047' }
  )
}
function Get-TTPastaFerramenta([hashtable]$F) { Join-Path $TT_Dir "ferramentas\$($F.Nome -replace '\W')" }

function Find-TTFerramentas {
  # O que ja esta na maquina, baixado pelo TecnoTools ou instalado: nome da ferramenta -> caminho do programa.
  # So olha pastas em que apenas administradores gravam, porque o que for achado roda como administrador.
  $lista = @(Get-TTListaFerramentas); $achados = @{}
  if ($script:TT_PastaSegura) {
    foreach ($f in $lista) {
      $a = Get-Item -LiteralPath (Join-Path (Get-TTPastaFerramenta $f) $f.Exe) -ErrorAction SilentlyContinue
      if ($a -and (-not $f.Dias -or $a.LastWriteTime -gt (Get-Date).AddDays(-$f.Dias))) { $achados[$f.Nome] = $a.FullName }
    }
  }
  $nomes = @{}; foreach ($f in $lista) { $nomes[(Split-Path $f.Exe -Leaf)] = $f.Nome }
  foreach ($r in @(@($env:ProgramFiles, 3), @(${env:ProgramFiles(x86)}, 2))) {
    $pastas = @($r[0])   # um nivel de cada vez, direto no .NET: com o Get-ChildItem isto levava 2,5 s no 5.1
    for ($n = 0; $n -le $r[1]; $n++) {
      $pastas = @(foreach ($p in $pastas) {
        try {
          foreach ($a in [IO.Directory]::GetFiles($p, '*.exe')) { $q = $nomes[[IO.Path]::GetFileName($a)]; if ($q -and -not $achados[$q]) { $achados[$q] = $a } }
          [IO.Directory]::GetDirectories($p)
        } catch {}   # pasta sem acesso
      })
    }
  }
  $achados
}

# Baixa, confere e devolve o caminho do programa ($null se algo falhar). Vai direto para a pasta protegida: na TEMP, um
# programa do usuario poderia trocar o arquivo entre a conferencia e o uso.
function Save-TTFerramenta([hashtable]$F) {
  if (-not $script:TT_PastaSegura) { Write-TT "A pasta $TT_Dir nao pode ser protegida: $($F.Nome) nao sera baixado." erro; return }
  $dest = Get-TTPastaFerramenta $F; $exe = Join-Path $dest $F.Exe
  Write-TTEspera "Baixando $($F.Nome)..."
  try {
    Protect-TTPasta "$TT_Dir\ferramentas"
    if (Test-Path -LiteralPath $dest) { Remove-Item -LiteralPath $dest -Recurse -Force -ErrorAction Stop }   # vencida, ou download que parou no meio
    New-Item $dest -ItemType Directory -ErrorAction Stop | Out-Null
    $arq = Join-Path $dest 'baixado.tmp'
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    $ProgressPreference = 'SilentlyContinue'   # no 5.1 a barra de progresso deixa o download muito mais lento
    $url = $F.Url
    if ($F.Pagina) {
      try {
        $pag = Invoke-WebRequest -Uri $F.Pagina -UserAgent 'PowerShell' -UseBasicParsing -TimeoutSec 20 -ErrorAction Stop
        $novo = [regex]::Matches($pag.Content, $F.Link) | ForEach-Object { $_.Value } | Sort-Object { [long]($_ -replace '\D') } | Select-Object -Last 1
        if ($novo) { $url = ([uri]$F.Pagina).GetLeftPart('Authority') + $novo }
      } catch {}   # pagina fora do ar: vale o Url
    }
    # O 5.1 se apresenta como navegador, e para navegador o SourceForge manda uma pagina em vez do arquivo
    Invoke-WebRequest -Uri $url -OutFile $arq -UserAgent 'PowerShell' -UseBasicParsing -ErrorAction Stop
    if ($F.Sha -and (Get-FileHash -LiteralPath $arq -Algorithm SHA256).Hash -ne $F.Sha) { throw 'o arquivo mudou desde que foi testado (SHA256 diferente)' }
    if ($F.Url -match '\.zip$') {
      Add-Type -AssemblyName System.IO.Compression.FileSystem   # Expand-Archive falha em alguns PowerShell 5.1
      [IO.Compression.ZipFile]::ExtractToDirectory($arq, $dest)
      Remove-Item -LiteralPath $arq -Force
    } else { Move-Item -LiteralPath $arq -Destination $exe }
    if (-not (Test-Path -LiteralPath $exe)) { throw "o pacote veio sem o $($F.Exe)" }
    if ($F.Assina) {
      $sig = Get-AuthenticodeSignature -LiteralPath $exe
      if ($sig.Status -ne 'Valid' -or $sig.SignerCertificate.GetNameInfo('SimpleName', $false) -ne $F.Assina) { throw "a assinatura de $($F.Assina) nao confere ($($sig.Status))" }
    }
    if ($F.Ini) { [IO.File]::WriteAllText([IO.Path]::ChangeExtension($exe, 'ini'), $F.Ini) }
    Add-TTLog ("{0:yyyy-MM-dd HH:mm:ss}  Ferramentas: {1} baixado de {2}" -f (Get-Date), $F.Nome, $url)
    $exe
  } catch {
    Remove-Item -LiteralPath $dest -Recurse -Force -ErrorAction SilentlyContinue
    Write-TT "$($F.Nome): nao foi possivel baixar ($($_.Exception.Message)). Nada foi aberto." erro
  }
}

function Start-TTFerramenta([hashtable]$F, [string]$Exe) {
  # TEMP na pasta protegida: algumas se extraem na TEMP e rodam de la, onde um programa do usuario poderia deixar uma DLL pronta
  $baixada = $Exe -like "$TT_Dir\*"; $antes = $env:TEMP, $env:TMP
  try {
    if ($script:TT_PastaSegura) {
      Protect-TTPasta "$TT_Dir\ferramentas"
      $env:TEMP = $env:TMP = (New-Item "$TT_Dir\ferramentas\temp" -ItemType Directory -Force -ErrorAction Stop).FullName
    }
    $p = @{ FilePath = $Exe; WorkingDirectory = Split-Path $Exe; ErrorAction = 'Stop' }
    if ($F.Arg -and $baixada) { $p.ArgumentList = $F.Arg }
    Start-Process @p
    Write-TT "$($F.Nome) aberto." ok
    if ($F.Dica -and $baixada) { Write-TT $F.Dica aviso }
  } catch { Write-TT "$($F.Nome) nao abriu: $($_.Exception.Message)" erro }
  finally { $env:TEMP, $env:TMP = $antes }
}

function Remove-TTFerramentas {
  $pasta = "$TT_Dir\ferramentas"
  if (-not (Read-TTSimNao -Sim Apagar 'Apagar todas as ferramentas baixadas?' cuidado 'Vai junto o que foi salvo na pasta delas. As ferramentas podem ser baixadas de novo.')) { Write-TT 'Cancelado. Nada foi apagado.' dim; return }
  Remove-Item -LiteralPath $pasta -Recurse -Force -ErrorAction SilentlyContinue
  $ok = -not (Test-Path -LiteralPath $pasta)
  if ($ok) { Write-TT 'Ferramentas baixadas apagadas.' ok } else { Write-TT 'Sobrou alguma que continua aberta: feche e apague de novo.' aviso }
  Add-TTLog ("{0:yyyy-MM-dd HH:mm:ss}  Ferramentas: apagar as baixadas -> {1}" -f (Get-Date), $(if ($ok) { 'feito' } else { 'em parte' }))
}

function Invoke-TTFerramentas {
  Write-TT 'Ferramentas portateis' titulo
  $achados = Find-TTFerramentas; $pasta = "$TT_Dir\ferramentas"
  $itens = @(foreach ($f in Get-TTListaFerramentas) { $f.Ativo = $achados.ContainsKey($f.Nome); $f.Estado = if ($f.Ativo) { 'na maquina' } else { 'baixar' }; $f })
  if ($script:TT_PastaSegura -and (Test-Path -LiteralPath $pasta)) {
    $itens += @{ Grupo = 'Ao terminar'; Nome = 'Apagar as ferramentas baixadas'; Detalhe = "$(Format-TTBytes (Get-TTTamanhoCaminhos $pasta)) em $pasta"; Apagar = $true }
  }
  $sel = @(Read-TTEscolha $itens @('Nada e instalado: baixa do site do fabricante, confere e abre. Ao abrir, voce aceita a licenca de cada uma.'
    'Em amarelo: leia o detalhe antes.'))
  if ($sel | Where-Object { $_.Apagar }) { Remove-TTFerramentas; $achados = Find-TTFerramentas }
  foreach ($f in @($sel | Where-Object { $_.Exe })) {
    $exe = $achados[$f.Nome]
    if (-not $exe) { $exe = Save-TTFerramenta $f }
    if ($exe) { Start-TTFerramenta $f $exe }
  }
}

# ---------- instalar aplicativos (opcao L) ----------
# O instalador do fabricante, baixado e conferido como as ferramentas (Save-TTFerramenta) e apagado no fim. Com Assina, o link
# entrega sempre a ultima versao; com Sha, a versao do link (o Reader se atualiza sozinho depois). Tem = o nome em Aplicativos
# quando ja esta instalado. Pagina + Link = fabricante sem link fixo: a ultima versao sai da pagina dele, e o Url fica de
# reserva. Risco (amarelo) = pede licenca paga em empresa. OneDrive nao entra: vem com o Windows e com o Office.
function Get-TTListaApps {
  $ms = 'Microsoft Corporation'; $vc = '^Microsoft Visual C\+\+ (v14|2015|2017|2019)\S* Redistributable'
  @(
    @{ Grupo = 'Microsoft'; Nome = 'Microsoft 365 (Office)'; Detalhe = 'Word, Excel, Outlook...; pergunta a licenca antes'; Tem = '^Microsoft (365|Office)\b'; Office = $true
      Exe = 'setup.exe'; Arg = '/configure "{0}\config.xml"'; Url = 'https://officecdn.microsoft.com/pr/wsus/setup.exe'; Assina = $ms
      Depois = { Write-TT 'Abra o Word e entre com a conta do cliente para ativar.' aviso } }
    @{ Grupo = 'Microsoft'; Nome = 'Teams'; Detalhe = 'para todos os usuarios da maquina'; Tem = '^MSTeams$'
      Exe = 'teamsbootstrapper.exe'; Arg = '-p'; Url = 'https://go.microsoft.com/fwlink/?linkid=2243204&clcid=0x409'; Assina = $ms
      Depois = {
        # O instalador deixa o Teams pronto para quem entrar no Windows de agora em diante; quem esta logado recebe aqui
        if ((Get-TTRaizUsuario) -eq 'HKCU:') { try { Add-AppxPackage -RegisterByFamilyName -MainPackage MSTeams_8wekyb3d8bbwe -ErrorAction Stop } catch {} }
        Write-TT 'Se o Teams nao aparecer no menu Iniciar, saia do Windows e entre de novo.' aviso } }
    @{ Grupo = 'Microsoft'; Nome = 'Microsoft Edge'; Detalhe = 'para quem removeu e quer de volta'; Tem = '^Microsoft Edge$'
      Exe = 'MicrosoftEdgeSetup.exe'; Arg = '/silent /install'; Url = 'https://go.microsoft.com/fwlink/?linkid=2109047&Channel=Stable&language=pt-br'; Assina = $ms }
    @{ Grupo = 'Microsoft'; Nome = 'Visual C++ x64'; Detalhe = 'para o erro de VCRUNTIME140.dll ou MSVCP140.dll faltando'; Tem = "$vc \(x64\)"
      Exe = 'vc_redist.x64.exe'; Arg = '/install /passive /norestart'; Url = 'https://aka.ms/vc14/vc_redist.x64.exe'; Assina = $ms }
    @{ Grupo = 'Microsoft'; Nome = 'Visual C++ x86'; Detalhe = 'o mesmo, para programas de 32 bits'; Tem = "$vc \(x86\)"
      Exe = 'vc_redist.x86.exe'; Arg = '/install /passive /norestart'; Url = 'https://aka.ms/vc14/vc_redist.x86.exe'; Assina = $ms }
    @{ Grupo = 'Dia a dia'; Nome = 'Google Chrome'; Detalhe = 'navegador'; Tem = '^Google Chrome$'; Exe = 'chrome.msi'
      Url = 'https://dl.google.com/dl/chrome/install/googlechromestandaloneenterprise64.msi'; Assina = 'Google LLC' }
    # ENABLE_CHROMEEXT=0: por padrao o Reader poe uma extensao no Chrome do cliente
    @{ Grupo = 'Dia a dia'; Nome = 'Adobe Acrobat Reader'; Detalhe = 'leitor de PDF (700 MB)'; Tem = '^Adobe Acrobat'; Exe = 'reader.exe'; Arg = '-sfx_nu /sAll /rs /msi EULA_ACCEPT=YES ENABLE_CHROMEEXT=0'
      Url = 'https://ardownload2.adobe.com/pub/adobe/acrobat/win/AcrobatDC/2600322210/AcroRdrDCx642600322210_pt_BR.exe'; Sha = '704f9110a610714ee08d05f93d15781b0d40466e07148a66c07d13519892e6b1' }
    @{ Grupo = 'Dia a dia'; Nome = '7-Zip'; Detalhe = 'abre zip, rar e 7z'; Tem = '^7-Zip'; Exe = '7z.exe'; Arg = '/S'
      Url = 'https://github.com/ip7z/7zip/releases/download/26.06/7z2606-x64.exe'; Sha = '9b697f65ecc2d9b0152f5ee96d72dde522a7827690349d9307935dacf40f42ec' }
    # O WinRAR nao se atualiza sozinho e ja teve falha explorada em ataques: instala sempre o mais novo da pagina oficial
    @{ Grupo = 'Dia a dia'; Nome = 'WinRAR'; Detalhe = 'abre rar, zip e 7z (40 dias de teste; empresa: licenca paga)'; Tem = '^WinRAR'; Exe = 'winrar.exe'; Arg = '-s1'; Risco = $true
      Url = 'https://www.rarlab.com/rar/winrar-x64-730br.exe'; Pagina = 'https://www.rarlab.com/download.htm'; Link = '/rar/winrar-x64-\d+br\.exe'; Assina = 'win.rar GmbH' }
    @{ Grupo = 'Acesso remoto'; Nome = 'AnyDesk'; Detalhe = 'abre junto com o Windows (empresa: licenca paga)'; Tem = '^AnyDesk'; Risco = $true
      Exe = 'AnyDesk.exe'; Arg = "--install `"${env:ProgramFiles(x86)}\AnyDesk`" --start-with-win --create-shortcuts --create-desktop-icon --silent"
      Url = 'https://download.anydesk.com/AnyDesk.exe'; Assina = 'AnyDesk Software GmbH'
      Depois = {
        Write-TTEspera 'Esperando o ID do AnyDesk (ate 80 segundos)...'
        $id = ''   # so sai depois de conectar, e se a primeira tentativa falha o AnyDesk espera 1 minuto para a outra
        for ($i = 0; $i -lt 30 -and $id -notmatch '^\d{6,}$'; $i++) { Start-Sleep -Seconds 2; $id = (& "${env:ProgramFiles(x86)}\AnyDesk\AnyDesk.exe" --get-id | Out-String).Trim() }
        if ($id -match '^\d{6,}$') { Write-TT "ID do AnyDesk nesta maquina: $id" ok } else { Write-TT 'Abra o AnyDesk para ver o ID desta maquina.' aviso } } }
  )
}
# Programas da maquina e de quem esta logado, mais o Teams novo (app da Store, instalado para alguem ou pronto para todos)
function Get-TTNomesInstalados {
  (Get-TTProgramasRegistro ($TT_ChavesProgramas + "$(Get-TTRaizUsuario)\Software\Microsoft\Windows\CurrentVersion\Uninstall")).DisplayName
  $t = try { (Get-AppxPackage -AllUsers -Name MSTeams -ErrorAction Stop).Name } catch {}
  if ($t) { $t } else { try { (Get-TTProvisionados | Where-Object DisplayName -eq 'MSTeams').DisplayName } catch {} }
}
# Baixa, confere, instala, apaga o instalador e confere se o programa apareceu. Falha = excecao, com o motivo.
function Install-TTApp([hashtable]$F) {
  $arq = Save-TTFerramenta $F
  if (-not $arq) { throw 'nada foi instalado' }
  $pasta = Split-Path $arq; $antes = $env:TEMP, $env:TMP
  try {
    if ($F.Xml) { [IO.File]::WriteAllText("$pasta\config.xml", $F.Xml) }
    $env:TEMP = $env:TMP = (New-Item "$pasta\temp" -ItemType Directory -ErrorAction Stop).FullName   # protegida, como nas ferramentas
    Write-TTEspera "Instalando $($F.Nome)..."
    $exe, $par = if ($arq -like '*.msi') { "$env:SystemRoot\System32\msiexec.exe", "/i `"$arq`" /qn /norestart" } else { $arq, ($F.Arg -f $pasta) }
    # Linha com caractere nulo = aviso do msiexec que o instalador do Teams chama, em outra codificacao: sairia embaralhada
    $cod = Invoke-TTPrograma $exe $par { param($Txt) if ($Txt -match '\w' -and $Txt -notmatch '\x00') { Write-TT $Txt.Trim() dim } }
    # O do WinRAR termina antes de o programa entrar na lista: espera um pouco, ainda com a pasta e a TEMP dele no lugar
    if ($cod -in 0, 1638, 1641, 3010) { for ($i = 0; $i -lt 20 -and -not (@(Get-TTNomesInstalados) -match $F.Tem); $i++) { Start-Sleep -Seconds 1 } }
  } finally {
    $env:TEMP, $env:TMP = $antes
    Remove-Item -LiteralPath $pasta -Recurse -Force -ErrorAction SilentlyContinue
  }
  if ($cod -in 1641, 3010) { $script:TT_PrecisaReiniciar = $true; Write-TT 'Reinicie o computador para concluir a instalacao.' aviso }
  elseif ($cod -notin 0, 1638) { throw "o instalador parou com o codigo $(if ($cod -lt 0) { '0x{0:X8}' -f $cod } else { $cod })" }   # 1638 = ja tem uma versao mais nova
  if (-not (@(Get-TTNomesInstalados) -match $F.Tem)) { throw 'o instalador terminou, mas o programa nao aparece instalado' }
  if ($F.Depois) { & $F.Depois }
}
# O produto certo de cada plano, da tabela da Microsoft (product IDs do Office Deployment Tool): com o errado, o Office nao ativa
function Read-TTProdutoOffice {
  $l = @(
    @{ Id = 1; Nome = 'Business Standard ou Premium'; Produto = 'O365BusinessRetail' }
    @{ Id = 2; Nome = 'Business Standard ou Premium (sem Teams), Apps for business'; Produto = 'O365BusinessEEANoTeamsRetail' }
    @{ Id = 3; Nome = 'E3 ou E5'; Produto = 'O365ProPlusRetail' }
    @{ Id = 4; Nome = 'E3 ou E5 (sem Teams), Apps for enterprise'; Produto = 'O365ProPlusEEANoTeamsRetail' }
    @{ Id = 5; Nome = 'Personal ou Family'; Detalhe = 'Microsoft 365 de casa'; Produto = 'O365HomePremRetail' }
    @{ Id = 6; Nome = 'Home & Business 2024'; Detalhe = 'compra unica, sem mensalidade'; Produto = 'HomeBusiness2024Retail' }
  )
  $perg = 'Qual a licenca do cliente? Com a errada o Office nao ativa. Business Basic e E1 so dao direito ao Office na web.'
  $tem = "$((Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration' -ErrorAction SilentlyContinue).ProductReleaseIds)" -split ','
  $at = ($l | Where-Object { $_.Produto -in $tem } | Select-Object -First 1).Id
  if ($script:TT_Janela) { $n = Read-TTUma $perg $l -Atual $at }
  else {
    Write-TTSeg ''; Write-TTSeg "  $perg" ciano
    foreach ($o in $l) { Write-TTSeg ("   {0,2}  " -f $o.Id) destaque -SemQuebra; Write-TTSeg ("{0,-62}" -f $o.Nome) texto -SemQuebra; Write-TTSeg "$($o.Detalhe)$(if ($o.Id -eq $at) { '  <- atual' })" dim }
    $n = Read-TT 'Numero da licenca, 0 = cancelar'
  }
  $l | Where-Object { "$($_.Id)" -eq $n }
}
function Invoke-TTInstalar {
  Write-TT 'Instalar aplicativos' titulo
  Write-TTEspera 'Vendo o que ja esta instalado...'
  $nomes = @(Get-TTNomesInstalados)
  $itens = @(foreach ($f in Get-TTListaApps) { $f.Ativo = [bool]($nomes -match $f.Tem); $f.Estado = if ($f.Ativo) { 'instalado' } else { 'nao tem' }; $f.Acao = { param($a) Install-TTApp $a }; $f })
  $sel = @(Read-TTEscolha $itens @('Baixa do site do fabricante, confere, instala e apaga o instalador.'
    'Em amarelo: pede licenca paga em empresa. Para tirar depois: opcao D; o Office, opcao O.') 'Instalar')
  $of = $sel | Where-Object { $_.Office }
  if ($of) {
    $p = Read-TTProdutoOffice
    if (-not $p) { Write-TT 'Cancelado. Nada foi instalado.' dim; return }
    $of.Nome = "Office: $($p.Nome)"
    # Sem edicao nem canal: 64 bits e canal atual, ou os do Office que ja estiver na maquina (32 e 64 bits juntos dao erro).
    # Groove e Lync = OneDrive antigo e Skype for Business, aposentados.
    $of.Xml = "<Configuration><Add><Product ID=`"$($p.Produto)`"><Language ID=`"MatchOS`" Fallback=`"pt-br`" /><ExcludeApp ID=`"Groove`" /><ExcludeApp ID=`"Lync`" /></Product></Add><Display Level=`"Full`" AcceptEULA=`"TRUE`" /></Configuration>"
    $ja = @($nomes -match $of.Tem)
    if ($ja) { Write-TT "Ja tem nesta maquina: $($ja -join ', '). Se a licenca for outra, remova antes pela opcao O: dois Offices juntos atrapalham a ativacao." aviso }
    Write-TT 'O Office baixa uns 3 GB e mostra o andamento numa janela dele: leva de 10 a 30 minutos.' dim
  }
  if ($sel) { Write-TT 'Ao confirmar, voce aceita a licenca de cada programa em nome do cliente.' dim }   # os instaladores rodam sem mostrar o contrato
  [void](Invoke-TTItens $sel 'Aplicativos' 'instalar', 'instalar de novo')
  try { [IO.Directory]::Delete("$TT_Dir\ferramentas") } catch {}   # so sai se ficou vazia
}

function Invoke-TTRemoverOffice {
  Write-TT 'Remover Office por completo (beta)' titulo
  if ($script:TT_Janela) {
    $op = Read-TTUma 'Use quando o Office some de Aplicativos mas o instalador diz que ja existe, ou para trocar pelo Microsoft 365.' @(
      @{ Id = 1; Nome = 'Verificar'; Detalhe = 'nao muda nada; comece sempre por aqui' }
      @{ Id = 2; Nome = 'Remover'; Detalhe = 'escolha o que sai: Office, Teams e OneDrive'; Risco = $true }
      @{ Id = 3; Nome = 'Limpar so registros orfaos'; Detalhe = 'o instalador diz que ja tem Office, mas nao tem' }
      @{ Id = 4; Nome = 'Abrir a pasta do ultimo log' })
    if ($op -eq '0') { return }
    if ($op -eq '2') {
      $sai = (Read-TTMarcados @(@{ Id = 1; Nome = 'Office'; Marcado = $true }, @{ Id = 2; Nome = 'Teams' }, @{ Id = 3; Nome = 'OneDrive'; Detalhe = 'so o aplicativo; os arquivos nunca sao apagados' }) 'Ver o plano' @(
        'O que ficar desmarcado continua instalado. O que for marcado sai de todos os usuarios. Nada sai antes de voce clicar em Continuar no plano.'
        'Beta: testado com Microsoft 365, LTSC 2021/2024, 2019 e 2016 varejo; MSI e Store ainda nao.')) -split ','
      if ($sai -contains '0') { return }
    }
  } else {
    Write-TT 'Abre o menu proprio: [1] Verificar (nao muda nada), [2] Remover (Office, Teams e/ou OneDrive), [3] So registros orfaos.' dim
    Write-TT 'Use quando o Office some de Aplicativos mas o instalador diz que ja existe, ou para trocar pelo Microsoft 365.' dim
    Write-TT 'Beta: testado com Microsoft 365, LTSC 2021/2024, 2019 e 2016 varejo; MSI e Store ainda nao. Comece sempre pelo [1] Verificar.' aviso
    if (-not (Read-TTSimNao -Sim Abrir 'Abrir o removedor de Office?')) { return }
  }
  $base = if ($script:TT_PastaSegura) { Join-Path $TT_Dir 'office' } else { 'C:\Temp' }
  if ($op -eq '4') {
    $log = Get-ChildItem -Path $base -Directory -Filter '*-Office-*' -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 1
    if ($log) { Start-Process explorer.exe "`"$($log.FullName)`""; Write-TT "Aberta: $($log.FullName)" ok } else { Write-TT "Nenhum log encontrado em $base." aviso }
    return
  }
  $arq = Get-TTScriptOffice
  if (-not $arq) { return }
  Add-TTLog ("{0:yyyy-MM-dd HH:mm:ss}  Office: removedor aberto ({1})" -f (Get-Date), $arq)
  # Sempre o Windows PowerShell 64 bits: o script do Office foi feito e testado nele
  $ps = "$env:SystemRoot\$(if ([Environment]::Is64BitOperatingSystem -and -not [Environment]::Is64BitProcess) { 'sysnative' } else { 'System32' })\WindowsPowerShell\v1.0\powershell.exe"
  if ($script:TT_Janela) {
    $extra = switch ($op) { '1' { '-SomenteVerificar' } '3' { '-SomenteOrfaos' } default { @($(if ($sai -notcontains '1') { '-ManterOffice' }), $(if ($sai -contains '2') { '-RemoverTeams' }), $(if ($sai -contains '3') { '-RemoverOneDrive' })) -join ' ' } }
    # Com a saida indo para a janela, o Read-Host nao mostra a pergunta: esta funcao entra no lugar dele e marca a linha.
    # O -match: com o console em UTF-8 chegam tres bytes invisiveis antes da resposta
    $cmd = "function Read-Host([string]`$Prompt) { Write-Host ('##?##' + `$Prompt.Trim()); if ([Console]::In.ReadLine() -match 'SIM`$') { 'SIM' } }; & '$($arq -replace "'", "''")' $extra -ChamadoPeloMenu -PastaBase '$base'"
    [void](Invoke-TTPrograma $ps "-NoProfile -ExecutionPolicy Bypass -Command `"$cmd`"" {
      param($Txt)
      if ($Txt -match '^=+ (.+?) =+$') { Write-TT $Matches[1] titulo }
      elseif ($Txt -match '^Reinicie antes de instalar') { $script:TT_PrecisaReiniciar = $true; Write-TT ($Txt.Trim() -replace ' \(opcao 5 do menu\)') aviso }
      elseif ($Txt -match '^Nao precisa reiniciar') { Write-TT $Txt.Trim() ok }
      else { Write-TTSeg $Txt.TrimEnd() $(if ($Txt -match '\[FALHA\]|parou no meio') { 'erro' } elseif ($Txt -match '\[P\d+\]|ATENCAO|ERRO|(?<!sem )falh') { 'aviso' } else { 'texto' }) }
    })
  } else {
    Reset-TTTela
    & $ps -NoProfile -ExecutionPolicy Bypass -File $arq -Menu -PastaBase $base
  }
  Write-TT "Log e backup do removedor: $base" dim
}

# ---------- privacidade e IA ----------
# Cada item = valores de registro (caminho, nome, valor) + apps da Store a remover.
# Desfazer apaga os valores (volta ao "nao configurado" do Windows). Apps removidos so voltam pela Microsoft Store.
# shortcut: as chaves de usuario valem so para quem esta logado; se outro usuario usa a maquina, rodar logado nele.
function Get-TTItensPrivacidade {
  $hku = Get-TTRaizUsuario
  $P = 'HKLM:\SOFTWARE\Policies\Microsoft'; $PU = "$hku\Software\Policies\Microsoft"; $U = "$hku\Software\Microsoft\Windows\CurrentVersion"
  # Telemetria: 0 (desligada) so e respeitado no Enterprise/Education; no Pro o minimo e 1 (obrigatoria)
  $ed = "$((Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion' -ErrorAction SilentlyContinue).EditionID)"
  $tel = if ($ed -match 'Enterprise|Education') { 0 } else { 1 }
  $i = { param($Id, $Nome, $Detalhe, $Reg, $Appx, $Win32) [pscustomobject]@{ Id = $Id; Nome = $Nome; Detalhe = $Detalhe; Reg = $Reg; Appx = @($Appx); Win32 = @($Win32) } }
  @(
    # O app Copilot pode vir como app da Store (Microsoft.Copilot) ou como programa para a maquina toda ("Microsoft Copilot")
    & $i 'copilot' 'Copilot do Windows' 'remove o app e bloqueia por politica' @(
      @("$P\Windows\WindowsCopilot", 'TurnOffWindowsCopilot', 1), @("$PU\Windows\WindowsCopilot", 'TurnOffWindowsCopilot', 1),
      @("$U\Explorer\Advanced", 'ShowCopilotButton', 0)) @('Microsoft.Copilot') @('Microsoft Copilot')
    & $i 'recall' 'Recall, Click to Do e IA das Config.' 'so existem em PCs Copilot+' @(
      @("$P\Windows\WindowsAI", 'DisableAIDataAnalysis', 1), @("$P\Windows\WindowsAI", 'AllowRecallEnablement', 0),
      @("$P\Windows\WindowsAI", 'DisableClickToDo', 1), @("$P\Windows\WindowsAI", 'DisableSettingsAgent', 1),
      @("$PU\Windows\WindowsAI", 'DisableAIDataAnalysis', 1), @("$PU\Windows\WindowsAI", 'DisableClickToDo', 1)) @()
    & $i 'apps-ia' 'IA no Paint e no Bloco de Notas' 'Cocreator, preenchimento generativo, criador de imagens, IA do Bloco de Notas' @(
      @('HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\Paint', 'DisableCocreator', 1),
      @('HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\Paint', 'DisableGenerativeFill', 1),
      @('HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\Paint', 'DisableImageCreator', 1),
      @('HKLM:\SOFTWARE\Policies\WindowsNotepad', 'DisableAIFeatures', 1)) @()
    & $i 'edge' 'Copilot e barra lateral do Edge' 'politica do Edge; vale ao reabrir o navegador' @(
      @("$P\Edge", 'HubsSidebarEnabled', 0), @("$P\Edge", 'Microsoft365CopilotChatIconEnabled', 0),
      @("$P\Edge", 'CopilotPageContext', 0), @("$P\Edge", 'CopilotCDPPageContext', 0),
      @("$P\Edge", 'EdgeEntraCopilotPageContext', 0), @("$P\Edge", 'DiscoverPageContextEnabled', 0), @("$P\Edge", 'ComposeInlineEnabled', 0),
      @("$P\Edge", 'EdgeHistoryAISearchEnabled', 0), @("$P\Edge", 'GenAILocalFoundationalModelSettings', 1)) @()
    & $i 'sugestoes' 'Sugestoes e propaganda' 'apps patrocinados, dicas, recomendacoes do Iniciar, ID de anuncio, Bing no Iniciar' @(
      @("$P\Windows\CloudContent", 'DisableWindowsConsumerFeatures', 1),
      @("$U\ContentDeliveryManager", 'SilentInstalledAppsEnabled', 0), @("$U\ContentDeliveryManager", 'SystemPaneSuggestionsEnabled', 0),
      @("$U\ContentDeliveryManager", 'SoftLandingEnabled', 0), @("$U\ContentDeliveryManager", 'SubscribedContent-338388Enabled', 0),
      @("$U\ContentDeliveryManager", 'SubscribedContent-338389Enabled', 0), @("$U\ContentDeliveryManager", 'SubscribedContent-353694Enabled', 0),
      @("$U\ContentDeliveryManager", 'SubscribedContent-353696Enabled', 0), @("$U\Explorer\Advanced", 'Start_IrisRecommendations', 0),
      @("$U\AdvertisingInfo", 'Enabled', 0), @("$P\Windows\AdvertisingInfo", 'DisabledByGroupPolicy', 1),
      @("$PU\Windows\Explorer", 'DisableSearchBoxSuggestions', 1)) @()
    & $i 'telemetria' 'Telemetria no minimo' $(if ($tel -eq 0) { 'desligada (edicao Enterprise/Education)' } else { 'so a obrigatoria (minimo do Windows Pro)' }) @(
      @("$P\Windows\DataCollection", 'AllowTelemetry', $tel), @("$U\Privacy", 'TailoredExperiencesWithDiagnosticDataEnabled', 0),
      @("$hku\Software\Microsoft\Siuf\Rules", 'NumberOfSIUFInPeriod', 0)) @()
  )
}
# Programa (Win32) pelo nome exato ou pela chave no registro de desinstalacao. A chave muda menos: em dez/2026 o
# "Microsoft Copilot" passou a aparecer so como "Copilot", mas a chave continuou "Microsoft Copilot".
function Get-TTProgramaWin32([string]$Nome) {
  Get-TTProgramasRegistro | Where-Object { ($_.DisplayName -eq $Nome -or $_.PSChildName -eq $Nome) -and $_.UninstallString }
}
# Valor de registro = @(caminho, nome, valor, padrao). O tipo sai do valor: numero = DWORD, texto = texto, bytes = binario.
# Sem o quarto, o Windows nao traz esse valor, e desfazer apaga.
function Test-TTRegAplicado($r) {
  $k = Get-ItemProperty -LiteralPath $r[0] -Name $r[1] -ErrorAction SilentlyContinue
  $null -ne $k -and "$($k.($r[1]))" -eq "$($r[2])"   # como texto: serve tambem para binario
}
# Tarefa agendada pelo caminho, ou nada. Pelo COM: o Get-ScheduledTask leva ate 1 s em cada uma.
function Get-TTTarefa([string]$Caminho) {
  try {
    if (-not $script:TT_Agenda) { $a = New-Object -ComObject Schedule.Service; $a.Connect(); $script:TT_Agenda = $a }
    $script:TT_Agenda.GetFolder('\').GetTask($Caminho)
  } catch {}
}
# 'nome inicio-de-fabrica'. sc.exe em vez de Set-Service: o do 5.1 nao conhece o automatico atrasado (delayed-auto).
function Set-TTServico([string]$Servico, [switch]$Desfazer) {
  $nome, $inicio = $Servico -split ' '
  if (-not (Get-Service $nome -ErrorAction SilentlyContinue)) { return }
  if (-not $Desfazer) { $inicio = 'disabled' }
  sc.exe config $nome start= $inicio | Out-Null
  if ($LASTEXITCODE) { throw "servico ${nome}: o Windows recusou (codigo $LASTEXITCODE)" }
  if ($inicio -eq 'disabled') { Stop-Service $nome -Force -ErrorAction SilentlyContinue -WarningAction SilentlyContinue }
  elseif ($inicio -ne 'demand') { Start-Service $nome -ErrorAction SilentlyContinue -WarningAction SilentlyContinue }
}
# Politica local, a mesma do gpedit.msc: quem grava no registro e o proprio Windows. E para o que a protecao dele (UCPD) nao
# deixa o PowerShell, o reg.exe nem o Editor do Registro mudarem, como a politica dos widgets.
# Registry.pol = "PReg", versao 1 e um [chave;nome;tipo;tamanho;dado] por valor, em UTF-16. Latin1 le e grava byte por byte:
# as politicas que ja estavam la ficam intactas.
function Set-TTPolitica([array]$Valores, [switch]$Desfazer, [string]$Pasta = "$env:SystemRoot\System32\GroupPolicy") {
  $pol = "$Pasta\Machine\Registry.pol"; $ini = "$Pasta\gpt.ini"; $l = [Text.Encoding]::GetEncoding(28591); $cab = "PReg$([char]1)`0`0`0"
  $t = if (Test-Path -LiteralPath $pol) { $l.GetString([IO.File]::ReadAllBytes($pol)) } else { $cab }
  if (-not $t.StartsWith($cab, [StringComparison]::Ordinal)) { throw 'a politica local desta maquina esta em um formato desconhecido; nada foi alterado' }
  foreach ($v in $Valores) {
    $nome = $l.GetString([Text.Encoding]::Unicode.GetBytes("[$($v[0] -replace '^HKLM:\\')`0;$($v[1])`0;"))
    $t = [regex]::Replace($t, "(?is)$([regex]::Escape($nome)).{4};`0.{4};`0.{4}\]`0", '')
    if (-not $Desfazer) { $t += $nome + $l.GetString([byte[]]([byte[]](4, 0, 0, 0, 59, 0, 4, 0, 0, 0, 59, 0) + [BitConverter]::GetBytes([int]$v[2]) + [byte[]](93, 0))) }   # tipo 4 (DWORD), 4 bytes
  }
  # O Windows so rele a politica se a versao mudar, e so aplica o Registry.pol se a extensao de registro estiver na lista
  $g = if (Test-Path -LiteralPath $ini) { [IO.File]::ReadAllText($ini) } else { '[General]' }
  $versao = if ($g -match '(?im)^Version=(\d+)') { [long]$Matches[1] } else { 0 }
  $ext = @([regex]::Matches("$(if ($g -match '(?im)^gPCMachineExtensionNames=(.+)$') { $Matches[1] })", '\[.+?\]') | ForEach-Object { $_.Value })
  if (-not ($ext -match '35378EAC-683F-11D2-A89A-00C04FBBCFA2')) { $ext = @($ext + '[{35378EAC-683F-11D2-A89A-00C04FBBCFA2}{D02B1F72-3407-48AE-BA88-E8213C6761F1}]' | Sort-Object) }
  $g = ($g -replace '(?im)^(Version|gPCMachineExtensionNames)=.*$' -replace '(\r?\n)+', "`r`n").TrimEnd() + "`r`ngPCMachineExtensionNames=$($ext -join '')`r`nVersion=$($versao + 1)`r`n"
  [void][IO.Directory]::CreateDirectory("$Pasta\Machine")
  [IO.File]::WriteAllBytes($pol, $l.GetBytes($t)); [IO.File]::WriteAllText($ini, $g)
  Write-TTEspera 'Aplicando a politica local (pode levar um minuto)...'
  'n' | gpupdate.exe /target:computer /wait:60 | Out-Null   # n = nao sair do Windows, se ele perguntar
  if ($Desfazer) { foreach ($v in $Valores) { Remove-ItemProperty -LiteralPath $v[0] -Name $v[1] -ErrorAction SilentlyContinue } }   # gravado direto, em Windows sem a protecao
  if (@($Valores | Where-Object { (Test-TTRegAplicado $_) -eq [bool]$Desfazer }).Count) { throw 'a politica local foi gravada, mas o Windows ainda nao aplicou: reinicie e confira' }
}
# Um $true ou $false para cada parte do item que existe nesta maquina: ja esta aplicada?
function Get-TTPartesItem($Item) {
  foreach ($r in $Item.Reg) { Test-TTRegAplicado $r }
  foreach ($r in $Item.Politica) { Test-TTRegAplicado $r }
  foreach ($s in $Item.Servicos) {
    $i = (Get-ItemProperty -LiteralPath "HKLM:\SYSTEM\CurrentControlSet\Services\$(($s -split ' ')[0])" -ErrorAction SilentlyContinue).Start
    if ($null -ne $i) { $i -eq 4 }
  }
  foreach ($t in $Item.Tarefas) { $x = Get-TTTarefa $t; if ($x) { -not $x.Enabled } }
}
# Da para desfazer? Metade ou mais das partes no lugar. "Aplicado" exige tudo e deixaria de fora o item cujo app
# voltou (o Windows Update reinstala o Copilot) ou que ganhou um valor novo numa versao mais nova do TecnoTools.
function Test-TTItemDesfazer($Item) { $p = @(Get-TTPartesItem $Item); $p.Count -and @($p -eq $true).Count * 2 -ge $p.Count }
function Test-TTItemPrivacidade($Item) {
  if (@(Get-TTPartesItem $Item) -contains $false) { return $false }
  foreach ($n in $Item.Appx) { if (Get-AppxPackage -AllUsers -Name $n -ErrorAction SilentlyContinue) { return $false } }
  foreach ($n in ($Item.Win32 | Where-Object { $_ })) { if (Get-TTProgramaWin32 $n) { return $false } }
  $true
}
function Set-TTItemPrivacidade($Item, [switch]$Desfazer) {
  foreach ($r in $Item.Reg) {
    $v = $r[$(if ($Desfazer) { 3 } else { 2 })]
    if ($null -eq $v) {
      if ($r[1] -eq '(default)') { Remove-Item -LiteralPath $r[0] -ErrorAction SilentlyContinue }   # esse so sai com a chave
      else { Remove-ItemProperty -LiteralPath $r[0] -Name $r[1] -ErrorAction SilentlyContinue }
      continue
    }
    if (-not (Test-Path -LiteralPath $r[0])) { New-Item -Path $r[0] -Force | Out-Null }
    Set-ItemProperty -LiteralPath $r[0] -Name $r[1] -Value $v -Type $(if ($v -is [string]) { 'String' } elseif ($v -is [byte[]]) { 'Binary' } else { 'DWord' })
  }
  foreach ($s in $Item.Servicos) { Set-TTServico $s -Desfazer:$Desfazer }
  foreach ($t in $Item.Tarefas) { $x = Get-TTTarefa $t; if ($x) { $x.Enabled = [bool]$Desfazer } }
  if ($Item.Politica) { Set-TTPolitica $Item.Politica -Desfazer:$Desfazer }
  if ($Desfazer) { return }
  $prov = if ($Item.Appx) { @(try { Get-TTProvisionados } catch {}) }
  foreach ($n in $Item.Appx) {
    [void](Remove-TTAppx @(Get-AppxPackage -AllUsers -Name $n -ErrorAction SilentlyContinue).PackageFullName @($prov | Where-Object DisplayName -eq $n).PackageName)
  }
  # Instaladores no estilo do Edge (setup.exe --uninstall ...) pedem confirmacao sem --force-uninstall
  foreach ($n in ($Item.Win32 | Where-Object { $_ })) {
    foreach ($p in @(Get-TTProgramaWin32 $n)) {
      $cmd = Split-TTComando $p.UninstallString
      $arg = "$($cmd[1])"
      if ($arg -match '--uninstall' -and $arg -notmatch '--force-uninstall') { $arg = "$arg --force-uninstall".Trim() }
      try { [void](Start-TTDesinstalador $cmd[0] $arg $p.PSPath) }
      catch { Write-TT "Falha ao desinstalar ${n}: $($_.Exception.Message)" aviso }
    }
  }
}

function Invoke-TTPrivacidade {
  $itens = @(Get-TTItensPrivacidade); $lista = @()
  Write-TT 'Privacidade e IA' titulo
  for ($i = 0; $i -lt $itens.Count; $i++) {
    $it = $itens[$i]; $ap = Test-TTItemPrivacidade $it
    $est = if ($ap) { 'aplicado' } elseif (@(Get-TTPartesItem $it) -contains $true) { 'em parte' } else { 'nao aplicado' }
    $lista += @{ Id = $i + 1; Nome = $it.Nome; Detalhe = $it.Detalhe; Marcado = -not $ap; Estado = $est; Cor = $(if ($ap) { 'ok' } else { 'aviso' }) }
    if ($script:TT_Janela) { continue }
    Write-TTSeg ("   {0}  " -f ($i + 1)) destaque -SemQuebra
    Write-TTSeg ("{0,-37}" -f $it.Nome) texto -SemQuebra
    Write-TTSeg ("{0,-13}" -f $est) $(if ($ap) { 'ok' } else { 'aviso' }) -SemQuebra
    Write-TTSeg $it.Detalhe dim
  }
  $notas = @('Microsoft 365 Copilot (Word, Excel, Outlook) nao e alterado: desligar no Centro de administracao do M365 > Configuracoes > Copilot (vale para o tenant).'
    'Tudo aqui pode ser desfeito pela opcao R (o app Copilot volta so pela Microsoft Store).')
  if ((Get-TTRaizUsuario) -ne 'HKCU:') { $notas += "Os ajustes de usuario vao para quem esta logado na tela, nao para $env:USERNAME." }
  if ($script:TT_Janela) { $esc = Read-TTMarcados $lista 'Aplicar' $notas }
  else { $notas | ForEach-Object { Write-TT $_ dim }; $esc = Read-TT 'Numeros separados por virgula, Enter = todos, 0 = cancelar' }
  if ($esc -eq '0') { return }
  $sel = @()
  if (-not $esc) { $sel = $itens }
  else {
    foreach ($p in ($esc -split '[,;\s]+' | Where-Object { $_ } | Select-Object -Unique)) {
      if ($p -match '^\d{1,9}$' -and [int]$p -ge 1 -and [int]$p -le $itens.Count) { $sel += $itens[[int]$p - 1] }
      else { Write-TT "Opcao '$p' invalida. Nada foi alterado." aviso; return }
    }
  }
  if (-not (Read-TTSimNao -Sim Aplicar ("Aplicar {0} item(ns)?" -f $sel.Count) cuidado 'Muda politicas do Windows e do Edge. A opcao R desfaz, menos o app Copilot, que volta pela Microsoft Store.')) { Write-TT 'Cancelado. Nada foi alterado.' dim; return }
  New-TTPontoRestauracao
  foreach ($it in $sel) {
    Set-TTItemPrivacidade $it
    $ok = Test-TTItemPrivacidade $it
    Write-TT ("{0}: {1}" -f $it.Nome, $(if ($ok) { 'aplicado' } else { 'aplicado em parte (confira a politica da empresa/Intune)' })) $(if ($ok) { 'ok' } else { 'aviso' })
    Add-TTLog ("{0:yyyy-MM-dd HH:mm:ss}  Privacidade: {1} -> {2}" -f (Get-Date), $it.Nome, $(if ($ok) { 'aplicado' } else { 'parcial' }))
  }
  Write-TT 'Algumas mudancas so aparecem depois de sair e entrar no Windows (ou reiniciar).' dim
}

# ---------- melhorias do Windows (tweaks, opcao M) ----------
# Mesmo motor da Privacidade: cada item alterna, e desfazer volta ao padrao do Windows. Entra politica documentada da Microsoft,
# opcao das Configuracoes ou servico sem uso em empresa, mais dois atalhos conhecidos do Explorador (menu classico e tipo de pasta).
# De fora de proposito: Windows Search (a busca do Outlook piora), dmwappushservice (quebra o Intune), protecoes de seguranca
# e do processador, IPv6, servicos de atualizacao e os ajustes "magicos" de rede e de jogo, que nao mudam nada na pratica.
# Se = so aparece onde faz sentido. O que ja esta aplicado aparece sempre, senao nao daria para desfazer (ex.: HD trocado por SSD).
function Get-TTItensMelhorias {
  $hku = Get-TTRaizUsuario; $U = "$hku\Software\Microsoft\Windows\CurrentVersion"; $X = "$U\Explorer\Advanced"; $P = 'HKLM:\SOFTWARE\Policies\Microsoft'
  $build = [Environment]::OSVersion.Version.Build; $note = $script:TT_Maq.Portatil
  $rec = @(
    @{ Nome = 'Desligar widgets e noticias'; Detalhe = 'na barra de tarefas e na pesquisa; libera memoria'
      Reg = , @("$P\Windows\Windows Search", 'EnableDynamicContentInWSB', 0)
      Politica = @("$P\Dsh", 'AllowNewsAndInterests', 0), @("$P\Windows\Windows Feeds", 'EnableFeeds', 0) }
    @{ Nome = 'Desligar gravacao de jogos e Xbox'; Detalhe = 'Game Bar e os servicos do Xbox'
      Reg = @("$P\Windows\GameDVR", 'AllowGameDVR', 0), @("$hku\System\GameConfigStore", 'GameDVR_Enabled', 0, 1), @("$U\GameDVR", 'AppCaptureEnabled', 0)
      Servicos = 'XblAuthManager demand', 'XblGameSave demand', 'XboxGipSvc demand', 'XboxNetApiSvc demand'; Tarefas = '\Microsoft\XblGameSave\XblGameSaveTask' }
    @{ Nome = 'Fechar Edge e Chrome de verdade'; Detalhe = 'saem da memoria ao fechar; passam a mostrar "gerenciado pela organizacao"'
      Reg = @("$P\Edge", 'StartupBoostEnabled', 0), @("$P\Edge", 'BackgroundModeEnabled', 0), @('HKLM:\SOFTWARE\Policies\Google\Chrome', 'BackgroundModeEnabled', 0) }
    @{ Nome = 'Menos telas "terminar de configurar"'; Detalhe = 'as que o Windows mostra ao entrar, depois de atualizar'
      Reg = @("$U\UserProfileEngagement", 'ScoobeSystemSettingEnabled', 0), @("$U\ContentDeliveryManager", 'SubscribedContent-310093Enabled', 0) }
    @{ Nome = 'Desligar a Inicializacao Rapida'; Detalhe = 'o "Desligar" desliga por completo; evita erro que so some reiniciando'; Se = [bool](Get-TTHiberfil)   # sem hibernacao ela ja nao funciona
      Reg = , @('HKLM:\SYSTEM\CurrentControlSet\Control\Session Manager\Power', 'HiberbootEnabled', 0, 1) }
    @{ Nome = 'Desligar servicos sem uso'; Detalhe = 'mapas baixados, demonstracao de loja e compartilhamento do Media Player'
      Servicos = 'MapsBroker delayed-auto', 'RetailDemo demand', 'WMPNetworkSvc demand' }
    # S0 = suspensao moderna, com a rede ligada. O primeiro bloco do powercfg /a e o dos estados disponiveis
    @{ Nome = 'Suspender sem rede na bateria'; Detalhe = 'fechado, o notebook gasta menos; as mensagens chegam ao abrir'
      Se = $note -and (((powercfg.exe /a) -join "`n") -split "`n(?=\S)")[0] -match 'S0'
      Reg = , @("$P\Power\PowerSettings\f15576e8-98b7-4186-b944-eafa664402d9", 'DCSettingIndex', 0) })
  $adi = @(
    @{ Nome = 'Reduzir efeitos visuais'; Detalhe = 'menos animacao, sombra e transparencia; ajuda em computador fraco'
      Reg = @("$U\Explorer\VisualEffects", 'VisualFXSetting', 3), @("$X", 'TaskbarAnimations', 0), @("$U\Themes\Personalize", 'EnableTransparency', 0, 1),
        @("$hku\Control Panel\Desktop\WindowMetrics", 'MinAnimate', '0', '1'),
        @("$hku\Control Panel\Desktop", 'UserPreferencesMask', [byte[]](144, 18, 3, 128, 16, 0, 0, 0), [byte[]](158, 30, 7, 128, 18, 0, 0, 0)) }
    @{ Nome = 'Menu do botao direito classico'; Detalhe = 'completo, sem o "Mostrar mais opcoes"'; Se = $build -ge 22000
      Reg = , @("$hku\Software\Classes\CLSID\{86ca1aa0-34aa-4e8b-a509-50c905bae2a2}\InprocServer32", '(default)', '') }
    @{ Nome = 'Explorador abre em Este Computador'; Detalhe = 'mais rapido que a tela inicial dele quando a rede esta lenta'; Reg = , @($X, 'LaunchTo', 1) }
    @{ Nome = 'Pastas cheias abrem mais rapido'; Detalhe = 'o Explorador para de adivinhar o tipo de cada pasta (Downloads, fotos)'
      Reg = , @("$hku\Software\Classes\Local Settings\Software\Microsoft\Windows\Shell\Bags\AllFolders\Shell", 'FolderType', 'NotSpecified') }
    @{ Nome = 'Mostrar a extensao dos arquivos'; Detalhe = 'ajuda a perceber golpe como "boleto.pdf.exe"'; Reg = , @($X, 'HideFileExt', 0, 1) }
    @{ Nome = '"Finalizar tarefa" na barra de tarefas'; Detalhe = 'no botao direito do programa travado'; Se = $build -ge 22621; Reg = , @("$X\TaskbarDeveloperSettings", 'TaskbarEndTask', 1) }
    @{ Nome = 'Antivirus mais leve nas varreduras'; Detalhe = 'a agendada usa ate 20% do processador; a protecao continua igual'
      Reg = @("$P\Windows Defender\Scan", 'LowCpuPriority', 1), @("$P\Windows Defender\Scan", 'AvgCPULoadFactor', 20) }
    @{ Nome = 'Indexar so na tomada'; Detalhe = 'a pesquisa do Windows para de trabalhar na bateria'; Se = $note; Reg = , @("$P\Windows\Windows Search", 'PreventIndexOnBattery', 1) }
    @{ Nome = 'Desligar Vincular ao Celular'; Detalhe = 'e o "Retomar" do celular, que fica sempre aberto'
      Reg = @("$P\Windows\System", 'EnableMmx', 0), @("$U\CrossDeviceResume\Configuration", 'IsResumeAllowed', 0, 1) }
    @{ Nome = 'Barrar apps da Store em segundo plano'; Detalhe = 'pode calar os avisos de apps fechados, como o WhatsApp'; Risco = $true
      Reg = , @("$P\Windows\AppPrivacy", 'LetAppsRunInBackground', 2) }
    @{ Nome = 'Desligar coleta de dados (DiagTrack)'; Detalhe = 'e o CompatTelRunner, que pesa no disco; nao use em maquina com Intune'; Risco = $true; Servicos = 'DiagTrack auto'
      Se = (Get-Service Sense -ErrorAction SilentlyContinue).Status -ne 'Running'   # Sense = Defender for Endpoint, que depende do DiagTrack
      Tarefas = @('Application Experience\Microsoft Compatibility Appraiser', 'Application Experience\Microsoft Compatibility Appraiser Exp', 'Application Experience\ProgramDataUpdater',
        'Customer Experience Improvement Program\Consolidator', 'Customer Experience Improvement Program\UsbCeip' | ForEach-Object { "\Microsoft\Windows\$_" }) }
    @{ Nome = 'Desligar SysMain (Superfetch)'; Detalhe = 'so quando o disco HD vive em 100%; com pouca memoria pode piorar'; Risco = $true; Servicos = 'SysMain auto'
      Se = (Get-PhysicalDisk -ErrorAction SilentlyContinue | Where-Object DeviceId -eq (Get-Partition -DriveLetter $env:SystemDrive[0] -ErrorAction SilentlyContinue).DiskNumber).MediaType -eq 'HDD' })
  foreach ($g in @{ Nome = 'Recomendados para a empresa'; Itens = $rec; Padrao = $true }, @{ Nome = 'Adicionais, conforme o caso'; Itens = $adi; Padrao = $false }) {
    foreach ($i in $g.Itens) {
      $partes = @(Get-TTPartesItem $i); $n = @($partes -eq $true).Count
      if ($partes.Count -eq 0 -or ($i.ContainsKey('Se') -and -not $i.Se -and -not $n)) { continue }   # sem partes: nada disso existe nesta maquina
      [pscustomobject]@{ Grupo = $g.Nome; Nome = $i.Nome; Detalhe = $i.Detalhe; Reg = $i.Reg; Politica = $i.Politica; Servicos = $i.Servicos; Tarefas = $i.Tarefas; Risco = $i.Risco
        Ativo = $n -eq $partes.Count; Estado = $(if ($n -eq $partes.Count) { 'aplicado' } elseif ($n) { 'em parte' } else { 'nao aplicado' }); Padrao = $g.Padrao -and $n -lt $partes.Count
        Acao = { param($a)
          Set-TTItemPrivacidade $a -Desfazer:$a.Ativo
          if (-not $a.Ativo -and -not (Test-TTItemPrivacidade $a)) { throw 'uma parte nao ficou como pedido (politica da empresa ou Intune?)' } } }
    }
  }
}

function Invoke-TTMelhorias {
  Write-TT 'Melhorias do Windows' titulo
  Write-TTEspera 'Lendo os ajustes...'
  $notas = @('Escolher um item ja aplicado desfaz; a opcao R desfaz todos. Em amarelo: tem efeito colateral, leia o detalhe antes.'
    'Copilot, propaganda e telemetria ficam na opcao C; programas que abrem com o Windows, na opcao P.')
  if ((Get-TTRaizUsuario) -ne 'HKCU:') { $notas += "Os ajustes de usuario vao para quem esta logado na tela, nao para $env:USERNAME." }
  $sel = @(Read-TTEscolha @(Get-TTItensMelhorias) $notas)
  if (Invoke-TTItens $sel 'Melhorias' 'aplicar', 'desfazer' -Ponto -Efeito 'Tudo tem volta: escolha o item de novo, ou use a opcao R.') { Write-TT 'Para valer tudo: sair e entrar no Windows, ou reiniciar.' dim }
}

# Parte da opcao R
function Undo-TTMelhorias {
  $sel = @(Get-TTItensMelhorias | Where-Object { Test-TTItemDesfazer $_ })
  if (-not $sel) { return }
  Write-TT "Melhorias do Windows aplicadas: $($sel.Nome -join ', ')." dim
  if (-not (Read-TTSimNao -Sim Desfazer -Nao 'Pular esta parte' "Desfazer tambem as melhorias do Windows ($($sel.Count))?" cuidado 'Voltam ao padrao do Windows. Para aplicar de novo, use a opcao M.')) { return }
  foreach ($i in $sel) { try { Set-TTItemPrivacidade $i -Desfazer } catch { Write-TT "$($i.Nome): $($_.Exception.Message)" erro } }
  Write-TT 'Melhorias desfeitas. Para valer tudo: sair e entrar no Windows, ou reiniciar.' ok
}

function New-TTRelatorioBateria {
  $dest = Join-Path ([Environment]::GetFolderPath('Desktop')) ("bateria-{0}.html" -f $env:COMPUTERNAME)
  powercfg /batteryreport /output "$dest" | Out-Null
  if (Test-Path $dest) { Write-TT "Relatorio de bateria salvo em: $dest" ok; Start-Process $dest } else { Write-TT 'Nao foi possivel gerar o relatorio (equipamento sem bateria?).' aviso }
}

function Invoke-TTRecomendado {
  $dell = $script:TT_Maq.Marca -eq 'Dell' -and $script:TT_Maq.BiosWmi
  Write-TT 'Vai aplicar' titulo
  Write-TTValor 'Perfil de desempenho' 'voce escolhe a seguir, vendo o atual'
  Write-TTMuda 'Hibernacao' $(if (Get-TTHiberfil) { 'ligada' } else { 'desligada' }) 'desligada'
  if ($dell) {
    Write-TTMuda 'Ligar ao abrir a tampa' (Get-TTBiosValor 'PowerOnLidOpen') 'Disabled'
    Write-TTMuda 'Modo de carga da bateria' (Get-TTBiosValor 'PrimaryBattChargeCfg') 'Adaptive'
  }
  if (-not (Read-TTSimNao -Sim Aplicar 'Aplicar o recomendado?' cuidado 'A opcao R volta aos padroes. O que muda na BIOS vale depois de reiniciar.')) { Write-TT 'Cancelado. Nada foi alterado.' dim; return }
  if (-not @(Set-TTPerfilDesempenho)[-1]) { return }
  if ($dell) {
    [void](Set-TTBios 'PowerOnLidOpen' 'Disabled')
    if ($null -ne (Get-TTBiosValor 'PrimaryBattChargeCfg')) { [void](Set-TTBios 'PrimaryBattChargeCfg' 'Adaptive') }
  }
  Switch-TTHibernacao $false
  Show-TTEstado
}

function Restore-TTPadroes {
  $dell = $script:TT_Maq.Marca -eq 'Dell' -and $script:TT_Maq.BiosWmi
  $lenovo = $script:TT_Maq.Marca -eq 'Lenovo' -and $script:TT_Maq.BiosWmi -and $null -ne (Get-TTBiosValor $TT_Termico.Lenovo[0])
  Show-TTEnergia
  Write-TT 'Vai restaurar' titulo
  Write-TTValor 'Planos de energia' 'voltam ao padrao do Windows'
  Write-TTMuda 'Hibernacao' $(if (Get-TTHiberfil) { 'ligada' } else { 'desligada' }) 'ligada'
  if ($dell) {
    Write-TTMuda 'Perfil termico' (Get-TTBiosValor 'ThermalManagement') 'Optimized'
    Write-TTMuda 'Ligar ao abrir a tampa' (Get-TTBiosValor 'PowerOnLidOpen') 'Enabled'
    Write-TTMuda 'Modo de carga da bateria' (Get-TTBiosValor 'PrimaryBattChargeCfg') 'Adaptive'
  }
  # O padrao da luz vem da propria BIOS: muda por modelo
  $luz = @(if ($dell) { foreach ($l in $TT_LuzTeclado.Values) { if ($p = (Get-TTDellAtributo $l[0]).DefaultValue) { , @($l[0], $l[1], $p) } } })
  foreach ($l in $luz) { Write-TTMuda $l[1] (Get-TTBiosValor $l[0]) $l[2] }
  if ($lenovo) { Write-TTMuda 'Perfil termico na tomada' (Get-TTBiosValor $TT_Termico.Lenovo[0]) $TT_Termico.Lenovo[1] }
  if (-not (Read-TTSimNao -Sim Restaurar 'Restaurar os padroes?' perigo 'Volta ao padrao de fabrica, nao ao que estava antes. Planos de energia personalizados se perdem.')) { Write-TT 'Cancelado. Nada foi alterado.' dim; return }
  if ($dell) {
    [void](Set-TTBios 'ThermalManagement' 'Optimized'); [void](Set-TTBios 'PowerOnLidOpen' 'Enabled')
    if ($null -ne (Get-TTBiosValor 'PrimaryBattChargeCfg')) { [void](Set-TTBios 'PrimaryBattChargeCfg' 'Adaptive') }
  }
  foreach ($l in $luz) { [void](Set-TTBios $l[0] $l[2]) }
  if ($lenovo) { [void](Set-TTBios $TT_Termico.Lenovo[0] $TT_Termico.Lenovo[1]) }
  $z = [Guid]::Empty
  [void][TT.Power]::PowerSetUserConfiguredACPowerMode([ref]$z)
  [void][TT.Power]::PowerSetUserConfiguredDCPowerMode([ref]$z)
  powercfg /restoredefaultschemes
  Switch-TTHibernacao $true
  # Privacidade e IA: pergunta separada, porque quem restaura energia nem sempre quer a propaganda de volta
  $priv = @(Get-TTItensPrivacidade | Where-Object { Test-TTItemDesfazer $_ })
  if ($priv.Count -and (Read-TTSimNao -Sim Desfazer -Nao 'Pular esta parte' ("Desfazer tambem Privacidade e IA ({0})?" -f (($priv.Nome) -join ', ')) cuidado 'Copilot, propaganda e telemetria voltam ao padrao do Windows. Para aplicar de novo, use a opcao C.')) {
    foreach ($it in $priv) { Set-TTItemPrivacidade $it -Desfazer }
    Write-TT 'Privacidade e IA de volta ao padrao do Windows (o app Copilot volta so pela Microsoft Store).' ok
  }
  Undo-TTMelhorias
  Write-TT 'Padroes restaurados.' ok
}

# ---------- BIOS: submenus ----------
# Lenovo: perfil termico + qualquer opcao que a BIOS exponha (os nomes variam por modelo).
function Show-TTMenuBiosLenovo {
  do {
    Clear-TTTela; Show-TTCabecalho
    Write-TT 'BIOS Lenovo' titulo
    $tn = $TT_Termico.Lenovo[0]; $tv = Get-TTBiosValor $tn
    if ($script:TT_Janela) {
      $ops = @(@{ Id = 2; Nome = 'Ver ou alterar outra opcao' })
      if ($null -ne $tv) { $ops = @(@{ Id = 1; Nome = 'Perfil termico na tomada'; Estado = $tv; Cor = 'ciano' }) + $ops }
      $op = Read-TTUma '' $ops 'Voltar'
    } else {
      Write-TTSeg '   1  ' $(if ($null -eq $tv) { 'dim' } else { 'destaque' }) -SemQuebra; Write-TTSeg ('Perfil termico na tomada'.PadRight(30)) texto -SemQuebra
      Write-TTSeg $(if ($null -eq $tv) { 'nao existe neste modelo' } else { $tv }) $(if ($null -eq $tv) { 'dim' } else { 'ciano' })
      Write-TTSeg '   2  ' destaque -SemQuebra; Write-TTSeg 'Ver ou alterar outra opcao' texto
      Write-TTSeg '   0  ' destaque -SemQuebra; Write-TTSeg 'Voltar' texto
      if ($script:TT_PrecisaReiniciar) { Write-TT 'Reinicie o computador para concluir as mudancas.' aviso }
      Write-TTSeg ''
      $op = Read-TT 'Opcao'
    }
    switch ($op) {
      '1' {
        if ($null -eq $tv) { break }
        $v = Read-TTPerfilTermico
        if ($v) { [void](Set-TTBios $tn $v) } else { Write-TT 'Nada alterado.' dim }
        Wait-TT
      }
      '2' { Edit-TTLenovoOpcao; Wait-TT }
    }
  } while ($op -ne '0')
}
# BitLocker protegendo o disco do Windows agora? (ProtectionStatus: 0 = desligado ou suspenso, 1 = protegendo)
function Test-TTBitLocker {
  (Get-CimInstance -Namespace root/cimv2/Security/MicrosoftVolumeEncryption -ClassName Win32_EncryptableVolume -Filter "DriveLetter='$env:SystemDrive'" -ErrorAction SilentlyContinue).ProtectionStatus -eq 1
}
function Edit-TTLenovoOpcao {
  if ($script:TT_Janela) {
    $lista = @(Get-TTLenovoConfig | Sort-Object Nome)
    $n = Read-TTUma 'Procurar pelo nome (ex.: Thermal, Wake, Boot)' @(for ($i = 0; $i -lt $lista.Count; $i++) { @{ Id = $i + 1; Nome = $lista[$i].Nome; Estado = $lista[$i].Valor; Cor = 'ciano' } }) -Busca -Literal
    if ($n -eq '0') { return }
  } else {
    $filtro = Read-TT 'Parte do nome (ex.: Thermal, Wake, Boot; Enter = todas)'
    $lista = @(Get-TTLenovoConfig | Where-Object { -not $filtro -or $_.Nome -like "*$filtro*" } | Sort-Object Nome)
    if ($lista.Count -eq 0) { Write-TT 'Nenhuma opcao encontrada.' aviso; return }
    for ($i = 0; $i -lt $lista.Count; $i++) {
      Write-TTSeg ("   {0,3}  " -f ($i + 1)) destaque -SemQuebra; Write-TTSeg ("{0,-40}" -f $lista[$i].Nome) texto -SemQuebra; Write-TTSeg $lista[$i].Valor ciano
    }
    $n = Read-TT 'Numero da opcao para alterar (Enter = so ver)'
    if (-not $n) { return }
    if ($n -notmatch '^\d{1,9}$' -or [int]$n -lt 1 -or [int]$n -gt $lista.Count) { Write-TT 'Numero invalido.' aviso; return }
  }
  $c = $lista[[int]$n - 1]
  $v = Read-TTOpcaoBios $c.Nome @{} $c.Valor
  if (-not $v -or $v -eq $c.Valor) { Write-TT 'Nada alterado.' dim; return }
  $bl = Test-TTBitLocker
  if ($bl) {
    Write-TT 'O BitLocker esta ligado: mudar boot, Secure Boot ou TPM pode fazer o Windows pedir a chave de recuperacao ao ligar.' aviso
    Write-TT "Tenha a chave em maos ou suspenda o BitLocker antes, por um reinicio: manage-bde -protectors -disable $env:SystemDrive -RebootCount 1" aviso
  }
  $boot = $bl -or $c.Nome -match 'Boot|TPM|Security ?Chip|SATA|RAID|VMD|UEFI|CSM'   # os nomes variam por modelo
  if (Read-TTSimNao -Sim Mudar "Mudar $($c.Nome) de $($c.Valor) para $($v)?" $(if ($boot) { 'perigo' } else { 'cuidado' }) $(if ($boot) { 'Ao reiniciar, o Windows pode pedir a chave do BitLocker ou nao abrir. Tenha a chave em maos.' } else { 'Vale depois de reiniciar. Para desfazer, volte aqui e escolha o valor anterior.' })) { [void](Set-TTBios $c.Nome $v) }
}

# Dell
function Show-TTMenuBios {
  $m = $script:TT_Maq
  if (-not $m.BiosWmi) {
    if ($m.Marca -in 'Dell','Lenovo') { Write-TT 'Interface WMI da BIOS indisponivel neste equipamento.' aviso }
    else { Write-TT "Ajustes de BIOS ainda nao suportados para $($m.Fabricante)." aviso }
    if (-not $script:TT_Janela) { Wait-TT }   # o item B volta direto ao menu (Volta = $true): sem isso a mensagem some antes de ser lida
    return
  }
  if ($m.Marca -eq 'Lenovo') { Show-TTMenuBiosLenovo; return }
  do {
    Clear-TTTela; Show-TTCabecalho
    Write-TT 'BIOS Dell' titulo
    $termico = Get-TTBiosValor 'ThermalManagement'
    $tampa   = Get-TTBiosValor 'PowerOnLidOpen'
    $carga   = Get-TTBiosValor 'PrimaryBattChargeCfg'
    if ($carga -eq 'Custom') { $carga = "Custom ($(Get-TTBiosValor 'CustomChargeStart')% a $(Get-TTBiosValor 'CustomChargeStop')%)" }
    $turbo   = Get-TTBiosValor 'TurboMode'
    $shift   = Get-TTBiosValor 'SpeedShift'
    $religar = ($turbo -eq 'Disabled') -or ($shift -eq 'Disabled')
    $ops = New-Object Collections.Generic.List[object]   # na janela, as linhas com numero viram a lista de escolha
    $linha = {
      param($t, $txt, $v, $cor = 'ciano')
      if ($script:TT_Janela -and $t -ne ' ') { if ($null -ne $v) { $ops.Add(@{ Id = $t; Nome = $txt; Estado = "$v"; Cor = $cor }) }; return }
      Write-TTSeg ("   {0}  " -f $t) $(if ($t -eq ' ') { 'dim' } else { 'destaque' }) -SemQuebra
      Write-TTSeg $txt.PadRight(30) texto -SemQuebra
      Write-TTSeg $(if ($null -eq $v) { 'nao existe neste modelo' } else { "$v" }) $(if ($null -eq $v) { 'dim' } else { $cor })
    }
    & $linha '1' 'Perfil termico' $termico
    & $linha '2' 'Ligar ao abrir a tampa' $tampa
    & $linha '3' 'Modo de carga da bateria' $carga
    foreach ($k in $TT_LuzTeclado.Keys) { & $linha $k $TT_LuzTeclado[$k][1] (Get-TTBiosValor $TT_LuzTeclado[$k][0]) }
    & $linha ' ' 'Turbo Boost' $turbo $(if ($turbo -eq 'Disabled') { 'aviso' } else { 'ok' })
    & $linha ' ' 'Speed Shift' $shift $(if ($shift -eq 'Disabled') { 'aviso' } else { 'ok' })
    if ($religar) { & $linha '7' 'Religar Turbo e Speed Shift' 'recomendado' aviso }
    if ($script:TT_Janela) { $op = Read-TTUma '' $ops 'Voltar' }
    else {
      Write-TTSeg '   0  ' destaque -SemQuebra; Write-TTSeg 'Voltar' texto
      if ($script:TT_PrecisaReiniciar) { Write-TT 'Reinicie o computador para concluir as mudancas.' aviso }
      Write-TTSeg ''
      $op = Read-TT 'Opcao'
    }
    switch ($op) {
      '1' {
        $v = Read-TTPerfilTermico
        if ($v) { [void](Set-TTBios 'ThermalManagement' $v) } else { Write-TT 'Nada alterado.' dim }
        Wait-TT
      }
      '2' {
        if ($null -eq $tampa) { break }
        $novo = if ($tampa -eq 'Enabled') { 'Disabled' } else { 'Enabled' }
        if (Read-TTSimNao -Sim Mudar "Mudar de $tampa para ${novo}?" cuidado 'Vale depois de reiniciar. Para desfazer, volte aqui.') { [void](Set-TTBios 'PowerOnLidOpen' $novo) }   # ${}: "$novo?" seria a variavel "novo?"
        Wait-TT
      }
      '3' { Set-TTCargaBateria; Wait-TT }
      { $_ -in $TT_LuzTeclado.Keys } {
        $n, $t = $TT_LuzTeclado[$_]
        $v = Read-TTOpcaoBios $n $TT_DescLuz (Get-TTBiosValor $n) $t
        if ($v) { [void](Set-TTBios $n $v) } else { Write-TT 'Nada alterado.' dim }
        Wait-TT
      }
      '7' {
        if (-not $religar) { break }
        if ($turbo -eq 'Disabled') { [void](Set-TTBios 'TurboMode' 'Enabled') }
        if ($shift -eq 'Disabled') { [void](Set-TTBios 'SpeedShift' 'Enabled') }
        Wait-TT
      }
    }
  } while ($op -ne '0')
}

# ---------- menu ----------

# ---------- chamados do dia a dia (impressao, SMB, rede, reparo, hora, dados) ----------
# Item: Nome, Detalhe, Grupo (titulo acima dele, quando muda), Padrao (entra com Enter), Risco (amarelo), Estado (texto),
# Ativo ($true/$false = alterna; $null = so executa), Acao { param($a) }, Perigo (frase: o que se perde; pede para segurar o botao)
# Exclui = 'grupo' (so um deste grupo por vez) ou '*' (so sozinho). Na janela, marcar um desmarca na hora os que nao combinam.
# NaoCom = nomes de outros itens que nao combinam com este (basta um dos dois dizer).
function Test-TTConflito($A, $B) { $A.Exclui -eq '*' -or $B.Exclui -eq '*' -or ($A.Exclui -eq 'grupo' -and $A.Grupo -eq $B.Grupo) -or $B.Nome -in $A.NaoCom -or $A.Nome -in $B.NaoCom }
function Get-TTConflito([array]$Sel) {
  for ($i = 0; $i -lt $Sel.Count; $i++) { for ($k = $i + 1; $k -lt $Sel.Count; $k++) {
    if (Test-TTConflito $Sel[$i] $Sel[$k]) { return "'$($Sel[$i].Nome)' nao combina com '$($Sel[$k].Nome)'" } } }
}
function Get-TTCorEstado($I) { if ($I.Estado -in 'incompleto', 'em parte') { 'aviso' } elseif ($I.Ativo) { 'ok' } else { 'dim' } }
function Read-TTEscolha([array]$Itens, [string[]]$Dica = 'Em amarelo: so quando precisar. Escolher um item ja ligado desliga.', [string]$Botao = 'Prosseguir') {
  $tem = [bool]($Itens | Where-Object Padrao)
  if ($script:TT_Janela) {
    if ($Dica -like 'Em amarelo*' -and -not ($Itens | Where-Object { $_.Risco -or $_.Ativo })) { $Dica = '' }
    $n = 0
    $esc = Read-TTMarcados @($Itens | ForEach-Object { $n++; @{ Id = $n; Nome = $_.Nome; Detalhe = $_.Detalhe; Grupo = $_.Grupo; Estado = $_.Estado; Cor = Get-TTCorEstado $_; Marcado = $_.Padrao; Risco = $_.Risco; Perigo = $_.Perigo
        Fora = @(for ($k = 0; $k -lt $Itens.Count; $k++) { if ($k -ne $n - 1 -and (Test-TTConflito $_ $Itens[$k])) { "$($k + 1)" } }) } }) $Botao $Dica
    if ($esc -eq '0') { return }
    $sel = @($esc -split ',' | ForEach-Object { $Itens[[int]$_ - 1] })
    if ($x = Get-TTConflito $sel) { Write-TT "$x. Nada foi alterado." aviso; return }   # a lista ja impede; isto e so garantia
    return $sel
  }
  $grupo = ''
  for ($i = 0; $i -lt $Itens.Count; $i++) {
    $a = $Itens[$i]
    if ($a.Grupo -and $a.Grupo -ne $grupo) { $grupo = $a.Grupo; Write-TTSeg ''; Write-TTSeg "  $grupo" azul }
    Write-TTSeg ("   {0,2}  " -f ($i + 1)) destaque -SemQuebra
    Write-TTSeg $(if ($a.Padrao) { '* ' } else { '  ' }) ok -SemQuebra
    Write-TTSeg ("{0,-40}" -f $a.Nome) $(if ($a.Risco) { 'aviso' } else { 'texto' }) -SemQuebra
    if ($a.Estado) { Write-TTSeg ("{0,-13}" -f $a.Estado) (Get-TTCorEstado $a) -SemQuebra }
    Write-TTSeg $a.Detalhe dim
  }
  Write-TTSeg ''
  if ($tem) { Write-TTSeg '  * = recomendado (entra com Enter)' dim }
  foreach ($d in $Dica) { Write-TTSeg "  $d" dim }
  do {
    $esc = Read-TT "Numeros separados por virgula, $(if ($tem) { 'Enter = recomendados, ' })0 = cancelar"
    if ($esc -eq '0') { return }
    if (-not $esc) { return @($Itens | Where-Object Padrao) }
    $sel = @()
    foreach ($p in ($esc -split '[,;\s]+' | Where-Object { $_ } | Select-Object -Unique)) {
      if ($p -match '^\d{1,9}$' -and [int]$p -ge 1 -and [int]$p -le $Itens.Count) { $sel += $Itens[[int]$p - 1] }
      else { Write-TT "Opcao '$p' invalida. Nada foi alterado." aviso; return }
    }
    $x = Get-TTConflito $sel
    if ($x) { Write-TT "$x. Escolha de novo." aviso }
  } while ($x)
  $sel
}
# Metadados permitidos para a nota interna. Sem saida livre, respostas ou mensagens de excecao.
function Add-TTEventoAtendimento($Nome,$Estado,$Cor,$Detalhe) {
  if ($TT_Interface -eq 'nova' -and $script:TT_Janela.EmAtendimento) {
    $script:TT_Janela.Fila.Enqueue(@{ T='atividade'; Nome=ConvertTo-TTAcento $Nome; Estado=ConvertTo-TTAcento $Estado; Cor=$Cor; Detalhe=ConvertTo-TTAcento $Detalhe })
  }
}
# Mostra o que vai fazer, confirma e executa cada item (um erro num item nao impede os outros).
function Invoke-TTItens([array]$Sel, [string]$Area, [string[]]$Verbos = @('ligar', 'desligar'), [switch]$Ponto, [string]$Efeito) {
  if (-not $Sel) { Write-TT 'Nada selecionado. Nada foi alterado.' dim; return $false }
  Write-TT 'Vai fazer' titulo
  foreach ($a in $Sel) { Write-TTValor $(if ($null -eq $a.Ativo) { 'executar' } else { $Verbos[[int]$a.Ativo] }) $a.Nome $(if ($a.Risco) { 'aviso' } else { 'texto' }) }
  $pg = @($Sel | ForEach-Object Perigo | Where-Object { $_ } | Select-Object -Unique); if ($pg) { $Efeito = (@($pg) + $Efeito | Where-Object { $_ }) -join ' ' }
  if (-not (Read-TTSimNao -Sim Executar ("Confirmar {0} item(ns)?" -f $Sel.Count) $(if ($pg) { 'perigo' } else { 'cuidado' }) $Efeito)) { Write-TT 'Cancelado. Nada foi alterado.' dim; return $false }
  if ($Ponto) { New-TTPontoRestauracao }
  foreach ($a in $Sel) {
    Write-TT $a.Nome titulo
    try {
      if ($script:TT_Janela) { & $a.Acao $a | Out-String -Stream | Where-Object { $_.Trim() } | ForEach-Object { Write-TT $_.Trim() dim } }
      else { & $a.Acao $a | Out-Host }   # Out-Host: sem ele a saida dos comandos sumiria no retorno desta funcao
      $r = 'feito'; Write-TT 'Feito.' ok
    }
    catch {
      if ($_.Exception.Message -like 'cancelado*') { $r = 'cancelado'; Write-TT 'Cancelado. Este item nao foi alterado.' dim } else { $r = "falhou: $($_.Exception.Message.Trim())"; Write-TT $r erro }
    }
    if ($script:TT_Janela.EmAtendimento -and $Area -in 'Aplicativos','Melhorias','Impressao','Rede','Reparo') {
      $verbo = if ($null -eq $a.Ativo) { 'executar' } else { $Verbos[[int]$a.Ativo] }
      $statusAt = switch ($r) { 'feito' { 'Executado','ok' } 'cancelado' { 'Cancelado','dim' } default { 'Falhou','erro' } }
      Add-TTEventoAtendimento $a.Nome $statusAt[0] $statusAt[1] "$Area - $verbo"
    }
    Add-TTLog ("{0:yyyy-MM-dd HH:mm:ss}  {1}: {2} -> {3}" -f (Get-Date), $Area, $a.Nome, $r)
  }
  $true
}
# Item de registro que liga/desliga (reaproveita Test/Set-TTItemPrivacidade); desfazer apaga os valores = padrao do Windows.
function New-TTItemReg([string]$Nome, [string]$Detalhe, [array]$Reg) {
  $it = [pscustomobject]@{ Nome = $Nome; Detalhe = $Detalhe; Reg = $Reg; Appx = @(); Win32 = @(); Padrao = $false; Risco = $true; Ativo = $false; Estado = 'padrao'
    Acao = { param($a) Set-TTItemPrivacidade $a -Desfazer:$a.Ativo } }
  if (Test-TTItemPrivacidade $it) { $it.Ativo = $true; $it.Estado = 'liberado' } elseif (@(Get-TTPartesItem $it) -contains $true) { $it.Estado = 'em parte' }
  $it
}

# Roda em outro PowerShell, escondido e com prazo. Ao vencer, encerra esse processo: o que ficou preso no Windows nao segura o
# TecnoTools, nem na hora de fechar (numa thread daqui, o programa so sairia quando o comando terminasse).
function Invoke-TTComPrazo([scriptblock]$Acao, [string]$Arg, [int]$Prazo) {
  $cod = "`$ErrorActionPreference = 'Stop'; `$ProgressPreference = 'SilentlyContinue'; [Console]::OutputEncoding = New-Object Text.UTF8Encoding `$false
    try { `$r = & { $Acao } '$([Management.Automation.Language.CodeGeneration]::EscapeSingleQuotedStringContent($Arg))'; [Console]::Write(`"ok:`$r`") } catch { [Console]::Write(`"erro:`$(`$_.Exception.Message)`") }"
  $i = New-Object Diagnostics.ProcessStartInfo "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe", "-NoProfile -NonInteractive -EncodedCommand $([Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($cod)))"
  $i.UseShellExecute = $false; $i.CreateNoWindow = $true; $i.RedirectStandardOutput = $true; $i.StandardOutputEncoding = [Text.Encoding]::UTF8
  $i.EnvironmentVariables.Remove('PSModulePath')   # aberto do PowerShell 7, o 5.1 herdaria os modulos dele e nao acharia os proprios
  $p = [Diagnostics.Process]::Start($i)
  try {
    $le = $p.StandardOutput.ReadToEndAsync()
    if (-not $p.WaitForExit($Prazo * 1000)) { $p.Kill(); throw "sem resposta em $Prazo s" }
    $r = "$($le.Result)"
  } finally { $p.Dispose() }
  if ($r -like 'ok:*') { $r.Substring(3) } else { throw ($r -replace '^erro:', '' -replace '\s+', ' ').Trim() }
}
# Impressora que so gera arquivo (PDF, OneNote, XPS, fax). A pagina de teste nela abre um "Salvar como" na sessao dos servicos,
# onde ninguem ve, e o Windows fica esperando para sempre.
function Test-TTImpressoraVirtual($Imp) {
  "$($Imp.PortName)" -match '^(PORTPROMPT:|FILE:|NUL:?|XPSPort:|SHRFAX:)$' -or
  "$($Imp.DriverName)" -match 'OneNote|Print to PDF|XPS Document Writer|Shared Fax|Adobe PDF|PDFCreator|CutePDF|doPDF|PDF24|Bullzip|Foxit.*PDF'
}
# Reinicia o spooler e prova: o processo tem de ser outro. Com -Limpar, apaga a fila enquanto ele esta parado.
function Restart-TTSpooler([string]$Limpar) {
  $le = { Get-CimInstance Win32_Service -Filter "Name='Spooler'" }
  $s = & $le; $antes = $s.ProcessId
  if ($s.StartMode -eq 'Disabled') { throw 'o spooler foi desativado neste computador: use "Iniciar o spooler"' }   # parar agora seria ficar sem ele
  Stop-Service Spooler -Force -ErrorAction Stop
  try {
    if ($Limpar) {
      $f = @(Get-ChildItem -LiteralPath $Limpar -File -Force -ErrorAction SilentlyContinue)
      $f | Remove-Item -Force -ErrorAction SilentlyContinue
      $ficou = @($f | Where-Object { Test-Path -LiteralPath $_.FullName }).Count
      Write-TT $(if ($f.Count) { "Fila: $($f.Count - $ficou) arquivo(s) apagado(s)." } else { 'Fila: ja estava vazia.' }) ok
      if ($ficou) { Write-TT "$ficou arquivo(s) da fila nao puderam ser apagados." aviso }
    }
  } finally { Start-Service Spooler -ErrorAction Stop }
  $d = & $le
  if ($d.State -ne 'Running' -or -not $d.ProcessId -or $d.ProcessId -eq $antes) { throw 'o spooler nao reiniciou' }
  Write-TT ("Spooler {0} {1:HH:mm:ss} (processo {2}novo {3})." -f $(if ($antes) { 'reiniciado:' } else { 'estava parado e foi ligado:' }), (Get-Date), $(if ($antes) { "antigo $antes, " }), $d.ProcessId) ok
}
function Start-TTSpooler {
  $le = { Get-CimInstance Win32_Service -Filter "Name='Spooler'" }
  $s = & $le
  if ($s.State -eq 'Running') { Write-TT "O spooler ja estava ligado (processo $($s.ProcessId)). Nada mudou." ok; return }
  if ($s.StartMode -eq 'Disabled') {
    if (-not (Read-TTSimNao -Sim Ativar 'O spooler foi desativado neste computador, talvez de proposito. Ativar e deixar ligando com o Windows?' cuidado 'A empresa pode ter desativado por seguranca: confirme antes.')) { throw 'cancelado pelo tecnico' }
    Set-Service Spooler -StartupType Automatic -ErrorAction Stop
  }
  Start-Service Spooler -ErrorAction Stop
  $s = & $le
  if ($s.State -ne 'Running') { throw 'o spooler nao ligou' }
  Write-TT ("Spooler ligado: {0:HH:mm:ss} (processo {1})." -f (Get-Date), $s.ProcessId) ok
}
function Stop-TTSpooler {
  $le = { Get-CimInstance Win32_Service -Filter "Name='Spooler'" }
  $s = & $le
  if ($s.State -eq 'Stopped') { Write-TT 'O spooler ja estava parado. Nada mudou.' ok }
  else {
    Stop-Service Spooler -Force -ErrorAction Stop
    if ((& $le).State -ne 'Stopped') { throw 'o spooler nao parou' }
    Write-TT ("Spooler parado: {0:HH:mm:ss} (processo {1} encerrado)." -f (Get-Date), $s.ProcessId) ok
  }
  Write-TT $(if ($s.StartMode -eq 'Auto') { 'Nada imprime ate usar "Iniciar o spooler" ou reiniciar o computador.' } else { 'Nada imprime ate usar "Iniciar o spooler".' }) aviso
}
# Envia a pagina de teste e acompanha na fila. Sair da fila sem erro so prova que o Windows entregou: se saiu no papel, quem
# diz e quem esta olhando a impressora.
function Invoke-TTPaginaTeste($Imp, [int]$Prazo = 45) {
  $fila = { @(Get-PrintJob -PrinterName $Imp.Name -ErrorAction SilentlyContinue) }
  $antes = @((& $fila).Id)
  Write-TT "Enviando para '$($Imp.Name)' (porta $($Imp.PortName))..." dim
  try {
    $r = Invoke-TTComPrazo { param($n)
      $w = Get-CimInstance Win32_Printer | Where-Object Name -eq $n
      if (-not $w) { throw 'a impressora nao foi encontrada' }
      (Invoke-CimMethod -InputObject $w -MethodName PrintTestPage).ReturnValue } $Imp.Name 60
  } catch { throw "a pagina nao foi enviada: $($_.Exception.GetBaseException().Message)" }
  if ("$r" -ne '0') { throw "o Windows recusou a pagina (codigo $r)" }
  $meus = @(& $fila | Where-Object { $_.Id -notin $antes } | ForEach-Object Id); $t = [Diagnostics.Stopwatch]::StartNew()
  if ($meus) { Write-TT 'Na fila. Esperando a impressora receber...' dim }
  while ($job = & $fila | Where-Object { $_.Id -in $meus } | Select-Object -First 1) {
    if ($t.Elapsed.TotalSeconds -ge $Prazo) {
      $st = "$($job.JobStatus) $((Get-Printer -Name $Imp.Name -ErrorAction SilentlyContinue).PrinterStatus)"
      $motivo = switch -Regex ($st) {
        'PaperOut' { 'sem papel'; break } 'PaperJam' { 'papel preso'; break } 'Offline|NotAvailable' { 'impressora desligada ou fora da rede'; break }
        'DoorOpen' { 'tampa aberta'; break } 'NoToner' { 'sem toner'; break } 'Paused' { 'impressora em pausa'; break }
        'UserIntervention' { 'a impressora pede atencao no painel dela'; break } 'Error|Blocked' { 'erro na impressora ou no driver'; break }
        default { 'a impressora nao respondeu' } }
      throw "a pagina continua na fila depois de $Prazo s: $motivo. Resolvendo, ela imprime sozinha; para desistir, limpe a fila"
    }
    Start-Sleep -Milliseconds 500
  }
  Write-TT 'O Windows entregou a pagina: ela saiu da fila sem erro.' ok
  if (-not (Read-TTSimNao -Sim Saiu -Nao 'Nao saiu' "A pagina de teste saiu no papel em '$($Imp.Name)'?")) {
    throw 'a pagina nao saiu no papel. Confira papel, toner e o painel, e se a porta aponta para a impressora certa'
  }
  Write-TT 'Saiu no papel, confirmado por quem esta no atendimento.' ok
}

function Invoke-TTImpressao {
  Write-TT 'Impressao' titulo
  $sp = Get-Service Spooler
  $pasta = "$env:SystemRoot\System32\spool\PRINTERS"
  $ini = (Get-CimInstance Win32_Service -Filter "Name='Spooler'" | Where-Object ProcessId | ForEach-Object { Get-CimInstance Win32_Process -Filter "ProcessId=$($_.ProcessId)" }).CreationDate
  Write-TTValor 'Spooler (servico)' $(if ($sp.Status -ne 'Running') { 'parado' } elseif ($ini) { 'ligado desde {0:dd/MM HH:mm:ss}' -f $ini } else { 'ligado' }) $(if ($sp.Status -eq 'Running') { 'ok' } else { 'erro' })
  Write-TTValor 'Arquivos presos na fila' @(Get-ChildItem -LiteralPath $pasta -File -Force -ErrorAction SilentlyContinue).Count
  $leLista = { Get-Printer -ErrorAction SilentlyContinue | Sort-Object Name }
  $mostra = { for ($i = 0; $i -lt $imp.Count; $i++) {
    $p = $imp[$i]; $jobs = @(Get-PrintJob -PrinterName $p.Name -ErrorAction SilentlyContinue).Count
    Write-TTSeg ("   {0,2}  " -f ($i + 1)) destaque -SemQuebra
    Write-TTSeg ("{0,-40}" -f $p.Name) texto -SemQuebra
    Write-TTSeg ("{0,-10}" -f $p.PrinterStatus) $(if ("$($p.PrinterStatus)" -eq 'Normal') { 'ok' } else { 'aviso' }) -SemQuebra
    Write-TTSeg ("{0} trabalho(s)  {1}" -f $jobs, $(if (Test-TTImpressoraVirtual $p) { 'so gera arquivo' } else { "porta $($p.PortName)" })) dim
  } }
  $imp = @(& $leLista); & $mostra
  if (-not $imp) { Write-TT $(if ($sp.Status -eq 'Running') { 'Nenhuma impressora instalada.' } else { 'Com o spooler parado, o Windows nao lista as impressoras.' }) aviso }
  $leImp = { param([switch]$SoPapel)
    if ($script:TT_Janela) {
      $n = Read-TTUma 'Qual impressora?' @(for ($i = 0; $i -lt $imp.Count; $i++) { if (-not $SoPapel -or -not (Test-TTImpressoraVirtual $imp[$i])) { @{ Id = $i + 1; Nome = $imp[$i].Name; Estado = $imp[$i].PortName } } }) -Literal
      if ($n -eq '0') { throw 'cancelado pelo tecnico' }
      return $imp[[int]$n - 1]
    }
    $n = Read-TT 'Numero da impressora (lista acima)'
    if ($n -match '^\d{1,9}$' -and [int]$n -ge 1 -and [int]$n -le $imp.Count) { $imp[[int]$n - 1] } else { throw 'numero de impressora invalido' }
  }
  Write-TT 'O que fazer' titulo
  $vale = if ($sp.Status -eq 'Running') { 'ligado' } else { 'parado' }
  $sel = Read-TTEscolha @(
    [pscustomobject]@{ Nome = 'Limpar fila e reiniciar o spooler'; Detalhe = 'apaga os trabalhos presos de todas as impressoras'; Padrao = -not ($script:TT_Janela -and $TT_Interface -eq 'nova'); Grupo = 'Spooler (uma opcao por vez)'; Exclui = 'grupo'; Acao = { Restart-TTSpooler $pasta } }
    [pscustomobject]@{ Nome = 'Reiniciar o spooler'; Detalhe = 'sem apagar a fila'; Grupo = 'Spooler (uma opcao por vez)'; Exclui = 'grupo'; Acao = { Restart-TTSpooler } }
    [pscustomobject]@{ Nome = 'Iniciar o spooler'; Detalhe = 'quando ele aparece parado'; Grupo = 'Spooler (uma opcao por vez)'; Exclui = 'grupo'; Acao = { Start-TTSpooler } }
    [pscustomobject]@{ Nome = 'Parar o spooler'; Detalhe = 'nada imprime enquanto estiver parado, por isso vai sozinho'; Estado = $vale; Grupo = 'Spooler (uma opcao por vez)'; Exclui = '*'; Risco = $true; Acao = { Stop-TTSpooler } }
    [pscustomobject]@{ Nome = 'Imprimir pagina de teste'; Detalhe = 'pergunta qual impressora e, no fim, se a pagina saiu'; Grupo = 'Impressora'
      Acao = { param($a)
        if (-not $imp) { $imp = @(& $leLista); & $mostra }   # o spooler pode ter sido ligado agora
        if (-not ($imp | Where-Object { -not (Test-TTImpressoraVirtual $_) })) { throw 'nenhuma impressora de papel instalada neste computador (PDF e OneNote so geram arquivo)' }
        $p = & $leImp -SoPapel
        if (Test-TTImpressoraVirtual $p) { throw "'$($p.Name)' so gera arquivo, sem papel: escolha uma impressora de verdade" }
        Invoke-TTPaginaTeste $p } }
    [pscustomobject]@{ Nome = 'Remover impressora'; Detalhe = 'pergunta qual; tira tambem a porta se nenhuma outra usar'; Risco = $true; Grupo = 'Impressora'; Perigo = 'A impressora so volta sendo instalada de novo. Voce ainda escolhe qual e confirma.'
      Acao = { param($a)
        if (-not $imp) { $imp = @(& $leLista); & $mostra }
        if (-not $imp) { throw 'nenhuma impressora instalada neste computador' }
        $p = & $leImp
        if (-not (Read-TTSimNao -Sim Remover "Remover '$($p.Name)'?" perigo "Para voltar, e preciso instalar de novo. Anote a porta: $($p.PortName)")) { throw 'cancelado pelo tecnico' }
        Remove-Printer -Name $p.Name -ErrorAction Stop
        if (-not (Get-Printer -ErrorAction SilentlyContinue | Where-Object PortName -eq $p.PortName)) { Remove-PrinterPort -Name $p.PortName -ErrorAction SilentlyContinue } } }
    # 0x0000011b / 0x00000709: protecoes de RPC de impressao (2021+). Afrouxa seguranca: so quando o erro aparecer.
    (New-TTItemReg 'Erro 0x0000011b / 0x00000709' 'impressora compartilhada; aplicar no PC que compartilha e no que imprime' @(
      @('HKLM:\SYSTEM\CurrentControlSet\Control\Print', 'RpcAuthnLevelPrivacyEnabled', 0),
      @('HKLM:\SOFTWARE\Policies\Microsoft\Windows NT\Printers\RPC', 'RpcUseNamedPipeProtocol', 1),
      @('HKLM:\SOFTWARE\Policies\Microsoft\Windows NT\Printers\RPC', 'RpcProtocols', 7)))
  )
  if (-not (Invoke-TTItens $sel 'Impressao' -Efeito $(if ($sel | Where-Object Nome -like 'Limpar fila*') { 'O que esta esperando na fila, de todas as impressoras, tera de ser impresso de novo.' }))) { return }
  if ($sel | Where-Object Reg) {
    try { Restart-TTSpooler } catch { Write-TT "A correcao so vale depois de reiniciar o spooler, e ele nao reiniciou: $($_.Exception.Message)" erro }
  }
}

# Assinatura exigida de fabrica: so do Windows 11 24H2 em diante, menos no Home; no Windows Server, so quando ele acessa os outros.
function Get-TTAssinaturaPadrao {
  $cv = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion'
  $sim = [int]$cv.CurrentBuildNumber -ge 26100 -and $cv.EditionID -notlike 'Core*'
  @{ Cliente = $sim; Servidor = ($sim -and $cv.InstallationType -eq 'Client') }
}
# Firewall para as pastas deste PC. Regra propria: a do Windows junta rede particular e publica, e abriria o PC no Wi-Fi do hotel.
# A descricao da regra guarda as redes que eram publicas, para desfazer.
$TT_RegraPastas = 'TecnoTools: pastas compartilhadas'
function Get-TTFirewallPastas {
  $redes = @(Get-NetConnectionProfile -ErrorAction SilentlyContinue | ForEach-Object { [pscustomobject]@{ Nome = $_.Name; Indice = $_.InterfaceIndex; Perfil = "$($_.NetworkCategory)" -replace '^Domain.*', 'Domain' } })
  $propria = @(Get-NetFirewallRule -Group $TT_RegraPastas -ErrorAction SilentlyContinue)
  # ActiveStore: o que vale de fato, ja somada a politica da empresa
  $regras = @($propria + @(Get-NetFirewallRule -PolicyStore ActiveStore -Name 'FPS-SMB-In-TCP', 'FPS-SMB-In-TCP-NoScope', 'FPS-SMB-In-TCP-V2' -ErrorAction SilentlyContinue) | Where-Object { "$($_.Enabled)" -eq 'True' })
  $vale = @($regras | ForEach-Object { "$($_.Profile)" -split ', ' })
  # Bloquear vence liberar. "Query User" e o programa que alguem negou na pergunta do Windows: nao cita porta, e pular poupa 0,1 s cada.
  # shortcut: so ve o bloqueio que cita a 445, nao uma faixa (440-450); ler as faixas se aparecer um caso.
  $nega = @(Get-NetFirewallRule -PolicyStore ActiveStore -Direction Inbound -Action Block -Enabled True -ErrorAction SilentlyContinue | Where-Object Name -notlike '*Query User*' |
    Where-Object { $q = $_ | Get-NetFirewallPortFilter; '445' -in $q.LocalPort -and $q.Protocol -ne 'UDP' })
  $abertos = @(); $politica = @(); $trava = @{}   # por tipo de rede; trava = por que uma regra deste PC nao abre
  foreach ($p in Get-NetFirewallProfile -PolicyStore ActiveStore -ErrorAction SilentlyContinue) {
    $entra = "$($p.DefaultInboundAction)" -eq 'Allow'   # entra tudo que nenhuma regra bloqueia
    $n = @($nega | Where-Object { $x = "$($_.Profile)" -split ', '; $p.Name -in $x -or 'Any' -in $x })[0]
    if ("$($p.Enabled)" -eq 'False') { $abertos += $p.Name }
    elseif ("$($p.AllowInboundRules)" -eq 'False') { $trava[$p.Name] = 'o firewall bloqueia toda conexao de entrada: desmarque isso na Seguranca do Windows ou na politica da empresa' }
    elseif ("$($p.AllowLocalFirewallRules)" -eq 'False' -and -not $entra) { $politica += $p.Name; $trava[$p.Name] = 'a politica da empresa manda o firewall ignorar as regras deste PC: libere por ela (GPO ou Intune)' }
    elseif ($n) { $trava[$p.Name] = "a regra '$($n.DisplayName)' do firewall bloqueia a porta 445 e vence qualquer liberacao: desative essa regra" }
    elseif ($entra) { $abertos += $p.Name }
  }
  [pscustomobject]@{ Redes = $redes; Propria = $propria; Politica = $politica; Trava = $trava
    Fechadas = @($redes | Where-Object { $_.Perfil -notin $abertos -and ($trava[$_.Perfil] -or ($_.Perfil -notin $vale -and 'Any' -notin $vale)) }) }
}
# O motivo, se nem a regra do TecnoTools abre nessas redes; nada, se abrir em pelo menos uma. A publica conta como particular, porque so abre depois de virar uma.
function Get-TTTravaFirewall($F, $Redes) {
  $t = @($Redes | ForEach-Object { $p = "$($_.Perfil)" -replace 'Public', 'Private'; "$($F.Trava.$p)" })
  if ('' -notin $t) { $t[0] }
}
function Enable-TTFirewallPastas($F) {
  if (-not $F.Redes) { throw 'nenhuma rede ligada: conecte o cabo ou o Wi-Fi primeiro' }
  if ($trava = Get-TTTravaFirewall $F $F.Fechadas) { throw $trava }   # antes de perguntar: nao mudar a rede a toa
  $muda = @($F.Fechadas | Where-Object { $_.Perfil -eq 'Public' -and -not (Get-TTTravaFirewall $F $_) } | Where-Object { Read-TTSimNao -Sim 'Rede confiavel' -Nao 'Manter publica' "Passar a rede '$($_.Nome)' de publica para particular? So se for a rede da empresa ou de casa" cuidado 'Os outros aparelhos desta rede passam a enxergar o computador. Nunca em hotel, aeroporto ou Wi-Fi aberto.' })
  $abre = @($F.Fechadas | Where-Object { $_.Perfil -ne 'Public' }) + $muda
  if (-not $abre) { throw 'cancelado: em rede publica as pastas continuam fechadas' }
  if ($trava = Get-TTTravaFirewall $F $abre) { throw $trava }
  if ((Get-Service LanmanServer).Status -ne 'Running') { Start-Service LanmanServer -ErrorAction Stop }
  $eram = @(@($F.Propria | Select-Object -First 1 | ForEach-Object { ($_.Description -split 'Eram publicas: ', 2)[1] -split '\|' }) + $muda.Nome | Where-Object { $_ } | Select-Object -Unique)
  if ($F.Propria) { Remove-NetFirewallRule -Group $TT_RegraPastas -ErrorAction Stop }
  $regra = @{ Group = $TT_RegraPastas; Direction = 'Inbound'; Action = 'Allow'; Protocol = 'TCP'; LocalPort = 445, 139; Description = "Criada pelo TecnoTools. Eram publicas: $($eram -join '|')"; ErrorAction = 'Stop' }
  [void](New-NetFirewallRule @regra -DisplayName "$TT_RegraPastas (rede particular)" -Profile Private -RemoteAddress LocalSubnet)
  [void](New-NetFirewallRule @regra -DisplayName "$TT_RegraPastas (dominio)" -Profile Domain)
  foreach ($r in $muda) { Set-NetConnectionProfile -InterfaceIndex $r.Indice -NetworkCategory Private -ErrorAction Stop }
  $rede = @($abre | Where-Object { -not (Get-TTTravaFirewall $F $_) })[0]   # com duas redes, o endereco da que abriu
  $ip = @(Get-NetIPAddress -InterfaceIndex $rede.Indice -AddressFamily IPv4 -ErrorAction SilentlyContinue)[0].IPAddress
  Write-TT "No outro PC, abra \\$env:COMPUTERNAME$(if ($ip) { " ou \\$ip" })" ok
}
function Disable-TTFirewallPastas($F) {
  $eram = @(($F.Propria[0].Description -split 'Eram publicas: ', 2)[1] -split '\|' | Where-Object { $_ })
  Remove-NetFirewallRule -Group $TT_RegraPastas -ErrorAction Stop
  foreach ($r in $F.Redes) { if ($r.Nome -in $eram -and $r.Perfil -eq 'Private') { Set-NetConnectionProfile -InterfaceIndex $r.Indice -NetworkCategory Public -ErrorAction Stop; Write-TT "A rede '$($r.Nome)' voltou a ser publica." dim } }
}
# A tela segue o chamado: quem abre a pasta de quem. Item ligado: marcar desliga.
function Invoke-TTSmb {
  Write-TT 'Compartilhamento de arquivos (SMB)' titulo
  Write-TTEspera 'Lendo os recursos do Windows (pode levar alguns segundos)...'
  $srv = Get-SmbServerConfiguration -ErrorAction SilentlyContinue
  $cli = Get-SmbClientConfiguration -ErrorAction SilentlyContinue
  $fw = Get-TTFirewallPastas
  $exige = Get-TTAssinaturaPadrao
  $desliga = 'ligado agora: marcar desliga'
  # SMBv1: lido uma vez e anotado a cada mudanca, porque ate reiniciar o Windows pode mostrar o estado antigo.
  # CIM e dism.exe em vez do modulo Dism: no PowerShell 7 ele da "Classe nao registrada". InstallState 1 = ativo, 2 = desativado.
  $smb1 = @{}; $mudou = @{}
  $nomes = 'SMB1Protocol-Client', 'SMB1Protocol-Server', 'SMB1Protocol-Deprecation'
  $lidos = @(Get-CimInstance Win32_OptionalFeature -Filter "Name='$($nomes -join "' OR Name='")'" -ErrorAction SilentlyContinue)   # uma consulta: tres levam 4 s a mais
  foreach ($f in $nomes) { $smb1[$f] = switch (($lidos | Where-Object Name -eq $f).InstallState) { 1 { $true } 2 { $false } default { $null } } }
  $dism = { param($Op, $Feat, $Tudo) Dism.exe /Online $Op $Tudo "/FeatureName:$Feat" /NoRestart /Quiet; if ($LASTEXITCODE -notin 0, 3010) { throw "DISM terminou com codigo $LASTEXITCODE" }; $mudou.Smb1 = $script:TT_PrecisaReiniciar = $true }
  $rec = { param($Feat, $Nome, $Detalhe, $Grupo)
    [pscustomobject]@{ Nome = $Nome; Detalhe = $(if ($smb1[$Feat]) { $desliga } else { $Detalhe }); Grupo = $Grupo; Feat = $Feat; Risco = $true; Ativo = [bool]$smb1[$Feat]; NaoCom = @()
      Estado = $(if ($null -eq $smb1[$Feat]) { 'indisponivel' } elseif ($smb1[$Feat]) { 'ligado' } else { 'desligado' })
      Acao = { param($a)
        if ($a.Estado -eq 'indisponivel') { throw 'esta versao do Windows nao tem o SMBv1' }
        if ($a.Ativo) {
          if (-not $smb1[$a.Feat]) { return }   # ja saiu junto com o ultimo
          & $dism '/Disable-Feature' $a.Feat; $smb1[$a.Feat] = $false
          # sem cliente nem servidor nao sobra nada para usar: tira o SMBv1 inteiro
          if (-not ($smb1['SMB1Protocol-Client'] -or $smb1['SMB1Protocol-Server'])) { & $dism '/Disable-Feature' 'SMB1Protocol'; foreach ($f in @($smb1.Keys)) { $smb1[$f] = $false } }
          return
        }
        if ($a.Feat -like '*Deprecation' -and -not ($smb1['SMB1Protocol-Client'] -or $smb1['SMB1Protocol-Server'])) { throw 'sem o SMBv1 ligado, nao tem o que remover: marque junto com um dos itens de aparelho antigo' }
        & $dism '/Enable-Feature' $a.Feat '/All'; $smb1[$a.Feat] = $true
        # /All liga o SMB1Protocol e com ele os tres filhos: desliga de novo os que nao foram escolhidos
        foreach ($f in @($smb1.Keys)) { if (-not $smb1[$f]) { & $dism '/Disable-Feature' $f } } } }
  }
  $ass = { param($Lado, $Cfg, $Nome, $Detalhe, $Grupo)
    $solta = [bool]($Cfg -and -not $Cfg.RequireSecuritySignature)
    if ($solta -and -not $exige[$Lado]) { return }   # este Windows ja nao exige: nada a dispensar
    [pscustomobject]@{ Nome = $Nome; Detalhe = $(if ($solta) { 'dispensada agora: marcar volta a exigir' } else { $Detalhe }); Grupo = $Grupo; Lado = $Lado; Risco = $true; Ativo = $solta
      Estado = $(if ($solta) { 'ligado' } elseif ($Cfg) { 'desligado' } else { 'nao lido' })
      Acao = { param($a) if ($a.Lado -eq 'Cliente') { Set-SmbClientConfiguration -RequireSecuritySignature $a.Ativo -Force -ErrorAction Stop } else { Set-SmbServerConfiguration -RequireSecuritySignature $a.Ativo -Force -ErrorAction Stop } } }
  }
  $abre = 'Este PC abre pasta de outro aparelho'; $serve = 'Outro aparelho abre pasta deste PC'
  $c1 = & $rec 'SMB1Protocol-Client' 'Aparelho antigo (SMBv1 cliente)' 'NAS ou PC antigo que so fala SMBv1' $abre
  $s1 = & $rec 'SMB1Protocol-Server' 'Aparelho antigo (SMBv1 servidor)' 'scanner ou PC antigo que usa pasta compartilhada neste PC' $serve
  if ($s1.Ativo -and $srv.EnableSMB1Protocol -is [bool] -and -not $srv.EnableSMB1Protocol -and -not $script:TT_PrecisaReiniciar) { $s1.Estado = 'incompleto'; $s1.Detalhe = 'instalado, mas desligado no servidor (EnableSMB1Protocol), entao nao atende: marcar remove' }
  $rem = & $rec 'SMB1Protocol-Deprecation' 'Remocao automatica do SMBv1' 'o Windows tira o SMBv1 depois de 15 dias sem uso; marque junto com o SMBv1' 'Seguranca'
  $rem.Risco = $false
  if (-not $rem.Ativo) { $rem.NaoCom = @(@($c1, $s1) | Where-Object Ativo | ForEach-Object Nome) }   # ligar a remocao enquanto desliga o SMBv1
  # Convidado nao funciona com assinatura exigida (documentacao da Microsoft): os dois andam juntos, na ida e na volta
  $conv = New-TTItemReg 'Pasta sem senha (convidado)' 'NAS ou PC que abre sem pedir usuario; tambem dispensa a assinatura' @(
    @('HKLM:\SOFTWARE\Policies\Microsoft\Windows\LanmanWorkstation', 'AllowInsecureGuestAuth', 1),
    @('HKLM:\SYSTEM\CurrentControlSet\Services\LanmanWorkstation\Parameters', 'AllowInsecureGuestAuth', 1))
  $meio = $conv.Ativo -and $cli.RequireSecuritySignature
  if ($meio) { $conv.Ativo = $false; $conv.Detalhe = 'liberado, mas a assinatura ainda bloqueia: marque para completar' }
  elseif ($conv.Ativo) { $conv.Detalhe = "$desliga$(if ($exige.Cliente) { ' e volta a exigir assinatura' })" }
  # Windows 10 e 11 antes do 24H2 ja trazem o convidado liberado, sem nada gravado no registro
  $conv.Estado = $(if ($meio) { 'incompleto' } elseif ($conv.Ativo) { 'ligado' } elseif ($cli.EnableInsecureGuestLogons -and -not $cli.RequireSecuritySignature) { 'ja liberado' } else { 'desligado' })
  $conv.Acao = { param($a)
    if (-not $a.Ativo -or $exige.Cliente) { Set-SmbClientConfiguration -RequireSecuritySignature $a.Ativo -Force -ErrorAction Stop }
    Set-TTItemPrivacidade $a -Desfazer:$a.Ativo }
  $conv | Add-Member @{ Grupo = $abre; NaoCom = @('Sem assinatura (este PC acessa)') }
  $itens = @(
    $c1
    $conv
    if (-not $conv.Ativo) { & $ass 'Cliente' $cli 'Sem assinatura (este PC acessa)' 'NAS com usuario e senha que falha no Windows 11 24H2 ou mais novo' $abre }
    if ($fw.Fechadas -or $fw.Propria) {
      $livre = [bool]($fw.Propria -and -not $fw.Fechadas); $trava = Get-TTTravaFirewall $fw $fw.Fechadas
      [pscustomobject]@{ Nome = 'Liberar as pastas no firewall'; Grupo = $serve; Ativo = [bool]($livre -or ($fw.Propria -and $trava)); Estado = $(if ($livre) { 'ligado' } elseif ($fw.Propria) { 'incompleto' } else { 'desligado' })
        Detalhe = $(if ($livre) { $desliga } elseif ($trava) { "$trava$(if ($fw.Propria) { '; marcar desfaz a liberacao do TecnoTools' })" } else { 'quando outro PC nao consegue abrir a pasta deste PC; nao abre em rede publica' })
        Acao = { param($a) if ($a.Ativo) { Disable-TTFirewallPastas $fw } else { Enable-TTFirewallPastas $fw } } }
    }
    $s1
    & $ass 'Servidor' $srv 'Sem assinatura (outros acessam)' 'scanner que parou de gravar aqui no Windows 11 24H2 ou mais novo' $serve
    if ($srv -and -not $srv.EnableSMB2Protocol) { [pscustomobject]@{ Nome = 'Religar o SMB v2/v3'; Detalhe = 'alguem desligou: sem ele, PC atual nao abre pasta deste PC'; Grupo = $serve; Padrao = $true; Estado = 'desligado'; Ativo = $null
      Acao = { Set-SmbServerConfiguration -EnableSMB2Protocol $true -Force -ErrorAction Stop } } }
    $rem
  )
  $fora = @($itens | Where-Object { $_.Ativo -or $_.Estado -eq 'incompleto' -or $_.Nome -like 'Religar*' })
  if ($fora) {
    $itens += [pscustomobject]@{ Nome = 'Voltar tudo ao padrao'; Detalhe = 'desfaz de uma vez o que foi mudado acima, por isso vai sozinho'; Grupo = 'Seguranca'; Exclui = '*'; Ativo = $null
      Acao = { $erros = @(foreach ($x in $fora) { $x.Ativo = $true; try { [void](& $x.Acao $x) } catch { "$($x.Nome): $($_.Exception.Message.Trim())" } }); if ($erros) { throw ($erros -join '; ') } } }
  }
  if ($srv) { Write-TTValor 'SMB v2/v3 (o normal)' $(if ($srv.EnableSMB2Protocol) { 'ligado' } else { 'desligado' }) $(if ($srv.EnableSMB2Protocol) { 'ok' } else { 'erro' }) }
  $pastas = @(Get-SmbShare -ErrorAction SilentlyContinue | Where-Object { -not $_.Special -and $_.Name -notlike '*$' }).Name
  Write-TTValor 'Pastas deste PC na rede' $(if ($pastas) { $pastas -join ', ' } else { 'nenhuma' })
  # Com as regras deste PC ignoradas, a politica pode ter a dela: aqui nao da para afirmar que esta fechado
  $so = -not ($fw.Fechadas | Where-Object { $_.Perfil -notin $fw.Politica })
  $onde = if (@($fw.Fechadas).Count -lt @($fw.Redes).Count) { " em $($fw.Fechadas.Nome -join ', ')" }   # nas outras redes ligadas esta aberto
  if ($fw.Redes) { Write-TTValor 'Firewall para elas' $(if (-not $fw.Fechadas) { 'liberado' } elseif ($so) { "so valem as regras da politica da empresa$onde" } else { "fechado$onde" }) $(if ($fw.Fechadas -and $pastas) { 'aviso' } else { 'texto' }) }
  Write-TT 'Entre PCs com Windows atual, nao precisa de nada em amarelo: confira o compartilhamento, a permissao da pasta e o firewall.' dim
  $sel = Read-TTEscolha $itens 'Em amarelo: deixa a rede menos segura; marque so o que o chamado pede. Item ligado: marcar desliga.'
  if ($sel | Where-Object { $_.Risco -and -not $_.Ativo }) { Write-TT 'SMBv1 e as liberacoes em amarelo deixam a rede menos segura (SMBv1 foi a porta do WannaCry). Use so quando precisar.' aviso }
  if (-not (Invoke-TTItens $sel 'SMB' -Efeito 'O item que continuar na lista volta marcando de novo. Desligar um item pode cortar o aparelho que dependia dele.')) { return }
  if ($mudou.Smb1) { Write-TT 'Reinicie o computador para a mudanca no SMBv1 valer.' aviso }
}

# Mudanca de rede com prazo, como a troca de resolucao do Windows: se ela derrubou o acesso remoto,
# ninguem consegue responder e quem chamou desfaz. Retorna $true so se o tecnico apertar S a tempo.
function Confirm-TTMudanca([int]$Segundos = 90) {
  if ($script:TT_Janela) {
    Write-TT 'Clique em Manter se a internet e o acesso remoto continuam funcionando. Sem resposta, volta ao que era.' aviso
    $ok = (Read-TTResposta @{ T = 'pergunta'; Texto = ConvertTo-TTAcento 'Manter a mudanca?'; Prazo = $Segundos; Nivel = 'cuidado'; Efeito = ConvertTo-TTAcento 'Sem resposta, volta sozinho ao que era.'; Sim = 'Manter'; Nao = 'Desfazer agora' }) -eq 's'
  } else {
    Write-TT "Se o acesso remoto e a internet continuam funcionando, aperte S em ate $Segundos s. Sem resposta, volta ao que era." aviso
    $fim = (Get-Date).AddSeconds($Segundos); $ult = -1; $ok = $false
    while (($r = [int][math]::Ceiling(($fim - (Get-Date)).TotalSeconds)) -gt 0) {
      if ($r -ne $ult) { Write-TTSeg ("`r  Manter? S = manter, N = voltar agora ... {0,3} s " -f $r) destaque -SemQuebra; $ult = $r }
      $k = try { if ([Console]::KeyAvailable) { [Console]::ReadKey($true).KeyChar } } catch { $null }  # sem teclado (entrada redirecionada): so espera
      if ("$k" -match '^[sS]$') { $ok = $true; break }
      if ("$k" -match '^[nN]$') { break }
      Start-Sleep -Milliseconds 200
    }
    Write-TTSeg ''
  }
  Add-TTLog ("{0:yyyy-MM-dd HH:mm:ss}  Mudanca de rede {1}" -f (Get-Date), $(if ($ok) { 'confirmada' } else { 'sem confirmacao: desfeita' }))
  $ok
}
# Consulta somente a sessao da tela. A conta que elevou o TecnoTools pode ser outra.
function Get-TTOfficeLocal {
  $sessao = (Get-Process -Id $PID).SessionId
  $sids = @(Get-TTSidsLogados $sessao)
  if ($sids.Count -ne 1) { throw 'Nao foi possivel identificar um unico usuario nesta sessao. Abra o Explorer e tente novamente.' }
  $sid = $sids[0]
  $raiz = "Registry::HKEY_USERS\$sid\Software"
  $perfil = (Get-ItemProperty -LiteralPath "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProfileList\$sid" -ErrorAction Stop).ProfileImagePath
  if (-not $perfil -or -not (Test-Path -LiteralPath $raiz)) { throw 'Perfil da sessao indisponivel.' }
  $pastas = @($env:ProgramW6432, $env:ProgramFiles, [Environment]::GetFolderPath('ProgramFilesX86')) | Where-Object { $_ } | Select-Object -Unique
  $outlook = @(foreach ($p in $pastas) {
    foreach ($sub in 'Microsoft Office\root\Office16','Microsoft Office\Office16') {
      $exe = Join-Path $p "$sub\OUTLOOK.EXE"
      if (Test-Path -LiteralPath $exe -PathType Leaf) { $exe }
    }
  })[0]
  $drive = @(@("$perfil\AppData\Local\Microsoft\OneDrive\OneDrive.exe") + @($pastas | ForEach-Object { "$_\Microsoft OneDrive\OneDrive.exe" }) | Where-Object { Test-Path -LiteralPath $_ -PathType Leaf })[0]
  $ativos = @(Get-Process -Name OUTLOOK,olk,OneDrive -ErrorAction SilentlyContinue | Where-Object SessionId -eq $sessao | ForEach-Object ProcessName)
  $perfis = @(Get-ChildItem -LiteralPath "$raiz\Microsoft\Office\16.0\Outlook\Profiles" -ErrorAction SilentlyContinue)
  $contas = @(Get-ChildItem -LiteralPath "$raiz\Microsoft\OneDrive\Accounts" -ErrorAction SilentlyContinue | Where-Object { $_.GetValue('UserFolder') })
  @{ Sid=$sid; Sessao=$sessao; Usuario=(Split-Path $perfil -Leaf); Outlook=$outlook; Drive=$drive; Ativos=$ativos; Perfis=$perfis.Count; Contas=$contas.Count }
}
function Get-TTAcoesOfficeLocal($Estado) {
  if ($Estado.Outlook -and $Estado.Ativos -notcontains 'OUTLOOK') {
    @{ Id=1; Nome='Outlook classico em modo seguro'; Detalhe='Abre sem suplementos para comparar o comportamento'; Exe=$Estado.Outlook; Parametro='/safe' }
  }
  @{ Id=2; Nome='Reparo guiado do Office e novo Outlook'; Detalhe='Abre Aplicativos instalados. Salve o trabalho antes de reparar.'; Exe="$env:SystemRoot\explorer.exe"; Parametro='ms-settings:appsfeatures' }
  if ($Estado.Drive) {
    if ($Estado.Ativos -notcontains 'OneDrive') {
      @{ Id=3; Nome='Iniciar OneDrive'; Detalhe='Abre o cliente no perfil desta sessao'; Exe=$Estado.Drive; Parametro='' }
    }
    @{ Id=4; Nome='Redefinir OneDrive'; Detalhe='Redefine as configuracoes e exige nova sincronizacao completa. Confira arquivos pendentes e salve o trabalho antes de continuar.'; Exe=$Estado.Drive; Parametro='/reset'; Risco=$true }
  }
}
function Start-TTOfficeLocal($Estado,$Acao) {
  # Nunca abrir um aplicativo do perfil do cliente como administrador.
  $atual = Get-TTOfficeLocal
  $opcao = Get-TTAcoesOfficeLocal $atual | Where-Object Id -eq $Acao.Id
  if ($atual.Sid -ne $Estado.Sid -or $atual.Sessao -ne $Estado.Sessao -or -not $opcao -or $opcao.Exe -ne $Acao.Exe) { throw 'A sessao ou o aplicativo mudou. Repita o diagnostico.' }
  $sig = Get-AuthenticodeSignature -LiteralPath $opcao.Exe
  if ($sig.Status -ne 'Valid' -or $sig.SignerCertificate.Subject -notmatch '(^|, )O=Microsoft Corporation(,|$)') { throw 'Assinatura Microsoft nao confirmada. Operacao cancelada.' }
  $ag = New-Object -ComObject Schedule.Service
  $ag.Connect()
  $pasta = $ag.GetFolder('\')
  $nome = "TecnoTools - suporte local $([guid]::NewGuid())"
  $t = $ag.NewTask(0)
  $t.Principal.UserId = $atual.Sid
  $t.Principal.LogonType = 3
  $t.Principal.RunLevel = 0
  $t.Settings.DisallowStartIfOnBatteries = $false
  $t.Settings.StopIfGoingOnBatteries = $false
  $t.Settings.ExecutionTimeLimit = 'PT0S'
  $x = $t.Actions.Create(0)
  $x.Path = $opcao.Exe
  $x.Arguments = $opcao.Parametro
  $registro = $pasta.RegisterTaskDefinition($nome,$t,2,$null,$null,3)
  try {
    $rodando = $registro.RunEx($null,4,$atual.Sessao,$null)
    for ($i=0; $i -lt 20 -and $rodando.State -eq 2; $i++) { Start-Sleep -Milliseconds 200; $rodando.Refresh() }
    if ($rodando.State -eq 2 -or ($rodando.State -ne 4 -and $registro.LastTaskResult -ne 0)) { throw 'O Windows nao confirmou a abertura. Confira a sessao do usuario.' }
  } finally { $pasta.DeleteTask($nome,0) }
}
function Invoke-TTOfficeLocal([switch]$Reparos) {
  $d = Get-TTOfficeLocal
  Write-TTValor 'Perfil desta sessao' $d.Usuario
  foreach ($a in @(@{ Nome='Outlook classico'; Caminho=$d.Outlook; Processo='OUTLOOK' },@{ Nome='OneDrive'; Caminho=$d.Drive; Processo='OneDrive' })) {
    $v = if ($a.Caminho) { (Get-Item -LiteralPath $a.Caminho).VersionInfo.FileVersion } else { 'executavel nao localizado' }
    $status = if ($d.Ativos -contains $a.Processo) { 'aberto' } else { 'sem processo ativo' }
    Write-TTValor $a.Nome "$v | $status"
  }
  Write-TTValor 'Novo Outlook' $(if ($d.Ativos -contains 'olk') { 'aberto' } else { 'sem processo ativo' })
  Write-TTValor 'Perfis do Outlook' $d.Perfis
  Write-TTValor 'Contas do OneDrive' $d.Contas
  Write-TT 'Processo ativo nao confirma sincronizacao. Confira o icone da nuvem e compare com a Web.' dim
  if (-not $Reparos) { Write-TT 'Para reparar, use Outlook e OneDrive na area N2.' dim; return }
  if ($d.Ativos -contains 'OUTLOOK') { Write-TT 'Para testar em modo seguro, salve e feche o Outlook classico e repita o diagnostico.' aviso }
  $opcoes = @(Get-TTAcoesOfficeLocal $d)
  $n = Read-TTUma 'Escolha um reparo neste computador' $opcoes 'Voltar'
  $opcao = $opcoes | Where-Object Id -eq $n
  if (-not $opcao) { return }
  $nivel = if ($opcao.Risco) { 'perigo' } else { 'cuidado' }
  if (-not (Read-TTSimNao "$($opcao.Nome) no perfil $($d.Usuario)?" $nivel $opcao.Detalhe 'Continuar' 'Cancelar')) { return }
  Start-TTOfficeLocal $d $opcao
  Add-TTEventoAtendimento $opcao.Nome 'Solicitado' azul 'Validar o resultado no computador'
  switch ($opcao.Id) {
    1 { Write-TT 'Modo seguro solicitado. Se funcionar, investigue os suplementos do Outlook classico.' dim }
    2 { Write-TT 'Selecione Microsoft 365 > Modificar > Reparo Rapido. Para o novo Outlook, use Opcoes avancadas > Reparar, se disponivel.' dim }
    3 { Write-TT 'Inicializacao solicitada. Confira o icone da nuvem e valide um arquivo na Web.' dim }
    4 { Write-TT 'Redefinicao solicitada. Aguarde, abra o OneDrive se o icone nao voltar e valide as pastas sincronizadas.' aviso }
  }
}
# Apenas na nova janela. As sondas independentes evitam confundir ICMP bloqueado com queda da internet.
function Get-TTProvasRede {
  $placas = @(Get-NetIPConfiguration -ErrorAction SilentlyContinue | Where-Object { $_.NetAdapter.Status -eq 'Up' -and ($_.IPv4DefaultGateway -or $_.NetAdapter.HardwareInterface) })
  if (-not $placas) { @{ Nome='Adaptadores'; Valor='Nenhuma interface ativa detectada'; Cor='aviso' } }
  foreach ($p in $placas) {
    $ip = @($p.IPv4Address.IPAddress) -join ', '
    $dns = @($p.DNSServer.ServerAddresses | Where-Object { $_ } | Select-Object -Unique) -join ', '
    @{ Nome='Interface'; Valor="$($p.InterfaceAlias)  $ip"; Cor='texto' }
    @{ Nome='Servidores DNS'; Valor=$(if ($dns) { $dns } else { 'Nao informados' }); Cor='texto' }
    if ($ip -match '\b169\.254\.') { @{ Nome='IPv4 local'; Valor='Confira DHCP e conexao fisica'; Cor='aviso' } }
    if (-not $p.IPv4DefaultGateway) { @{ Nome='Gateway IPv4'; Valor='Ausente nesta interface'; Cor='aviso' }; continue }
    foreach ($gw in $p.IPv4DefaultGateway.NextHop) {
      $ping = New-Object Net.NetworkInformation.Ping
      try {
        $r = $ping.Send([ipaddress]$gw, 1200)
        if ($r.Status -ne 'Success') { throw 'ICMP' }
        @{ Nome='Gateway IPv4'; Valor="$gw  $($r.RoundtripTime) ms"; Cor='ok' }
      } catch { @{ Nome='Gateway IPv4'; Valor="$gw sem resposta (ICMP pode estar bloqueado)"; Cor='aviso' } }
      finally { $ping.Dispose() }
    }
  }
  $tempo = [Diagnostics.Stopwatch]::StartNew()
  try {
    $ips = @(Resolve-DnsName www.microsoft.com -DnsOnly -QuickTimeout -ErrorAction Stop | Where-Object IPAddress)
    if (-not $ips) { throw 'DNS' }
    @{ Nome='DNS do Windows'; Valor="www.microsoft.com resolvido em $($tempo.ElapsedMilliseconds) ms"; Cor='ok' }
  } catch { @{ Nome='DNS do Windows'; Valor='Confira os servidores DNS e a VPN'; Cor='erro' } }
  $tempo.Restart()
  try {
    $web = Invoke-WebRequest 'https://www.microsoft.com/' -UseBasicParsing -TimeoutSec 8 -ErrorAction Stop
    if ($web.StatusCode -ne 200) { throw 'HTTP' }
    @{ Nome='Internet HTTPS'; Valor="Microsoft respondeu em $($tempo.ElapsedMilliseconds) ms"; Cor='ok' }
  } catch { @{ Nome='Internet HTTPS'; Valor='Teste inconclusivo. Confira proxy, portal de acesso e conectividade.'; Cor='aviso' } }
}
function ConvertTo-TTEvidencia($Linhas, $Data) {
  $html = foreach ($l in $Linhas) {
    $classe = if ($l.Cor -in 'ok','aviso','erro') { $l.Cor } else { 'texto' }
    $nome = [Net.WebUtility]::HtmlEncode($l.Nome)
    $valor = [Net.WebUtility]::HtmlEncode($l.Valor)
    "<tr><th>$nome</th><td class='$classe'>$valor</td></tr>"
  }
  "<!doctype html><html lang='pt-BR'><meta charset='utf-8'><title>TecnoTools | Rede</title><style>body{font:15px Segoe UI,sans-serif;color:#132739;max-width:860px;margin:5% auto;padding:24px}h1,.ok{color:#096f70}table{border-collapse:collapse;width:100%}th,td{text-align:left;padding:12px;border-bottom:1px solid #d4dde4;overflow-wrap:anywhere}th{width:26%}.aviso{color:#895100}.erro{color:#ae2419}</style><body><b>TECNOTOOLS / USO INTERNO</b><h1>Triagem de rede</h1><p>$($Data.ToString('dd/MM/yyyy HH:mm:ss zzz'))</p><table>$($html -join '')</table><p>Testes pontuais desta estacao. Nenhum reparo executado.</p></body></html>"
}
function Invoke-TTRedeRapida {
  Write-TTEspera 'Verificando gateway, DNS e HTTPS'
  $data = Get-Date
  $linhas = @(@{ Nome='Computador'; Valor=$env:COMPUTERNAME }, @{ Nome='Equipamento'; Valor=$script:TT_Maq.Equipamento })
  try {
    $os = Get-CimInstance Win32_OperatingSystem -ErrorAction Stop
    $linhas += @{ Nome='Windows'; Valor="$($os.Caption) (build $($os.BuildNumber))" }
    $linhas += @{ Nome='Ultimo boot'; Valor=$os.LastBootUpTime.ToString('dd/MM/yyyy HH:mm') }
    $linhas += @{ Nome='RAM livre'; Valor="$(Format-TTBytes ($os.FreePhysicalMemory * 1KB)) de $(Format-TTBytes ($os.TotalVisibleMemorySize * 1KB))" }
    $linhas += @{ Nome='Disco livre'; Valor=Format-TTBytes (Get-PSDrive ($env:SystemDrive.TrimEnd(':'))).Free }
  } catch { $linhas += @{ Nome='Sistema'; Valor='Dados locais incompletos'; Cor='aviso' } }
  $linhas += @(Get-TTProvasRede)
  foreach ($prova in $linhas | Where-Object { $_.Cor -in 'ok','aviso','erro' }) {
    $estadoAt = @{ok='Respondeu'; aviso='Com aviso'; erro='Falhou'}[$prova.Cor]
    Add-TTEventoAtendimento $prova.Nome $estadoAt $prova.Cor 'Triagem de rede'
  }
  foreach ($l in $linhas) { Write-TTValor $l.Nome $l.Valor $(if ($l.Cor) { $l.Cor } else { 'texto' }) }
  if ($linhas.Cor -contains 'erro' -or $linhas.Cor -contains 'aviso') { Write-TT 'Para investigar e escolher reparos, abra a opcao N.' aviso }
  if (-not $script:TT_PastaSegura) { Write-TT 'Evidencia nao salva: pasta sem protecao.' aviso; return }
  try {
    $sid = [Security.Principal.WindowsIdentity]::GetCurrent().User
    $pasta = Join-Path $TT_Dir "Evidencias-$sid"
    Protect-TTPasta $pasta
    $acl = Get-Acl -LiteralPath $pasta
    $acl.AddAccessRule([Security.AccessControl.FileSystemAccessRule]::new($sid,'ReadAndExecute','ContainerInherit, ObjectInherit','None','Allow'))
    Set-Acl -LiteralPath $pasta -AclObject $acl -ErrorAction Stop
    $arq = Join-Path $pasta ("Rede-{0:yyyyMMdd-HHmmss}-{1}.html" -f $data, [guid]::NewGuid().ToString('N').Substring(0,6))
    [IO.File]::WriteAllText($arq, (ConvertTo-TTEvidencia $linhas $data), [Text.Encoding]::UTF8)
    Write-TT 'Evidencia interna salva. Revise os dados de rede antes de compartilhar.' ok
    Add-TTEventoAtendimento 'Evidencia de rede' 'Salva' ok (Split-Path $arq -Leaf)
    Write-TTValor 'Arquivo' $arq
    if (Read-TTSimNao 'Mostrar o arquivo na pasta?' -Sim 'Mostrar' -Nao 'Fechar') { Start-Process explorer.exe -ArgumentList ('/select,"' + $arq + '"') }
  } catch { Write-TT 'Falha ao salvar ou exibir a evidencia. Use Copiar texto.' aviso }
}
function Test-TTRede {
  Write-TT 'Teste de rede' titulo
  $ligadas = @(Get-NetIPConfiguration -ErrorAction SilentlyContinue | Where-Object { $_.NetAdapter.Status -eq 'Up' })
  $cfg = @($ligadas | Where-Object { $_.IPv4DefaultGateway })
  # Sem resposta do DHCP o Windows inventa um IP 169.254 e a placa fica sem gateway. So as fisicas: nas virtuais isso e normal.
  if (-not $cfg) { $cfg = @($ligadas | Where-Object { $_.NetAdapter.HardwareInterface -and (@($_.IPv4Address.IPAddress) -like '169.254.*') }) }
  if (-not $cfg) { Write-TTValor 'Conexao' 'nenhuma placa com gateway: confira cabo/Wi-Fi' erro; return }
  foreach ($c in $cfg) {
    $ip = @($c.IPv4Address.IPAddress)
    Write-TTValor 'Placa' "$($c.InterfaceAlias) ($($c.NetAdapter.InterfaceDescription))"
    Write-TTValor 'IP' "$($ip -join ', ')$(switch ("$($c.NetIPv4Interface.Dhcp)") { 'Disabled' { ' (fixo)' } 'Enabled' { ' (automatico)' } })" $(if ($ip -like '169.254.*') { 'erro' } else { 'texto' })
    Write-TTValor 'Gateway' $(if ($c.IPv4DefaultGateway) { @($c.IPv4DefaultGateway.NextHop) -join ', ' } else { 'nenhum' })
    Write-TTValor 'DNS' (@(($c.DNSServer | Where-Object AddressFamily -eq 2).ServerAddresses) -join ', ')
  }
  if (@($cfg.IPv4Address.IPAddress) -like '169.254.*') { Write-TT 'IP 169.254: o PC nao recebeu IP do roteador (DHCP). Tente "Renovar IP".' aviso }
  $gw = @($cfg[0].IPv4DefaultGateway.NextHop)[0]
  if (-not $gw) { return }   # sem roteador, os passos abaixo so repetiriam o mesmo defeito
  $passos = @(
    ,@('Roteador (gateway)', { Test-Connection -ComputerName $gw -Count 2 -Quiet }, 'roteador nao responde: cabo, Wi-Fi ou o proprio roteador')
    ,@('DNS (nomes de sites)', { [bool](Resolve-DnsName www.microsoft.com -DnsOnly -ErrorAction Stop) }, 'DNS nao responde: limpe o cache ou confira o DNS acima')
    ,@('Internet', { (Invoke-WebRequest http://www.msftconnecttest.com/connecttest.txt -UseBasicParsing -TimeoutSec 8 -ErrorAction Stop).Content -match 'Microsoft' }, 'sem internet: proxy, firewall ou provedor'))
  $ping = $true
  foreach ($p in $passos) {
    $ok = try { [bool](& $p[1]) } catch { $false }
    # Muito roteador e firewall ignora ping: so e defeito se o passo seguinte tambem falhar
    if (-not $ok -and $p[0] -eq $passos[0][0]) { $ping = $false; Write-TTValor $p[0] 'nao respondeu ao ping'; continue }
    Write-TTValor $p[0] $(if ($ok) { 'ok' } else { 'falhou' }) $(if ($ok) { 'ok' } else { 'erro' })
    if (-not $ok) {
      $onde = if ($ping) { $p } else { $passos[0] }
      Write-TT "Parou aqui: $($onde[2])." erro; Add-TTLog ("{0:yyyy-MM-dd HH:mm:ss}  Rede: falhou em {1}" -f (Get-Date), $onde[0]); return
    }
  }
  Write-TT 'Rede e internet funcionando.' ok
  if (-not $ping) { Write-TT 'O roteador ignora ping (comum em firewall de empresa): nao e defeito.' dim }
}
# Proxy do sistema (WinHTTP): o byte 8 diz 1 = direto, 3 = com proxy. O texto do netsh muda com o idioma.
function Test-TTProxySistema([byte[]]$Dados) { $Dados.Count -gt 8 -and ($Dados[8] -band 2) -ne 0 }
function Invoke-TTRede {
  Test-TTRede
  $ie = "$(Get-TTRaizUsuario)\Software\Microsoft\Windows\CurrentVersion\Internet Settings"
  $usu = Get-ItemProperty $ie -ErrorAction SilentlyContinue; $px = $usu.ProxyEnable -eq 1
  $sis = Test-TTProxySistema (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Internet Settings\Connections' -Name WinHttpSettings -ErrorAction SilentlyContinue).WinHttpSettings
  Write-TT 'O que fazer' titulo
  $sel = Read-TTEscolha @(
    [pscustomobject]@{ Nome = 'Limpar cache DNS'; Detalhe = 'site que nao abre ou abre o endereco antigo'; Padrao = $true
      Acao = { param($a) Clear-DnsClientCache; ipconfig.exe /flushdns | Out-Null } }
    [pscustomobject]@{ Nome = 'Renovar IP'; Detalhe = 'a rede cai por alguns segundos (o acesso remoto pode cair)'; Risco = $true; Perigo = 'A rede cai por alguns segundos, e o acesso remoto pode cair junto.'
      Acao = { param($a) ipconfig.exe /renew | Out-Null } }
    [pscustomobject]@{ Nome = 'Resetar Winsock e TCP/IP'; Detalhe = 'pede reinicio; IP fixo configurado na placa se perde'; Risco = $true; Perigo = 'O reset apaga o IP fixo e nao tem volta: anote antes o IP, o gateway e o DNS mostrados acima.'
      Acao = { param($a) netsh.exe winsock reset | Out-Null; netsh.exe int ip reset | Out-Null; $script:TT_PrecisaReiniciar = $true; Write-TT 'Reinicie o computador para concluir.' aviso } }
    [pscustomobject]@{ Nome = 'Desligar proxy'; Detalhe = "agora: usuario $(if ($px) { 'com' } else { 'sem' }) proxy$(if ($usu.AutoConfigURL) { ' e com script de proxy (PAC), que esta opcao nao tira' }), sistema $(if ($sis) { 'com' } else { 'sem' }) proxy; volta sozinho em 90 s se ninguem confirmar"; Risco = $true
      Estado = $(if ($px -or $sis) { 'ligado' } else { 'desligado' })
      Acao = { param($a)
        $wk = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Internet Settings\Connections'
        $antes = (Get-ItemProperty $ie -Name ProxyEnable -ErrorAction SilentlyContinue).ProxyEnable
        $wh = (Get-ItemProperty $wk -Name WinHttpSettings -ErrorAction SilentlyContinue).WinHttpSettings
        Set-ItemProperty $ie -Name ProxyEnable -Value 0 -Type DWord
        netsh.exe winhttp reset proxy | Out-Null
        Test-TTRede
        if (-not (Confirm-TTMudanca)) {
          if ($null -ne $antes) { Set-ItemProperty $ie -Name ProxyEnable -Value $antes -Type DWord }
          if ($wh) { Set-ItemProperty $wk -Name WinHttpSettings -Value ([byte[]]$wh) -Type Binary }
          throw 'sem confirmacao: proxy voltou ao que era'
        } } }
  )
  if (Invoke-TTItens $sel 'Rede' -Efeito $(if ($sel | Where-Object Nome -eq 'Desligar proxy') { 'A internet pode parar. Se ninguem confirmar em 90 s, o proxy volta sozinho.' })) { Test-TTRede }
}

# Programa de console com a saida indo para a janela, linha por linha ($Linha recebe cada uma). Linha que comeca com ##?## e
# uma pergunta: Sim na janela responde SIM. Devolve o codigo de saida.
function Invoke-TTPrograma([string]$Exe, [string]$Argumentos, [scriptblock]$Linha, [Text.Encoding]$Cod) {
  if (-not $Cod) { $Cod = [Text.Encoding]::GetEncoding([Globalization.CultureInfo]::CurrentCulture.TextInfo.OEMCodePage) }
  $i = New-Object Diagnostics.ProcessStartInfo $Exe, $Argumentos
  $i.UseShellExecute = $false; $i.CreateNoWindow = $true; $i.RedirectStandardInput = $true; $i.RedirectStandardOutput = $true; $i.RedirectStandardError = $true
  $i.StandardOutputEncoding = $Cod; $i.StandardErrorEncoding = $Cod
  $p = [Diagnostics.Process]::Start($i)
  $canais = @(foreach ($s in $p.StandardOutput, $p.StandardError) { $b = New-Object char[] 4096; @{ Fonte = $s; Buf = $b; Ler = $s.ReadAsync($b, 0, 4096); Resto = '' } })
  while ($canais) {
    $n = [Threading.Tasks.Task]::WaitAny([Threading.Tasks.Task[]]@($canais | ForEach-Object { $_.Ler }), 300)
    if ($n -lt 0) { if ($p.HasExited) { break }; continue }   # terminou, mas um programa que ele abriu ainda segura a saida
    $c = $canais[$n]; $q = $c.Ler.Result
    if ($q) { $partes = @([regex]::Split($c.Resto + [string]::new($c.Buf, 0, $q), '\r\n|\n|\r(?=[^\n])')); $c.Resto = $partes[-1] }
    else { $partes = @($c.Resto, ''); $c.Resto = ''; $canais = @($canais | Where-Object { $_.Fonte -ne $c.Fonte }) }
    foreach ($t in $partes[0..($partes.Count - 2)] | Select-Object -First ($partes.Count - 1)) {
      if ($t -match '^##\?##(.*)') {
        $perg = $Matches[1]; $limpa = $perg -match 'limpar'
        $sim = $perg -match 'SIM' -and (Read-TTSimNao -Sim Continuar 'Continuar? O que vai sair esta acima.' $(if ($limpa) { 'cuidado' } else { 'perigo' }) $(if ($limpa) { 'So restos de um Office ja removido, com copia de seguranca do registro.' } else { 'Os programas da lista fecham e saem, para todos os usuarios. So voltam instalando de novo. Copie antes os arquivos PST.' }))
        $p.StandardInput.WriteLine($(if ($sim) { 'SIM' } else { '' }))
      } else { & $Linha $t }
    }
    if ($q) { $c.Ler = $c.Fonte.ReadAsync($c.Buf, 0, 4096) }
  }
  $p.WaitForExit(); $p.ExitCode
}
# Comando demorado com o progresso dele na tela (o sfc escreve UTF-16: passando pelo PowerShell sai ilegivel).
function Invoke-TTNaTela([string]$Exe, [string]$Argumentos) {
  if ($script:TT_Janela) {
    return Invoke-TTPrograma $Exe $Argumentos {
      param($Txt)
      if ($Txt -match '(\d+)([.,]\d+)?\s?%') { $script:TT_Janela.Fila.Enqueue(@{ T = 'pct'; Valor = $Matches[1] }) } elseif ($Txt.Trim()) { Write-TT $Txt.Trim() dim }
    } $(if ($Exe -match 'sfc\.exe$') { [Text.Encoding]::Unicode })
  }
  (Start-Process -FilePath $Exe -ArgumentList $Argumentos -NoNewWindow -Wait -PassThru).ExitCode
}
# O que o SFC nao conseguiu reparar desde $Desde. Vem do log dele, que nao muda com o idioma do Windows.
function Get-TTSfcFalhas([string]$Desde, [string]$Log = "$env:SystemRoot\Logs\CBS\CBS.log") {
  Select-String -LiteralPath $Log -SimpleMatch '[SR] Cannot repair' -ErrorAction SilentlyContinue | Where-Object { [string]::CompareOrdinal($_.Line, $Desde) -ge 0 }
}
function Invoke-TTReparo {
  Write-TT 'Reparo do Windows' titulo
  $sel = Read-TTEscolha @(
    [pscustomobject]@{ Nome = 'Reparar arquivos do sistema'; Detalhe = 'DISM + SFC; leva de 10 a 30 min, nao feche o TecnoTools'; Padrao = $true
      Acao = { param($a)
        $cod = Invoke-TTNaTela "$env:SystemRoot\System32\Dism.exe" '/Online /Cleanup-Image /RestoreHealth'
        if ($cod) { Write-TT "DISM terminou com codigo $cod (sem internet o reparo pode falhar). Seguindo com o SFC." aviso }
        $t0 = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
        $cod = Invoke-TTNaTela "$env:SystemRoot\System32\sfc.exe" '/scannow'
        if (Get-TTSfcFalhas $t0) { throw 'o SFC achou arquivos que nao conseguiu reparar. Reinicie e rode de novo; a lista esta em C:\Windows\Logs\CBS\CBS.log' }
        if ($cod) { Write-TT "SFC terminou com codigo $cod. Leia acima o que ele encontrou." aviso }
        Write-TT 'Detalhes do SFC: C:\Windows\Logs\CBS\CBS.log. Reinicie se ele corrigiu algo.' dim } }
    [pscustomobject]@{ Nome = 'Resetar o Windows Update'; Detalhe = 'Update travado ou com erro; ele baixa tudo de novo'
      Acao = { param($a)
        $sv = 'wuauserv', 'bits', 'cryptsvc', 'msiserver'
        Stop-Service $sv -Force -ErrorAction SilentlyContinue
        # Renomeia em vez de apagar: da para voltar. A limpeza de disco (opcao 9) apaga as copias .old depois.
        $ts = Get-Date -Format 'yyyyMMdd-HHmmss'
        try {
          foreach ($d in "$env:SystemRoot\SoftwareDistribution", "$env:SystemRoot\System32\catroot2") {
            if (Test-Path -LiteralPath $d) { Rename-Item -LiteralPath $d -NewName "$(Split-Path $d -Leaf).old-$ts" -ErrorAction Stop }
          }
        } finally { Start-Service $sv -ErrorAction SilentlyContinue }
        Write-TT 'Pronto. Abra o Windows Update e procure atualizacoes de novo.' dim } }
  )
  [void](Invoke-TTItens $sel 'Reparo' -Efeito 'Nao feche o TecnoTools no meio. O reset do Update guarda copia das pastas antigas.')
}

function Invoke-TTHora {
  Write-TT 'Data e hora' titulo
  $dom = (Get-CimInstance Win32_ComputerSystem).PartOfDomain
  Write-TTValor 'Agora' (Get-Date -Format 'dd/MM/yyyy HH:mm:ss')
  Write-TTValor 'Fuso horario' (Get-TimeZone).DisplayName
  $s = Get-Service w32time; $sv = $s.Status
  Write-TTValor 'Servico de hora' "$(if ($sv -eq 'Running') { 'ligado' } else { 'parado' })$(switch ("$($s.StartType)") { 'Manual' { ', inicio manual' } 'Disabled' { ', desativado' } })" $(if ($sv -eq 'Running') { 'ok' } else { 'aviso' })
  if ($sv -eq 'Running') {
    $fonte = (w32tm.exe /query /source 2>$null | Out-String).Trim()
    # Sem servidor de hora o Windows nunca corrige o relogio (o texto da fonte nao muda com o idioma)
    $semFonte = $fonte -match 'Local CMOS Clock|Free-running'
    Write-TTValor 'Fonte' $fonte $(if ($semFonte) { 'aviso' } else { 'texto' })
    if ($semFonte) { Write-TT 'O relogio nao sincroniza com nenhum servidor e vai se atrasar ou adiantar: sincronize abaixo.' aviso }
  }
  Write-TT 'Relogio errado causa falha de login no Office/Teams e erro de certificado em sites.' dim
  if (-not (Read-TTSimNao -Sim Sincronizar 'Sincronizar o relogio agora?' cuidado 'Acerta a hora e deixa a sincronizacao ligada.')) { return }
  Set-Service w32time -StartupType Automatic; Start-Service w32time -ErrorAction SilentlyContinue
  w32tm.exe /resync /force | Out-Null
  # Fora de dominio, sem fonte valida: usa o servidor da Microsoft. Em dominio, a hora vem do servidor da empresa: nao mexe.
  if ($LASTEXITCODE -and -not $dom) {
    w32tm.exe /config /manualpeerlist:time.windows.com,0x9 /syncfromflags:manual /update | Out-Null
    Restart-Service w32time -Force; Start-Sleep 2
    w32tm.exe /resync /force | Out-Null
  }
  $ok = -not $LASTEXITCODE
  Write-TT ("Sincronizacao {0}. Hora agora: {1:dd/MM/yyyy HH:mm:ss}" -f $(if ($ok) { 'feita' } else { 'falhou (sem internet ou porta 123 bloqueada?)' }), (Get-Date)) $(if ($ok) { 'ok' } else { 'erro' })
  if (-not $ok -and $dom) { Write-TT 'PC em dominio: a hora vem do servidor da empresa; confira a conexao com ele.' aviso }
  Add-TTLog ("{0:yyyy-MM-dd HH:mm:ss}  Hora: sincronizacao {1}" -f (Get-Date), $(if ($ok) { 'ok' } else { 'falhou' }))
}

# ---------- programas que iniciam com o Windows ----------
# Liga/desliga do mesmo jeito que o Gerenciador de Tarefas (chaves StartupApproved / State dos apps da Store): nada e apagado.
# shortcut: tarefas agendadas no logon e servicos nao entram; incluir se aparecer caso real.
# Palavras curtas so valem inteiras: 'Opera' marcava "Operador" e "Cooperativa" para desligar, e 'Zoom' o leitor de tela ZoomText.
$TT_InicioDispensavel = 'Teams|Spotify|Discord|Steam|Epic ?Games|EdgeAutoLaunch|Skype|Zoom(?!Text)|Torrent|\bOpera( ?GX)?\b|Messenger|WhatsApp|CCleaner|iTunes|Xbox'
$TT_InicioImportante  = 'Security|Defender|Kaspersky|ESET|egui|Avast|AVG|Norton|McAfee|Sophos|Bitdefender|Trend ?Micro|Symantec|Sentinel|CrowdStrike|Malwarebytes|OneDrive|Realtek|Rtk|Intel(?!li|bras)|igfx|Synaptics|ELAN|Waves|Dolby|Nahimic|VPN|Forti|GlobalProtect|AnyDesk|TeamViewer|Splashtop|RustDesk|ScreenConnect|Bomgar|Ninja|Datto|Kaseya|Atera'
function Get-TTInicializacao {
  $sids = @(Get-TTSidsLogados)
  if (-not $sids) { $sids = @([Security.Principal.WindowsIdentity]::GetCurrent().User.Value) }
  $sa = 'Software\Microsoft\Windows\CurrentVersion\Explorer\StartupApproved'
  $reg = @(,@('HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Run', "HKLM:\$sa\Run", 'todos os usuarios')
           ,@('HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Run', "HKLM:\$sa\Run32", 'todos os usuarios'))
  $pastas = @(,@("$env:ProgramData\Microsoft\Windows\Start Menu\Programs\Startup", "HKLM:\$sa\StartupFolder", 'pasta Inicializar (todos)'))
  $novo = { param($Nome, $Detalhe, $Ligado, $Tipo, $Chave, $Valor)
    $imp = $Nome -match $TT_InicioImportante
    [pscustomobject]@{ Nome = $Nome; Detalhe = $(if ($imp) { "$Detalhe; importante, deixe ligado" } else { $Detalhe }); Ativo = $Ligado
      Estado = $(if ($Ligado) { 'ligado' } else { 'desligado' }); Risco = $imp; Padrao = ($Ligado -and -not $imp -and $Nome -match $TT_InicioDispensavel)
      Tipo = $Tipo; Chave = $Chave; Valor = $Valor
      Acao = { param($a)
        if ($a.Tipo -eq 'appx') { Set-ItemProperty -LiteralPath $a.Chave -Name State -Value $(if ($a.Ativo) { 1 } else { 2 }) -Type DWord -ErrorAction Stop; return }
        if (-not (Test-Path -LiteralPath $a.Chave)) { New-Item -Path $a.Chave -Force -ErrorAction Stop | Out-Null }
        # 1o byte: 2 = ligado, 3 = desligado (+ data em FILETIME), igual ao Gerenciador de Tarefas
        $b = if ($a.Ativo) { [byte[]](@(3, 0, 0, 0) + [BitConverter]::GetBytes((Get-Date).ToFileTime())) } else { [byte[]](2, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0) }
        Set-ItemProperty -LiteralPath $a.Chave -Name $a.Valor -Value $b -Type Binary -ErrorAction Stop } }
  }
  $ligado = { param($Chave, $Valor) $b = (Get-ItemProperty -LiteralPath $Chave -Name $Valor -ErrorAction SilentlyContinue).$Valor; -not ($b -and ($b[0] -band 1)) }
  foreach ($sid in $sids) {
    $h = "Registry::HKEY_USERS\$sid"
    $reg += ,@("$h\Software\Microsoft\Windows\CurrentVersion\Run", "$h\$sa\Run", 'usuario')
    $perfil = (Get-CimInstance Win32_UserProfile -Filter "SID='$sid'" -ErrorAction SilentlyContinue).LocalPath
    if ($perfil) { $pastas += ,@("$perfil\AppData\Roaming\Microsoft\Windows\Start Menu\Programs\Startup", "$h\$sa\StartupFolder", 'pasta Inicializar') }
    # Apps da Store (ex.: Teams novo). State: 2 = ligado, 0/1 = desligado
    foreach ($k in @(Get-ChildItem "$h\Software\Classes\Local Settings\Software\Microsoft\Windows\CurrentVersion\AppModel\SystemAppData\*\*" -ErrorAction SilentlyContinue)) {
      $st = (Get-ItemProperty -LiteralPath $k.PSPath -Name State -ErrorAction SilentlyContinue).State
      if ($null -ne $st) { & $novo (Split-Path $k.PSParentPath -Leaf).Split('_')[0] 'app da Store' ($st -eq 2) 'appx' $k.PSPath $null }
    }
  }
  foreach ($r in $reg) {
    $p = Get-ItemProperty -Path $r[0] -ErrorAction SilentlyContinue
    if (-not $p) { continue }
    foreach ($n in ($p.PSObject.Properties.Name | Where-Object { $_ -notin 'PSPath', 'PSParentPath', 'PSChildName', 'PSDrive', 'PSProvider' })) {
      & $novo $n $r[2] (& $ligado $r[1] $n) 'reg' $r[1] $n
    }
  }
  foreach ($f in $pastas) {
    foreach ($a in @(Get-ChildItem -LiteralPath $f[0] -File -Force -ErrorAction SilentlyContinue | Where-Object Name -ne 'desktop.ini')) {
      & $novo $a.BaseName $f[2] (& $ligado $f[1] $a.Name) 'pasta' $f[1] $a.Name
    }
  }
}
function Invoke-TTInicializacao {
  Write-TT 'Programas que iniciam com o Windows' titulo
  $itens = @(Get-TTInicializacao | Sort-Object @{ e = { -not $_.Padrao } }, @{ e = { -not $_.Ativo } }, Nome)
  if (-not $itens) { Write-TT 'Nada inicia com o Windows (alem do proprio sistema).' ok; return }
  $sel = Read-TTEscolha $itens @('Desligar nao desinstala: o programa continua abrindo normalmente pelo menu Iniciar.', 'Escolher um item ja desligado liga de novo.')
  foreach ($i in $sel | Where-Object { $_.Risco -and $_.Ativo }) { $i | Add-Member Perigo 'Antivirus, VPN, acesso remoto ou nuvem pode nao abrir no proximo login.' -Force }
  if (Invoke-TTItens $sel 'Inicializacao' -Efeito 'O programa continua instalado. Para voltar, escolha o item de novo.') { Write-TT 'Vale a partir do proximo login.' dim }
}

# ---------- usuarios e administradores da maquina (opcao U) ----------
# Tudo pelo SID: o nome do grupo muda com o idioma do Windows, e conta apagada ou do Entra ID nem sempre tem nome.
# ADSI em vez do Get-LocalGroupMember, que para no primeiro membro que nao existe mais.
function Get-TTNomeSid([string]$Sid) { try { (New-Object Security.Principal.SecurityIdentifier $Sid).Translate([Security.Principal.NTAccount]).Value } catch {} }
function Get-TTGrupo([string]$Sid) { [ADSI]"WinNT://./$((Get-TTNomeSid $Sid) -replace '.*\\'),group" }
function Get-TTGrupoAdmins { Get-TTGrupo 'S-1-5-32-544' }
function Get-TTSidsAdmins { Get-TTSidsGrupo 'S-1-5-32-544' }
function Get-TTSidsGrupo([string]$Sid) {
  foreach ($m in @((Get-TTGrupo $Sid).Invoke('Members'))) {
    (New-Object Security.Principal.SecurityIdentifier ([byte[]]$m.GetType().InvokeMember('objectSid', 'GetProperty', $null, $m, $null)), 0).Value
  }
}
# Conta digitada -> SID (nada se nao existir). E-mail pode ser do dominio ou do Microsoft 365 (Entra ID).
# ID de objeto do Entra: o SID e S-1-12-1 mais os 16 bytes dele, em quatro numeros; serve para quem nunca entrou na maquina.
$TT_Guid = '^[0-9a-f]{8}(-[0-9a-f]{4}){3}-[0-9a-f]{12}$'
function Get-TTSidConta([string]$Conta) {
  $c = $Conta.Trim() -replace '^\.\\', "$env:COMPUTERNAME\"
  if ($c -match $TT_Guid) { $b = ([guid]$c).ToByteArray(); return 'S-1-12-1-' + (@(0, 4, 8, 12 | ForEach-Object { [BitConverter]::ToUInt32($b, $_) }) -join '-') }
  foreach ($n in @($c) + $(if ($c -match '^[^\\]+@') { "AzureAD\$c" })) {
    try { return (New-Object Security.Principal.NTAccount $n).Translate([Security.Principal.SecurityIdentifier]).Value } catch {}
  }
}
# Os administradores e as outras contas da maquina: as locais e quem ja entrou nela. Fixo = nao sai dos administradores por aqui:
# a conta interna do Windows, os administradores do dominio e as funcoes do Entra ID (o Windows so conhece essas pelo SID).
# Conta = a conta local do Windows; vazio nas da empresa.
function Get-TTContasAdmins {
  $adm = @(Get-TTSidsAdmins); $logado = @(Get-TTSidsLogados); $eu = [Security.Principal.WindowsIdentity]::GetCurrent().User.Value
  $loc = @{}; foreach ($u in @(Get-CimInstance Win32_UserAccount -Filter 'LocalAccount=True')) { $loc[$u.SID] = $u }
  $outras = @($loc.Keys) + @(Get-CimInstance Win32_UserProfile -Filter 'Special=False' | ForEach-Object { $_.SID }) |
    Where-Object { $_ -match '^S-1-(5-21|12-1)-' -and $_ -notmatch '-50\d$' -and $adm -notcontains $_ } | Select-Object -Unique
  foreach ($s in $adm + @($outras)) {
    $nome = Get-TTNomeSid $s; $ativo = $adm -contains $s; $u = $loc[$s]; $entra = $s -like 'S-1-12-1-*'
    if (-not $nome -and -not $ativo) { continue }   # pasta que sobrou de conta apagada
    $de = @(
      if ($u) { if ($u.Disabled) { 'conta local desativada' } else { "conta local $(if ($u.FullName -ne $u.Name) { $u.FullName })".Trim() } }
      elseif (-not $nome) { if ($entra) { 'administradores da empresa no Microsoft 365' } else { 'conta apagada, ou dominio fora do ar' } }
      elseif ($entra) { 'conta do Microsoft 365 (Entra ID)' }
      elseif ($s -like 'S-1-5-21-*') { 'conta ou grupo do dominio' }
      else { 'grupo do Windows: confira se deveria estar aqui' }
      if ($logado -contains $s) { 'logado agora' }
      if ($s -eq $eu) { 'abriu o TecnoTools' })
    [pscustomobject]@{ Nome = $(if ($nome) { $nome } elseif ($entra) { 'Funcao do Entra ID' } else { $s }); Sid = $s; Detalhe = $de -join '; '; Ativo = $ativo; Risco = $ativo -and $s -eq $eu
      Estado = $(if ($ativo) { 'admin' } else { 'comum' }); Grupo = $(if ($u.Disabled) { 'Contas desativadas' } elseif ($ativo) { 'Administradores' } else { 'Outras contas' })
      Fixo = $s -match '^S-1-5-21-.*-(500|512)$' -or ($entra -and -not $nome); Conta = $u; Acao = { param($a) Set-TTAdmin $a.Sid (-not $a.Ativo) } }
  }
}
# Tirando esta conta, tem de sobrar alguem que consiga entrar: conta desativada ou apagada nao conta
function Assert-TTSobraAdmin([string]$Sid) {
  $des = @(Get-CimInstance Win32_UserAccount -Filter 'LocalAccount=True AND Disabled=True' | ForEach-Object { $_.SID })
  if (-not @(Get-TTSidsAdmins | Where-Object { $_ -ne $Sid -and $_ -notin $des -and ($_ -like 'S-1-12-1-*' -or (Get-TTNomeSid $_)) })) {
    throw 'a maquina ficaria sem administrador ativo; torne outra conta administradora antes'
  }
}
function Set-TTAdmin([string]$Sid, [bool]$Admin) {
  if (-not $Admin) { Assert-TTSobraAdmin $Sid }
  try { [void](Get-TTGrupoAdmins).Invoke($(if ($Admin) { 'Add' } else { 'Remove' }), "WinNT://$Sid") } catch { throw $_.Exception.GetBaseException().Message }
  if ((@(Get-TTSidsAdmins) -contains $Sid) -ne $Admin) { throw 'o Windows nao gravou a mudanca' }
}
# E-mail do Entra ID que este PC ainda nao conhece: pelo net.exe, como a Microsoft documenta. Quem procura a pessoa e o Windows.
function Add-TTAdminEmail([string]$Conta) {
  $antes = @(Get-TTSidsAdmins)
  [void](& "$env:SystemRoot\System32\net.exe" localgroup ((Get-TTNomeSid 'S-1-5-32-544') -replace '.*\\') $Conta /add 2>&1)
  if (-not @(Get-TTSidsAdmins | Where-Object { $_ -notin $antes })) { throw "o Windows nao achou $Conta. Confira o e-mail; se estiver certo, a pessoa precisa entrar uma vez neste PC, ou digite o ID de objeto dela (portal do Entra, em Usuarios)" }
}
# A que a maquina esta ligada: Entra ID, dominio, os dois (hibrida) ou nada
function Get-TTLigacao {
  if (Get-ChildItem 'HKLM:\SYSTEM\CurrentControlSet\Control\CloudDomainJoin\JoinInfo' -ErrorAction SilentlyContinue) { 'Entra ID' }
  $cs = Get-CimInstance Win32_ComputerSystem; if ($cs.PartOfDomain) { "dominio $($cs.Domain)" }
}
# Contas locais por ADSI, como os grupos: os cmdlets New-LocalUser e afins falham em algumas versoes do PowerShell 7.
function Get-TTUsuarioAdsi([string]$Nome, [switch]$Novo) { if ($Novo) { ([ADSI]"WinNT://$env:COMPUTERNAME,computer").Create('user', $Nome) } else { [ADSI]"WinNT://$env:COMPUTERNAME/$Nome,user" } }
function ConvertFrom-TTSegredo([securestring]$S) { (New-Object Management.Automation.PSCredential 'x', $S).GetNetworkCredential().Password }
# Pede duas vezes, ate as duas baterem. $null = cancelou. Com -SemSenha, deixar em branco vale, depois de um Sim.
function Read-TTNovaSenha([string]$Conta, [switch]$SemSenha) {
  $le = { param($Txt) if ($script:TT_Janela) { Read-TTCampo $Txt -Senha } else { Write-TTSeg "  $Txt " ciano -SemQuebra; Write-TTSeg '> ' destaque -SemQuebra; Read-TTLinha -Senha } }
  while ($true) {
    $a = & $le "Senha nova de $Conta$(if ($SemSenha) { ' (em branco = sem senha)' })"; if (-not $a) { return }
    if ($a.Length -eq 0) { if ($SemSenha -and (Read-TTSimNao -Sim 'Criar assim' 'Sem senha, qualquer pessoa na frente do computador entra nesta conta, e ela nao serve para acesso remoto nem pasta de rede. Criar assim mesmo?' cuidado 'Da para por uma senha depois, em Trocar a senha.')) { return $a }; return }
    $b = & $le 'A mesma senha, de novo'; if (-not $b -or $b.Length -eq 0) { return }
    if ((ConvertFrom-TTSegredo $a) -ceq (ConvertFrom-TTSegredo $b)) { return $a }
    Write-TT 'As duas senhas nao ficaram iguais. Digite de novo.' aviso
  }
}
# Por que o nome nao serve; nada se serve
function Test-TTNomeUsuario([string]$Nome) {
  if ($Nome -match '@') { 'isto e um e-mail: para conta da empresa, use "Adicionar administrador pelo e-mail ou nome"' }
  elseif ($Nome.Length -gt 20) { 'o Windows aceita ate 20 letras' }
  elseif ($Nome -match '["/\\\[\]:;|=,+*?<>]|^[. ]+$|\.$') { 'nome com caractere que o Windows nao aceita' }
  elseif ($Nome -eq $env:COMPUTERNAME) { 'o Windows nao aceita usuario com o nome do computador' }
  elseif (Get-TTSidConta "$env:COMPUTERNAME\$Nome") { "ja existe '$Nome' nesta maquina" }
}
function New-TTUsuarioLocal([string]$Nome, [securestring]$Senha, [bool]$Admin) {
  try { $u = Get-TTUsuarioAdsi $Nome -Novo; [void]$u.SetPassword((ConvertFrom-TTSegredo $Senha)); [void]$u.SetInfo() } catch { throw $_.Exception.GetBaseException().Message }
  $sid = Get-TTSidConta "$env:COMPUTERNAME\$Nome"
  if (-not $sid) { throw 'o Windows nao gravou a conta' }
  # Fora do grupo Usuarios a conta nem aparece na tela de entrada
  try { [void](Get-TTGrupo 'S-1-5-32-545').Invoke('Add', "WinNT://$sid") } catch { $erro = $_.Exception.GetBaseException().Message }
  if (@(Get-TTSidsGrupo 'S-1-5-32-545') -notcontains $sid) { throw "a conta foi criada, mas nao entrou no grupo Usuarios: $erro" }
  # Senha sem vencimento, como nas contas criadas pelas Configuracoes: senao ela venceria em 42 dias
  try { $u = Get-TTUsuarioAdsi $Nome; [void]$u.Put('UserFlags', ($u.Get('UserFlags') -bor 0x10000)); [void]$u.SetInfo() } catch { Write-TT "A conta foi criada, mas a senha vai vencer: $($_.Exception.GetBaseException().Message)" aviso }
  if ($Admin) { try { Set-TTAdmin $sid $true } catch { throw "a conta foi criada, mas nao virou administradora: $($_.Exception.Message)" } }
}
function Set-TTSenhaLocal([string]$Nome, [securestring]$Senha) {
  try { [void](Get-TTUsuarioAdsi $Nome).SetPassword((ConvertFrom-TTSegredo $Senha)) } catch { throw $_.Exception.GetBaseException().Message }
}
function Set-TTContaAtiva([string]$Nome, [string]$Sid, [bool]$Ativa) {
  if (-not $Ativa) { Assert-TTSobraAdmin $Sid }
  try {
    $u = Get-TTUsuarioAdsi $Nome; $f = $u.Get('UserFlags')
    [void]$u.Put('UserFlags', $(if ($Ativa) { $f -band -bnot 2 } else { $f -bor 2 })); [void]$u.SetInfo()   # 2 = conta desativada
  } catch { throw $_.Exception.GetBaseException().Message }
  if ([bool]((Get-TTUsuarioAdsi $Nome).Get('UserFlags') -band 2) -eq $Ativa) { throw 'o Windows nao gravou a mudanca' }
}
function Remove-TTUsuarioAdsi([string]$Nome) { [void]([ADSI]"WinNT://$env:COMPUTERNAME,computer").Delete('user', $Nome) }
function Remove-TTContaLocal([string]$Nome, [string]$Sid, [bool]$Arquivos) {
  Assert-TTSobraAdmin $Sid
  $perfil = Get-CimInstance Win32_UserProfile -Filter "SID='$Sid'" -ErrorAction SilentlyContinue
  if ($perfil.Loaded) { throw 'a conta esta em uso: a pessoa precisa sair do Windows (ou reinicie o computador)' }
  # A conta sai antes dos arquivos: se o Windows recusar, nada se perdeu
  try { Remove-TTUsuarioAdsi $Nome } catch { throw $_.Exception.GetBaseException().Message }
  if (@(Get-CimInstance Win32_UserAccount -Filter 'LocalAccount=True' | ForEach-Object { $_.SID }) -contains $Sid) { throw 'o Windows nao excluiu a conta' }
  if (-not $perfil) { return }
  if (-not $Arquivos) { Write-TT "Os arquivos continuam em $($perfil.LocalPath)" dim; return }
  Write-TTEspera 'Apagando os arquivos da conta...'
  $erro = ''; try { $perfil | Remove-CimInstance -ErrorAction Stop } catch { $erro = ": $($_.Exception.Message.Trim())" }
  if ($erro -or (Test-Path -LiteralPath $perfil.LocalPath)) { throw "a conta foi excluida, mas sobrou arquivo em $($perfil.LocalPath)$erro" }
}
# As perguntas abaixo acertam o item antes de confirmar. Devolvem $true para seguir.
function Read-TTItemCriar($Item) {
  do {
    $perg = 'Nome do usuario novo, como vai aparecer para entrar no Windows'
    $n = "$(if ($script:TT_Janela) { Read-TTCampo $perg } else { Read-TT $perg })".Trim()
    if (-not $n) { Write-TT 'Cancelado. Nada foi alterado.' dim; return $false }
    $x = Test-TTNomeUsuario $n; if ($x) { Write-TT "$(ConvertTo-TTFrase $x). Digite outro nome." aviso }
  } while ($x)
  $s = Read-TTNovaSenha "$env:COMPUTERNAME\$n" -SemSenha
  if (-not $s) { Write-TT 'Cancelado. Nada foi alterado.' dim; return $false }
  $adm = Read-TTSimNao -Sim Administrador -Nao 'Usuario comum' "Tornar $env:COMPUTERNAME\$n administrador? Nao = usuario comum" cuidado 'Administrador instala programas e muda tudo no computador. Da para tirar depois.'
  $Item.Nome = "Criar $env:COMPUTERNAME\$n ($(if ($adm) { 'administrador' } else { 'usuario comum' })$(if (-not $s.Length) { ', SEM SENHA' }))"; $Item.Risco = $adm -or -not $s.Length
  $Item.Dados = @{ Nome = $n; Senha = $s; Admin = $adm }; $true
}
function Read-TTItemSenha($Item) {
  $u = $Item.Conta
  if ("$((Get-LocalUser -SID $u.SID -ErrorAction SilentlyContinue).PrincipalSource)" -eq 'MicrosoftAccount') { Write-TT "$env:COMPUTERNAME\$($u.Name) entra com uma conta Microsoft pessoal: a senha se troca em account.microsoft.com." erro; return $false }
  Write-TT 'Trocando por aqui, a pessoa perde as senhas salvas no navegador e os arquivos criptografados. Se ela lembra a senha atual, prefira Ctrl+Alt+Del.' aviso
  $s = Read-TTNovaSenha "$env:COMPUTERNAME\$($u.Name)"
  if (-not $s) { Write-TT 'Cancelado. Nada foi alterado.' dim; return $false }
  if ($u.Disabled) { Write-TT 'A conta esta desativada, e trocar a senha nao ativa.' aviso }
  $Item.Nome = "Trocar a senha de $env:COMPUTERNAME\$($u.Name)"; $Item.Dados = @{ Nome = $u.Name; Senha = $s }; $Item | Add-Member Perigo 'A pessoa perde as senhas salvas no navegador e os arquivos criptografados.' -Force; $true
}
function Read-TTItemAtivar($Item) {
  $u = $Item.Conta; $quem = "$env:COMPUTERNAME\$($u.Name)"
  if ($u.Disabled) {
    # A conta interna Administrador vem sem senha: ativada assim, qualquer um entraria
    if (-not (Get-LocalUser -SID $u.SID -ErrorAction SilentlyContinue).PasswordLastSet) { Write-TT "$quem nunca teve senha: use primeiro 'Trocar a senha'. Nada foi alterado." erro; return $false }
  } elseif ($u.SID -eq [Security.Principal.WindowsIdentity]::GetCurrent().User.Value) { Write-TT "$quem abriu o TecnoTools: entre com outra conta para desativar esta." erro; return $false }
  elseif (@(Get-TTSidsLogados) -contains $u.SID) { Write-TT "$quem esta em uso agora: a pessoa segue trabalhando e so nao entra de novo." aviso }
  $Item.Nome = "$(if ($u.Disabled) { 'Reativar' } else { 'Desativar' }) $quem"; $Item.Risco = -not $u.Disabled; if ($Item.Risco) { $Item | Add-Member Perigo 'A pessoa nao entra mais neste computador ate a conta ser reativada.' -Force }
  $Item.Dados = @{ Nome = $u.Name; Sid = $u.SID; Ativa = [bool]$u.Disabled }; $true
}
function Read-TTItemExcluir($Item) {
  $u = $Item.Conta; $quem = "$env:COMPUTERNAME\$($u.Name)"; $perfil = Get-CimInstance Win32_UserProfile -Filter "SID='$($u.SID)'" -ErrorAction SilentlyContinue
  if ($u.SID -eq [Security.Principal.WindowsIdentity]::GetCurrent().User.Value) { Write-TT "$quem abriu o TecnoTools: entre com outra conta para excluir esta." erro; return $false }
  if ($perfil.Loaded -or @(Get-TTSidsLogados) -contains $u.SID) { Write-TT "$quem esta em uso: a pessoa precisa sair do Windows (ou reinicie o computador). Nada foi alterado." erro; return $false }
  Write-TT 'Excluir nao tem volta: outra conta com o mesmo nome nao recupera os acessos. Para so bloquear a entrada, use "Desativar".' aviso
  $pasta = $perfil.LocalPath
  $apaga = $pasta -and (Read-TTSimNao -Sim 'Apagar arquivos' -Nao 'Manter a pasta' "Apagar tambem os arquivos em $pasta (Documentos, Area de Trabalho, Downloads...)? Nao = a pasta fica" perigo 'Os arquivos da pessoa neste computador sao apagados de vez, sem Lixeira. Na duvida, mantenha a pasta.')
  $Item.Nome = "Excluir $quem$(if ($apaga) { " e APAGAR $pasta" } elseif ($pasta) { " e manter $pasta" })"
  $Item.Dados = @{ Nome = $u.Name; Sid = $u.SID; Arquivos = [bool]$apaga }; $Item | Add-Member Perigo "Excluir nao tem volta$(if ($apaga) { ', e os arquivos da pessoa vao junto' }). Para so bloquear a entrada, use Desativar." -Force; $true
}
function Read-TTItemOutra($Item, [string[]]$Ligacao) {
  $perg = "Quem vira administrador ($($Item.Aceita))"
  $c = "$(if ($script:TT_Janela) { Read-TTCampo $perg } else { Read-TT $perg })".Trim()
  if (-not $c) { Write-TT 'Cancelado. Nada foi alterado.' dim; return $false }
  $entra = $Ligacao -contains 'Entra ID'; $guid = $c -match $TT_Guid
  $sid = if ($entra -or -not $guid) { Get-TTSidConta $c }
  if (-not $sid -and $entra -and $c -match '^[^\s\\/"]+@[^\s\\/"]+$') {
    Write-TT "Este PC ainda nao conhece $c. O Windows vai procurar na empresa quando voce confirmar." aviso
    $Item.Sid = ''; $Item.Nome = "AzureAD\$c"; return $true
  }
  if (-not $sid) {
    Write-TT "Conta nao encontrada: '$c'. $(
      if (-not $Ligacao -and ($guid -or $c -match '@')) { 'Esta maquina nao esta ligada ao Entra ID nem a um dominio: aqui so vale conta local.' }
      elseif ($guid) { 'O ID de objeto so vale em maquina ligada ao Entra ID.' }
      else { 'A conta do dominio precisa da rede da empresa.' })" erro
    return $false
  }
  $nome = Get-TTNomeSid $sid; if (-not $nome) { $nome = "conta do Entra ID $c" } elseif ($c -match '@') { $nome = "$nome ($c)" }
  # Todos, Usuarios do Dominio, Convidado...: tornariam qualquer um administrador
  if ($sid -notmatch '^S-1-(5-21|12-1)-' -or $sid -match '^S-1-5-21-.*-5(0[1-4]|1[3-5])$') { Write-TT "$nome nao serve: digite a conta de uma pessoa ou um grupo da equipe de TI." erro; return $false }
  if (@(Get-TTSidsAdmins) -contains $sid) { Write-TT "$nome ja faz parte dos administradores. Nada mudou." ok; return $false }
  $Item.Sid = $sid; $Item.Nome = $nome; $true
}
# O que da para fazer com uma conta da lista. Titulo = como aparece no menu dela.
function Get-TTAcoesConta($C) {
  if (-not $C.Fixo) { [pscustomobject]@{ Titulo = $(if ($C.Ativo) { 'Tirar de administrador' } else { 'Tornar administrador' }); Nome = $C.Nome; Sid = $C.Sid; Ativo = $C.Ativo; Risco = $C.Risco; Acao = $C.Acao; Perigo = $(if ($C.Risco) { 'Esta conta abriu o TecnoTools: sem ser administradora, ela nao abre mais.' }) } }
  if (-not $C.Conta) { return }
  [pscustomobject]@{ Titulo = 'Trocar a senha'; Nome = ''; Ativo = $null; Risco = $false; Conta = $C.Conta; Dados = $null
    Pergunta = { param($a) Read-TTItemSenha $a }; Acao = { param($a) Set-TTSenhaLocal $a.Dados.Nome $a.Dados.Senha } }
  [pscustomobject]@{ Titulo = $(if ($C.Conta.Disabled) { 'Reativar' } else { 'Desativar (bloqueia a entrada, nao apaga nada)' }); Nome = ''; Ativo = $null; Risco = $false; Conta = $C.Conta; Dados = $null
    Pergunta = { param($a) Read-TTItemAtivar $a }; Acao = { param($a) Set-TTContaAtiva $a.Dados.Nome $a.Dados.Sid $a.Dados.Ativa } }
  if ($C.Sid -like '*-500') { return }   # a conta interna o Windows nao deixa excluir
  [pscustomobject]@{ Titulo = 'Excluir a conta'; Nome = ''; Ativo = $null; Risco = $true; Conta = $C.Conta; Dados = $null
    Pergunta = { param($a) Read-TTItemExcluir $a }; Acao = { param($a) Remove-TTContaLocal $a.Dados.Nome $a.Dados.Sid $a.Dados.Arquivos } }
}
# Mostra a lista e devolve a acao escolhida; $false = desistiu so desta; nada = sair. Na janela, as acoes abrem na propria linha.
function Read-TTAcaoConta([array]$Linhas) {
  $n = '1'   # quem so tem uma acao vai direto para a confirmacao
  if ($script:TT_Janela) {
    $id, $x = (Read-TTUma 'Clique numa conta, com qualquer botao do mouse, para abrir as opcoes dela.' $Linhas 'Voltar') -split ':'; if ($x) { $n = $x }
  } else {
    $g = ''
    foreach ($l in $Linhas) {
      if ($l.Grupo -ne $g) { $g = $l.Grupo; Write-TTSeg ''; Write-TTSeg "  $g" azul }
      Write-TTSeg ("   {0,2}  " -f $l.Id) destaque -SemQuebra; Write-TTSeg ("{0,-46}{1,-7}" -f $l.Nome, $l.Estado) texto -SemQuebra; Write-TTSeg $l.Detalhe dim
    }
    Write-TTSeg ''
    $id = "$(Read-TT 'Numero da conta, N ou E (Enter = voltar)')".Trim()
    $it = @(($Linhas | Where-Object { "$($_.Id)" -eq $id }).Itens)
    if ($it.Count -gt 1) {
      for ($i = 0; $i -lt $it.Count; $i++) { Write-TTSeg ("   {0,2}  " -f ($i + 1)) destaque -SemQuebra; Write-TTSeg $it[$i].Titulo $(if ($it[$i].Risco) { 'aviso' } else { 'texto' }) }
      $n = "$(Read-TT 'O que fazer com ela (Enter = cancelar)')".Trim()
    }
  }
  if ($id -in '', '0') { return }
  $it = @(($Linhas | Where-Object { "$($_.Id)" -eq $id }).Itens | Where-Object { $_ })
  if ($n -notmatch '^\d{1,2}$' -or [int]$n -lt 1 -or [int]$n -gt $it.Count) { Write-TT 'Cancelado. Nada foi alterado.' dim; return $false }
  $it[[int]$n - 1]
}
function Invoke-TTUsuarios {
  Write-TT 'Usuarios da maquina' titulo
  $lig = @(Get-TTLigacao); $todas = @(Get-TTContasAdmins)
  Write-TTValor 'Ligada a' $(if ($lig) { $lig -join ' e ' } else { 'nada (so contas locais)' })
  $fixos = @($todas | Where-Object { $_.Fixo -and -not $_.Conta } | ForEach-Object { "$($_.Nome) ($($_.Detalhe))" } | Select-Object -Unique)
  if ($fixos) { Write-TTValor 'Nao mudam por aqui' ($fixos -join ', ') }
  Write-TT 'Administrador instala programas e muda o Windows: deixe so quem precisa.' dim
  $aceita = @(if ($lig -contains 'Entra ID') { 'e-mail do Microsoft 365' }; if ($lig -like 'dominio*') { 'DOMINIO\usuario' }; 'usuario local') -join ' ou '
  while ($true) {
    $n = 0
    $linhas = @(
      @{ Id = 'N'; Nome = 'Criar usuario local'; Detalhe = 'com ou sem senha, comum ou administrador'; Grupo = 'Adicionar'; Itens = @([pscustomobject]@{ Nome = ''; Ativo = $null; Risco = $false; Dados = $null
        Pergunta = { param($a) Read-TTItemCriar $a }; Acao = { param($a) New-TTUsuarioLocal $a.Dados.Nome $a.Dados.Senha $a.Dados.Admin } }) }
      @{ Id = 'E'; Nome = 'Adicionar administrador pelo e-mail ou nome'; Detalhe = "$aceita$(if (-not $lig) { ' (e-mail so com a maquina no Entra ID)' })"; Grupo = 'Adicionar'; Itens = @([pscustomobject]@{ Nome = ''; Sid = ''; Ativo = $false; Risco = $false; Aceita = $aceita
        Pergunta = { param($a) Read-TTItemOutra $a $lig }; Acao = { param($a) if ($a.Sid) { Set-TTAdmin $a.Sid $true } else { Add-TTAdminEmail $a.Nome } } }) }
      foreach ($c in $todas | Sort-Object @{ e = { [bool]$_.Conta.Disabled } }, @{ e = { -not $_.Ativo } }, Nome) {
        $ac = @(Get-TTAcoesConta $c); if (-not $ac) { continue }
        $n++; @{ Id = $n; Nome = $c.Nome; Literal = $true; Detalhe = $c.Detalhe; Grupo = $c.Grupo; Estado = $c.Estado; Cor = $(if ($c.Ativo) { 'ciano' }); Itens = $ac; Acoes = @($ac | ForEach-Object Titulo) }
      }
    )
    $item = Read-TTAcaoConta $linhas
    if ($null -eq $item) { return }
    if ($script:TT_Janela) { Clear-TTTela }   # em cima da lista fica so o resultado da ultima acao
    if (-not $item -or ($item.Pergunta -and -not (& $item.Pergunta $item))) { continue }
    if ((Invoke-TTItens @($item) 'Usuarios' 'tornar administrador', 'tirar de administrador' -Efeito $(if (-not $item.Perigo -and $item.Sid -and (Get-TTNomeSid $item.Sid)) { 'Da para voltar atras nesta mesma tela.' })) -and $null -ne $item.Ativo) {
      Write-TT 'Ser ou deixar de ser administrador vale quando a pessoa sair do Windows e entrar de novo.' aviso }
    $todas = @(Get-TTContasAdmins)
  }
}

function Show-TTDadosChamado {
  $cs = Get-CimInstance Win32_ComputerSystem; $os = Get-CimInstance Win32_OperatingSystem
  $cv = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion'
  # Quem esta logado (o PowerShell pode estar aberto com outra conta de administrador)
  $usu = @(Get-CimInstance Win32_Process -Filter "Name='explorer.exe'" -ErrorAction SilentlyContinue | ForEach-Object {
    $o = Invoke-CimMethod -InputObject $_ -MethodName GetOwner -ErrorAction SilentlyContinue; if ($o.User) { "$($o.Domain)\$($o.User)" } } | Select-Object -Unique)
  $rede = @(Get-NetIPConfiguration -ErrorAction SilentlyContinue | Where-Object { $_.IPv4DefaultGateway -and $_.NetAdapter.Status -eq 'Up' })
  $c = Get-PSDrive ($env:SystemDrive.TrimEnd(':'))
  $up = (Get-Date) - $os.LastBootUpTime
  $d = [ordered]@{
    'Computador'     = $env:COMPUTERNAME
    'Usuario logado' = $(if ($usu) { $usu -join ', ' } else { "$($cs.UserName)" })
    'Dominio/grupo'  = "$($cs.Domain)"
    'Equipamento'    = $script:TT_Maq.Equipamento
    'Serie'          = $script:TT_Maq.Serie
    'Windows'        = "$($os.Caption) $($cv.DisplayVersion) (build $($os.BuildNumber).$($cv.UBR))"
    'IP'             = (@($rede | ForEach-Object { "$(@($_.IPv4Address.IPAddress) -join ', ') ($($_.InterfaceAlias))" }) -join '; ')
    'MAC'            = (@($rede | ForEach-Object { $_.NetAdapter.MacAddress }) -join '; ')
    'Ligado ha'      = '{0} dia(s) {1} h' -f $up.Days, $up.Hours
    'Disco livre'    = '{0} de {1}' -f (Format-TTBytes $c.Free), (Format-TTBytes ($c.Free + $c.Used))
    'Memoria'        = Format-TTBytes $cs.TotalPhysicalMemory
  }
  Write-TT 'Dados para o chamado' titulo
  foreach ($k in $d.Keys) { Write-TTValor $k $d[$k] }
  try { (($d.Keys | ForEach-Object { "${_}: $($d[$_])" }) -join "`r`n") | Set-Clipboard; Write-TT 'Copiado. E so colar (Ctrl+V) no chamado.' ok }
  catch { Write-TT 'Nao foi possivel copiar; selecione o texto acima.' aviso }
}

function Get-TTItensMenu {
  $m = $script:TT_Maq
  $biosNota = if (-not $m.BiosWmi) { 'indisponivel' } else { '' }
  @(
    @{ Secao = 'ENTENDER'; Icone = 'E9D9' }
    @{ Tecla = '1'; Texto = 'Resumo da maquina'; Acao = { Show-TTEstado } }
    @{ Tecla = 'T'; Texto = 'Dados para o chamado (copia para colar no ticket)'; Acao = { Show-TTDadosChamado } }
    @{ Tecla = '2'; Texto = 'Diagnostico completo + relatorio HTML'; Acao = { Invoke-TTDiagnostico } }
    @{ Tecla = 'E'; Texto = 'Tela azul (BSOD): ultimas falhas e o driver provavel'; Acao = { Invoke-TTTelaAzul } }
    @{ Tecla = '3'; Texto = 'Teste de estresse da CPU'; Acao = { Invoke-TTEstresse } }
    @{ Tecla = '4'; Texto = 'Relatorio de bateria do Windows'; Nota = $(if (-not $m.Portatil) { 'sem bateria' }); Acao = { New-TTRelatorioBateria } }
    @{ Tecla = 'F'; Texto = 'Ferramentas portateis (CrystalDiskInfo, AIDA64, IP Scanner, Autoruns...)'; Acao = { Invoke-TTFerramentas } }
    @{ Secao = 'RESOLVER'; Icone = 'E90F' }
    @{ Tecla = 'N'; Texto = 'Rede: teste e reparo (DNS, IP, Winsock, proxy)'; Acao = { Invoke-TTRede } }
    @{ Tecla = 'I'; Texto = 'Impressao: limpar fila, spooler, teste, remover, erro 0x11b'; Acao = { Invoke-TTImpressao } }
    @{ Tecla = 'S'; Texto = 'SMB: pasta de rede com NAS, scanner ou PC antigo'; Acao = { Invoke-TTSmb } }
    @{ Tecla = 'W'; Texto = 'Reparo do Windows: DISM/SFC e Windows Update travado'; Acao = { Invoke-TTReparo } }
    @{ Tecla = 'H'; Texto = 'Hora: conferir e sincronizar o relogio'; Acao = { Invoke-TTHora } }
    @{ Tecla = 'O'; Texto = 'Office: remover por completo ou limpar sobras (beta)'; Acao = { Invoke-TTRemoverOffice } }
    @{ Tecla = '9'; Texto = 'Limpeza de disco (mostra antes de apagar)'; Acao = { Invoke-TTLimpeza } }
    @{ Tecla = 'U'; Texto = 'Usuarios da maquina: criar, senha, desativar, excluir, administradores'; Acao = { Invoke-TTUsuarios } }
    @{ Secao = 'PROGRAMAS'; Icone = 'E896' }
    @{ Tecla = 'L'; Texto = 'Instalar aplicativos (Microsoft 365, Teams, AnyDesk, Chrome...)'; Acao = { Invoke-TTInstalar } }
    @{ Tecla = 'D'; Texto = 'Desinstalar aplicativos (busca pelo nome)'; Acao = { Invoke-TTDesinstalar } }
    @{ Tecla = 'A'; Texto = 'Apps de fabrica e de consumo (Dell, Lenovo, Xbox, Edge...)'; Acao = { Invoke-TTAppsFabrica } }
    @{ Tecla = 'P'; Texto = 'Programas que iniciam com o Windows (Teams, Spotify...)'; Acao = { Invoke-TTInicializacao } }
    @{ Secao = 'AJUSTAR'; Icone = 'EC4A' }
    @{ Tecla = '8'; Texto = 'Aplicar recomendado'; Acao = { Invoke-TTRecomendado } }
    @{ Tecla = '5'; Texto = 'Perfil de desempenho (tomada max. / bateria economica)'; Acao = { [void](Set-TTPerfilDesempenho) } }
    @{ Tecla = 'M'; Texto = 'Melhorias do Windows (tweaks: recomendados para a empresa e adicionais)'; Acao = { Invoke-TTMelhorias } }
    @{ Tecla = 'C'; Texto = 'Privacidade e IA (Copilot, Recall, propaganda, telemetria)'; Acao = { Invoke-TTPrivacidade } }
    @{ Tecla = '6'; Texto = 'Hibernacao: desligar ou religar'; Acao = { Set-TTHibernacao } }
    @{ Tecla = '7'; Texto = 'Acao ao fechar a tampa'; Nota = $(if (-not $m.Portatil) { 'nao e notebook' }); Acao = { Set-TTAcaoTampa } }
    @{ Tecla = 'B'; Texto = "Opcoes de BIOS ($($m.Marca)$(if ($m.Marca -eq 'Dell') { ': termico, tampa, carga, luz do teclado' }))"; Nota = $biosNota; Volta = $true; Acao = { Show-TTMenuBios } }
    @{ Tecla = 'R'; Texto = 'Restaurar padroes'; Acao = { Restore-TTPadroes } }
    @{ Secao = '' }
    @{ Tecla = 'J'; Texto = 'Abrir em janela (beta)'; Volta = $true; Acao = { Start-TTJanela } }
    @{ Tecla = '0'; Texto = 'Sair' }
  )
}

function Show-TTCabecalho {
  if ($script:TT_Janela) { return }   # a janela ja mostra isso
  $m = $script:TT_Maq
  Write-TTSeg ''
  Write-TTSeg '  TECNO' destaque -SemQuebra; Write-TTSeg 'TOOLS' ciano -SemQuebra; Write-TTSeg "  v$TT_Versao" dim
  Write-TTSeg ("  {0}  |  {1}" -f $m.Equipamento, $env:COMPUTERNAME) texto
  $biosTxt = if ($m.BiosWmi) { "BIOS $($m.Marca) via WMI: disponivel" } elseif ($m.Marca -in 'Dell','Lenovo') { "BIOS $($m.Marca) via WMI: indisponivel" } else { 'BIOS: sem suporte para esta marca' }
  Write-TTSeg "  $biosTxt" $(if ($m.BiosWmi) { 'ok' } else { 'dim' })
  Write-TTSeg ("  " + ($TT_Linha * 60)) azul
}

function Show-TTMenu([array]$Itens) {
  Clear-TTTela
  Show-TTCabecalho
  foreach ($it in $Itens) {
    if ($it.ContainsKey('Secao')) {
      if ($it.Secao) { Write-TTSeg ''; Write-TTSeg "  $($it.Secao)" azul } else { Write-TTSeg '' }
      continue
    }
    Write-TTSeg ("   {0}  " -f $it.Tecla) $(if ($it.Nota) { 'dim' } else { 'destaque' }) -SemQuebra
    if ($it.Nota) { Write-TTSeg $it.Texto dim -SemQuebra; Write-TTSeg "  ($($it.Nota))" dim }
    else { Write-TTSeg $it.Texto texto }
  }
  if ($script:TT_PrecisaReiniciar) { Write-TTSeg ''; Write-TT 'Reinicie o computador para concluir as mudancas.' aviso }
  Write-TTSeg ''
}

# ---------- janela (abre primeiro; do menu de texto, opcao J; beta) ----------
# A janela so desenha, em outra thread. Quem trabalha continua sendo este PowerShell, com as mesmas funcoes do menu: por
# isso ela nao trava durante uma tarefa. Conversam por filas: Fila (o que mostrar), Pedidos (opcao clicada) e Respostas.
# Toda opcao do menu roda dentro dela: as perguntas passam por Read-TTSimNao, Read-TTUma, Read-TTMarcados e Read-TTCampo.

# O arquivo e ASCII: os acentos entram so na janela. Vale para rotulos e mensagens, nunca para nome de pasta (depois de \ ou /).
$TT_Acentos = @{}
foreach ($p in ([regex]::Unescape('nao=n\u00e3o ja=j\u00e1 so=s\u00f3 ha=h\u00e1 ate=at\u00e9 tambem=tamb\u00e9m varios=v\u00e1rios varias=v\u00e1rias unico=\u00fanico ultima=\u00faltima ultimas=\u00faltimas ultimos=\u00faltimos proximo=pr\u00f3ximo serao=ser\u00e3o sera=ser\u00e1 vao=v\u00e3o estao=est\u00e3o voce=voc\u00ea possivel=poss\u00edvel disponivel=dispon\u00edvel indisponivel=indispon\u00edvel provavel=prov\u00e1vel maquina=m\u00e1quina diagnostico=diagn\u00f3stico relatorio=relat\u00f3rio relatorios=relat\u00f3rios economica=econ\u00f4mica economico=econ\u00f4mico hibernacao=hiberna\u00e7\u00e3o acao=a\u00e7\u00e3o acoes=a\u00e7\u00f5es otimizacao=otimiza\u00e7\u00e3o fabrica=f\u00e1brica padrao=padr\u00e3o padroes=padr\u00f5es opcao=op\u00e7\u00e3o opcoes=op\u00e7\u00f5es impressao=impress\u00e3o relogio=rel\u00f3gio usuario=usu\u00e1rio usuarios=usu\u00e1rios memoria=mem\u00f3ria serie=s\u00e9rie numero=n\u00famero numeros=n\u00fameros dominio=dom\u00ednio versao=vers\u00e3o inicio=in\u00edcio sessao=sess\u00e3o codigo=c\u00f3digo historico=hist\u00f3rico temporarios=tempor\u00e1rios execucao=execu\u00e7\u00e3o restauracao=restaura\u00e7\u00e3o concluida=conclu\u00edda invalida=inv\u00e1lida mudanca=mudan\u00e7a mudancas=mudan\u00e7as politica=pol\u00edtica publica=p\u00fablica publicas=p\u00fablicas politicas=pol\u00edticas administracao=administra\u00e7\u00e3o configuracao=configura\u00e7\u00e3o configuracoes=configura\u00e7\u00f5es edicao=edi\u00e7\u00e3o obrigatoria=obrigat\u00f3ria minimo=m\u00ednimo recomendacao=recomenda\u00e7\u00e3o recomendacoes=recomenda\u00e7\u00f5es anuncio=an\u00fancio sugestoes=sugest\u00f5es seguranca=seguran\u00e7a conteudo=conte\u00fado maxima=m\u00e1xima maximo=m\u00e1ximo max=m\u00e1x area=\u00e1rea inicializacao=inicializa\u00e7\u00e3o desinstalacao=desinstala\u00e7\u00e3o informacao=informa\u00e7\u00e3o informacoes=informa\u00e7\u00f5es servico=servi\u00e7o servicos=servi\u00e7os frequencia=frequ\u00eancia eficiencia=efici\u00eancia equilibrio=equil\u00edbrio saude=sa\u00fade inesperado=inesperado pagina=p\u00e1gina botao=bot\u00e3o rapida=r\u00e1pida confirmacao=confirma\u00e7\u00e3o apos=ap\u00f3s inventario=invent\u00e1rio aleatoria=aleat\u00f3ria alem=al\u00e9m alguem=algu\u00e9m antivirus=antiv\u00edrus atencao=aten\u00e7\u00e3o atualizacao=atualiza\u00e7\u00e3o atualizacoes=atualiza\u00e7\u00f5es audio=\u00e1udio automatica=autom\u00e1tica carcaca=carca\u00e7a codigos=c\u00f3digos comecando=come\u00e7ando comecar=come\u00e7ar comeca=come\u00e7a comecaria=come\u00e7aria conexao=conex\u00e3o confiavel=confi\u00e1vel correcao=corre\u00e7\u00e3o critico=cr\u00edtico criticos=cr\u00edticos disponiveis=dispon\u00edveis dispensavel=dispens\u00e1vel duracao=dura\u00e7\u00e3o endereco=endere\u00e7o espaco=espa\u00e7o estavel=est\u00e1vel horario=hor\u00e1rio invalido=inv\u00e1lido invalidos=inv\u00e1lidos liberacoes=libera\u00e7\u00f5es licenca=licen\u00e7a medicao=medi\u00e7\u00e3o minima=m\u00ednima ninguem=ningu\u00e9m noticias=not\u00edcias nucleo=n\u00facleo nucleos=n\u00facleos orfaos=\u00f3rf\u00e3os orientacao=orienta\u00e7\u00e3o proposito=prop\u00f3sito propria=pr\u00f3pria proprio=pr\u00f3prio protecao=prote\u00e7\u00e3o proxima=pr\u00f3xima rapido=r\u00e1pido reinicio=rein\u00edcio remocao=remo\u00e7\u00e3o sincronizacao=sincroniza\u00e7\u00e3o sao=s\u00e3o suspensao=suspens\u00e3o tecnico=t\u00e9cnico terao=ter\u00e3o termica=t\u00e9rmica termico=t\u00e9rmico titulo=t\u00edtulo ultimo=\u00faltimo util=\u00fatil video=v\u00eddeo virgula=v\u00edrgula saudavel=saud\u00e1vel permissao=permiss\u00e3o excecao=exce\u00e7\u00e3o extensoes=extens\u00f5es instalacao=instala\u00e7\u00e3o integracao=integra\u00e7\u00e3o licencas=licen\u00e7as orfao=\u00f3rf\u00e3o pendencias=pend\u00eancias referencia=refer\u00eancia referencias=refer\u00eancias responsavel=respons\u00e1vel secundario=secund\u00e1rio senao=sen\u00e3o temporario=tempor\u00e1rio verificacao=verifica\u00e7\u00e3o associacoes=associa\u00e7\u00f5es ativacao=ativa\u00e7\u00e3o conclusao=conclus\u00e3o domestico=dom\u00e9stico legitimo=leg\u00edtimo movel=m\u00f3vel musicas=m\u00fasicas recuperacao=recupera\u00e7\u00e3o maos=m\u00e3os gravacao=grava\u00e7\u00e3o organizacao=organiza\u00e7\u00e3o demonstracao=demonstra\u00e7\u00e3o animacao=anima\u00e7\u00e3o transparencia=transpar\u00eancia classico=cl\u00e1ssico extensao=extens\u00e3o portateis=port\u00e1teis mae=m\u00e3e avancar=avan\u00e7ar virus=v\u00edrus le=l\u00ea unica=\u00fanica funcao=fun\u00e7\u00e3o dao=d\u00e3o copias=c\u00f3pias duvida=d\u00favida tera=ter\u00e1 atras=atr\u00e1s automatico=autom\u00e1tico entao=ent\u00e3o liberacao=libera\u00e7\u00e3o') -split ' ')) { $a = $p -split '='; $TT_Acentos[$a[0]] = $a[1] }
function ConvertTo-TTAcento([string]$Texto) {
  $t = $Texto -creplace '\b([Nn])ao e\b', ('$1' + [char]0xE3 + 'o ' + [char]0xE9) -creplace '\b([Nn])ada e\b', ('$1ada ' + [char]0xE9) -creplace '\bE so\b', ([char]0xC9 + ' s' + [char]0xF3) -creplace '\besta(?= (com|em|acima|desligada|desativada|ligada|ligado|gravando|logado|registrado|instalado|usando|lenta|esperando)\b)', ('est' + [char]0xE1) -creplace '\be(?= (a real|outro driver|sintoma|preciso)\b)|(?<=\bideal )e\b', ([string][char]0xE9) -creplace '\b([Dd])a(?= para\b)', ('$1' + [char]0xE1) -creplace '\bcopia(?= (guardada|de seguranca|das pastas)\b)', ('c' + [char]0xF3 + 'pia') -creplace '\bpara por(?= uma senha\b)', ('para p' + [char]0xF4 + 'r') -creplace '(?<=/ )media(?= /)', ('m' + [char]0xE9 + 'dia')
  [regex]::Replace($t, '(?<![\\/\w])[A-Za-z]+(?![\\\w])', [Text.RegularExpressions.MatchEvaluator]{
    param($m)
    $n = $TT_Acentos[$m.Value.ToLower()]
    if (-not $n -or $m.Value -cin 'Audio', 'Video') { $m.Value } elseif ([char]::IsUpper($m.Value[0])) { $n.Substring(0, 1).ToUpper() + $n.Substring(1) } else { $n }
  })
}
# Com a primeira letra maiuscula, menos em nomes como 'v1'
function ConvertTo-TTFrase([string]$Texto) {
  $t = ConvertTo-TTAcento $Texto
  if ($t -match '^\w(\s|[^\W\d])') { $t.Substring(0, 1).ToUpper() + $t.Substring(1) } else { $t }
}
# 'Impressao: limpar fila...' -> nome e detalhe
function Split-TTTexto([string]$Texto) {
  $m = [regex]::Match($Texto, '^(.*?)(?:: (.+)| \((.+)\))?$')
  @((ConvertTo-TTAcento $m.Groups[1].Value), (ConvertTo-TTFrase "$($m.Groups[2].Value)$($m.Groups[3].Value)"))
}
# O menu de sempre, dividido nos grupos da barra lateral.
function Get-TTSecoesJanela {
  $sec = New-Object Collections.Generic.List[object]
  foreach ($it in Get-TTItensMenu) {
    if ($it.ContainsKey('Secao')) {
      if ($it.Secao) { $sec.Add(@{ Nome = $it.Secao.Substring(0, 1) + $it.Secao.Substring(1).ToLower(); Icone = $it.Icone; Itens = New-Object Collections.Generic.List[object] }) }
    } elseif ($it.Tecla -notin '0', 'J') {
      $t = Split-TTTexto $it.Texto
      $sec[$sec.Count - 1].Itens.Add(@{ Id = $it.Tecla; Nome = $t[0]; Detalhe = "$($t[1]) $(if ($it.Nota) { ConvertTo-TTAcento "($($it.Nota))" })".Trim() })
    }
  }
  $sec.ToArray()
}
# Do que o cliente reclama ate resolver: as opcoes na ordem em que um analista usaria. Nada roda sozinho, e o ultimo passo e
# sempre T (dados do chamado). Passo que nao serve para esta maquina (sem bateria, sem BIOS por WMI) fica de fora.
function Get-TTProblemas {
  $fora = @(Get-TTItensMenu | Where-Object { $_.Nota } | ForEach-Object { $_.Tecla })
  $lista = @(
    , @('PC lento', 'Demora para abrir, engasga', 'EC4A', '2 Disco, memoria e dias ligado: acha a causa', 'P Menos programas ao ligar', 'A Tira os apps de fabrica', '9 Libera espaco no disco', 'M Alivia o Windows', '5 Desempenho maximo na tomada', '3 Mostra se o calor freia o processador')
    , @('Trava ou tela azul', 'Reinicia sozinho, congela', 'EBE8', 'E Codigo do erro e o driver provavel', '2 Saude do disco; a memoria se testa com o mdsched', '3 Testa sob carga e calor', 'W Repara arquivos do Windows', 'D Tira o programa culpado')
    , @('Sem internet', 'Wi-Fi ou cabo sem navegar', 'E774', 'N Mostra onde parou e repara', 'H Hora errada bloqueia sites', 'F WinMTR, se cai de vez em quando')
    , @('Nao imprime', 'Fila presa, erro 0x11b', 'E749', 'I Limpa a fila e testa', 'N Impressora de rede depende da rede', 'I Testa de novo ou corrige o erro 0x11b')
    , @('Office ou Teams nao entra', 'Login, ativacao, licenca', 'E75C', 'H Hora errada impede o login', 'N O login depende da rede', 'O Procura sobras de outro Office', 'L Instala com a licenca certa')
    , @('Pasta de rede ou scanner', 'NAS, digitalizar para pasta', 'E8CE', 'N Confere a rede primeiro', 'H Hora errada recusa a senha', 'S Libera o acesso que falta')
    , @('Disco cheio', 'Falta espaco no C:', 'EA99', '9 Apaga o que o Windows refaz', '6 A hibernacao ocupa varios GB', 'F WinDirStat mostra o que ocupa', 'D Tira programas grandes', '1 Confere o espaco que sobrou')
    , @('Windows Update travado', 'Nao baixa ou nao instala', 'E777', '9 Libera espaco para atualizar', 'W Zera o Windows Update e repara', '9 Depois de atualizar, apaga as copias')
    , @('Programa nao abre', 'Erro de DLL, fecha sozinho', 'E8FC', 'L Visual C++, se falta VCRUNTIME140', 'D Tira para instalar de novo', 'W Repara arquivos do Windows')
    , @('Esquenta ou faz barulho', 'Ventoinha alta, fica lento', 'ECAD', '3 Mede temperatura e queda', 'F HWMonitor mostra os sensores', 'P Menos programas abertos', 'B Perfil termico mais frio', '3 Mede de novo e compara')
    , @('Bateria acaba rapido', 'Dura pouco fora da tomada', 'E83F', '2 Saude abaixo de 60%: trocar a bateria', '4 Historico de uso e capacidade', '5 Limita o processador na bateria', 'M Suspenso sem rede gasta menos', 'B Modo de carga da bateria')
    , @('Nao suspende direito', 'Liga sozinho, tampa, mochila', 'E708', '1 Mostra a tampa e a hibernacao', '7 O que fazer ao fechar a tampa', '6 Religar, se usar Hibernar', 'B Nao ligar ao abrir a tampa', 'M Suspenso sem rede')
    , @('Virus ou propaganda', 'Pop-up, pagina trocada', 'EA18', 'F Safety Scanner e Autoruns', 'P O que abre junto com o Windows', 'D Tira o que nao devia estar', 'N Proxy deixado por virus', 'W Repara o que foi danificado')
    , @('Senha ou conta', 'Esqueceu, saiu da empresa', 'E72E', 'U Trocar senha, criar, desativar')
    , @('PC novo', 'Preparar para entregar', 'E7F8', '1 Confere a maquina', 'A Tira os apps de fabrica', 'C Copilot, propaganda e telemetria', 'M Ajustes para empresa', 'P Menos programas ao ligar', '8 Energia e hibernacao', 'L Office, Teams, Chrome...', 'U Conta de quem vai usar', '2 Relatorio de entrega')
  )
  # Dentro da B, a tampa e a carga so existem no menu da Dell, em notebook
  $sem = @(if (-not $script:TT_Maq.Portatil) { 'M Suspenso*' }; if (-not $script:TT_Maq.Portatil -or $script:TT_Maq.Marca -ne 'Dell') { 'B Modo de carga*', 'B Nao ligar*' })
  foreach ($p in $lista | Where-Object { $script:TT_Maq.Portatil -or $_[0] -ne 'Bateria acaba rapido' }) {
    @{ Nome = ConvertTo-TTAcento $p[0]; Detalhe = ConvertTo-TTAcento $p[1]; Icone = $p[2]
      Passos = @(@($p[3..($p.Count - 1)]) + 'T Copia os dados do PC para o ticket' | Where-Object { $x = $_; $x.Substring(0, 1) -notin $fora -and -not ($sem | Where-Object { $x -like $_ }) } | ForEach-Object { @{ Id = $_.Substring(0, 1); Porque = ConvertTo-TTAcento $_.Substring(2) } }) }
  }
}
# O desenho e o movimento de cada opcao enquanto ela trabalha: icone, eixo (O opacidade, S tamanho, X, Y, G giro), valores,
# duracao de uma volta em ms e o ponto fixo.
function Get-TTCenas {
  $h = @{}
  foreach ($l in '1 E977 O .3,1,.3 1800', '2 E9D9 S 1,1.15,.95,1.1,1 1000', '3 ECAD SY 1,1.18,.94,1.12,1 700 0.5,1', '4 E83F SX .3,1 1400 0,0.5', 'E EBE8 X 0,-6,6,-3,0 900',
    '5 EC4A G -35,20,0 900', '6 E708 O 1,.25,1 2600', '7 E7F8 SY 1,.15,1 1600 0.5,1', '8 E735 S .4,1.2,1 900', 'M E9E9 X 0,-5,5,0 1200', '9 EA99 G -18,18,-18 700 1,0', 'C ED1A SY 1,.1,1 900',
    'A E7B8 X 0,24 900', 'D E74D G 0,-10,10,-6,0 500 0.5,1', 'L E896 Y -12,0 800', 'P E7E8 S 1,.82,1 900', 'O E75C X -8,8,-8 700',
    'I E749 Y 0,2,4,6,0 800', 'S E8CE X -16,0 1200', 'N E774 SX 1,-1,1 2400', 'W E90F G 0,-35,0 800', 'H E823 G 0,360 2400', 'T E8C8 Y 0,-8,0 600', 'U E77B Y 10,0 700',
    'F EC7A S .6,1.1,1 800 0.5,1', 'B E950 O 1,.4,1,.4,1,1 900', 'R E777 G 0,-360 1200', 'reiniciar E7E8 O 1,.3,1 900') {
    $c = $l -split ' '; $h[$c[0]] = @{ Icone = $c[1]; Eixo = $c[2]; Passos = [double[]]($c[3] -split ','); Ms = [int]$c[4]; Origem = $(if ($c[5]) { $c[5] } else { '0.5,0.5' }) }
  }
  $h
}
# Consultas da interface nova. Executadas fora da thread WPF, apenas com o painel aberto.
$TT_ConsultaPainel = {
  param($Tipo)
  #FUNCAO_VIRTUAL
  $ErrorActionPreference = 'Stop'
  if ($Tipo -eq 'impressoras') {
    $sp = (Get-Service Spooler).Status.ToString()
    $lista = @()
    if ($sp -eq 'Running') {
      $padrao = (Get-CimInstance Win32_Printer -Filter 'Default=True' -ErrorAction SilentlyContinue).Name
      $lista = @(Get-Printer | Sort-Object Name | ForEach-Object {
        @{ Nome=$_.Name; Porta=$_.PortName; Driver=$_.DriverName; Estado=[string]$_.PrinterStatus
           Fila=$_.JobCount; Padrao=($_.Name -eq $padrao); Virtual=(Test-TTImpressoraVirtual $_) }
      })
    }
    return @{ Servico=$sp; Impressoras=$lista; Hora=Get-Date }
  }
  $os = Get-CimInstance Win32_OperatingSystem -ErrorAction SilentlyContinue
  $cpu = (Get-CimInstance Win32_Processor -ErrorAction SilentlyContinue | Where-Object { $null -ne $_.LoadPercentage } | Measure-Object LoadPercentage -Average).Average
  $disco = Get-PSDrive -Name $env:SystemDrive.TrimEnd(':') -ErrorAction SilentlyContinue
  $bateria = Get-CimInstance Win32_Battery -ErrorAction SilentlyContinue | Select-Object -First 1
  $ram = if ($os.TotalVisibleMemorySize -gt 0 -and $null -ne $os.FreePhysicalMemory) { 100 * (1 - $os.FreePhysicalMemory / $os.TotalVisibleMemorySize) }
  $uso = if ($disco.Used + $disco.Free -gt 0 -and $null -ne $disco.Free) { 100 * $disco.Used / ($disco.Used + $disco.Free) }
  $tempo = if ($os.LastBootUpTime) { (Get-Date) - $os.LastBootUpTime }
  @{ Hora=Get-Date; Cpu=$cpu; Ram=$ram; Disco=$uso; Carga=$bateria.EstimatedChargeRemaining
     Sistema=($os.Caption -replace '^Microsoft ',''); Build=$os.BuildNumber
     RamLivre=$(if ($null -ne $ram) { '{0:N1} GB livres' -f ($os.FreePhysicalMemory / 1MB) })
     DiscoLivre=$(if ($null -ne $uso) { '{0:N1} GB livres' -f ($disco.Free / 1GB) })
     Ligado=$(if ($tempo) { '{0} d {1} h {2} min' -f $tempo.Days,$tempo.Hours,$tempo.Minutes }) }
}

function Invoke-TTFilaSelecionada($Alvo,[switch]$Testar) {
  if (-not $Alvo.Nome) { throw 'Selecione uma impressora.' }
  $lista = @(Get-Printer -ErrorAction Stop | Where-Object { $_.Name -eq $Alvo.Nome -and $_.PortName -eq $Alvo.Porta -and $_.DriverName -eq $Alvo.Driver })
  if ($lista.Count -ne 1) { throw 'A impressora mudou. Atualize a central e selecione de novo.' }
  $p = $lista[0]
  Write-TTValor 'Impressora' $p.Name
  Write-TTValor 'Porta' $p.PortName
  Write-TTValor 'Driver' $p.DriverName
  if ($Testar) {
    if (Test-TTImpressoraVirtual $p) { throw 'A fila virtual nao aceita este teste em papel.' }
    if (Read-TTSimNao "Enviar uma pagina de teste para $($p.Name)?" cuidado "Porta $($p.PortName). Pode consumir papel e toner." 'Imprimir' 'Cancelar') {
      Invoke-TTPaginaTeste $p
    } else { Write-TT 'Cancelado.' dim }
    return
  }
  $jobs = @(Get-PrintJob -PrinterObject $p -ErrorAction Stop)
  Write-TTValor 'Trabalhos na fila' $jobs.Count
  foreach ($job in $jobs) { Write-TTValor "Trabalho $($job.Id)" "$($job.JobStatus) | $($job.TotalPages) pagina(s) | $($job.SubmittedTime)" }
}

function Get-TTDadosJanela {
  $os = Get-CimInstance Win32_OperatingSystem; $c = Get-PSDrive ($env:SystemDrive.TrimEnd(':')); $m = $script:TT_Maq
  @(
    , @('Computador', $env:COMPUTERNAME)
    if ($m.Serie) { , @('Serie', $m.Serie) }
    , @('Windows', "$($os.Caption -replace '^Microsoft ') (build $($os.BuildNumber))")
    , @('Processador', "$((Get-CimInstance Win32_Processor | Select-Object -First 1).Name)".Trim())
    , @('Memoria', ('{0} GB' -f [math]::Round((Get-CimInstance Win32_ComputerSystem).TotalPhysicalMemory / 1GB)))
    , @("Disco $env:SystemDrive", ('{0} livres de {1}' -f (Format-TTBytes $c.Free), (Format-TTBytes ($c.Free + $c.Used))), ($c.Used / ($c.Free + $c.Used)))
  ) | ForEach-Object { @{ Rotulo = ConvertTo-TTAcento $_[0]; Valor = "$($_[1])"; Uso = $_[2] } }
}

# Pergunta para a janela e espera. Janela fechada = '0' (cancelar).
function Read-TTResposta([hashtable]$Pergunta) {
  $j = $script:TT_Janela; $j.Fila.Enqueue($Pergunta); $r = $null
  $lim = if ($Pergunta.Prazo) { (Get-Date).AddSeconds($Pergunta.Prazo + 15) }   # quem conta o prazo e a janela; isto e se ela travar
  while (-not $j.Respostas.TryTake([ref]$r, 300)) { if ($j.Fechou -or ($lim -and (Get-Date) -gt $lim)) { return '0' } }
  $r
}
# Itens das listas: Id, Nome, Detalhe, Grupo, Estado, Cor (do estado), Marcado, Risco. $Literal = o nome vem da maquina: nao mexe nele.
# Acoes = nomes do menu da linha (so nas escolhas): a resposta vira 'Id:numero da acao'.
function ConvertTo-TTItensJanela([array]$Itens, [bool]$Literal) {
  foreach ($i in $Itens) {
    @{ Id = "$($i.Id)"; Nome = $(if ($Literal -or $i.Literal) { "$($i.Nome)" } else { ConvertTo-TTAcento $i.Nome }); Detalhe = ConvertTo-TTFrase $i.Detalhe
      Grupo = ConvertTo-TTAcento $i.Grupo; Estado = ConvertTo-TTAcento $i.Estado; Cor = $(if ($i.Cor) { $i.Cor } else { 'dim' }); Marcado = [bool]$i.Marcado; Risco = [bool]$i.Risco; Perigo = ConvertTo-TTAcento $i.Perigo; Fora = @($i.Fora | Where-Object { $_ }); Acoes = @($i.Acoes | Where-Object { $_ } | ForEach-Object { ConvertTo-TTAcento $_ }) }
  }
}
# Uma escolha so: clicando na linha, ou pelo numero dela no teclado. Devolve o Id, ou '0' se cancelar.
# Atual = Id do que esta valendo agora: ganha o selo e o foco. Toda escolha de configuracao informa.
function Read-TTUma([string]$Pergunta, [array]$Itens, [string]$Voltar = 'Cancelar', [switch]$Busca, [switch]$Literal, [string]$Atual) {
  $l = @(ConvertTo-TTItensJanela $Itens $Literal)
  foreach ($i in $l) { if ($i.Id -eq $Atual) { $i.Estado = 'atual'; $i.Cor = 'ok' } }
  Read-TTResposta @{ T = 'escolha'; Pergunta = ConvertTo-TTAcento $Pergunta; Itens = $l; Voltar = $Voltar; Busca = [bool]$Busca; Atual = $Atual }
}
# Campo para digitar. Devolve o texto (ou SecureString, com -Senha); $null se cancelar.
function Read-TTCampo([string]$Pergunta, [string]$Padrao, [switch]$Senha) {
  $r = Read-TTResposta @{ T = 'campo'; Pergunta = ConvertTo-TTAcento $Pergunta; Padrao = $Padrao; Senha = [bool]$Senha }
  if ($r -is [securestring]) { $r } elseif ($r -ne '0') { $r.Substring(1) }
}
# Lista com caixas de marcar. Devolve '1,3,D', como quem digita no menu, ou '0'.
function Read-TTMarcados([array]$Itens, [string]$Botao, [string[]]$Notas = @(), [switch]$Busca, [switch]$Literal) {
  Read-TTResposta @{ T = 'lista'; Itens = @(ConvertTo-TTItensJanela $Itens $Literal); Botao = $Botao; Notas = ConvertTo-TTAcento ($Notas -join "`n")
    Busca = [bool]$Busca; Pergunta = $(if ($Busca) { 'Procurar pelo nome' }) }
}

# Interface entregue pelo link publico quando este arquivo estiver no estavel.
$TT_InterfacePadrao = 'classica'   # classica ou nova
$TT_Interface = if ($env:TECNOTOOLS_INTERFACE -in 'classica','nova') { $env:TECNOTOOLS_INTERFACE } else { $TT_InterfacePadrao }
$TT_Suporte = ''
$TT_N2 = ''
$TT_Ficha = ''
if ($TT_Interface -eq 'nova') {
  $TT_Ficha = @'
      <DockPanel x:Name="PagChamado" Visibility="Collapsed" Margin="0,0,8,0">
        <DockPanel.Resources>
          <Style TargetType="PasswordBox" BasedOn="{StaticResource Caixa}">
            <Setter Property="CaretBrush" Value="White"/><Setter Property="Background" Value="#101D2A"/>
          </Style>
          <Style TargetType="TextBox" BasedOn="{StaticResource Caixa}">
            <Setter Property="CaretBrush" Value="White"/><Setter Property="Padding" Value="11,8"/>
            <Setter Property="Margin" Value="0,5,0,12"/><Setter Property="VerticalScrollBarVisibility" Value="Auto"/>
            <Setter Property="MaxLength" Value="160"/>
          </Style>
          <Style x:Key="AtLongo" TargetType="TextBox" BasedOn="{StaticResource {x:Type TextBox}}">
            <Setter Property="MaxLength" Value="0"/><Setter Property="TextWrapping" Value="Wrap"/><Setter Property="AcceptsReturn" Value="True"/>
            <Setter Property="MinHeight" Value="78"/><Setter Property="MaxHeight" Value="160"/>
          </Style>
        </DockPanel.Resources>
        <DockPanel DockPanel.Dock="Top" Margin="0,0,0,10">
          <TextBlock x:Name="AtTempo" DockPanel.Dock="Right" VerticalAlignment="Center" Foreground="#58DDCD" FontFamily="Consolas" FontSize="16"/>
          <TextBlock x:Name="AtTitulo" Style="{StaticResource Titulao}" Text="Novo atendimento"/>
        </DockPanel>
        <TextBlock x:Name="AtAviso" DockPanel.Dock="Bottom" TextWrapping="Wrap" Foreground="#FFB340" Margin="0,8,0,0"/>
        <DockPanel DockPanel.Dock="Top" Margin="0,0,0,10">
          <Button DockPanel.Dock="Right" x:Name="AtArquivo" Style="{StaticResource Botao}" Content="Importar .ttat" Margin="8,0,0,0"/>
          <TextBlock x:Name="AtSalvo" Foreground="#AEC1CF" VerticalAlignment="Center" TextWrapping="Wrap"/>
        </DockPanel>
        <ScrollViewer x:Name="AtRolagem" HorizontalScrollBarVisibility="Disabled" VerticalScrollBarVisibility="Auto" Focusable="False">
          <StackPanel Margin="0,0,8,0">
            <StackPanel x:Name="AtPendente" Visibility="Collapsed">
              <Border Background="#152534" CornerRadius="12" Padding="16" Margin="0,0,0,14">
                <StackPanel>
                  <TextBlock x:Name="AtResumo" FontWeight="SemiBold" Foreground="#58DDCD" TextWrapping="Wrap"/>
                  <TextBlock Text="O tempo fora do TecnoTools n&#227;o entra na dura&#231;&#227;o. Para importar outra ficha, conclua ou descarte esta primeiro." Margin="0,8,0,0" TextWrapping="Wrap"/>
                </StackPanel>
              </Border>
              <WrapPanel>
                <Button x:Name="AtRetomar" Style="{StaticResource Botao}" Background="#096F70" Content="Continuar atendimento" Margin="0,0,8,0"/>
                <Button x:Name="AtExcluir" Style="{StaticResource Link}" Content="Descartar ficha salva"/>
              </WrapPanel>
            </StackPanel>
            <Border x:Name="AtTroca" Background="#152534" CornerRadius="12" Padding="16" Margin="0,0,0,12" Visibility="Collapsed">
              <StackPanel>
                <TextBlock x:Name="AtAjuda" TextWrapping="Wrap" Margin="0,0,0,8"/>
                <TextBox x:Name="AtResponsavel" AutomationProperties.Name="Analista que assume"/>
                <TextBlock Text="Senha do arquivo (12 ou mais caracteres)"/>
                <PasswordBox x:Name="AtSenha" MaxLength="256" Padding="8" Margin="0,5,0,8" AutomationProperties.Name="Senha do arquivo"/>
                <StackPanel x:Name="AtRepetir">
                  <TextBlock Text="Confirme a senha"/>
                  <PasswordBox x:Name="AtConfirmaSenha" MaxLength="256" Padding="8" Margin="0,5,0,8" AutomationProperties.Name="Confirme a senha"/>
                </StackPanel>
                <WrapPanel>
                  <Button x:Name="AtEscolher" Style="{StaticResource Botao}" Background="#096F70" Content="Escolher arquivo..." Margin="0,0,8,0"/>
                  <Button x:Name="AtCancelar" Style="{StaticResource Link}" Content="Cancelar"/>
                </WrapPanel>
              </StackPanel>
            </Border>
            <StackPanel x:Name="AtCadastro">
              <TextBlock Text="Depois de iniciar, a ficha fica salva neste perfil do Windows at&#233; encerrar ou descartar. N&#227;o inclua senhas nem c&#243;digos de acesso." Foreground="#AEC1CF" TextWrapping="Wrap" Margin="0,0,0,16"/>
              <Border Background="#101D2A" CornerRadius="14" Padding="18,16">
                <StackPanel>
                  <WrapPanel Margin="0,0,0,14">
                    <TextBlock Text="N&#205;VEL INICIAL" Foreground="#58DDCD" FontSize="12" FontWeight="SemiBold" Margin="0,1,18,0"/>
                    <RadioButton x:Name="AtN1" IsChecked="True" Content="N1" Foreground="White" Margin="0,0,18,0"/>
                    <RadioButton x:Name="AtN2" Content="N2" Foreground="White"/>
                  </WrapPanel>
                  <UniformGrid Columns="2">
                    <StackPanel Margin="0,0,6,0"><TextBlock Text="N&#186; do chamado *"/><TextBox x:Name="AtNumero" AutomationProperties.Name="N&#250;mero do chamado" MaxLength="50"/></StackPanel>
                    <StackPanel Margin="6,0,0,0"><TextBlock Text="Analista *"/><TextBox x:Name="AtAnalista" AutomationProperties.Name="Analista"/></StackPanel>
                    <StackPanel Margin="0,0,6,0"><TextBlock Text="Cliente"/><TextBox x:Name="AtCliente" AutomationProperties.Name="Cliente"/></StackPanel>
                    <StackPanel Margin="6,0,0,0"><TextBlock Text="Solicitante"/><TextBox x:Name="AtSolicitante" AutomationProperties.Name="Solicitante"/></StackPanel>
                  </UniformGrid>
                  <TextBlock Text="Problema relatado *"/>
                  <TextBox x:Name="AtProblema" Style="{StaticResource AtLongo}" AutomationProperties.Name="Problema relatado"/>
                  <TextBlock x:Name="AtPC" TextWrapping="Wrap" Foreground="#AEC1CF" FontSize="13"/>
                </StackPanel>
              </Border>
              <Button x:Name="AtIniciar" Style="{StaticResource Botao}" Background="#096F70" Foreground="White" Content="Iniciar atendimento" HorizontalAlignment="Left" Margin="0,16,0,0"/>
            </StackPanel>
            <Border x:Name="AtCabecalho" Background="#152534" CornerRadius="12" Padding="16,12" Margin="0,0,0,14" Visibility="Collapsed">
              <StackPanel>
                <TextBlock x:Name="AtIdentidade" Foreground="#58DDCD" FontWeight="SemiBold" TextWrapping="Wrap"/>
                <TextBlock x:Name="AtQueixa" TextWrapping="Wrap" Margin="0,6"/>
                <TextBlock x:Name="AtContexto" Foreground="#AEC1CF" FontSize="13" TextWrapping="Wrap"/>
              </StackPanel>
            </Border>
            <StackPanel x:Name="AtTrabalho" Visibility="Collapsed">
              <StackPanel x:Name="AtRecebido" Visibility="Collapsed">
                <TextBlock Text="Passagem recebida" Foreground="#58DDCD"/>
                <TextBox x:Name="AtAnterior" Style="{StaticResource AtLongo}" AutomationProperties.Name="Passagem recebida" IsReadOnly="True" MaxHeight="120"/>
              </StackPanel>
              <WrapPanel Margin="0,0,0,10">
                <Button x:Name="AtFerramentas" Style="{StaticResource Botao}" Background="#096F70" Content="Abrir ferramentas" Margin="0,0,8,6"/>
                <Button x:Name="AtImportar" Style="{StaticResource Botao}" Content="Incluir triagem 365" Margin="0,0,8,6"/>
              </WrapPanel>
              <TextBlock Text="Notas internas &#183; testes, altera&#231;&#245;es, erros e refer&#234;ncias de evid&#234;ncias" TextWrapping="Wrap"/>
              <TextBox x:Name="AtNotas" Style="{StaticResource AtLongo}" AutomationProperties.Name="Notas internas"/>
              <TextBlock Text="Solu&#231;&#227;o aplicada ou pend&#234;ncia para o pr&#243;ximo n&#237;vel" TextWrapping="Wrap"/>
              <TextBox x:Name="AtResultado" Style="{StaticResource AtLongo}" AutomationProperties.Name="Solu&#231;&#227;o ou pend&#234;ncia" MinHeight="60"/>
              <TextBlock Text="O que informar ao cliente (opcional)" TextWrapping="Wrap"/>
              <TextBox x:Name="AtPublico" Style="{StaticResource AtLongo}" AutomationProperties.Name="O que informar ao cliente" MinHeight="54"/>
              <CheckBox x:Name="AtValidado" Content="Solu&#231;&#227;o validada com o solicitante" Foreground="White" Margin="0,0,0,14"/>
              <WrapPanel>
                <Button x:Name="AtEncerrar" Content="Revisar encerramento" Style="{StaticResource Botao}" Background="#096F70" Margin="0,0,8,6"/>
                <Button x:Name="AtEscalar" Content="Escalar para N2" Style="{StaticResource Botao}" Margin="0,0,8,6"/>
                <Button x:Name="AtDescartar" Content="Descartar ficha" Style="{StaticResource Link}" Foreground="#FFB340" Margin="6,0,0,6"/>
              </WrapPanel>
              <TextBlock x:Name="AtLinhaTitulo" FontSize="12" FontWeight="SemiBold" Foreground="#58DDCD" Margin="0,16,0,8" TextWrapping="Wrap"/>
              <StackPanel x:Name="AtLinha"/>
            </StackPanel>
            <StackPanel x:Name="AtRevisao" Visibility="Collapsed">
              <TextBlock x:Name="AtInstrucao" TextWrapping="Wrap" Foreground="#AEC1CF" Margin="0,0,0,12"/>
              <DockPanel>
                <Button x:Name="AtCopiarInterno" Style="{StaticResource Link}" Content="Copiar nota interna" DockPanel.Dock="Right"/>
                <TextBlock x:Name="AtTipoNota" FontWeight="SemiBold" VerticalAlignment="Center" TextWrapping="Wrap"/>
              </DockPanel>
              <TextBox x:Name="AtInterno" Style="{StaticResource AtLongo}" MinHeight="155" MaxHeight="245" AutomationProperties.Name="Nota interna"/>
              <DockPanel>
                <Button x:Name="AtCopiarCliente" Style="{StaticResource Link}" Content="Copiar resposta" DockPanel.Dock="Right"/>
                <TextBlock Text="Resposta ao cliente" FontWeight="SemiBold" VerticalAlignment="Center"/>
              </DockPanel>
              <TextBox x:Name="AtResposta" Style="{StaticResource AtLongo}" MinHeight="92" AutomationProperties.Name="Resposta ao cliente"/>
              <WrapPanel x:Name="AtDecisao">
                <Button x:Name="AtConfirmar" Style="{StaticResource Botao}" Background="#096F70" Margin="0,0,8,6"/>
                <Button x:Name="AtVoltar" Content="Voltar &#224; ficha" Style="{StaticResource Botao}" Margin="0,0,8,6"/>
              </WrapPanel>
              <StackPanel x:Name="AtPassagem" Visibility="Collapsed">
                <TextBlock Text="Quem vai assumir nesta esta&#231;&#227;o?"/>
                <TextBox x:Name="AtSucessor" AutomationProperties.Name="Novo analista"/>
                <Button x:Name="AtAssumir" Style="{StaticResource Botao}" Background="#096F70" HorizontalAlignment="Left" Margin="0,0,0,8"/>
              </StackPanel>
              <Button x:Name="AtNova" Content="Novo atendimento" Style="{StaticResource Botao}" HorizontalAlignment="Left" Visibility="Collapsed"/>
            </StackPanel>
          </StackPanel>
        </ScrollViewer>
      </DockPanel>
'@
  $TT_Suporte = @'
          <WrapPanel x:Name="FavoritosInicio" Margin="0,0,0,4"/>
          <StackPanel x:Name="AcoesN1" Margin="0,0,0,12">
            <TextBlock Text="N1   /   COLETA E DIAGN&#211;STICO" Foreground="#58DDCD" FontWeight="SemiBold" FontSize="11" Margin="0,0,0,6"/>
            <WrapPanel>
              <Button x:Name="RedeRapida" Style="{StaticResource Botao}" Background="#096F70" Content="Testar rede e gerar HTML" Margin="0,0,6,6" ToolTip="Gateway, DNS e internet. Salva evid&#234;ncia local com IPs."/>
              <Button x:Name="ResumoPC" Style="{StaticResource Botao}" Content="Resumo do PC" Margin="0,0,6,6"/>
              <Button x:Name="TicketN1" Style="{StaticResource Botao}" Content="Copiar dados do PC" Margin="0,0,6,6"/>
            </WrapPanel>
          </StackPanel>
          <StackPanel x:Name="FerramentasBusca"/>
          <StackPanel x:Name="Painel365" Margin="0,0,0,12">
            <DockPanel>
              <Button x:Name="Limpar365" DockPanel.Dock="Right" Style="{StaticResource Link}" Content="Limpar todas as fichas" Visibility="Collapsed"/>
              <TextBlock Text="N1   /   MICROSOFT 365" Foreground="#58DDCD" FontWeight="SemiBold" FontSize="11" VerticalAlignment="Center"/>
            </DockPanel>
            <DockPanel Margin="0,6,0,0">
              <Button x:Name="OfficeN1" DockPanel.Dock="Top" HorizontalAlignment="Left" Style="{StaticResource Link}" Content="Diagnosticar Outlook e OneDrive neste PC" Margin="0,0,0,8"/>
              <WrapPanel x:Name="Guias365"/>
            </DockPanel>
            <Border x:Name="Ficha365" Background="#0F1C29" CornerRadius="12" Padding="14" Visibility="Collapsed">
              <StackPanel>
                <DockPanel>
                  <Button x:Name="Fechar365" DockPanel.Dock="Right" Style="{StaticResource Link}" Content="Recolher"/>
                  <TextBlock x:Name="Titulo365" Foreground="White" FontSize="16" FontWeight="SemiBold" TextWrapping="Wrap"/>
                </DockPanel>
                <TextBlock Text="Marque o que verificou. Nenhuma consulta ou altera&#231;&#227;o &#233; feita na conta." Foreground="#AEC1CF" TextWrapping="Wrap" Margin="0,4,0,10"/>
                <StackPanel x:Name="Itens365"/>
                <TextBlock Text="Resultado e pr&#243;ximo passo (sem senhas ou c&#243;digos)" TextWrapping="Wrap" Margin="0,8,0,5"/>
                <TextBox x:Name="Notas365" AutomationProperties.Name="Resultado e pr&#243;ximo passo" Style="{StaticResource Caixa}" CaretBrush="White" AcceptsReturn="True" TextWrapping="Wrap" VerticalScrollBarVisibility="Auto" MinHeight="60" MaxHeight="110" Padding="10,6"/>
                <WrapPanel Margin="0,10,0,0">
                  <Button x:Name="Copiar365" Style="{StaticResource Botao}" Background="#096F70" Content="Copiar resumo"/>
                  <Button x:Name="Zerar365" Style="{StaticResource Link}" Content="Limpar roteiro" Margin="12,0"/>
                  <TextBlock x:Name="Estado365" Foreground="#58DDCD" VerticalAlignment="Center" TextWrapping="Wrap"/>
                </WrapPanel>
              </StackPanel>
            </Border>
          </StackPanel>
          <TextBlock x:Name="LegendaProblemas" Text="ROTEIROS POR SINTOMA" FontSize="11" Foreground="#58DDCD" FontWeight="SemiBold" Margin="0,0,0,8"/>
'@
  $TT_Marca = @'
      <StackPanel DockPanel.Dock="Top" Orientation="Horizontal" Margin="18,20,0,22">
        <Border Background="#58DDCD" CornerRadius="9" Width="32" Height="32">
          <Path Stroke="#09131E" StrokeThickness="2" StrokeLineJoin="Round" Data="M4,16 L10,16 14,7 18,24 22,16 28,16"/>
        </Border>
        <TextBlock Margin="10,0,0,0" VerticalAlignment="Center" FontSize="20" FontWeight="SemiBold"><Run Foreground="White">Tecno</Run><Run Foreground="#58DDCD">Tools</Run></TextBlock>
      </StackPanel>
      <TextBlock DockPanel.Dock="Top" Margin="21,0,0,8" Text="ATENDIMENTO" Foreground="#90ACBF" FontSize="11" FontWeight="SemiBold"/>
'@
  $TT_N2 = @'
      <Border DockPanel.Dock="Bottom" Background="#152534" CornerRadius="10" Margin="10,4,10,0" Padding="10,9">
        <StackPanel>
          <TextBlock Text="N2   /   SUPORTE" Foreground="#58DDCD" FontSize="11" FontWeight="SemiBold" Margin="0,0,0,4"/>
          <Button x:Name="RelatorioN2" Style="{StaticResource Link}" Content="Diagn&#243;stico completo" Margin="0,3"/>
          <Button x:Name="ReparosN2" Style="{StaticResource Link}" Content="Rede e reparos" Margin="0,3"/>
          <Button x:Name="OfficeN2" Style="{StaticResource Link}" Content="Outlook e OneDrive" Margin="0,3" ToolTip="Diagn&#243;stico e reparos locais"/>
        </StackPanel>
      </Border>
'@
  $TT_Inicio = @'
        <DockPanel DockPanel.Dock="Top" Margin="0,0,8,12">
          <Button x:Name="AtAcesso" DockPanel.Dock="Right" Style="{StaticResource Botao}" Background="#096F70" Content="Novo atendimento" Margin="8,0,0,0"/>
          <TextBlock Text="Central de atendimento" Style="{StaticResource Titulao}" FontSize="26" VerticalAlignment="Center"/>
        </DockPanel>
        <Grid DockPanel.Dock="Top" Margin="0,0,8,16">
          <TextBox x:Name="Sintoma" AutomationProperties.Name="Sintomas ou ferramentas" Style="{StaticResource Caixa}" CaretBrush="White" Padding="38,10,74,10"/>
          <TextBlock Text="&#xE721;" FontFamily="Segoe MDL2 Assets" Margin="14,0" VerticalAlignment="Center" Foreground="#58DDCD" IsHitTestVisible="False"/>
          <TextBlock x:Name="DicaBusca" Text="Sintomas ou ferramentas   (Ctrl+F)" Margin="40,0,0,0" VerticalAlignment="Center" Foreground="#AEC1CF" IsHitTestVisible="False"/>
          <Button x:Name="LimparBusca" Content="Limpar" Style="{StaticResource Link}" HorizontalAlignment="Right" Margin="0,0,14,0" Visibility="Collapsed"/>
        </Grid>
        <TextBlock x:Name="SemSintoma" DockPanel.Dock="Top" Text="Nenhum resultado. Tente outro termo." TextWrapping="Wrap" Margin="0,4,0,16" Visibility="Collapsed"/>
'@
  $TT_Equipamento = @'
          <Border Background="#0F1C29" BorderBrush="#294154" BorderThickness="1" CornerRadius="14" Padding="18,14" Margin="0,12,0,0"><StackPanel>
            <TextBlock Text="EQUIPAMENTO" Foreground="#58DDCD" FontSize="11" FontWeight="SemiBold" Margin="0,0,0,4"/>
'@
} else {
  $TT_Marca = @'
      <TextBlock DockPanel.Dock="Top" Margin="21,20,12,16" FontSize="18" FontWeight="SemiBold" FontFamily="Segoe UI Variable Display, Segoe UI"><Run Foreground="#7C9BFF">Tecno</Run><Run Foreground="#9AD2EC">Tools</Run></TextBlock>
'@
  $TT_Inicio = @'
        <TextBlock DockPanel.Dock="Top" Text="O que est&#225; acontecendo?" Style="{StaticResource Titulao}" FontSize="27"/>
        <TextBlock DockPanel.Dock="Top" Text="Escolha o problema e siga o caminho at&#233; resolver." Foreground="#A3AEBD" Margin="0,4,0,14"/>
'@
  $TT_Equipamento = @'
          <Border Background="#10151F" CornerRadius="14" Padding="18,14" Margin="0,12,0,0"><StackPanel>
'@
}
$TT_JanelaXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="TecnoTools" Width="1040" Height="720" MinWidth="700" MinHeight="460" WindowStartupLocation="CenterScreen"
        Background="#09131E" Foreground="#E8ECF2" FontFamily="Segoe UI Variable Text, Segoe UI" FontSize="14" UseLayoutRounding="True">
  <Window.Resources>
    <Style x:Key="Botao" TargetType="Button">
      <Setter Property="Foreground" Value="#E8ECF2"/><Setter Property="Background" Value="#263145"/><Setter Property="MinWidth" Value="104"/>
      <Setter Property="Margin" Value="10,0,0,0"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="FontWeight" Value="SemiBold"/><Setter Property="FocusVisualStyle" Value="{x:Null}"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
        <Grid RenderTransformOrigin="0.5,0.5"><Grid.RenderTransform><ScaleTransform x:Name="s"/></Grid.RenderTransform>
          <Border x:Name="f" BorderBrush="#FFFFFF" BorderThickness="2" CornerRadius="21" Margin="-3" Opacity="0"/>
          <Border x:Name="b" Background="{TemplateBinding Background}" CornerRadius="18" Padding="20,9"><ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center">
            <ContentPresenter.Resources><Style TargetType="TextBlock"><Setter Property="TextTrimming" Value="CharacterEllipsis"/></Style></ContentPresenter.Resources></ContentPresenter></Border>
          <Border x:Name="h" Background="#FFFFFF" CornerRadius="18" Opacity="0" IsHitTestVisible="False"/>
        </Grid>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True">
            <Trigger.EnterActions><BeginStoryboard><Storyboard><DoubleAnimation Storyboard.TargetName="h" Storyboard.TargetProperty="Opacity" To="0.10" Duration="0:0:0.12"/></Storyboard></BeginStoryboard></Trigger.EnterActions>
            <Trigger.ExitActions><BeginStoryboard><Storyboard><DoubleAnimation Storyboard.TargetName="h" Storyboard.TargetProperty="Opacity" To="0" Duration="0:0:0.2"/></Storyboard></BeginStoryboard></Trigger.ExitActions>
          </Trigger>
          <Trigger Property="IsPressed" Value="True">
            <Trigger.EnterActions><BeginStoryboard><Storyboard><DoubleAnimation Storyboard.TargetName="s" Storyboard.TargetProperty="ScaleX" To="0.95" Duration="0:0:0.08"/><DoubleAnimation Storyboard.TargetName="s" Storyboard.TargetProperty="ScaleY" To="0.95" Duration="0:0:0.08"/></Storyboard></BeginStoryboard></Trigger.EnterActions>
            <Trigger.ExitActions><BeginStoryboard><Storyboard>
              <DoubleAnimation Storyboard.TargetName="s" Storyboard.TargetProperty="ScaleX" To="1" Duration="0:0:0.28"><DoubleAnimation.EasingFunction><BackEase EasingMode="EaseOut" Amplitude="0.8"/></DoubleAnimation.EasingFunction></DoubleAnimation>
              <DoubleAnimation Storyboard.TargetName="s" Storyboard.TargetProperty="ScaleY" To="1" Duration="0:0:0.28"><DoubleAnimation.EasingFunction><BackEase EasingMode="EaseOut" Amplitude="0.8"/></DoubleAnimation.EasingFunction></DoubleAnimation>
            </Storyboard></BeginStoryboard></Trigger.ExitActions>
          </Trigger>
          <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="f" Property="Opacity" Value="0.9"/></Trigger>
          <Trigger Property="IsEnabled" Value="False"><Setter TargetName="b" Property="Background" Value="#1B2332"/><Setter Property="Foreground" Value="#6E7A8C"/></Trigger>
        </ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style x:Key="Linha" TargetType="Button">
      <Setter Property="Foreground" Value="#E8ECF2"/><Setter Property="Background" Value="#152534"/><Setter Property="BorderBrush" Value="#294154"/><Setter Property="Margin" Value="0,0,0,6"/><Setter Property="FocusVisualStyle" Value="{x:Null}"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
        <Grid RenderTransformOrigin="0.5,0.5"><Grid.RenderTransform><ScaleTransform x:Name="s"/></Grid.RenderTransform>
          <Border x:Name="b" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="1" CornerRadius="12"/>
          <Border x:Name="h" Background="#FFFFFF" CornerRadius="12" Opacity="0"/>
          <Border Background="Transparent" Padding="14,11"><ContentPresenter VerticalAlignment="Center"/></Border>
        </Grid>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True">
            <Trigger.EnterActions><BeginStoryboard><Storyboard><DoubleAnimation Storyboard.TargetName="h" Storyboard.TargetProperty="Opacity" To="0.05" Duration="0:0:0.12"/></Storyboard></BeginStoryboard></Trigger.EnterActions>
            <Trigger.ExitActions><BeginStoryboard><Storyboard><DoubleAnimation Storyboard.TargetName="h" Storyboard.TargetProperty="Opacity" To="0" Duration="0:0:0.2"/></Storyboard></BeginStoryboard></Trigger.ExitActions>
          </Trigger>
          <Trigger Property="IsPressed" Value="True">
            <Trigger.EnterActions><BeginStoryboard><Storyboard><DoubleAnimation Storyboard.TargetName="s" Storyboard.TargetProperty="ScaleX" To="0.98" Duration="0:0:0.08"/><DoubleAnimation Storyboard.TargetName="s" Storyboard.TargetProperty="ScaleY" To="0.98" Duration="0:0:0.08"/></Storyboard></BeginStoryboard></Trigger.EnterActions>
            <Trigger.ExitActions><BeginStoryboard><Storyboard><DoubleAnimation Storyboard.TargetName="s" Storyboard.TargetProperty="ScaleX" To="1" Duration="0:0:0.2"/><DoubleAnimation Storyboard.TargetName="s" Storyboard.TargetProperty="ScaleY" To="1" Duration="0:0:0.2"/></Storyboard></BeginStoryboard></Trigger.ExitActions>
          </Trigger>
          <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="b" Property="BorderBrush" Value="#58DDCD"/></Trigger>
        </ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style x:Key="Marca" TargetType="CheckBox">
      <Setter Property="Foreground" Value="#E8ECF2"/><Setter Property="Margin" Value="0,0,0,4"/><Setter Property="FocusVisualStyle" Value="{x:Null}"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="CheckBox">
        <Border x:Name="f" Background="#152534" BorderBrush="Transparent" BorderThickness="1" CornerRadius="10" Padding="12,8">
          <DockPanel>
            <Border x:Name="b" DockPanel.Dock="Left" Width="22" Height="22" CornerRadius="11" BorderBrush="#8793A5" BorderThickness="1.5" Margin="0,0,12,0" VerticalAlignment="Center" RenderTransformOrigin="0.5,0.5">
              <Border.RenderTransform><ScaleTransform x:Name="s"/></Border.RenderTransform>
              <Path x:Name="v" Data="M 5,10 L 8.5,13.5 L 14.5,6.5" Stroke="#FFFFFF" StrokeThickness="2" StrokeStartLineCap="Round" StrokeEndLineCap="Round" Visibility="Hidden"/></Border>
            <ContentPresenter VerticalAlignment="Center"/>
          </DockPanel></Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="f" Property="Background" Value="#1C2534"/></Trigger>
          <Trigger Property="IsChecked" Value="True"><Setter TargetName="v" Property="Visibility" Value="Visible"/><Setter TargetName="b" Property="Background" Value="#096F70"/><Setter TargetName="b" Property="BorderBrush" Value="#096F70"/><Setter TargetName="f" Property="Background" Value="#123F45"/>
            <Trigger.EnterActions><BeginStoryboard><Storyboard>
              <DoubleAnimation Storyboard.TargetName="s" Storyboard.TargetProperty="ScaleX" From="0.7" To="1" Duration="0:0:0.26"><DoubleAnimation.EasingFunction><BackEase EasingMode="EaseOut" Amplitude="1"/></DoubleAnimation.EasingFunction></DoubleAnimation>
              <DoubleAnimation Storyboard.TargetName="s" Storyboard.TargetProperty="ScaleY" From="0.7" To="1" Duration="0:0:0.26"><DoubleAnimation.EasingFunction><BackEase EasingMode="EaseOut" Amplitude="1"/></DoubleAnimation.EasingFunction></DoubleAnimation>
            </Storyboard></BeginStoryboard></Trigger.EnterActions></Trigger>
          <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="f" Property="BorderBrush" Value="#58DDCD"/></Trigger>
        </ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style x:Key="Etiqueta" TargetType="Button">
      <Setter Property="Foreground" Value="#E8ECF2"/><Setter Property="FontSize" Value="12.5"/><Setter Property="Margin" Value="0,0,6,6"/><Setter Property="FocusVisualStyle" Value="{x:Null}"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
        <Border x:Name="b" Background="#1F2C52" BorderBrush="Transparent" BorderThickness="1" CornerRadius="12" Padding="11,3"><ContentPresenter/></Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="b" Property="Background" Value="#2A3A6C"/></Trigger>
          <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="b" Property="BorderBrush" Value="#FFFFFF"/></Trigger>
        </ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style x:Key="Link" TargetType="Button">
      <Setter Property="Foreground" Value="#58DDCD"/><Setter Property="FontSize" Value="12.5"/><Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="FocusVisualStyle" Value="{x:Null}"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button"><Border Background="Transparent" Padding="0,3"><ContentPresenter/></Border></ControlTemplate></Setter.Value></Setter>
      <Style.Triggers>
        <Trigger Property="IsMouseOver" Value="True"><Setter Property="Foreground" Value="#FFFFFF"/></Trigger>
        <Trigger Property="IsKeyboardFocused" Value="True"><Setter Property="Foreground" Value="#FFFFFF"/></Trigger>
      </Style.Triggers>
    </Style>
    <Style x:Key="MenuLinha" TargetType="ContextMenu">
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ContextMenu">
        <Border Background="#1F2838" BorderBrush="#3A475E" BorderThickness="1" CornerRadius="10" Padding="5"><StackPanel IsItemsHost="True" KeyboardNavigation.DirectionalNavigation="Cycle"/></Border>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style x:Key="MenuAcao" TargetType="MenuItem">
      <Setter Property="Foreground" Value="#E8ECF2"/><Setter Property="FontSize" Value="14"/><Setter Property="FocusVisualStyle" Value="{x:Null}"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="MenuItem">
        <Border x:Name="b" Background="Transparent" CornerRadius="6" Padding="14,8"><ContentPresenter ContentSource="Header"/></Border>
        <ControlTemplate.Triggers><Trigger Property="IsHighlighted" Value="True"><Setter TargetName="b" Property="Background" Value="#096F70"/><Setter Property="Foreground" Value="#FFFFFF"/></Trigger></ControlTemplate.Triggers>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style TargetType="ListBoxItem">
      <Setter Property="Foreground" Value="#C3CBD8"/><Setter Property="Margin" Value="10,0,10,3"/><Setter Property="FocusVisualStyle" Value="{x:Null}"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ListBoxItem">
        <Border x:Name="b" Background="Transparent" BorderBrush="Transparent" BorderThickness="1" CornerRadius="9" Padding="10,8"><ContentPresenter/></Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="b" Property="Background" Value="#1A2231"/></Trigger>
          <Trigger Property="IsSelected" Value="True"><Setter TargetName="b" Property="Background" Value="#24345F"/><Setter Property="Foreground" Value="#FFFFFF"/></Trigger>
          <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="b" Property="BorderBrush" Value="#58DDCD"/></Trigger>
          <Trigger Property="IsEnabled" Value="False"><Setter Property="Foreground" Value="#6E7A8C"/></Trigger>
        </ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style x:Key="Caixa" TargetType="Control">
      <Setter Property="Background" Value="#152534"/><Setter Property="Foreground" Value="#FFFFFF"/><Setter Property="BorderBrush" Value="#36435A"/><Setter Property="FocusVisualStyle" Value="{x:Null}"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Control">
        <Border x:Name="b" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="1" CornerRadius="10"><ScrollViewer x:Name="PART_ContentHost"/></Border>
        <ControlTemplate.Triggers><Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="b" Property="BorderBrush" Value="#58DDCD"/></Trigger></ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style TargetType="ScrollBar">
      <Setter Property="Width" Value="10"/><Setter Property="MinWidth" Value="10"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ScrollBar">
        <Track x:Name="PART_Track" IsDirectionReversed="True"><Track.Thumb><Thumb><Thumb.Template><ControlTemplate TargetType="Thumb">
          <Border Background="#3A475E" CornerRadius="3" Margin="3,0,1,0"/></ControlTemplate></Thumb.Template></Thumb></Track.Thumb></Track>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style x:Key="Corta" TargetType="TextBlock">
      <Setter Property="Foreground" Value="#AEC1CF"/><Setter Property="TextWrapping" Value="Wrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/><Setter Property="ToolTip" Value="{Binding Text, RelativeSource={RelativeSource Self}}"/>
      <Style.Triggers><Trigger Property="Text" Value=""><Setter Property="ToolTip" Value="{x:Null}"/></Trigger></Style.Triggers>
    </Style>
    <Style x:Key="Titulao" TargetType="TextBlock">
      <Setter Property="FontFamily" Value="Segoe UI Variable Display, Segoe UI"/><Setter Property="FontSize" Value="24"/><Setter Property="FontWeight" Value="SemiBold"/><Setter Property="Foreground" Value="#FFFFFF"/><Setter Property="TextWrapping" Value="Wrap"/>
    </Style>
  </Window.Resources>
  <Grid>
    <Grid.ColumnDefinitions><ColumnDefinition Width="206"/><ColumnDefinition/></Grid.ColumnDefinitions>
    <DockPanel Background="#0F1C29">
<!--Marca-->
      <TextBlock x:Name="Versao" DockPanel.Dock="Bottom" Margin="21,2,12,16" FontSize="12" Foreground="#8793A5"/>
      <Button x:Name="IrTexto" DockPanel.Dock="Bottom" Content="Menu de texto" Style="{StaticResource Link}" Margin="21,10,12,0"/>
      <Border x:Name="Aviso" DockPanel.Dock="Bottom" Margin="10,8,10,0" Padding="12,10" CornerRadius="12" Background="#2A2113" Visibility="Collapsed"><StackPanel>
        <TextBlock Text="Reinicie o computador para concluir as mudan&#231;as." FontSize="12.5" Foreground="#FFB340" TextWrapping="Wrap"/>
        <Button x:Name="Reiniciar" Content="Reiniciar agora" Style="{StaticResource Link}" Margin="0,4,0,0"/>
      </StackPanel></Border>
<!--N2-->      <ListBox x:Name="Menu" AutomationProperties.Name="Grupos"><ListBox.Template><ControlTemplate TargetType="ListBox"><ScrollViewer VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled"><ItemsPresenter/></ScrollViewer></ControlTemplate></ListBox.Template></ListBox>
    </DockPanel>
    <Grid Grid.Column="1" Margin="28,22,20,20">
      <DockPanel x:Name="PagInicio">
<!--Inicio-->
        <ScrollViewer VerticalScrollBarVisibility="Auto" Focusable="False"><StackPanel Margin="0,0,8,0">
<!--Suporte-->          <UniformGrid x:Name="Problemas" Columns="3" Margin="0,0,-8,0"/>
<!--Equipamento-->
            <DockPanel><Button x:Name="DadosChamado" DockPanel.Dock="Right" Content="Copiar dados do chamado" Style="{StaticResource Link}" Margin="12,0,0,0"/>
              <TextBlock x:Name="Equipamento" FontSize="15" FontWeight="SemiBold" Foreground="#FFFFFF" TextWrapping="Wrap"/></DockPanel>
            <UniformGrid x:Name="Dados" Columns="3" Margin="0,6,0,0"/>
          </StackPanel></Border>
        </StackPanel></ScrollViewer>
      </DockPanel>
<!--Ficha-->      <DockPanel x:Name="PagOpcoes" Visibility="Collapsed">
        <TextBlock x:Name="TituloSecao" DockPanel.Dock="Top" Style="{StaticResource Titulao}" Margin="0,0,0,14"/>
        <ScrollViewer x:Name="RolaOpcoes" VerticalScrollBarVisibility="Auto" Focusable="False"><StackPanel x:Name="Opcoes" Margin="0,0,8,0"/></ScrollViewer>
      </DockPanel>
      <DockPanel x:Name="PagCaminho" Visibility="Collapsed">
        <Button x:Name="OutroProblema" DockPanel.Dock="Top" Content="&#x2039; Problemas" Style="{StaticResource Link}" FontSize="13.5"/>
        <TextBlock x:Name="TituloCaminho" DockPanel.Dock="Top" Style="{StaticResource Titulao}"/>
        <TextBlock x:Name="SubCaminho" DockPanel.Dock="Top" Foreground="#AEC1CF" TextWrapping="Wrap" Margin="0,4,0,16"/>
        <DockPanel DockPanel.Dock="Bottom" Margin="0,14,8,0">
          <Button x:Name="Seguir" DockPanel.Dock="Right" Style="{StaticResource Botao}" Background="#096F70" Foreground="#FFFFFF"/>
          <Button x:Name="Resolvido" DockPanel.Dock="Right" Content="Resolvido" Style="{StaticResource Botao}"/>
          <TextBlock/>
        </DockPanel>
        <ScrollViewer VerticalScrollBarVisibility="Auto" Focusable="False"><StackPanel x:Name="Passos" Margin="0,0,8,0"/></ScrollViewer>
      </DockPanel>
      <DockPanel x:Name="PagTarefa" Visibility="Collapsed" Margin="0,0,8,0">
        <WrapPanel x:Name="Trilha" DockPanel.Dock="Top" Margin="0,0,0,12" Visibility="Collapsed"/>
        <DockPanel DockPanel.Dock="Top" Margin="0,0,0,14">
          <Grid x:Name="Palco" DockPanel.Dock="Left" Width="64" Height="64" Margin="0,0,16,0">
            <Ellipse x:Name="Onda" Width="46" Height="46" StrokeThickness="2" Opacity="0" RenderTransformOrigin="0.5,0.5"/>
            <Ellipse x:Name="Disco" Width="58" Height="58" RenderTransformOrigin="0.5,0.5"/>
            <TextBlock x:Name="Icone" FontFamily="Segoe Fluent Icons, Segoe MDL2 Assets" FontSize="26" HorizontalAlignment="Center" VerticalAlignment="Center"/>
            <Path x:Name="Certo" Data="M 20,33 L 29,42 L 45,24" StrokeThickness="4" StrokeStartLineCap="Round" StrokeEndLineCap="Round" StrokeLineJoin="Round" StrokeDashArray="12" StrokeDashOffset="12" Visibility="Collapsed"/>
          </Grid>
          <Button x:Name="Copiar" DockPanel.Dock="Right" Content="Copiar texto" Style="{StaticResource Link}" VerticalAlignment="Center" Margin="12,0,0,0"/>
          <StackPanel VerticalAlignment="Center"><TextBlock x:Name="TituloTarefa" Style="{StaticResource Titulao}" FontSize="22"/><TextBlock x:Name="Fase" Style="{StaticResource Corta}" FontSize="13" MaxHeight="36" Margin="0,2,0,0"/></StackPanel>
        </DockPanel>
        <DockPanel DockPanel.Dock="Bottom" MinHeight="36" Margin="0,14,0,0">
          <Button x:Name="Principal" DockPanel.Dock="Right" RenderTransformOrigin="0.5,0.5" Stylus.IsPressAndHoldEnabled="False"><Button.Style><Style TargetType="Button" BasedOn="{StaticResource Botao}"><Setter Property="Foreground" Value="#FFFFFF"/></Style></Button.Style></Button>
          <Button x:Name="Pular" DockPanel.Dock="Right" Style="{StaticResource Botao}" Content="Pular" ToolTip="Avan&#231;ar sem aplicar esta sele&#231;&#227;o" Visibility="Collapsed"/>
          <Button x:Name="Secundario" DockPanel.Dock="Right" Style="{StaticResource Botao}"/>
          <TextBlock x:Name="Estado" Style="{StaticResource Corta}" VerticalAlignment="Center" MaxHeight="58" AutomationProperties.LiveSetting="Polite"/>
        </DockPanel>
        <WrapPanel x:Name="Atalhos" DockPanel.Dock="Bottom" Margin="0,12,0,-4" Visibility="Collapsed"/>
        <Border x:Name="Folha" DockPanel.Dock="Bottom" CornerRadius="14" Padding="18,14" Margin="0,12,0,0" BorderThickness="1" Visibility="Collapsed"><StackPanel>
          <TextBlock x:Name="PergTexto" FontSize="16" FontWeight="SemiBold" Foreground="#FFFFFF" TextWrapping="Wrap" AutomationProperties.LiveSetting="Assertive"/>
          <TextBlock x:Name="PergEfeito" TextWrapping="Wrap" Margin="0,5,0,0"/>
          <Border x:Name="Contagem" Height="4" CornerRadius="2" Background="#FFB340" Margin="0,12,0,0" RenderTransformOrigin="0,0.5" Visibility="Collapsed"/>
        </StackPanel></Border>
        <DockPanel x:Name="PagMarcados" DockPanel.Dock="Bottom" Margin="0,12,0,0" Visibility="Collapsed">
          <DockPanel DockPanel.Dock="Top" Margin="0,0,0,6">
            <Button x:Name="Desmarcar" DockPanel.Dock="Right" Content="Desmarcar todos" Style="{StaticResource Link}"/>
            <TextBlock Text="Selecionados" FontSize="12.5" Foreground="#AEC1CF" VerticalAlignment="Center"/>
          </DockPanel>
          <ScrollViewer MaxHeight="66" VerticalScrollBarVisibility="Auto" Focusable="False"><WrapPanel x:Name="Marcados"/></ScrollViewer>
        </DockPanel>
        <Border x:Name="Andamento" DockPanel.Dock="Top" Height="5" CornerRadius="2.5" Background="#1C2534" Margin="0,0,0,12" Visibility="Collapsed"><Border x:Name="Barrinha" CornerRadius="2.5" Background="#58DDCD" RenderTransformOrigin="0,0.5"/></Border>
        <Grid>
          <Grid.RowDefinitions><RowDefinition x:Name="LinhaSaida"/><RowDefinition x:Name="LinhaLista" Height="Auto"/></Grid.RowDefinitions>
          <Border x:Name="CaixaSaida" Background="#0F1C29" CornerRadius="14" BorderThickness="1" Padding="5,7">
            <Border.Style><Style TargetType="Border"><Style.Triggers><Trigger Property="IsKeyboardFocusWithin" Value="True"><Setter Property="BorderBrush" Value="#58DDCD"/></Trigger></Style.Triggers></Style></Border.Style>
            <RichTextBox x:Name="Saida" AutomationProperties.Name="Resultado" IsReadOnly="True" Background="Transparent" Foreground="#E8ECF2" BorderThickness="0" Padding="8,4" FontSize="13.5" VerticalScrollBarVisibility="Auto"/></Border>
          <DockPanel x:Name="PagLista" Grid.Row="1" Visibility="Collapsed">
            <TextBlock x:Name="Pergunta" DockPanel.Dock="Top" TextWrapping="Wrap" FontSize="15" Margin="0,10,0,10"/>
            <TextBox x:Name="Campo" DockPanel.Dock="Top" Style="{StaticResource Caixa}" CaretBrush="#FFFFFF" Padding="12,9" Margin="0,0,0,10"/>
            <PasswordBox x:Name="Senha" DockPanel.Dock="Top" Style="{StaticResource Caixa}" CaretBrush="#FFFFFF" Padding="12,9" Margin="0,0,0,10"/>
            <ScrollViewer x:Name="RolaLista" VerticalScrollBarVisibility="Auto" Focusable="False">
              <StackPanel><StackPanel x:Name="Lista"/><TextBlock x:Name="Notas" TextWrapping="Wrap" FontSize="12.5" Foreground="#AEC1CF" Margin="4,10,8,0"/></StackPanel>
            </ScrollViewer>
          </DockPanel>
        </Grid>
      </DockPanel>
    </Grid>
    <Border x:Name="Moldura" Grid.ColumnSpan="2" BorderBrush="#FF6961" BorderThickness="3" Opacity="0" IsHitTestVisible="False"/>
  </Grid>
</Window>
'@

$TT_JanelaXaml = $TT_JanelaXaml.Replace('<!--Marca-->', $TT_Marca).Replace('<!--Inicio-->', $TT_Inicio).Replace('<!--Equipamento-->', $TT_Equipamento).Replace('<!--Suporte-->', $TT_Suporte).Replace('<!--N2-->', $TT_N2).Replace('<!--Ficha-->', $TT_Ficha)
$TT_CoresJanela = @{ texto = '#E8ECF2'; dim = '#AEC1CF'; ok = '#32D074'; aviso = '#FFB340'; erro = '#FF6961'; azul = '#58DDCD'; ciano = '#9AD2EC'; destaque = '#58DDCD'
  botao = '#096F70'; tecla = '#263145'; cartao = '#152534'; escolhido = '#123F45'; fundoPerigo = '#2A1518'; perigoVazio = '#7A2620'; perigoCheio = '#D92D20' }
if ($TT_Interface -eq 'classica') {
  $classicas = @{ '#152534'='#161D2A'; '#0F1C29'='#10151F'; '#09131E'='#0B0F17'; '#294154'='#232D3F'; '#58DDCD'='#7C9BFF'; '#096F70'='#3D62E6'; '#123F45'='#1A2542'; '#AEC1CF'='#A3AEBD' }
  foreach ($cor in $classicas.Keys) { $TT_JanelaXaml = $TT_JanelaXaml.Replace($cor, $classicas[$cor]) }
  foreach ($k in @($TT_CoresJanela.Keys)) {
    $cor = $TT_CoresJanela[$k]
    if ($classicas[$cor]) { $TT_CoresJanela[$k] = $classicas[$cor] }
  }
}

# Roda na thread da janela. $Elo = o que as duas pontas compartilham. Texto fixo com acento vem de $Elo.Txt (arquivo ASCII).
$TT_JanelaCodigo = {
  function Texto([string]$Txt, [string]$Tom = 'texto', [double]$Tam = 14) {
    $t = New-Object Windows.Controls.TextBlock
    $t.Text = $Txt; $t.Foreground = $pincel[$Tom]; $t.FontSize = $Tam; $t.TextWrapping = 'Wrap'; $t
  }
  function Glifo([string]$Hex) { [string][char][Convert]::ToInt32($Hex, 16) }
  function Desenho([string]$Hex, [string]$Tom, [double]$Tam) { $t = Texto (Glifo $Hex) $Tom $Tam; $t.FontFamily = $c.Icone.FontFamily; $t.HorizontalAlignment = 'Center'; $t.VerticalAlignment = 'Center'; $t }
  function Moldar($Dentro, $Fundo, [double]$Raio, [string]$Folga) { $b = New-Object Windows.Controls.Border; $b.Background = $Fundo; $b.CornerRadius = $Raio; $b.Padding = $Folga; $b.VerticalAlignment = 'Center'; $b.Child = $Dentro; $b }
  function Lado($El, [string]$Onde, [string]$Margem) { $El.Margin = $Margem; [Windows.Controls.DockPanel]::SetDock($El, $Onde); $El }
  function Ficha([string]$Hex, [string]$Tom) { $f = Moldar (Desenho $Hex $Tom 17) $fraco[$Tom] 10 '0'; $f.Width = 36; $f.Height = 36; $f }
  # Icone, nome + detalhe, estado e tecla a direita: o mesmo desenho para problemas, opcoes e itens de marcar
  function Conteudo($X, [string]$Tecla, $Icone) {
    $d = New-Object Windows.Controls.DockPanel
    if ($Icone) { [void]$d.Children.Add((Lado $Icone Left '0,0,12,0')) }
    if ($Tecla) { [void]$d.Children.Add((Lado (Moldar (Texto $Tecla dim 12.5) $pincel.tecla 6 '8,2') Right '12,0,0,0')) }
    if ($X.Estado) { $q = Lado (Moldar (Texto $X.Estado $X.Cor 12.5) $pincel.tecla 10 '10,3') Right '12,0,0,0'; $q.MaxWidth = 210; [void]$d.Children.Add($q) }   # valor comprido (ordem de boot, porta) nao espreme o nome
    $p = New-Object Windows.Controls.StackPanel; $p.VerticalAlignment = 'Center'; $n = Texto $X.Nome; $n.FontWeight = 'SemiBold'; [void]$p.Children.Add($n)
    if ($X.Detalhe) { [void]$p.Children.Add((Texto $X.Detalhe $(if ($X.Risco) { 'aviso' } else { 'dim' }) 12.5)) }
    if ($X.Perigo) { [void]$p.Children.Add((Texto $X.Perigo erro 12.5)) }
    [void]$d.Children.Add($p); $d
  }
  function Peca([string]$Tipo, [string]$Estilo, $Marca, $Dentro, [string]$Nome, $X) {   # $X: estado, detalhe e perigo para o leitor de tela
    $b = New-Object "Windows.Controls.$Tipo"; $b.Style = $w.FindResource($Estilo); $b.Tag = $Marca; $b.Content = $Dentro
    [Windows.Automation.AutomationProperties]::SetName($b, $Nome); [Windows.Automation.AutomationProperties]::SetHelpText($b, (@($X.Estado, $X.Detalhe, $X.Perigo | Where-Object { $_ }) -join '. ')); $b
  }
  # O leitor de tela so le o texto que mudou se for avisado (evento do .NET 4.7.1; sem ele, nada muda)
  function Avisa($El) { try { [Windows.Automation.Peers.UIElementAutomationPeer]::CreatePeerForElement($El).RaiseAutomationEvent('LiveRegionChanged') } catch { } }
  function Mostra([string]$Nome, $Sim) { $c[$Nome].Visibility = $(if ($Sim) { 'Visible' } else { 'Collapsed' }) }

  # ---- movimento. $V = um valor (vai ate ele) ou varios (passa por todos). $Modo: sempre, mola, quica, reto.
  # Sem animacao (Windows com elas desligadas, area de trabalho remota, video sem aceleracao) tudo aparece ja no estado final.
  function Eixo($El) {
    if ($El.RenderTransform -isnot [Windows.Media.TransformGroup]) {
      $g = New-Object Windows.Media.TransformGroup; foreach ($t in 'Scale', 'Rotate', 'Translate') { $g.Children.Add((New-Object "Windows.Media.${t}Transform")) }
      $El.RenderTransform = $g
    }
    $El.RenderTransform.Children
  }
  function Anima($El, [string]$P, [double[]]$V, [int]$Ms, [string]$Modo) {
    if ($P -eq 'S') { Anima $El SX $V $Ms $Modo; Anima $El SY $V $Ms $Modo; return }
    $e, $dp = $props[$P]; $alvo = $(if ($e -ge 0) { (Eixo $El)[$e] } else { $El })
    if (-not $mexe -or -not $Ms) { $alvo.BeginAnimation($dp, $null); if ($Modo -ne 'sempre') { $alvo.SetValue($dp, $V[-1]) }; return }
    $a = New-Object Windows.Media.Animation.DoubleAnimationUsingKeyFrames; $a.Duration = [TimeSpan]::FromMilliseconds($Ms)
    $s = $(switch ($Modo) { 'mola' { New-Object Windows.Media.Animation.BackEase } 'quica' { New-Object Windows.Media.Animation.BounceEase -Property @{ Bounces = 2; Bounciness = 3 } } 'reto' { $null } 'sempre' { New-Object Windows.Media.Animation.SineEase -Property @{ EasingMode = 'EaseInOut' } } default { New-Object Windows.Media.Animation.CubicEase } })
    for ($i = 0; $i -lt $V.Count; $i++) {
      $q = New-Object Windows.Media.Animation.EasingDoubleKeyFrame; $q.Value = $V[$i]; $q.EasingFunction = $s
      $q.KeyTime = [Windows.Media.Animation.KeyTime]::FromPercent($(if ($V.Count -gt 1) { $i / ($V.Count - 1) } else { 1 })); [void]$a.KeyFrames.Add($q)
    }
    if ($Modo -eq 'sempre') { $a.RepeatBehavior = [Windows.Media.Animation.RepeatBehavior]::Forever; [Windows.Media.Animation.Timeline]::SetDesiredFrameRate($a, 30) }   # leve no acesso remoto
    $alvo.BeginAnimation($dp, $a)
  }
  function Chega($El, [string]$Eixo, [double]$De) { Anima $El $Eixo $De, 0 220; Anima $El O 0, 1 180 }
  function Treme($El) { Anima $El X 0, -7, 6, -4, 3, 0 340 reto }
  function Calma {
    foreach ($p in 'X', 'Y', 'G') { Anima $c.Icone $p 0 0 }; Anima $c.Icone S 1 0; Anima $c.Icone O 1 0
    Anima $c.Onda O 0 0; Anima $c.Onda S 1 0; Anima $c.Moldura O 0 0; Anima $c.Principal S 1 0
  }
  function Cena([string]$Hex, [string]$Tom) {
    Calma; Mostra Certo $false; Mostra Icone $true; $c.Icone.RenderTransformOrigin = '0.5,0.5'
    $c.Icone.Text = Glifo $Hex; $c.Icone.Foreground = $pincel[$Tom]; $c.Disco.Fill = $fraco[$Tom]; $c.Onda.Stroke = $pincel[$Tom]
  }
  # O movimento da opcao: so enquanto ela trabalha. Parado = esperando o analista.
  function Mexer {
    $x = $Elo.Cenas[$st.Tecla]; Cena $x.Icone azul
    $c.Icone.RenderTransformOrigin = $x.Origem; Anima $c.Icone $x.Eixo $x.Passos $x.Ms sempre
  }

  # ---- paginas
  function Pagina([string]$Nome, [double]$De = 14) {
    if ($c.AtTroca -and $Nome -ne 'PagChamado' -and $c.AtTroca.Visibility -eq 'Visible') { FecharTrocaAt }
    if ($c.PagChamado) { Mostra PagChamado ($Nome -eq 'PagChamado') }
    foreach ($n in 'PagInicio', 'PagOpcoes', 'PagCaminho', 'PagTarefa') { Mostra $n ($n -eq $Nome) }
    Chega $c[$Nome] X $De
  }
  # Com uma lista na tela, o que a opcao ja escreveu fica em cima dela, com altura limitada; em janela baixa a lista tem preferencia
  function Area([bool]$Lista) {
    Mostra PagLista $Lista; Mostra CaixaSaida $c.Saida.Document.Blocks.Count
    $c.LinhaSaida.Height = $(if ($Lista) { 'Auto' } else { '*' }); $c.LinhaLista.Height = $(if ($Lista) { '*' } else { 'Auto' })
    $c.CaixaSaida.MaxHeight = $(if ($Lista) { [math]::Max(60.0, [math]::Min(215.0, $w.ActualHeight - 505)) } else { [double]::PositiveInfinity })
    Mostra PagMarcados ($Lista -and $st.Marcar -and $w.ActualHeight -ge 560)   # em janela baixa o espaco e da lista; o botao diz quantos sao
  }
  # Barra de baixo: texto a esquerda e ate dois botoes. $Espera diz o que os botoes respondem; vazio = trabalhando.
  function Barra([string]$Txt, [string]$Tom, [string]$Sec, [string]$Pri, [string]$Espera) {
    if ($c.Sintoma) { $c.OfficeN2.IsEnabled = $c.ReparosN2.IsEnabled = $c.RelatorioN2.IsEnabled = $Espera -eq 'fim' }
    Mostra Pular ($st.Passo -ge 0 -and $Espera -in 'lista', 'escolha')
    $st.Espera = $Espera; $st.Prazo = $null; $st.Arma = ''; $st.Perigo = $false; $st.Desde = Get-Date; $c.Estado.Text = $Txt; $c.Estado.Foreground = $pincel[$Tom]
    foreach ($x in @('Secundario', $Sec), @('Principal', $Pri)) { $b = $c[$x[0]]; $b.Content = $x[1]; $b.IsEnabled = $true; Mostra $x[0] $x[1] }
    $c.Principal.Background = $pincel.botao; Mostra Folha $false; Mostra Contagem $false; Mostra Andamento $false; Mostra Atalhos $false; Mostra Copiar ($Espera -eq 'fim' -and $st.Linhas); Calma
    $c.Principal.IsDefault = $Espera -notin 'pergunta', 'fechar'   # Enter nunca confirma um Sim sem querer
    $c.Menu.IsEnabled = $Espera -in 'lista', 'escolha', 'campo', 'continua', 'fim'; [Windows.Automation.AutomationProperties]::SetHelpText($c.Secundario, '')
  }
  # A tela acabou de trocar: este clique ou tecla ainda era para a anterior (duplo clique, S a mais). Relogio atrasado nao trava.
  function Cedo { $q = ((Get-Date) - $st.Desde).TotalMilliseconds; $q -ge 0 -and $q -lt 500 }
  function Tempo([int]$S) { "$(if ($S -ge 60) { "$([math]::Floor($S / 60)) min " })$($S % 60) s" }
  function Pausa { if ($st.Inicio) { $st.Soma += $st.Inicio.Elapsed.TotalSeconds }; $st.Inicio = $null }
  function Trabalhando([string]$Txt = 'Trabalhando') { Pausa; $st.Inicio = [Diagnostics.Stopwatch]::StartNew(); $st.Fazendo = $Txt; $st.Pct = ''; Barra "$Txt..." dim '' '' ''; Mexer }   # cronometro: a opcao H muda a hora do Windows
  # Respondeu: a contagem recomeca e o PowerShell segue
  function Responder($R) {
    if ($st.Espera -eq 'lista' -or ($R -eq 's' -and $st.Muda -and -not $st.Mudou)) { $st.Pior = 0; $st.Frase = ''; $st.Mudou = $st.Espera -eq 'pergunta' }   # daqui em diante conta o resultado da acao
    Area $false; Trabalhando; $Elo.Respostas.Add($R)
  }
  function Esperar { Barra "$($st.Fazendo)..." dim $(if ($st.Antes) { 'Parar' }) '' $st.Antes; Mexer }   # desistiu de fechar: a tarefa segue como estava
  function Cancelar { if ($st.Espera -ne 'pergunta') { $st.Cancelou = $true }; Responder '0' }
  function Abrir([string]$Tecla, [int]$Passo = -1) {
    if ($st.Ocupado) { return }
    if ($Tecla -eq 'reiniciar' -and $st.Ficha -and $st.Ficha.Etapa -ne 'fechada' -and -not (GravarAt)) { IrAt; return }
    if ($st.Ficha.Etapa -eq 'revisao') { IrAt; AvisoAt (FraseAt 'Volte &#224; ficha para registrar mais ferramentas ou confirme a revis&#227;o.'); return }
    # Aberta de dentro do caminho (tecla ou atalho do resultado): conta como o passo dela que falta fazer, e Voltar volta ao caminho
    $st.Rota = $c.PagCaminho.Visibility -eq 'Visible' -or ($c.PagTarefa.Visibility -eq 'Visible' -and $st.Rota)
    if ($st.Rota) { for ($k = 0; $k -lt $st.Cam.Passos.Count -and $Passo -lt 0; $k++) { if ($st.Cam.Passos[$k].Id -eq $Tecla -and -not $st.Res[$k]) { $Passo = $k } } }
    $st.Ocupado = $true; $st.Passo = $Passo; $st.Fim = $false; $Elo.Pedidos.Add($Tecla)
  }
  # Paginas exclusivas da interface nova. As preferencias so armazenam IDs do catalogo.
  function IniciarPaineis {
    $st.Catalogo = @($todas) + @(
      @{ Id='rede-rapida'; Nome='Triagem de rede'; Detalhe='Testar rede e gerar HTML' }
      @{ Id='office-n1'; Nome='Outlook e OneDrive'; Detalhe='N1 - Diagnosticar neste PC' }
      @{ Id='office-n2'; Nome='Outlook e OneDrive'; Detalhe='N2 - Reparos locais' }
    )
    $st.Favoritos = @()
    $st.Historico = @()
    $st.Memoria = $false
    try {
      $ids = [Microsoft.Win32.Registry]::GetValue($Elo.Preferencias,'Favoritos',$null)
      $st.Favoritos = @($ids | Where-Object { $_ -and $_ -in $st.Catalogo.Id } | Select-Object -Unique)
    } catch { $st.AvisoFav = $true }
    try {
      $dados = [Microsoft.Win32.Registry]::GetValue($Elo.ArquivoPC,'Atividades',$null)
      $st.Historico = @($dados | Where-Object { $_ -match '^\d{4}-\d\d-\d\d \d\d:\d\d:\d\d\|[a-zA-Z0-9-]+\|[0-3]\|\d{1,9}$' } | Select-Object -First 100)
    } catch { $st.Memoria = $true }
    AtalhosFavoritos
  }
  function AtalhosFavoritos {
    $c.FavoritosInicio.Children.Clear()
    foreach ($id in $st.Favoritos) {
      $x = $st.Catalogo | Where-Object Id -eq $id | Select-Object -First 1
      if (-not $x) { continue }
      $nome = if ($id -like 'office-*') { "$($x.Nome) ($($id.Substring(7).ToUpper()))" } else { $x.Nome }
      $rotulo = Texto "$([char]0x2605)  $nome" texto 12.5
      $rotulo.TextWrapping='NoWrap'; $rotulo.TextTrimming='CharacterEllipsis'
      $b = Peca Button Etiqueta $id $rotulo $nome $x
      $b.ToolTip=$nome
      $b.MaxWidth = 300; $b.Margin = '0,0,6,8'
      $b.Add_Click({ param($o,$ev) Abrir $o.Tag })
      [void]$c.FavoritosInicio.Children.Add($b)
    }
  }
  function AlternarFavorito($id) {
    if ($id -notin $st.Catalogo.Id) { return }
    if ($id -in $st.Favoritos) { $st.Favoritos = @($st.Favoritos | Where-Object { $_ -ne $id }) }
    else { $st.Favoritos += $id }
    try {
      [Microsoft.Win32.Registry]::SetValue($Elo.Preferencias,'Favoritos',[string[]]$st.Favoritos,[Microsoft.Win32.RegistryValueKind]::MultiString)
      $st.AvisoFav = $false
    } catch { $st.AvisoFav = $true }
    AtalhosFavoritos
  }
  function RegistrarAtividade([int]$resultado) {
    if (-not $st.Relogio) { return }
    $seg = [int]$st.Relogio.Elapsed.TotalSeconds
    $st.Relogio = $null
    if ($st.Ficha.Etapa -eq 'ativa') {
      $estado=@('Cancelada','Finalizada','Com aviso','Com erro')[$resultado]
      if ($st.Pulando -and -not $resultado) { $estado = 'Pulada' }
      EventoAt $st.FerramentaAt $estado @('dim','ok','aviso','erro')[$resultado] (Tempo $seg)
    }
    $linha = '{0:yyyy-MM-dd HH:mm:ss}|{1}|{2}|{3}' -f (Get-Date),$st.Tecla,$resultado,$seg
    $st.Historico = @($linha) + @($st.Historico | Select-Object -First 99)
    try {
      [Microsoft.Win32.Registry]::SetValue($Elo.ArquivoPC,'Atividades',[string[]]$st.Historico,[Microsoft.Win32.RegistryValueKind]::MultiString)
      $st.Memoria = $false
    } catch { $st.Memoria = $true }
  }
  function BotaoPainel($texto,$acao,$tag) {
    $b = Peca Button Etiqueta $tag $texto $texto @{}
    $b.Margin = '0,0,8,6'
    $b.Add_Click($acao)
    $b
  }
  function InfoPainel($texto,$cor='dim') {
    $t = Texto $texto $cor 13; $t.Margin='0,0,0,12'
    [void]$c.Opcoes.Children.Add($t)
  }
  function LinhaFerramenta($x) {
    $d = New-Object Windows.Controls.DockPanel
    $fav = $x.Id -in $st.Favoritos
    $rotulo = if ($fav) { "Remover $($x.Nome) dos favoritos" } else { "Adicionar $($x.Nome) aos favoritos" }
    $estrela = Peca Button Link $x.Id (Desenho $(if ($fav) { 'E735' } else { 'E734' }) $(if ($fav) { 'aviso' } else { 'dim' }) 17) $rotulo @{}
    $estrela.ToolTip = $rotulo; $estrela.Width = 36
    $estrela.Add_Click({ param($o,$ev)
      $ev.Handled=$true
      $posicao=$c.RolaOpcoes.VerticalOffset
      AlternarFavorito $o.Tag
      Secao
      $c.RolaOpcoes.ScrollToVerticalOffset($posicao)
    })
    [void]$d.Children.Add((Lado $estrela Right '6,0,0,6'))
    $tecla = if ($x.Id.Length -eq 1) { $x.Id }
    [void]$d.Children.Add((Peca Button Linha $x.Id (Conteudo $x $tecla (Ficha $Elo.Cenas[$x.Id].Icone azul)) $x.Nome $x))
    [void]$c.Opcoes.Children.Add($d)
  }
  function MostrarFavoritos {
    InfoPainel 'Clique na estrela para fixar ou remover um atalho na tela inicial. A lista vale para este perfil do Windows.'
    if ($st.Favoritos.Count) {
      InfoPainel 'FIXADOS' azul
      foreach ($id in $st.Favoritos) { LinhaFerramenta ($st.Catalogo | Where-Object Id -eq $id | Select-Object -First 1) }
    }
    InfoPainel $(if ($st.Favoritos.Count) { 'OUTRAS FERRAMENTAS' } else { 'FERRAMENTAS' }) azul
    foreach ($x in $st.Catalogo | Where-Object { $_.Id -notin $st.Favoritos } | Sort-Object Nome) { LinhaFerramenta $x }
  }
  function MostrarHistorico {
    InfoPainel "$($Elo.Computador)   /   $($Elo.Equipamento)   /   $($st.Historico.Count) de 100 registros"
    if ($st.Memoria) { InfoPainel 'Sem acesso ao armazenamento local. Registros desta abertura ficam apenas em memoria.' aviso }
    if (-not $st.Historico.Count) { InfoPainel 'Nenhuma ferramenta executada nesta interface ainda.'; return }
    $nomes = @{ 'fila-local'='Consulta da fila'; 'teste-local'='Teste de impressora'; reiniciar='Reiniciar o computador' }
    foreach ($x in $st.Catalogo) { $nomes[$x.Id] = if ($x.Id -like 'office-*') { "$($x.Nome) - $($x.Detalhe)" } else { $x.Nome } }
    $resumo = foreach ($registro in $st.Historico) {
      $data,$id,$r,$seg = $registro -split '\|'
      $nome = if ($nomes[$id]) { $nomes[$id] } else { $id }
      $status = @('Cancelado','Finalizado','Com aviso','Com erro')[[int]$r]
      $x = @{ Nome=$nome; Detalhe="$data    /    $(Tempo ([int]$seg))"; Estado=$status; Cor=@('dim','ok','aviso','erro')[[int]$r] }
      $linha = Moldar (Conteudo $x) $pincel.cartao 10 '14,10'; $linha.Margin='0,0,0,6'
      [void]$c.Opcoes.Children.Add($linha)
      "$data | $nome | $status | $seg s"
    }
    $b = BotaoPainel 'Copiar resumo' { param($o,$ev)
      $ev.Handled=$true
      try { [Windows.Clipboard]::SetText($o.Tag); $o.Content='Copiado' } catch { $o.Content='Tente copiar de novo' }
    } ("$($Elo.Computador)" + [Environment]::NewLine + ($resumo -join [Environment]::NewLine))
    $b.HorizontalAlignment='Left'; $c.Opcoes.Children.Insert(1,$b)
  }
  function Medidor($nome,$valor,$detalhe,[bool]$bateria=$false) {
    $disponivel = $null -ne $valor -and $valor -ge 0 -and $valor -le 100
    $tom = if (-not $disponivel) { 'dim' } elseif ($bateria) { if ($valor -lt 20) { 'aviso' } else { 'azul' } } elseif ($valor -ge 95) { 'erro' } elseif ($valor -ge 85) { 'aviso' } else { 'azul' }
    $p = New-Object Windows.Controls.StackPanel
    [void]$p.Children.Add((Texto $nome dim 13))
    $numero = Texto $(if ($disponivel) { '{0:N0}%' -f $valor } else { 'N/D' }) $tom 27
    $numero.FontWeight='SemiBold'; [void]$p.Children.Add($numero)
    $f = Moldar $null $pincel.tecla 3 '0'; $f.Height=6; $f.Margin='0,6,0,9'
    if ($disponivel) {
      $barra = Moldar $null $pincel[$tom] 3 '0'; $barra.Height=6
      $barra.RenderTransform = New-Object Windows.Media.ScaleTransform ([double]($valor/100)),1
      $f.Child=$barra
    }
    [void]$p.Children.Add($f)
    [void]$p.Children.Add((Texto $(if ($disponivel) { $detalhe } else { 'Sem leitura' }) dim 12.5))
    $cartao = Moldar $p $pincel.cartao 12 '16,12'; $cartao.Margin='0,0,8,8'
    $cartao
  }
  function MostrarSaude($dados) {
    $g = New-Object Windows.Controls.Primitives.UniformGrid; $g.Columns=2
    [void]$g.Children.Add((Medidor 'Processador' $dados.Cpu 'Carga atual'))
    [void]$g.Children.Add((Medidor 'RAM em uso' $dados.Ram $dados.RamLivre))
    [void]$g.Children.Add((Medidor "Disco $env:SystemDrive em uso" $dados.Disco $dados.DiscoLivre))
    if ($null -ne $dados.Carga) { [void]$g.Children.Add((Medidor 'Bateria' $dados.Carga 'Carga atual' $true)) }
    $p = New-Object Windows.Controls.StackPanel
    [void]$p.Children.Add((Texto 'Tempo ligado' dim 13))
    [void]$p.Children.Add((Texto $(if ($dados.Ligado) { $dados.Ligado } else { 'Sem leitura' }) texto 21))
    [void]$p.Children.Add((Texto $(if ($Elo.Reinicio) { 'Reinicie para aplicar ajustes' } else { $Elo.Computador }) $(if ($Elo.Reinicio) { 'aviso' } else { 'dim' }) 13))
    $b = Moldar $p $pincel.cartao 12 '16,14'; $b.Margin='0,0,8,8'
    [void]$g.Children.Add($b)
    [void]$st.Corpo.Children.Add($g)
    if ($null -ne $dados.Carga) {
      $sistema = New-Object Windows.Controls.StackPanel
      [void]$sistema.Children.Add((Texto 'Sistema operacional' dim 13))
      [void]$sistema.Children.Add((Texto $(if ($dados.Sistema) { $dados.Sistema } else { 'Sem leitura' }) texto 18))
      [void]$sistema.Children.Add((Texto "Build $($dados.Build)" dim 13))
      $os = Moldar $sistema $pincel.cartao 12 '16,14'; $os.Margin='0,0,8,8'
      [void]$g.Children.Add($os)
    }
    $nota = Texto 'CPU, RAM e disco em amarelo a partir de 85% e em vermelho a partir de 95%. Confira se o uso alto persiste.' dim 13
    $nota.Margin='0,8,0,14'; [void]$st.Corpo.Children.Add($nota)
  }
  function MostrarImpressoras($dados) {
    $sp = $dados.Servico -eq 'Running'
    $titulo = if ($sp) { "Spooler ativo   /   Impressoras instaladas: $($dados.Impressoras.Count)" } else { 'Spooler inativo. Abra os reparos para verificar.' }
    $t = Texto $titulo $(if ($sp) { 'ok' } else { 'aviso' })
    $t.Margin='0,0,0,12'; [void]$st.Corpo.Children.Add($t)
    foreach ($i in $dados.Impressoras) {
      $p = New-Object Windows.Controls.StackPanel
      $qtd = if ($null -eq $i.Fila) { 'sem leitura' } else { "$($i.Fila)" }
      $tipo = if ($i.Virtual) { 'Virtual' } else { 'Impressora' }
      $x = @{ Nome=$i.Nome; Detalhe="$tipo$(if ($i.Padrao) { ' padr'+[char]227+'o' })  /  $($i.Porta)  /  $($i.Driver)"; Estado=$i.Estado; Cor=$(if ($i.Estado -eq 'Normal') { 'ok' } else { 'aviso' }) }
      [void]$p.Children.Add((Conteudo $x '' (Ficha 'E749' azul)))
      $bar = New-Object Windows.Controls.WrapPanel; $bar.Margin='0,10,0,0'
      [void]$bar.Children.Add((BotaoPainel "Ver fila ($qtd)" { param($o,$ev)
        $ev.Handled=$true; $Elo.Impressora=$o.Tag; Abrir 'fila-local'
      } $i))
      if (-not $i.Virtual) {
        [void]$bar.Children.Add((BotaoPainel ('P'+[char]225+'gina de teste') { param($o,$ev)
          $ev.Handled=$true; $Elo.Impressora=$o.Tag; Abrir 'teste-local'
        } $i))
      }
      [void]$p.Children.Add($bar)
      $cartao = Moldar $p $pincel.cartao 12 '16,14'; $cartao.Margin='0,0,0,8'
      [void]$st.Corpo.Children.Add($cartao)
    }
  }
  function PrepararConsulta($tipo) {
    $bar = New-Object Windows.Controls.WrapPanel
    $botao = BotaoPainel 'Atualizar' { param($o,$ev) $ev.Handled=$true; $st.Proxima=[datetime]::MinValue } ''
    [void]$bar.Children.Add($botao)
    if ($tipo -eq 'saude') {
      [void]$bar.Children.Add((BotaoPainel 'Resumo do PC' { param($o,$ev) $ev.Handled=$true; Abrir '1' } ''))
      [void]$bar.Children.Add((BotaoPainel ('Diagn'+[char]243+'stico completo') { param($o,$ev) $ev.Handled=$true; Abrir '2' } ''))
    } else {
      [void]$bar.Children.Add((BotaoPainel 'Spooler e reparos' { param($o,$ev) $ev.Handled=$true; Abrir 'I' } ''))
    }
    [void]$c.Opcoes.Children.Add($bar)
    $st.Info = Texto 'Consultando o Windows...' dim 13; $st.Info.Margin='0,4,0,14'
    [void]$c.Opcoes.Children.Add($st.Info)
    $st.Corpo = New-Object Windows.Controls.StackPanel
    [void]$c.Opcoes.Children.Add($st.Corpo)
    $st.Proxima=[datetime]::MinValue
  }
  # Uma consulta por vez. Descartar respostas de uma pagina que o analista deixou.
  function AtualizarPainel {
    $visivel = $c.PagOpcoes.Visibility -eq 'Visible' -and $st.Vista -in 'saude','impressoras'
    if ($st.Consulta) {
      $q = $st.Consulta
      if (-not $q.Fim.IsCompleted) {
        if ($q.Relogio.Elapsed.TotalSeconds -gt 20 -and -not $q.Parou) {
          $q.Parou=$true; [void]$q.PS.BeginStop($null,$null)
          if ($visivel) { $st.Info.Text='Consulta demorada. Aguarde o Windows ou tente atualizar.' }
        }
        return
      }
      try {
        $retorno = $q.PS.EndInvoke($q.Fim)
        if ($visivel -and $q.Corpo -eq $st.Corpo) {
          if (-not $retorno.Count -or $q.PS.HadErrors) { throw 'Sem resultado' }
          $dados=$retorno[0]
          $st.Corpo.Children.Clear()
          if ($st.Vista -eq 'saude') { MostrarSaude $dados } else { MostrarImpressoras $dados }
          $st.Info.Text = "Leitura das $($dados.Hora.ToString('HH:mm:ss'))$(if ($st.Vista -eq 'saude') { '   /   Atualiza a cada 5 s' })"
          $st.Info.Foreground=$pincel.dim
        }
      } catch {
        if ($visivel -and $q.Corpo -eq $st.Corpo) {
          $st.Info.Text='Falha na consulta. Use Atualizar para tentar novamente.'
          $st.Info.Foreground=$pincel.aviso
          $st.Corpo.Children.Clear()
        }
      } finally {
        if ($st.Corpo -eq $q.Corpo) { $st.Proxima=if ($st.Vista -eq 'saude') { (Get-Date).AddSeconds(5) } else { [datetime]::MaxValue } }
        $q.PS.Dispose(); $st.Consulta=$null
      }
    }
    if (-not $visivel -or (Get-Date) -lt $st.Proxima) { return }
    $psConsulta = [powershell]::Create()
    [void]$psConsulta.AddScript($Elo.Consulta).AddArgument($st.Vista)
    $st.Consulta = @{ PS=$psConsulta; Fim=$psConsulta.BeginInvoke(); Corpo=$st.Corpo; Relogio=[Diagnostics.Stopwatch]::StartNew() }
  }

  # Atendimento local. A ficha protegida e separada do historico do PC.
  function FraseAt([string]$valor) { [Net.WebUtility]::HtmlDecode($valor) }
  # TTAT1: identificador, sal aleatorio (16), IV (16), AES-256-CBC e HMAC-SHA256 de todo o prefixo.
  function PacoteAt([byte[]]$dados,[string]$senha,[bool]$abrir) {
    if ($senha.Trim().Length -lt 12 -or $senha.Length -gt 256) { throw 'Senha invalida' }
    $marca=[Text.Encoding]::ASCII.GetBytes('TTAT1')
    $aes=[Security.Cryptography.Aes]::Create()
    $kdf=$mac=$transform=$chaves=$null
    try {
      if ($abrir) {
        if ($dados.Length -lt 85 -or $dados.Length -gt 1048576 -or ($dados.Length-69)%16 -or
            [Text.Encoding]::ASCII.GetString($dados,0,5) -cne 'TTAT1') { throw 'Formato invalido' }
        $sal=[byte[]]$dados[5..20]
        $aes.IV=[byte[]]$dados[21..36]
      } else {
        $sal=[byte[]]::new(16)
        $rng=[Security.Cryptography.RandomNumberGenerator]::Create()
        try { $rng.GetBytes($sal) } finally { $rng.Dispose() }
        $aes.GenerateIV()
      }
      $kdf=[Security.Cryptography.Rfc2898DeriveBytes]::new($senha,$sal,600000,[Security.Cryptography.HashAlgorithmName]::SHA256)
      $chaves=$kdf.GetBytes(64)
      $aes.Key=[byte[]]$chaves[0..31]
      $mac=[Security.Cryptography.HMACSHA256]::new([byte[]]$chaves[32..63])
      if ($abrir) {
        $n=$dados.Length-32
        $tag=$mac.ComputeHash($dados,0,$n)
        $dif=0
        for ($i=0;$i -lt 32;$i++) { $dif=$dif -bor ($tag[$i] -bxor $dados[$n+$i]) }
        if ($dif) { throw 'Autenticacao invalida' }
        $transform=$aes.CreateDecryptor()
        return ,$transform.TransformFinalBlock($dados,37,($n-37))
      }
      $transform=$aes.CreateEncryptor()
      $cifra=$transform.TransformFinalBlock($dados,0,$dados.Length)
      $prefixo=[byte[]]($marca+$sal+$aes.IV+$cifra)
      return ,([byte[]]($prefixo+$mac.ComputeHash($prefixo)))
    } finally {
      foreach ($obj in $transform,$aes,$mac,$kdf) { if ($obj) { $obj.Dispose() } }
      if ($chaves) { [Array]::Clear($chaves,0,$chaves.Length) }
    }
  }
  # Apenas dados da ficha. Sem objetos WPF, senhas, credenciais ou comandos.
  function DadosAt {
    $f=$st.Ficha
    $campos=@{}
    foreach ($nome in $st.CamposAt) { $campos[$nome]=$c[$nome].Text }
    $dados=@{
      Formato=1; Salvo=[datetime]::Now.Ticks; Inicio=$f.Inicio.Ticks
      Tempo=($f.Acumulado+$f.Relogio.Elapsed).Ticks; Etapa=$f.Etapa
      PC=$f.PC; Modelo=$f.Modelo; Sistema=$f.Sistema; Nivel=$f.Nivel
      Transferir=[bool]$f.Transferir; Validado=[bool]$c.AtValidado.IsChecked
      Campos=$campos; Rascunho=$f.Rascunho
      Guias=@(foreach ($b in $c.Guias365.Children) { @{ Notas=$b.Tag.Notas; Marcas=$b.Tag.Marcados } })
      Eventos=@(foreach ($item in $f.Eventos) {
        @{ Hora=$item.Hora.Ticks; Nome=$item.Nome; Estado=$item.Estado; Cor=$item.Cor
           Detalhe=$item.Detalhe; Nivel=$item.Nivel; Analista=$item.Analista }
      })
    }
    $bytes=[Text.Encoding]::UTF8.GetBytes((ConvertTo-Json -InputObject $dados -Depth 7 -Compress -ErrorAction Stop))
    if ($bytes.Length -gt 1000000 -or $f.Eventos.Count -gt 5000) { throw 'Ficha grande demais' }
    return ,$bytes
  }
  function LerDadosAt([byte[]]$bytes) {
    if ($bytes.Length -gt 1000000) { throw 'Ficha grande demais' }
    $opcoes=@{}
    if ($PSVersionTable.PSVersion -ge [version]'7.5') { $opcoes.DateKind='String' }
    $d=ConvertFrom-Json -InputObject ([Text.Encoding]::UTF8.GetString($bytes)) -ErrorAction Stop @opcoes
    if ($d -is [array] -or $d.Formato -ne 1 -or $d.Etapa -cnotin 'ativa','revisao','transferida' -or
        $d.Nivel -cnotin 'N1','N2' -or $d.Validado -isnot [bool] -or $d.Transferir -isnot [bool] -or
        $d.Eventos -isnot [array] -or $d.Eventos.Count -gt 5000 -or $d.Guias.Count -ne $c.Guias365.Children.Count -or
        $d.Tempo -lt 0 -or $d.Tempo -gt [timespan]::FromDays(3650).Ticks -or -not $d.PC) { throw 'Ficha invalida' }
    foreach ($nome in $st.CamposAt) {
      if ($d.Campos.$nome -isnot [string]) { throw 'Campo invalido' }
    }
    if (-not ($d.Campos.AtNumero.Trim() -and $d.Campos.AtAnalista.Trim() -and $d.Campos.AtProblema.Trim())) { throw 'Ficha incompleta' }
    for ($i=0;$i -lt $d.Guias.Count;$i++) {
      $g=$d.Guias[$i]
      if ($g.Notas -isnot [string] -or $g.Marcas.Count -ne $c.Guias365.Children[$i].Tag.Itens.Count) { throw 'Roteiro invalido' }
      foreach ($marca in $g.Marcas) { if ($marca -isnot [bool]) { throw 'Marca invalida' } }
    }
    $eventos=New-Object Collections.Generic.List[object]
    foreach ($item in $d.Eventos) {
      if ($item.Nivel -notin 'N1','N2' -or -not $pincel.ContainsKey([string]$item.Cor)) { throw 'Evento invalido' }
      $eventos.Add(@{ Hora=[datetime]::new([long]$item.Hora); Nome=[string]$item.Nome; Estado=[string]$item.Estado
        Cor=[string]$item.Cor; Detalhe=[string]$item.Detalhe; Nivel=[string]$item.Nivel; Analista=[string]$item.Analista })
    }
    $f=@{
      Inicio=[datetime]::new([long]$d.Inicio); Salvo=[datetime]::new([long]$d.Salvo)
      Acumulado=[timespan]::FromTicks([long]$d.Tempo); Relogio=[Diagnostics.Stopwatch]::new()
      PC=[string]$d.PC; Modelo=[string]$d.Modelo; Sistema=[string]$d.Sistema
      Numero=$d.Campos.AtNumero; Analista=$d.Campos.AtAnalista; Cliente=$d.Campos.AtCliente
      Solicitante=$d.Campos.AtSolicitante; Problema=$d.Campos.AtProblema
      Etapa=$d.Etapa; Nivel=$d.Nivel; Eventos=$eventos; Transferir=$d.Transferir
      Rascunho=@{ Interno=[string]$d.Rascunho.Interno; Cliente=[string]$d.Rascunho.Cliente }
    }
    @{ Ficha=$f; Campos=$d.Campos; Guias=$d.Guias; Validado=$d.Validado }
  }
  function EstadoSalvoAt($texto,$cor='dim') {
    $c.AtSalvo.Foreground=$pincel[$cor]; $c.AtSalvo.Text=$texto
  }
  function GravarAt([switch]$Apagar) {
    # Verifica a revisao sob exclusao mutua para uma segunda janela nao sobrescrever a primeira.
    $trava=$chave=$null; $entrou=$false
    try {
      if (-not $Apagar) {
        $blob=[Security.Cryptography.ProtectedData]::Protect((DadosAt),$null,'CurrentUser')
      }
      $trava=[Threading.Mutex]::new($false,'Local\TecnoTools.Atendimento.1')
      try { $entrou=$trava.WaitOne(1500) } catch [Threading.AbandonedMutexException] { $entrou=$true }
      if (-not $entrou) { throw 'Ocupado' }
      $chave=[Microsoft.Win32.Registry]::CurrentUser.CreateSubKey($Elo.ChaveAt)
      $atual=$chave.GetValue('Ficha')
      $rev=if ($null -eq $atual) { '' } else { [Convert]::ToBase64String($atual) }
      if ($rev -cne $st.RevisaoAt) { throw 'Conflito' }
      if ($Apagar) {
        $chave.DeleteValue('Ficha',$false); $st.RevisaoAt=''
        EstadoSalvoAt 'Sem ficha salva neste perfil.'
      } else {
        $chave.SetValue('Ficha',$blob,[Microsoft.Win32.RegistryValueKind]::Binary)
        $st.RevisaoAt=[Convert]::ToBase64String($blob)
        EstadoSalvoAt ("Salvo neste perfil do Windows  /  {0:HH:mm:ss}" -f (Get-Date)) ok
      }
      $st.AlteradoAt=$false
      return $true
    } catch {
      if (-not $Apagar) { $st.AlteradoAt=$true }
      EstadoSalvoAt $(if ($_.Exception.Message -eq 'Conflito') { 'Outra janela mudou a ficha. Reabra antes de continuar.' }
        elseif ($Apagar) { 'Falha ao remover a ficha local.' } else { (FraseAt 'Falha ao salvar. N&#227;o feche nem reinicie o PC.') }) erro
      return $false
    } finally {
      $st.ProximaAt=[datetime]::Now.AddSeconds(10)
      if ($chave) { $chave.Dispose() }
      if ($entrou) { $trava.ReleaseMutex() }
      if ($trava) { $trava.Dispose() }
    }
  }
  function AgendarAt {
    if ($st.Ficha -and $st.Ficha.Etapa -ne 'fechada' -and -not $st.AlteradoAt) {
      $st.AlteradoAt=$true; $st.ProximaAt=[datetime]::Now.AddMilliseconds(750)
    }
  }
  function PendenteAt {
    $st.RevisaoAt=''
    EstadoSalvoAt (FraseAt 'Salvamento autom&#225;tico neste perfil do Windows.')
    try {
      Add-Type -AssemblyName System.Security -ErrorAction Stop
      $blob=[Microsoft.Win32.Registry]::GetValue("HKEY_CURRENT_USER\$($Elo.ChaveAt)",'Ficha',$null)
      if ($null -eq $blob) { return }
      $st.RevisaoAt=[Convert]::ToBase64String($blob)
      $st.PendenteAt=LerDadosAt ([Security.Cryptography.ProtectedData]::Unprotect($blob,$null,'CurrentUser'))
      $f=$st.PendenteAt.Ficha
      $c.AtResumo.Text=("Chamado {0}  /  {1}  /  {2}  /  {3}  /  {4}" -f $f.Numero,$f.Nivel,$f.Analista,$f.PC,(DuracaoAt $f))
      EstadoSalvoAt ("Salvo em {0:dd/MM/yyyy HH:mm:ss}" -f $f.Salvo) ok
    } catch {
      $c.AtResumo.Text=FraseAt 'N&#227;o foi poss&#237;vel ler a ficha deste perfil. Tente abrir novamente antes de descart&#225;-la.'
      $c.AtRetomar.IsEnabled=$false
      $st.PendenteAt=@{ Erro=$true }
    }
    $c.AtAcesso.Content='Atendimento pendente'
    $st.NavAt.Text='Pendente'
    IrAt
  }
  function RestaurarAt($dados,[string]$analista) {
    $f=$dados.Ficha
    if ($st.Ficha -or ($analista -and ($st.PendenteAt -or $f.Etapa -notin 'ativa','transferida'))) { throw 'Ficha ocupada' }
    if (($st.Cam -or (TemNotas365)) -and [Windows.MessageBox]::Show($w,'Substituir o roteiro e as notas 365 atuais pelos da ficha?','Atendimento','YesNo','Question','No') -ne 'Yes') { return }
    ZerarRoteirosAt
    foreach ($nome in $st.CamposAt) { $c[$nome].Text=$dados.Campos.$nome }
    for ($i=0;$i -lt $dados.Guias.Count;$i++) {
      $guia=$c.Guias365.Children[$i].Tag
      $guia.Notas=$dados.Guias[$i].Notas; $guia.Marcados=[bool[]]$dados.Guias[$i].Marcas
    }
    Mostra Limpar365 (TemNotas365)
    $c.AtValidado.IsChecked=$dados.Validado
    $st.PendenteAt=$null; $st.Ficha=$f
    if ($f.Etapa -eq 'ativa') { $f.Relogio.Start() }
    if ($analista) {
      if ($f.Etapa -eq 'transferida') {
        $c.AtSucessor.Text=$analista
        AssumirAt
      } else {
        $antes=$f.Analista; $f.Analista=$analista; $c.AtAnalista.Text=$analista
        EventoAt 'Atendimento assumido' 'Importado' azul "Anterior: $antes / PC atual: $($Elo.Computador)"
      }
    } else { EventoAt 'Atendimento retomado' 'Local' azul $Elo.Computador }
    AvisoAt ''
    MostrarAt
    [void](GravarAt)
  }
  function FecharTrocaAt {
    $c.AtSenha.Clear(); $c.AtConfirmaSenha.Clear()
    LimparCaixaAt $c.AtResponsavel
    Mostra AtTroca $false
  }
  function CadastroPreenchidoAt {
    $c.AtNumero.Text -or $c.AtAnalista.Text -or $c.AtCliente.Text -or $c.AtSolicitante.Text -or $c.AtProblema.Text
  }
  function TrocaAt {
    if ($st.PendenteAt -or ($st.Ficha -and $st.Ficha.Etapa -notin 'ativa','transferida')) { return }
    if (-not $st.Ficha -and (CadastroPreenchidoAt)) {
      AvisoAt 'Limpe os campos de abertura antes de importar.'; return
    }
    AvisoAt ''
    Mostra AtTroca $true
    Mostra AtResponsavel (-not $st.Ficha)
    Mostra AtRepetir ([bool]$st.Ficha)
    $c.AtAjuda.Text=if ($st.Ficha) { FraseAt 'Exportar c&#243;pia com notas internas e roteiros 365. Envie a senha por outro canal. A ficha local continua independente.' }
      else { 'Importar e assumir atendimento. Informe seu nome e a senha recebida.' }
    $c.AtRolagem.ScrollToTop()
    if ($st.Ficha) { [void]$c.AtSenha.Focus() } else { [void]$c.AtResponsavel.Focus() }
  }
  function TransferirArquivoAt {
    $exportar=[bool]$st.Ficha
    $analista=$c.AtResponsavel.Text.Trim()
    if (-not $exportar -and (-not $analista -or $st.PendenteAt)) { AvisoAt 'Informe quem vai assumir.'; return }
    if ($c.AtSenha.Password.Trim().Length -lt 12) { AvisoAt 'Use pelo menos 12 caracteres.'; return }
    if ($exportar -and -not [string]::Equals($c.AtSenha.Password,$c.AtConfirmaSenha.Password,[StringComparison]::Ordinal)) {
      AvisoAt 'As senhas devem ser iguais.'; return
    }
    if (-not $exportar -and (CadastroPreenchidoAt)) {
      AvisoAt 'Limpe os campos de abertura antes de importar.'; return
    }
    try {
      if ($exportar) {
        $dlg=[Microsoft.Win32.SaveFileDialog]::new()
        $dlg.OverwritePrompt=$false
        $dlg.FileName="Atendimento-$(Get-Date -Format yyyyMMdd-HHmmss).ttat"
      } else { $dlg=[Microsoft.Win32.OpenFileDialog]::new() }
      $dlg.Filter='Atendimento TecnoTools (*.ttat)|*.ttat'; $dlg.DefaultExt='.ttat'
      if (-not $dlg.ShowDialog($w)) { return }
      if ([IO.Path]::GetExtension($dlg.FileName) -ne '.ttat') { throw 'Extensao' }
      $w.Cursor=[Windows.Input.Cursors]::Wait
      AvisoAt 'Processando arquivo protegido. Aguarde alguns segundos...' azul
      $w.Dispatcher.Invoke([action]{},[Windows.Threading.DispatcherPriority]::Render)
      if ($exportar) {
        $pacote=PacoteAt (DadosAt) $c.AtSenha.Password $false
        $arquivo=[IO.File]::Open($dlg.FileName,'CreateNew','Write','None')
        try { $arquivo.Write($pacote,0,$pacote.Length); $arquivo.Flush($true) } finally { $arquivo.Dispose() }
        AvisoAt (FraseAt 'C&#243;pia exportada. Envie a senha por outro canal.') ok
      } else {
        $arquivo=[IO.File]::OpenRead($dlg.FileName)
        try {
          if ($arquivo.Length -gt 1048576) { throw 'Tamanho' }
          $leitor=[IO.BinaryReader]::new($arquivo)
          $pacote=$leitor.ReadBytes([int]$arquivo.Length)
        } finally { $arquivo.Dispose() }
        $dados=LerDadosAt (PacoteAt $pacote $c.AtSenha.Password $true)
        RestaurarAt $dados $analista
      }
    } catch {
      AvisoAt $(if ($exportar) { 'Falha ao exportar. Use um novo nome e verifique o destino.' }
        else { 'Falha ao importar. Confira a senha, o formato e a integridade do arquivo.' })
    } finally { $w.Cursor=$null; FecharTrocaAt }
  }
  function DuracaoAt($f) {
    $tempoAt = $f.Acumulado+$f.Relogio.Elapsed
    '{0:00}:{1:00}:{2:00}' -f [math]::Floor($tempoAt.TotalHours),$tempoAt.Minutes,$tempoAt.Seconds
  }
  function DestinoAt($f) { if ($f.Nivel -eq 'N1') { 'N2' } else { 'N1' } }
  function AvisoAt($texto,$cor='aviso') {
    $c.AtAviso.Foreground=$pincel[$cor]
    $c.AtAviso.Text=$texto
  }
  function RelogioAt {
    $f=$st.Ficha
    if (-not $f) { return }
    $duracao = DuracaoAt $f
    if ($c.AtTempo.Text -ne $duracao) {
      $c.AtTempo.Text=$duracao
      if ($f.Etapa -eq 'ativa') { $st.NavAt.Text="$($f.Nivel)  $duracao" }
    }
  }
  function EventoAt($nome,$estado,$tom,$detalhe) {
    $f=$st.Ficha
    if (-not $f -or $f.Etapa -ne 'ativa') { return }
    $f.Eventos.Add(@{ Hora=Get-Date; Nome=$nome; Estado=$estado; Cor=$tom; Detalhe=$detalhe; Nivel=$f.Nivel; Analista=$f.Analista })
    AgendarAt
  }
  function GerarTextosAt($f,$notas,$resultado,[bool]$validado,[bool]$transferir) {
    $destino = DestinoAt $f
    $nl=[Environment]::NewLine
    $tipo = if ($transferir) { "Passagem $($f.Nivel) -> $destino" } else { 'Encerramento' }
    $linhas = @(
      "$tipo | Chamado $($f.Numero)"
      "Analista $($f.Nivel): $($f.Analista)"
      if ($f.Cliente) { "Cliente: $($f.Cliente)" }
      if ($f.Solicitante) { "Solicitante: $($f.Solicitante)" }
      "Equipamento: $($f.PC) | $($f.Modelo)"
      if ($f.Sistema) { "Sistema: $($f.Sistema)" }
      ('{0} {1:dd/MM/yyyy HH:mm} | {2} {3:dd/MM/yyyy HH:mm} | {4} em atendimento' -f (FraseAt 'In&#237;cio'),$f.Inicio,(FraseAt 'Revis&#227;o'),$f.Revisado,(DuracaoAt $f))
      ''
      "Problema relatado: $($f.Problema)"
      ''
      'Atividades no TecnoTools'
      foreach ($item in $f.Eventos) {
        '{0:dd/MM HH:mm:ss} | {1} | {2} | {3} | {4} | {5}' -f $item.Hora,$item.Nivel,$item.Analista,$item.Nome,$item.Estado,$item.Detalhe
      }
      if (-not $f.Eventos.Count) { 'Nenhuma ferramenta executada durante a ficha.' }
      if ($notas) { ''; FraseAt 'Notas internas e evid&#234;ncias'; $notas }
      if ($Elo.Reinicio) { ''; "O TecnoTools indica que $($Elo.Computador) precisa ser reiniciado." }
      ''
      if ($transferir) { (FraseAt 'Pend&#234;ncia para ') + $destino } else { FraseAt 'Resultado informado pelo analista' }
      $resultado
      if (-not $transferir) { if ($validado) { FraseAt 'Solu&#231;&#227;o validada com o solicitante.' } else { FraseAt 'Sem confirma&#231;&#227;o do solicitante registrada.' } }
    )
    # A mensagem externa nunca recebe notas, identificadores, nomes do PC ou saida dos comandos.
    $cliente = if ($transferir) {
      if ($destino -eq 'N2') { FraseAt 'Seu chamado precisa de uma an&#225;lise mais detalhada da equipe de segundo n&#237;vel. O atendimento continua em aberto.' }
      else { FraseAt 'A pr&#243;xima etapa &#233; revisar o resultado com a equipe de primeiro n&#237;vel. O atendimento continua em aberto.' }
    } elseif ($validado) {
      FraseAt 'Conforme a valida&#231;&#227;o realizada com voc&#234;, o problema foi resolvido. Se voltar a acontecer, avise a equipe de suporte.'
    } else {
      FraseAt 'Por favor, teste novamente e nos informe se o problema persiste. Se ainda ocorrer, indique o hor&#225;rio e a mensagem de erro.'
    }
    @{ Interno=$linhas -join $nl; Cliente=$cliente }
  }
  function MostrarAt {
    $f=$st.Ficha
    FecharTrocaAt
    Mostra AtPendente ([bool]$st.PendenteAt)
    Mostra AtArquivo (-not $st.PendenteAt -and (-not $f -or $f.Etapa -in 'ativa','transferida'))
    $c.AtArquivo.Content=if ($f) { 'Exportar .ttat' } else { 'Importar .ttat' }
    $ativa=$f.Etapa -eq 'ativa'
    $Elo.EmAtendimento=$ativa
    $revisando=$f.Etapa -eq 'revisao'
    $final=$f.Etapa -in 'fechada','transferida'
    Mostra AtRecebido ([bool]$c.AtAnterior.Text)
    Mostra AtCadastro (-not $f -and -not $st.PendenteAt)
    Mostra AtCabecalho ([bool]$f)
    Mostra AtTrabalho $ativa
    Mostra AtRevisao ($revisando -or $final)
    Mostra AtDecisao $revisando
    Mostra AtNova $final
    Mostra AtPassagem ($f.Etapa -eq 'transferida')
    $c.AtRolagem.ScrollToTop()
    $c.AtTempo.Text=''
    if ($st.PendenteAt) { $c.AtTitulo.Text='Atendimento pendente'; return }
    $c.AtAcesso.Content=if ($f) { 'Ver atendimento' } else { 'Novo atendimento' }
    $Elo.Txt.novo=if ($f) { 'Ver atendimento' } else { 'Novo atendimento' }
    $st.NavAt.Text='Atendimento'
    if (-not $f) { $c.AtTitulo.Text='Novo atendimento'; return }
    $destino=DestinoAt $f
    $c.AtIdentidade.Text="$($f.Nivel)   /   $($f.Analista)   /   Chamado $($f.Numero)"
    $c.AtQueixa.Text=$f.Problema
    $c.AtContexto.Text=(@($f.Cliente,$f.Solicitante,$f.PC,$f.Inicio.ToString('dd/MM HH:mm')) | Where-Object { $_ }) -join '   /   '
    if ($f.PC -ne $Elo.Computador) { $c.AtContexto.Text+="   /   Ferramentas locais em $($Elo.Computador)" }
    RelogioAt
    if ($ativa) {
      $c.AtTitulo.Text='Em atendimento'
      $c.AtEscalar.Content=if ($destino -eq 'N2') { 'Escalar para N2' } else { 'Devolver ao N1' }
      $c.AtLinhaTitulo.Text="LINHA DO TEMPO   /   $($f.Eventos.Count)"
      $c.AtLinha.Children.Clear()
      if (-not $f.Eventos.Count) { [void]$c.AtLinha.Children.Add((Texto 'As ferramentas executadas a partir de agora aparecem aqui.' dim 13)) }
      foreach ($item in $f.Eventos) {
        $x=@{Nome=$item.Nome; Estado=$item.Estado; Cor=$item.Cor; Detalhe="$($item.Hora.ToString('HH:mm:ss'))   /   $($item.Nivel)   /   $($item.Analista)   /   $($item.Detalhe)"}
        $linha=Moldar (Conteudo $x) $pincel.cartao 10 '12,9'; $linha.Margin='0,0,0,6'
        $c.AtLinha.Children.Insert(0,$linha)
      }
      return
    }
    $st.NavAt.Text=if ($revisando) { FraseAt 'Revis&#227;o' } elseif ($f.Transferir) { "Passagem $destino" } else { 'Encerrado' }
    $c.AtTitulo.Text=if ($revisando) { 'Revisar textos' } elseif ($f.Transferir) { "Passagem para $destino" } else { 'Atendimento encerrado' }
    $c.AtTipoNota.Text=if ($f.Transferir) { "Resumo para $destino" } else { 'Nota interna' }
    $c.AtInstrucao.Text=if ($revisando) { FraseAt 'Edite os textos e copie cada um para o campo correto. A confirma&#231;&#227;o &#233; local e n&#227;o envia mensagens nem altera o chamado externo.' }
      else { FraseAt 'Registro conclu&#237;do nesta janela. Cole os textos no sistema de chamados antes de sair ou iniciar outra ficha.' }
    $c.AtConfirmar.Content=if ($f.Transferir) { "Confirmar passagem para $destino" } else { 'Confirmar encerramento' }
    $c.AtAssumir.Content="Assumir como $destino"
    $c.AtInterno.IsReadOnly=$c.AtResposta.IsReadOnly=$final
  }
  function IrAt {
    if ($st.Ocupado) { return }
    if ($c.Menu.SelectedItem.Tag.Painel -eq 'chamado') { Secao } else { $c.Menu.SelectedItem=$st.ItemAt }
    $st.ItemAt.BringIntoView()
  }
  function LimparCaixaAt($campo) {
    $campo.IsUndoEnabled=$false; $campo.Clear(); $campo.IsUndoEnabled=$true
  }
  function ReiniciarAt {
    if ([Windows.MessageBox]::Show($w,(FraseAt 'Apagar a ficha, as revis&#245;es e as notas do 365 desta janela? Copie o que precisar antes de continuar.'),'Novo atendimento','YesNo','Question','No') -ne 'Yes') { return }
    if ($st.Ficha.Etapa -ne 'fechada' -and -not (GravarAt -Apagar)) { return }
    $st.PendenteAt=$null
    foreach ($nome in $st.CamposAt) {
      LimparCaixaAt $c[$nome]
    }
    $c.AtLinha.Children.Clear()
    $c.AtIdentidade.Text=$c.AtQueixa.Text=$c.AtContexto.Text=''
    $c.AtN1.IsChecked=$true; $c.AtValidado.IsChecked=$false
    $st.Ficha=$null
    ZerarRoteirosAt
    AvisoAt ''
    MostrarAt
    [void]$c.AtNumero.Focus()
  }
  function ZerarRoteirosAt {
    [void](LimparFichas365 -Confirmado)
    LimparCaixaAt $c.Notas365
    $st.Cam=$null; $st.Passo=-1; $st.Fim=$false; $st.Res=@(); $st.Rota=$false
    LimparCaixaAt $c.Sintoma
    Mostra Ficha365 $false
  }
  function IniciarAt {
    if ($st.Ficha -or $st.PendenteAt) { return }
    foreach ($nome in 'AtNumero','AtAnalista','AtProblema') {
      if (-not $c[$nome].Text.Trim()) {
        AvisoAt (FraseAt 'Preencha n&#250;mero, analista e problema relatado.')
        [void]$c[$nome].Focus(); return
      }
    }
    if (($st.Cam -or (TemNotas365)) -and [Windows.MessageBox]::Show($w,(FraseAt 'Iniciar uma ficha limpa? O roteiro em andamento e as notas do 365 ser&#227;o descartados.'),'Novo atendimento','YesNo','Question','No') -ne 'Yes') { return }
    ZerarRoteirosAt
    $st.Ficha=@{
      Etapa='ativa'; Inicio=Get-Date; Relogio=[Diagnostics.Stopwatch]::StartNew()
      Acumulado=[timespan]::Zero; PC=$Elo.Computador; Modelo=$Elo.Equipamento; Sistema=$st.WindowsAt
      Numero=$c.AtNumero.Text.Trim(); Analista=$c.AtAnalista.Text.Trim(); Cliente=$c.AtCliente.Text.Trim()
      Solicitante=$c.AtSolicitante.Text.Trim(); Problema=$c.AtProblema.Text.Trim()
      Nivel=$(if ($c.AtN2.IsChecked) { 'N2' } else { 'N1' })
      Eventos=New-Object Collections.Generic.List[object]
    }
    AvisoAt ''
    MostrarAt
    [void](GravarAt)
  }
  function RevisarAt([bool]$transferir) {
    $f=$st.Ficha
    if ($f.Etapa -ne 'ativa') { return }
    if (-not $c.AtResultado.Text.Trim()) {
      AvisoAt $(if ($transferir) { FraseAt 'Descreva a pend&#234;ncia para o pr&#243;ximo n&#237;vel.' } else { 'Descreva o resultado do atendimento.' })
      [void]$c.AtResultado.Focus(); return
    }
    $f.Revisado=Get-Date; $f.Relogio.Stop(); $f.Transferir=$transferir
    $rascunho=GerarTextosAt $f $c.AtNotas.Text.Trim() $c.AtResultado.Text.Trim() $c.AtValidado.IsChecked $transferir
    if ($c.AtPublico.Text.Trim()) { $rascunho.Cliente=$c.AtPublico.Text.Trim()+[Environment]::NewLine+[Environment]::NewLine+$rascunho.Cliente }
    $f.Etapa='revisao'; $f.Rascunho=$rascunho
    $c.AtInterno.Text=$rascunho.Interno
    $c.AtResposta.Text=$rascunho.Cliente
    AvisoAt ''
    MostrarAt
    [void](GravarAt)
  }
  function VoltarAt {
    $f=$st.Ficha
    if ($f.Etapa -ne 'revisao') { return }
    if (($c.AtInterno.Text -cne $f.Rascunho.Interno -or $c.AtResposta.Text -cne $f.Rascunho.Cliente) -and
        [Windows.MessageBox]::Show($w,(FraseAt 'Voltar &#224; ficha e descartar as edi&#231;&#245;es feitas na revis&#227;o?'),'Atendimento','YesNo','Question','No') -ne 'Yes') { return }
    $f.Etapa='ativa'; $f.Relogio.Start()
    AvisoAt ''
    MostrarAt
    [void](GravarAt)
  }
  function ConfirmarAt {
    $f=$st.Ficha
    if ($f.Etapa -ne 'revisao') { return }
    if (-not $c.AtInterno.Text.Trim() -or -not $c.AtResposta.Text.Trim()) { AvisoAt 'Preencha os dois textos antes de confirmar.'; return }
    if (-not $f.Transferir -and -not (GravarAt -Apagar)) { return }
    $f.Etapa=if ($f.Transferir) { 'transferida' } else { 'fechada' }
    if ($f.Transferir) { [void](GravarAt) }
    AvisoAt ''
    MostrarAt
  }
  function AssumirAt {
    $f=$st.Ficha
    if ($f.Etapa -ne 'transferida') { return }
    $sucessor=$c.AtSucessor.Text.Trim()
    if (-not $sucessor) { AvisoAt 'Informe o nome de quem vai assumir.'; [void]$c.AtSucessor.Focus(); return }
    $c.AtAnterior.Text=$c.AtInterno.Text
    $f.Etapa='ativa'
    $alvo=DestinoAt $f
    EventoAt "Passagem para $alvo" 'Confirmada' azul "$sucessor / $($Elo.Computador) - $($c.AtResultado.Text.Trim())"
    $f.Nivel=$alvo; $f.Analista=$sucessor; $f.Relogio.Start()
    $c.AtAnalista.Text=$sucessor
    foreach ($nome in 'AtSucessor','AtResultado','AtPublico','AtInterno','AtResposta') { LimparCaixaAt $c[$nome] }
    $c.AtValidado.IsChecked=$false
    AvisoAt ''
    MostrarAt
    [void](GravarAt)
  }
  function PrepararAt {
    $st.CamposAt='AtNumero','AtAnalista','AtCliente','AtSolicitante','AtProblema','AtNotas','AtResultado','AtInterno','AtResposta','AtSucessor','AtPublico','AtAnterior'
    $c.AtArquivo.Add_Click({ TrocaAt })
    $c.AtCancelar.Add_Click({ FecharTrocaAt })
    $c.AtEscolher.Add_Click({ TransferirArquivoAt })
    $c.AtRetomar.Add_Click({ RestaurarAt $st.PendenteAt '' })
    $c.AtExcluir.Add_Click({ ReiniciarAt })
    $c.AtValidado.Add_Click({ AgendarAt })
    $c.AtPC.Text="$($Elo.Computador)   /   $($Elo.Equipamento)"
    foreach ($campo in 'AtNumero','AtAnalista','AtProblema','AtInterno','AtResposta','AtSucessor','AtNotas','AtResultado','AtPublico') {
      $c[$campo].Add_TextChanged({ AvisoAt ''; AgendarAt })
    }
    $c.AtAcesso.Add_Click({ IrAt })
    $c.AtIniciar.Add_Click({ IniciarAt })
    $c.AtFerramentas.Add_Click({ $c.Menu.SelectedIndex=0 })
    $c.AtEncerrar.Add_Click({ RevisarAt $false })
    $c.AtEscalar.Add_Click({ RevisarAt $true })
    $c.AtConfirmar.Add_Click({ ConfirmarAt })
    $c.AtVoltar.Add_Click({ VoltarAt })
    $c.AtAssumir.Add_Click({ AssumirAt })
    $c.AtNova.Add_Click({ ReiniciarAt })
    $c.AtDescartar.Add_Click({ ReiniciarAt })
    $c.AtImportar.Add_Click({
      $resumos=@(foreach ($b in $c.Guias365.Children) {
        if ($b.Tag.Notas.Trim() -or $b.Tag.Marcados -contains $true) { Resumo365 $b.Tag }
      })
      if (-not $resumos.Count) { AvisoAt 'Preencha um roteiro do Microsoft 365 na tela inicial antes de incluir.'; return }
      foreach ($resumo in $resumos) {
        if (-not $c.AtNotas.Text.Contains($resumo)) { $c.AtNotas.AppendText([string]$(if ($c.AtNotas.Text) { [Environment]::NewLine }) + $resumo) }
      }
      AvisoAt (FraseAt 'Triagem inclu&#237;da nas notas internas.') ok
    })
    foreach ($b in $c.AtCopiarInterno,$c.AtCopiarCliente) {
      $b.Add_Click({ param($o,$ev)
        $interno=$o -eq $c.AtCopiarInterno
        $campo=if ($interno) { $c.AtInterno } else { $c.AtResposta }
        if (-not $campo.Text.Trim()) { AvisoAt 'Campo vazio.'; return }
        try {
          [Windows.Clipboard]::SetText($campo.Text)
          AvisoAt $(if ($interno) { 'Nota interna copiada. Cole somente no campo interno.' } else { 'Resposta ao cliente copiada.' }) ok
        } catch { AvisoAt 'Falha ao copiar. Selecione o texto manualmente.' }
      })
    }
  }
  function Secao {
    if ($st.Espera -in 'lista', 'escolha', 'campo', 'continua') { $st.Ir = $true; Cancelar; return }   # sai da opcao; a pagina abre quando ela terminar
    if ($st.Ocupado) { return }
    $i = $c.Menu.SelectedIndex; $st.Espera = 'fim'
    if ($i -le 0) { Problemas; Pagina PagInicio; return }
    $x = $c.Menu.SelectedItem.Tag; $c.TituloSecao.Text = $x.Nome; $c.Opcoes.Children.Clear()
    $st.Vista = $x.Painel
    if ($x.Painel -eq 'chamado') { MostrarAt; Pagina PagChamado; return }
    if ($c.Sintoma -and $st.AvisoFav) { InfoPainel 'Os favoritos desta sessao nao puderam ser salvos.' aviso }
    if ($x.Painel -eq 'favoritos') { MostrarFavoritos }
    elseif ($x.Painel -eq 'historico') { MostrarHistorico }
    elseif ($x.Painel) { PrepararConsulta $x.Painel }
    elseif ($c.Sintoma) { foreach ($o in $x.Itens) { LinhaFerramenta $o } }
    else { foreach ($o in $x.Itens) { [void]$c.Opcoes.Children.Add((Peca Button Linha $o.Id (Conteudo $o $o.Id (Ficha $Elo.Cenas[$o.Id].Icone azul)) $o.Nome $o)) } }
    $c.RolaOpcoes.ScrollToTop(); Pagina PagOpcoes
  }

  # ---- caminho: do problema ao chamado. $st.Cam = o problema; $st.Res = como cada passo terminou; $st.Fim = o analista disse que resolveu
  function TemNotas365 {
    foreach ($b in $c.Guias365.Children) {
      if ($b.Tag.Notas -or $b.Tag.Marcados -contains $true) { return $true }
    }
    $false
  }
  function LimparFichas365([switch]$Confirmado) {
    if (-not (TemNotas365)) { return $true }
    if (-not $Confirmado -and [Windows.MessageBox]::Show($w, 'Apagar todas as notas e marcas do Microsoft 365 para iniciar outro atendimento?', 'Microsoft 365', 'YesNo', 'Question', 'No') -ne 'Yes') { return $false }
    foreach ($b in $c.Guias365.Children) {
      $b.Tag.Notas = ''
      $b.Tag.Marcados = [bool[]]::new($b.Tag.Itens.Count)
    }
    $c.Notas365.Clear()
    $c.Notas365.IsUndoEnabled = $false; $c.Notas365.IsUndoEnabled = $true
    $c.Itens365.Children.Clear()
    Mostra Ficha365 $false
    Mostra Limpar365 $false
    $true
  }
  function Atualizar365 {
    if ($st.Ficha) { AgendarAt }
    $g = $c.Ficha365.Tag
    $n = @($g.Marcados | Where-Object { $_ }).Count
    $c.Estado365.Text = "$n de $($g.Itens.Count) verificados"
    Mostra Limpar365 (TemNotas365)
  }
  function Abrir365($g) {
    $c.Ficha365.Tag = $g
    $c.Titulo365.Text = $g.Nome
    $c.Itens365.Children.Clear()
    for ($i = 0; $i -lt $g.Itens.Count; $i++) {
      $item = $g.Itens[$i]
      $b = Peca CheckBox Marca $i (Texto $item) $item @{}
      $b.IsChecked = $g.Marcados[$i]
      $b.Add_Click({ param($origem,$evento)
        $c.Ficha365.Tag.Marcados[$origem.Tag] = $origem.IsChecked
        Atualizar365
      })
      [void]$c.Itens365.Children.Add($b)
    }
    $c.Notas365.Text = $g.Notas
    $c.Notas365.IsUndoEnabled = $false; $c.Notas365.IsUndoEnabled = $true
    Atualizar365
    Mostra Ficha365 $true
  }
  function Resumo365($g) {
    $linhas = @("Triagem Microsoft 365 - $($g.Nome)")
    for ($i = 0; $i -lt $g.Itens.Count; $i++) {
      $estado = if ($g.Marcados[$i]) { 'Verificado' } else { 'Pendente' }
      $linhas += "[$estado] $($g.Itens[$i])"
    }
    if ($g.Notas.Trim()) { $linhas += "Notas: $($g.Notas.Trim())" }
    $linhas -join [Environment]::NewLine
  }
  function Preparar365 {
    $guias = @(
      @{ Rotulo='Outlook'; Nome='Outlook - mensagem ausente'; Busca='exchange email e-mail entrega spam'; Itens=@(
        'Remetente, destino, data e hora do envio', 'Alcance do problema e aviso de devolu&ccedil;&atilde;o',
        'Outlook na Web, lixo eletr&ocirc;nico e regras', 'Resultado do rastreamento e quarentena com o administrador') }
      @{ Rotulo='Teams'; Nome='Teams - falha de entrada'; Busca='login MFA senha conta acesso'; Itens=@(
        'Conta e organiza&ccedil;&atilde;o selecionadas', 'Hor&aacute;rio e mensagem de erro sem dados secretos',
        'Compara&ccedil;&atilde;o entre navegador e aplicativo', 'Impacto em outros usu&aacute;rios e disponibilidade do servi&ccedil;o') }
      @{ Rotulo='SharePoint'; Nome='SharePoint - acesso a pasta'; Busca='onedrive arquivo link compartilhar permissao'; Itens=@(
        'Site, pasta e tipo de acesso solicitado', 'Conta usada no navegador e mensagem exibida',
        'Acesso pelo site e pela pasta sincronizada', 'Aprova&ccedil;&atilde;o do respons&aacute;vel e permiss&otilde;es atuais') }
      @{ Rotulo='Caixa compartilhada'; Nome='Exchange - caixa compartilhada'; Busca='outlook enviar como automapping alias'; Itens=@(
        'Caixa de destino e conta que solicita acesso', 'Necessidade de leitura, envio como ou envio em nome de',
        'Autoriza&ccedil;&atilde;o do respons&aacute;vel e delega&ccedil;&otilde;es atuais', 'Teste na Web e no Outlook instalado') }
    )
    foreach ($g in $guias) {
      $g.Itens = @($g.Itens | ForEach-Object { [Net.WebUtility]::HtmlDecode($_) })
      $g.Marcados = [bool[]]::new($g.Itens.Count)
      $g.Notas = ''
      $b = Peca Button Botao $g $g.Rotulo $g.Nome @{}
      $b.Margin = '0,0,6,6'
      $b.Add_Click({ param($origem,$evento) Abrir365 $origem.Tag })
      [void]$c.Guias365.Children.Add($b)
    }
    $c.Notas365.Add_TextChanged({ $c.Ficha365.Tag.Notas = $c.Notas365.Text; Atualizar365 })
    $c.Fechar365.Add_Click({ Mostra Ficha365 $false })
    $c.Limpar365.Add_Click({ if ((LimparFichas365) -and $st.Ficha) { AgendarAt } })
    $c.Zerar365.Add_Click({
      $g = $c.Ficha365.Tag
      if ([Windows.MessageBox]::Show($w, 'Limpar as notas e marcas deste roteiro?', $g.Nome, 'YesNo', 'Question', 'No') -eq 'Yes') {
        $g.Notas = ''; $g.Marcados = [bool[]]::new($g.Itens.Count); Abrir365 $g
      }
    })
    $c.Copiar365.Add_Click({
      try { [Windows.Clipboard]::SetText((Resumo365 $c.Ficha365.Tag)); $c.Estado365.Text = 'Resumo copiado' }
      catch { $c.Estado365.Text = 'Falha ao copiar. Tente novamente.' }
    })
  }
  function FiltrarSintomas {
    $q = $c.Sintoma.Text.Trim()
    Mostra FavoritosInicio (-not $q)
    $comp = [Globalization.CultureInfo]::InvariantCulture.CompareInfo
    $total = 0
    foreach ($b in $c.Problemas.Children) {
      $p = $b.Tag
      $visivel = $comp.IndexOf("$($p.Nome) $($p.Detalhe)", $q, [Globalization.CompareOptions]'IgnoreCase, IgnoreNonSpace') -ge 0
      $b.Visibility = if ($visivel) { $total++; 'Visible' } else { 'Collapsed' }
    }
    $c.FerramentasBusca.Children.Clear()
    Mostra AcoesN1 (-not $q -or $q -match 'rede|dns|gateway|internet|evid.ncia|html|wi-?fi')
    Mostra LegendaProblemas ($total -gt 0)
    if ($q) {
      foreach ($o in $todas) {
        if ($q -ne $o.Id -and $comp.IndexOf("$($o.Nome) $($o.Detalhe)", $q, [Globalization.CompareOptions]'IgnoreCase, IgnoreNonSpace') -lt 0) { continue }
        $b = Peca Button Linha $o.Id (Conteudo $o $o.Id (Ficha $Elo.Cenas[$o.Id].Icone azul)) $o.Nome $o
        $b.Add_Click({ param($origem,$evento) Abrir $origem.Tag })
        [void]$c.FerramentasBusca.Children.Add($b)
        $total++
      }
    }
    $guias = 0
    foreach ($b in $c.Guias365.Children) {
      $g = $b.Tag
      $textoGuia = "Microsoft 365 M365 $($g.Nome) $($g.Busca) $($g.Itens)"
      $b.Visibility = if ($comp.IndexOf($textoGuia, $q, [Globalization.CompareOptions]'IgnoreCase, IgnoreNonSpace') -ge 0) { $guias++; 'Visible' } else { 'Collapsed' }
      if ($b.Visibility -eq 'Collapsed' -and $c.Ficha365.Tag -eq $g) { Mostra Ficha365 $false }
    }
    $local = -not $q -or $q -match 'outlook|onedrive|one drive|office|sincroni|modo seguro|reparo|365'
    Mostra OfficeN1 $local
    Mostra Painel365 ($guias -gt 0 -or $local)
    Mostra SemSintoma (-not $local -and $total + $guias -eq 0 -and $c.AcoesN1.Visibility -eq 'Collapsed')
    Mostra DicaBusca ($c.Sintoma.Text.Length -eq 0)
    Mostra LimparBusca ($c.Sintoma.Text.Length -gt 0)
  }
  function CartaoSintoma($Problema, $Resumo, $Atual) {
    $painel = New-Object Windows.Controls.StackPanel
    $topo = New-Object Windows.Controls.DockPanel
    $icone = Ficha $Problema.Icone $(if ($Atual) { 'ok' } else { 'azul' })
    [void]$topo.Children.Add((Lado $icone Left '0'))
    $seta = Desenho 'E76C' dim 13
    $seta.HorizontalAlignment = 'Right'
    [void]$topo.Children.Add($seta)
    [void]$painel.Children.Add($topo)
    $nome = Texto $Resumo.Nome texto 15
    $nome.FontWeight = 'SemiBold'; $nome.Margin = '0,9,0,3'
    [void]$painel.Children.Add($nome)
    [void]$painel.Children.Add((Texto $Resumo.Detalhe $(if ($Atual) { 'ok' } else { 'dim' }) 13))
    $painel
  }
  function Problemas {
    $c.Problemas.Children.Clear()
    foreach ($p in $Elo.Problemas) {
      $aqui = $st.Cam -eq $p; $x = @{ Nome = $p.Nome; Detalhe = $(if ($aqui) { $Elo.Txt.andamento -f @($st.Res | Where-Object { $_ }).Count, $p.Passos.Count } else { $p.Detalhe }) }
      $conteudoCartao = if ($c.Sintoma) { CartaoSintoma $p $x $aqui } else { Conteudo $x '' (Ficha $p.Icone $(if ($aqui) { 'ok' } else { 'azul' })) }
      $b = Peca Button Linha $p $conteudoCartao $p.Nome $x; $b.Margin = '0,0,8,8'
      if ($aqui) { $b.BorderBrush = $pincel.ok }; [void]$c.Problemas.Children.Add($b)
    }
    if ($c.Sintoma) { FiltrarSintomas }
  }
  function Proximo { if ($st.Fim) { return -1 }; for ($i = 0; $i -lt $st.Cam.Passos.Count; $i++) { if (-not $st.Res[$i]) { return $i } }; -1 }
  function NomeOpcao([string]$Tecla) { @($todas | Where-Object { $_.Id -eq $Tecla })[0].Nome }
  function Sinal($R, [bool]$Atual) {   # ok, aviso, erro, atual ou por fazer
    if ($R -eq 'pulado') { Desenho 'E738' dim 14; return }
    if ($R) { Desenho @{ ok = 'E73E'; aviso = 'E7BA'; erro = 'E783' }[$R] $R 14 } else { $e = New-Object Windows.Shapes.Ellipse; $e.Width = $e.Height = 10; $e.StrokeThickness = 2; $e.Stroke = $pincel[$(if ($Atual) { 'azul' } else { 'dim' })]; if ($Atual) { $e.Fill = $pincel.azul }; $e }
  }
  function Caminho([double]$De = 14) {
    $p = $st.Cam; $n = Proximo; $c.TituloCaminho.Text = $p.Nome; $c.Passos.Children.Clear(); $i = 0
    $c.SubCaminho.Text = $(if ($n -lt 0) { $Elo.Txt.fimCaminho } else { $Elo.Txt.subCaminho })
    foreach ($s in $p.Passos) {
      $sin = New-Object Windows.Controls.Grid; $sin.Width = 20; [void]$sin.Children.Add((Sinal $st.Res[$i] ($i -eq $n))); $sin.VerticalAlignment = 'Center'
      $x = @{ Nome = NomeOpcao $s.Id; Detalhe = $s.Porque; Estado = $(if ($st.Res[$i]) { $Elo.Txt["passo$($st.Res[$i])"] }); Cor = $(if ($st.Res[$i] -eq 'pulado') { 'dim' } else { $st.Res[$i] }) }
      $b = Peca Button Linha $i (Conteudo $x $s.Id $sin) $x.Nome $x; if ($i -eq $n) { $b.Background = $pincel.escolhido }
      [void]$c.Passos.Children.Add($b); if ($i -lt 12) { Anima $b O 0, 1 (140 + 45 * $i) }; $i++
    }
    Mostra Resolvido ($n -ge 0 -and $n -lt $p.Passos.Count - 1)
    $c.Seguir.Content = $(if ($n -lt 0) { $Elo.Txt.novo } else { "Abrir $($p.Passos[$n].Id)  $([char]0xB7)  $(NomeOpcao $p.Passos[$n].Id)" }); $c.Seguir.Tag = $n
    Pagina PagCaminho $De; [void]$c.Seguir.Focus(); if ($n -ge 0) { $c.Passos.Children[$n].BringIntoView() }
  }
  function Trilha {   # os passos em miniatura, no alto da tarefa
    $c.Trilha.Children.Clear(); Mostra Trilha ($st.Passo -ge 0); if ($st.Passo -lt 0) { return }
    $t = Texto "$($st.Cam.Nome)  $([char]0xB7)  $($Elo.Txt.passoDe -f ($st.Passo + 1), $st.Cam.Passos.Count)" dim 12.5; $t.Margin = '0,0,12,0'; [void]$c.Trilha.Children.Add($t)
    for ($i = 0; $i -lt $st.Cam.Passos.Count; $i++) { $s = Sinal $st.Res[$i] ($i -eq $st.Passo); $s.VerticalAlignment = 'Center'; $s.Margin = '0,0,7,0'; [void]$c.Trilha.Children.Add($s) }
  }
  function Encerrar { Abrir 'T' ($st.Cam.Passos.Count - 1); $st.Fim = $true }
  function Novo {
    if ($st.Ficha) { IrAt; return }
    if ($c.Sintoma) {
      if (-not (LimparFichas365)) { return }
      $c.Sintoma.Clear()
      Mostra Ficha365 $false
    }
    $st.Cam = $null; $st.Passo = -1; $c.Menu.SelectedIndex = 0; Secao
  }
  function Voltar { if ($st.Rota) { Caminho -14 } else { Secao } }
  function Seguir { $n = Proximo; if ($n -lt 0) { Novo } else { Abrir $st.Cam.Passos[$n].Id $n } }

  # O Windows pode abrir a janela atras do terminal; ligar e desligar o Topmost traz para a frente
  function Frente { $w.WindowState = 'Normal'; $w.Topmost = $true; [void]$w.Activate(); $w.Topmost = $false }
  function NomeDe($X) { [Windows.Automation.AutomationProperties]::GetName($X) }
  # Os marcados aparecem embaixo, e um clique ali desmarca
  function Contar {
    if ($st.Quieto) { return }
    $ms = @($c.Lista.Children | Where-Object IsChecked); $n = $ms.Count
    $c.Principal.IsEnabled = $n -gt 0; $c.Principal.Content = $(if ($n) { "$($st.Botao) ($n)" } else { $st.Botao })
    $c.Marcados.Children.Clear(); Mostra Desmarcar $n
    if (-not $n) { $t = Texto 'Nada marcado' dim 12.5; $t.Margin = '0,4'; [void]$c.Marcados.Children.Add($t) }
    foreach ($m in $ms) { $s = NomeDe $m; [void]$c.Marcados.Children.Add((Peca Button Etiqueta $m "$s  $([char]0xD7)" "Tirar $s")) }
  }
  # Trava: marcar um item desmarca os que nao combinam com ele, e a barra diz o que saiu
  function Separar($X) {
    if ($st.Quieto) { return }
    $sai = @($c.Lista.Children | Where-Object { $_.IsChecked -and "$($_.Tag)" -in $st.Fora["$($X.Tag)"] })
    if ($sai) { $st.Quieto = $true; foreach ($k in $sai) { $k.IsChecked = $false; Treme $k }; $st.Quieto = $false }
    $c.Estado.Text = $(if ($sai) { $Elo.Txt.troca -f (NomeDe $X), (@($sai | ForEach-Object { NomeDe $_ }) -join ', ') } else { '' })
  }
  function Montar($m) {
    $c.Lista.Children.Clear(); $c.Notas.Text = $m.Notas; $c.Pergunta.Text = $m.Pergunta; Pausa; $st.Cancelou = $false
    Mostra Pergunta $m.Pergunta; Mostra Campo ($m.Busca -or ($m.T -eq 'campo' -and -not $m.Senha)); Mostra Senha $m.Senha; $st.Marcar = $m.T -eq 'lista'
    foreach ($x in $c.Campo, $c.Senha) { [Windows.Automation.AutomationProperties]::SetName($x, "$($m.Pergunta)") }
    $st.Espera = ''; $c.Campo.Text = $m.Padrao; Area $true; $c.RolaLista.ScrollToTop(); Chega $c.PagLista Y 16
  }
  # Linha com Acoes: o botao direito abre o menu sozinho; o clique e o teclado passam por Escolher
  function MenuDe($X) {
    $m = New-Object Windows.Controls.ContextMenu; $m.Style = $w.FindResource('MenuLinha'); $n = 0
    foreach ($a in $X.Acoes) {
      $n++; $i = New-Object Windows.Controls.MenuItem; $i.Style = $w.FindResource('MenuAcao'); $i.Header = $a; $i.Tag = "$($X.Id):$n"
      $i.Add_Click({ param($o, $e) if ($st.Espera -eq 'escolha') { Responder $o.Tag } }); [void]$m.Items.Add($i)
    }
    $m.Add_Opened({ param($o, $e) $st.Menu = $o; [void]$o.Items[0].Focus() }); $m
  }
  function Escolher($B) {
    if ($st.Espera -ne 'escolha') { return }
    if (-not $B.ContextMenu) { Responder $B.Tag; return }
    $B.ContextMenu.PlacementTarget = $B; $B.ContextMenu.Placement = $(if ($B.IsMouseOver) { 'MousePoint' } else { 'Bottom' }); $B.ContextMenu.IsOpen = $true
  }
  function Titulo([string]$Txt) { $t = Texto $Txt dim 13; $t.FontWeight = 'SemiBold'; $t.Margin = '4,12,0,6'; [void]$c.Lista.Children.Add($t) }

  # ---- pergunta. Perigo pede dois toques: o primeiro arma e o botao enche, travado; so o segundo confirma. Segurar o botao
  # seria mais curto, mas no acesso remoto o "soltar" pode se perder, e a acao se completaria sozinha.
  function Perguntar($m, [string]$Espera) {
    if ($Espera -eq 'fechar') { $st.Antes = $st.Espera } else { Pausa }
    $st.Cancelou = $false; Area $false; $tom = $(switch ($m.Nivel) { 'perigo' { 'erro' } 'cuidado' { 'aviso' } default { 'azul' } })
    Barra $Elo.Txt.teclas dim $m.Nao $m.Sim $Espera
    $st.Perigo = $m.Nivel -eq 'perigo'; $st.Muda = $m.Nivel -in 'perigo', 'cuidado'; $st.Sim = $m.Sim
    $c.PergTexto.Text = $m.Texto; $c.PergEfeito.Text = $m.Efeito; $c.PergEfeito.Foreground = $pincel[$(if ($st.Perigo) { 'erro' } else { 'dim' })]; Mostra PergEfeito $m.Efeito
    $c.Folha.Background = $pincel[$(if ($st.Perigo) { 'fundoPerigo' } else { 'cartao' })]; $c.Folha.BorderBrush = $pincel[$tom]
    Mostra Folha $true; Chega $c.Folha Y 28; Cena $(if ($st.Muda) { 'E7BA' } else { 'E9CE' }) $tom
    if ($st.Perigo) {
      Anima $c.Icone Y -34, 0 620 quica; Anima $c.Onda S 1, 1.45 1300 sempre; Anima $c.Onda O .9, 0 1300 sempre; Anima $c.Moldura O .25, .95, .25 1500 sempre
      if (-not $mexe) { $c.Moldura.Opacity = .8 }
      $g = New-Object Windows.Media.LinearGradientBrush; $g.StartPoint = '0,0'; $g.EndPoint = '1,0'
      foreach ($s in @('perigoCheio', 0), @('perigoCheio', 0), @('perigoVazio', 0), @('perigoVazio', 1)) { $g.GradientStops.Add((New-Object Windows.Media.GradientStop $pincel[$s[0]].Color, $s[1])) }
      $st.Enche = $g.GradientStops; $c.Principal.Background = $g
    } elseif ($st.Muda) { Anima $c.Icone S 1, 1.25, 1 460 }
    if ($m.Prazo) { $st.Prazo = (Get-Date).AddSeconds($m.Prazo); $st.PrazoTotal = $m.Prazo; Mostra Contagem $true; if ($mexe) { Anima $c.Contagem SX 1, 0 ($m.Prazo * 1000) reto } }
    [Windows.Automation.AutomationProperties]::SetHelpText($c.Secundario, "$($m.Texto) $($m.Efeito)"); [void]$c.Secundario.Focus()
  }
  function Encher([double]$Ate, [int]$Ms) {
    foreach ($i in 1, 2) {
      if ($mexe -and $Ms) { $st.Enche[$i].BeginAnimation([Windows.Media.GradientStop]::OffsetProperty, (New-Object Windows.Media.Animation.DoubleAnimation $Ate, ([Windows.Duration][TimeSpan]::FromMilliseconds($Ms)))) }
      else { $st.Enche[$i].BeginAnimation([Windows.Media.GradientStop]::OffsetProperty, $null); $st.Enche[$i].Offset = $Ate }
    }
  }
  function Desarmar { $st.Arma = ''; Encher 0 200; Anima $c.Principal S 1 0; $c.Estado.Text = $Elo.Txt.desarmou; Avisa $c.Estado }
  function Confirmar {
    if (Cedo) { return }
    if (-not $st.Perigo) { Sim; return }
    switch ($st.Arma) {
      '' { $st.Arma = 'enchendo'; $st.ArmaT = Get-Date; Encher 1 1200; $c.Estado.Text = $Elo.Txt.lendo; Avisa $c.Estado; Treme $c.Folha }
      'enchendo' { Treme $c.Principal }
      'pronto' { Sim }
    }
  }
  function Sim { if ($st.Espera -eq 'fechar') { Matar } else { Responder 's' } }
  function Armou { $st.Arma = 'pronto'; $st.ArmaT = Get-Date; Encher 1 0; $c.Estado.Text = $Elo.Txt.armou; Avisa $c.Estado; Anima $c.Principal S 1, 1.05, 1 900 sempre }
  # Tarefa travada nao pode prender o tecnico: encerra este PowerShell a forca, porque quem trabalha pode estar preso dentro do
  # Windows. Antes traz o terminal de volta, senao ele ficaria escondido para sempre.
  function Matar {
    if ($Elo.Log) { try { Add-Content -Path $Elo.Log -Value ("{0:yyyy-MM-dd HH:mm:ss}  Fechado a forca durante: {1}" -f (Get-Date), $c.TituloTarefa.Text) -ErrorAction Stop } catch {} }
    if ($Elo.Term) { [void][TT.Tela]::ShowWindow($Elo.Term.Janela, $Elo.Term.Volta) }
    [Diagnostics.Process]::GetCurrentProcess().Kill()
  }

  # ---- resultado
  function Pior([string]$Tom, [string]$Txt) {
    $n = [array]::IndexOf(('', 'ok', 'aviso', 'erro'), $Tom); if ($n -lt 1 -or $n -lt $st.Pior) { return }
    if ($n -gt $st.Pior) { $st.Frase = '' }; $st.Pior = $n; if ($Txt -and $Txt -ne 'Feito.' -and ($n -eq 1 -or -not $st.Frase)) { $st.Frase = $Txt }   # de aviso e erro vale o primeiro: os outros costumam ser consequencia
  }
  function Desfecho {
    $r = @('ok', 'ok', 'aviso', 'erro')[$st.Pior]; Cena @{ ok = 'E73E'; aviso = 'E7BA'; erro = 'E783' }[$r] $r
    if ($r -eq 'ok') { Mostra Icone $false; Mostra Certo $true; Anima $c.Certo D 12, 0 420; Anima $c.Disco S .6, 1 420 mola; Anima $c.Onda S 1, 1.5 700; Anima $c.Onda O .9, 0 700 }
    elseif ($r -eq 'aviso') { Anima $c.Icone S .5, 1 420 mola } else { Treme $c.Palco }
    $t = $Elo.Txt[$(if ($r -eq 'erro' -and $st.Tecla -in '1', '2', '3', '4', 'E') { 'achou' } else { $r })]
    $c.Fase.Text = (@($t, ($st.Frase -replace '^falhou: '), $(if ([int]$st.Soma) { Tempo $st.Soma })) | Where-Object { $_ }) -join "  $([char]0xB7)  "; $c.Fase.Foreground = $pincel[$r]; $r
  }
  function Paragrafo { $p = New-Object Windows.Documents.Paragraph; $p.Margin = '0'; $c.Saida.Document.Blocks.Add($p); Mostra CaixaSaida $true; $st.Par = $p; $p }
  function Trecho([string]$Txt, [string]$Tom, [string]$Fonte) { $r = New-Object Windows.Documents.Run $Txt; $r.Foreground = $pincel[$Tom]; if ($Fonte) { $r.FontFamily = $Fonte }; $r }
  function Limpa { $c.Saida.Document.Blocks.Clear(); $st.Par = $null; $st.Linhas = 0; $st.Pior = 0; $st.Frase = ''; $st.Citadas = @() }
  # A saida cita outra opcao ("opcao W")? No fim, ela vira um botao.
  function Escreveu([string]$Tom, [string]$Txt) {
    $st.Linhas++; if ($Tom -ne 'dim') { $st.Cancelou = $false }; if ($Txt -match '^\s*Cancelado\b') { $st.Cancelou = $true }   # recusou a confirmacao: nao e um resultado
    foreach ($x in [regex]::Matches($Txt, '\bop\S{1,2}o ([A-Z1-9])\b')) { $k = $x.Groups[1].Value; if ($k -cne $st.Tecla -and $k -cnotin $st.Citadas -and $todas.Id -ccontains $k) { $st.Citadas += $k } }
  }
  function Tratar($m) {
    if (($st.Ir -or $st.Pulando) -and $m.T -in 'lista', 'escolha', 'campo', 'continua') { $Elo.Respostas.Add('0'); return }
    switch ($m.T) {
      'atividade' { EventoAt $m.Nome $m.Estado $m.Cor $m.Detalhe }
      'dados' {
        foreach ($x in $m.Linhas) {
          if ($c.PagChamado -and $x.Rotulo -eq 'Windows') { $st.WindowsAt=$x.Valor }
          $p = New-Object Windows.Controls.StackPanel; $p.Margin = '0,8,16,0'; [void]$p.Children.Add((Texto $x.Rotulo dim 12.5)); [void]$p.Children.Add((Texto $x.Valor))
          if ($x.Uso) { $f = Moldar $null $pincel.tecla 2 '0'; $f.Height = 4; $f.Margin = '0,6,0,0'; $b = Moldar $null $pincel[$(if ($x.Uso -ge .93) { 'erro' } elseif ($x.Uso -ge .85) { 'aviso' } else { 'azul' })] 2 '0'; $b.Height = 4; $f.Child = $b; [void]$p.Children.Add($f); Anima $b SX 0, $x.Uso 900 }
          [void]$c.Dados.Children.Add($p)
        }
      }
      'inicio' {
        if ($c.Sintoma) {
          $st.Relogio = [Diagnostics.Stopwatch]::StartNew()
          $st.FerramentaAt = if ($m.Tecla -like 'office-*') { "$($m.Titulo) - $($m.Detalhe)" } else { $m.Titulo }
        }
        $st.Ocupado = $true; $st.Ir = $false; $st.Cancelou = $false; $st.Mudou = $false; $st.Tecla = $m.Tecla; $st.Inicio = $null; $st.Soma = 0; $st.Fez = 0
        $c.TituloTarefa.Text = $m.Titulo; $c.Fase.Text = $m.Detalhe; $c.Fase.Foreground = $pincel.dim; Limpa; Trilha; Area $false; Trabalhando; Pagina PagTarefa
      }
      'limpa' { Limpa }
      'estado' { $st.Fazendo = $m.Texto; if (-not $st.Espera) { $c.Estado.Text = "$($m.Texto)..." } }
      'parar' { Barra $c.Estado.Text dim 'Parar' '' 'parar'; Mexer }
      'seg' {
        if (-not $st.Par) { [void](Paragrafo) }
        $t = $m.Texto; $vivo = $t.StartsWith("`r")
        if ($vivo) { $st.Par.Inlines.Clear(); $t = $t.TrimStart("`r"); $st.Vivo = $true }   # linha que se atualiza no lugar
        $st.Par.Inlines.Add((Trecho $t $m.Cor 'Consolas')); if ($t.Trim()) { Escreveu $m.Cor $t; if (-not $st.Vivo) { Pior $m.Cor '' } }
        if ($m.Quebra) { $st.Par = $null; $st.Vivo = $false }
      }
      'pct' { if ($st.Espera -in '', 'parar') { Mostra Andamento $true; Anima $c.Barrinha SX ([int]$m.Valor / 100) 300; $st.Pct = " ($($m.Valor)%)" } }
      'linha' {
        if ($m.Tipo -eq 'titulo' -and $m.Texto -eq $c.TituloTarefa.Text) { return }   # ja esta escrito no alto
        $p = Paragrafo; $st.Par = $null
        if ($m.Tipo -eq 'titulo') { $p.Margin = '0,12,0,4'; $r = Trecho $m.Texto ciano; $r.FontWeight = 'SemiBold'; $r.FontSize = 15; $p.Inlines.Add($r) }
        else {
          $s = @{ ok = 'E73E'; aviso = 'E7BA'; erro = 'E783' }[$m.Tipo]; $p.Margin = '0,2'
          if ($s) { $p.Inlines.Add((Trecho (Glifo $s) $m.Tipo $c.Icone.FontFamily.Source)); $p.Inlines.Add((Trecho '  ' texto)) }
          $p.Inlines.Add((Trecho $m.Texto $(if ($m.Tipo -eq 'ok') { 'texto' } else { $m.Tipo }))); Escreveu $m.Tipo $m.Texto; Pior $m.Tipo $m.Texto; if ($m.Tipo -in 'ok', 'erro') { $st.Fez = $st.Pior }
        }
      }
      'lista' {
        Montar $m; $st.Botao = $m.Botao; $st.Fora = @{}; foreach ($x in $m.Itens) { $st.Fora["$($x.Id)"] = @($x.Fora) }
        $g = ''
        foreach ($x in $m.Itens) {
          if ($x.Grupo -and $x.Grupo -ne $g) { $g = $x.Grupo; Titulo $g }
          $k = Peca CheckBox Marca $x.Id (Conteudo $x) $x.Nome $x; $k.IsChecked = $x.Marcado; [void]$c.Lista.Children.Add($k)
        }
        Barra '' dim 'Cancelar' $m.Botao 'lista'; Contar
        if ($m.Busca) { [void]$c.Campo.Focus() } elseif ($m.Itens) { [void]@($c.Lista.Children | Where-Object Focusable)[0].Focus() }   # o primeiro pode ser um titulo
      }
      'escolha' {
        Montar $m; $g = ''
        foreach ($x in $m.Itens) {
          if ($x.Grupo -and $x.Grupo -ne $g) { $g = $x.Grupo; Titulo $g }
          $b = Peca Button Linha $x.Id (Conteudo $x $(if (-not $m.Busca) { $x.Id })) $x.Nome $x; if ($x.Acoes) { $b.ContextMenu = MenuDe $x }; [void]$c.Lista.Children.Add($b)
        }
        Barra '' dim $m.Voltar '' 'escolha'
        # O foco tem borda e parece "selecionado": comeca no que esta valendo
        if ($m.Busca) { [void]$c.Campo.Focus() } elseif ($m.Itens) { $f = @($c.Lista.Children | Where-Object Focusable); [void](@($f | Where-Object { "$($_.Tag)" -eq $m.Atual }) + $f)[0].Focus() }
      }
      'campo' {
        Montar $m; Barra '' dim 'Cancelar' 'OK' 'campo'
        if ($m.Senha) { $c.Senha.Clear(); [void]$c.Senha.Focus() } else { $c.Campo.SelectAll(); [void]$c.Campo.Focus() }
      }
      'pergunta' { Perguntar $m 'pergunta' }
      'continua' {
        if ($st.Cancelou -or -not $st.Linhas) { $Elo.Respostas.Add('0'); return }   # nada para ler
        Pausa; Barra '' dim '' 'Continuar' 'continua'; [void]$c.Principal.Focus()
      }
      'fim' {
        Pausa
        $sai = $st.Ir -or $st.Cancelou -or -not $st.Linhas   # saiu pelo Voltar ou sem fazer nada: volta direto para as opcoes
        $st.Ocupado = $false; $foi = $st.Ir; $st.Ir = $false; Mostra Aviso $m.Reiniciar
        # U e B so terminam pelo Voltar, e a N pode ser so a conferencia: o passo conta se algo ja deu certo ou errado
        $prox = -1; $v = $(if ($sai) { $st.Fez } else { [math]::Max($st.Pior, 1) }); if ($v -and $st.Passo -ge 0) { $st.Res[$st.Passo] = @('', 'ok', 'aviso', 'erro')[$v]; $prox = Proximo; Trilha }
        $b = $(if ($st.Passo -lt 0) { @($(if ($st.Tecla -ne 'T') { $Elo.Txt.dados }), 'Voltar') } elseif ($prox -lt 0) { @($Elo.Txt.verCaminho, $Elo.Txt.novo) }
          else { $u = $prox -eq $st.Cam.Passos.Count - 1; @($(if ($u) { $Elo.Txt.verCaminho } else { 'Resolvido' }), "$($Elo.Txt.proximo): $(NomeOpcao $st.Cam.Passos[$prox].Id)") })
        if ($c.Sintoma) { RegistrarAtividade $v; $Elo.Reinicio = $m.Reiniciar }
        Barra '' dim $b[0] $b[1] 'fim'
        if ($st.Pulando) {
          $st.Pulando = $false
          if (-not $st.Res[$st.Passo]) { $st.Res[$st.Passo] = 'pulado' }
          if ((Proximo) -lt 0) { Caminho } else { Seguir }
          return
        }
        if ($sai) { if ($foi) { Secao } else { Voltar }; return }
        [void](Desfecho); $c.Atalhos.Children.Clear()
        foreach ($k in @($st.Citadas | Where-Object { $prox -lt 0 -or $_ -ne $st.Cam.Passos[$prox].Id }) | Select-Object -First 3) { [void]$c.Atalhos.Children.Add((Peca Button Etiqueta $k "Abrir $k  $([char]0xB7)  $(NomeOpcao $k)" "Abrir $(NomeOpcao $k)")) }
        Mostra Atalhos $c.Atalhos.Children.Count; [void]$c.Principal.Focus()
      }
    }
  }
  try {
    Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
    $w = [Windows.Markup.XamlReader]::Parse($Elo.Xaml)
    $c = @{}; foreach ($n in [regex]::Matches($Elo.Xaml, 'x:Name="([A-Z]\w+)"')) { $n = $n.Groups[1].Value; $c[$n] = $w.FindName($n) }
    $pincel = @{}; $fraco = @{}
    foreach ($k in $Elo.Cores.Keys) {
      $pincel[$k] = New-Object Windows.Media.SolidColorBrush ([Windows.Media.ColorConverter]::ConvertFromString($Elo.Cores[$k])); $fraco[$k] = $pincel[$k].Clone(); $fraco[$k].Opacity = .16; $pincel[$k].Freeze(); $fraco[$k].Freeze()
    }
    $mexe = [Windows.SystemParameters]::ClientAreaAnimation -and -not [Windows.SystemParameters]::IsRemoteSession -and ([Windows.Media.RenderCapability]::Tier -shr 16) -gt 0
    $props = @{ SX = 0, [Windows.Media.ScaleTransform]::ScaleXProperty; SY = 0, [Windows.Media.ScaleTransform]::ScaleYProperty; G = 1, [Windows.Media.RotateTransform]::AngleProperty
      X = 2, [Windows.Media.TranslateTransform]::XProperty; Y = 2, [Windows.Media.TranslateTransform]::YProperty; O = -1, [Windows.UIElement]::OpacityProperty; D = -1, [Windows.Shapes.Shape]::StrokeDashOffsetProperty }
    $st = @{ Ocupado = $false; Espera = 'fim'; Ir = $false; Cancelou = $false; Linhas = 0; Inicio = $null; Soma = 0; Prazo = $null; PrazoTotal = 0; Fazendo = ''; Par = $null; Vivo = $false; Botao = ''; Pct = ''; Quieto = $false; Menu = $null; Calado = [datetime]::MinValue
      Desde = [datetime]::MinValue; Perigo = $false; Muda = $false; Mudou = $false; Sim = ''; Antes = ''; Arma = ''; ArmaT = $null; Enche = $null; Pior = 0; Frase = ''; Citadas = @(); Tecla = ''; Cam = $null; Passo = -1; Res = @(); Trocou = $false; Fez = 0; Rota = $false; Fim = $false; Marcar = $false }
    $c.Saida.Document.PagePadding = '0'; $c.Saida.Document.FontFamily = $w.FontFamily; $c.Saida.Document.FontSize = 13.5; $c.Certo.Stroke = $pincel.ok
    $w.Height = [math]::Min($w.Height, [Windows.SystemParameters]::WorkArea.Height); $w.Width = [math]::Min($w.Width, [Windows.SystemParameters]::WorkArea.Width)   # tela pequena
    $c.Versao.Text = $Elo.Versao; $c.Equipamento.Text = $Elo.Equipamento
    $todas = @($Elo.Secoes | ForEach-Object { $_.Itens })
    $inicio = if ($c.Sintoma) { 'In' + [char]237 + 'cio' } else { 'Problemas' }
    $paineis = @()
    if ($c.Sintoma) {
      $paineis = @(
        @{ Nome='Atendimento'; Icone='E77F'; Painel='chamado' }
        @{ Nome='Sa'+[char]250+'de do PC'; Icone='E9D9'; Painel='saude' }
        @{ Nome='Favoritos'; Icone='E735'; Painel='favoritos' }
        @{ Nome='Impressoras'; Icone='E749'; Painel='impressoras' }
        @{ Nome='Hist'+[char]243+'rico'; Icone='E81C'; Painel='historico' }
      )
    }
    foreach ($x in @(@{ Nome = $inicio; Icone = 'E80F' }) + $paineis + @($Elo.Secoes)) {
      $d = New-Object Windows.Controls.StackPanel; $d.Orientation = 'Horizontal'; $i = Desenho $x.Icone azul 16; $i.Margin = '0,0,12,0'; [void]$d.Children.Add($i)
      $t = New-Object Windows.Controls.TextBlock; $t.Text = $x.Nome; [void]$d.Children.Add($t); $li = New-Object Windows.Controls.ListBoxItem; $li.Content = $d; $li.Tag=$x; [Windows.Automation.AutomationProperties]::SetName($li, $x.Nome); [void]$c.Menu.Items.Add($li)
      if ($x.Painel -eq 'chamado') { $st.NavAt=$t; $st.ItemAt=$li }
    }
    if ($c.Sintoma) {
      $Elo.Cenas['rede-rapida'] = $Elo.Cenas.N
      $c.RedeRapida.Add_Click({ Abrir 'rede-rapida' })
      $c.ResumoPC.Add_Click({ Abrir '1' })
      $c.TicketN1.Add_Click({ Abrir 'T' })
      $c.ReparosN2.Add_Click({ Abrir 'N' })
      $c.RelatorioN2.Add_Click({ Abrir '2' })
      $Elo.Cenas['office-n1'] = $Elo.Cenas['office-n2'] = $Elo.Cenas.O
      $Elo.Cenas['fila-local'] = $Elo.Cenas['teste-local'] = $Elo.Cenas.I
      IniciarPaineis
      PrepararAt
      $c.OfficeN1.Add_Click({ Abrir 'office-n1' })
      $c.OfficeN2.Add_Click({ Abrir 'office-n2' })
      Preparar365
      $c.Sintoma.Add_TextChanged({ FiltrarSintomas })
      $c.LimparBusca.Add_Click({ $c.Sintoma.Clear(); [void]$c.Sintoma.Focus() })
    }
    Problemas; $c.Menu.SelectedIndex = 0
    $c.Menu.Add_SelectionChanged({ $st.Trocou = $true; Secao })
    if ($c.PagChamado) { PendenteAt }
    # Clicar no grupo que ja esta aceso tambem volta para a pagina dele
    $c.Menu.Add_PreviewMouseLeftButtonUp({ param($o, $e) if (-not $st.Trocou -and [Windows.Controls.ItemsControl]::ContainerFromElement($c.Menu, $e.OriginalSource)) { Secao }; $st.Trocou = $false })
    $c.PagInicio.Add_SizeChanged({ $c.Problemas.Columns = $c.Dados.Columns = $(if ($c.PagInicio.ActualWidth -lt 640) { 2 } else { 3 }) })
    $w.Add_SizeChanged({ $c.Principal.MaxWidth = $c.Seguir.MaxWidth = $w.ActualWidth * .37; if ($c.PagLista.Visibility -eq 'Visible') { Area $true } })   # nome comprido nao empurra o resto da barra
    $clique = [Windows.Controls.Primitives.ButtonBase]::ClickEvent
    $c.Problemas.AddHandler($clique, [Windows.RoutedEventHandler]{ param($o, $e) $p = $e.Source.Tag; if ($st.Cam -ne $p) { $st.Cam = $p; $st.Res = @($null) * $p.Passos.Count; $st.Fim = $false }; Caminho })
    foreach ($n in 'Opcoes', 'Atalhos') { $c[$n].AddHandler($clique, [Windows.RoutedEventHandler]{ param($o, $e) Abrir $e.Source.Tag }) }
    $c.Passos.AddHandler($clique, [Windows.RoutedEventHandler]{ param($o, $e) $i = $e.Source.Tag; Abrir $st.Cam.Passos[$i].Id $i })
    $c.Seguir.Add_Click({ Seguir }); $c.Resolvido.Add_Click({ Encerrar }); $c.OutroProblema.Add_Click({ $c.Menu.SelectedIndex = 0; Secao }); $c.DadosChamado.Add_Click({ Abrir 'T' })
    $c.Lista.AddHandler($clique, [Windows.RoutedEventHandler]{ param($o, $e) if ($e.Source -is [Windows.Controls.Button] -and -not (Cedo)) { Escolher $e.Source } })
    $c.Marcados.AddHandler($clique, [Windows.RoutedEventHandler]{ param($o, $e) $e.Source.Tag.IsChecked = $false })
    $c.Lista.AddHandler([Windows.Controls.Primitives.ToggleButton]::CheckedEvent, [Windows.RoutedEventHandler]{ param($o, $e) Separar $e.OriginalSource; Contar })
    $c.Lista.AddHandler([Windows.Controls.Primitives.ToggleButton]::UncheckedEvent, [Windows.RoutedEventHandler]{ Contar })
    $c.Desmarcar.Add_Click({ $st.Quieto = $true; foreach ($x in @($c.Lista.Children | Where-Object IsChecked)) { $x.IsChecked = $false }; $st.Quieto = $false; Contar })
    $c.Campo.Add_TextChanged({
      if ($st.Espera -notin 'lista', 'escolha') { return }
      $comp = [Globalization.CultureInfo]::InvariantCulture.CompareInfo; $q = $c.Campo.Text.Trim(); $n = 0
      foreach ($x in $c.Lista.Children) {
        $v = -not $q -or $comp.IndexOf((NomeDe $x), $q, [Globalization.CompareOptions]'IgnoreCase, IgnoreNonSpace') -ge 0
        $x.Visibility = $(if ($v) { 'Visible' } else { 'Collapsed' }); $n += [int]$v
      }
      $c.Estado.Text = $(if ($n) { '' } else { 'Nada com esse nome.' })
    })
    $c.Pular.Add_Click({
      if ((Cedo) -or $st.Passo -lt 0 -or $st.Espera -notin 'lista', 'escolha') { return }
      $st.Pulando = $true
      Cancelar
    })
    $c.Principal.Add_Click({
      if (Cedo) { return }
      switch ($st.Espera) {
        'lista' { Responder (@($c.Lista.Children | Where-Object IsChecked | ForEach-Object Tag) -join ',') }
        'campo' { if ($c.Senha.Visibility -eq 'Visible') { $x = $c.Senha.SecurePassword; $c.Senha.Clear(); Responder $x } else { Responder "=$($c.Campo.Text.Trim())" } }
        'continua' { Responder '1' }
        'fim' { if ($st.Passo -lt 0) { Voltar } else { Seguir } }
        { $_ -in 'pergunta', 'fechar' } { Confirmar }
      }
    })
    $c.Secundario.Add_Click({
      if ($st.Espera -eq 'parar') { $Elo.Parar = $true; Pausa; Barra 'Parando...' dim '' '' ''; return }
      if ($st.Espera -eq 'fechar') { Esperar; return }
      if ($st.Espera -ne 'fim') { Cancelar; return }
      if ($st.Passo -lt 0) { Abrir 'T' } elseif ($c.Secundario.Content -eq 'Resolvido') { Encerrar } else { Caminho -14 }
    })
    $c.Copiar.Add_Click({
      $d = $c.Saida.Document; $t = (New-Object Windows.Documents.TextRange $d.ContentStart, $d.ContentEnd).Text -replace (Glifo 'E73E'), 'OK' -replace (Glifo 'E7BA'), '!' -replace (Glifo 'E783'), 'X'
      try { [Windows.Clipboard]::SetText($t); $c.Estado.Text = 'Texto copiado' } catch { $c.Estado.Text = 'Nada copiado. Tente de novo.' }
    })
    $c.IrTexto.Add_Click({ $Elo.Texto = $true; $w.Close() })
    $c.Reiniciar.Add_Click({ Abrir 'reiniciar' })
    # Teclado: S/N nas perguntas, o numero ou a letra da linha nas escolhas e nas opcoes, Esc para voltar
    $w.Add_PreviewKeyDown({ param($o, $e)
      if ($e.IsRepeat -and $e.Key -eq 'Return') { $e.Handled = $true; return }   # Enter preso nao atravessa uma tela atras da outra
      if ($e.IsRepeat -or $st.Menu.IsOpen) { return }   # com o menu de uma linha aberto, as teclas (e o Esc) sao dele
      if ($c.Sintoma -and $c.PagInicio.IsVisible) {
        if ($e.Key -eq 'F' -and [Windows.Input.Keyboard]::Modifiers -eq 'Control') { $e.Handled = $true; [void]$c.Sintoma.Focus(); $c.Sintoma.SelectAll(); return }
        if ($e.Key -eq 'Escape' -and $c.Sintoma.IsFocused) { $e.Handled = $true; $c.Sintoma.Clear(); [void]$c.Menu.SelectedItem.Focus(); return }
      }
      $tarefa = $c.PagTarefa.Visibility -eq 'Visible'; $foco = [Windows.Input.Keyboard]::FocusedElement
      if ($c.PagChamado -and $c.PagChamado.IsVisible) { return }
      if ($e.Key -eq 'Escape') {
        if (-not $tarefa -and $c.PagCaminho.Visibility -eq 'Visible') { $e.Handled = $true; $c.Menu.SelectedIndex = 0; Secao; return }
        if (-not $tarefa -or $st.Espera -in '', 'parar') { return }
        $e.Handled = $true
        switch ($st.Espera) { 'fim' { Voltar } 'continua' { Responder '1' } 'fechar' { Esperar } default { Cancelar } }
        return
      }
      $perg = $tarefa -and $st.Espera -in 'pergunta', 'fechar'
      if ($perg -and $e.Key -eq 'Return' -and $foco -eq $c.Principal) { $e.Handled = $true; Treme $c.Principal; return }   # Tab + Enter tambem nao confirma
      if ($foco -is [Windows.Controls.TextBox] -or $foco -is [Windows.Controls.PasswordBox] -or ([int][Windows.Input.Keyboard]::Modifiers -band 11)) { return }   # 11 = Alt, Ctrl ou Windows
      $t = "$($e.Key)" -replace '^(D|NumPad)(?=\d$)'
      if ($t -notmatch '^[A-Z0-9]$') { return }
      $e.Handled = $true
      if ($perg) { if ($t -eq 'S') { Confirmar } elseif ($t -eq 'N') { if ($st.Espera -eq 'fechar') { Esperar } else { Responder '0' } } }
      elseif ($tarefa -and $st.Espera -eq 'escolha') { if ($t -eq '0') { Cancelar } else { $b = @($c.Lista.Children | Where-Object { "$($_.Tag)" -eq $t })[0]; if ($b) { [void]$b.Focus(); Escolher $b } } }
      elseif ($todas.Id -contains $t -and -not (Cedo)) { Abrir $t }
    })
    $w.Add_SourceInitialized({ try { $v = 1; [void][TT.Con]::DwmSetWindowAttribute((New-Object Windows.Interop.WindowInteropHelper $w).Handle, 20, [ref]$v, 4) } catch {} })   # barra de titulo escura
    $w.Add_Closing({ param($o, $e)
      $salva=$st.Ficha -and $st.Ficha.Etapa -ne 'fechada' -and (GravarAt)
      if (-not $salva -and -not $Elo.Encerrar -and $c.PagChamado -and ($st.Ficha -or (CadastroPreenchidoAt))) {
        if ([Windows.MessageBox]::Show($w,(FraseAt 'A ficha e os textos ser&#227;o perdidos ao sair. Fechar mesmo assim?'),'Atendimento','YesNo','Question','No') -ne 'Yes') {
          $e.Cancel=$true; $Elo.Texto=$false; return
        }
      }
      if ($Elo.Encerrar -or -not $st.Ocupado -or $st.Espera -notin '', 'parar', 'fechar') { return }
      $e.Cancel = $true
      if ($Elo.Texto) { $Elo.Texto = $false; $st.Calado = (Get-Date).AddSeconds(3); $c.Estado.Text = 'Espere a tarefa terminar para trocar de menu.'; return }
      if ($st.Espera -eq 'fechar') { Treme $c.Folha; return }
      Perguntar @{ Nivel = 'perigo'; Texto = $Elo.Txt.fechar; Efeito = $Elo.Txt.fecharEfeito; Sim = $Elo.Txt.forcar; Nao = 'Esperar' } 'fechar'
    })
    $tempo = New-Object Windows.Threading.DispatcherTimer; $tempo.Interval = [TimeSpan]::FromMilliseconds(120)
    $tempo.Add_Tick({
      if ($Elo.Encerrar) { $w.Close(); return }
      if ($c.Sintoma) { AtualizarPainel }
      if ($st.Ficha.Etapa -eq 'ativa') { RelogioAt }
      if ($st.Ficha -and $st.Ficha.Etapa -ne 'fechada' -and ($st.AlteradoAt -or $st.Ficha.Etapa -eq 'ativa') -and [datetime]::Now -ge $st.ProximaAt) { [void](GravarAt) }
      $m = $null; $n = 0
      while ($n -lt 200 -and $Elo.Fila.TryDequeue([ref]$m)) { Tratar $m; $n++ }
      if ($n) { $c.Saida.ScrollToEnd() }
      if ($st.Arma) {
        $q = ((Get-Date) - $st.ArmaT).TotalMilliseconds
        if ($st.Arma -eq 'enchendo') { if ($q -ge 1200) { Armou } elseif (-not $mexe) { Encher ($q / 1200) 0 } } elseif ($q -ge 6000) { Desarmar }
      }
      if ($st.Prazo) {
        $q = [math]::Ceiling(($st.Prazo - (Get-Date)).TotalSeconds)
        if ($q -le 0) { Responder '0' } else { $c.Estado.Text = "$($Elo.Txt.sozinho) $q s"; if (-not $mexe) { Anima $c.Contagem SX ($q / $st.PrazoTotal) 0 } }
      } elseif ($st.Inicio -and $st.Espera -ne 'fechar' -and (Get-Date) -gt $st.Calado) {
        $q = [int]$st.Inicio.Elapsed.TotalSeconds
        if ($q -ge 2) { $c.Estado.Text = "$($st.Fazendo)... $(Tempo $q)$($st.Pct)" }
      }
    })
    $w.Add_ContentRendered({ Frente; $Elo.Aberta = $true })
    $tempo.Start()
    [void]$w.ShowDialog()
    $tempo.Stop()
  } catch { $Elo.Erro = "$($_.Exception.Message) (linha $($_.InvocationInfo.ScriptLineNumber) da janela)" }
  finally {
    if ($st.Consulta) { [void]$st.Consulta.PS.BeginStop($null,$null); $st.Consulta.PS.Dispose() }
    $Elo.Fechou = $true
  }
}

# Uma tela so: com a janela aberta, o terminal some e volta no fim. Com outras abas nele (coisas do tecnico), so minimiza.
# Terminal que nao da para reconhecer (VS Code, acesso remoto) fica como esta.
function Hide-TTTerminal {
  try {
    if (-not ('TT.Tela' -as [type])) {
      Add-Type -Namespace TT -Name Tela -MemberDefinition '[DllImport("kernel32.dll")] public static extern IntPtr GetConsoleWindow();
        [DllImport("user32.dll")] public static extern IntPtr GetAncestor(IntPtr h, uint f);
        [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr h, int n);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetClassName(IntPtr h, System.Text.StringBuilder s, int n);'
    }
    $h = [TT.Tela]::GetAncestor([TT.Tela]::GetConsoleWindow(), 3); $s = New-Object Text.StringBuilder 100
    [void][TT.Tela]::GetClassName($h, $s, 100); $abas = 1
    if ("$s" -eq 'CASCADIA_HOSTING_WINDOW_CLASS') {
      Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes
      $A = [Windows.Automation.AutomationElement]
      $abas = $A::FromHandle($h).FindAll('Descendants', (New-Object Windows.Automation.PropertyCondition $A::ControlTypeProperty, ([Windows.Automation.ControlType]::TabItem))).Count
    } elseif ("$s" -ne 'ConsoleWindowClass') { return }
    [void][TT.Tela]::ShowWindow($h, $(if ($abas -eq 1) { 0 } else { 6 }))   # 0 = esconde, 6 = minimiza
    @{ Janela = $h; Volta = $(if ($abas -eq 1) { 5 } else { 9 }) }
  } catch { Add-TTLog ("{0:yyyy-MM-dd HH:mm:ss}  Terminal nao escondido: {1}" -f (Get-Date), $_.Exception.Message) }
}

# Uma opcao do menu, com rede de seguranca: um erro inesperado volta ao menu em vez de fechar o TecnoTools.
function Invoke-TTOpcao($Item) {
  $falhou = $false
  try { & $Item.Acao }
  catch {
    $falhou = $true
    Write-TT ("Erro inesperado em '{0}': {1}" -f $Item.Texto, ($_.Exception.Message -replace '\s+', ' ').Trim()) erro
    Write-TT ("Local: {0}" -f ($_.InvocationInfo.PositionMessage -split "`n")[0]) dim
    Write-TT 'O que ja tinha sido feito foi mantido. Volte ao menu e tente de novo; se repetir, mande o log.' aviso
  }
  if (-not $script:TT_Janela -and ($falhou -or -not $Item.Volta)) { Wait-TT }
}
# O que as duas pontas compartilham
function New-TTElo {
  $pc = $env:COMPUTERNAME
  if ($TT_Interface -eq 'nova') {
    $guidPc = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Cryptography' -ErrorAction SilentlyContinue).MachineGuid
    if ($guidPc -match '^[a-f0-9-]{36}$') { $pc=$guidPc }
    $consulta = $TT_ConsultaPainel.ToString().Replace('#FUNCAO_VIRTUAL', "function Test-TTImpressoraVirtual { ${function:Test-TTImpressoraVirtual} }")
  }
  $fila = 'Collections.Concurrent.BlockingCollection[object]'
  $txt = @{   # textos fixos da janela, que precisam de acento
    andamento = '{0} de {1} passos feitos'; subCaminho = 'Siga na ordem, ou abra direto o passo que precisar. Resolveu antes? Use Resolvido.'
    fimCaminho = 'Caminho completo. Se o problema continua, escolha outro ou use os grupos da esquerda.'
    passopulado = 'pulado'; passook = 'feito'; passoaviso = 'com aviso'; passoerro = 'com erro'; passoDe = 'passo {0} de {1}'; novo = 'Novo atendimento'; verCaminho = 'Ver o caminho'; proximo = 'Proximo'
    ok = 'Pronto'; aviso = 'Pronto, com avisos'; erro = 'Algo falhou'; achou = 'Problema encontrado'; dados = 'Dados do chamado'
    teclas = 'No teclado: S aceita, N recusa.'; lendo = 'Leia o aviso enquanto o botao enche.'; armou = 'Toque de novo para confirmar.'; desarmou = 'O tempo passou e nada foi feito.'; sozinho = 'Sem resposta, volta ao que era em'
    fechar = 'A tarefa ainda nao terminou. Fechar mesmo assim?'; fecharEfeito = 'O trabalho pode ficar pela metade: feche so se ela travou. Programas que ela abriu podem continuar rodando.'; forcar = 'Fechar agora'
    troca = 'Marcado: {0}. Desmarcado, porque nao combina: {1}.'
  }
  foreach ($k in @($txt.Keys)) { $txt[$k] = ConvertTo-TTAcento $txt[$k] }
  [hashtable]::Synchronized(@{
    Fila = New-Object 'Collections.Concurrent.ConcurrentQueue[object]'; Pedidos = New-Object $fila; Respostas = New-Object $fila
    Xaml = $TT_JanelaXaml; Secoes = @(Get-TTSecoesJanela); Problemas = @(Get-TTProblemas); Cenas = Get-TTCenas; Txt = $txt
    Computador=$env:COMPUTERNAME; Consulta=$consulta; Reinicio=[bool]$script:TT_PrecisaReiniciar
    ChaveAt='Software\TecnoTools\Atendimento'
    Preferencias='HKEY_CURRENT_USER\Software\TecnoTools'; ArquivoPC="HKEY_LOCAL_MACHINE\SOFTWARE\TecnoTools\Historico\$pc"
    Versao = ConvertTo-TTAcento "Versao $TT_Versao"; Equipamento = $script:TT_Maq.Equipamento
    Cores = $TT_CoresJanela.Clone()
    Aberta = $false; Parar = $false; Fechou = $false; Encerrar = $false; Texto = $false; Erro = $null; Term = $null
    Log = $(if ($script:TT_PastaSegura) { $TT_Log })
  })
}
function Start-TTJanela {
  $j = New-TTElo
  $rs = [runspacefactory]::CreateRunspace(); $rs.ApartmentState = 'STA'; $rs.ThreadOptions = 'ReuseThread'; $rs.Open()
  $rs.SessionStateProxy.SetVariable('Elo', $j)
  $ps = [powershell]::Create(); $ps.Runspace = $rs; [void]$ps.AddScript($TT_JanelaCodigo.ToString())
  $fim = $ps.BeginInvoke(); $term = $null; $visto = $false
  try {
    Write-TT 'TecnoTools aberto em janela. Este PowerShell faz o trabalho e volta quando ela fechar.' dim
    $j.Fila.Enqueue(@{ T = 'dados'; Linhas = @(Get-TTDadosJanela) })
    while (-not $fim.IsCompleted) {
      if ($j.Aberta -and -not $visto) { $visto = $true; $j.Term = $term = Hide-TTTerminal }   # so depois de a janela aparecer: se ela falhar, o terminal esta la
      $tecla = $null
      if (-not $j.Pedidos.TryTake([ref]$tecla, 300)) { continue }
      $it = if ($tecla -eq 'reiniciar') { @{ Texto = 'Reiniciar o computador'; Acao = { if (Read-TTSimNao -Sim Reiniciar -Nao 'Agora nao' 'Reiniciar agora?' perigo 'O computador reinicia na hora: o que nao foi salvo se perde e o acesso remoto cai.') { Restart-Computer -Force } } } }
            elseif ($tecla -eq 'fila-local' -and $TT_Interface -eq 'nova') { @{ Texto='Fila de impressao'; Acao={ Invoke-TTFilaSelecionada $j.Impressora } } }
            elseif ($tecla -eq 'teste-local' -and $TT_Interface -eq 'nova') { @{ Texto='Pagina de teste'; Acao={ Invoke-TTFilaSelecionada $j.Impressora -Testar } } }
            elseif ($tecla -eq 'office-n1' -and $TT_Interface -eq 'nova') { @{ Texto='Outlook e OneDrive: diagnostico local'; Acao={ Invoke-TTOfficeLocal } } }
            elseif ($tecla -eq 'office-n2' -and $TT_Interface -eq 'nova') { @{ Texto='Outlook e OneDrive: reparos locais'; Acao={ Invoke-TTOfficeLocal -Reparos } } }
            elseif ($tecla -eq 'rede-rapida' -and $TT_Interface -eq 'nova') { @{ Texto='Triagem de rede: gateway, DNS e internet'; Acao={ Invoke-TTRedeRapida } } }
            else { Get-TTItensMenu | Where-Object { $_.Tecla -eq $tecla } | Select-Object -First 1 }
      $x = Split-TTTexto $it.Texto; $j.Parar = $false; $j.Fila.Enqueue(@{ T = 'inicio'; Tecla = $tecla; Titulo = $x[0]; Detalhe = $x[1] }); $script:TT_Janela = $j
      try { Invoke-TTOpcao $it } finally { $script:TT_Janela = $null; $j.Fila.Enqueue(@{ T = 'fim'; Reiniciar = [bool]$script:TT_PrecisaReiniciar }) }
    }
  } finally {
    $script:TT_Janela = $null
    if (-not $fim.IsCompleted) { $j.Encerrar = $true; [void]$fim.AsyncWaitHandle.WaitOne(5000) }   # Ctrl+C no terminal fecha a janela
    if ($term) { [void][TT.Tela]::ShowWindow($term.Janela, $term.Volta) }
    foreach ($e in @($ps.Streams.Error) | Select-Object -First 5) { Add-TTLog ("{0:yyyy-MM-dd HH:mm:ss}  Janela: {1} (linha {2})" -f (Get-Date), $e.Exception.Message, $e.InvocationInfo.ScriptLineNumber) }
    $ps.Dispose(); $rs.Dispose()
  }
  $script:TT_Sair = -not ($j.Erro -or $j.Texto)   # fechar a janela encerra; com erro ou pelo link, segue no menu de texto
  if ($j.Erro) { Write-TT "A janela nao abriu ou fechou com erro: $($j.Erro)" erro; Write-TT 'Use o menu de texto.' aviso; Wait-TT }
}

function Start-TecnoTools {
  if (-not (Test-TTAdmin)) {
    Write-Host 'Abra o PowerShell como ADMINISTRADOR e rode o comando de novo.' -ForegroundColor Red
    return
  }
  Initialize-TTPasta
  $script:TT_PrecisaReiniciar = $false; $script:TT_Sair = $false
  $script:TT_BiosDell = $null; $script:TT_BiosLenovo = $null   # rodar de novo na mesma janela le a BIOS de novo
  try { $Host.UI.RawUI.WindowTitle = "TecnoTools $TT_Versao" } catch {}
  Clear-TTTela
  Write-TTSeg ''; Write-TTSeg '  Lendo o equipamento...' dim
  $script:TT_Maq = Get-TTMaquina
  Write-TT "=== Sessao iniciada: TecnoTools $TT_Versao ($env:USERNAME) em $($script:TT_Maq.Equipamento)" dim
  $m = [uint32]0
  $script:TT_ModoJanela = if ([TT.Con]::GetConsoleMode([TT.Con]::GetStdHandle(-10), [ref]$m)) { $m }
  try {
    Set-TTSelecao $false
    # Abre direto na janela. Sem tela (acesso remoto por SSH, servico) ou com TECNOTOOLS_TEXTO=1, comeca no menu de texto.
    $direto = $env:TECNOTOOLS_TEXTO -ne '1' -and [Environment]::UserInteractive
    do {
      $itens = Get-TTItensMenu
      if ($direto) { $op = 'J'; $direto = $false }
      else { Show-TTMenu $itens; $op = (Read-TT 'Opcao (J = abrir em janela)').Trim().ToUpper() }
      $it = $itens | Where-Object { $_.Tecla -eq $op } | Select-Object -First 1
      if ($it -and $it.Acao) {
        Write-TTSeg ''
        Invoke-TTOpcao $it
      }
    } while ($op -ne '0' -and -not $script:TT_Sair)
    Write-TT "=== Sessao encerrada. Log: $TT_Log" dim
    if ($script:TT_PrecisaReiniciar -and $script:TT_Sair) { Write-TT 'Reinicie o computador para concluir as mudancas.' aviso }   # a janela ja tem o botao de reiniciar
    elseif ($script:TT_PrecisaReiniciar -and (Read-TTSimNao 'Reiniciar agora para concluir as mudancas?' perigo 'O computador reinicia na hora: o que nao foi salvo se perde e o acesso remoto cai.')) { Reset-TTTela; Restart-Computer -Force; return }
  } finally {
    Set-TTSelecao $true
    Reset-TTTela
    Write-Host "TecnoTools encerrado. Log: $TT_Log"
  }
}

if (-not $env:TECNOTOOLS_SEM_MENU) { Start-TecnoTools }
