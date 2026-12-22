<#
.SYNOPSIS
    Remove completamente o Microsoft Office da máquina e limpa sobras de registro, pastas, Windows
    Installer, licenças, tarefas agendadas e restos de ativação não oficial (KMS/Ohook).

.DESCRIPTION
    Instrucoes: scripts/remover-office/LEIA-ME.md (TecnoTools). Tambem abre pela opcao O do menu do TecnoTools.
    Roda NA MÁQUINA DO CLIENTE, no Windows PowerShell 5.1 (já vem no Windows), como administrador.
    Não baixa nada: usa o desinstalador que o próprio Office deixa na máquina.

    Cobre (foco em 2016 em diante):
      - Click-to-Run 2016/2019/2021/2024/LTSC/Microsoft 365 (16.0), Visio/Project avulsos, pacotes de idioma
      - Click-to-Run 2013 (15.0)
      - Office MSI 2007/2010/2013/2016, inclusive Mondo 2016 (via "Office Setup Controller\setup.exe")
      - Office da Microsoft Store (pacote "Microsoft.Office.Desktop", inclusive o provisionado)
      - Windows Installer: produtos do Office (código terminado em 0000000FF1CE, compactado ...F01FEC),
        inclusive os componentes ocultos do Click-to-Run que fazem o instalador dizer "outro produto
        está instalado" sem nada em Aplicativos
      - Entradas de Aplicativos cujo desinstalador não existe mais
      - Chaves de produto e licenças do Office no licenciamento do Windows e no OSPP; KMS do Office
      - Licenças e identidade do Office em TODOS os perfis de usuário
      - Sobras de ativação não oficial: sppc.dll na pasta do Office (Ohook), tarefas "Activation-*",
        gancho KMS (IFEO SppExtComObj.exe)

    Os problemas que ele detecta têm código (P01, P02...) explicado no LEIA-ME.md, em "Problemas comuns".
    Nunca remove o Access Database Engine nem o Access Runtime (sistemas como ERPs usam).
    Teams e OneDrive ficam, a não ser que sejam marcados (-RemoverTeams / -RemoverOneDrive ou no menu).

.PARAMETER SomenteVerificar
    Não remove nada. Só mostra o que está instalado e o que sobrou. Usar antes e depois de reiniciar.

.PARAMETER SomenteOrfaos
    Não desinstala o Office que funciona. Limpa só registros órfãos (Windows Installer, Aplicativos,
    sobras do Click-to-Run sem produto). Para quando o instalador diz que "já tem Office" e não tem.

.PARAMETER PreservarConfigUsuario
    Não apaga HKCU\Software\Microsoft\Office\<versão> dos usuários (mantém perfil do Outlook,
    arquivos recentes etc.). Licença e identidade do Office são apagadas mesmo assim.

.PARAMETER RemoverTeams
    Remove também o Teams por completo: instalador de máquina (Machine-Wide Installer), Teams clássico de
    TODOS os perfis (inclusive de quem não está logado, senão ele volta no próximo logon), Teams novo
    (MSTeams, inclusive o provisionado) e o suplemento de reunião do Outlook. Sem esta opção, o Teams fica.

.PARAMETER RemoverOneDrive
    Remove também o aplicativo do OneDrive (máquina e todos os perfis) e impede que ele se reinstale para
    usuários novos. Os ARQUIVOS do OneDrive nunca são apagados. Sem esta opção, o OneDrive fica.

.PARAMETER ManterOffice
    Não mexe no Office: remove só o que foi marcado com -RemoverTeams e/ou -RemoverOneDrive.
    Para quando o problema é só no Teams ou só no OneDrive.

.PARAMETER Menu
    Abre o menu simples (usado pelo 0-Abrir.bat).

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File .\remover-office.ps1 -Menu

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File .\remover-office.ps1 -SomenteVerificar

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File .\remover-office.ps1 -SomenteOrfaos

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File .\remover-office.ps1 -RemoverTeams
#>
[CmdletBinding()]
param(
    [switch]$SomenteVerificar,
    [switch]$SomenteOrfaos,
    [switch]$PreservarConfigUsuario,
    [switch]$RemoverTeams,
    [switch]$RemoverOneDrive,
    [switch]$ManterOffice,
    [switch]$Menu,
    [switch]$ChamadoPeloMenu,
    # Onde ficam log e backup. O TecnoTools passa C:\ProgramData\TecnoTools\office (so administradores gravam).
    [string]$PastaBase = 'C:\Temp'
)

$ErrorActionPreference = 'Continue'
$VersaoScript  = '2026-12-22'
$CaminhoScript = $PSCommandPath

$OfficeAppId  = '0ff1ce15-a989-479d-af46-f275c6370663'
$WindowsAppId = '55c92734-d682-4d71-983e-d6ec3f16059f'
$VersoesReg   = '16.0', '15.0', '14.0', '12.0'

# SKU = 3º bloco do código de produto MSI do Office ({BRMMmmmm-SKU-IDIOMA-B000-0000000FF1CE}). Só para exibir.
$SkusOffice = @{
    '000F' = 'Mondo';                    '0011' = 'Professional Plus';       '0012' = 'Standard'
    '0015' = 'Access';                   '0016' = 'Excel';                   '0018' = 'PowerPoint'
    '0019' = 'Publisher';                '001A' = 'Outlook';                 '001B' = 'Word'
    '001C' = 'Access Runtime';           '0051' = 'Visio Professional';      '0053' = 'Visio Standard'
    '003A' = 'Project Standard';         '003B' = 'Project Professional';    '00D1' = 'Access Database Engine'
    '007E' = 'Componente do Click-to-Run'; '008C' = 'Componente do Click-to-Run'
    '008F' = 'Componente do Click-to-Run'; '00DD' = 'Componente do Click-to-Run'
}
$SkusComponenteC2R = '007E', '008C', '008F', '00DD'
$SkusProtegidos    = '00D1', '001C'
$NomesProtegidos   = 'Access database engine|Access Runtime|Mecanismo de Banco de Dados do Access|Runtime do Access'

# ==================================================================================================
# Funções puras (não mexem na máquina; testadas em testes/remover-office.Tests.ps1)
# ==================================================================================================

function Invoke-InverterTexto([string]$Texto) {
    if (-not $Texto) { return '' }
    return -join $Texto[($Texto.Length - 1)..0]
}

function ConvertTo-CodigoCompactado([string]$Codigo) {
    # {90160000-008C-0000-1000-0000000FF1CE} -> 00006109C80000000100000000F01FEC (formato das chaves do Windows Installer)
    if (-not $Codigo) { return $null }
    $g = $Codigo.Trim().Trim('{', '}').Replace('-', '').ToUpperInvariant()
    if ($g -notmatch '^[0-9A-F]{32}$') { return $null }
    $r = (Invoke-InverterTexto $g.Substring(0, 8)) + (Invoke-InverterTexto $g.Substring(8, 4)) + (Invoke-InverterTexto $g.Substring(12, 4))
    for ($i = 16; $i -lt 32; $i += 2) { $r += "$($g[$i + 1])$($g[$i])" }
    return $r
}

function ConvertFrom-CodigoCompactado([string]$Compactado) {
    if (-not $Compactado) { return $null }
    $p = $Compactado.Trim().ToUpperInvariant()
    if ($p -notmatch '^[0-9A-F]{32}$') { return $null }
    $resto = ''
    for ($i = 16; $i -lt 32; $i += 2) { $resto += "$($p[$i + 1])$($p[$i])" }
    return '{' + (Invoke-InverterTexto $p.Substring(0, 8)) + '-' + (Invoke-InverterTexto $p.Substring(8, 4)) + '-' +
           (Invoke-InverterTexto $p.Substring(12, 4)) + '-' + $resto.Substring(0, 4) + '-' + $resto.Substring(4) + '}'
}

function Get-InfoCodigoOffice([string]$Codigo, [string]$Nome) {
    # Só aceita códigos de produto do Office 2007 a 2016+: {BRMMmmmm-SKU-IDIOMA-B000-0000000FF1CE}
    if (-not $Codigo) { return $null }
    $c = $Codigo.Trim().ToUpperInvariant()
    if ($c -notmatch '^\{[0-9A-F]{2}([0-9A-F]{2})[0-9A-F]{4}-([0-9A-F]{4})-([0-9A-F]{4})-([0-9A-F])[0-9A-F]{3}-0000000FF1CE\}$') { return $null }
    $versao = [int]$Matches[1]
    if ($versao -lt 12 -or $versao -gt 16) { return $null }
    $sku = $Matches[2]
    $nomeVersao = switch ($versao) { 12 { '2007' } 14 { '2010' } 15 { '2013' } 16 { '2016+' } default { "$versao.0" } }
    $skuNome = if ($SkusOffice.ContainsKey($sku)) { $SkusOffice[$sku] } else { "SKU $sku" }
    [pscustomobject]@{
        Codigo        = $c
        Versao        = $versao
        VersaoNome    = $nomeVersao
        Sku           = $sku
        SkuNome       = $skuNome
        Idioma        = $Matches[3]
        Bits          = if ($Matches[4] -eq '1') { '64' } else { '32' }
        ComponenteC2R = $SkusComponenteC2R -contains $sku
        Protegido     = ($SkusProtegidos -contains $sku) -or ($Nome -and $Nome -match $NomesProtegidos)
    }
}

function Get-MotivoOrfao {
    # Decide se um produto do Windows Installer está órfão. Devolve $null (íntegro) ou o código + motivo.
    param(
        [bool]$EmProducts,      # registrado em Classes\Installer\Products (ou Installer\Products do usuário)
        [bool]$EmUserData,      # registrado em Installer\UserData\<SID>\Products
        [object]$PacoteExiste,  # $true/$false/$null: o .msi em cache (C:\Windows\Installer) existe
        [bool]$EmUninstall,     # tem entrada em Uninstall
        [bool]$ComponenteC2R,
        [bool]$C2RInstalado
    )
    if ($ComponenteC2R -and -not $C2RInstalado) {
        return [pscustomobject]@{ Codigo = 'P01'; Texto = 'componente oculto do Click-to-Run, mas o Click-to-Run nao esta instalado' }
    }
    if ($EmProducts -ne $EmUserData) {
        return [pscustomobject]@{ Codigo = 'P03'; Texto = 'registro pela metade no Windows Installer' }
    }
    if ($EmUserData -and $PacoteExiste -eq $false) {
        # Pode ser um Office que funciona (limpadores de disco apagam C:\Windows\Installer): na limpeza de órfãos só avisa
        return [pscustomobject]@{ Codigo = 'P03'; Texto = 'instalador em cache (.msi) apagado: o desinstalador nao funciona'; SoAviso = $true }
    }
    if ($EmUninstall -and -not $EmProducts -and -not $EmUserData) {
        return [pscustomobject]@{ Codigo = 'P04'; Texto = 'aparece em Aplicativos, mas nao esta registrado no Windows Installer' }
    }
    return $null
}

function Get-ExeDoDesinstalador([string]$Comando) {
    if (-not $Comando) { return $null }
    $c = [Environment]::ExpandEnvironmentVariables($Comando.Trim())
    if ($c -match '^"([^"]+)"') { return $Matches[1] }
    if ($c -match '^(.+?\.exe)(\s|$)') { return $Matches[1] }
    return $null
}

function Get-CodigoMsiDoComando([string]$Comando) {
    if (-not $Comando) { return $null }
    if ($Comando -match '(?i)msiexec(\.exe)?["\s].*?/[XI]\s*(\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\})') {
        return $Matches[2].ToUpperInvariant()
    }
    return $null
}

function ConvertTo-CaminhoReg([string]$Caminho) {
    # Caminho do PowerShell (HKLM:\..., Registry::HKEY_USERS\...) -> caminho do reg.exe (HKLM\..., HKU\...)
    if (-not $Caminho) { return $null }
    $c = $Caminho -replace '^Microsoft\.PowerShell\.Core\\Registry::', '' -replace '^Registry::', ''
    $c = $c -replace '^HKLM:\\?', 'HKLM\' -replace '^HKCU:\\?', 'HKCU\'
    $c = $c -replace '^HKEY_LOCAL_MACHINE(\\|$)', 'HKLM$1' -replace '^HKEY_USERS(\\|$)', 'HKU$1' `
            -replace '^HKEY_CURRENT_USER(\\|$)', 'HKCU$1' -replace '^HKEY_CLASSES_ROOT(\\|$)', 'HKCR$1'
    if ($c -match '^(HKLM|HKU|HKCU|HKCR)(\\|$)') { return $c.TrimEnd('\') }
    return $null
}

function Format-ValorReg([string]$Nome, [object]$Valor, [string]$Tipo) {
    # Uma linha de arquivo .reg (para o backup dos valores apagados do Windows Installer)
    $esc = { param($s) ([string]$s).Replace('\', '\\').Replace('"', '\"') }
    $hex = { param([byte[]]$b) ($b | ForEach-Object { '{0:x2}' -f $_ }) -join ',' }
    $n = if ($Nome -eq '') { '@' } else { '"' + (& $esc $Nome) + '"' }
    switch ($Tipo) {
        'String'       { return "$n=`"$(& $esc $Valor)`"" }
        'DWord'        { return "$n=dword:" + ('{0:x8}' -f [BitConverter]::ToUInt32([BitConverter]::GetBytes([int32]$Valor), 0)) }
        'QWord'        { return "$n=hex(b):" + (& $hex ([BitConverter]::GetBytes([int64]$Valor))) }
        'ExpandString' { return "$n=hex(2):" + (& $hex ([Text.Encoding]::Unicode.GetBytes([string]$Valor + [char]0))) }
        'MultiString'  { return "$n=hex(7):" + (& $hex ([Text.Encoding]::Unicode.GetBytes(((@($Valor) -join [char]0) + [char]0 + [char]0)))) }
        'Binary'       { return "$n=hex:" + (& $hex ([byte[]]$Valor)) }
        default        { return "; valor $Nome do tipo $Tipo nao exportado" }
    }
}

# Reiniciar só quando faz diferença. Na fila do próximo boot é comum haver fontes, temporários e drivers: não atrapalham.
# Arquivo do Office na fila atrapalha: o Windows o apagaria no boot, mesmo que já fosse o do Office novo.
function Get-MotivoReinicio([string[]]$NaFila, [bool]$Atualizacao, [bool]$ServicoPreso) {
    if ($Atualizacao) { 'ha atualizacao do Windows esperando o reinicio' }
    if ($NaFila | Where-Object { $_ -match '\\Microsoft Office( \d+)?\\|\\Microsoft Shared\\(ClickToRun|OFFICE\d+)\\' -and $_ -notmatch '\\ClickToRun\\Updates(\\|$)' }) { 'arquivos do Office em uso so saem no reinicio' }
    if ($ServicoPreso) { 'o servico do Office so sai no reinicio' }
}

function Test-PodeRemoverProdutoInstaller([object]$Produto, [int[]]$VersoesProtegidas) {
    # Nunca o protegido. Na mesma versão de um protegido (ex.: ACE 2016), só os produtos conhecidos do Office,
    # porque os "filhos" ocultos do protegido (MUI, revisores) têm SKU desconhecido e ele quebra sem eles.
    if (-not $Produto -or $Produto.Protegido) { return $false }
    if ($VersoesProtegidas -contains $Produto.Versao) { return $SkusOffice.ContainsKey($Produto.Sku) }
    return $true
}

function Get-ClasseAppExtra([string]$Nome) {
    # Teams/OneDrive em "Programas e Recursos". Ficam fora da remoção do Office, a não ser que sejam marcados.
    if (-not $Nome) { return $null }
    if ($Nome -match 'Teams Machine-Wide Installer') { return 'TeamsMaquina' }
    if ($Nome -match 'Teams Meeting Add-in') { return 'TeamsSuplemento' }
    if ($Nome -match '^Microsoft Teams( classic| \(work or school\)| \(trabalho ou escola\))?$') { return 'TeamsClassico' }
    if ($Nome -match '^Microsoft OneDrive$') { return 'OneDrive' }
    return $null
}

function Test-ChaveComValores([string]$Caminho) {
    # A chave do registro, ou alguma subchave dela, tem pelo menos um valor
    $raiz = Get-Item -LiteralPath $Caminho -ErrorAction SilentlyContinue
    if (-not $raiz) { return $false }
    foreach ($k in @($raiz) + @(Get-ChildItem -LiteralPath $Caminho -Recurse -ErrorAction SilentlyContinue)) {
        if ($k.ValueCount) { return $true }
    }
    return $false
}

function Get-ProgramasRegistro([string[]]$Raizes = @('HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall',
                                                     'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall')) {
    # Programas de "Programas e Recursos", valor por valor. No Windows PowerShell 5.1, um único valor gravado errado por um
    # instalador faz o Get-ItemProperty abortar a lista inteira (e o script junto), mesmo com SilentlyContinue.
    foreach ($k in @(Get-ChildItem -LiteralPath $Raizes -ErrorAction SilentlyContinue)) {
        $p = [ordered]@{ PSPath = $k.PSPath; PSChildName = $k.PSChildName }
        foreach ($n in 'DisplayName', 'SystemComponent', 'UninstallString') { $p[$n] = $k.GetValue($n) }
        [pscustomobject]$p
    }
}

function Get-ArgsRemocao([bool]$Office, [bool]$Teams, [bool]$OneDrive) {
    # Parâmetros que o menu passa para a remoção, conforme o que foi marcado
    $a = @()
    if (-not $Office) { $a += '-ManterOffice' }
    if ($Teams) { $a += '-RemoverTeams' }
    if ($OneDrive) { $a += '-RemoverOneDrive' }
    return ,$a
}

function Format-LinhaMarcacao([string]$Tecla, [string]$Nome, [bool]$Remover) {
    # Linha do menu de marcação: "[T] Teams ......... MANTER"
    $estado = if ($Remover) { 'REMOVER' } else { 'MANTER' }
    return ('[{0}] {1} {2} {3}' -f $Tecla, $Nome, ('.' * [math]::Max(3, 14 - $Nome.Length)), $estado)
}

function Test-PastaNoOneDrive([string]$Caminho) {
    # Área de Trabalho/Documentos movidos para dentro do OneDrive (backup de pastas do OneDrive)
    return [bool]($Caminho -match '\\OneDrive( - [^\\]+)?(\\|$)')
}

# Para os testes carregarem só as funções acima, sem executar nada
if ($env:OFFICE_REMOVER_SO_FUNCOES -eq '1') { return }

if ($SomenteVerificar -and $SomenteOrfaos) {
    Write-Host 'Use -SomenteVerificar OU -SomenteOrfaos, nao os dois juntos.' -ForegroundColor Red
    exit 1
}
if ($SomenteOrfaos -and ($RemoverTeams -or $RemoverOneDrive)) {
    Write-Host '-RemoverTeams/-RemoverOneDrive valem para a remocao completa (ou -SomenteVerificar), nao para -SomenteOrfaos.' -ForegroundColor Red
    exit 1
}
if ($ManterOffice -and ($SomenteVerificar -or $SomenteOrfaos -or -not ($RemoverTeams -or $RemoverOneDrive))) {
    Write-Host '-ManterOffice serve para remover so o Teams e/ou o OneDrive: use junto com -RemoverTeams ou -RemoverOneDrive.' -ForegroundColor Red
    exit 1
}

# ==================================================================================================
# 64 bits e administrador
# ==================================================================================================
$de32bits = [Environment]::Is64BitOperatingSystem -and -not [Environment]::Is64BitProcess
if ($de32bits -or $PSVersionTable.PSEdition -eq 'Core') {
    # Chamado por um programa de 32 bits: relança no PowerShell de 64 bits para enxergar o registro certo.
    # Aberto no PowerShell 7: relança no Windows PowerShell (o menu chama powershell.exe e o módulo Dism trava no 7).
    $ps64 = "$env:SystemRoot\$(if ($de32bits) { 'sysnative' } else { 'System32' })\WindowsPowerShell\v1.0\powershell.exe"
    $argsRelanca = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $CaminhoScript)
    foreach ($k in $PSBoundParameters.Keys) {
        $argsRelanca += "-$k"
        if ($PSBoundParameters[$k] -isnot [switch]) { $argsRelanca += [string]$PSBoundParameters[$k] }
    }
    & $ps64 @argsRelanca
    exit $LASTEXITCODE
}

$principal = New-Object Security.Principal.WindowsPrincipal([Security.Principal.WindowsIdentity]::GetCurrent())
if (-not $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
    Write-Host "Execute este script como ADMINISTRADOR (ou use os arquivos .bat, que pedem a permissao sozinhos)." -ForegroundColor Red
    Read-Host "Pressione Enter para sair"
    exit 1
}

# Um clique na janela entra em "Selecionar" e congela a remoção no meio: a seleção com o mouse fica desligada nesta janela.
if (-not ('TT.Janela' -as [type])) {
    Add-Type -Namespace TT -Name Janela -MemberDefinition @"
[DllImport("kernel32.dll")] public static extern IntPtr GetStdHandle(int n);
[DllImport("kernel32.dll")] public static extern bool GetConsoleMode(IntPtr h, out uint m);
[DllImport("kernel32.dll")] public static extern bool SetConsoleMode(IntPtr h, uint m);
"@
}
$modoJanela = [uint32]0
if ([TT.Janela]::GetConsoleMode([TT.Janela]::GetStdHandle(-10), [ref]$modoJanela)) {
    [void][TT.Janela]::SetConsoleMode([TT.Janela]::GetStdHandle(-10), [uint32](($modoJanela -bor 0xC0) -bxor 0x40))   # 0x40 = seleção; 0x80 tem de ir junto
}

# ==================================================================================================
# Menu (0-Abrir.bat)
# ==================================================================================================
function Read-Tecla {
    try { return [string]$Host.UI.RawUI.ReadKey('NoEcho,IncludeKeyDown').Character }
    catch { return ([string](Read-Host)).Trim() }
}

function Show-MenuMarcacao {
    # Marca o que sai: Office, Teams, OneDrive. Devolve os parâmetros da remoção, ou $null se a pessoa voltou.
    $office = $true; $teams = $false; $oneDrive = $false; $aviso = ''
    while ($true) {
        Clear-Host
        $linha = '      ' + ('_' * 64)
        Write-Host ''
        Write-Host $linha
        Write-Host ''
        Write-Host '          Remover Office, Teams e OneDrive' -ForegroundColor Cyan
        Write-Host '          O que deve sair? (aperte a letra para marcar/desmarcar)'
        Write-Host $linha
        Write-Host ''
        Write-Host ('             ' + (Format-LinhaMarcacao 'X' 'Office' $office)) -ForegroundColor $(if ($office) { 'Yellow' } else { 'Gray' })
        Write-Host ('             ' + (Format-LinhaMarcacao 'T' 'Teams' $teams)) -ForegroundColor $(if ($teams) { 'Yellow' } else { 'Gray' })
        Write-Host ('             ' + (Format-LinhaMarcacao 'O' 'OneDrive' $oneDrive)) -ForegroundColor $(if ($oneDrive) { 'Yellow' } else { 'Gray' })
        Write-Host ''
        Write-Host '             MANTER = continua instalado e funcionando.'
        Write-Host '             REMOVER = sai por completo, de todos os usuarios.'
        Write-Host '             Os ARQUIVOS do OneDrive nunca sao apagados.'
        Write-Host '             __________________________________________________'
        Write-Host ''
        Write-Host '             [C] Ver o plano (nada sai antes de digitar SIM)'
        Write-Host '             [0] Voltar ao menu'
        Write-Host $linha
        Write-Host ''
        if ($aviso) { Write-Host "          $aviso" -ForegroundColor Red; $aviso = '' }
        Write-Host '          Escolha [X,T,O,C,0]: ' -NoNewline -ForegroundColor Green
        $op = Read-Tecla
        Write-Host $op
        if ($op -match '^[xX]$') { $office = -not $office }
        elseif ($op -match '^[tT]$') { $teams = -not $teams }
        elseif ($op -match '^[oO]$') { $oneDrive = -not $oneDrive }
        elseif ($op -match '^[cC]$') {
            if (-not ($office -or $teams -or $oneDrive)) { $aviso = 'Nada marcado para remover.'; continue }
            return ,(Get-ArgsRemocao $office $teams $oneDrive)   # vírgula: lista vazia não vira $null
        }
        elseif ($op -eq '0') { return $null }
    }
}

function Show-MenuPrincipal {
    $ps = Join-Path $PSHOME 'powershell.exe'
    while ($true) {
        Clear-Host
        $linha = '      ' + ('_' * 64)
        Write-Host ''
        Write-Host $linha
        Write-Host ''
        Write-Host "          Remover o Office por completo      versao $VersaoScript" -ForegroundColor Cyan
        Write-Host "          Computador: $env:COMPUTERNAME"
        Write-Host $linha
        Write-Host ''
        Write-Host '             [1] Verificar (nao muda nada)'
        Write-Host '             [2] Remover o Office por completo'
        Write-Host '                 (ou so o Teams / OneDrive: escolha o que sai)'
        Write-Host '             [3] Limpar so registros orfaos'
        Write-Host '                 (instalador diz que ja tem Office, mas nao tem)'
        Write-Host '             __________________________________________________'
        Write-Host ''
        Write-Host '             [4] Abrir a pasta do ultimo log'
        Write-Host '             [5] Reiniciar o computador'
        Write-Host '             [0] Sair'
        Write-Host $linha
        Write-Host ''
        Write-Host '          Escolha uma opcao [1,2,3,4,5,0]: ' -NoNewline -ForegroundColor Green
        $op = Read-Tecla
        Write-Host $op

        $extra = $null
        if ($op -eq '1') { $extra = @('-SomenteVerificar') }
        elseif ($op -eq '2') {
            $extra = Show-MenuMarcacao
            if ($null -eq $extra) { continue }
        }
        elseif ($op -eq '3') { $extra = @('-SomenteOrfaos') }
        elseif ($op -eq '4') {
            $ultima = Get-ChildItem -Path $PastaBase -Directory -Filter '*-Office-*' -ErrorAction SilentlyContinue |
                      Sort-Object LastWriteTime -Descending | Select-Object -First 1
            if ($ultima) { Start-Process explorer.exe -ArgumentList "`"$($ultima.FullName)`"" }
            else { Write-Host "          Nenhum log encontrado em $PastaBase." -ForegroundColor Yellow; Start-Sleep -Seconds 2 }
            continue
        }
        elseif ($op -eq '5') {
            Write-Host '          Salve tudo antes. Digite S para reiniciar agora: ' -NoNewline -ForegroundColor Yellow
            if ((Read-Tecla) -match '^[sS]$') { Restart-Computer -Force; return }
            continue
        }
        elseif ($op -eq '0') { return }
        else { continue }

        & $ps -NoProfile -ExecutionPolicy Bypass -File $CaminhoScript @extra -ChamadoPeloMenu -PastaBase $PastaBase
        Write-Host ''
        Write-Host '  Pressione qualquer tecla para voltar ao menu...' -ForegroundColor Green
        Read-Tecla | Out-Null
    }
}

if ($Menu) {
    Show-MenuPrincipal
    exit 0
}

# ==================================================================================================
# Preparação
# ==================================================================================================
$Stamp = Get-Date -Format 'yyyyMMdd-HHmm'
$Modo  = if ($SomenteVerificar) { 'Verificacao' } elseif ($SomenteOrfaos) { 'Orfaos' } else { 'Backup' }
$NomeModo = if ($SomenteVerificar) { 'SOMENTE VERIFICAR' } elseif ($SomenteOrfaos) { 'LIMPAR REGISTROS ORFAOS' } else { 'REMOVER' }
$PastaTrabalho = Join-Path $PastaBase "$Modo-Office-$Stamp"
$PastaRegistro = Join-Path $PastaTrabalho 'Registro'
New-Item -Path $PastaTrabalho -ItemType Directory -Force | Out-Null
try { Start-Transcript -Path (Join-Path $PastaTrabalho 'log.txt') -ErrorAction Stop | Out-Null } catch { }

Write-Host "remover-office.ps1 (versao $VersaoScript) - modo: $NomeModo" -ForegroundColor Cyan
Write-Host "Computador: $env:COMPUTERNAME"

$script:Pendencias = 0
$script:ContBackup = 0
$HivesCarregadas = New-Object System.Collections.Generic.List[string]

# ==================================================================================================
# Funções que olham ou mexem na máquina
# ==================================================================================================
$script:PedeReinicio = @()   # motivos que aparecem durante a remoção
function Get-ReinicioPendente {
    $fila = (Get-ItemProperty 'HKLM:\SYSTEM\CurrentControlSet\Control\Session Manager' -ErrorAction SilentlyContinue).PendingFileRenameOperations
    $preso = 'ClickToRunSvc', 'OfficeSvc' | Where-Object { (Get-ItemProperty "HKLM:\SYSTEM\CurrentControlSet\Services\$_" -ErrorAction SilentlyContinue).DeleteFlag }
    @(Get-MotivoReinicio $fila (Test-Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending') ([bool]$preso)) + $script:PedeReinicio | Select-Object -Unique
}
function Write-Etapa([string]$Texto) {
    Write-Host ""
    Write-Host "==== $Texto ====" -ForegroundColor Cyan
}

function Write-Achado([string]$Codigo, [string]$Texto, [string]$Cor = 'Yellow') {
    Write-Host "  [$Codigo] $Texto" -ForegroundColor $Cor
}

function Backup-ChaveRegistro([string]$Caminho) {
    $reg = ConvertTo-CaminhoReg $Caminho
    if (-not $reg) { return }
    if (-not (Test-Path -LiteralPath $PastaRegistro)) { New-Item $PastaRegistro -ItemType Directory -Force | Out-Null }
    $script:ContBackup++
    $folha = ($reg -split '\\')[-1] -replace '[^\w\.\-{}]', '_'
    $arq = Join-Path $PastaRegistro ('{0:D3}-{1}.reg' -f $script:ContBackup, $folha)
    & reg.exe export $reg $arq /y 2>&1 | Out-Null
}

function Remove-PastaSemSeguirAtalho([string]$Caminho) {
    # No Windows PowerShell 5.1, Remove-Item -Recurse pode entrar numa juncao e apagar o DESTINO dela.
    # Como as pastas do Office ficam tambem no perfil do usuario (que ele mesmo controla), um usuario comum
    # poderia apontar uma juncao para C:\Windows e fazer o administrador apagar. Aqui a juncao e o atalho
    # sao apagados como link (o destino fica intacto) e o resto e percorrido a mao.
    $i = Get-Item -LiteralPath $Caminho -Force -ErrorAction Stop
    if ($i.Attributes -band [IO.FileAttributes]::ReparsePoint) {
        if ($i.PSIsContainer) { [IO.Directory]::Delete($i.FullName, $false) } else { [IO.File]::Delete($i.FullName) }
        return
    }
    if (-not $i.PSIsContainer) { Remove-Item -LiteralPath $i.FullName -Force -ErrorAction Stop; return }
    foreach ($f in @(Get-ChildItem -LiteralPath $i.FullName -Force -ErrorAction Stop)) { Remove-PastaSemSeguirAtalho $f.FullName }
    $i.Attributes = 'Directory'   # tira somente leitura/oculto, senao o Delete falha
    [IO.Directory]::Delete($i.FullName, $false)
}

function Remover-Caminho([string]$Caminho, [switch]$Backup) {
    # Pasta, arquivo ou chave do registro. Na verificação só mostra; na remoção apaga (com backup .reg se pedido).
    if (-not $Caminho -or $Caminho -match '^\\' -or -not (Test-Path -LiteralPath $Caminho)) { return }
    if ($SomenteVerificar) {
        Write-Host "  [EXISTE]   $Caminho" -ForegroundColor Yellow
        $script:Pendencias++
        return
    }
    if ($Backup) { Backup-ChaveRegistro $Caminho }
    try {
        if ((Get-Item -LiteralPath $Caminho -Force -ErrorAction Stop).PSProvider.Name -eq 'FileSystem') { Remove-PastaSemSeguirAtalho $Caminho }
        else { Remove-Item -LiteralPath $Caminho -Recurse -Force -ErrorAction Stop }
        Write-Host "  [REMOVIDO] $Caminho" -ForegroundColor Green
    } catch {
        Write-Host "  [FALHA]    $Caminho - $($_.Exception.Message)" -ForegroundColor Red
        $script:Pendencias++
    }
}

function Remover-Valor([string]$Chave, [string]$Nome) {
    $item = Get-ItemProperty -LiteralPath $Chave -Name $Nome -ErrorAction SilentlyContinue
    if (-not $item) { return }
    if ($SomenteVerificar) {
        Write-Host "  [EXISTE]   $Chave -> $Nome" -ForegroundColor Yellow
        $script:Pendencias++
        return
    }
    Backup-ChaveRegistro $Chave
    try {
        Remove-ItemProperty -LiteralPath $Chave -Name $Nome -Force -ErrorAction Stop
        Write-Host "  [REMOVIDO] $Chave -> $Nome" -ForegroundColor Green
    } catch {
        Write-Host "  [FALHA]    $Chave -> $Nome - $($_.Exception.Message)" -ForegroundColor Red
        $script:Pendencias++
    }
}

function Get-EntradasOffice {
    # Entradas visíveis em "Programas e Recursos" que pertencem ao Office
    # Access Runtime / Access Database Engine ficam de fora: sistemas (ERP) usam e eles nunca são desinstalados
    Get-ProgramasRegistro | Where-Object {
        $_.SystemComponent -ne 1 -and $_.DisplayName -notmatch $NomesProtegidos -and $_.PSChildName -notmatch '^Office1[2-6]\.ACCESSRT$' -and (
            $_.UninstallString -match 'OfficeClickToRun\.exe' -or
            $_.UninstallString -match 'Office Setup Controller\\setup\.exe' -or
            $_.DisplayName -match '^Microsoft (Office|365)'
        )
    }
}

function Get-ProdutosC2R {
    $ids = @()
    foreach ($k in 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration',
                   'HKLM:\SOFTWARE\Microsoft\Office\15.0\ClickToRun\Configuration') {
        $cfg = Get-ItemProperty $k -ErrorAction SilentlyContinue
        if ($cfg -and $cfg.ProductReleaseIds) { $ids += $cfg.ProductReleaseIds }
    }
    if ($ids) { return ($ids -join ', ') }
    return $null
}

function Fechar-AppsOffice([switch]$IncluirServico) {
    $nomes = 'WINWORD','EXCEL','POWERPNT','OUTLOOK','ONENOTE','ONENOTEM','MSACCESS','MSPUB',
             'VISIO','WINPROJ','LYNC','GROOVE','OfficeC2RClient','AppVShNotify','msoia',
             'SDXHelper','MSOSYNC','officesvcmgr','msoadfsb','MSOUC','integrator','setup','SETLANG','GRAPH',
             'ms-teams','Teams','olk','ucmapi'   # P18: Teams e Outlook novo abertos travam a desinstalação
    if ($IncluirServico) { $nomes += 'OfficeClickToRun', 'OfficeClickToRun15' }
    foreach ($n in $nomes) {
        Get-Process -Name $n -ErrorAction SilentlyContinue | Where-Object {
            # "setup" só se for o setup do Office
            $n -ne 'setup' -or ($_.Path -match 'Office Setup Controller')
        } | ForEach-Object {
            try { $_ | Stop-Process -Force -ErrorAction Stop; Write-Host "  Fechado: $($_.ProcessName)" } catch { }
        }
    }
}

function Get-ChavesOffice {
    # Chaves do Office no licenciamento do Windows (2013+) e no OSPP (2010/2013 em Windows antigo)
    $lista = @()
    $lista += Get-CimInstance SoftwareLicensingProduct -Filter "ApplicationID='$OfficeAppId' AND PartialProductKey IS NOT NULL" -ErrorAction SilentlyContinue
    $lista += Get-CimInstance OfficeSoftwareProtectionProduct -Filter "PartialProductKey IS NOT NULL" -ErrorAction SilentlyContinue
    return @($lista | Where-Object { $_ })
}

function Get-SkusOfficeSpp {
    # Licencas do Office instaladas no licenciamento do Windows, com ou sem chave. Tirar a chave nao tira a licenca.
    @(Get-CimInstance SoftwareLicensingProduct -Filter "ApplicationID='$OfficeAppId'" -Property ID, Name -ErrorAction SilentlyContinue)
}

function Remove-LicencasOfficeSpp {
    # Desinstala os arquivos de licenca do Office do licenciamento do Windows (so os do ID de aplicativo do Office).
    # Sem isso, "Mondo", "LTSC" ou "2021" continuam aparecendo depois da troca (P11, P25).
    if (-not ('TT.Spp' -as [type])) {
        Add-Type -Namespace TT -Name Spp -MemberDefinition @'
[DllImport("sppc.dll")] public static extern int SLOpen(out IntPtr h);
[DllImport("sppc.dll")] public static extern int SLClose(IntPtr h);
[DllImport("sppc.dll")] static extern int SLGetSLIDList(IntPtr h, int tipoBusca, ref Guid busca, int tipoRetorno, out uint n, out IntPtr ids);
[DllImport("sppc.dll")] public static extern int SLUninstallLicense(IntPtr h, ref Guid arquivo);
[DllImport("kernel32.dll")] static extern IntPtr LocalFree(IntPtr p);
// Tipos de ID do SLGetSLIDList: 0 = aplicativo, 2 = arquivo de licenca, 3 = licenca. Aplicativo -> arquivo direto da "nao suportado".
public static Guid[] Lista(IntPtr h, int tipoBusca, Guid busca, int tipoRetorno) {
    uint n; IntPtr p;
    if (SLGetSLIDList(h, tipoBusca, ref busca, tipoRetorno, out n, out p) != 0 || p == IntPtr.Zero) { return new Guid[0]; }
    Guid[] r = new Guid[n]; byte[] b = new byte[16];
    for (int i = 0; i < n; i++) { Marshal.Copy(new IntPtr(p.ToInt64() + i * 16), b, 0, 16); r[i] = new Guid(b); }
    LocalFree(p);
    return r;
}
'@
    }
    $h = [IntPtr]::Zero
    if ([TT.Spp]::SLOpen([ref]$h) -ne 0) { Write-Host "  [FALHA]    Licenciamento do Windows nao respondeu (servico sppsvc)." -ForegroundColor Red; $script:Pendencias++; return }
    try {
        $arquivos = @(foreach ($lic in [TT.Spp]::Lista($h, 0, [Guid]$OfficeAppId, 3)) { [TT.Spp]::Lista($h, 3, $lic, 2) }) | Select-Object -Unique
        $ok = 0; $falha = 0
        foreach ($a in $arquivos) { $g = [Guid]$a; if ([TT.Spp]::SLUninstallLicense($h, [ref]$g) -eq 0) { $ok++ } else { $falha++ } }
    } finally { [void][TT.Spp]::SLClose($h) }
    $resto = @(Get-SkusOfficeSpp).Count
    if ($ok) { Write-Host "  [REMOVIDO] $ok arquivo(s) de licenca do Office no licenciamento do Windows" -ForegroundColor Green }
    if ($falha -or $resto) { Write-Host "  [FALHA]    Licencas do Office que ficaram no licenciamento do Windows: $resto ($falha erro(s))" -ForegroundColor Red; $script:Pendencias++ }
}

function Test-ProdutoRegistrado([string]$Codigo) {
    $c = ConvertTo-CodigoCompactado $Codigo
    if (-not $c) { return $true }   # código estranho: na dúvida, não chama de órfão
    if (Test-Path -LiteralPath "HKLM:\SOFTWARE\Classes\Installer\Products\$c") { return $true }
    foreach ($sid in @(Get-ChildItem -LiteralPath 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Installer\UserData' -ErrorAction SilentlyContinue)) {
        if (Test-Path -LiteralPath "$($sid.PSPath)\Products\$c") { return $true }
    }
    return $false
}

function Get-ProdutosInstallerOffice {
    # Junta os produtos do Office registrados no Windows Installer (inclusive ocultos), de 4 lugares
    $mapa = @{}
    $obter = {
        param([string]$Codigo, [string]$Nome)
        if (-not $Codigo) { return $null }
        $chave = $Codigo.ToUpperInvariant()
        if (-not $mapa.ContainsKey($chave)) {
            $info = Get-InfoCodigoOffice -Codigo $chave -Nome $Nome
            if (-not $info) { return $null }
            $mapa[$chave] = [pscustomobject]@{
                Codigo = $chave; Compactado = (ConvertTo-CodigoCompactado $chave); Nome = $Nome
                Versao = $info.Versao; VersaoNome = $info.VersaoNome; Sku = $info.Sku; SkuNome = $info.SkuNome
                Bits = $info.Bits; ComponenteC2R = $info.ComponenteC2R; Protegido = $false
                EmProducts = $false; EmUserData = $false; EmUninstall = $false
                LocalPackage = $null; PacoteExiste = $null; Motivo = $null
                Chaves = New-Object System.Collections.Generic.List[string]
            }
        }
        $p = $mapa[$chave]
        if (-not $p.Nome -and $Nome) { $p.Nome = $Nome }
        return $p
    }

    # 1. Classes\Installer\Products (máquina) e Software\Microsoft\Installer\Products (cada usuário)
    $fontes = @('HKLM:\SOFTWARE\Classes\Installer\Products')
    foreach ($u in $PerfisInfo) { if ($u.Raiz) { $fontes += "$($u.Raiz)\Software\Microsoft\Installer\Products" } }
    foreach ($f in $fontes) {
        foreach ($k in @(Get-ChildItem -LiteralPath $f -ErrorAction SilentlyContinue)) {
            $nome = (Get-ItemProperty -LiteralPath $k.PSPath -ErrorAction SilentlyContinue).ProductName
            $p = & $obter (ConvertFrom-CodigoCompactado $k.PSChildName) $nome
            if (-not $p) { continue }
            $p.EmProducts = $true
            $p.Chaves.Add($k.PSPath)
            $feat = ($f -replace '\\Products$', '\Features') + '\' + $k.PSChildName
            if (Test-Path -LiteralPath $feat) { $p.Chaves.Add($feat) }
        }
    }

    # 2. Installer\UserData\<SID>\Products (aqui fica o caminho do .msi em cache)
    foreach ($sid in @(Get-ChildItem -LiteralPath 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Installer\UserData' -ErrorAction SilentlyContinue)) {
        foreach ($k in @(Get-ChildItem -LiteralPath "$($sid.PSPath)\Products" -ErrorAction SilentlyContinue)) {
            $ip = Get-ItemProperty -LiteralPath "$($k.PSPath)\InstallProperties" -ErrorAction SilentlyContinue
            $p = & $obter (ConvertFrom-CodigoCompactado $k.PSChildName) $ip.DisplayName
            if (-not $p) { continue }
            $p.EmUserData = $true
            if ($ip.LocalPackage) { $p.LocalPackage = $ip.LocalPackage }
            $p.Chaves.Add($k.PSPath)
        }
    }

    # 3. Uninstall (64 e 32 bits, inclusive ocultos com SystemComponent=1)
    foreach ($raiz in 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall',
                      'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall') {
        foreach ($k in @(Get-ChildItem -LiteralPath $raiz -ErrorAction SilentlyContinue | Where-Object { $_.PSChildName -match '0000000FF1CE\}$' })) {
            $nome = (Get-ItemProperty -LiteralPath $k.PSPath -ErrorAction SilentlyContinue).DisplayName
            $p = & $obter $k.PSChildName $nome
            if (-not $p) { continue }
            $p.EmUninstall = $true
            $p.Chaves.Add($k.PSPath)
        }
    }

    $c2r = [bool](Get-ProdutosC2R)
    foreach ($p in $mapa.Values) {
        $p.Protegido = (Get-InfoCodigoOffice -Codigo $p.Codigo -Nome $p.Nome).Protegido
        if ($p.LocalPackage) { $p.PacoteExiste = Test-Path -LiteralPath $p.LocalPackage }
        elseif ($p.EmUserData) { $p.PacoteExiste = $false }
        $p.Motivo = Get-MotivoOrfao -EmProducts $p.EmProducts -EmUserData $p.EmUserData -PacoteExiste $p.PacoteExiste `
                                    -EmUninstall $p.EmUninstall -ComponenteC2R $p.ComponenteC2R -C2RInstalado $c2r
        if (-not $p.Nome) { $p.Nome = "($($p.SkuNome))" }
    }
    return @($mapa.Values | Sort-Object Versao, Nome)
}

function Show-ProdutosInstaller([object[]]$Produtos) {
    Write-Host "  Windows Installer (produtos do Office registrados, inclusive ocultos):"
    if (-not $Produtos) { Write-Host "    nenhum"; return }
    foreach ($p in $Produtos) {
        if ($p.Protegido) {
            Write-Host "    [PROTEGIDO] $($p.VersaoNome) $($p.Bits) bits  $($p.Nome)  (nao sera removido: sistemas usam)" -ForegroundColor Cyan
        } elseif ($p.Motivo) {
            Write-Host "    [ORFAO]     $($p.VersaoNome) $($p.Bits) bits  $($p.Nome)  $($p.Codigo)" -ForegroundColor Yellow
            Write-Host "                [$($p.Motivo.Codigo)] $($p.Motivo.Texto)" -ForegroundColor Yellow
        } else {
            Write-Host "    [OK]        $($p.VersaoNome) $($p.Bits) bits  $($p.Nome)  $($p.Codigo)"
        }
    }
}

function Remove-ValoresInstaller([string[]]$Compactados) {
    # Apaga as referências soltas aos produtos (UpgradeCodes e Components), com backup .reg de cada valor
    if ($SomenteVerificar) { return }
    $alvo = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    foreach ($c in $Compactados) { if ($c) { [void]$alvo.Add($c) } }
    if ($alvo.Count -eq 0) { return }
    Write-Host '  Procurando referencias soltas no Windows Installer (pode levar ate um minuto)...'

    $hklm = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::LocalMachine, [Microsoft.Win32.RegistryView]::Registry64)
    $hku  = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::Users, [Microsoft.Win32.RegistryView]::Registry64)
    $locais = New-Object System.Collections.Generic.List[object]
    $locais.Add([pscustomobject]@{ Base = $hklm; Raiz = 'HKEY_LOCAL_MACHINE'; Sub = 'SOFTWARE\Classes\Installer\UpgradeCodes' })
    $locais.Add([pscustomobject]@{ Base = $hklm; Raiz = 'HKEY_LOCAL_MACHINE'; Sub = 'SOFTWARE\Microsoft\Windows\CurrentVersion\Installer\UpgradeCodes' })
    $ud = $hklm.OpenSubKey('SOFTWARE\Microsoft\Windows\CurrentVersion\Installer\UserData')
    if ($ud) {
        foreach ($sid in $ud.GetSubKeyNames()) {
            $locais.Add([pscustomobject]@{ Base = $hklm; Raiz = 'HKEY_LOCAL_MACHINE'; Sub = "SOFTWARE\Microsoft\Windows\CurrentVersion\Installer\UserData\$sid\Components" })
        }
        $ud.Close()
    }
    foreach ($u in $PerfisInfo) {
        if ($u.Raiz) {
            $hive = $u.Raiz -replace '^Registry::HKEY_USERS\\', ''
            $locais.Add([pscustomobject]@{ Base = $hku; Raiz = 'HKEY_USERS'; Sub = "$hive\Software\Microsoft\Installer\UpgradeCodes" })
        }
    }

    if (-not (Test-Path -LiteralPath $PastaRegistro)) { New-Item $PastaRegistro -ItemType Directory -Force | Out-Null }
    $arq = Join-Path $PastaRegistro 'Installer-valores-removidos.reg'
    [IO.File]::WriteAllText($arq, "Windows Registry Editor Version 5.00`r`n", [Text.Encoding]::Unicode)
    $removidos = 0

    foreach ($l in $locais) {
        $pai = $l.Base.OpenSubKey($l.Sub)
        if (-not $pai) { continue }
        foreach ($nomeFilho in $pai.GetSubKeyNames()) {
            $filho = $pai.OpenSubKey($nomeFilho)
            if (-not $filho) { continue }
            $achados = New-Object System.Collections.Generic.List[string]
            foreach ($v in $filho.GetValueNames()) { if ($alvo.Contains($v)) { $achados.Add($v) } }
            if ($achados.Count -eq 0) { $filho.Close(); continue }

            # backup antes de apagar
            $bloco = "`r`n[$($l.Raiz)\$($l.Sub)\$nomeFilho]`r`n"
            foreach ($v in $achados) {
                $dado = $filho.GetValue($v, $null, [Microsoft.Win32.RegistryValueOptions]::DoNotExpandEnvironmentNames)
                $bloco += (Format-ValorReg -Nome $v -Valor $dado -Tipo ([string]$filho.GetValueKind($v))) + "`r`n"
            }
            $filho.Close()
            [IO.File]::AppendAllText($arq, $bloco, [Text.Encoding]::Unicode)

            $filhoW = $null; $paiW = $null
            try {
                $filhoW = $l.Base.OpenSubKey("$($l.Sub)\$nomeFilho", $true)
                foreach ($v in $achados) { $filhoW.DeleteValue($v); $removidos++ }
                $vazia = ($filhoW.ValueCount -eq 0 -and $filhoW.SubKeyCount -eq 0)
                $filhoW.Close(); $filhoW = $null
                if ($vazia) {
                    $paiW = $l.Base.OpenSubKey($l.Sub, $true)
                    $paiW.DeleteSubKey($nomeFilho)
                }
            } catch {
                Write-Host "  [FALHA]    $($l.Raiz)\$($l.Sub)\$nomeFilho - $($_.Exception.Message)" -ForegroundColor Red
                $script:Pendencias++
            } finally {
                if ($filhoW) { $filhoW.Close() }
                if ($paiW) { $paiW.Close() }
            }
        }
        $pai.Close()
    }
    $hklm.Close(); $hku.Close()
    Write-Host "  [REMOVIDO] $removidos referencia(s) solta(s) (backup: $arq)" -ForegroundColor Green
}

function Remove-ProdutosInstaller([object[]]$Produtos, [switch]$SoOrfaos) {
    # Primeiro tenta o desinstalador do próprio Windows Installer; o que sobrar, apaga do registro (com backup).
    # Recebe a lista inteira (para saber o que é protegido) e filtra aqui.
    if ($SomenteVerificar) { return }
    $versoesProtegidas = @($Produtos | Where-Object { $_.Protegido } | ForEach-Object { $_.Versao })
    $alvos = @($Produtos | Where-Object {
        (Test-PodeRemoverProdutoInstaller $_ $versoesProtegidas) -and
        (-not $SoOrfaos -or ($_.Motivo -and -not $_.Motivo.SoAviso))
    })
    $poupados = @($Produtos | Where-Object { -not $_.Protegido -and -not (Test-PodeRemoverProdutoInstaller $_ $versoesProtegidas) })
    foreach ($p in $poupados) { Write-Host "  Mantido (parte de um componente protegido): $($p.Nome) $($p.Codigo)" -ForegroundColor Cyan }
    if (-not $alvos) { Write-Host "  Nenhum produto do Office para remover no Windows Installer."; return }
    $pastaMsi = Join-Path $PastaTrabalho 'Installer'
    New-Item $pastaMsi -ItemType Directory -Force | Out-Null
    foreach ($p in $alvos) {
        Write-Host "  Produto: $($p.Nome) $($p.Codigo)"
        if ($p.PacoteExiste) {
            $log = Join-Path $pastaMsi "msiexec-$($p.Compactado).log"
            $proc = Start-Process -FilePath "$env:SystemRoot\System32\msiexec.exe" `
                        -ArgumentList "/x $($p.Codigo) /qn /norestart REBOOT=ReallySuppress /l*v `"$log`"" -Wait -PassThru
            Write-Host "    Desinstalador do Windows Installer: codigo $($proc.ExitCode) (0 ok, 3010 ok com reinicio, 1605 ja nao estava instalado)"; if ($proc.ExitCode -in 3010, 1641) { $script:PedeReinicio += 'o desinstalador do Office pediu' }
        }
        foreach ($k in $p.Chaves) { Remover-Caminho $k -Backup }
    }
    Remove-ValoresInstaller @($alvos | ForEach-Object { $_.Compactado })
}

function Get-EntradasDesinstalacaoOrfas {
    # Entradas do Office em Aplicativos (visíveis ou ocultas) cujo desinstalador não existe mais
    foreach ($e in @(Get-ProgramasRegistro)) {
        if ($e.PSChildName -match '0000000FF1CE\}$') { continue }   # produtos do Windows Installer: tratados à parte
        $ehOffice = ($e.UninstallString -match 'OfficeClickToRun\.exe|Office Setup Controller') -or
                    ($e.DisplayName -match '^Microsoft (Office|365|Visio|Project)\b') -or
                    ($e.PSChildName -match '^Office1[2-6]\.')
        if (-not $ehOffice) { continue }
        if ($e.DisplayName -match $NomesProtegidos) { continue }

        $motivo = $null
        if (-not $e.UninstallString) {
            $motivo = 'sem comando de desinstalacao'
        } else {
            $cod = Get-CodigoMsiDoComando $e.UninstallString
            if ($cod) {
                if (-not (Test-ProdutoRegistrado $cod)) { $motivo = "desinstalador MSI de um produto que nao esta registrado ($cod)" }
            } else {
                $exe = Get-ExeDoDesinstalador $e.UninstallString
                if ($exe -and $exe -match '^[A-Za-z]:\\' -and -not (Test-Path -LiteralPath $exe)) { $motivo = "desinstalador nao existe: $exe" }
            }
        }
        if ($motivo) {
            [pscustomobject]@{
                Nome    = if ($e.DisplayName) { $e.DisplayName } else { $e.PSChildName }
                Caminho = $e.PSPath
                Motivo  = $motivo
            }
        }
    }
}

function Get-SobrasC2R([switch]$SemRoot) {
    # Pastas e chaves que só o Click-to-Run usa (para quando não há produto C2R instalado)
    $lista = @(
        "$env:CommonProgramFiles\Microsoft Shared\ClickToRun",
        "$env:ProgramData\Microsoft\ClickToRun",
        "$env:ProgramData\Microsoft\Office\ClickToRunPackageLocker",
        "$env:ProgramData\Microsoft\Office\FFPackageLocker",
        "$env:ProgramData\Microsoft\Office\FFStatePBLocker",
        'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun',
        'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\ClickToRun',
        'HKLM:\SOFTWARE\Microsoft\Office\ClickToRunStore',
        'HKLM:\SOFTWARE\Microsoft\AppVISV'
    )
    foreach ($pf in @($env:ProgramFiles, ${env:ProgramFiles(x86)})) {
        if (-not $pf) { continue }
        if (-not $SemRoot) { $lista += "$pf\Microsoft Office\root" }
        $lista += "$pf\Microsoft Office\PackageManifests", "$pf\Microsoft Office\PackageSunrisePolicies"
    }
    return @($lista | Where-Object { $_ -and $_ -notmatch '^\\' -and (Test-Path -LiteralPath $_) })
}

function Get-ServicoC2ROrfao {
    $svc = Get-CimInstance Win32_Service -Filter "Name='ClickToRunSvc'" -ErrorAction SilentlyContinue
    if (-not $svc) { return $null }
    $exe = Get-ExeDoDesinstalador $svc.PathName
    if ($exe -and -not (Test-Path -LiteralPath $exe)) { return $exe }
    return $null
}

function Remove-Servico([string]$Nome) {
    if (-not (Get-Service -Name $Nome -ErrorAction SilentlyContinue)) { return }
    if ($SomenteVerificar) { Write-Host "  [EXISTE]   Servico $Nome" -ForegroundColor Yellow; $script:Pendencias++; return }
    Stop-Service -Name $Nome -Force -ErrorAction SilentlyContinue
    & sc.exe delete $Nome | Out-Null
    Write-Host "  [REMOVIDO] Servico $Nome" -ForegroundColor Green
}

# --------------------------------------------------------------------------------------------------
# Teams e OneDrive: ficam, a não ser que sejam marcados (-RemoverTeams / -RemoverOneDrive)
# --------------------------------------------------------------------------------------------------
function Get-EntradasAppsExtras {
    Get-ProgramasRegistro |
        Where-Object { Get-ClasseAppExtra $_.DisplayName } |
        ForEach-Object { $_ | Add-Member -NotePropertyName Classe -NotePropertyValue (Get-ClasseAppExtra $_.DisplayName) -PassThru -Force }
}

function Get-InfoTeams {
    $entradas = @(Get-EntradasAppsExtras | Where-Object { $_.Classe -like 'Teams*' })
    $perfis = @($PerfisInfo | Where-Object {
        (Test-Path -LiteralPath (Join-Path $_.Caminho 'AppData\Local\Microsoft\Teams')) -or
        ($_.Raiz -and (Test-Path -LiteralPath "$($_.Raiz)\Software\Microsoft\Windows\CurrentVersion\Uninstall\Teams"))
    })
    $appx = @(foreach ($n in 'MSTeams', 'MicrosoftTeams') { Get-AppxPackage -AllUsers -Name $n -ErrorAction SilentlyContinue })
    $prov = @(Get-AppxProvisionedPackage -Online -ErrorAction SilentlyContinue | Where-Object { 'MSTeams', 'MicrosoftTeams' -contains $_.DisplayName })
    [pscustomobject]@{
        Entradas     = $entradas
        Perfis       = $perfis
        Appx         = $appx
        Provisionado = $prov
        Existe       = [bool]($entradas -or $perfis -or $appx -or $prov)
    }
}

function Get-InfoOneDrive {
    $maquina = @(foreach ($pf in @($env:ProgramFiles, ${env:ProgramFiles(x86)})) {
        if ($pf -and (Test-Path -LiteralPath "$pf\Microsoft OneDrive")) { "$pf\Microsoft OneDrive" }
    })
    $perfis = @($PerfisInfo | Where-Object { Test-Path -LiteralPath (Join-Path $_.Caminho 'AppData\Local\Microsoft\OneDrive') })
    # Pastas de ARQUIVOS (nunca apagadas) e Área de Trabalho/Documentos movidos para dentro do OneDrive
    $dados = @(); $movidas = @()
    foreach ($u in $PerfisInfo) {
        $dados += @(Get-ChildItem -LiteralPath $u.Caminho -Directory -Filter 'OneDrive*' -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName })
        if ($u.Raiz) {
            $pastas = Get-ItemProperty -LiteralPath "$($u.Raiz)\Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders" -ErrorAction SilentlyContinue
            foreach ($nome in 'Desktop', 'Personal', 'My Pictures') {
                if ($pastas -and (Test-PastaNoOneDrive $pastas.$nome)) { $movidas += "$($u.Usuario): $nome -> $($pastas.$nome)" }
            }
        }
    }
    [pscustomobject]@{
        Maquina = $maquina
        Perfis  = $perfis
        Dados   = $dados
        Movidas = $movidas
        Existe  = [bool]($maquina -or $perfis)
    }
}

function Invoke-ComTempo([string]$Exe, [string]$Argumentos, [int]$Minutos = 5) {
    # Roda um desinstalador e espera no máximo $Minutos (alguns ficam presos esperando o usuário)
    try {
        $p = Start-Process -FilePath $Exe -ArgumentList $Argumentos -PassThru -WindowStyle Hidden -ErrorAction Stop
        if (-not $p.WaitForExit($Minutos * 60000)) {
            Write-Host "  Desinstalador demorou mais de $Minutos min e foi deixado para tras: $Exe" -ForegroundColor Yellow
            return $null
        }
        return $p.ExitCode
    } catch {
        Write-Host "  [FALHA]    $Exe - $($_.Exception.Message)" -ForegroundColor Red
        return $null
    }
}

function Remove-AppxTodos([object[]]$Pacotes, [object[]]$Provisionados, [string]$Rotulo) {
    foreach ($s in $Pacotes) {
        if ($SomenteVerificar) { Write-Host "  [EXISTE]   $Rotulo (Store): $($s.Name) $($s.Version)" -ForegroundColor Yellow; $script:Pendencias++; continue }
        try {
            Remove-AppxPackage -Package $s.PackageFullName -AllUsers -ErrorAction Stop
            Write-Host "  [REMOVIDO] $Rotulo (Store): $($s.Name)" -ForegroundColor Green
        } catch {
            Write-Host "  [FALHA]    $Rotulo (Store): $($s.Name) - $($_.Exception.Message)" -ForegroundColor Red; $script:Pendencias++
        }
    }
    # Remove-AppxPackage -AllUsers ja tira o provisionado no Windows 11: confere de novo antes
    if ($Provisionados -and $Pacotes -and -not $SomenteVerificar) {
        $ainda = @(Get-AppxProvisionedPackage -Online -ErrorAction SilentlyContinue | ForEach-Object { $_.PackageName })
        $Provisionados = @($Provisionados | Where-Object { $ainda -contains $_.PackageName })
    }
    foreach ($s in $Provisionados) {
        if ($SomenteVerificar) { Write-Host "  [EXISTE]   $Rotulo (Store, provisionado para usuarios novos): $($s.DisplayName)" -ForegroundColor Yellow; $script:Pendencias++; continue }
        try {
            Remove-AppxProvisionedPackage -Online -PackageName $s.PackageName -ErrorAction Stop | Out-Null
            Write-Host "  [REMOVIDO] $Rotulo (Store, provisionado): $($s.DisplayName)" -ForegroundColor Green
        } catch {
            Write-Host "  [FALHA]    $Rotulo (Store, provisionado): $($s.DisplayName) - $($_.Exception.Message)" -ForegroundColor Red; $script:Pendencias++
        }
    }
}

function Remove-Teams([object]$Info) {
    # Ordem da Microsoft (P28): 1) instalador de máquina, senão ele recria o Teams em cada logon;
    # 2) Teams clássico de cada perfil, inclusive de quem não está logado (hive carregada); 3) Teams novo.
    foreach ($n in 'ms-teams', 'Teams', 'MSTeams', 'Update') {
        Get-Process -Name $n -ErrorAction SilentlyContinue | Where-Object { $n -ne 'Update' -or $_.Path -match '\\Microsoft\\Teams\\' } |
            ForEach-Object { if (-not $SomenteVerificar) { try { $_ | Stop-Process -Force -ErrorAction Stop } catch { } } }
    }

    foreach ($e in @($Info.Entradas | Sort-Object { if ($_.Classe -eq 'TeamsMaquina') { 0 } else { 1 } })) {
        if ($SomenteVerificar) { Write-Host "  [EXISTE]   Aplicativos: $($e.DisplayName)" -ForegroundColor Yellow; $script:Pendencias++; continue }
        $cod = if ($e.PSChildName -match '^\{[0-9A-Fa-f\-]{36}\}$') { $e.PSChildName } else { Get-CodigoMsiDoComando $e.UninstallString }
        if ($cod) {
            Write-Host "  Removendo: $($e.DisplayName)"
            $log = Join-Path $PastaTrabalho ("msiexec-teams-{0}.log" -f ($cod -replace '[{}]', ''))
            $rc = Invoke-ComTempo 'msiexec.exe' "/x $cod /qn /norestart REBOOT=ReallySuppress /l*v `"$log`""
            Write-Host "  Codigo de saida: $rc"
        }
        if (Test-Path -LiteralPath $e.PSPath) { Remover-Caminho $e.PSPath -Backup }   # desinstalador quebrado: tira a entrada
    }
    foreach ($base in 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Run', 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Run') {
        Remover-Valor $base 'TeamsMachineInstaller'
    }
    foreach ($pf in @($env:ProgramFiles, ${env:ProgramFiles(x86)})) { if ($pf) { Remover-Caminho "$pf\Teams Installer" } }

    foreach ($u in $PerfisInfo) {
        foreach ($rel in 'AppData\Local\Microsoft\Teams', 'AppData\Local\Microsoft\TeamsMeetingAddin', 'AppData\Local\Microsoft\TeamsMeetingAdd-in',
                         'AppData\Local\Microsoft\TeamsPresenceAddin', 'AppData\Roaming\Microsoft\Teams', 'AppData\Local\SquirrelTemp',
                         'AppData\Roaming\Microsoft\Windows\Start Menu\Programs\Microsoft Teams.lnk',
                         'AppData\Roaming\Microsoft\Windows\Start Menu\Programs\Microsoft Teams classic (work or school).lnk',
                         'Desktop\Microsoft Teams.lnk', 'Desktop\Microsoft Teams classic (work or school).lnk') {
            Remover-Caminho (Join-Path $u.Caminho $rel)
        }
        if ($u.Raiz) {
            Remover-Caminho "$($u.Raiz)\Software\Microsoft\Windows\CurrentVersion\Uninstall\Teams" -Backup
            Remover-Caminho "$($u.Raiz)\Software\Microsoft\Office\Teams" -Backup
            Remover-Caminho "$($u.Raiz)\Software\Microsoft\Office\Outlook\Addins\TeamsAddin.FastConnect" -Backup
            Remover-Valor "$($u.Raiz)\Software\Microsoft\Windows\CurrentVersion\Run" 'com.squirrel.Teams.Teams'
        }
    }

    Remove-AppxTodos $Info.Appx $Info.Provisionado 'Teams'
}

function Remove-OneDrive([object]$Info) {
    # Tira o APLICATIVO. As pastas de arquivos (C:\Users\<usuário>\OneDrive*) nunca são tocadas.
    if (-not $SomenteVerificar) {
        foreach ($n in 'OneDrive', 'FileCoAuth', 'OneDriveStandaloneUpdater', 'Microsoft.SharePoint', 'OneDriveSetup') {
            Get-Process -Name $n -ErrorAction SilentlyContinue | ForEach-Object { try { $_ | Stop-Process -Force -ErrorAction Stop } catch { } }
        }
    }

    # 1) desinstalador oficial: o da máquina (todos os usuários) e o do usuário que está rodando o script
    $setups = @()
    foreach ($pasta in $Info.Maquina) {
        $s = Get-ChildItem -LiteralPath $pasta -Filter 'OneDriveSetup.exe' -Recurse -File -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($s) { $setups += [pscustomobject]@{ Exe = $s.FullName; Args = '/uninstall /allusers /silent' } }
    }
    $sistema = @("$env:SystemRoot\System32\OneDriveSetup.exe", "$env:SystemRoot\SysWOW64\OneDriveSetup.exe") | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
    if ($sistema) { $setups += [pscustomobject]@{ Exe = $sistema; Args = '/uninstall /silent' } }
    foreach ($s in $setups) {
        if ($SomenteVerificar) { continue }
        Write-Host "  Desinstalando: $($s.Exe) $($s.Args)"
        $rc = Invoke-ComTempo $s.Exe $s.Args
        Write-Host "  Codigo de saida: $rc"
    }
    foreach ($pasta in $Info.Maquina) { Remover-Caminho $pasta }
    foreach ($e in @(Get-EntradasAppsExtras | Where-Object { $_.Classe -eq 'OneDrive' })) { Remover-Caminho $e.PSPath -Backup }

    # 2) cada perfil: programa, configuração, inicialização e atalho (o OneDrive de usuário é instalado por perfil)
    foreach ($u in $PerfisInfo) {
        Remover-Caminho (Join-Path $u.Caminho 'AppData\Local\Microsoft\OneDrive')
        Remover-Caminho (Join-Path $u.Caminho 'AppData\Roaming\Microsoft\Windows\Start Menu\Programs\OneDrive.lnk')
        if ($u.Raiz) {
            Remover-Valor "$($u.Raiz)\Software\Microsoft\Windows\CurrentVersion\Run" 'OneDrive'
            Remover-Caminho "$($u.Raiz)\Software\Microsoft\Windows\CurrentVersion\Uninstall\OneDriveSetup.exe" -Backup
            Remover-Caminho "$($u.Raiz)\Software\Microsoft\OneDrive" -Backup
        }
    }

    # 3) usuário novo: o Windows instala o OneDrive no primeiro logon pelo perfil padrão (Default)
    $padrao = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProfileList' -ErrorAction SilentlyContinue).Default
    $datPadrao = if ($padrao) { Join-Path ([Environment]::ExpandEnvironmentVariables($padrao)) 'NTUSER.DAT' }
    if ($datPadrao -and (Test-Path -LiteralPath $datPadrao)) {
        & reg.exe load 'HKU\OFFCLEAN_DEF' "$datPadrao" 2>&1 | Out-Null
        if ($LASTEXITCODE -eq 0) {
            $HivesCarregadas.Add('OFFCLEAN_DEF')
            Add-Content -Path (Join-Path $PastaTrabalho 'perfis-carregados.txt') -Value "HKU\OFFCLEAN_DEF = perfil padrao (Default) - $datPadrao"
            Remover-Valor 'Registry::HKEY_USERS\OFFCLEAN_DEF\Software\Microsoft\Windows\CurrentVersion\Run' 'OneDriveSetup'
        }
    }

    # 4) tarefas agendadas do OneDrive (atualização e relatório, uma por usuário)
    foreach ($t in @(Get-ScheduledTask -TaskPath '\' -ErrorAction SilentlyContinue | Where-Object { $_.TaskName -like 'OneDrive *' })) {
        if ($SomenteVerificar) { Write-Host "  [EXISTE]   Tarefa $($t.TaskPath)$($t.TaskName)" -ForegroundColor Yellow; $script:Pendencias++; continue }
        try {
            Unregister-ScheduledTask -TaskName $t.TaskName -TaskPath $t.TaskPath -Confirm:$false -ErrorAction Stop
            Write-Host "  [REMOVIDO] Tarefa $($t.TaskPath)$($t.TaskName)" -ForegroundColor Green
        } catch {
            Write-Host "  [FALHA]    Tarefa $($t.TaskName) - $($_.Exception.Message)" -ForegroundColor Red; $script:Pendencias++
        }
    }

    if ($Info.Dados) {
        Write-Host "  Pastas de ARQUIVOS do OneDrive mantidas (nada foi apagado nelas):" -ForegroundColor Cyan
        $Info.Dados | ForEach-Object { Write-Host "    - $_" -ForegroundColor Cyan }
    }
}

# ==================================================================================================
# Perfis de usuário (todos)
# ==================================================================================================
$PerfisInfo = @()
$i = 0
$perfis = Get-CimInstance Win32_UserProfile | Where-Object { -not $_.Special -and $_.LocalPath -and (Test-Path -LiteralPath $_.LocalPath) }
foreach ($p in $perfis) {
    $i++
    $raiz = "Registry::HKEY_USERS\$($p.SID)"
    if (-not (Test-Path $raiz)) {
        $dat = Join-Path $p.LocalPath 'NTUSER.DAT'
        $raiz = $null
        if (Test-Path -LiteralPath $dat) {
            $tmp = "OFFCLEAN_$i"
            & reg.exe load "HKU\$tmp" "$dat" 2>&1 | Out-Null
            if ($LASTEXITCODE -eq 0) {
                $raiz = "Registry::HKEY_USERS\$tmp"
                $HivesCarregadas.Add($tmp)
                # para restaurar um .reg desse usuário: reg load HKU\$tmp "<pasta>\NTUSER.DAT" antes do reg import
                Add-Content -Path (Join-Path $PastaTrabalho 'perfis-carregados.txt') -Value "HKU\$tmp = $(Split-Path $p.LocalPath -Leaf) ($($p.SID)) - $dat"
            } else {
                Write-Host "  [FALHA]    Registro do usuario $(Split-Path $p.LocalPath -Leaf) nao abriu: as licencas do Office dele NAO foram verificadas nem limpas. Reinicie e rode de novo." -ForegroundColor Red
                $script:Pendencias++
            }
        }
    }
    $PerfisInfo += [pscustomobject]@{
        Usuario = Split-Path $p.LocalPath -Leaf
        Caminho = $p.LocalPath
        Raiz    = $raiz
    }
}

try {
    # ============================================================ 1. INVENTÁRIO
    Write-Etapa "1. Inventario"

    $cfgC2R = $null
    foreach ($k in 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration',
                   'HKLM:\SOFTWARE\Microsoft\Office\15.0\ClickToRun\Configuration') {
        $cfg = Get-ItemProperty $k -ErrorAction SilentlyContinue
        if ($cfg) {
            if (-not $cfgC2R) { $cfgC2R = $cfg }
            Write-Host "  Produtos C2R : $($cfg.ProductReleaseIds)"
            Write-Host "  Versao       : $($cfg.VersionToReport)  ($($cfg.Platform))"
            Write-Host "  Canal (CDN)  : $($cfg.CDNBaseUrl)"
        }
    }
    $c2rInstalado = [bool](Get-ProdutosC2R)

    $entradas = @(Get-EntradasOffice)
    if (-not $entradas) { Write-Host "  Nenhum Office em Programas e Recursos." }
    foreach ($e in $entradas) {
        $tipo = if ($e.UninstallString -match 'OfficeClickToRun') { 'C2R' }
                elseif ($e.UninstallString -match 'Office Setup Controller') { 'MSI' }
                else { '?' }
        Write-Host "  Instalado    : [$tipo] $($e.DisplayName)"
    }

    $store = @(Get-AppxPackage -AllUsers -Name 'Microsoft.Office.Desktop*' -ErrorAction SilentlyContinue)
    foreach ($s in $store) { Write-Host "  Store        : $($s.Name) $($s.Version)" }
    $storeProv = @(Get-AppxProvisionedPackage -Online -ErrorAction SilentlyContinue | Where-Object { $_.DisplayName -like 'Microsoft.Office.Desktop*' })
    foreach ($s in $storeProv) { Write-Achado 'P15' "Office da Store provisionado (volta para usuario novo): $($s.PackageName)" }

    # --- Windows Installer (P01, P02, P03)
    Write-Host ""
    $produtosMsi = @(Get-ProdutosInstallerOffice)
    Show-ProdutosInstaller $produtosMsi
    $protegidos = @($produtosMsi | Where-Object { $_.Protegido })
    $versoesProtegidas = @($protegidos | ForEach-Object { $_.Versao } | Sort-Object -Unique)
    $orfaosMsi = @($produtosMsi | Where-Object { $_.Motivo -and -not $_.Motivo.SoAviso -and (Test-PodeRemoverProdutoInstaller $_ $versoesProtegidas) })
    if ($SomenteOrfaos -and ($produtosMsi | Where-Object { $_.Motivo.SoAviso -and -not $_.Protegido })) {
        Write-Host "  Produtos com o .msi em cache apagado podem estar funcionando: a limpeza de orfaos NAO mexe neles." -ForegroundColor Yellow
        Write-Host "  Se o Office estiver quebrado, use a remocao completa." -ForegroundColor Yellow
    }

    $msi16 = @($produtosMsi | Where-Object { $_.Versao -eq 16 -and -not $_.ComponenteC2R -and -not $_.Protegido -and -not $_.Motivo })
    if ($c2rInstalado -and $msi16) {
        Write-Achado 'P02' "Office 2016 MSI junto com Click-to-Run (nao e suportado pela Microsoft). Remover tudo e instalar so o Microsoft 365."
    }

    # --- Entradas órfãs em Aplicativos (P04)
    $entradasOrfas = @(Get-EntradasDesinstalacaoOrfas)
    foreach ($o in $entradasOrfas) { Write-Achado 'P04' "Aplicativos: $($o.Nome) - $($o.Motivo)" }

    # --- 32 x 64 bits (P05)
    $bits = @()
    if ($cfgC2R -and $cfgC2R.Platform) { $bits += if ($cfgC2R.Platform -eq 'x64') { '64' } else { '32' } }
    $bits += @($produtosMsi | Where-Object { -not $_.ComponenteC2R -and -not $_.Motivo } | ForEach-Object { $_.Bits })
    $bits = @($bits | Sort-Object -Unique)
    if ($bits.Count -gt 1) {
        Write-Achado 'P05' "Ha Office de 32 e de 64 bits na mesma maquina. Todos os produtos do Office precisam ter os mesmos bits."
    }
    foreach ($p in $protegidos) {
        Write-Achado 'P17' "$($p.Nome) ($($p.Bits) bits): instale o Microsoft 365 em $($p.Bits) bits ou reinstale este componente nos bits do Office novo."
    }

    # --- Click-to-Run órfão e cache (P06, P07)
    $svcOrfao = Get-ServicoC2ROrfao
    if ($svcOrfao) { Write-Achado 'P06' "Servico ClickToRunSvc aponta para um arquivo que nao existe: $svcOrfao" }
    $sobrasC2R = @()
    if (-not $c2rInstalado) {
        $sobrasC2R = @(Get-SobrasC2R -SemRoot:([bool]$protegidos))
        if ($sobrasC2R) { Write-Achado 'P06' "Sobras do Click-to-Run sem nenhum produto instalado (inclui cache - erros 30094/30015/30088): $($sobrasC2R.Count) item(ns)" }
    }

    # --- Instalação em andamento ou reinício pendente (P08)
    $script:EmAndamento = $false
    if (Test-Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Installer\InProgress') {
        Write-Achado 'P08' "Windows Installer marcado como 'instalacao em andamento'."; $script:EmAndamento = $true
    }
    $procsInstalacao = @(Get-CimInstance Win32_Process -ErrorAction SilentlyContinue | Where-Object {
        ($_.Name -eq 'msiexec.exe' -and $_.CommandLine -notmatch '\s/V\b') -or $_.Name -eq 'OfficeC2RClient.exe'
    })
    if ($procsInstalacao) {
        Write-Achado 'P08' "Instalacao ou atualizacao rodando agora: $(($procsInstalacao | ForEach-Object { $_.Name }) -join ', ')"; $script:EmAndamento = $true
    }
    $reinicio = @(Get-ReinicioPendente)
    if ($reinicio) { Write-Achado 'P08' "Reinicio pendente: $($reinicio -join '; '). O ideal e reiniciar antes de remover ou instalar." }

    # --- Permissão no registro (P09)
    $hklmTeste = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::LocalMachine, [Microsoft.Win32.RegistryView]::Registry64)
    foreach ($k in 'SOFTWARE\Microsoft\Office', 'SOFTWARE\Classes\Installer\Products', 'SOFTWARE\Microsoft\Windows\CurrentVersion\Installer\UserData') {
        try { $h = $hklmTeste.OpenSubKey($k, $true); if ($h) { $h.Close() } }
        catch { Write-Achado 'P09' "Sem permissao de escrita em HKLM\$k (erro 1402/1406 do instalador). Corrigir a permissao antes." }
    }

    # --- Espaço em disco (P10)
    $disco = Get-CimInstance Win32_LogicalDisk -Filter "DeviceID='$env:SystemDrive'" -ErrorAction SilentlyContinue
    if ($disco) {
        $livreGB = [math]::Round($disco.FreeSpace / 1GB, 1)
        if ($livreGB -lt 1) { Write-Achado 'P10' "So $livreGB GB livres em $env:SystemDrive. O Office precisa de 1 a 5 GB para instalar." 'Red' }
        elseif ($livreGB -lt 5) { Write-Achado 'P10' "$livreGB GB livres em $env:SystemDrive. Recomendado ter 5 GB para instalar o Office." }
    }

    # --- Licença e ativação (P11, P13, P14)
    $licOffice = @(Get-ChavesOffice)
    foreach ($l in $licOffice) {
        Write-Host "  Chave Office : $($l.Name) | $($l.Description) | final $($l.PartialProductKey)"
    }
    if ($cfgC2R -and $cfgC2R.ProductReleaseIds -match 'Volume|Mondo') {
        Write-Achado 'P11' "Office de volume/Mondo instalado ($($cfgC2R.ProductReleaseIds)). Se ficar a chave, o Microsoft 365 continua mostrando essa versao."
    }
    if ($cfgC2R -and $cfgC2R.ProductReleaseIds -match 'HomePrem|HomeStudent|HomeBusiness|Personal') {
        Write-Achado 'P15' "Office domestico/de fabrica (OEM): $($cfgC2R.ProductReleaseIds). Nao ativa com conta de empresa."
    }
    if ($cfgC2R -and $cfgC2R.SharedComputerLicensing -eq '1') {
        Write-Achado 'P13' "Ativacao para computador compartilhado (SCA) ligada. Sera limpa junto com o Office."
    }
    if ($cfgC2R -and ($cfgC2R.PSObject.Properties.Name -like '*DeviceBasedLicensing*')) {
        Write-Achado 'P13' "Licenca por dispositivo configurada. Sera limpa junto com o Office."
    }
    if (Get-Item 'HKLM:\SOFTWARE\Policies\Microsoft\Office\16.0\Common\Licensing' -ErrorAction SilentlyContinue) {
        Write-Achado 'P13' "Politica de licenciamento do Office (GPO/Intune) em HKLM\SOFTWARE\Policies\Microsoft\Office\16.0\Common\Licensing (NAO removida)."
    }
    foreach ($k in 'HKLM:\SOFTWARE\Microsoft\OfficeSoftwareProtectionPlatform',
                   "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\SoftwareProtectionPlatform\$OfficeAppId") {
        $kms = (Get-ItemProperty $k -ErrorAction SilentlyContinue).KeyManagementServiceName
        if ($kms) { Write-Achado 'P14' "Office aponta para o servidor KMS '$kms'. Sem KMS proprio da empresa, e ativacao NAO oficial." }
    }
    $ifeo = 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Image File Execution Options\SppExtComObj.exe'
    if (Test-Path $ifeo) { Write-Achado 'P14' "Gancho de ativacao NAO oficial no licenciamento (IFEO SppExtComObj.exe)." }
    if (Test-Path "$env:SystemRoot\System32\SppExtComObjHook.dll") {
        Write-Achado 'P14' "Arquivo de ativacao NAO oficial: $env:SystemRoot\System32\SppExtComObjHook.dll (nao e removido: avisar o responsavel)."
    }

    $ohook = @(Get-ChildItem -Path "$env:ProgramFiles\Microsoft Office\root\vfs\System*\sppc*.dll",
                                   "${env:ProgramFiles(x86)}\Microsoft Office\root\vfs\System*\sppc*.dll" -ErrorAction SilentlyContinue)
    if ($ohook) {
        Write-Achado 'P14' "Encontrado sppc.dll dentro da pasta do Office (ativacao NAO oficial - Ohook):"
        $ohook | ForEach-Object { Write-Host "    - $($_.FullName)" -ForegroundColor Yellow }
    }

    $tarefasAtivacao = @(Get-ScheduledTask -ErrorAction SilentlyContinue | Where-Object { $_.TaskName -like 'Activation-*' })
    if ($tarefasAtivacao) {
        Write-Achado 'P14' "Tarefas de ativacao NAO oficial encontradas (KMS online):"
        $tarefasAtivacao | ForEach-Object { Write-Host "    - $($_.TaskPath)$($_.TaskName)" -ForegroundColor Yellow }
    }

    # --- Sobras de ativadores fora do Office (P19): só mostra, porque os nomes variam e é fácil apagar algo legítimo
    $padraoAtivador = 'kmspico|autokms|autopico|kms[_ -]?(vl|emu|tool|auto)|office ?toolkit|activat(or|ion-renewal)'
    $achadosAtivador = @()
    $achadosAtivador += @(Get-ProgramasRegistro |
                          Where-Object { $_.DisplayName -match $padraoAtivador } | ForEach-Object { "Aplicativos: $($_.DisplayName)" })
    $achadosAtivador += @(Get-ScheduledTask -ErrorAction SilentlyContinue | Where-Object {
                              $_.TaskName -notlike 'Activation-*' -and ($_.TaskName -match $padraoAtivador -or (($_.Actions | ForEach-Object { $_.Execute }) -join ' ') -match $padraoAtivador)
                          } | ForEach-Object { "Tarefa: $($_.TaskPath)$($_.TaskName)" })
    $achadosAtivador += @(Get-CimInstance Win32_Service -ErrorAction SilentlyContinue | Where-Object { $_.Name -match $padraoAtivador -or $_.PathName -match $padraoAtivador } |
                          ForEach-Object { "Servico: $($_.Name) ($($_.PathName))" })
    $mp = Get-MpPreference -ErrorAction SilentlyContinue
    if ($mp) {
        $achadosAtivador += @(@($mp.ExclusionPath) + @($mp.ExclusionProcess) | Where-Object { $_ -and ($_ -match $padraoAtivador -or $_ -match 'SppExtComObj|\\Windows\\System32\\Tasks') } |
                              ForEach-Object { "Excecao do Defender: $_" })
    }
    $achadosAtivador += @(Get-NetFirewallRule -ErrorAction SilentlyContinue | Where-Object { $_.DisplayName -match $padraoAtivador } |
                          ForEach-Object { "Regra de firewall: $($_.DisplayName)" })
    if ($achadosAtivador) {
        Write-Achado 'P19' "Sobras de programa de ativacao NAO oficial fora do Office (NAO removidas automaticamente - revisar e, se o Windows tambem usa, avisar o responsavel):"
        $achadosAtivador | Select-Object -Unique | ForEach-Object { Write-Host "    - $_" -ForegroundColor Yellow }
    }

    # --- Internet (P20): sem ela, a desinstalação do Click-to-Run pode falhar (30088-44)
    $temInternet = $false
    try {
        $tcp = New-Object Net.Sockets.TcpClient
        $temInternet = $tcp.ConnectAsync('officecdn.microsoft.com', 443).Wait(4000) -and $tcp.Connected
        $tcp.Close()
    } catch { }
    if (-not $temInternet -and ($c2rInstalado -or $entradas)) {
        Write-Achado 'P20' "Sem acesso a officecdn.microsoft.com. A desinstalacao do Click-to-Run pode falhar (30088-44): ligue a internet antes de remover."
    }

    # --- TEMP em outra unidade (P21): erro 30016-4 na desinstalação. O script corrige sozinho ao remover.
    $tempEmOutraUnidade = ([IO.Path]::GetPathRoot($env:TEMP) -ne [IO.Path]::GetPathRoot($env:ProgramFiles))
    if ($tempEmOutraUnidade) {
        Write-Achado 'P21' "A pasta TEMP ($env:TEMP) esta em outra unidade que a do Office (erro 30016-4). Na remocao o script usa uma TEMP em $env:SystemDrive."
    }

    # --- Teams e OneDrive: ficam, a não ser que tenham sido marcados (P17, P28, P34)
    Write-Host ""
    $infoTeams = Get-InfoTeams
    $infoOneDrive = Get-InfoOneDrive
    $acaoTeams = if ($RemoverTeams) { 'sera REMOVIDO' } else { 'fica (nao marcado para remover)' }
    $acaoOneDrive = if ($RemoverOneDrive) { 'sera REMOVIDO (os arquivos ficam)' } else { 'fica (nao marcado para remover)' }
    if ($infoTeams.Existe) {
        $partes = @()
        if ($infoTeams.Entradas | Where-Object { $_.Classe -eq 'TeamsMaquina' }) { $partes += 'instalador de maquina' }
        if ($infoTeams.Perfis) { $partes += "classico em $($infoTeams.Perfis.Count) perfil(is)" }
        if ($infoTeams.Appx -or $infoTeams.Provisionado) { $partes += 'Teams novo' }
        if ($infoTeams.Entradas | Where-Object { $_.Classe -eq 'TeamsSuplemento' }) { $partes += 'suplemento do Outlook' }
        Write-Host "  Teams        : $($partes -join ', ') -> $acaoTeams"
        if (-not $RemoverTeams -and (($infoTeams.Entradas | Where-Object { $_.Classe -eq 'TeamsMaquina' }) -or $infoTeams.Perfis)) {
            Write-Achado 'P17' "Teams classico na maquina: depois de instalar o Office novo, conferir o suplemento do Teams no Outlook."
        }
        if ($RemoverTeams -and ($infoTeams.Entradas | Where-Object { $_.Classe -eq 'TeamsMaquina' })) {
            Write-Achado 'P28' "Instalador de maquina do Teams: sera removido ANTES do Teams de cada perfil, senao ele volta no proximo logon."
        }
    } else {
        Write-Host "  Teams        : nao encontrado"
    }
    if ($infoOneDrive.Existe) {
        Write-Host "  OneDrive     : $(if ($infoOneDrive.Maquina) { 'instalado para a maquina' } else { "instalado em $($infoOneDrive.Perfis.Count) perfil(is)" }) -> $acaoOneDrive"
        if ($RemoverOneDrive -and $infoOneDrive.Movidas) {
            Write-Achado 'P34' "Area de Trabalho/Documentos estao DENTRO do OneDrive (backup de pastas do OneDrive). Sem o OneDrive, arquivos 'somente online' deixam de abrir no PC (continuam na nuvem):"
            $infoOneDrive.Movidas | ForEach-Object { Write-Host "    - $_" -ForegroundColor Yellow }
        }
    } else {
        Write-Host "  OneDrive     : nao encontrado"
    }

    # --- Perfil móvel / AppData na rede (P33): leva o estado do Office antigo para a instalação nova
    $roaming = @($perfis | Where-Object { $_.RoamingConfigured })
    if ($roaming -or ($env:APPDATA -match '^\\\\')) {
        Write-Achado 'P33' "Perfil movel ou AppData na rede: o Office antigo pode voltar junto com o perfil. Se o Office novo travar, testar com um perfil novo."
    }

    # --- Visio/Project MSI avulsos (P24): saem junto e bloqueiam o Microsoft 365 se ficarem
    $avulsos = @($produtosMsi | Where-Object { -not $_.Motivo -and -not $_.Protegido -and (('0051', '0053', '003A', '003B' -contains $_.Sku) -or ($_.Nome -match '^Microsoft (Office )?(Visio|Project)' -and $_.Nome -notmatch 'MUI|Proof|Language|Idioma|Revis')) })
    foreach ($a in $avulsos) {
        Write-Achado 'P24' "$($a.Nome): sai junto com o Office. Se o cliente tem licenca propria dele, reinstalar depois na versao Click-to-Run, nos mesmos bits."
    }

    # Plano: o script escolhe o método conforme o que achou (um script só para todas as versões)
    $temC2R = $c2rInstalado -or [bool]($entradas | Where-Object { $_.UninstallString -match 'OfficeClickToRun' })
    $temMSI = [bool]($entradas | Where-Object { $_.UninstallString -match 'Office Setup Controller' })
    $qtdOrfaos = $orfaosMsi.Count + $entradasOrfas.Count + $sobrasC2R.Count + [int][bool]$svcOrfao
    Write-Host ""
    Write-Host "  Plano $(if ($SomenteOrfaos) { 'de limpeza de orfaos' } else { 'de remocao' }) (detectado automaticamente):" -ForegroundColor Cyan
    if ($SomenteOrfaos) {
        if ($qtdOrfaos) { Write-Host "    - Limpar $qtdOrfaos registro(s)/sobra(s) orfao(s). O Office que funciona nao e tocado." }
        else { Write-Host "    - Nenhum registro orfao encontrado." }
    } elseif ($ManterOffice) {
        Write-Host "    - Office: fica (nao marcado para remover)"
        Write-Host "    - Teams: $(if ($infoTeams.Existe) { $acaoTeams } else { 'nao encontrado' })"
        Write-Host "    - OneDrive: $(if ($infoOneDrive.Existe) { $acaoOneDrive } else { 'nao encontrado' })"
    } else {
        if ($temC2R)    { Write-Host "    - Click-to-Run (2013 a Microsoft 365): desinstalador do proprio Office, modo silencioso" }
        if ($temMSI)    { Write-Host "    - MSI (2007 a 2016, inclusive Mondo): Office Setup Controller com /uninstall silencioso" }
        if ($store -or $storeProv) { Write-Host "    - Microsoft Store: Remove-AppxPackage (e o pacote provisionado)" }
        if ($licOffice) { Write-Host "    - Remover $($licOffice.Count) chave(s) de produto do Office" }
        if ($produtosMsi | Where-Object { -not $_.Protegido }) { Write-Host "    - Windows Installer: desinstalar/limpar o que sobrar do Office" }
        if ($qtdOrfaos) { Write-Host "    - Limpar $qtdOrfaos registro(s)/sobra(s) orfao(s)" }
        if ($ohook -or $tarefasAtivacao -or (Test-Path $ifeo)) { Write-Host "    - Limpar sobras de ativacao nao oficial" }
        Write-Host "    - Licencas e identidade do Office de todos os usuarios"
        if ($infoTeams.Existe)    { Write-Host "    - Teams: $acaoTeams" }
        if ($infoOneDrive.Existe) { Write-Host "    - OneDrive: $acaoOneDrive" }
        if (-not ($temC2R -or $temMSI -or $store)) { Write-Host "    - Nenhum Office instalado: so limpeza de sobras" }
    }

    # ============================================================ SÓ ÓRFÃOS
    if ($SomenteOrfaos) {
        Write-Etapa "2. Limpeza de registros orfaos"
        if (-not $qtdOrfaos) {
            Write-Host "  Nada a limpar." -ForegroundColor Green
        } else {
            if ($protegidos -and -not $c2rInstalado) {
                Write-Host "  A pasta 'Microsoft Office\root' NAO sera apagada porque ha componente protegido (Access/ACE)." -ForegroundColor Yellow
            }
            if ($script:EmAndamento) {
                Write-Host "  ATENCAO: ha instalacao em andamento (P08). O ideal e reiniciar e rodar de novo." -ForegroundColor Yellow
            }
            $resp = Read-Host "  Digite SIM para limpar (backup em $PastaTrabalho)"
            if ($resp -ne 'SIM') {
                Write-Host "  Cancelado. Nada foi removido."
            } else {
                Remove-ProdutosInstaller $produtosMsi -SoOrfaos
                foreach ($o in $entradasOrfas) { Remover-Caminho $o.Caminho -Backup }
                if ($svcOrfao -or $sobrasC2R) { Remove-Servico 'ClickToRunSvc' }
                foreach ($s in $sobrasC2R) { Remover-Caminho $s -Backup }
            }
        }
    }

    # ============================================================ SÓ TEAMS / ONEDRIVE (Office fica)
    if ($ManterOffice) {
        Write-Etapa "2. Confirmacao"
        Write-Host "  O Office FICA instalado: nada do Office sera tocado." -ForegroundColor Cyan
        if ($RemoverTeams) { Write-Host "  O Teams sera removido de todos os usuarios (classico, novo, instalador de maquina e suplemento do Outlook)." -ForegroundColor Yellow }
        if ($RemoverOneDrive) {
            Write-Host "  O aplicativo do OneDrive sera removido de todos os usuarios. Os ARQUIVOS ficam na pasta OneDrive" -ForegroundColor Yellow
            Write-Host "  de cada usuario e na nuvem, mas arquivos 'somente online' deixam de abrir no PC ate instalar o OneDrive de novo." -ForegroundColor Yellow
        }
        $resp = Read-Host "  Digite SIM para continuar"
        if ($resp -ne 'SIM') { Write-Host "  Cancelado. Nada foi removido."; return }
    }

    # ============================================================ 2 a 5. REMOÇÃO
    if (-not $SomenteVerificar -and -not $SomenteOrfaos -and -not $ManterOffice) {
        Write-Etapa "2. Backup em $PastaTrabalho"

        & reg.exe export 'HKLM\SOFTWARE\Microsoft\Office' (Join-Path $PastaTrabalho 'HKLM_Office.reg') /y 2>&1 | Out-Null
        & reg.exe export 'HKLM\SOFTWARE\WOW6432Node\Microsoft\Office' (Join-Path $PastaTrabalho 'HKLM_Office_32bits.reg') /y 2>&1 | Out-Null

        $listaPst = @()
        foreach ($u in $PerfisInfo) {
            $destino = Join-Path $PastaTrabalho $u.Usuario
            New-Item $destino -ItemType Directory -Force | Out-Null

            $assin = Join-Path $u.Caminho 'AppData\Roaming\Microsoft\Signatures'
            if (Test-Path $assin) {
                Copy-Item $assin (Join-Path $destino 'Signatures') -Recurse -Force -ErrorAction SilentlyContinue
                Write-Host "  Assinaturas do Outlook copiadas: $($u.Usuario)"
            }
            # Office da Store guarda as assinaturas dentro do pacote, que some com a remoção
            $assinStore = Join-Path $u.Caminho 'AppData\Local\Packages\Microsoft.Office.Desktop_8wekyb3d8bbwe\LocalCache\Roaming\Microsoft\Signatures'
            if (Test-Path $assinStore) {
                Copy-Item $assinStore (Join-Path $destino 'Signatures-Store') -Recurse -Force -ErrorAction SilentlyContinue
                Write-Host "  Assinaturas do Outlook (Office da Store) copiadas: $($u.Usuario)"
            }

            if ($u.Raiz) {
                $regUser = $u.Raiz -replace '^Registry::HKEY_USERS', 'HKU'
                & reg.exe export "$regUser\Software\Microsoft\Office" (Join-Path $destino 'HKCU_Office.reg') /y 2>&1 | Out-Null
            }

            $locais = 'Documents','Desktop','OneDrive*','AppData\Local\Microsoft\Outlook','AppData\Roaming\Microsoft\Outlook' |
                      ForEach-Object { Join-Path $u.Caminho $_ }
            $usuarioAtual = $u.Usuario
            $listaPst += Get-ChildItem -Path $locais -Filter *.pst -Recurse -File -ErrorAction SilentlyContinue |
                         Select-Object @{n='Usuario';e={$usuarioAtual}}, FullName, @{n='TamanhoMB';e={[math]::Round($_.Length/1MB,1)}}, LastWriteTime
        }
        if ($listaPst) {
            $listaPst | Export-Csv (Join-Path $PastaTrabalho 'PSTs_encontrados.csv') -NoTypeInformation -Encoding UTF8
            Write-Host "  PSTs encontrados (NAO foram copiados, so listados - copie antes de seguir):" -ForegroundColor Yellow
            $listaPst | ForEach-Object { Write-Host "    - [$($_.Usuario)] $($_.FullName) ($($_.TamanhoMB) MB)" -ForegroundColor Yellow }
        } else {
            Write-Host "  Nenhum PST local encontrado."
        }

        Write-Host ""
        Write-Host "  O Office sera removido por completo desta maquina." -ForegroundColor Yellow
        if (-not $PreservarConfigUsuario) {
            Write-Host "  As configuracoes do Office de todos os usuarios (inclusive perfil do Outlook) tambem serao apagadas." -ForegroundColor Yellow
        }
        if ($RemoverTeams -and $infoTeams.Existe) {
            Write-Host "  O Teams tambem sera removido de todos os usuarios (classico, novo e instalador de maquina)." -ForegroundColor Yellow
        } elseif ($infoTeams.Existe) {
            Write-Host "  O Teams FICA instalado." -ForegroundColor Cyan
        }
        if ($RemoverOneDrive -and $infoOneDrive.Existe) {
            Write-Host "  O aplicativo do OneDrive tambem sera removido de todos os usuarios. Os ARQUIVOS ficam na pasta OneDrive" -ForegroundColor Yellow
            Write-Host "  de cada usuario e na nuvem, mas arquivos 'somente online' deixam de abrir no PC ate instalar o OneDrive de novo." -ForegroundColor Yellow
        } elseif ($infoOneDrive.Existe) {
            Write-Host "  O OneDrive FICA instalado." -ForegroundColor Cyan
        }
        if (-not $ChamadoPeloMenu -and -not ($RemoverTeams -or $RemoverOneDrive) -and ($infoTeams.Existe -or $infoOneDrive.Existe)) {
            Write-Host "  (Para remover tambem o Teams ou o OneDrive, use o 0-Abrir.bat, opcao 2.)"
        }
        if ($script:EmAndamento) {
            Write-Host "  ATENCAO: ha instalacao em andamento (P08). O ideal e reiniciar e rodar de novo." -ForegroundColor Yellow
        }
        $resp = Read-Host "  Digite SIM para continuar"
        if ($resp -ne 'SIM') { Write-Host "  Cancelado. Nada foi removido."; return }

        # P21: desinstaladores usam a TEMP do processo; ela precisa estar na mesma unidade do Office
        if ($tempEmOutraUnidade) {
            $tempLocal = Join-Path $PastaTrabalho 'temp'
            New-Item $tempLocal -ItemType Directory -Force | Out-Null
            $env:TEMP = $tempLocal; $env:TMP = $tempLocal
            Write-Host "  TEMP desta remocao: $tempLocal (P21)"
        }

        # ======================================================== 3. FECHAR APPS
        Write-Etapa "3. Fechando aplicativos do Office (inclusive Teams e Outlook novo)"
        Fechar-AppsOffice

        # ======================================================== 4. CHAVES DE PRODUTO
        Write-Etapa "4. Removendo chaves de produto do Office"
        if (-not $licOffice) { Write-Host "  Nenhuma chave do Office instalada." }
        foreach ($l in $licOffice) {
            try {
                Invoke-CimMethod -InputObject $l -MethodName UninstallProductKey -ErrorAction Stop | Out-Null
                Write-Host "  [REMOVIDO] $($l.Name) (final $($l.PartialProductKey))" -ForegroundColor Green
            } catch {
                Write-Host "  [FALHA]    $($l.Name) - $($_.Exception.Message)" -ForegroundColor Red
            }
        }

        # ======================================================== 5. DESINSTALAÇÃO
        Write-Etapa "5. Desinstalando (pode levar varios minutos - nao feche a janela)"

        # 5a. Click-to-Run (2013 a Microsoft 365)
        $c2rIniciado = $false
        foreach ($e in @(Get-EntradasOffice | Where-Object { $_.UninstallString -match 'OfficeClickToRun\.exe' })) {
            if (-not (Test-Path $e.PSPath)) { continue }   # já saiu junto com outro produto
            if ($e.UninstallString -match '^\s*"([^"]+)"\s*(.*)$') {
                if (-not (Test-Path -LiteralPath $Matches[1])) { Write-Host "  Desinstalador do C2R nao existe mais: $($e.DisplayName) (limpeza forcada adiante)"; continue }
                Write-Host "  Removendo [C2R]: $($e.DisplayName)"
                $c2rIniciado = $true
                $proc = Start-Process -FilePath $Matches[1] -ArgumentList "$($Matches[2]) DisplayLevel=False" -Wait -PassThru
                Write-Host "  Codigo de saida: $($proc.ExitCode)"; if ($proc.ExitCode -in 3010, 1641) { $script:PedeReinicio += 'o desinstalador do Office pediu' }
            }
        }

        # 5b. MSI (2007 a 2016, inclusive Mondo)
        foreach ($e in @(Get-EntradasOffice | Where-Object { $_.UninstallString -match 'Office Setup Controller\\setup\.exe' })) {
            if (-not (Test-Path $e.PSPath)) { continue }
            if ($e.UninstallString -match '^\s*"([^"]+)"\s*/uninstall\s+(\S+)') {
                $setupExe = $Matches[1]; $produto = $Matches[2]
                if (-not (Test-Path -LiteralPath $setupExe)) { Write-Host "  Setup do Office MSI nao existe mais: $($e.DisplayName) (limpeza pelo Windows Installer adiante)"; continue }
                $xml = Join-Path $PastaTrabalho "uninstall-$produto.xml"
                @"
<Configuration Product="$produto">
  <Display Level="none" CompletionNotice="no" SuppressModal="yes" AcceptEula="yes" />
  <Setting Id="SETUP_REBOOT" Value="Never" />
</Configuration>
"@ | Set-Content -Path $xml -Encoding UTF8
                Write-Host "  Removendo [MSI]: $($e.DisplayName)"
                $proc = Start-Process -FilePath $setupExe -ArgumentList "/uninstall $produto /config `"$xml`"" -Wait -PassThru
                Write-Host "  Codigo de saida: $($proc.ExitCode)"; if ($proc.ExitCode -in 3010, 1641) { $script:PedeReinicio += 'o desinstalador do Office pediu' }
            }
        }

        # 5c. Microsoft Store (instalado e provisionado)
        foreach ($s in $store) {
            try {
                Remove-AppxPackage -Package $s.PackageFullName -AllUsers -ErrorAction Stop
                Write-Host "  [REMOVIDO] Store: $($s.Name)" -ForegroundColor Green
            } catch {
                Write-Host "  [FALHA]    Store: $($s.Name) - $($_.Exception.Message)" -ForegroundColor Red
            }
        }
        foreach ($s in $storeProv) {
            try {
                Remove-AppxProvisionedPackage -Online -PackageName $s.PackageName -ErrorAction Stop | Out-Null
                Write-Host "  [REMOVIDO] Store (provisionado): $($s.DisplayName)" -ForegroundColor Green
            } catch {
                Write-Host "  [FALHA]    Store (provisionado): $($s.DisplayName) - $($_.Exception.Message)" -ForegroundColor Red
            }
        }

        # aguarda o Click-to-Run terminar (até 40 min), só se algum desinstalador do C2R chegou a rodar.
        # P29: Office de fábrica com vários idiomas passa fácil de 20 min; não é travamento.
        $limite = if ($c2rIniciado) { (Get-Date).AddMinutes(40) } else { Get-Date }
        $inicioEspera = Get-Date
        while ((Get-ProdutosC2R) -and (Get-Date) -lt $limite) {
            $min = [int]((Get-Date) - $inicioEspera).TotalMinutes
            Write-Host "  Aguardando conclusao da desinstalacao... ($min min$(if ($min -ge 10) { ' - com varios idiomas pode passar de 20 min, e normal' }))"
            Start-Sleep -Seconds 15
        }
        if (Get-ProdutosC2R) {
            Write-Host "  O desinstalador nao concluiu. Seguindo com a limpeza forcada." -ForegroundColor Yellow
            $c2rKey = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun' -ErrorAction SilentlyContinue
            if ($c2rKey.PackageGUID -and $c2rKey.InstallPath) {
                $integrator = Join-Path $c2rKey.InstallPath 'root\Integration\Integrator.exe'
                if (Test-Path $integrator) {
                    Write-Host "  Removendo integracao com o Windows (associacoes de arquivo, extensoes)..."
                    Start-Process -FilePath $integrator -Wait -ArgumentList "/U /Extension PackageRoot=`"$($c2rKey.InstallPath)\root`" PackageGUID=$($c2rKey.PackageGUID)"
                }
            }
        } else {
            Write-Host "  Desinstalacao concluida." -ForegroundColor Green
        }

        Fechar-AppsOffice -IncluirServico
        foreach ($nomeSvc in 'ClickToRunSvc', 'OfficeSvc') { Remove-Servico $nomeSvc }

        # 5d. Windows Installer: o que sobrou do Office (componentes ocultos, idiomas, produtos quebrados)
        Write-Etapa "5d. Windows Installer: produtos do Office que sobraram"
        Remove-ProdutosInstaller @(Get-ProdutosInstallerOffice)
    }

    # ============================================================ 5e/5f. TEAMS E ONEDRIVE (só se marcados)
    if (-not $SomenteOrfaos) {
        if ($RemoverTeams) {
            Write-Etapa "5e. Teams (marcado para remover)"
            if ($infoTeams.Existe -or -not $SomenteVerificar) { Remove-Teams (Get-InfoTeams) } else { Write-Host "  Nada do Teams encontrado." }
        }
        if ($RemoverOneDrive) {
            Write-Etapa "5f. OneDrive (marcado para remover - os arquivos ficam)"
            if ($infoOneDrive.Existe -or -not $SomenteVerificar) { Remove-OneDrive (Get-InfoOneDrive) } else { Write-Host "  Nada do OneDrive encontrado." }
        }
    }

    # ============================================================ 6. LIMPEZA / VERIFICAÇÃO
    if (-not $SomenteOrfaos -and -not $ManterOffice) {
        Write-Etapa "6. $(if ($SomenteVerificar) { 'Sobras encontradas' } else { 'Limpeza de sobras' })"

        if ($SomenteVerificar) {
            $caminhosOrfaos = @($entradasOrfas | ForEach-Object { $_.Caminho })
            if (Get-ProdutosC2R) { Write-Host "  [EXISTE]   Produtos C2R registrados: $(Get-ProdutosC2R)" -ForegroundColor Yellow; $script:Pendencias++ }
            if ($licOffice)      { Write-Host "  [EXISTE]   $($licOffice.Count) chave(s) do Office no licenciamento" -ForegroundColor Yellow; $script:Pendencias++ }
            if ($store -or $storeProv) { Write-Host "  [EXISTE]   Office da Microsoft Store" -ForegroundColor Yellow; $script:Pendencias++ }
            foreach ($nomeSvc in 'ClickToRunSvc', 'OfficeSvc') { Remove-Servico $nomeSvc }
            Get-EntradasOffice | Where-Object { $caminhosOrfaos -notcontains $_.PSPath } | ForEach-Object {
                Write-Host "  [EXISTE]   Programas e Recursos: $($_.DisplayName)" -ForegroundColor Yellow; $script:Pendencias++
            }
            foreach ($o in $entradasOrfas) { Write-Host "  [ORFAO]    Aplicativos: $($o.Nome)" -ForegroundColor Yellow; $script:Pendencias++ }
            foreach ($p in @($produtosMsi | Where-Object { Test-PodeRemoverProdutoInstaller $_ $versoesProtegidas })) {
                $rotulo = if ($p.Motivo) { 'ORFAO' } else { 'EXISTE' }
                Write-Host "  [$rotulo]$(' ' * (9 - $rotulo.Length)) Windows Installer: $($p.Nome) $($p.Codigo)" -ForegroundColor Yellow; $script:Pendencias++
            }
        }

        # --- licencas do Office no licenciamento do Windows, com ou sem chave (P11, P25)
        $skusSpp = @(Get-SkusOfficeSpp)
        if ($SomenteVerificar) {
            if ($skusSpp) { Write-Host "  [EXISTE]   $($skusSpp.Count) licenca(s) do Office no licenciamento do Windows" -ForegroundColor Yellow; $script:Pendencias++ }
        } elseif ($skusSpp) { Remove-LicencasOfficeSpp }

        # --- tarefas agendadas (as do Office, as da lista do OffScrub da Microsoft e as de ativação não oficial)
        $nomesTarefas = 'FF_INTEGRATEDstreamSchedule', 'FF_INTEGRATEDUPDATEDETECTION', 'C2RAppVLoggingStart',
                        'Office 15 Subscription Heartbeat', 'Office Background Streaming', 'Office Subscription Maintenance'
        $tarefas = @()
        $tarefas += Get-ScheduledTask -TaskPath '\Microsoft\Office\' -ErrorAction SilentlyContinue
        $tarefas += Get-ScheduledTask -ErrorAction SilentlyContinue | Where-Object {
            $_.TaskName -like 'Activation-*' -or $nomesTarefas -contains $_.TaskName -or
            $_.TaskName -like 'Microsoft Office 15 Sync Maintenance*'
        }
        foreach ($t in ($tarefas | Where-Object { $_ } | Sort-Object TaskPath, TaskName -Unique)) {
            if ($SomenteVerificar) {
                Write-Host "  [EXISTE]   Tarefa $($t.TaskPath)$($t.TaskName)" -ForegroundColor Yellow; $script:Pendencias++
            } else {
                try {
                    Unregister-ScheduledTask -TaskName $t.TaskName -TaskPath $t.TaskPath -Confirm:$false -ErrorAction Stop
                    Write-Host "  [REMOVIDO] Tarefa $($t.TaskPath)$($t.TaskName)" -ForegroundColor Green
                } catch {
                    Write-Host "  [FALHA]    Tarefa $($t.TaskName) - $($_.Exception.Message)" -ForegroundColor Red; $script:Pendencias++
                }
            }
        }

        # --- pastas do sistema. Com Access Runtime/ACE na máquina, "Microsoft Office" fica (os arquivos dele moram lá):
        #     saem só as partes do Click-to-Run e a DLL de ativação não oficial (Ohook).
        $pastasOffice = @()
        foreach ($pf in @($env:ProgramFiles, ${env:ProgramFiles(x86)})) {
            if (-not $pf) { continue }
            if ($protegidos) {
                $pastasOffice += "$pf\Microsoft Office\PackageManifests", "$pf\Microsoft Office\PackageSunrisePolicies"
                $pastasOffice += @(Get-ChildItem -Path "$pf\Microsoft Office\root\vfs\System*\sppc*.dll" -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName })
            } else {
                $pastasOffice += "$pf\Microsoft Office"
            }
        }
        if ($protegidos) {
            Write-Host "  A pasta 'Microsoft Office' e o registro do Office $(($versoesProtegidas | ForEach-Object { "$_.0" }) -join ', ') ficam, por causa do Access/ACE (protegido)." -ForegroundColor Cyan
        }
        $pastasOffice | ForEach-Object { Remover-Caminho $_ }
        @(
            "$env:ProgramFiles\Microsoft Office 15",
            "${env:ProgramFiles(x86)}\Microsoft Office 15",
            "$env:ProgramFiles\Microsoft Office 16",
            "${env:ProgramFiles(x86)}\Microsoft Office 16",
            "$env:CommonProgramFiles\Microsoft Shared\ClickToRun",
            "$env:ProgramData\Microsoft\ClickToRun",
            "$env:ProgramData\Microsoft\Office\ClickToRunPackageLocker",
            "$env:ProgramData\Microsoft\Office\FFPackageLocker",
            "$env:ProgramData\Microsoft\Office\FFStatePBLocker",
            "$env:ProgramData\Microsoft\Office\Heartbeat",
            "$env:ProgramData\Microsoft\Office\Licenses",
            "$env:ProgramFiles\Activation-Renewal",
            "$env:ProgramData\Activation-Renewal"
        ) | ForEach-Object { Remover-Caminho $_ }

        # --- registro da máquina
        $registroHKLM = @(
            'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun',
            'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\ClickToRun',
            'HKLM:\SOFTWARE\Microsoft\Office\ClickToRunStore',
            'HKLM:\SOFTWARE\Microsoft\AppVISV',
            'HKLM:\SOFTWARE\Microsoft\OfficeSoftwareProtectionPlatform',
            "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\SoftwareProtectionPlatform\$OfficeAppId",
            # Mesma coisa na conta do servico de licenciamento (Servico de Rede)
            "Registry::HKEY_USERS\S-1-5-20\Software\Microsoft\Windows NT\CurrentVersion\SoftwareProtectionPlatform\$OfficeAppId",
            "Registry::HKEY_USERS\S-1-5-20\Software\Microsoft\Windows NT\CurrentVersion\SoftwareProtectionPlatform\Policies\$OfficeAppId",
            'HKLM:\SOFTWARE\Classes\CLSID\{2027FC3B-CF9D-4ec7-A823-38BA308625CC}'
        )
        foreach ($v in $VersoesReg) {
            if ($versoesProtegidas -contains [int]$v.Split('.')[0]) {
                # Access Runtime / ACE guardam a configuração aqui (Access Connectivity Engine): só sai a parte de licença
                foreach ($base in "HKLM:\SOFTWARE\Microsoft\Office\$v", "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\$v") {
                    $registroHKLM += "$base\ClickToRun", "$base\Common\Licensing", "$base\Common\OEM", "$base\Common\InstallRoot\Virtual"
                }
                continue
            }
            $registroHKLM += "HKLM:\SOFTWARE\Microsoft\Office\$v"
            $registroHKLM += "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\$v"
        }
        $registroHKLM | ForEach-Object { Remover-Caminho $_ }
        foreach ($nomeRun in 'Lync15', 'Lync16') { Remover-Valor 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Run' $nomeRun }

        # --- gancho de ativação não oficial (P14). Backup .reg antes.
        if (Test-Path $ifeo) {
            Remover-Caminho $ifeo -Backup
            if (-not $SomenteVerificar) {
                Write-Host "  Se o Windows tambem estava ativado por esse gancho, ele pode deixar de aparecer ativado. Avisar o responsavel." -ForegroundColor Yellow
            }
        }

        # --- entradas órfãs em Aplicativos (P04): recalcula, porque a limpeza acima pode ter apagado desinstaladores
        foreach ($o in @(Get-EntradasDesinstalacaoOrfas)) {
            if (-not $SomenteVerificar) { Remover-Caminho $o.Caminho -Backup }
        }

        # --- atalhos do menu Iniciar (todos os usuários)
        $menuIniciar = "$env:ProgramData\Microsoft\Windows\Start Menu\Programs"
        Get-ChildItem -LiteralPath $menuIniciar -ErrorAction SilentlyContinue | Where-Object {
            ($_.PSIsContainer -and $_.Name -match '^Microsoft Office') -or
            (-not $_.PSIsContainer -and $_.Name -match '^(Word|Excel|PowerPoint|Outlook|OneNote|Access|Publisher|Project|Visio|Skype for Business)( \d{4})?( \(.*\))?\.lnk$')
        } | ForEach-Object { Remover-Caminho $_.FullName }

        # --- por usuário (todos os perfis): licenças e identidade saem sempre (P12)
        foreach ($u in $PerfisInfo) {
            Remover-Caminho (Join-Path $u.Caminho 'AppData\Local\Microsoft\Office\Licenses')
            Remover-Caminho (Join-Path $u.Caminho 'AppData\Local\Microsoft\Office\16.0\Licensing')
            foreach ($pasta in 'Microsoft Office', 'Microsoft Office 15', 'Microsoft Office 16') { Remover-Caminho (Join-Path $u.Caminho $pasta) }
            if ($u.Raiz) {
                Remover-Caminho "$($u.Raiz)\Software\Microsoft\Office\ClickToRun"
                foreach ($v in '16.0', '15.0') {
                    Remover-Caminho "$($u.Raiz)\Software\Microsoft\Office\$v\Common\Licensing"
                    Remover-Caminho "$($u.Raiz)\Software\Microsoft\Office\$v\Common\Identity"
                    Remover-Caminho "$($u.Raiz)\Software\Microsoft\Office\$v\Registration"
                }
                foreach ($nomeRun in 'Lync15', 'Lync16') { Remover-Valor "$($u.Raiz)\Software\Microsoft\Windows\CurrentVersion\Run" $nomeRun }
                if (-not $PreservarConfigUsuario) {
                    foreach ($v in $VersoesReg) {
                        $k = "$($u.Raiz)\Software\Microsoft\Office\$v"
                        # O suplemento do Teams recria Office\16.0\WEF vazia a cada logon: chave sem nenhum valor nao e sobra
                        if ($SomenteVerificar -and -not (Test-ChaveComValores $k)) { continue }
                        Remover-Caminho $k
                    }
                }
            }
        }

        # --- credenciais do Office no Gerenciador de Credenciais (só do usuário que roda o script)
        $credenciais = @(& cmdkey.exe /list 2>$null | ForEach-Object {
            if ($_ -match '(?:Target|Destino):\s*(.*MicrosoftOffice1\d.*)$') { $Matches[1].Trim() }
        })
        foreach ($c in $credenciais) {
            if ($SomenteVerificar) {
                Write-Host "  [EXISTE]   Credencial $c (usuario $env:USERNAME)" -ForegroundColor Yellow; $script:Pendencias++
            } else {
                & cmdkey.exe "/delete:$c" 2>&1 | Out-Null
                Write-Host "  [REMOVIDO] Credencial $c (usuario $env:USERNAME)" -ForegroundColor Green
            }
        }
    }

    # ============================================================ 7. RELATÓRIO
    Write-Etapa "7. Relatorio"

    if (Get-Item 'HKLM:\SOFTWARE\Policies\Microsoft\Office\16.0\Common\OfficeUpdate' -ErrorAction SilentlyContinue) {
        Write-Host "  Ha politica forcando canal/atualizacao do Office (NAO removida - pode ser GPO/Intune legitimo):" -ForegroundColor Yellow
        Write-Host "    HKLM:\SOFTWARE\Policies\Microsoft\Office\16.0\Common\OfficeUpdate" -ForegroundColor Yellow
    }

    $hosts = Select-String -Path "$env:SystemRoot\System32\drivers\etc\hosts" -Pattern 'microsoft|office|kms|licensing' -ErrorAction SilentlyContinue |
             Where-Object { $_.Line.Trim() -notmatch '^#' }
    if ($hosts) {
        Write-Host "  Entradas suspeitas no arquivo hosts (revise manualmente):" -ForegroundColor Yellow
        $hosts | ForEach-Object { Write-Host "    $($_.Line)" -ForegroundColor Yellow }
    }

    $win = Get-CimInstance SoftwareLicensingProduct -Filter "ApplicationID='$WindowsAppId' AND PartialProductKey IS NOT NULL" -ErrorAction SilentlyContinue
    foreach ($w in $win) { Write-Host "  Windows      : $($w.Name) | $($w.Description)" }
    $kmsWin = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\SoftwareProtectionPlatform' -ErrorAction SilentlyContinue).KeyManagementServiceName
    if ($kmsWin) {
        Write-Host "  ATENCAO: o Windows aponta para o servidor KMS '$kmsWin'. Se a maquina nao for de dominio com KMS proprio, a ativacao do Windows tambem pode ser NAO oficial." -ForegroundColor Yellow
    }

    Write-Host ""
    if ($script:Pendencias -eq 0) {
        Write-Host "  RESULTADO: $(if ($ManterOffice) { 'concluido sem falhas.' } else { 'nenhuma sobra do Office encontrada.' })" -ForegroundColor Green
    } else {
        Write-Host "  RESULTADO: $($script:Pendencias) item(ns) ainda presentes ou com falha (ver acima)." -ForegroundColor Yellow
        if (-not $SomenteVerificar) {
            Write-Host "  Normal haver arquivos travados: reinicie e rode a remocao de novo para terminar." -ForegroundColor Yellow
        }
    }
    if ($script:ContBackup -or (Test-Path -LiteralPath $PastaRegistro)) {
        Write-Host "  Backup do registro apagado (.reg): $PastaRegistro"
    }
    Write-Host "  Log e backup: $PastaTrabalho"
    $terminou = $true
}
finally {
    [gc]::Collect()
    [gc]::WaitForPendingFinalizers()
    Start-Sleep -Seconds 2
    foreach ($h in $HivesCarregadas) {
        & reg.exe unload "HKU\$h" 2>&1 | Out-Null
        if ($LASTEXITCODE -ne 0) {
            Start-Sleep -Seconds 3
            [gc]::Collect(); [gc]::WaitForPendingFinalizers()
            & reg.exe unload "HKU\$h" 2>&1 | Out-Null
            if ($LASTEXITCODE -ne 0) {
                Write-Host "  ATENCAO: nao consegui liberar o registro do usuario (HKU\$h). REINICIE antes de esse usuario entrar, senao ele abre com perfil temporario." -ForegroundColor Red
                $script:PedeReinicio += 'o registro de um usuario ficou preso'
            }
        }
    }
    try { Stop-Transcript | Out-Null } catch { }
}

$motivo = @()
if (-not $SomenteVerificar -and -not $SomenteOrfaos -and -not $ManterOffice) {
    Write-Host ""
    if (-not $terminou) { Write-Host "A remocao parou no meio por um erro (ver acima). Rode de novo." -ForegroundColor Yellow }
    else {
        $motivo = @(Get-ReinicioPendente)
        if ($script:Pendencias) { $motivo += 'ha itens que nao sairam' }
        if ($motivo) { Write-Host "Reinicie antes de instalar o Office novo$(if ($ChamadoPeloMenu) { ' (opcao 5 do menu)' }): $($motivo -join '; ')." -ForegroundColor Yellow }
        else { Write-Host "Nao precisa reiniciar: pode instalar o Office novo agora." -ForegroundColor Green }
    }
}
if (-not $ChamadoPeloMenu) {
    if ($motivo) { if ((Read-Host "Reiniciar o computador agora? (S/N)") -match '^[sS]') { Restart-Computer -Force } }
    else { Read-Host "Pressione Enter para sair" }
}
