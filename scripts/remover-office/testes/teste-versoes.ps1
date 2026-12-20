# Teste do removedor com Office de verdade, DENTRO do Windows Sandbox (abrir pelo sandbox-versoes.wsb).
# Para cada versao: instala (ODT da Microsoft, sem licenca) -> Verificar -> remove -> Verificar de novo.
# Relatorio e logs ficam em C:\tt (= C:\Temp\tt-sandbox na maquina), que sobrevive ao fechar o Sandbox.
# Office 2016 MSI: coloque a midia (pasta com setup.exe) em C:\Temp\tt-sandbox\msi2016 antes de abrir.
# Leva de 1 a 3 horas. NUNCA rodar fora do Sandbox: instala e remove Office.

param([string[]]$Casos)   # vazio = todos; ex.: -Casos LTSC2021,Mondo

if ($env:USERNAME -ne 'WDAGUtilityAccount') {
    Write-Host 'Este teste so roda dentro do Windows Sandbox (sandbox-versoes.wsb).' -ForegroundColor Red
    return
}

$remover = 'C:\office-remover\remover-office.ps1'
$saida   = 'C:\tt'
$stamp   = Get-Date -Format 'yyyyMMdd-HHmm'
$logs    = Join-Path $saida "versoes-$stamp"
$odt     = Join-Path $env:TEMP 'odt\setup.exe'
New-Item $logs -ItemType Directory -Force | Out-Null

$todos = @(
    @{ Nome = 'MSI2016';    Msi = (Join-Path $saida 'msi2016') }
    @{ Nome = 'LTSC2021';   Canal = 'PerpetualVL2021'; Produtos = 'ProPlus2021Volume', 'VisioPro2021Volume', 'ProjectPro2021Volume' }
    @{ Nome = 'LTSC2024';   Canal = 'PerpetualVL2024'; Produtos = 'ProPlus2024Volume' }
    @{ Nome = '2019';       Canal = 'PerpetualVL2019'; Produtos = 'ProPlus2019Volume' }
    @{ Nome = '2016Varejo'; Canal = 'Current';         Produtos = 'ProPlusRetail' }
    @{ Nome = 'Mondo';      Canal = 'Current';         Produtos = 'MondoVolume' }
)
$lista = @($todos | Where-Object { -not $Casos -or $Casos -contains $_.Nome })

# Roda o removedor num processo novo, respondendo SIM a confirmacao (e Enter ao resto: nunca reinicia)
$wrap = Join-Path $env:TEMP 'rodar-remover.ps1'
@"
param([string]`$Modo)
function global:Read-Host { param(`$Prompt) if (`$Prompt -match 'SIM') { Write-Host "`$Prompt : SIM"; 'SIM' } else { Write-Host "`$Prompt :"; '' } }
`$p = @{ ChamadoPeloMenu = `$true; PastaBase = '$saida\backup' }
if (`$Modo) { `$p[`$Modo] = `$true }
& '$remover' @p
"@ | Set-Content $wrap -Encoding UTF8

function Invoke-Remover([string]$Modo, [string]$Log) {
    $extra = if ($Modo) { @('-Modo', $Modo) } else { @() }   # -Modo '' vazio quebra o -File
    & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $wrap @extra *> $Log
    $r = Select-String -Path $Log -Pattern 'RESULTADO: (.*)' | Select-Object -Last 1
    if (-not $r) { return 'sem RESULTADO (ver log)' }
    return $r.Matches[0].Groups[1].Value.Trim()
}

function Get-OfficeInstalado {
    $c2r = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration' -ErrorAction SilentlyContinue).ProductReleaseIds
    $msi = @(Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*', 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*' -ErrorAction SilentlyContinue |
             Where-Object { $_.UninstallString -match 'Office Setup Controller' } | ForEach-Object { $_.DisplayName })
    (@($c2r) + $msi | Where-Object { $_ }) -join ', '
}

function Install-Caso([hashtable]$Caso, [string]$Log) {
    if ($Caso.Msi) {
        $setup = Join-Path $Caso.Msi 'setup.exe'
        if (-not (Test-Path $setup)) { return "pulado: sem midia em $($Caso.Msi)" }
        # o produto da midia (ex.: Mondo, ProPlus) esta no config.xml da pasta *.WW
        $ww = Get-ChildItem $Caso.Msi -Directory -Filter '*.WW' | Where-Object { Test-Path (Join-Path $_.FullName 'config.xml') } | Select-Object -First 1
        if (-not $ww) { return 'pulado: midia sem pasta *.WW\config.xml' }
        $prod = ([xml](Get-Content (Join-Path $ww.FullName 'config.xml'))).Configuration.Product
        $cfg = Join-Path $env:TEMP 'msi-config.xml'
        "<Configuration Product=`"$prod`"><Display Level=`"none`" CompletionNotice=`"no`" SuppressModal=`"yes`" AcceptEula=`"yes`" /><Setting Id=`"SETUP_REBOOT`" Value=`"Never`" /></Configuration>" |
            Set-Content $cfg -Encoding UTF8
        $p = Start-Process $setup -ArgumentList "/config `"$cfg`"" -Wait -PassThru
        "MSI $prod saida $($p.ExitCode)" | Out-File $Log
    } else {
        $prods = ($Caso.Produtos | ForEach-Object { "<Product ID=`"$_`"><Language ID=`"pt-br`" /></Product>" }) -join ''
        $cfg = Join-Path $env:TEMP "odt-$($Caso.Nome).xml"
        "<Configuration><Add OfficeClientEdition=`"64`" Channel=`"$($Caso.Canal)`">$prods</Add><Updates Enabled=`"FALSE`" /><Display Level=`"None`" AcceptEULA=`"TRUE`" /><Logging Level=`"Standard`" Path=`"$logs\odt-$($Caso.Nome)`" /></Configuration>" |
            Set-Content $cfg -Encoding UTF8
        $p = Start-Process $odt -ArgumentList "/configure `"$cfg`"" -Wait -PassThru
        "ODT $($Caso.Produtos -join ',') saida $($p.ExitCode)" | Out-File $Log
    }
    $inst = Get-OfficeInstalado
    if (-not $inst) { return "FALHOU a instalacao (saida $($p.ExitCode))" }
    return "ok: $inst"
}

# ODT (Office Deployment Tool) direto da Microsoft, com assinatura conferida
if (-not (Test-Path $odt)) {
    New-Item (Split-Path $odt) -ItemType Directory -Force | Out-Null
    try { Invoke-WebRequest 'https://officecdn.microsoft.com/pr/wsus/setup.exe' -OutFile $odt -UseBasicParsing } catch { }
    $sig = Get-AuthenticodeSignature $odt -ErrorAction SilentlyContinue
    if (-not $sig -or $sig.Status -ne 'Valid' -or $sig.SignerCertificate.Subject -notmatch 'O=Microsoft Corporation') {
        Remove-Item $odt -Force -ErrorAction SilentlyContinue
        Write-Host 'Nao consegui baixar a ODT da Microsoft (sem internet?). So o caso MSI vai rodar.' -ForegroundColor Yellow
    }
}

$linhas = @()
foreach ($c in $lista) {
    $n = $c.Nome
    Write-Host ''
    Write-Host "==== $n ====" -ForegroundColor Cyan
    if (-not $c.Msi -and -not (Test-Path $odt)) { $linhas += "$n | pulado: sem ODT"; continue }
    if (Get-OfficeInstalado) {
        $linhas += "$n | pulado: ainda ha Office de antes ($(Get-OfficeInstalado))"; continue
    }
    $t = Get-Date
    Write-Host '  instalando...'
    $inst = Install-Caso $c (Join-Path $logs "$n-1-instalar.txt")
    Write-Host "  $inst"
    if ($inst -notlike 'ok:*') { $linhas += "$n | $inst"; continue }
    Write-Host '  verificar antes...'
    $antes = Invoke-Remover 'SomenteVerificar' (Join-Path $logs "$n-2-verificar-antes.txt")
    Write-Host '  removendo...'
    $rem = Invoke-Remover '' (Join-Path $logs "$n-3-remover.txt")
    Write-Host '  verificar depois...'
    $depois = Invoke-Remover 'SomenteVerificar' (Join-Path $logs "$n-4-verificar-depois.txt")
    $sobrou = Get-OfficeInstalado
    $ok = ($depois -like 'nenhuma sobra*') -and -not $sobrou
    $min = [int]((Get-Date) - $t).TotalMinutes
    $linhas += "$n | $(if ($ok) { 'PASSOU' } else { 'FALHOU' }) | $min min | instalado: $($inst -replace '^ok: ') | antes: $antes | remocao: $rem | depois: $depois$(if ($sobrou) { " | ainda instalado: $sobrou" })"
    Write-Host "  $($linhas[-1])" -ForegroundColor $(if ($ok) { 'Green' } else { 'Red' })
}

$rel = Join-Path $saida "relatorio-versoes-$stamp.txt"
@("Teste de versoes do Office - $stamp", "Logs: $logs", '') + $linhas | Set-Content $rel -Encoding UTF8
Write-Host ''
Write-Host '==== RESUMO ====' -ForegroundColor Cyan
$linhas | ForEach-Object { Write-Host "  $_" }
Write-Host ''
Write-Host "Relatorio: $rel (na maquina: C:\Temp\tt-sandbox)" -ForegroundColor Cyan
