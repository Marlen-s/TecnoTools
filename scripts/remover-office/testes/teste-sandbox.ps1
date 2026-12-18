# Teste da limpeza de registros órfãos, DENTRO do Windows Sandbox (abrir pelo sandbox-orfaos.wsb).
# Cria registros falsos de uma instalação quebrada do Office, roda o script e confere o resultado.
# NUNCA rodar fora do Sandbox: cria chaves falsas no registro da máquina.

if ($env:USERNAME -ne 'WDAGUtilityAccount') {
    Write-Host 'Este teste so roda dentro do Windows Sandbox (sandbox-orfaos.wsb).' -ForegroundColor Red
    return
}

$script = 'C:\office-remover\remover-office.ps1'
$env:OFFICE_REMOVER_SO_FUNCOES = '1'; . $script; Remove-Item Env:\OFFICE_REMOVER_SO_FUNCOES

$ud   = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Installer\UserData\S-1-5-18'
$unin = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall'

function New-ProdutoFalso([string]$Codigo, [string]$Nome, [string]$Pacote) {
    $c = ConvertTo-CodigoCompactado $Codigo
    New-Item "HKLM:\SOFTWARE\Classes\Installer\Products\$c" -Force | Out-Null
    Set-ItemProperty "HKLM:\SOFTWARE\Classes\Installer\Products\$c" ProductName $Nome
    New-Item "HKLM:\SOFTWARE\Classes\Installer\Features\$c" -Force | Out-Null
    New-Item "$ud\Products\$c\InstallProperties" -Force | Out-Null
    Set-ItemProperty "$ud\Products\$c\InstallProperties" DisplayName $Nome
    Set-ItemProperty "$ud\Products\$c\InstallProperties" LocalPackage $Pacote
    New-Item "$unin\$Codigo" -Force | Out-Null
    Set-ItemProperty "$unin\$Codigo" DisplayName $Nome
    Set-ItemProperty "$unin\$Codigo" UninstallString "MsiExec.exe /X$Codigo"
    Set-ItemProperty "$unin\$Codigo" SystemComponent 1 -Type DWord
    return $c
}

# ---------------------------------------------------------------- 1. instalação quebrada falsa
Write-Host '==== 1. Criando registros falsos de Office quebrado ====' -ForegroundColor Cyan
$codP01 = '{90160000-008C-0000-1000-0000000FF1CE}'   # componente oculto do C2R, sem C2R (P01)
$codP03 = '{90160000-0011-0000-1000-0000000FF1CE}'   # ProPlus 2016 MSI com registro pela metade (P03): sai
$codAvi = '{90160000-0012-0000-1000-0000000FF1CE}'   # Standard 2016 completo, só sem o .msi em cache: só aviso, fica
$codAce = '{90160000-00D1-0409-1000-0000000FF1CE}'   # Access Database Engine: tem que continuar (protegido)

New-Item 'C:\Windows\Installer' -ItemType Directory -Force | Out-Null
Set-Content 'C:\Windows\Installer\teste-p01.msi' 'arquivo falso'
$pP01 = New-ProdutoFalso $codP01 'Office 16 Click-to-Run Extensibility Component' 'C:\Windows\Installer\teste-p01.msi'
$pP03 = New-ProdutoFalso $codP03 'Microsoft Office Professional Plus 2016' 'C:\Windows\Installer\nao-existe.msi'
Remove-Item "$ud\Products\$pP03" -Recurse -Force   # deixa o registro pela metade
$pAvi = New-ProdutoFalso $codAvi 'Microsoft Office Standard 2016' 'C:\Windows\Installer\nao-existe-std.msi'
$pAce = New-ProdutoFalso $codAce 'Microsoft Access database engine 2016 (English)' 'C:\Windows\Installer\nao-existe-ace.msi'

# referências soltas: UpgradeCodes (some a chave inteira) e Components (a chave fica com o outro produto)
$upg = ConvertTo-CodigoCompactado '{20160000-008C-0000-1000-0000000FF1CE}'
New-Item "HKLM:\SOFTWARE\Classes\Installer\UpgradeCodes\$upg" -Force | Out-Null
Set-ItemProperty "HKLM:\SOFTWARE\Classes\Installer\UpgradeCodes\$upg" $pP01 ''
$comp = ConvertTo-CodigoCompactado '{11111111-2222-3333-4444-555555555555}'
$outro = 'ABCDEF0123456789ABCDEF0123456789'
New-Item "$ud\Components\$comp" -Force | Out-Null
Set-ItemProperty "$ud\Components\$comp" $pP01 'C:\Program Files\Microsoft Office\root\falso.dll'
Set-ItemProperty "$ud\Components\$comp" $outro 'C:\OutroPrograma\arquivo.dll'

# entrada de Aplicativos com desinstalador que não existe (P04)
New-Item "$unin\O365ProPlusRetail - pt-br" -Force | Out-Null
Set-ItemProperty "$unin\O365ProPlusRetail - pt-br" DisplayName 'Microsoft 365 Apps para Grandes Empresas - pt-br'
Set-ItemProperty "$unin\O365ProPlusRetail - pt-br" UninstallString '"C:\Program Files\Common Files\Microsoft Shared\ClickToRun\OfficeClickToRun.exe" scenario=install scenariosubtype=ARP productstoremove=O365ProPlusRetail.16_pt-br_x-none'

# sobras do Click-to-Run sem produto (P06/P07)
New-Item 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun' -Force | Out-Null
New-Item 'C:\ProgramData\Microsoft\ClickToRun\{9AC08E99-230B-47E8-9721-4577B7F124EA}' -ItemType Directory -Force | Out-Null
Set-Content 'C:\ProgramData\Microsoft\ClickToRun\{9AC08E99-230B-47E8-9721-4577B7F124EA}\cache.txt' 'falso'
Write-Host '  Pronto.'

# ---------------------------------------------------------------- 2. verificar e limpar
Write-Host ''
Write-Host '==== 2. Verificar (deve listar [ORFAO] P01, P03 (2x), P04, P06 e o ACE como [PROTEGIDO]) ====' -ForegroundColor Cyan
& powershell.exe -NoProfile -ExecutionPolicy Bypass -File $script -SomenteVerificar -ChamadoPeloMenu
Write-Host ''
Write-Host '==== 3. Limpar so registros orfaos (digite SIM quando pedir) ====' -ForegroundColor Cyan
& powershell.exe -NoProfile -ExecutionPolicy Bypass -File $script -SomenteOrfaos -ChamadoPeloMenu

# ---------------------------------------------------------------- 3. conferir
$falhas = 0
function Confere([string]$Texto, [bool]$Ok) {
    if ($Ok) { Write-Host "  [PASSOU] $Texto" -ForegroundColor Green }
    else { Write-Host "  [FALHOU] $Texto" -ForegroundColor Red; $script:falhas++ }
}
Write-Host ''
Write-Host '==== 4. Conferencia ====' -ForegroundColor Cyan
Confere 'P01 saiu de Classes\Installer\Products' (-not (Test-Path "HKLM:\SOFTWARE\Classes\Installer\Products\$pP01"))
Confere 'P01 saiu de Features' (-not (Test-Path "HKLM:\SOFTWARE\Classes\Installer\Features\$pP01"))
Confere 'P01 saiu de UserData' (-not (Test-Path "$ud\Products\$pP01"))
Confere 'P01 saiu de Uninstall' (-not (Test-Path "$unin\$codP01"))
Confere 'UpgradeCode do P01 removido (chave vazia apagada)' (-not (Test-Path "HKLM:\SOFTWARE\Classes\Installer\UpgradeCodes\$upg"))
$valoresComp = (Get-Item "$ud\Components\$comp" -ErrorAction SilentlyContinue).Property
Confere 'Componente: referencia ao P01 removida' ($valoresComp -notcontains $pP01)
Confere 'Componente: referencia do outro programa mantida' ($valoresComp -contains $outro)
Confere 'P03 (registro pela metade) removido' (-not (Test-Path "HKLM:\SOFTWARE\Classes\Installer\Products\$pP03") -and -not (Test-Path "$unin\$codP03"))
Confere 'P03 so com .msi em cache apagado foi mantido (so aviso)' ((Test-Path "HKLM:\SOFTWARE\Classes\Installer\Products\$pAvi") -and (Test-Path "$ud\Products\$pAvi"))
Confere 'ACE protegido continua registrado' ((Test-Path "HKLM:\SOFTWARE\Classes\Installer\Products\$pAce") -and (Test-Path "$unin\$codAce"))
Confere 'P04 (Aplicativos sem desinstalador) removido' (-not (Test-Path "$unin\O365ProPlusRetail - pt-br"))
Confere 'P06 chave ClickToRun sem produto removida' (-not (Test-Path 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun'))
Confere 'P07 cache do Click-to-Run removido' (-not (Test-Path 'C:\ProgramData\Microsoft\ClickToRun'))
$pasta = Get-ChildItem 'C:\Temp' -Directory -Filter 'Orfaos-Office-*' | Sort-Object LastWriteTime -Descending | Select-Object -First 1
$regs = @(Get-ChildItem (Join-Path $pasta.FullName 'Registro') -Filter *.reg -ErrorAction SilentlyContinue)
Confere "Backup .reg gerado ($($regs.Count) arquivos)" ($regs.Count -ge 5)

# ---------------------------------------------------------------- 4. desfazer pelo backup
Write-Host ''
Write-Host '==== 5. Restaurando pelo backup .reg (prova que da para desfazer) ====' -ForegroundColor Cyan
foreach ($r in $regs) { & reg.exe import $r.FullName 2>&1 | Out-Null }
Confere 'P01 voltou para Products' (Test-Path "HKLM:\SOFTWARE\Classes\Installer\Products\$pP01")
Confere 'P04 voltou para Uninstall' (Test-Path "$unin\O365ProPlusRetail - pt-br")
Confere 'Referencia do P01 voltou no componente' ((Get-Item "$ud\Components\$comp").Property -contains $pP01)
Confere 'UpgradeCode do P01 voltou' (Test-Path "HKLM:\SOFTWARE\Classes\Installer\UpgradeCodes\$upg")

Write-Host ''
if ($falhas -eq 0) { Write-Host 'RESULTADO DO TESTE: tudo passou.' -ForegroundColor Green }
else { Write-Host "RESULTADO DO TESTE: $falhas falha(s). Tire print desta tela." -ForegroundColor Red }
