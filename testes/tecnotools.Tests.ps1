# Testes do tecnotools.ps1: o proprio arquivo, o catalogo de apps, os comandos de desinstalacao, a leitura da BIOS
# (com o WMI simulado) e o relatorio HTML. Nao precisa de administrador nem muda a maquina: so cria e apaga uma pasta
# temporaria e a chave HKCU:\Software\TecnoTools-Teste.
# Rodar no Windows PowerShell 5.1 (Pester 3.4, que ja vem no Windows), na pasta do repositorio:
#   powershell -NoProfile -Command "Invoke-Pester -Script .\testes\tecnotools.Tests.ps1"

$arquivo = (Resolve-Path (Join-Path $PSScriptRoot '..\tecnotools.ps1')).Path
$env:TECNOTOOLS_SEM_MENU = '1'
. $arquivo
Remove-Item Env:\TECNOTOOLS_SEM_MENU

Describe 'Arquivo tecnotools.ps1' {
    $tok = $null; $err = $null
    $ast = [Management.Automation.Language.Parser]::ParseFile($arquivo, [ref]$tok, [ref]$err)

    It 'nao tem erro de sintaxe' {
        $err.Count | Should Be 0
    }
    It 'e 100% ASCII (o irm | iex e o arquivo leem igual em qualquer codificacao)' {
        @([IO.File]::ReadAllBytes($arquivo) | Where-Object { $_ -gt 127 }).Count | Should Be 0
    }
    It 'nenhuma variavel colada em ? dentro de texto ("$novo?" seria a variavel "novo?")' {
        $ruins = @($ast.FindAll({ param($n) $n -is [Management.Automation.Language.VariableExpressionAst] }, $true) |
                   Where-Object { $_.VariablePath.UserPath -match '.\?' } | ForEach-Object { "linha $($_.Extent.StartLineNumber): $($_.Extent.Text)" })
        $ruins -join '; ' | Should BeNullOrEmpty
    }
    It 'baixa os scripts extras do ramo estavel; so troca para o main se pedido, e ignora qualquer outro valor' {
        $base = 'https://raw.githubusercontent.com/Marlen-s/TecnoTools'
        $urls = foreach ($v in '', 'main', 'https://outro.exemplo/x', 'Main ', 'estavel') {
            $env:TECNOTOOLS_RAMO = $v; $env:TECNOTOOLS_SEM_MENU = '1'
            & { . $arquivo; $TT_UrlBase }
        }
        Remove-Item Env:\TECNOTOOLS_RAMO, Env:\TECNOTOOLS_SEM_MENU -ErrorAction SilentlyContinue
        $urls -join ' | ' | Should Be (@("$base/estavel", "$base/main", "$base/estavel", "$base/estavel", "$base/estavel") -join ' | ')
    }
    It 'toda pergunta passa por Read-TTLinha (um clique na janela congelava o DISM e o prazo que desfaz a mudanca de rede)' {
        $fora = @($ast.FindAll({ param($n) $n -is [Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Read-Host' }, $true) | ForEach-Object {
            $p = $_.Parent; while ($p -and $p -isnot [Management.Automation.Language.FunctionDefinitionAst]) { $p = $p.Parent }
            if (-not $p -or $p.Name -ne 'Read-TTLinha') { "linha $($_.Extent.StartLineNumber)" } })
        $fora -join '; ' | Should BeNullOrEmpty
    }
    It 'a selecao com o mouse so fica ligada enquanto espera a resposta, mesmo se a pergunta falhar' {
        $script:ordem = @()
        Mock Set-TTSelecao { $script:ordem += "$Ligada" }
        Mock Read-Host { $script:ordem += 'pergunta'; 'x' }
        Read-TTLinha | Should Be 'x'
        Mock Read-Host { throw 'cancelado' }
        { Read-TTLinha } | Should Throw
        $script:ordem -join ' ' | Should Be 'True pergunta False True False'
    }
    It 'as teclas do menu nao se repetem e toda opcao chama funcao que existe' {
        $script:TT_Maq = [pscustomobject]@{ Marca = 'Dell'; Fabricante = 'Dell Inc.'; BiosWmi = $true; Portatil = $true }
        $itens = @(Get-TTItensMenu | Where-Object { $_.Tecla })
        $teclas = @($itens | ForEach-Object { $_.Tecla })
        @($teclas | Select-Object -Unique).Count | Should Be $teclas.Count
        $faltam = foreach ($it in $itens | Where-Object { $_.Acao }) {
            foreach ($c in $it.Acao.Ast.FindAll({ param($n) $n -is [Management.Automation.Language.CommandAst] }, $true)) {
                $nome = $c.GetCommandName()
                if ($nome -and -not (Get-Command $nome -ErrorAction SilentlyContinue)) { "$($it.Tecla): $nome" }
            }
        }
        @($faltam) -join '; ' | Should BeNullOrEmpty
    }
}

Describe 'Catalogo de apps de fabrica (a primeira regra que bate decide)' {
    It 'nunca remove driver, audio, seguranca e ferramentas de TI' {
        foreach ($n in 'Waves MaxxAudio Service Application', 'Realtek Audio Driver', 'AppUp.IntelArcSoftware', 'AppUp.ThunderboltControlCenter',
                       'Dell Command | Configure', 'Dell Peripheral Manager', 'Dell Encryption', 'Lenovo Hotkeys', 'Intel(R) Chipset Device Software',
                       'ELAN Touchpad 15.8', 'Intel(R) Graphics Driver') {
            "$n -> $((Get-TTRegraApp $n).C)" | Should Be "$n -> nunca"
        }
    }
    It 'recomenda remover propaganda, antivirus de teste e apps de consumo' {
        foreach ($n in 'Dell SupportAssist', 'Dell Optimizer', 'Dell Digital Delivery Services', 'McAfee LiveSafe', 'Lenovo Now',
                       'Microsoft.BingNews', 'Microsoft.GamingApp', 'Microsoft.WindowsFeedbackHub', 'Clipchamp.Clipchamp') {
            "$n -> $((Get-TTRegraApp $n).C)" | Should Be "$n -> remover"
        }
    }
    It 'Outlook novo, To Do e o app Copilot do M365 so saem se escolhidos' {
        foreach ($n in 'Microsoft.OutlookForWindows', 'Microsoft.Todos', 'Microsoft.MicrosoftOfficeHub', 'aimgr') {
            "$n -> $((Get-TTRegraApp $n).C)" | Should Be "$n -> opcional"
        }
    }
    It 'atualizadores do fabricante ficam separados (com aviso)' {
        foreach ($n in 'Dell Command | Update', 'Dell Command | Update for Windows Universal', 'Lenovo System Update', 'E046963F.LenovoCompanion') {
            "$n -> $((Get-TTRegraApp $n).C)" | Should Be "$n -> atualizador"
        }
    }
    It 'apps da Store so casam pelo nome exato, e programas comuns ficam fora' {
        foreach ($n in 'Microsoft.BingNewsExtra', 'Microsoft.XboxIdentityProvider', 'Microsoft.WindowsCalculator', 'Google Chrome', 'Zoom Workplace',
                       'Microsoft 365 Apps for business - pt-br', '7-Zip 24.08 (x64)', 'IntelliJ IDEA 2026.1', 'Driver Booster 12', 'Freelancer Desktop App') {
            "$n -> $((Get-TTRegraApp $n).C)" | Should Be "$n -> "
        }
    }
}

Describe 'Comando de desinstalacao' {
    It 'separa o programa dos argumentos, com ou sem aspas' {
        (Split-TTComando '"C:\Program Files\App\unins000.exe" /SILENT') -join '|' | Should Be 'C:\Program Files\App\unins000.exe|/SILENT'
        (Split-TTComando 'C:\Program Files\App\uninstall.exe /S') -join '|' | Should Be 'C:\Program Files\App\uninstall.exe|/S'
        (Split-TTComando 'C:\App\setup.exe') -join '|' | Should Be 'C:\App\setup.exe|'
    }
    It 'MSI sempre desinstala (/x) em silencio, mesmo quando o registro traz /I' {
        $a = [pscustomobject]@{ Desinstalar = 'MsiExec.exe /I{8A69D345-D564-463C-AFF1-A69D9E530F96}' }
        (Get-TTComandoRemocao $a) -join '|' | Should Be 'msiexec.exe|/x {8A69D345-D564-463C-AFF1-A69D9E530F96} /qn /norestart'
    }
    It 'sem desinstalador registrado nao devolve comando' {
        Get-TTComandoRemocao ([pscustomobject]@{ Desinstalar = '' }) | Should BeNullOrEmpty
    }
}

Describe 'Lista de programas instalados' {
    It 'um valor gravado errado por um instalador nao derruba a lista (Get-ItemProperty aborta no 5.1)' {
        if (-not ('TTTeste.Reg' -as [type])) {
            Add-Type -Namespace TTTeste -Name Reg -MemberDefinition '[DllImport("advapi32.dll", CharSet=CharSet.Unicode)] public static extern int RegSetValueEx(Microsoft.Win32.SafeHandles.SafeRegistryHandle h, string nome, int res, int tipo, byte[] dado, int tam);'
        }
        $hkcu = [Microsoft.Win32.Registry]::CurrentUser
        try {
            foreach ($n in 'A', 'B', 'C') {
                $k = $hkcu.CreateSubKey("Software\TecnoTools-Teste\$n"); $k.SetValue('DisplayName', "App $n"); $k.SetValue('UninstallString', "$n.exe")
                if ($n -eq 'B') { [TTTeste.Reg]::RegSetValueEx($k.Handle, 'NoModify', 0, 4, [byte[]](1, 0, 0, 0, 0, 0, 0, 0), 8) | Should Be 0 }   # REG_DWORD de 8 bytes
                $k.Close()
            }
            $r = @(Get-TTProgramasRegistro 'HKCU:\Software\TecnoTools-Teste')
            ($r | ForEach-Object { "$($_.DisplayName)=$($_.UninstallString)" }) -join ' ' | Should Be 'App A=A.exe App B=B.exe App C=C.exe'
            Test-Path -LiteralPath $r[0].PSPath | Should Be $true
        } finally { $hkcu.DeleteSubKeyTree('Software\TecnoTools-Teste', $false) }
    }
    It 'acha o programa pela chave quando o nome muda (o Microsoft Copilot virou so Copilot)' {
        Mock Get-TTProgramasRegistro {
            [pscustomobject]@{ PSChildName = 'Microsoft Copilot'; DisplayName = 'Copilot'; UninstallString = 'novo.exe' }
            [pscustomobject]@{ PSChildName = '{1}'; DisplayName = 'Microsoft Copilot'; UninstallString = 'antigo.exe' }
            [pscustomobject]@{ PSChildName = '{2}'; DisplayName = 'Copilot'; UninstallString = 'outro.exe' }
            [pscustomobject]@{ PSChildName = 'Microsoft Copilot'; DisplayName = 'Copilot'; UninstallString = $null }
        }
        @(Get-TTProgramaWin32 'Microsoft Copilot' | ForEach-Object UninstallString) -join ' ' | Should Be 'novo.exe antigo.exe'
    }
    It 'le os programas desta maquina' {
        @(Get-TTProgramasRegistro | Where-Object { $_.DisplayName }).Count | Should BeGreaterThan 0
    }
}

Describe 'Limpeza de disco' {
    Mock Write-TT {}
    It 'apaga o conteudo, mas nunca o destino de um atalho (juncao)' {
        $d = Join-Path ([IO.Path]::GetTempPath()) "tt-teste-$PID"
        try {
            foreach ($p in 'pessoal', 'temp\pasta') { New-Item "$d\$p" -ItemType Directory -Force | Out-Null }
            'dado' | Set-Content "$d\pessoal\importante.txt"; 'lixo' | Set-Content "$d\temp\lixo.txt"; 'lixo' | Set-Content "$d\temp\pasta\lixo2.txt"
            cmd.exe /c mklink /J "$d\temp\link" "$d\pessoal" | Out-Null
            cmd.exe /c mklink /J "$d\temp2" "$d\pessoal" | Out-Null   # a propria pasta Temp trocada por um atalho
            Remove-TTConteudo @("$d\temp", "$d\temp2")
            Test-Path "$d\pessoal\importante.txt" | Should Be $true
            @(Get-ChildItem "$d\temp" -Force).Count | Should Be 0
        } finally {
            foreach ($l in "$d\temp\link", "$d\temp2") { if ([IO.Directory]::Exists($l)) { [IO.Directory]::Delete($l, $false) } }
            [IO.Directory]::Delete($d, $true)
        }
    }
}

Describe 'Usuario logado e maquina' {
    It 'ajuste de usuario vai para quem esta logado, nao para a conta de administrador do PowerShell' {
        $eu = [Security.Principal.WindowsIdentity]::GetCurrent().User.Value
        Mock Get-TTSidsLogados { 'S-1-5-18' }
        Get-TTRaizUsuario | Should Be 'Registry::HKEY_USERS\S-1-5-18'
        Mock Get-TTSidsLogados { $eu }
        Get-TTRaizUsuario | Should Be 'HKCU:'
        Mock Get-TTSidsLogados { }
        Get-TTRaizUsuario | Should Be 'HKCU:'
    }
    It 'com dock ou gabinete duplo, a serie e so a do computador' {
        Mock Get-CimInstance { }
        Mock Get-CimInstance -ParameterFilter { $ClassName -eq 'Win32_ComputerSystem' } { [pscustomobject]@{ Manufacturer = 'HP'; Model = 'ProBook' } }
        Mock Get-CimInstance -ParameterFilter { $ClassName -eq 'Win32_BIOS' } { [pscustomobject]@{ SerialNumber = 'NOTE123 ' } }
        Mock Get-CimInstance -ParameterFilter { $ClassName -eq 'Win32_SystemEnclosure' } {
            [pscustomobject]@{ ChassisTypes = @(12); SerialNumber = 'DOCK999' }; [pscustomobject]@{ ChassisTypes = @(10); SerialNumber = 'NOTE123' } }
        $m = Get-TTMaquina
        "$($m.Serie)|$($m.Portatil)|$($m.Marca)" | Should Be 'NOTE123|True|HP'
        Mock Get-CimInstance -ParameterFilter { $ClassName -eq 'Win32_BIOS' } { [pscustomobject]@{ SerialNumber = ' ' } }
        (Get-TTMaquina).Serie | Should Be 'DOCK999'
    }
}

Describe 'Menus e perguntas' {
    Mock Write-TT {}
    Mock Write-TTSeg {}
    Mock Add-TTLog {}
    It 'a saida de um comando nao se mistura com o retorno (o DISM e o SFC sumiam da tela)' {
        Mock Read-TTSimNao { $true }
        Mock Out-Host {}
        $r = @(Invoke-TTItens @([pscustomobject]@{ Nome = 'x'; Ativo = $null; Acao = { param($a) 'texto do comando' } }) 'Teste')
        $r.Count | Should Be 1
        $r[0] | Should Be $true
        Assert-MockCalled Out-Host -Exactly 1 -Scope It
    }
    It 'limite de bateria: 2 (GHz) e numero enorme perguntam de novo; Enter = 2000; 0 = sem limite' {
        $script:resp = New-Object Collections.Generic.Queue[string]
        Mock Read-TT { $script:resp.Dequeue() }
        foreach ($c in '2|99999999999|2400 = 2400', ' = 2000', '0 = 0', 'abc|2.4|800 = 800') {
            $digitado, $esperado = $c -split ' = '
            foreach ($x in $digitado -split '\|') { $script:resp.Enqueue($x) }
            "$digitado = $(Read-TTLimiteBateria)" | Should Be $c
            $script:resp.Count | Should Be 0
        }
    }
    It 'numero enorme na escolha e recusado, sem erro' {
        Mock Read-TT { '99999999999' }
        Read-TTEscolha @([pscustomobject]@{ Nome = 'x' }) | Should BeNullOrEmpty
    }
    It '"Enter = recomendados" so aparece quando ha recomendado' {
        $script:perg = @()
        Mock Read-TT { $script:perg += $Pergunta; '0' }
        $null = Read-TTEscolha @([pscustomobject]@{ Nome = 'x'; Padrao = $true })
        $null = Read-TTEscolha @(@{ Nome = 'x' })
        $script:perg[0] | Should Match 'Enter = recomendados'
        $script:perg[1] | Should Not Match 'Enter'
    }
}

Describe 'Teste de rede' {
    $script:msg = @()
    Mock Write-TT { $script:msg += $Msg }
    Mock Write-TTValor {}
    Mock Add-TTLog {}
    Mock Get-NetIPConfiguration { [pscustomobject]@{ IPv4DefaultGateway = [pscustomobject]@{ NextHop = '10.0.0.1' }; NetAdapter = [pscustomobject]@{ Status = 'Up' }; IPv4Address = [pscustomobject]@{ IPAddress = '10.0.0.5' } } }
    Mock Test-Connection { $false }
    Mock Invoke-WebRequest { [pscustomobject]@{ Content = 'Microsoft Connect Test' } }
    It 'roteador que ignora ping nao e defeito se a internet funciona' {
        Mock Resolve-DnsName { 'ok' }
        $script:msg = @(); Test-TTRede
        $script:msg -join ' | ' | Should Match 'Rede e internet funcionando.*ignora ping'
    }
    It 'roteador sem resposta e DNS tambem: aponta o roteador' {
        Mock Resolve-DnsName { throw 'sem resposta' }
        $script:msg = @(); Test-TTRede
        $script:msg -join ' | ' | Should Match 'Parou aqui: roteador'
    }
}

Describe 'BIOS Dell (WMI simulado)' {
    Mock Write-TT {}
    Mock Write-TTSeg {}
    Mock Get-CimInstance -ParameterFilter { $ClassName -eq 'EnumerationAttribute' } {
        [pscustomobject]@{ AttributeName = 'ThermalManagement'; CurrentValue = 'UltraPerformance'; PossibleValue = @('Optimized', 'Cool', 'Quiet', 'UltraPerformance') }
        [pscustomobject]@{ AttributeName = 'PowerOnLidOpen'; CurrentValue = 'Enabled'; PossibleValue = @('Disabled', 'Enabled') }
    }
    Mock Get-CimInstance -ParameterFilter { $ClassName -eq 'IntegerAttribute' } {
        [pscustomobject]@{ AttributeName = 'CustomChargeStart'; CurrentValue = 50; LowerBound = 50; UpperBound = 95 }
    }
    # O Invoke-CimMethod simulado ainda exige um CimInstance de verdade no -InputObject
    Mock Get-CimInstance -ParameterFilter { $ClassName -eq 'BIOSAttributeInterface' } { New-Object Microsoft.Management.Infrastructure.CimInstance 'BIOSAttributeInterface' }
    $script:TT_Maq = [pscustomobject]@{ Marca = 'Dell'; BiosWmi = $true }

    It 'le a BIOS uma vez so (cada consulta leva 3 a 4 s) e responde o resto da copia' {
        $script:TT_BiosDell = $null
        Get-TTBiosValor 'ThermalManagement' | Should Be 'UltraPerformance'
        Get-TTBiosValor 'PowerOnLidOpen' | Should Be 'Enabled'
        (Get-TTDellAtributo 'CustomChargeStart').UpperBound | Should Be 95
        Get-TTBiosValor 'NaoExiste' | Should BeNullOrEmpty
        Test-TTDellBios | Should Be $true
        Assert-MockCalled Get-CimInstance -ParameterFilter { $ClassName -eq 'EnumerationAttribute' } -Exactly 1 -Scope It
    }
    It 'gravar limpa a copia: a leitura seguinte busca de novo' {
        $script:TT_BiosDell = $null
        Mock Invoke-CimMethod { [pscustomobject]@{ Status = 0 } }
        Set-TTBios 'ThermalManagement' 'Optimized' | Should Be $true
        $null = Get-TTBiosValor 'ThermalManagement'
        Assert-MockCalled Get-CimInstance -ParameterFilter { $ClassName -eq 'EnumerationAttribute' } -Exactly 2 -Scope It
    }
    It 'status 3 (acesso negado) pede a senha da BIOS' {
        $script:TT_SenhaBios = $null
        Mock Invoke-CimMethod { [pscustomobject]@{ Status = 3 } }
        Mock Read-TTSenhaBios { $false }
        Set-TTBios 'ThermalManagement' 'Optimized' | Should Be $false
        Assert-MockCalled Read-TTSenhaBios -Exactly 1 -Scope It
    }
    It 'nao grava o que ja esta no valor pedido' {
        $script:TT_BiosDell = $null
        Mock Invoke-CimMethod { [pscustomobject]@{ Status = 0 } }
        Set-TTBios 'ThermalManagement' 'UltraPerformance' | Should Be $true
        Assert-MockCalled Invoke-CimMethod -Exactly 0 -Scope It
    }
}

Describe 'BIOS Lenovo (WMI simulado)' {
    Mock Get-CimInstance -ParameterFilter { $ClassName -eq 'Lenovo_BiosSetting' } {
        [pscustomobject]@{ CurrentSetting = 'WakeOnLAN,Enable;[Optional:Disable,Enable,ACOnly]' }
        [pscustomobject]@{ CurrentSetting = 'SecureBoot,Enable' }
        [pscustomobject]@{ CurrentSetting = '' }
        [pscustomobject]@{ CurrentSetting = 'AdaptiveThermalManagementAC,MaximizePerformance;[Optional:MaximizePerformance,Balanced]' }
    }
    $script:TT_Maq = [pscustomobject]@{ Marca = 'Lenovo'; BiosWmi = $true }

    It 'le "Nome,Valor" e a lista [Optional:...] dos modelos novos' {
        $script:TT_BiosLenovo = $null
        $c = @(Get-TTLenovoConfig)
        $c.Count | Should Be 3
        ($c | Where-Object Nome -eq 'WakeOnLAN').Opcoes -join ',' | Should Be 'Disable,Enable,ACOnly'
        ($c | Where-Object Nome -eq 'SecureBoot').Valor | Should Be 'Enable'
        @(($c | Where-Object Nome -eq 'SecureBoot').Opcoes).Count | Should Be 0
    }
    It 'le a BIOS uma vez so' {
        $script:TT_BiosLenovo = $null
        Get-TTBiosValor 'AdaptiveThermalManagementAC' | Should Be 'MaximizePerformance'
        Get-TTBiosValor 'SecureBoot' | Should Be 'Enable'
        Assert-MockCalled Get-CimInstance -ParameterFilter { $ClassName -eq 'Lenovo_BiosSetting' } -Exactly 1 -Scope It
    }
}

Describe 'Tela azul (BSOD)' {
    It 'a tabela de erros tem nome, causa e o que fazer em todos' {
        $cat = Get-TTCatalogoBsod
        $cat.Count | Should BeGreaterThan 20
        $ruins = foreach ($k in $cat.Keys) { $e = $cat[$k]; if ($e.Nome -notmatch '^[A-Z0-9_]+$' -or -not $e.Causa -or -not $e.Fazer) { '0x{0:X}' -f $k } }
        @($ruins) -join ', ' | Should BeNullOrEmpty
        $cat[[int64]0xD1].Nome | Should Be 'DRIVER_IRQL_NOT_LESS_OR_EQUAL'
        $cat[[int64]0x124].Nome | Should Be 'WHEA_UNCORRECTABLE_ERROR'
    }
    It 'reconhece o driver pelo nome do arquivo, sem diferenciar maiusculas' {
        (Get-TTDriverBsod 'nvlddmkm.sys').Descricao | Should Be 'video NVIDIA'
        (Get-TTDriverBsod 'Netwtw10.sys').Descricao | Should Be 'Wi-Fi Intel'
        (Get-TTDriverBsod 'myfault.sys').Descricao | Should Match 'NotMyFault'
        (Get-TTDriverBsod 'ntoskrnl.exe').Descricao | Should Match 'nucleo do Windows'
        (Get-TTDriverBsod 'cyvrlpc.sys').Descricao | Should Match 'Cortex'
        Get-TTDriverBsod 'desconhecido123.sys' | Should BeNullOrEmpty
    }
    It 'le o evento 1001 (codigo e arquivo de despejo) e o 41 (codigo decimal)' {
        $p = { param($v) [pscustomobject]@{ Value = $v } }
        $e1 = [pscustomobject]@{ Id = 1001; TimeCreated = [datetime]'2026-12-20 10:00'
            Properties = @((& $p '0x000000d1 (0x0000000000000000, 0x0000000000000002, 0x0000000000000000, 0xfffff80312345678)'), (& $p 'C:\WINDOWS\Minidump\122026-9000-01.dmp'), (& $p 'id')) }
        $b = ConvertFrom-TTEventoBsod $e1
        $b.Codigo | Should Be 0xD1
        $b.Despejo | Should Be 'C:\WINDOWS\Minidump\122026-9000-01.dmp'
        $b.Fonte | Should Be 'tela azul'
        $e2 = [pscustomobject]@{ Id = 41; TimeCreated = [datetime]'2026-12-20 10:01'; Properties = @((& $p ([uint32]209)), (& $p 0), (& $p 0), (& $p 0), (& $p 0)) }
        (ConvertFrom-TTEventoBsod $e2).Codigo | Should Be 209
        (ConvertFrom-TTEventoBsod $e2).Fonte | Should Be 'desligamento'
    }
    It 'le o XML do BlueScreenView em UTF-8, UTF-16 e ANSI, achando os campos pelo nome' {
        $c = [string][char]0xC7   # letra com acento, montada aqui para o arquivo de teste seguir ASCII
        $x = '<?xml version="1.0" ?><bluescreenview_list><item><dump_file>122026-9000-01.dmp</dump_file><crash_time>20/12/2026 10:00:00</crash_time>' +
             '<bug_check_string>DRIVER_IRQL_NOT_LESS_OR_EQUAL</bug_check_string><bug_check_code>0x000000d1</bug_check_code><caused_by_driver>myfault.sys</caused_by_driver>' +
             "<file_description>Driver de teste $c</file_description><company>Sysinternals</company></item></bluescreenview_list>"
        $formas = @(
            ,(New-Object Text.UTF8Encoding $false).GetBytes($x)
            ,[byte[]](@(0xEF, 0xBB, 0xBF) + [Text.Encoding]::UTF8.GetBytes($x))
            ,[byte[]](@(0xFF, 0xFE) + [Text.Encoding]::Unicode.GetBytes($x))
            ,[Text.Encoding]::GetEncoding(1252).GetBytes($x)   # a virgula mantem cada forma como um bloco de bytes
        )
        foreach ($b in $formas) {
            $d = @(ConvertFrom-TTXmlBlueScreenView $b)
            $d.Count | Should Be 1
            "$($d[0].Arquivo)|$('{0:X}' -f $d[0].Codigo)|$($d[0].Nome)|$($d[0].Driver)|$($d[0].Descricao)|$($d[0].Empresa)" |
                Should Be "122026-9000-01.dmp|D1|DRIVER_IRQL_NOT_LESS_OR_EQUAL|myfault.sys|Driver de teste $c|Sysinternals"
        }
        ConvertFrom-TTXmlBlueScreenView ([Text.Encoding]::UTF8.GetBytes('isto nao e xml')) | Should BeNullOrEmpty
    }
    It 'junta evento, despejo e desligamento sem repetir a mesma tela azul' {
        $ev = @(
            [pscustomobject]@{ Hora = [datetime]'2026-12-20 10:00'; Codigo = [int64]0xD1; Param = ''; Despejo = 'C:\WINDOWS\Minidump\A.dmp'; Fonte = 'tela azul' }
            [pscustomobject]@{ Hora = [datetime]'2026-12-20 10:02'; Codigo = [int64]209; Param = ''; Despejo = ''; Fonte = 'desligamento' }   # mesmo reinicio: nao repete
            [pscustomobject]@{ Hora = [datetime]'2026-12-10 08:00'; Codigo = [int64]0x9F; Param = ''; Despejo = ''; Fonte = 'desligamento' }  # sem 1001: entra
            [pscustomobject]@{ Hora = [datetime]'2026-12-05 08:00'; Codigo = [int64]0; Param = ''; Despejo = ''; Fonte = 'desligamento' }     # nao e tela azul
        )
        $dumps = @(
            [pscustomobject]@{ Arquivo = 'a.dmp'; Codigo = [int64]0xD1; Nome = 'DRIVER_IRQL_NOT_LESS_OR_EQUAL'; Driver = 'myfault.sys' }
            [pscustomobject]@{ Arquivo = 'B.dmp'; Codigo = [int64]0x116; Nome = 'VIDEO_TDR_FAILURE'; Driver = 'nvlddmkm.sys' }   # log apagado: entra pelo arquivo
        )
        $arqs = @([pscustomobject]@{ Name = 'A.dmp'; LastWriteTime = [datetime]'2026-12-20 09:59' }, [pscustomobject]@{ Name = 'B.dmp'; LastWriteTime = [datetime]'2026-12-15 12:00' })
        $t = @(Merge-TTTelasAzuis $ev $dumps $arqs)
        ($t | ForEach-Object { '{0:X}:{1}' -f $_.Codigo, $_.Driver }) -join ' | ' | Should Be 'D1:myfault.sys | 116:nvlddmkm.sys | 9F:'
        $t[0].Info.Nome | Should Be 'DRIVER_IRQL_NOT_LESS_OR_EQUAL'
        $t[1].DriverInfo.Descricao | Should Be 'video NVIDIA'
        $t[2].Nome | Should Be 'DRIVER_POWER_STATE_FAILURE'
    }
    It 'aponta o driver que se repete, ignorando o nucleo do Windows' {
        $t = @('nvlddmkm.sys', 'ntoskrnl.exe', 'nvlddmkm.sys', 'ntoskrnl.exe', 'ntoskrnl.exe') | ForEach-Object { [pscustomobject]@{ Driver = $_ } }
        $r = Get-TTDriverRepetido $t
        "$($r.Name)=$($r.Count)" | Should Be 'nvlddmkm.sys=2'
        Get-TTDriverRepetido @([pscustomobject]@{ Driver = 'a.sys' }) | Should BeNullOrEmpty
    }
    It 'a limpeza de disco nao apaga os despejos so com Enter' {
        (Get-TTAlvosLixo | Where-Object Id -eq 'dumps').Padrao | Should Be $false
    }
}

Describe 'Tamanho e limpeza do cache da Otimizacao de entrega' {
    It 'conta o que ocupa no disco, nao o tamanho declarado de um arquivo esparso' {
        $d = Join-Path $env:TEMP "tt-teste-$PID"; [void][IO.Directory]::CreateDirectory($d)
        try {
            [IO.File]::WriteAllBytes("$d\normal.bin", (New-Object byte[] 3MB))
            [IO.File]::WriteAllBytes("$d\esparso.bin", (New-Object byte[] 0)); [void](fsutil.exe sparse setflag "$d\esparso.bin")
            $h = [IO.File]::OpenWrite("$d\esparso.bin"); $h.SetLength(500MB); $h.Close()
            (Get-Item "$d\esparso.bin").Length | Should Be 500MB
            Get-TTTamanhoCaminhos $d | Should Be 3MB
            Get-TTTamanhoCaminhos "$d\*.bin" | Should Be 3MB
        } finally { [IO.Directory]::Delete($d, $true) }
    }
    It 'espera o servico terminar de apagar antes de medir, mas nao fica preso se ele parar' {
        Mock Delete-DeliveryOptimizationCache { }
        Mock Stop-Service { }
        Mock Start-Sleep { }
        $script:vezes = 0; $script:tam = 12GB, 5GB, 2GB, 0
        Mock Get-TTTamanhoCaminhos { $script:tam[[math]::Min($script:vezes++, $script:tam.Count - 1)] }
        $alvo = Get-TTAlvosLixo | Where-Object Id -eq 'delivery'
        Clear-TTAlvo $alvo
        $script:vezes | Should Be 4
        $script:vezes = 0; $script:tam = 12GB, 5GB, 5GB
        Clear-TTAlvo $alvo
        $script:vezes | Should Be 12   # 12 GB, 5 GB e mais dez medidas iguais
        Assert-MockCalled Stop-Service -Times 0 -Exactly
    }
}

Describe 'Janela (opcao J)' {
    It 'o desenho carrega e tem todos os controles que o codigo usa' {
        Add-Type -AssemblyName PresentationFramework
        $w = [Windows.Markup.XamlReader]::Parse($TT_JanelaXaml)
        $faltam = @([regex]::Matches($TT_JanelaCodigo.ToString(), '\$c\.([A-Z]\w+)') | ForEach-Object { $_.Groups[1].Value } | Select-Object -Unique | Where-Object { -not $w.FindName($_) })
        $faltam -join ', ' | Should BeNullOrEmpty
    }
    It 'o codigo da janela nao chama funcao do menu (roda em outra thread, onde elas nao existem)' {
        @([regex]::Matches($TT_JanelaCodigo.ToString(), '\w+-TT\w+') | ForEach-Object Value) -join ', ' | Should BeNullOrEmpty
    }
    It 'tem todas as opcoes do menu, uma vez cada, menos Sair e a propria janela' {
        $menu = @(Get-TTItensMenu | Where-Object { $_.Tecla -and $_.Tecla -notin '0', 'J' } | ForEach-Object Tecla)
        $jan = @(Get-TTSecoesJanela | ForEach-Object { $_.Itens } | ForEach-Object { $_.Id })
        $jan -join ' ' | Should Be ($menu -join ' ')
    }
    It 'poe acento nas palavras, mas nunca em caminho, e nao muda o alinhamento' {
        $a = [char]0xE3
        ConvertTo-TTAcento 'Nao apagar' | Should Be "N${a}o apagar"
        ConvertTo-TTAcento 'C:\TecnoTools\relatorios\nao\x.html' | Should Be 'C:\TecnoTools\relatorios\nao\x.html'
        foreach ($p in 'opcao padrao: nao e so', 'E so colar no chamado', 'Nada e apagado', 'copia guardada') { (ConvertTo-TTAcento $p).Length | Should Be $p.Length }
        ConvertTo-TTFrase 'v1 (cliente)' | Should Be 'v1 (cliente)'
        ConvertTo-TTFrase 'o Windows recria' | Should Be 'O Windows recria'
    }
    Context 'uma opcao rodando na janela' {
        # A janela de mentira: guarda o que seria mostrado e ja traz as respostas
        function Janela([string[]]$Respostas = @(), [bool]$Fechou = $false) {
            $r = New-Object 'Collections.Concurrent.BlockingCollection[object]'; $Respostas | ForEach-Object { $r.Add($_) }
            $script:TT_Janela = @{ Fila = New-Object 'Collections.Concurrent.ConcurrentQueue[object]'; Respostas = $r; Fechou = $Fechou }
        }
        AfterEach { $script:TT_Janela = $null }

        It 'so o "s" confirma; janela fechada cancela em vez de esperar para sempre' {
            Janela 's', '0'
            Read-TTSimNao 'Apagar?' | Should Be $true
            Read-TTSimNao 'Apagar?' | Should Be $false
            Janela @() $true
            Read-TTSimNao 'Apagar?' | Should Be $false
        }
        It 'pergunta sem tela na janela da erro em vez de travar' {
            Janela
            { Read-TT 'Nome' } | Should Throw
        }
        It 'a limpeza apaga so o que foi marcado, e nada se cancelar na lista ou na confirmacao' {
            Mock Get-TTAlvosLixo { foreach ($n in 'a', 'b') { [pscustomobject]@{ Id = $n; Nome = $n; Caminhos = @(); Padrao = $true; Aviso = '' } } }
            Mock Get-TTTamanhoCaminhos { 5MB }
            Mock Add-TTLog { }
            $script:limpos = @()
            Mock Clear-TTAlvo { $script:limpos += $Alvo.Id }
            Janela '0'; Invoke-TTLimpeza
            Janela '1,2', '0'; Invoke-TTLimpeza
            $script:limpos.Count | Should Be 0
            Janela '2', 's'; Invoke-TTLimpeza
            $script:limpos -join ',' | Should Be 'b'
        }
        It 'privacidade aplica so o que foi marcado' {
            Mock New-TTPontoRestauracao { }
            Mock Test-TTItemPrivacidade { $false }
            $script:aplicados = @()
            Mock Set-TTItemPrivacidade { $script:aplicados += $Item.Id }
            Mock Add-TTLog { }
            Janela '0'; Invoke-TTPrivacidade
            Janela '2,5', '0'; Invoke-TTPrivacidade
            $script:aplicados.Count | Should Be 0
            Janela '2,5', 's'; Invoke-TTPrivacidade
            $script:aplicados -join ',' | Should Be (@(Get-TTItensPrivacidade)[1, 4].Id -join ',')
        }
        It 'escolha, campo e lista: devolvem o que foi marcado ou digitado, e nada se cancelar' {
            Janela '2', '0', '=abc', '=', '0'
            Read-TTUma 'Qual?' @(@{ Id = 1; Nome = 'a' }, @{ Id = 2; Nome = 'b' }) | Should Be '2'
            Read-TTUma 'Qual?' @(@{ Id = 1; Nome = 'a' }) | Should Be '0'
            Read-TTCampo 'Valor' | Should Be 'abc'
            Read-TTCampo 'Valor' | Should Be ''
            ($null -eq (Read-TTCampo 'Valor')) | Should Be $true
            $itens = foreach ($n in 'a', 'b', 'c') { [pscustomobject]@{ Nome = $n; Detalhe = ''; Padrao = $n -eq 'a' } }
            Janela '1,3', '0'
            @(Read-TTEscolha $itens).Nome -join ',' | Should Be 'a,c'
            @(Read-TTEscolha $itens).Count | Should Be 0
            $m = $null; [void]$script:TT_Janela.Fila.TryDequeue([ref]$m)
            @($m.Itens | Where-Object { $_.Marcado }).Count | Should Be 1
            $m.Notas | Should BeNullOrEmpty   # sem item de risco nem ligado, a dica do amarelo nao aparece
        }
        It 'cancelar no meio nao muda nada (apps, desinstalar, tampa, perfil, recomendado)' {
            $script:fez = @()
            Mock Get-TTAppsFabrica { foreach ($n in 'a', 'b') { [pscustomobject]@{ Nome = $n; Versao = '1'; Tipo = 'Programa'; Categoria = 'remover'; Motivo = 'x'; Padrao = $true; Usuario = $false; Desinstalar = 'x.exe' } } }
            Mock Remove-TTApp { $script:fez += "app $($App.Nome)"; $true }
            Mock New-TTPontoRestauracao { }
            Mock Invoke-PowerCfg { $script:fez += "powercfg $args" }
            Mock Set-TTBios { $script:fez += "bios $Nome"; $true }
            Mock Get-TTBiosValor { 'UltraPerformance' }
            Mock Get-TTAtributoBios { [pscustomobject]@{ CurrentValue = 'UltraPerformance'; PossibleValue = @('Optimized', 'UltraPerformance') } }
            Mock Add-TTLog { }
            $script:TT_Maq = [pscustomobject]@{ Marca = 'Dell'; Equipamento = 'Teste'; Portatil = $true; BiosWmi = $true }
            Janela '0'; Invoke-TTAppsFabrica
            Janela '1,2', '0'; Invoke-TTAppsFabrica
            Janela '0'; Invoke-TTDesinstalar
            Janela '1', '0'; Invoke-TTDesinstalar
            Janela '0'; Set-TTAcaoTampa
            Janela '1', '0'; Set-TTAcaoTampa
            Janela '0'; Set-TTPerfilDesempenho | Should Be $false
            Janela '1', '0'; Set-TTPerfilDesempenho | Should Be $false
            Janela 's', '0'; Invoke-TTRecomendado
            $script:fez -join '; ' | Should BeNullOrEmpty
            Janela '2', 's'; Invoke-TTAppsFabrica
            $script:fez -join '; ' | Should Be 'app b'
        }
        It 'mudanca de rede: so o Sim mantem; Nao ou prazo vencido desfazem' {
            Mock Add-TTLog { }
            Janela 's', '0'
            Confirm-TTMudanca 5 | Should Be $true
            Confirm-TTMudanca 5 | Should Be $false
        }
        It 'programa por tras da janela: cada linha, o codigo de saida e a pergunta do SIM' {
            $ps = "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe"
            $cmd = '-NoProfile -Command "Write-Host um; Write-Host ''##?##Digite SIM''; Write-Host (''leu '' + ([Console]::In.ReadLine() -match ''SIM$'')); exit 7"'
            $script:lidas = @()
            Janela 's'; Invoke-TTPrograma $ps $cmd { param($t) $script:lidas += $t } | Should Be 7
            Janela '0'; [void](Invoke-TTPrograma $ps $cmd { param($t) $script:lidas += $t })
            ($script:lidas | Where-Object { $_ }) -join '|' | Should Be 'um|leu True|um|leu False'
        }
        It 'nenhuma opcao faz pergunta no terminal quando esta na janela' {
            $a = [Management.Automation.Language.Parser]::ParseFile($arquivo, [ref]$null, [ref]$null)
            $ruins = foreach ($c in $a.FindAll({ param($n) $n -is [Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Read-TT' }, $true)) {
                $ok = $false; $p = $c.Parent
                while ($p -and $p -isnot [Management.Automation.Language.FunctionDefinitionAst]) {
                    if ($p -is [Management.Automation.Language.IfStatementAst] -and "$($p.Clauses[0].Item1)" -match 'TT_Janela') { $ok = $true }
                    $p = $p.Parent
                }
                # ou a funcao ja saiu antes, quando esta na janela
                $antes = $p.Extent.Text.Substring(0, $c.Extent.StartOffset - $p.Extent.StartOffset)
                if (-not $ok -and $p.Name -ne 'Start-TecnoTools' -and $antes -notmatch '(?s)if \(\$script:TT_Janela\) \{.*?\breturn\b') { "$($p.Name) linha $($c.Extent.StartLineNumber)" }
            }
            $ruins -join '; ' | Should BeNullOrEmpty
        }
    }
    Context 'ao abrir o TecnoTools' {
        Mock Test-TTAdmin { $true }
        Mock Initialize-TTPasta { }
        Mock Get-TTMaquina { [pscustomobject]@{ Marca = 'Dell'; Equipamento = 'Teste'; Portatil = $true; BiosWmi = $false } }
        Mock Clear-TTTela { }
        Mock Reset-TTTela { }
        Mock Set-TTSelecao { }
        Mock Write-TT { }
        Mock Write-TTSeg { }
        Mock Write-Host { }
        Mock Show-TTMenu { $script:passos += 'menu' }
        Mock Read-TT { '0' }
        Mock Start-TTJanela { $script:passos += 'janela'; $script:TT_Sair = $script:fechou }
        AfterEach { $env:TECNOTOOLS_TEXTO = $null }

        It 'abre direto na janela, e fechar a janela encerra sem passar pelo menu de texto' {
            $script:passos = @(); $script:fechou = $true
            Start-TecnoTools
            $script:passos -join ' ' | Should Be 'janela'
        }
        It 'cai no menu de texto se a janela falhar ou pelo link "Menu de texto"' {
            $script:passos = @(); $script:fechou = $false
            Start-TecnoTools
            $script:passos -join ' ' | Should Be 'janela menu'
        }
        It 'com TECNOTOOLS_TEXTO=1 comeca no menu de texto' {
            $script:passos = @(); $env:TECNOTOOLS_TEXTO = '1'
            Start-TecnoTools
            $script:passos -join ' ' | Should Be 'menu'
        }
    }
    It 'se a janela nao abrir, avisa e volta ao menu de texto' {
        $script:TT_Maq = [pscustomobject]@{ Equipamento = 'Teste'; Serie = '' }; $script:ditos = @()
        Mock Write-TT { $script:ditos += "$Tipo $Msg" }
        Mock Wait-TT { }
        Mock Get-TTDadosJanela { }
        $TT_JanelaXaml = '<Window'
        Start-TTJanela
        "$($script:ditos)" | Should Match 'erro A janela nao abriu'
        $script:TT_Sair | Should Be $false
        $script:TT_Janela | Should BeNullOrEmpty
    }
}

Describe 'Relatorio e utilitarios' {
    It 'o relatorio HTML escapa o texto (nome de impressora, app ou modelo vindo da maquina)' {
        $script:TT_Maq = [pscustomobject]@{ Equipamento = 'Dell <b>teste</b>' }
        $s = New-TTSecao 'Secao'
        Add-TTLinha $s 'Rotulo' '<script>alert(1)</script>' aviso
        $html = ConvertTo-TTHtml @($s)
        $html | Should Not Match '<script>|<b>teste'
        $html | Should Match '&lt;script&gt;'
    }
    It 'frequencia base vem do nome Intel ("@ 2.40GHz"), senao do MaxClockSpeed' {
        Get-TTFreqBase ([pscustomobject]@{ Name = '11th Gen Intel(R) Core(TM) i5-1135G7 @ 2.40GHz'; MaxClockSpeed = 1382 }) | Should Be 2400
        Get-TTFreqBase ([pscustomobject]@{ Name = 'AMD Ryzen 5 5600U with Radeon Graphics'; MaxClockSpeed = 2301 }) | Should Be 2301
    }
    It 'tamanhos em KB, MB e GB' {
        Format-TTBytes 512KB | Should Match '^512 KB$'
        Format-TTBytes 300MB | Should Match '^300 MB$'
        Format-TTBytes 1.5GB | Should Match '^1[,.]5 GB$'
    }
    It 'cada item de Privacidade e IA tem caminho, nome e valor numerico, sem Id repetido' {
        $itens = @(Get-TTItensPrivacidade)
        @($itens.Id | Select-Object -Unique).Count | Should Be $itens.Count
        $ruins = foreach ($it in $itens) { foreach ($r in $it.Reg) { if ($r.Count -ne 3 -or $r[0] -notmatch '^(HK(LM|CU):|Registry::HKEY_USERS)\\' -or $r[2] -isnot [int]) { "$($it.Id): $($r -join ',')" } } }
        @($ruins) -join '; ' | Should BeNullOrEmpty
    }
    It 'a opcao R desfaz um item mesmo se o app dele voltou ou se ele ganhou valor novo; um valor solto nao conta' {
        $script:no = 0
        Mock Test-TTRegAplicado { $script:no-- -gt 0 }
        $it = [pscustomobject]@{ Reg = @(@('a', 'a', 1), @('b', 'b', 1), @('c', 'c', 1), @('d', 'd', 1)); Appx = @('x'); Win32 = @() }
        foreach ($c in '4 True', '2 True', '1 False', '0 False') { $script:no = [int]$c.Substring(0, 1); "$($c.Substring(0, 1)) $(Test-TTItemDesfazer $it)" | Should Be $c }
    }
}
