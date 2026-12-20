# Testes do tecnotools.ps1: o proprio arquivo, o catalogo de apps, os comandos de desinstalacao, a leitura da BIOS
# (com o WMI simulado) e o relatorio HTML. Nada aqui mexe na maquina e nao precisa de administrador.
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
                       'Dell Command | Configure', 'Dell Peripheral Manager', 'Dell Encryption', 'Lenovo Hotkeys', 'Intel(R) Chipset Device Software') {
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
                       'Microsoft 365 Apps for business - pt-br', '7-Zip 24.08 (x64)') {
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
        $ruins = foreach ($it in $itens) { foreach ($r in $it.Reg) { if ($r.Count -ne 3 -or $r[0] -notmatch '^HK(LM|CU):\\' -or $r[2] -isnot [int]) { "$($it.Id): $($r -join ',')" } } }
        @($ruins) -join '; ' | Should BeNullOrEmpty
    }
}
