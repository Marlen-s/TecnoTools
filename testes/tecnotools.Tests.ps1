# Testes do tecnotools.ps1: o proprio arquivo, o catalogo de apps, os comandos de desinstalacao, a leitura da BIOS
# (com o WMI simulado), as ferramentas e as melhorias (sem baixar nem aplicar nada) e o relatorio HTML. Nao precisa de
# administrador nem muda a maquina: so cria e apaga uma pasta temporaria e chaves HKCU:\Software\TecnoTools-Teste*.
# Umas janelas pretas abrem e fecham sozinhas (desinstalador de mentira).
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
    It 'aberto de dentro do PowerShell 7, o 5.1 larga os modulos dele e fica com os proprios' {
        $antes = $env:PSModulePath; $env:TECNOTOOLS_SEM_MENU = '1'
        $meus = 'C:\Program Files\WindowsPowerShell\Modules;C:\WINDOWS\system32\WindowsPowerShell\v1.0\Modules'
        $do7 = 'C:\x\Documentos\PowerShell\Modules;C:\Program Files\PowerShell\Modules;c:\program files\powershell\7\Modules;c:\program files\windowsapps\microsoft.powershell_7.7.1.0_x64__8wekyb3d8bbwe\Modules'
        try { $env:PSModulePath = "$do7;$meus"; & { . $arquivo }; $ficou = $env:PSModulePath }
        finally { $env:PSModulePath = $antes; Remove-Item Env:\TECNOTOOLS_SEM_MENU -ErrorAction SilentlyContinue }
        $ficou | Should Be $(if ($PSVersionTable.PSEdition -eq 'Core') { "$do7;$meus" } else { $meus })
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
                       'ELAN Touchpad 15.8', 'Intel(R) Graphics Driver', 'Microsoft Edge WebView2 Runtime') {
            "$n -> $((Get-TTRegraApp $n).C)" | Should Be "$n -> nunca"
        }
    }
    It 'recomenda remover propaganda, antivirus de teste e apps de consumo' {
        foreach ($n in 'Dell SupportAssist', 'Dell Optimizer', 'Dell Digital Delivery Services', 'McAfee LiveSafe', 'Lenovo Now',
                       'Microsoft.BingNews', 'Microsoft.GamingApp', 'Microsoft.WindowsFeedbackHub', 'Clipchamp.Clipchamp') {
            "$n -> $((Get-TTRegraApp $n).C)" | Should Be "$n -> remover"
        }
    }
    It 'Edge, Outlook novo, To Do e o app Copilot do M365 so saem se escolhidos' {
        foreach ($n in 'Microsoft.OutlookForWindows', 'Microsoft.Todos', 'Microsoft.MicrosoftOfficeHub', 'aimgr', 'Microsoft Edge') {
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
    It 'McAfee de empresa e Intelbras ficam sem regra: nada vem marcado, e a opcao D ainda mostra os dois' {
        foreach ($n in 'McAfee Agent', 'McAfee Endpoint Security Threat Prevention', 'McAfee VirusScan Enterprise', 'McAfee DLP Endpoint', 'McAfee Drive Encryption',
                       'Intelbras SIM Next', 'Intelbras ISIC Lite') {
            "$n -> $((Get-TTRegraApp $n).C)" | Should Be "$n -> "
        }
        foreach ($n in 'McAfee', 'McAfee Total Protection', 'McAfee Security Scan Plus', 'McAfee Business Protection', '5A894077.McAfeeSecurity') {
            "$n -> $((Get-TTRegraApp $n).C)" | Should Be "$n -> remover"
        }
    }
}

Describe 'Programas que iniciam com o Windows' {
    It 'so marca para desligar pelo nome certo: "Operador" nao e o Opera, ZoomText nao e o Zoom, Intelbras nao e Intel' {
        Mock Get-TTSidsLogados { 'S-1-5-21-0' }
        Mock Get-ItemProperty { }
        Mock Get-ItemProperty -ParameterFilter { $Path -eq 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Run' } {
            $r = [ordered]@{}; foreach ($n in $script:nomes) { $r[$n] = 'x.exe' }; [pscustomobject]$r }
        $script:nomes = 'Operador NFe', 'Cooperativa', 'ZoomText', 'Intelbras SIM', 'Opera Stable', 'OperaGX', 'Zoom', 'Intel Graphics'
        $r = @(Get-TTInicializacao | Where-Object { $_.Nome -in $script:nomes })
        $r.Count | Should Be $script:nomes.Count
        ($r | Where-Object Padrao).Nome -join ', ' | Should Be 'Opera Stable, OperaGX, Zoom'
        ($r | Where-Object Risco).Nome -join ', ' | Should Be 'Intel Graphics'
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

Describe 'Espera do desinstalador' {
    # Desinstalador de mentira: um cmd que apaga a propria chave. O ping (em 127.0.0.77, para achar so o do teste) faz o papel
    # do que fica aberto depois: o navegador com a pesquisa de saida, ou a segunda parte do proprio desinstalador.
    $chave = 'HKCU:\Software\TecnoTools-Teste\App'
    $apaga = 'reg.exe delete HKCU\Software\TecnoTools-Teste\App /f >nul'
    function PingDoTeste { @(Get-CimInstance Win32_Process -Filter "Name='ping.exe'" | Where-Object { $_.CommandLine -match '127\.0\.0\.77' }) }
    BeforeEach { New-Item $chave -Force | Out-Null; $script:TT_PrecisaReiniciar = $false }
    AfterEach {
        PingDoTeste | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
        [Microsoft.Win32.Registry]::CurrentUser.DeleteSubKeyTree('Software\TecnoTools-Teste', $false); $script:TT_PrecisaReiniciar = $false
    }
    It 'nao fica preso se o desinstalador terminou e deixou o navegador aberto' {
        $t = [Diagnostics.Stopwatch]::StartNew()
        Start-TTDesinstalador $env:ComSpec "/c $apaga & start `"`" /b ping.exe -n 60 127.0.0.77 >nul & exit 3010" $chave 1 | Should Be 3010
        $t.Elapsed.TotalSeconds | Should BeLessThan 20
        @(PingDoTeste).Count | Should Be 1   # continua aberto: quem fecha e a pessoa
    }
    It 'espera o que continua em outro processo (NSIS e Inno se copiam para a TEMP e o primeiro sai na hora)' {
        [void](Start-TTDesinstalador $env:ComSpec "/c start `"`" /b cmd.exe /c `"ping.exe -n 4 127.0.0.77 >nul & $apaga`"" $chave 1)
        Test-Path $chave | Should Be $false
    }
    It 'codigo 3010 pede reinicio; desinstalador que nao existe mais diz o motivo, sem dar o programa como removido' {
        Mock Write-TT { $script:dito = "$Tipo $Msg" }
        $app = [pscustomobject]@{ Tipo = 'Programa'; Nome = 'App'; Desinstalar = 'C:\nao existe\un.exe /S'; Silencioso = $true; Chave = $chave }
        Remove-TTApp $app | Should Be $false
        $script:dito | Should Match '^erro Falha ao executar o desinstalador: \S+'
        $script:TT_PrecisaReiniciar | Should Be $false
        $app.Desinstalar = "$env:ComSpec /c $apaga & exit 3010"
        Remove-TTApp $app | Should Be $true
        $script:TT_PrecisaReiniciar | Should Be $true
    }
    It 'TecnoTools aberto por outra conta: lista os programas de quem esta logado, sem marcar, e roda o desinstalador na conta dele' {
        function Get-AppxPackage { }
        Mock Get-TTProvisionados { }
        Mock Get-TTRaizUsuario { 'Registry::HKEY_USERS\S-1-12-1-9' }
        Mock Get-TTProgramasRegistro { $script:raizes = $Raizes; [pscustomobject]@{ DisplayName = 'Dell SupportAssist'; UninstallString = '"C:\u\un.exe" /S'; PSPath = 'Microsoft.PowerShell.Core\Registry::HKEY_USERS\S-1-12-1-9\Software\x\App' } }
        Mock Start-TTDesinstaladorUsuario { $script:rodou = "$Sid|$Exe|$Argumentos"; 0 }
        $app = @(Get-TTAppsFabrica)[0]
        $script:raizes[-1] | Should Be 'Registry::HKEY_USERS\S-1-12-1-9\Software\Microsoft\Windows\CurrentVersion\Uninstall'
        "$($app.Usuario) $($app.Padrao)" | Should Be 'True False'
        [void](Remove-TTApp $app)
        $script:rodou | Should Be 'S-1-12-1-9|C:\u\un.exe|/S'
    }
    It 'o Copilot (opcao P) usa a mesma espera' {
        Mock Get-TTProgramaWin32 { [pscustomobject]@{ UninstallString = '"C:\x\setup.exe" --uninstall'; PSPath = 'Registry::x' } }
        Mock Start-TTDesinstalador { $script:rodou = "$Exe|$Argumentos|$Chave" }
        Set-TTItemPrivacidade ([pscustomobject]@{ Reg = @(); Appx = @(); Win32 = @('Microsoft Copilot') })
        $script:rodou | Should Be 'C:\x\setup.exe|--uninstall --force-uninstall|Registry::x'
    }
}

Describe 'Remover o Edge' {
    # Nada do Edge de verdade: chave de teste, pasta temporaria no lugar da SystemApps e desinstalador simulado
    $chave = 'HKCU:\Software\TecnoTools-Edge\App'; $f = Join-Path (Get-Item $env:TEMP).FullName "tt-edge-$PID"; $TT_EdgeAntigo = $f
    $app = [pscustomobject]@{ Tipo = 'Programa'; Nome = 'Microsoft Edge'; Desinstalar = '"C:\x\setup.exe" --uninstall --msedge'; Silencioso = $false; Chave = $chave }
    function Get-AppxPackage { }
    Mock Write-TT { $script:dito += "$Tipo $Msg" }
    Mock Start-Sleep { }
    Mock Test-TTOutroNavegador { $script:outro }
    Mock Start-TTDesinstalador { $script:rodou = "$Exe|$Argumentos|$(Test-Path "$TT_EdgeAntigo\MicrosoftEdge.exe")"; if ($script:sai) { Remove-Item $Chave }; 19 }
    BeforeEach { New-Item $chave -Force | Out-Null; $script:dito = @(); $script:rodou = ''; $script:outro = $true; $script:sai = $true }
    AfterEach { [Microsoft.Win32.Registry]::CurrentUser.DeleteSubKeyTree('Software\TecnoTools-Edge', $false); if ([IO.Directory]::Exists($f)) { [IO.Directory]::Delete($f, $true) } }
    It 'forca o desinstalador da Microsoft com o arquivo do Edge antigo no lugar, e apaga o arquivo e a pasta no fim' {
        Remove-TTApp $app | Should Be $true
        $script:rodou | Should Be 'C:\x\setup.exe|--uninstall --msedge --force-uninstall|True'
        Test-Path $f | Should Be $false
    }
    It 'Edge antigo de verdade na maquina (Windows 10) fica como estava' {
        [void][IO.Directory]::CreateDirectory($f); [IO.File]::WriteAllText("$f\MicrosoftEdge.exe", 'antigo')
        Remove-TTApp $app | Should Be $true
        [IO.File]::ReadAllText("$f\MicrosoftEdge.exe") | Should Be 'antigo'
    }
    It 'sem outro navegador nao remove nada' {
        $script:outro = $false
        Remove-TTApp $app | Should Be $false
        $script:rodou | Should Be ''
        $script:dito -join ' ' | Should Match 'unico navegador'
    }
    It 'se o Edge continua, nao diz que removeu, mostra o codigo e limpa a pasta' {
        $script:sai = $false
        Remove-TTApp $app | Should Be $false
        $script:dito -join ' ' | Should Match 'codigo 19'
        Test-Path $f | Should Be $false
    }
}

Describe 'Apps da Store' {
    # Funcoes no lugar dos comandos do Windows: nada e removido de verdade
    function Get-AppxPackage { }
    function Remove-AppxPackage { param($Package, [switch]$AllUsers) $script:tirou += $Package }
    function Remove-AppxProvisionedPackage { param([switch]$Online, $PackageName) $script:tirou += "prov $PackageName"; throw 'O sistema nao pode encontrar o arquivo especificado.' }
    BeforeEach { $script:tirou = @(); $script:dito = @() }
    Mock Write-TT { $script:dito += "$Tipo $Msg" }
    Mock Write-TTSeg { $script:dito += "$Texto" }
    Mock Add-TTLog { }
    It 'o Windows ja tirou o app da lista de usuario novo: conta como removido e segue para o proximo' {
        Mock New-TTPontoRestauracao { }
        Mock Read-TTSimNao { $true }
        Mock Read-TT { '' }
        Mock Get-TTProvisionados { }
        Mock Get-TTAppsFabrica { foreach ($n in 'a', 'b') { [pscustomobject]@{ Nome = $n; Tipo = 'App da Store'; Categoria = 'remover'; Motivo = 'x'; Padrao = $true; Pacotes = @("$n.1"); Provisionado = "$n.p" } } }
        Invoke-TTAppsFabrica
        $script:tirou -join ' | ' | Should Be 'a.1 | prov a.p | b.1 | prov b.p'
        @($script:dito | Where-Object { $_ -eq 'removido' }).Count | Should Be 2
    }
    It 'se o app continua na lista de usuario novo, nao diz que removeu e mostra o motivo' {
        Mock Get-TTProvisionados { [pscustomobject]@{ PackageName = 'a.p' } }
        Remove-TTApp ([pscustomobject]@{ Nome = 'a'; Tipo = 'App da Store'; Pacotes = @('a.1'); Provisionado = 'a.p' }) | Should Be $false
        $script:dito -join ' ' | Should Match 'aviso Ainda se instala em usuario novo \(O sistema'
    }
    It 'o Copilot (opcao C) tambem nao para nesse erro' {
        function Get-AppxPackage { [pscustomobject]@{ PackageFullName = 'c.1' } }
        $script:lidas = 0
        Mock Get-TTProvisionados { if (++$script:lidas -eq 1) { [pscustomobject]@{ DisplayName = 'c'; PackageName = 'c.p' } } }
        { Set-TTItemPrivacidade ([pscustomobject]@{ Reg = @(); Appx = @('c'); Win32 = @() }) } | Should Not Throw
        $script:tirou -join ' | ' | Should Be 'c.1 | prov c.p'
    }
}

Describe 'Ferramentas (opcao F)' {
    $d = Join-Path (Get-Item $env:TEMP).FullName "tt-teste-$PID"   # a TEMP pode vir no formato curto (TECNOP~1)
    AfterEach { if ([IO.Directory]::Exists($d)) { [IO.Directory]::Delete($d, $true) }; $script:TT_PastaSegura = $false }
    It 'so abre programa de pasta em que apenas administradores gravam: ele roda como administrador' {
        foreach ($a in 'local\Microsoft\WinGet\Packages\x\BlueScreenView.exe', 'pf\WinGet\Packages\x\DiskInfo64.exe', 'tt\ferramentas\Autoruns\Autoruns64.exe') {
            [void][IO.Directory]::CreateDirectory((Split-Path "$d\$a")); [IO.File]::WriteAllText("$d\$a", 'x')
        }
        $antes = $env:LOCALAPPDATA, $env:ProgramFiles, ${env:ProgramFiles(x86)}
        try {
            $env:LOCALAPPDATA = "$d\local"; $env:ProgramFiles = "$d\pf"; ${env:ProgramFiles(x86)} = "$d\nenhuma"; $TT_Dir = "$d\tt"
            $script:TT_PastaSegura = $true;  $com = @((Find-TTFerramentas).Keys | Sort-Object) -join ' '
            $script:TT_PastaSegura = $false; $sem = @((Find-TTFerramentas).Keys | Sort-Object) -join ' '
        } finally { $env:LOCALAPPDATA, $env:ProgramFiles, ${env:ProgramFiles(x86)} = $antes }
        "$com | $sem" | Should Be 'Autoruns CrystalDiskInfo | CrystalDiskInfo'
    }
    It 'toda ferramenta vem por https e tem uma conferencia so: SHA256 (link com versao) ou assinatura (link da ultima)' {
        $l = @(Get-TTListaFerramentas)
        $ruins = foreach ($f in $l) {
            $com = [regex]::IsMatch((Split-Path $f.Url -Leaf), '\d[._]\d|hwi_\d')   # versao no nome do arquivo
            if ($f.Url -notlike 'https://*' -or $f.Url -notmatch '\.(zip|exe)$|LinkId=\d+$') { "$($f.Nome): link" }
            if ($f.Exe -match '\.\.|^\\|:' -or $f.Exe -notlike '*.exe' -or $f.Nome.Length -gt 40 -or -not $f.Detalhe) { "$($f.Nome): dados" }
            if ([bool]$f.Sha -eq [bool]$f.Assina -or ($f.Sha -and $f.Sha -cnotmatch '^[0-9a-f]{64}$')) { "$($f.Nome): conferencia" }
            if ($com -and -not $f.Sha) { "$($f.Nome): link com versao pede Sha" }
        }
        @($ruins) -join '; ' | Should BeNullOrEmpty
        foreach ($c in { $_.Nome }, { Get-TTPastaFerramenta $_ }, { Split-Path $_.Exe -Leaf }) { @($l | ForEach-Object $c | Select-Object -Unique).Count | Should Be $l.Count }
        $g = @($l | ForEach-Object { $_.Grupo }); $n = 1; for ($i = 1; $i -lt $g.Count; $i++) { if ($g[$i] -ne $g[$i - 1]) { $n++ } }
        $n | Should Be @($g | Select-Object -Unique).Count   # cada grupo num bloco so
    }
    Context 'baixar e abrir' {
        Mock Write-TT { $script:msg += "$Tipo $Msg" }
        Mock Write-TTEspera { }
        Mock Add-TTLog { }
        Mock Protect-TTPasta { [void][IO.Directory]::CreateDirectory($Caminho) }   # a de verdade pede administrador
        Mock Invoke-WebRequest { $script:baixado = $OutFile; $script:link = "$Uri"; [IO.File]::Copy($script:origem, $OutFile) }
        Mock Invoke-WebRequest { if (-not $script:pagina) { throw 'fora do ar' }; [pscustomobject]@{ Content = $script:pagina } } -ParameterFilter { "$Uri" -like '*/baixar.htm' }
        $TT_Dir = $d; $w = "$env:SystemRoot\System32\where.exe"
        BeforeEach {
            $script:TT_PastaSegura = $true; $script:msg = @(); $script:origem = $w
            [void][IO.Directory]::CreateDirectory("$d\zip\x64"); [IO.File]::WriteAllText("$d\zip\x64\a.exe", 'programa')
            Add-Type -AssemblyName System.IO.Compression.FileSystem; [IO.Compression.ZipFile]::CreateFromDirectory("$d\zip", "$d\a.zip")
        }
        It 'zip com o SHA certo: extrai na pasta protegida e nao deixa o zip para tras' {
            $script:origem = "$d\a.zip"; $sha = (Get-FileHash "$d\a.zip").Hash.ToLower()
            Save-TTFerramenta @{ Nome = 'A 1'; Url = 'https://exemplo.invalid/a.zip'; Exe = 'x64\a.exe'; Sha = $sha } | Should Be "$d\ferramentas\A1\x64\a.exe"
            Split-Path $script:baixado | Should Be "$d\ferramentas\A1"
            @(Get-ChildItem "$d\ferramentas\A1").Name -join ' ' | Should Be 'x64'
        }
        It 'executavel unico assinado: fica com o nome do programa' {
            Save-TTFerramenta @{ Nome = 'W'; Url = 'https://exemplo.invalid/latest'; Exe = 'w.exe'; Assina = 'Microsoft Windows'; Ini = 'a=1' } | Should Be "$d\ferramentas\W\w.exe"
            [IO.File]::ReadAllText("$d\ferramentas\W\w.ini") | Should Be 'a=1'
        }
        It 'fabricante sem link fixo: baixa a versao mais nova da pagina dele, nunca beta; com a pagina fora do ar, a de reserva' {
            $f = @{ Nome = 'R'; Url = 'https://exemplo.invalid/rar/r-730br.exe'; Pagina = 'https://exemplo.invalid/baixar.htm'; Link = '/rar/r-\d+br\.exe'; Exe = 'r.exe'; Assina = 'Microsoft Windows' }
            foreach ($c in '<a href="/rar/r-1000br.exe"><a href="/rar/r-731br.exe"><a href="/rar/r-1010b1br.exe"><a href="/rar/r-2000.exe"> = r-1000br', 'pagina sem os links = r-730br', ' = r-730br') {
                $script:pagina, $certo = $c -split ' = '
                Save-TTFerramenta $f | Should Be "$d\ferramentas\R\r.exe"
                $script:link | Should Be "https://exemplo.invalid/rar/$certo.exe"
            }
        }
        It 'SHA diferente, outra assinatura, zip estragado ou sem o programa: nada fica na maquina nem e aberto' {
            $zip = (Get-FileHash "$d\a.zip").Hash
            foreach ($f in @{ Exe = 'w.exe'; Url = 'https://exemplo.invalid/w'; Sha = '0' * 64 }, @{ Exe = 'w.exe'; Url = 'https://exemplo.invalid/w'; Assina = 'Outra Empresa' },
                @{ Exe = 'w.exe'; Url = 'https://exemplo.invalid/w.zip'; Assina = 'Microsoft Windows' }, @{ Exe = 'b.exe'; Url = 'https://exemplo.invalid/a.zip'; Sha = $zip; De = "$d\a.zip" },
                @{ Exe = 'x64\a.exe'; Url = 'https://exemplo.invalid/a.zip'; Assina = 'Microsoft Windows'; De = "$d\a.zip" }) {
                $script:origem = if ($f.De) { $f.De } else { $w }; $f.Nome = 'T'
                Save-TTFerramenta $f | Should BeNullOrEmpty
                Test-Path "$d\ferramentas\T" | Should Be $false
            }
            @($script:msg -like 'erro T: nao foi possivel baixar*').Count | Should Be 5
        }
        It 'sem a pasta protegida nao baixa nada' {
            $script:TT_PastaSegura = $false
            Save-TTFerramenta @{ Nome = 'W'; Url = 'https://exemplo.invalid/w'; Exe = 'w.exe'; Assina = 'Microsoft Windows' } | Should BeNullOrEmpty
            Assert-MockCalled Invoke-WebRequest -Exactly 0 -Scope It
        }
        It 'a que vence e baixada de novo' {
            [void][IO.Directory]::CreateDirectory("$d\ferramentas\MicrosoftSafetyScanner"); $a = "$d\ferramentas\MicrosoftSafetyScanner\msert.exe"; [IO.File]::WriteAllText($a, 'x')
            (Find-TTFerramentas)['Microsoft Safety Scanner'] | Should Be $a
            [IO.File]::SetLastWriteTime($a, (Get-Date).AddDays(-11))
            (Find-TTFerramentas)['Microsoft Safety Scanner'] | Should BeNullOrEmpty
        }
        It 'abre com a TEMP na pasta protegida e devolve a TEMP, mesmo com erro; argumento e dica so na copia baixada' {
            $antes = "$env:TEMP|$env:TMP"; $script:abriu = @()
            Mock Start-Process { $script:abriu += "$(Split-Path $FilePath -Leaf) [$ArgumentList] $($env:TEMP -eq "$d\ferramentas\temp" -and $env:TMP -eq $env:TEMP)"; if ($FilePath -like '*ruim*') { throw 'nao abriu' } }
            $f = @{ Nome = 'IP'; Exe = 'ip.exe'; Arg = '/X'; Dica = 'marque Executar' }
            Start-TTFerramenta $f "$d\ferramentas\IP\ip.exe"; "$env:TEMP|$env:TMP" | Should Be $antes
            Start-TTFerramenta $f 'C:\Program Files\IP\ip.exe'
            Start-TTFerramenta $f 'C:\Program Files\IP\ruim.exe'; "$env:TEMP|$env:TMP" | Should Be $antes
            $script:abriu -join '; ' | Should Be 'ip.exe [/X] True; ip.exe [] True; ruim.exe [] True'
            @($script:msg -like '*marque Executar').Count | Should Be 1
        }
        It 'a lista abre a que ja esta na maquina, baixa a que falta e so apaga as baixadas com o Sim' {
            [void][IO.Directory]::CreateDirectory("$d\ferramentas\Autoruns"); [IO.File]::WriteAllText("$d\ferramentas\Autoruns\Autoruns64.exe", 'x')
            Mock Save-TTFerramenta { $script:fez += "baixou $($F.Nome)"; if ($F.Nome -ne 'TCPView') { 'C:\x.exe' } }
            Mock Start-TTFerramenta { $script:fez += "abriu $($F.Nome)" }
            Mock Read-TTEscolha { $script:itens = $Itens; @($Itens | Where-Object { $_.Nome -in $script:quero }) }
            $script:fez = @(); $script:quero = 'Autoruns', 'TCPView', 'PuTTY'; Invoke-TTFerramentas
            $script:fez -join '; ' | Should Be 'baixou TCPView; baixou PuTTY; abriu PuTTY; abriu Autoruns'
            $script:itens[-1].Nome | Should Be 'Apagar as ferramentas baixadas'
            $script:quero = 'Apagar as ferramentas baixadas'
            Mock Read-TTSimNao { $false }; Invoke-TTFerramentas; Test-Path "$d\ferramentas\Autoruns" | Should Be $true
            Mock Read-TTSimNao { $true };  Invoke-TTFerramentas; Test-Path "$d\ferramentas" | Should Be $false
            Invoke-TTFerramentas; $script:itens[-1].Nome | Should Not Match 'Apagar'
        }
        It 'a tela azul (opcao E) so baixa o BlueScreenView se o tecnico aceitar' {
            Mock Find-TTFerramentas { @{} }; Mock Save-TTFerramenta { "novo $($F.Nome)" }
            Get-TTBlueScreenView | Should BeNullOrEmpty
            Get-TTBlueScreenView -Baixar | Should Be 'novo BlueScreenView'
        }
    }
    It 'pasta de dono estranho, com atalho dentro ou que nao existe nao e confiavel' {
        [void][IO.Directory]::CreateDirectory("$d\sub")
        $adm = (Get-Acl -LiteralPath $d).GetOwner([Security.Principal.SecurityIdentifier]).Value -in 'S-1-5-32-544', 'S-1-5-18'   # depende de rodar como administrador
        Test-TTPastaConfiavel $d | Should Be $adm
        cmd.exe /c mklink /J "$d\sub\atalho" "$env:SystemRoot" | Out-Null
        try { Test-TTPastaConfiavel $d | Should Be $false } finally { [IO.Directory]::Delete("$d\sub\atalho") }
        Test-TTPastaConfiavel "$d\nao-existe" | Should Be $false
    }
}

Describe 'Instalar aplicativos (opcao L)' {
    $d = Join-Path (Get-Item $env:TEMP).FullName "tt-teste-apps-$PID"
    AfterEach { if ([IO.Directory]::Exists($d)) { [IO.Directory]::Delete($d, $true) }; $script:TT_PrecisaReiniciar = $false; $script:TT_Janela = $null }
    Mock Write-TT { $script:msg += "$Tipo $Msg" }
    Mock Write-TTSeg { }
    Mock Write-TTEspera { }
    Mock Write-TTValor { }
    Mock Add-TTLog { }
    $TT_Dir = $d
    It 'todo app vem do site do fabricante e tem uma conferencia so: assinatura (link da ultima) ou SHA256 (link com versao)' {
        $l = @(Get-TTListaApps)
        $ruins = foreach ($f in $l) {
            if ($f.Url -notmatch '^https://(officecdn\.microsoft\.com|go\.microsoft\.com|aka\.ms|dl\.google\.com|ardownload2\.adobe\.com|github\.com/ip7z|www\.rarlab\.com|download\.anydesk\.com)/') { "$($f.Nome): endereco" }
            if ([bool]$f.Sha -eq [bool]$f.Assina -or ($f.Sha -and $f.Sha -cnotmatch '^[0-9a-f]{64}$')) { "$($f.Nome): conferencia" }
            if ((Split-Path $f.Url -Leaf) -match '\d{4}[-_]' -and -not $f.Sha) { "$($f.Nome): link com versao pede Sha" }
            if (-not $f.Detalhe -or -not $f.Tem -or (-not $f.Arg -and $f.Exe -notlike '*.msi')) { "$($f.Nome): dados" }
            if ($f.Pagina -and (-not $f.Assina -or ([uri]$f.Pagina).Host -ne ([uri]$f.Url).Host -or $f.Url -notmatch "$($f.Link)$")) { "$($f.Nome): pagina" }
        }
        @($ruins) -join '; ' | Should BeNullOrEmpty
        # Cada um apaga a propria pasta no fim: nao pode ser a de uma ferramenta da opcao F
        $p = @($l + @(Get-TTListaFerramentas) | ForEach-Object { Get-TTPastaFerramenta $_ }); @($p | Select-Object -Unique).Count | Should Be $p.Count
    }
    It 'reconhece o que ja esta instalado pelo nome em Aplicativos' {
        foreach ($c in 'Microsoft 365 Apps para empresas - pt-br = Microsoft 365 (Office)', 'Microsoft Office Home and Business 2021 - pt-br = Microsoft 365 (Office)', 'Office 16 Click-to-Run Extensibility Component = ',
            'MSTeams = Teams', 'Microsoft Visual C++ v14 Redistributable (x64) - 14.50.35719 = Visual C++ x64', 'Microsoft Visual C++ 2015-2022 Redistributable (x86) - 14.38.33135 = Visual C++ x86',
            'Microsoft Visual C++ 2010  x64 Redistributable - 10.0.40219 = ', 'Microsoft OneDrive = ', 'Google Chrome = Google Chrome', 'Adobe Acrobat (64-bit) = Adobe Acrobat Reader', '7-Zip 26.06 (x64) = 7-Zip', 'WinRAR 7.30 (64-bit) = WinRAR', 'AnyDesk = AnyDesk', 'Microsoft Edge = Microsoft Edge', 'Microsoft Edge WebView2 Runtime = ') {
            $n = ($c -split ' = ')[0]
            "$n = $(@(Get-TTListaApps | Where-Object { $n -match $_.Tem } | ForEach-Object { $_.Nome }) -join ',')" | Should Be $c
        }
    }
    Context 'instalar um' {
        Mock Save-TTFerramenta { if ($script:baixa) { $p = "$d\ferramentas\X"; [void][IO.Directory]::CreateDirectory($p); [IO.File]::WriteAllText("$p\$($F.Exe)", 'x'); "$p\$($F.Exe)" } }
        Mock Get-TTNomesInstalados { if ($script:demora-- -le 0) { $script:tem } }
        Mock Start-Sleep { }
        Mock Invoke-TTPrograma {
            $script:rodou += "$(Split-Path $Exe -Leaf) $Argumentos"; $script:tempo = $env:TEMP -eq "$d\ferramentas\X\temp" -and $env:TMP -eq $env:TEMP
            $script:xml = if (Test-Path "$d\ferramentas\X\config.xml") { [IO.File]::ReadAllText("$d\ferramentas\X\config.xml") }
            & $Linha '{'; & $Linha "E`0s`0t`0a`0"; & $Linha '  "success": true'; $script:cod
        }
        BeforeEach { $script:msg = @(); $script:rodou = @(); $script:baixa = $true; $script:cod = 0; $script:tem = 'Outro', 'Programa X' }
        It 'roda com a TEMP na pasta protegida, apaga o instalador e devolve a TEMP' {
            $antes = "$env:TEMP|$env:TMP"
            Install-TTApp @{ Nome = 'X'; Exe = 'x.exe'; Arg = '/S /c "{0}\config.xml"'; Tem = '^Programa X'; Xml = '<a/>'; Depois = { Write-TT 'fim' ok } }
            Install-TTApp @{ Nome = 'X'; Exe = 'x.msi'; Tem = '^Programa X' }
            $script:rodou -join '; ' | Should Be "x.exe /S /c `"$d\ferramentas\X\config.xml`"; msiexec.exe /i `"$d\ferramentas\X\x.msi`" /qn /norestart"
            $script:tempo | Should Be $true
            "$env:TEMP|$env:TMP" | Should Be $antes
            Test-Path "$d\ferramentas\X" | Should Be $false
            $script:msg -join '; ' | Should Be 'dim "success": true; ok fim; dim "success": true'
            $script:TT_PrecisaReiniciar | Should Be $false
        }
        It 'instalador que termina antes de o programa entrar na lista (WinRAR) nao vira falha' {
            $script:demora = 3
            Install-TTApp @{ Nome = 'X'; Exe = 'x.exe'; Arg = '/S'; Tem = '^Programa X'; Depois = { Write-TT 'fim' ok } }
            $script:msg[-1] | Should Be 'ok fim'
            Assert-MockCalled Start-Sleep -Exactly 3 -Scope It
        }
        It 'pede reinicio so quando o instalador pede' {
            $script:cod = 3010; Install-TTApp @{ Nome = 'X'; Exe = 'x.exe'; Arg = '/S'; Tem = '^Programa X' }
            $script:TT_PrecisaReiniciar | Should Be $true
        }
        It 'download que falhou, codigo de erro ou programa que nao aparece: erro com o motivo, e o instalador nao fica' {
            foreach ($c in 'False 0 ^Programa X = nada foi instalado', 'True -2147024891 ^Programa X = codigo 0x80070005', 'True 17002 ^Programa X = codigo 17002', 'True 0 ^Nao tem = nao aparece instalado') {
                $b, $n, $tem = ($c -split ' = ')[0] -split ' ', 3; $script:baixa = $b -eq 'True'; $script:cod = [int]$n
                $e1 = try { Install-TTApp @{ Nome = 'X'; Exe = 'x.exe'; Arg = '/S'; Tem = $tem; Depois = { throw 'nao era para chegar aqui' } } } catch { $_.Exception.Message }
                $e1 | Should Match ($c -split ' = ')[1]
                Test-Path "$d\ferramentas\X" | Should Be $false
            }
            $script:rodou.Count | Should Be 3
        }
    }
    Context 'a tela' {
        Mock Get-TTNomesInstalados { $script:tem }
        Mock Install-TTApp { $script:xml = $F.Xml; $script:fez += "$($F.Nome) $([regex]::Match("$($F.Xml)", 'Product ID="(\w+)"').Groups[1].Value)".Trim() }
        Mock Read-TTEscolha { $script:itens = $Itens; @($Itens | Where-Object { $_.Nome -in $script:quero }) }
        Mock Read-TTSimNao { $script:perg += 'confirma'; $script:sim }
        Mock Read-TTUma { $script:plano }
        Mock Read-TT { $script:plano }
        BeforeEach { $script:msg = @(); $script:fez = @(); $script:perg = @(); $script:sim = $true; $script:tem = @('Google Chrome'); $script:quero = @('Microsoft 365 (Office)') }
        It 'o plano escolhido vira o produto certo, na janela e no texto' {
            foreach ($j in $null, @{ Fila = New-Object 'Collections.Concurrent.ConcurrentQueue[object]' }) {
                $script:TT_Janela = $j; $script:fez = @()
                foreach ($p in 1..6) { $script:plano = "$p"; Invoke-TTInstalar }
                @($script:fez | ForEach-Object { ($_ -split ' ')[-1] }) -join ' ' | Should Be 'O365BusinessRetail O365BusinessEEANoTeamsRetail O365ProPlusRetail O365ProPlusEEANoTeamsRetail O365HomePremRetail HomeBusiness2024Retail'
            }
        }
        It 'o arquivo de configuracao do Office e XML valido, sem fixar 32 ou 64 bits' {
            $script:plano = '1'; Invoke-TTInstalar
            $x = [xml]$script:xml
            $x.Configuration.Add.Product.ID | Should Be 'O365BusinessRetail'
            $x.Configuration.Add.Product.Language.Fallback | Should Be 'pt-br'
            $x.Configuration.Add.OfficeClientEdition | Should BeNullOrEmpty
        }
        It 'cancelar a licenca ou nao confirmar nao instala nada, nem os outros' {
            $script:quero = 'Microsoft 365 (Office)', 'Teams'
            $script:plano = '0'; Invoke-TTInstalar; $script:perg.Count | Should Be 0
            $script:plano = '9'; Invoke-TTInstalar; $script:perg.Count | Should Be 0
            $script:plano = '1'; $script:sim = $false; Invoke-TTInstalar; $script:perg.Count | Should Be 1
            $script:fez.Count | Should Be 0
        }
        It 'avisa se ja tem outro Office; sem Office na escolha, nao pergunta a licenca' {
            $script:tem = @('Microsoft Office Home and Business 2019 - pt-br'); $script:plano = '1'; Invoke-TTInstalar
            "$($script:msg -like 'aviso Ja tem nesta maquina*')" | Should Match 'Home and Business 2019.*opcao O'
            $script:itens[0].Estado | Should Be 'instalado'
            $script:fez = @(); $script:msg = @(); $script:plano = $null; $script:quero = 'Teams', 'AnyDesk'; Invoke-TTInstalar
            $script:fez -join '; ' | Should Be 'Teams; AnyDesk'
            @($script:msg -like 'aviso*').Count | Should Be 0
        }
        It 'um que falha nao impede o proximo' {
            Mock Install-TTApp { if ($F.Nome -eq 'Teams') { throw 'nada foi instalado' }; $script:fez += $F.Nome }
            $script:quero = 'Teams', 'AnyDesk'; Invoke-TTInstalar
            $script:fez -join '; ' | Should Be 'AnyDesk'
            @($script:msg -like 'erro falhou: nada foi instalado').Count | Should Be 1
        }
    }
}

Describe 'Usuarios da maquina (opcao U)' {
    $eu = [Security.Principal.WindowsIdentity]::GetCurrent().User.Value
    $m = 'S-1-5-21-1-2-3'; $dom = 'S-1-5-21-7-8-9'; $entra = 'S-1-12-1-5-6-7'
    $nomes = @{ "$m-500" = 'PC\Administrador'; "$m-501" = 'PC\Convidado'; "$m-1001" = 'PC\ana'; "$m-1002" = 'PC\bruno'; "$m-1003" = 'PC\velho'; "$dom-512" = 'EMPRESA\Admins. do Dominio'; "$dom-513" = 'EMPRESA\Usuarios do Dominio'
        "$dom-1200" = 'EMPRESA\carla'; "$entra-1" = 'AzureAD\DaniLima'; 'S-1-5-11' = 'AUTORIDADE NT\Usuarios autenticados'; 'S-1-1-0' = 'Todos'; $eu = 'PC\eu' }
    Mock Get-TTSidsAdmins { $script:adm }
    Mock Get-TTNomeSid { $nomes[$Sid] }
    Mock Get-TTSidsLogados { "$m-1002" }
    Mock Get-TTLigacao { $script:lig }
    Mock Get-CimInstance { foreach ($u in "$m-500 True", "$m-501 True", "$m-1001 False Ana Souza", "$m-1002 False", "$m-1003 True") { $s, $x, $n = $u -split ' ', 3; if ($Filter -notlike '*Disabled*' -or $x -eq 'True') { [pscustomobject]@{ SID = $s; Disabled = $x -eq 'True'; FullName = $n } } } } -ParameterFilter { $ClassName -eq 'Win32_UserAccount' }
    Mock Get-CimInstance { foreach ($s in "$m-1001", "$dom-1200", "$dom-9999", "$entra-1", 'S-1-5-82-1-2') { [pscustomobject]@{ SID = $s } } } -ParameterFilter { $ClassName -eq 'Win32_UserProfile' }
    # O grupo de mentira: Add e Remove mudam $script:adm, como o Windows faria
    Mock Get-TTGrupoAdmins { New-Object psobject | Add-Member ScriptMethod Invoke { param($o, $q) $s = $q -replace '^WinNT://'; $script:fez += "$o $s"
            if ($script:recusa) { throw 'Acesso negado.' }; $script:adm = @(if ($o -eq 'Add') { $script:adm + $s } else { $script:adm | Where-Object { $_ -ne $s } }) } -PassThru }
    Mock Write-TT { $script:msg += "$Tipo $Msg" }
    Mock Write-TTSeg { }
    Mock Write-TTValor { $script:msg += "$Rotulo=$Valor" }
    Mock Add-TTLog { }
    # $script:quero = o que o tecnico escolhe, uma escolha por volta da lista: 'conta > acao'. Acabou a fila = Voltar.
    Mock Read-TTAcaoConta { $script:linhas = $Linhas; $q, $script:quero = @($script:quero); if (-not $q) { return }; $c, $a = $q -split ' > '
        $x = @(($Linhas | Where-Object { $_.Nome -eq $c }).Itens | Where-Object { -not $a -or $_.Titulo -like "$a*" }); if (-not $x) { $script:msg += "SEM $q" }; $x[0] }
    BeforeEach { $script:adm = @("$m-500", "$m-1001"); $script:fez = @(); $script:msg = @(); $script:recusa = $false; $script:lig = 'dominio empresa.local'; $script:quero = @() }

    It 'lista quem e administrador e as outras contas; o que e do Windows ou da empresa fica fixo' {
        $script:adm = "$m-500", "$m-1001", "$m-1003", "$dom-512", "$dom-7777", "$entra-9", 'S-1-5-11', $eu
        $c = @(Get-TTContasAdmins)
        @($c | Where-Object Fixo | ForEach-Object Nome) -join '; ' | Should Be 'PC\Administrador; EMPRESA\Admins. do Dominio; Funcao do Entra ID'
        @($c | Where-Object { -not $_.Fixo } | ForEach-Object { "$($_.Nome) $($_.Estado)" }) -join '; ' | Should Be "PC\ana admin; PC\velho admin; $dom-7777 admin; AUTORIDADE NT\Usuarios autenticados admin; PC\eu admin; PC\bruno comum; EMPRESA\carla comum; AzureAD\DaniLima comum"
        $t = @{}; foreach ($x in $c) { $t[$x.Nome] = $x.Detalhe }
        $t['PC\ana'], $t['PC\velho'], $t['PC\bruno'], $t["$dom-7777"], $t['EMPRESA\carla'], $t['AzureAD\DaniLima'] -join ' | ' |
            Should Be 'conta local Ana Souza | conta local desativada | conta local; logado agora | conta apagada, ou dominio fora do ar | conta ou grupo do dominio | conta do Microsoft 365 (Entra ID)'
        @($c | Where-Object Risco | ForEach-Object Nome) -join '; ' | Should Be 'PC\eu'   # tirar quem abriu o TecnoTools: em amarelo
    }
    It 'nunca deixa a maquina sem um administrador que consiga entrar' {
        foreach ($c in "$m-500 $m-1001 = nao", "$m-500 $m-1001 $m-1003 = nao", "$m-500 $m-1001 $dom-7777 = nao", "$m-500 $m-1001 $m-1002 = sai", "$m-1001 $dom-512 = sai", "$m-1001 $entra-9 = sai") {
            $script:adm = @(($c -split ' = ')[0] -split ' '); $script:fez = @()
            $r = try { Set-TTAdmin "$m-1001" $false; 'sai' } catch { if ($_.Exception.Message -match 'sem administrador ativo') { 'nao' } else { $_.Exception.Message } }
            "$(($c -split ' = ')[0]) = $r" | Should Be $c
            $script:fez.Count | Should Be ([int]($r -eq 'sai'))
        }
    }
    It 'recusa do Windows aparece com o motivo' {
        $script:recusa = $true
        $e1 = try { Set-TTAdmin "$m-1002" $true } catch { $_.Exception.Message }; $e1 | Should Match 'Acesso negado'
    }
    Context 'o Windows aceita e nao grava' {
        Mock Get-TTGrupoAdmins { New-Object psobject | Add-Member ScriptMethod Invoke { } -PassThru }
        It 'nao passa por feita' {
            $e1 = try { Set-TTAdmin "$m-1002" $true } catch { $_.Exception.Message }; $e1 | Should Match 'nao gravou'
        }
    }
    Context 'a tela' {
        Mock Read-TTSimNao { $script:sim }
        Mock Read-TT { $script:digita }
        Mock Get-TTSidConta { @($nomes.Keys | Where-Object { $nomes[$_] -eq $Conta })[0] }
        BeforeEach { $script:sim = $true; $script:digita = '' }
        It 'torna e tira administrador, e a lista volta atualizada depois de cada acao' {
            $script:quero = 'PC\bruno > Tornar', 'PC\ana > Tirar'; Invoke-TTUsuarios
            $script:fez -join '; ' | Should Be "Add $m-1002; Remove $m-1001"
            $script:adm -join ' ' | Should Be "$m-500 $m-1002"
            @($script:linhas | Where-Object Id -match '^\d' | ForEach-Object { "$($_.Id) $($_.Nome) $($_.Estado)" }) -join '; ' | Should Be '1 PC\bruno admin; 2 AzureAD\DaniLima comum; 3 EMPRESA\carla comum; 4 PC\ana comum; 5 PC\Administrador admin; 6 PC\velho comum'
            $script:msg -join ' | ' | Should Match 'sair do Windows e entrar de novo'
        }
        It 'cada conta so mostra o que da para fazer com ela' {
            $script:adm += "$dom-512"; Invoke-TTUsuarios
            $a = @{}; foreach ($l in $script:linhas) { $a[$l.Nome] = @($l.Acoes | ForEach-Object { ($_ -split ' ')[0] }) -join ' ' }
            $a['PC\ana'], $a['PC\velho'], $a['PC\Administrador'], $a['EMPRESA\carla'] -join ' | ' | Should Be 'Tirar Trocar Desativar Excluir | Tornar Trocar Reativar Excluir | Trocar Reativar | Tornar'
            $a.ContainsKey('EMPRESA\Admins. do Dominio') | Should Be $false
            $script:msg -join ' | ' | Should Match 'Nao mudam por aqui=EMPRESA\\Admins. do Dominio \('
        }
        It 'sem o Sim nada muda' {
            $script:sim = $false; $script:quero = 'PC\bruno > Tornar'; Invoke-TTUsuarios
            $script:fez.Count | Should Be 0
        }
        It 'conta digitada: so adiciona, e so pessoa ou grupo da empresa' {
            foreach ($c in 'EMPRESA\carla = Add', 'PC\ana = ja faz parte', ' = Cancelado', 'EMPRESA\nao-existe = nao encontrada', 'Todos = nao serve', 'AUTORIDADE NT\Usuarios autenticados = nao serve', 'EMPRESA\Usuarios do Dominio = nao serve', 'PC\Convidado = nao serve', 'PC\Administrador = ja faz parte') {
                $script:digita, $esperado = $c -split ' = '; $script:adm = @("$m-500", "$m-1001", "$m-1002"); $script:fez = @(); $script:msg = @()
                $script:quero = 'Adicionar administrador pelo e-mail ou nome'; Invoke-TTUsuarios
                "$($script:digita) = $([regex]::Match("$($script:fez) $($script:msg)", 'Add|Remove|Cancelado|nao encontrada|nao serve|ja faz parte').Value)" | Should Be $c
                $script:fez.Count | Should Be ([int]($esperado -eq 'Add'))
            }
        }
    }
    Context 'e-mail da empresa' {
        Mock Read-TTSimNao { $true }
        Mock Read-TT { $script:digita }
        Mock Add-TTAdminEmail { $script:fez += "Windows procura $Conta" }
        Mock Get-TTSidConta { if ($Conta -eq 'dani@empresa.com' -and $script:lig) { 'S-1-12-1-5-6-7-1' } }   # $entra tambem existe dentro da funcao
        $ad = 'Adicionar administrador pelo e-mail ou nome'
        It 'em maquina no Entra ID adiciona; quem nunca entrou no PC, o Windows procura; fora dela explica por que nao' {
            $script:lig = 'Entra ID'; $script:digita = 'dani@empresa.com'; $script:quero = $ad; Invoke-TTUsuarios
            $script:fez -join '; ' | Should Be "Add $entra-1"
            $script:msg -join ' | ' | Should Match 'AzureAD\\DaniLima \(dani@empresa.com\)'
            $script:fez = @(); $script:digita = 'nova@empresa.com'; $script:quero = $ad; Invoke-TTUsuarios
            $script:fez -join '; ' | Should Be 'Windows procura AzureAD\nova@empresa.com'
            $script:fez = @(); $script:digita = 'nova@x.com" /delete'; $script:quero = $ad; Invoke-TTUsuarios; $script:fez.Count | Should Be 0
            foreach ($d in 'dani@empresa.com', '73d664e4-0886-4a73-b745-c694da45ddb4') { $script:lig = @(); $script:msg = @(); $script:digita = $d; $script:quero = $ad; Invoke-TTUsuarios; $script:msg -join ' ' | Should Match 'nao esta ligada ao Entra ID' }
            $script:fez.Count | Should Be 0
        }
    }
    Context 'criar conta e trocar senha' {
        # Conta de mentira: anota o que o Windows receberia
        Mock Get-TTUsuarioAdsi { $script:fez += "$(if ($Novo) { 'nova' } else { 'abre' }) $Nome"
            New-Object psobject | Add-Member ScriptMethod SetPassword { param($p) if ($p -eq 'fraca') { throw 'A senha nao atende a politica.' }; $script:fez += "senha $p" } -PassThru | Add-Member ScriptMethod SetInfo { $script:fez += 'grava' } -PassThru |
                Add-Member ScriptMethod Get { 0x221 } -PassThru | Add-Member ScriptMethod Put { param($k, $v) $script:fez += "$k 0x{0:x}" -f $v } -PassThru }
        Mock Get-TTSidConta { if ($script:fez -contains 'grava') { "$m-1010" } elseif ($Conta -like '*\ana') { "$m-1001" } }
        Mock Get-TTGrupo { New-Object psobject | Add-Member ScriptMethod Invoke { param($o, $q) $script:fez += "grupo Usuarios $o" } -PassThru }
        Mock Get-TTSidsGrupo { "$m-1010" }
        Mock Get-LocalUser { [pscustomobject]@{ PrincipalSource = $script:origem } }
        Mock Read-TTSimNao { if ($Pergunta -like 'Tornar*') { $script:vira } elseif ($Pergunta -like 'Sem senha*') { $script:semSenha } else { $script:sim } }
        Mock Read-TT { $r, $script:resp = $script:resp; $r }
        Mock Read-TTLinha { $r, $script:senhas = $script:senhas; if ($r) { ConvertTo-SecureString $r -AsPlainText -Force } else { New-Object securestring } }
        BeforeEach { $script:sim = $true; $script:semSenha = $false; $script:vira = $false; $script:origem = 'Local'; $script:log = @() }
        Mock Add-TTLog { $script:log += "$args $Linha $Texto $Msg" }
        function Criar([string[]]$Nomes, [string[]]$Senhas) { $script:fez = @(); $script:quero = 'Criar usuario local'; $script:resp = $Nomes; $script:senhas = $Senhas; Invoke-TTUsuarios }

        It 'cria com senha sem vencimento e no grupo Usuarios; administrador so com o Sim' {
            Criar 'joao' 'Ab1', 'Ab1'
            $script:fez -join '; ' | Should Be 'nova joao; senha Ab1; grava; grupo Usuarios Add; abre joao; UserFlags 0x10221; grava'
            $script:vira = $true; Criar 'joao' 'Ab1', 'Ab1'
            $script:fez[-1] | Should Be "Add $m-1010"
        }
        It 'sem senha: so depois de um Sim, e a confirmacao diz que vai sem senha' {
            Criar 'joao' ''; $script:fez.Count | Should Be 0
            $script:semSenha = $true; $script:msg = @(); Criar 'joao' ''
            $script:fez -join '; ' | Should Be 'nova joao; senha ; grava; grupo Usuarios Add; abre joao; UserFlags 0x10221; grava'
            $script:msg -join ' | ' | Should Match 'joao \(usuario comum, SEM SENHA\)'
        }
        It 'a senha nunca aparece na tela nem no log' {
            Criar 'joao' 'Segredo-1', 'Segredo-1'
            "$($script:msg) $($script:log)" | Should Not Match 'Segredo'
        }
        It 'nome ruim ou repetido pergunta de novo; senhas diferentes tambem; vazio cancela' {
            Criar 'x@y.com', 'ana', 'a/b', 'um-nome-comprido-demais', 'joao' 'Ab1', 'ab1', 'Ab2', 'Ab2'
            @($script:msg -match 'Digite outro nome').Count | Should Be 4
            @($script:msg -match 'nao ficaram iguais').Count | Should Be 1
            $script:fez -contains 'senha Ab2' | Should Be $true
            Criar ''; $script:fez.Count | Should Be 0
            $script:sim = $false; Criar 'joao' 'Ab1', 'Ab1'; $script:fez.Count | Should Be 0
        }
        It 'senha recusada pelo Windows aparece com o motivo, e a conta nao e criada' {
            Criar 'joao' 'fraca', 'fraca'
            $script:msg -join ' ' | Should Match 'falhou: A senha nao atende'
            $script:fez -join '; ' | Should Be 'nova joao'
        }
        It 'troca a senha da conta escolhida; em branco cancela; conta Microsoft pessoal nao troca por aqui' {
            Mock Get-CimInstance { [pscustomobject]@{ SID = "$m-1002"; Name = 'bruno'; Disabled = $false } } -ParameterFilter { $ClassName -eq 'Win32_UserAccount' }
            $script:semSenha = $true; $t = 'PC\bruno > Trocar'
            $script:quero = $t; $script:senhas = 'Nova1', 'Nova1'; Invoke-TTUsuarios; $script:fez -join '; ' | Should Be 'abre bruno; senha Nova1'
            $script:fez = @(); $script:quero = $t; $script:senhas = @(''); Invoke-TTUsuarios; $script:fez.Count | Should Be 0
            $script:origem = 'MicrosoftAccount'; $script:quero = $t; $script:senhas = 'Nova1', 'Nova1'; Invoke-TTUsuarios
            $script:fez.Count | Should Be 0; $script:msg -join ' ' | Should Match 'account.microsoft.com'
        }
    }
    Context 'desativar, reativar e excluir' {
        # Contas de mentira em $script:contas: nome -> SID, desativada, ja teve senha
        Mock Get-CimInstance { foreach ($n in @($script:contas.Keys)) { $c = $script:contas[$n]; if ($Filter -notlike '*Disabled*' -or $c.Des) { [pscustomobject]@{ SID = $c.Sid; Name = $n; Disabled = $c.Des } } } } -ParameterFilter { $ClassName -eq 'Win32_UserAccount' }
        Mock Get-CimInstance { if ($Filter -match "SID='(.+)'" -and $matches[1] -in "$m-1001", "$m-1002") { New-CimInstance -ClientOnly -Namespace root/cimv2 -ClassName Win32_UserProfile -Property @{ SID = $matches[1]; LocalPath = "TestDrive:\$($matches[1])"; Loaded = $script:aberto } } } -ParameterFilter { $ClassName -eq 'Win32_UserProfile' }
        Mock Remove-CimInstance { $script:fez += 'apaga pasta' }
        Mock Remove-TTUsuarioAdsi { if ($script:recusa) { throw 'Acesso negado.' }; $script:fez += "exclui $Nome"; $script:contas.Remove($Nome) }
        Mock Get-TTUsuarioAdsi { $script:alvo = $script:contas[$Nome]; New-Object psobject | Add-Member ScriptMethod Get { if ($script:alvo.Des) { 0x223 } else { 0x221 } } -PassThru | Add-Member ScriptMethod SetInfo { } -PassThru |
            Add-Member ScriptMethod Put { param($k, $v) $script:fez += "$k 0x{0:x}" -f $v; if (-not $script:recusa) { $script:alvo.Des = [bool]($v -band 2) } } -PassThru }
        Mock Get-LocalUser { [pscustomobject]@{ PasswordLastSet = $(if ("$SID" -notlike '*-500') { Get-Date }) } }
        Mock Get-TTSidsLogados { $script:on }
        Mock Read-TTSimNao { $script:msg += $Pergunta; if ($Pergunta -like 'Apagar*') { $script:apaga } else { $script:sim } }
        BeforeEach { $script:sim = $true; $script:apaga = $false; $script:aberto = $false; $script:on = @(); $script:adm = @("$m-500", "$m-1001", $eu)
            $script:contas = [ordered]@{ Administrador = @{ Sid = "$m-500"; Des = $true }; ana = @{ Sid = "$m-1001"; Des = $false }; bruno = @{ Sid = "$m-1002"; Des = $false }; velho = @{ Sid = "$m-1003"; Des = $true } } }
        function Fazer([string[]]$O) { $script:fez = @(); $script:quero = $O; Invoke-TTUsuarios }

        It 'desativa e reativa; Administrador interno sem senha nao e ativado' {
            Fazer 'PC\bruno > Desativar'; $script:contas.bruno.Des | Should Be $true; $script:fez -join '; ' | Should Be 'UserFlags 0x223'
            Fazer 'PC\velho > Reativar'; $script:contas.velho.Des | Should Be $false; $script:fez -join '; ' | Should Be 'UserFlags 0x221'
            Fazer 'PC\Administrador > Reativar'; $script:fez.Count | Should Be 0; $script:msg -join ' ' | Should Match 'nunca teve senha'
        }
        It 'nao desativa nem exclui o ultimo administrador ativo; com outro no lugar, desativa' {
            $script:adm = @("$m-500", "$m-1001")
            foreach ($q in 'Desativar', 'Excluir') { $script:msg = @(); Fazer "PC\ana > $q"; $script:msg -join ' ' | Should Match 'falhou: a maquina ficaria sem administrador ativo'; $script:fez.Count | Should Be 0 }
            Fazer 'PC\bruno > Tornar', 'PC\ana > Desativar'
            $script:fez -join '; ' | Should Be "Add $m-1002; UserFlags 0x223"
        }
        It 'excluir: os arquivos so saem com o Sim, e a conta some da lista' {
            Fazer 'PC\bruno > Excluir'
            $script:fez -join '; ' | Should Be 'exclui bruno'; $script:msg -join ' ' | Should Match 'e manter TestDrive.*Os arquivos continuam em'
            @($script:linhas | Where-Object { $_.Nome -eq 'PC\bruno' -and @($_.Itens).Count -gt 1 }).Count | Should Be 0
            $script:msg = @(); $script:apaga = $true; Fazer 'PC\ana > Excluir'
            $script:fez -join '; ' | Should Be 'exclui ana; apaga pasta'; $script:msg -join ' ' | Should Match 'e APAGAR TestDrive'
        }
        It 'excluir: sem a confirmacao, com a conta em uso ou com recusa do Windows, nenhum arquivo e apagado' {
            $x = 'PC\bruno > Excluir'; $script:apaga = $true
            $script:sim = $false; Fazer $x; $script:fez.Count | Should Be 0
            $script:sim = $true; $script:aberto = $true; Fazer $x; $script:fez.Count | Should Be 0; $script:msg -join ' ' | Should Match 'em uso'
            $script:aberto = $false; $script:on = "$m-1002"; Fazer $x; $script:fez.Count | Should Be 0
            $script:on = @(); $script:recusa = $true; Fazer $x; $script:fez.Count | Should Be 0; $script:msg -join ' ' | Should Match 'falhou: Acesso negado'
        }
        It 'pasta que nao sai inteira aparece como falha' {
            [void](New-Item "TestDrive:\$m-1002" -ItemType Directory); $script:apaga = $true; Fazer 'PC\bruno > Excluir'
            $script:msg -join ' ' | Should Match 'falhou: a conta foi excluida, mas sobrou arquivo'; $script:fez[-1] | Should Be 'apaga pasta'
        }
        It 'a conta que abriu o TecnoTools nao se desativa nem se exclui' {
            $script:contas = [ordered]@{ eu = @{ Sid = $eu; Des = $false }; ana = @{ Sid = "$m-1001"; Des = $false } }
            foreach ($q in 'Desativar', 'Excluir') { $script:msg = @(); Fazer "PC\eu > $q"; $script:msg -join ' ' | Should Match 'eu abriu o TecnoTools'; $script:fez.Count | Should Be 0 }
        }
    }
}
Describe 'Usuarios da maquina: escolher na lista' {
    Mock Write-TT { }
    Mock Write-TTSeg { }
    Mock Read-TT { $r, $script:resp = @($script:resp); $r }
    AfterEach { $script:TT_Janela = $null }
    $linhas = @{ Id = 'N'; Nome = 'nova'; Itens = @([pscustomobject]@{ Nome = 'criar' }) }, @{ Id = 1; Nome = 'ana'; Itens = @(foreach ($a in 'x', 'y') { [pscustomobject]@{ Nome = "ana $a"; Titulo = $a } }); Acoes = 'x', 'y' }
    # vazio = saiu da lista; nao = desistiu so desta conta
    $casos = @{ '1,2' = 'ana y'; 'n' = 'criar'; '1,' = 'nao'; '1,3' = 'nao'; '9' = 'nao'; '' = 'vazio'; '0' = 'vazio' }
    function Dizer($R) { if ($null -eq $R) { 'vazio' } elseif ($R) { $R.Nome } else { 'nao' } }

    It 'no menu de texto: numero da conta e depois o da acao' {
        foreach ($c in $casos.Keys) { $script:resp = $c -split ','; "$c = $(Dizer (Read-TTAcaoConta $linhas))" | Should Be "$c = $($casos[$c])" }
    }
    It 'na janela: a linha manda o menu junto e responde conta:acao' {
        $r = New-Object 'Collections.Concurrent.BlockingCollection[object]'; foreach ($x in '1:2', 'N', '1:9', '0') { $r.Add($x) }
        $script:TT_Janela = @{ Fila = New-Object 'Collections.Concurrent.ConcurrentQueue[object]'; Respostas = $r; Fechou = $false }
        @(foreach ($i in 1..4) { Dizer (Read-TTAcaoConta $linhas) }) -join ' | ' | Should Be 'ana y | criar | nao | vazio'
        $m = $null; [void]$script:TT_Janela.Fila.TryDequeue([ref]$m)
        @($m.Itens | ForEach-Object { "$($_.Id) $($_.Acoes -join '/')" }) -join '; ' | Should Be 'N ; 1 x/y'
    }
}
Describe 'Usuarios da maquina: leitura de verdade' {
    It 'acha o grupo pelo SID, em qualquer idioma, e as contas digitadas' {
        @(Get-TTSidsAdmins) -match '-500$' | Should Not BeNullOrEmpty   # a conta interna sempre faz parte
        $adm = @(Get-CimInstance Win32_UserAccount -Filter 'LocalAccount=True' | Where-Object SID -like '*-500')[0]
        foreach ($c in $adm.Name, "$env:COMPUTERNAME\$($adm.Name)", " .\$($adm.Name) ") { Get-TTSidConta $c | Should Be $adm.SID }
        foreach ($c in 'conta-que-nao-existe', 'ninguem@exemplo.invalid', 'DOMINIO-X\ninguem') { Get-TTSidConta $c | Should BeNullOrEmpty }
        Get-TTSidConta '73d664e4-0886-4a73-b745-c694da45ddb4' | Should Be 'S-1-12-1-1943430372-1249052806-2496021943-3034400218'   # ID de objeto do Entra
        Test-TTNomeUsuario $env:COMPUTERNAME | Should Match 'nome do computador'; Test-TTNomeUsuario $adm.Name | Should Match 'ja existe'; Test-TTNomeUsuario 'tt-livre' | Should BeNullOrEmpty
    }
}

Describe 'Melhorias do Windows (opcao M)' {
    $k = "HKCU:\Software\TecnoTools-Teste-$PID"
    AfterEach { if (Test-Path $k) { Remove-Item $k -Recurse -Force }; $script:TT_Janela = $null }
    Mock Write-TT { $script:msg += $Msg }
    Mock Write-TTSeg { $script:seg += $Texto }
    Mock Write-TTEspera { }
    Mock Add-TTLog { }
    Mock Get-TTTarefa { if ($script:tar.Contains($Caminho)) { $script:tar[$Caminho] } }   # agenda de mentira
    $script:tar = @{}

    It 'aplica e desfaz numero, texto, binario e valor padrao da chave; o que o Windows traz volta ao valor dele, o resto e apagado' {
        $it = [pscustomobject]@{ Reg = @("$k\a", 'num', 0), @("$k\a", 'comPadrao', 0, 1), @("$k\a", 'texto', '0', '1'), @("$k\a", 'bin', [byte[]](144, 18), [byte[]](158, 30)), @("$k\b\c", '(default)', '') }
        Test-TTItemPrivacidade $it | Should Be $false
        Set-TTItemPrivacidade $it
        Test-TTItemPrivacidade $it | Should Be $true
        $r = Get-Item "$k\a"; @('num', 'comPadrao', 'texto', 'bin' | ForEach-Object { $r.GetValueKind($_) }) -join ' ' | Should Be 'DWord DWord String Binary'
        Set-TTItemPrivacidade $it -Desfazer
        @(Get-TTPartesItem $it) -contains $true | Should Be $false
        $r = Get-Item "$k\a"; "$($r.GetValueNames() -join ' ') = $($r.GetValue('comPadrao')) $($r.GetValue('texto')) $($r.GetValue('bin') -join ',')" | Should Be 'comPadrao texto bin = 1 1 158,30'
        Test-Path "$k\b\c" | Should Be $false
    }
    It 'servicos: desliga e para; desfazer volta ao inicio de fabrica e religa so o automatico; recusa do Windows vira erro' {
        $script:sc = @(); $script:cod = 0
        function sc.exe { $script:sc += "$args"; $global:LASTEXITCODE = $script:cod }
        Mock Get-Service { if ($Name -ne 'naoexiste') { 'x' } }
        Mock Stop-Service { $script:sc += "para $Name" }
        Mock Start-Service { $script:sc += "liga $Name" }
        $it = [pscustomobject]@{ Servicos = 'a demand', 'b delayed-auto', 'naoexiste auto' }
        Set-TTItemPrivacidade $it; Set-TTItemPrivacidade $it -Desfazer
        $script:sc -join '; ' | Should Be 'config a start= disabled; para a; config b start= disabled; para b; config a start= demand; config b start= delayed-auto; liga b'
        $script:cod = 5
        $(try { Set-TTServico 'a demand' } catch { "$_" }) | Should Match 'codigo 5'
    }
    It 'tarefas: desliga e religa; a que nao existe nesta maquina nao conta' {
        $script:tar = @{ '\x' = [pscustomobject]@{ Enabled = $true } }
        $it = [pscustomobject]@{ Tarefas = '\x', '\nao-existe' }
        "$(@(Get-TTPartesItem $it))" | Should Be 'False'
        Set-TTItemPrivacidade $it; "$(@(Get-TTPartesItem $it)) $(Test-TTItemDesfazer $it)" | Should Be 'True True'
        Set-TTItemPrivacidade $it -Desfazer; "$(@(Get-TTPartesItem $it)) $(Test-TTItemDesfazer $it)" | Should Be 'False False'
    }
    It 'servico: le o inicio no registro; o que nao existe nao conta, e item sem nenhuma parte nao da para desfazer' {
        "$(@(Get-TTPartesItem ([pscustomobject]@{ Servicos = 'EventLog auto', 'tt-nao-existe auto' })))" | Should Be 'False'
        Test-TTItemDesfazer ([pscustomobject]@{ Servicos = 'tt-nao-existe auto' }) | Should Be $false
    }
    Context 'politica local (o que o Windows nao deixa o PowerShell gravar, como os widgets)' {
        function gpupdate.exe { $script:gp += "$args" }
        Mock Test-TTRegAplicado { $script:leu }   # o que o Windows mostraria depois de aplicar
        BeforeEach { $script:gp = @(); $script:leu = $true }
        $v = @('HKLM:\SOFTWARE\Policies\TT', 'a', 0), @('HKLM:\SOFTWARE\Policies\TT b', 'c', 5)
        $cse = '[{35378EAC-683F-11D2-A89A-00C04FBBCFA2}{D02B1F72-3407-48AE-BA88-E8213C6761F1}]'; $seg = '[{827D319E-6EAC-11D2-A4EA-00C04F79F83A}{803E14A0-B4FB-11D0-A0D0-00A0C90F574B}]'
        # Le o arquivo campo por campo, sem usar nada do TecnoTools: "PReg", versao 1 e um [chave;nome;tipo;tamanho;dado] por valor
        function Ler([string]$Arq) {
            $r = New-Object IO.BinaryReader ([IO.File]::OpenRead($Arq)), ([Text.Encoding]::Unicode)
            $texto = { $t = ''; while (($c = $r.ReadChar()) -ne [char]0) { $t += $c }; $t }
            $sep = { param($e) $c = $r.ReadChar(); if ($c -cne $e) { throw "esperava $e, veio $c" } }
            try {
                if ([Text.Encoding]::ASCII.GetString($r.ReadBytes(4)) -cne 'PReg' -or $r.ReadInt32() -ne 1) { throw 'cabecalho' }
                while ($r.BaseStream.Position -lt $r.BaseStream.Length) {
                    & $sep '['; $k = & $texto; & $sep ';'; $n = & $texto; & $sep ';'; $tipo = $r.ReadInt32(); & $sep ';'; $tam = $r.ReadInt32(); & $sep ';'; $d = $r.ReadBytes($tam); & $sep ']'
                    "$k|$n|$tipo|$($d -join ',')"
                }
            } finally { $r.Close() }
        }
        It 'cria do zero no formato do Windows e pede para ele aplicar; desfazer tira os valores e muda a versao de novo' {
            $d = "$TestDrive\zero"
            Set-TTPolitica $v -Pasta $d
            @(Ler "$d\Machine\Registry.pol") -join ' / ' | Should Be 'SOFTWARE\Policies\TT|a|4|0,0,0,0 / SOFTWARE\Policies\TT b|c|4|5,0,0,0'
            [IO.File]::ReadAllText("$d\gpt.ini") | Should Be "[General]`r`ngPCMachineExtensionNames=$cse`r`nVersion=1`r`n"
            $script:leu = $false; Set-TTPolitica $v -Desfazer -Pasta $d
            @(Ler "$d\Machine\Registry.pol").Count | Should Be 0
            [IO.File]::ReadAllText("$d\gpt.ini") | Should Match '\r\nVersion=2\r\n$'
            $script:gp -join ' ' | Should Be '/target:computer /wait:60 /target:computer /wait:60'
        }
        It 'as politicas que a maquina ja tinha ficam iguais, byte por byte, mesmo com dado de tamanho impar; aplicar duas vezes nao repete' {
            $d = "$TestDrive\outras"; [void][IO.Directory]::CreateDirectory("$d\Machine"); $u = [Text.Encoding]::Unicode
            $outra = { param($k, $n, $tipo, [byte[]]$dado) $u.GetBytes("[$k`0;$n`0;") + [BitConverter]::GetBytes([int]$tipo) + $u.GetBytes(';') + [BitConverter]::GetBytes($dado.Length) + $u.GetBytes(';') + $dado + $u.GetBytes(']') }
            $x = & $outra 'Software\Policies\Outra' 'bin' 3 (200, 0, 255); $y = & $outra 'software\policies\tt' 'A' 4 (1, 0, 0, 0); $z = & $outra 'Software\Policies\Outra' 'texto' 1 $u.GetBytes("ol$([char]0xE1)]`0")
            $cab = [Text.Encoding]::ASCII.GetBytes('PReg') + [byte[]](1, 0, 0, 0)
            [IO.File]::WriteAllBytes("$d\Machine\Registry.pol", [byte[]]($cab + $x + $y + $z))
            [IO.File]::WriteAllText("$d\gpt.ini", "[General]`r`ngPCUserExtensionNames=[{U}]`r`ngPCMachineExtensionNames=$seg`r`nVersion=65540`r`ndisplayName=x`r`n")
            Set-TTPolitica $v -Pasta $d; Set-TTPolitica $v -Pasta $d
            @(Ler "$d\Machine\Registry.pol" | ForEach-Object { ($_ -split '\|')[1] }) -join ' ' | Should Be 'bin texto a c'   # o "A" antigo saiu: vale o novo
            [IO.File]::ReadAllText("$d\gpt.ini") | Should Be "[General]`r`ngPCUserExtensionNames=[{U}]`r`ndisplayName=x`r`ngPCMachineExtensionNames=$cse$seg`r`nVersion=65542`r`n"
            $script:leu = $false; Set-TTPolitica $v -Desfazer -Pasta $d
            [IO.File]::ReadAllBytes("$d\Machine\Registry.pol") -join ',' | Should Be (($cab + $x + $z) -join ',')
        }
        It 'avisa se o Windows nao aplicou; arquivo em outro formato nao e tocado' {
            $script:leu = $false; $(try { Set-TTPolitica $v -Pasta "$TestDrive\nao" } catch { "$_" }) | Should Match 'reinicie'
            $script:leu = $true;  $(try { Set-TTPolitica $v -Desfazer -Pasta "$TestDrive\nao" } catch { "$_" }) | Should Match 'reinicie'
            $d = "$TestDrive\ruim"; [void][IO.Directory]::CreateDirectory("$d\Machine"); [IO.File]::WriteAllText("$d\Machine\Registry.pol", 'outra coisa'); $script:gp = @()
            $(try { Set-TTPolitica $v -Pasta $d } catch { "$_" }) | Should Match 'desconhecido'
            "$([IO.File]::ReadAllText("$d\Machine\Registry.pol")) $(Test-Path "$d\gpt.ini") $($script:gp.Count)" | Should Be 'outra coisa False 0'
        }
        It 'o item usa a politica ao aplicar e ao desfazer, e ela conta como parte dele' {
            Mock Set-TTPolitica { $script:gp += "$($Valores.Count) $Desfazer" }
            $it = [pscustomobject]@{ Politica = $v }
            Set-TTItemPrivacidade $it; Set-TTItemPrivacidade $it -Desfazer
            "$($script:gp -join ' ') | $(@(Get-TTPartesItem $it))" | Should Be '2 False 2 True | True True'
        }
    }
    Context 'a lista' {
        Mock Get-TTHiberfil { 'ligada' }
        # Funcao em vez de Mock: o Pester 3.4 nao simula os comandos de disco. A lista procura estes primeiro
        function Get-PhysicalDisk { [pscustomobject]@{ DeviceId = '0'; MediaType = $script:disco } }
        function Get-Partition { [pscustomobject]@{ DiskNumber = 0 } }
        BeforeEach { $script:disco = 'HDD' }
        $script:TT_Maq = [pscustomobject]@{ Portatil = $true }
        It 'todo item cabe na tela, tem caminho e valor validos e volta para um valor diferente do que aplica' {
            Mock Get-TTPartesItem { $true }   # ja aplicadas aparecem todas, mesmo as que nao servem para esta maquina
            $l = @(Get-TTItensMelhorias); $l.Count | Should Be 19
            $ruins = foreach ($i in $l) {
                if ($i.Nome.Length -gt 40 -or -not $i.Detalhe) { "$($i.Nome): texto" }
                foreach ($r in $i.Reg) {
                    if ($r.Count -notin 3, 4 -or $r[0] -notmatch '^(HK(LM|CU):|Registry::HKEY_USERS)\\' -or $r[0] -match '\\\\|\\$' -or ($r[2] -isnot [int] -and $r[2] -isnot [string] -and $r[2] -isnot [byte[]])) { "$($i.Nome): $($r -join ',')" }
                    if ($r.Count -eq 4 -and ("$($r[2])" -eq "$($r[3])" -or $r[2].GetType() -ne $r[3].GetType())) { "$($i.Nome): padrao de $($r[1])" }
                }
                foreach ($r in $i.Politica) { if ($r.Count -ne 3 -or $r[0] -notlike 'HKLM:\SOFTWARE\Policies\*' -or $r[2] -isnot [int]) { "$($i.Nome): $($r -join ',')" } }
                foreach ($x in $i.Servicos) { if ($x -cnotmatch '^\w+ (demand|auto|delayed-auto)$') { "$($i.Nome): $x" } }
                foreach ($x in $i.Tarefas) { if ($x -notlike '\Microsoft\*') { "$($i.Nome): $x" } }
            }
            @($ruins) -join '; ' | Should BeNullOrEmpty
            @($l.Nome | Select-Object -Unique).Count | Should Be $l.Count
            ($l.Servicos | Where-Object { $_ }) -join ' ' | Should Not Match 'WSearch|dmwappush|wuauserv|BITS|UsoSvc|DoSvc|Spooler|WinDefend|SecurityHealth|mpssvc|EventLog|Schedule'
            (@(foreach ($i in $l) { foreach ($r in $i.Reg) { "$($r[0])\$($r[1])" } }) -join ' ') | Should Not Match 'DisableAntiSpyware|DisableRealtime|Tamper|EnableLUA|FeatureSettings|HypervisorEnforced|DisabledComponents|WindowsUpdate'
        }
        It 'o que a protecao do Windows (UCPD) barra para o PowerShell nunca vai direto para o registro' {
            Mock Get-TTPartesItem { $true }
            $barra = '\\Policies\\Microsoft\\Dsh$|\\Windows Feeds$|\\CurrentVersion\\(Feeds|Search|SearchSettings)$|\\UserChoice'
            $l = @(Get-TTItensMelhorias) + @(Get-TTItensPrivacidade)
            @(foreach ($i in $l) { foreach ($r in $i.Reg) { if ($r[0] -match $barra -or $r[1] -match 'TaskbarDa$') { "$($i.Nome): $($r[1])" } } }) -join '; ' | Should BeNullOrEmpty
            @(foreach ($i in $l) { foreach ($r in $i.Politica) { $r[1] } }) -join ' ' | Should Be 'AllowNewsAndInterests EnableFeeds'
        }
        It 'so os recomendados vem marcados, e menos os ja aplicados; pela metade, aparece "em parte"' {
            Mock Get-TTPartesItem { $script:n++; if ($script:n -eq 1) { $true } elseif ($script:n -eq 2) { $true, $false } else { $false } }; $script:n = 0
            $l = @(Get-TTItensMelhorias)
            "$($l[0].Estado) $($l[0].Ativo) $($l[0].Padrao) | $($l[1].Estado) $($l[1].Ativo) $($l[1].Padrao) | $($l[2].Estado) $($l[2].Ativo) $($l[2].Padrao)" | Should Be 'aplicado True False | em parte False True | nao aplicado False True'
            @($l | Where-Object { $_.Padrao -and ($_.Risco -or $_.Grupo -notlike 'Recomendados*') }).Count | Should Be 0
            @($l | Where-Object { $_.Grupo -like 'Recomendados*' }).Count | Should Be 7
        }
        It 'o que nao serve para a maquina some (computador de mesa com SSD, sem hibernacao); o que nao existe tambem' {
            Mock Get-TTPartesItem { $false }
            Mock Get-TTHiberfil { }
            $script:disco = 'SSD'; $script:TT_Maq = [pscustomobject]@{ Portatil = $false }
            $n = @(Get-TTItensMelhorias).Nome -join ';'
            $n | Should Not Match 'Inicializacao|Suspender|tomada|SysMain'
            $n | Should Match 'widgets.*DiagTrack'
            Mock Get-TTPartesItem { }
            @(Get-TTItensMelhorias).Count | Should Be 0
        }
    }
    Context 'aplicar e desfazer' {
        $script:lista = @(foreach ($n in 'a', 'b') { [pscustomobject]@{ Grupo = "grupo $n"; Nome = $n; Detalhe = 'x'; Reg = , @("$k\m", $n, 1); Ativo = $n -eq 'b'; Estado = 'padrao'; Padrao = $n -eq 'a'
            Acao = { param($a) Set-TTItemPrivacidade $a -Desfazer:$a.Ativo } } })
        Mock Get-TTItensMelhorias { $script:lista }
        Mock New-TTPontoRestauracao { $script:fez += 'ponto' }
        Mock Set-TTItemPrivacidade { $script:fez += "$(if ($Desfazer) { 'desfaz' } else { 'aplica' }) $($Item.Nome)" }
        BeforeEach { $script:fez = @(); $script:msg = @(); $script:seg = @() }
        It 'cancelar nao muda nada; com o Sim, cria o ponto de restauracao e so entao aplica ou desfaz' {
            Mock Read-TTEscolha { $script:lista }
            Mock Read-TTSimNao { $false }; Invoke-TTMelhorias; $script:fez.Count | Should Be 0
            Mock Read-TTSimNao { $true };  Invoke-TTMelhorias; $script:fez -join '; ' | Should Be 'ponto; aplica a; desfaz b'
            @($script:seg -match '^\s+(aplicar|desfazer) ').Count | Should Be 4
        }
        It 'a opcao R lista as aplicadas, pergunta e desfaz so elas; um erro numa nao impede as outras' {
            Mock Test-TTItemDesfazer { $script:desf }
            Mock Read-TTSimNao { $script:resp }
            $script:desf = $false; $script:resp = $true;  Undo-TTMelhorias; $script:msg.Count + $script:fez.Count | Should Be 0
            $script:desf = $true;  $script:resp = $false; Undo-TTMelhorias; $script:fez.Count | Should Be 0; $script:msg[0] | Should Match 'aplicadas: a, b\.'
            Mock Set-TTItemPrivacidade { if ($Item.Nome -eq 'a') { throw 'recusado' }; $script:fez += "desfaz $($Item.Nome) $Desfazer" }
            $script:resp = $true; Undo-TTMelhorias; $script:fez -join '; ' | Should Be 'desfaz b True'; $script:msg -join '|' | Should Match 'a: recusado'
        }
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
    It 'o titulo de cada grupo aparece uma vez no menu de texto e vai para a janela' {
        Mock Read-TT { '0' }
        Mock Write-TTSeg { $script:seg += $Texto }
        $script:seg = @(); $l = foreach ($g in 'Um', 'Um', 'Dois', '') { [pscustomobject]@{ Nome = 'n'; Grupo = $g } }
        $null = Read-TTEscolha $l
        @($script:seg -match '^  (Um|Dois)$') -join ',' | Should Be '  Um,  Dois'
        Mock Read-TTResposta { $script:enviado = $Pergunta; '0' }
        $script:TT_Janela = @{}; try { $null = Read-TTEscolha $l } finally { $script:TT_Janela = $null }
        @($script:enviado.Itens | ForEach-Object { $_.Grupo }) -join ',' | Should Be 'Um,Um,Dois,'
    }
}

Describe 'Impressao (opcao I)' {
    # Funcoes no lugar dos comandos do Windows: nada e impresso, nenhum servico para
    function Get-PrintJob { param($PrinterName) if ($script:filas.Count) { $q = $script:filas[0]; if ($script:filas.Count -gt 1) { $script:filas = @($script:filas | Select-Object -Skip 1) }; $q.J } }
    function Get-Printer { param($Name) [pscustomobject]@{ PrinterStatus = $script:estado } }
    function Fila { $script:filas = @($args | ForEach-Object { @{ J = $_ } }) }
    function Trabalho($Id, $St = 'Normal') { [pscustomobject]@{ Id = $Id; JobStatus = $St } }
    $papel = [pscustomobject]@{ Name = 'Brother'; PortName = 'IP_10.0.0.9'; DriverName = 'Brother HL-L5102DW' }
    $pdf = [pscustomobject]@{ Name = 'Microsoft Print to PDF'; PortName = 'PORTPROMPT:'; DriverName = 'Microsoft Print To PDF' }
    BeforeEach { $script:dito = @(); $script:perguntou = @(); $script:sim = $true; $script:estado = 'Normal' }
    Mock Write-TT { $script:dito += "$Tipo $Msg" }
    Mock Add-TTLog { }
    Mock Read-TTSimNao { $script:perguntou += $Pergunta; $script:sim }

    It 'separa impressora de papel das que so geram arquivo' {
        $v = foreach ($x in @('PORTPROMPT:', 'Microsoft Print To PDF'), @('nul:', 'Send to Microsoft OneNote 16 Driver'), @('Documents\*.pdf', 'Adobe PDF Converter'), @('SHRFAX:', 'Microsoft Shared Fax Driver'),
            @('IP_10.0.0.9', 'Brother HL-L5102DW'), @('USB001', 'HP LaserJet Pro M404'), @('WSD-1', 'Microsoft IPP Class Driver'), @('TS001', 'Remote Desktop Easy Print')) {
            [int](Test-TTImpressoraVirtual ([pscustomobject]@{ PortName = $x[0]; DriverName = $x[1] })) }
        $v -join '' | Should Be '11110000'
    }
    It 'comando preso no Windows nao segura o TecnoTools; o que responde devolve o valor, e o erro chega inteiro' {
        $t = [Diagnostics.Stopwatch]::StartNew()
        { Invoke-TTComPrazo { param($n) [Threading.Thread]::Sleep(15000) } 'x' 1 } | Should Throw 'sem resposta em 1 s'
        $t.Elapsed.TotalSeconds | Should BeLessThan 6
        Invoke-TTComPrazo { param($n) "ola $n" } 'x' 20 | Should Be 'ola x'
        { Invoke-TTComPrazo { param($n) throw "ruim $n" } 'x' 20 } | Should Throw 'ruim x'
    }
    It 'pagina que sai da fila: so conta como feita se quem atende confirmar o papel' {
        Mock Invoke-TTComPrazo { 0 }
        Fila @(Trabalho 1) @((Trabalho 1), (Trabalho 2)) @((Trabalho 1), (Trabalho 2 'Printing')) @(Trabalho 1)
        Invoke-TTPaginaTeste $papel 5
        $script:dito -join ' | ' | Should Match 'ok O Windows entregou a pagina.*ok Saiu no papel'
        $script:perguntou.Count | Should Be 1
        $script:sim = $false; Fila $null
        { Invoke-TTPaginaTeste $papel 5 } | Should Throw 'nao saiu no papel'
    }
    It 'pagina presa na fila: diz o motivo e nao pergunta do papel' {
        Mock Invoke-TTComPrazo { 0 }
        foreach ($c in @('Error, PaperOut', 'Normal', 'sem papel'), @('Normal', 'Offline', 'desligada ou fora da rede'), @('Normal', 'Normal', 'nao respondeu')) {
            $script:estado = $c[1]; Fila $null @(Trabalho 7 $c[0])
            { Invoke-TTPaginaTeste $papel 0 } | Should Throw $c[2]
        }
        $script:perguntou.Count | Should Be 0
    }
    It 'Windows recusou ou nao respondeu: falha com o motivo' {
        Fila $null
        Mock Invoke-TTComPrazo { 5 }
        { Invoke-TTPaginaTeste $papel 1 } | Should Throw 'codigo 5'
        Mock Invoke-TTComPrazo { throw 'sem resposta em 60 s' }
        { Invoke-TTPaginaTeste $papel 1 } | Should Throw 'nao foi enviada: sem resposta em 60 s'
    }
    Context 'so impressora que gera arquivo' {
        It 'so com PDF e OneNote: a pagina de teste avisa, sem perguntar nem enviar nada' {
            function Get-Printer { $pdf }
            Fila $null; $script:enviou = 0
            Mock Invoke-TTPaginaTeste { $script:enviou++ }
            Mock Write-TTSeg { }; Mock Write-TTValor { }
            Mock Read-TTEscolha { $Itens | Where-Object Nome -eq 'Imprimir pagina de teste' }
            Mock Read-TT { throw 'nao era para perguntar' }
            Invoke-TTImpressao
            $script:dito -join ' | ' | Should Match 'erro falhou: nenhuma impressora de papel'
            $script:enviou | Should Be 0
        }
    }
    It 'spooler: apaga a fila, mostra o processo novo e nao diz que reiniciou se o processo for o mesmo' {
        $d = "$TestDrive\fila"; [void][IO.Directory]::CreateDirectory($d); 'a.spl', 'a.shd' | ForEach-Object { [IO.File]::WriteAllText("$d\$_", 'x') }
        $script:pids = 10, 20; $script:fez = @()
        Mock Get-CimInstance { $n, $script:pids = $script:pids; [pscustomobject]@{ State = 'Running'; ProcessId = $n } }
        Mock Stop-Service { $script:fez += 'para' }
        Mock Start-Service { $script:fez += "liga com $(@(Get-ChildItem $d).Count)" }
        Restart-TTSpooler $d
        $script:fez -join ', ' | Should Be 'para, liga com 0'
        $script:dito -join ' | ' | Should Match 'ok Fila: 2 arquivo\(s\) apagado\(s\)\. \| ok Spooler reiniciado: \d\d:\d\d:\d\d \(processo antigo 10, novo 20\)'
        $script:pids = 20, 20; $script:dito = @()
        { Restart-TTSpooler } | Should Throw 'nao reiniciou'
        $script:dito.Count | Should Be 0
    }
    Context 'iniciar e parar o spooler' {
        Mock Get-CimInstance { [pscustomobject]@{ State = $script:svc; StartMode = $script:modo; ProcessId = $(if ($script:svc -eq 'Running') { 30 } else { 0 }) } }
        Mock Start-Service { $script:fez += 'liga'; if (-not $script:teima) { $script:svc = 'Running' } }
        Mock Stop-Service { $script:fez += 'para'; if (-not $script:teima) { $script:svc = 'Stopped' } }
        Mock Set-Service { $script:fez += "modo $StartupType"; $script:modo = 'Auto' }
        BeforeEach { $script:fez = @(); $script:teima = $false; $script:modo = 'Auto'; $script:svc = 'Stopped' }
        It 'iniciar liga, parar para, e quem ja estava assim nao muda' {
            Start-TTSpooler; Start-TTSpooler; Stop-TTSpooler; Stop-TTSpooler
            $script:fez -join ', ' | Should Be 'liga, para'
            $script:dito -join ' | ' | Should Match 'Spooler ligado: \S+ \(processo 30\).*ja estava ligado.*Spooler parado: \S+ \(processo 30 encerrado\).*ja estava parado'
        }
        It 'nao diz que ligou ou parou se o Windows nao obedeceu' {
            $script:teima = $true
            { Start-TTSpooler } | Should Throw 'nao ligou'
            $script:svc = 'Running'; { Stop-TTSpooler } | Should Throw 'nao parou'
            $script:dito.Count | Should Be 0
        }
        It 'spooler desativado: iniciar so ativa com o Sim, e reiniciar nem para (ficaria sem ele)' {
            $script:modo = 'Disabled'; $script:sim = $false
            { Start-TTSpooler } | Should Throw 'cancelado'
            $script:svc = 'Running'; { Restart-TTSpooler } | Should Throw 'desativado'
            $script:fez.Count | Should Be 0
            $script:svc = 'Stopped'; $script:sim = $true; Start-TTSpooler
            $script:fez -join ', ' | Should Be 'modo Automatic, liga'
        }
        It 'uma opcao do spooler por vez, e parar vai sozinho: no texto, recusa e pergunta de novo' {
            Mock Write-TTSeg { }; Mock Write-TTValor { }
            Mock Invoke-TTItens { $script:fez += @($Sel.Nome) -join '+'; $false }
            $script:resp = '1,2', '4,5', '2,5', '4'
            Mock Read-TT { $r, $script:resp = $script:resp; $r }
            Fila $null; Invoke-TTImpressao; Invoke-TTImpressao
            $script:fez -join ' | ' | Should Be 'Reiniciar o spooler+Imprimir pagina de teste | Parar o spooler'
            @($script:dito | Where-Object { $_ -match 'nao combina com .* Escolha de novo' }).Count | Should Be 2
        }
        It 'na janela, cada item leva a lista dos que ele desmarca; resposta impossivel nao executa nada' {
            Mock Write-TTSeg { }; Mock Write-TTValor { }
            Mock Invoke-TTItens { if ($Sel) { $script:fez += 'executou' }; $false }
            $script:pedido = $null
            Mock Read-TTResposta { $script:pedido = $Pergunta; '2,3' }
            try { $script:TT_Janela = @{ x = 1 }; Fila $null; Invoke-TTImpressao } finally { $script:TT_Janela = $null }
            @($script:pedido.Itens | ForEach-Object { $_.Fora -join ',' }) -join ' | ' | Should Be '2,3,4 | 1,3,4 | 1,2,4 | 1,2,3,5,6,7 | 4 | 4 | 4'
            $script:fez.Count | Should Be 0
            $script:dito -join ' ' | Should Match 'nao combina'
        }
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
    It 'sem resposta do DHCP (IP 169.254 e nenhum gateway) sugere "Renovar IP"; sem placa fisica ligada, conferir o cabo' {
        Mock Write-TTValor { $script:msg += "$Rotulo=$Valor" }
        Mock Get-NetIPConfiguration { [pscustomobject]@{ IPv4DefaultGateway = $null; IPv4Address = [pscustomobject]@{ IPAddress = $script:ip }
            NetAdapter = [pscustomobject]@{ Status = $script:placa; HardwareInterface = $script:fisica } } }
        foreach ($c in '169.254.7.7 Up True = Renovar IP', '169.254.7.7 Disconnected True = confira cabo', '169.254.7.7 Up False = confira cabo', '10.169.254.3 Up True = confira cabo') {
            $script:ip, $script:placa, $f = ($c -split ' = ')[0] -split ' '; $script:fisica = $f -eq 'True'
            $script:msg = @(); Test-TTRede
            "$(($c -split ' = ')[0]) = $([regex]::Matches($script:msg -join ' | ', 'Renovar IP|confira cabo') -join ' + ')" | Should Be $c
        }
    }
}

Describe 'Compartilhamento de arquivos (opcao S)' {
    # DISM de mentira e um Windows de mentira: $on = SMBv1 ligado, $ac/$as = assinatura exigida (acessar/servir), $conv = convidado
    function Dism.exe { $script:fez += ($args | Where-Object { $_ -match 'able-Feature|FeatureName' }) -replace '/|FeatureName:|-Feature|SMB1Protocol' -join ' '; $global:LASTEXITCODE = 0 }
    function Preparar([string[]]$On = @(), $Ac = $true, $As = $true, $Conv = $false, $V2 = $true, $Fabrica = $true) {
        $script:on = $On; $script:ac = $Ac; $script:as = $As; $script:conv = $Conv; $script:v2 = $V2; $script:fabrica = $Fabrica; $script:fw = @{}
        $script:fez = @(); $script:dito = @(); $script:itens = @(); $script:TT_PrecisaReiniciar = $false
    }
    function Marcar([string[]]$Nomes) { $script:marca = $Nomes; Invoke-TTSmb }
    function Fora([string]$Nome) { $a = $script:itens | Where-Object Nome -eq $Nome; @($script:itens | Where-Object { $_ -ne $a -and (Test-TTConflito $a $_) }).Nome -join ', ' }
    $velhoC = 'Aparelho antigo (SMBv1 cliente)'; $velhoS = 'Aparelho antigo (SMBv1 servidor)'; $semSenha = 'Pasta sem senha (convidado)'
    $assC = 'Sem assinatura (este PC acessa)'; $assS = 'Sem assinatura (outros acessam)'; $auto = 'Remocao automatica do SMBv1'; $tudo = 'Voltar tudo ao padrao'
    Mock Write-TT { $script:dito += $Msg }
    Mock Write-TTSeg { }
    Mock Write-TTValor { }
    Mock Write-TTEspera { }
    Mock Add-TTLog { }
    Mock Read-TTSimNao { $true }
    Mock Read-TTEscolha { $script:itens = $Itens; $Itens | Where-Object { $_.Nome -in $script:marca } }
    Mock Get-CimInstance { foreach ($x in 'Client', 'Server', 'Deprecation') { if ($Filter -like "*'SMB1Protocol-$x'*") { [pscustomobject]@{ Name = "SMB1Protocol-$x"; InstallState = $(if ($x -in $script:on) { 1 } else { 2 }) } } } }
    Mock Get-SmbServerConfiguration { [pscustomobject]@{ EnableSMB2Protocol = $script:v2; RequireSecuritySignature = $script:as; EnableSMB1Protocol = $script:v1 } }
    Mock Get-SmbClientConfiguration { [pscustomobject]@{ RequireSecuritySignature = $script:ac; EnableInsecureGuestLogons = $script:aberto } }
    Mock Set-SmbServerConfiguration { $script:fez += $(if ($EnableSMB2Protocol) { 'liga v2' } else { "servidor exige=$RequireSecuritySignature" }) }
    Mock Set-SmbClientConfiguration { $script:fez += "cliente exige=$RequireSecuritySignature" }
    Mock Get-SmbShare { }
    Mock Get-TTFirewallPastas { $script:fw }
    Mock Enable-TTFirewallPastas { $script:fez += 'abre firewall' }
    Mock Disable-TTFirewallPastas { $script:fez += 'fecha firewall' }
    Mock Get-TTAssinaturaPadrao { @{ Cliente = $script:fabrica; Servidor = $script:fabrica } }
    Mock Test-TTItemPrivacidade { $script:conv }
    Mock Set-TTItemPrivacidade { $script:fez += "convidado=$(-not $Desfazer)" }
    AfterEach { $script:TT_PrecisaReiniciar = $false; $script:v1 = $script:aberto = $null }

    It 'o que a tela diz que vale agora e verdade: SMBv1 desligado no servidor; convidado liberado de fabrica' {
        function Estado([string]$N) { ($script:itens | Where-Object Nome -eq $N).Estado }
        foreach ($c in 'True ligado', 'False incompleto', ' ligado') {
            $v, $e = $c -split ' '; $script:v1 = $(if ($v) { $v -eq 'True' })
            Preparar -On Server; Marcar @(); Estado $velhoS | Should Be $e
        }
        $script:TT_PrecisaReiniciar = $true; Marcar @(); Estado $velhoS | Should Be 'ligado'   # acabou de ligar: so vale depois de reiniciar
        $script:aberto = $true
        Preparar -Ac $false; Marcar @(); Estado $semSenha | Should Be 'ja liberado'
        Preparar -Ac $true; Marcar @(); Estado $semSenha | Should Be 'desligado'   # a assinatura exigida bloqueia
    }
    It 'PC no padrao: itens separados por quem abre a pasta de quem, nada marcado e sem "Voltar tudo"' {
        Preparar; Marcar @()
        @($script:itens | ForEach-Object { $_.Nome }) -join ' | ' | Should Be ($velhoC, $semSenha, $assC, $velhoS, $assS, $auto -join ' | ')
        @($script:itens | Where-Object { $_.Padrao -or $_.Ativo }).Count | Should Be 0
        $script:fez.Count | Should Be 0
    }
    It 'cada lado mexe so no seu: assinatura de quem acessa e de quem compartilha' {
        Preparar; Marcar $assC; $script:fez -join ', ' | Should Be 'cliente exige=False'
        Preparar; Marcar $assS; $script:fez -join ', ' | Should Be 'servidor exige=False'
        Preparar -As $false; Marcar $assS; $script:fez -join ', ' | Should Be 'servidor exige=True'
    }
    It 'convidado dispensa a assinatura junto, porque com ela o Windows recusa; desligar devolve as duas coisas' {
        Preparar; Marcar $semSenha; $script:fez -join ', ' | Should Be 'cliente exige=False, convidado=True'
        Fora $semSenha | Should Be $assC
        Preparar -Ac $false -Conv $true; Marcar $semSenha; $script:fez -join ', ' | Should Be 'cliente exige=True, convidado=False'
        @($script:itens.Nome) -contains $assC | Should Be $false
    }
    It 'convidado liberado por versao antiga, com a assinatura ainda exigida: aparece incompleto e marcar completa' {
        Preparar -Conv $true; Marcar $semSenha
        ($script:itens | Where-Object Nome -eq $semSenha).Estado | Should Be 'incompleto'
        $script:fez -join ', ' | Should Be 'cliente exige=False, convidado=True'
    }
    It 'Windows que nao exige assinatura de fabrica: nao oferece dispensar, nem passa a exigir ao desfazer' {
        Preparar -Ac $false -As $false -Fabrica $false; Marcar @()
        @($script:itens.Nome) -join ' | ' | Should Be ($velhoC, $semSenha, $velhoS, $auto -join ' | ')
        Preparar -Ac $false -As $false -Fabrica $false -Conv $true; Marcar $semSenha
        $script:fez -join ', ' | Should Be 'convidado=False'
    }
    It 'SMBv1: liga so o lado pedido e, ao tirar o ultimo, tira o SMBv1 inteiro' {
        Preparar; Marcar $velhoS
        $script:fez[0] | Should Be 'Enable -Server'
        ($script:fez[1..9] | Sort-Object) -join ', ' | Should Be 'Disable -Client, Disable -Deprecation'
        Preparar -On Client, Server; Marcar $velhoC; $script:fez -join ', ' | Should Be 'Disable -Client'
        $script:TT_PrecisaReiniciar | Should Be $true
        Preparar -On Client, Deprecation; Marcar $velhoC, $auto; $script:fez -join ', ' | Should Be 'Disable -Client, Disable '
    }
    It 'cliente e servidor juntos: o segundo nao desliga o primeiro' {
        Preparar; Marcar $velhoC, $velhoS
        $script:fez -contains 'Enable -Client' | Should Be $true
        $script:fez[-2..-1] -join ', ' | Should Be 'Enable -Server, Disable -Deprecation'
    }
    It 'remocao automatica: sozinha, sem SMBv1, nao muda nada; e nao combina com desligar o SMBv1' {
        Preparar; Marcar $auto; $script:fez.Count | Should Be 0
        $script:dito -join ' ' | Should Match 'falhou: sem o SMBv1 ligado'
        Preparar; Marcar $velhoC, $auto; @($script:fez) -contains 'Enable -Deprecation' | Should Be $true
        Preparar -On Client; Marcar @(); Fora $auto | Should Be "$velhoC, $tudo"
    }
    It '"Voltar tudo ao padrao" vai sozinho e desfaz so o que mudou' {
        Preparar -On Client -Ac $false -As $false -Conv $true -V2 $false; Marcar $tudo
        $script:fez -join ', ' | Should Be 'Disable -Client, Disable , cliente exige=True, convidado=False, servidor exige=True, liga v2'
        (Fora $tudo) -split ', ' | Measure-Object | ForEach-Object Count | Should Be ($script:itens.Count - 1)
    }
    It 'firewall: liberar aparece so quando esta fechado; "Voltar tudo" tambem desfaz o que ficou incompleto' {
        $fw = 'Liberar as pastas no firewall'
        Preparar; $script:fw = @{ Fechadas = 1; Propria = @() }; Marcar $fw; $script:fez -join ', ' | Should Be 'abre firewall'
        Preparar; $script:fw = @{ Fechadas = @(); Propria = @() }; Marcar @(); @($script:itens.Nome) -contains $fw | Should Be $false
        Preparar; $script:fw = @{ Fechadas = @(); Propria = @(1) }; Marcar $fw; $script:fez -join ', ' | Should Be 'fecha firewall'
        Preparar -Conv $true; $script:fw = @{ Fechadas = 1; Propria = @(1) }; Marcar $tudo
        ($script:itens | Where-Object Nome -eq $fw).Estado | Should Be 'incompleto'
        $script:fez -join ', ' | Should Be 'cliente exige=True, convidado=False, fecha firewall'
    }
    It 'firewall: com as regras deste PC ignoradas, a tela nao diz liberado e o item explica' {
        $fw = 'Liberar as pastas no firewall'; Mock Write-TTValor { if ($Rotulo -eq 'Firewall para elas') { $script:linha = $Valor } }
        # rede | perfis que a politica ignora | perfis travados | linha da tela | detalhe do item | o que marcar faz com a regra do TecnoTools ja criada
        $so = 'so valem as regras da politica da empresa'
        foreach ($c in "Private|Private|Private|$so|^motivo; marcar desfaz|fecha firewall", 'Private||Private|fechado|^motivo; marcar desfaz|fecha firewall',
            'Private|||fechado|^quando outro PC|abre firewall', "Public|Public|Public|$so|^quando outro PC|abre firewall", "Public|Public,Private|Public,Private|$so|^motivo|fecha firewall") {
            $perfil, $pol, $travados, $linha, $detalhe, $faz = $c -split '\|'
            $r = [pscustomobject]@{ Nome = 'Casa'; Perfil = $perfil }; $t = @{}; $travados -split ',' | Where-Object { $_ } | ForEach-Object { $t[$_] = 'motivo' }
            Preparar; $script:fw = @{ Redes = @($r); Fechadas = @($r); Propria = @(1); Politica = @($pol -split ','); Trava = $t }; Marcar $fw
            $script:linha | Should Be $linha
            $i = $script:itens | Where-Object Nome -eq $fw; $i.Estado | Should Be 'incompleto'; $i.Detalhe | Should Match $detalhe
            $script:fez -join ', ' | Should Be $faz
        }
        Preparar; $script:fw = @{ Redes = @($r); Fechadas = @(); Propria = @(1) }; Marcar @(); $script:linha | Should Be 'liberado'
        # com duas redes, diz em qual: a outra esta aberta
        $dom = [pscustomobject]@{ Nome = 'empresa.local'; Perfil = 'Domain' }
        Preparar; $script:fw = @{ Redes = @($dom, $r); Fechadas = @($dom); Propria = @(1); Politica = @('Domain'); Trava = @{ Domain = 'motivo' } }; Marcar @(); $script:linha | Should Be "$so em empresa.local"
        Preparar; $script:fw = @{ Redes = @($dom, $r); Fechadas = @($r); Propria = @() }; Marcar @(); $script:linha | Should Be 'fechado em Casa'
    }
    Context 'com erro' {
        It 'um item que falha nao impede os outros' {
            Mock Set-SmbClientConfiguration { throw 'negado' }
            Preparar -Conv $true -Ac $false -As $false; Marcar $tudo
            $script:fez -join ', ' | Should Be 'servidor exige=True'
            $script:dito -join ' ' | Should Match 'falhou: Pasta sem senha \(convidado\): negado'
        }
    }
}

Describe 'Firewall das pastas (opcao S)' {
    function Rede([string]$Nome, [string]$Tipo, [int]$N = 1) { [pscustomobject]@{ Name = $Nome; InterfaceIndex = $N; NetworkCategory = $Tipo } }
    function Regra([string]$Perfil, [string]$Eram = '') { [pscustomobject]@{ Profile = $Perfil; Enabled = 'True'; Description = "Criada pelo TecnoTools. Eram publicas: $Eram" } }
    $script:perfil = @()
    BeforeEach { $script:fez = @(); $script:dito = @(); $script:propria = @(); $script:win = @(); $script:sim = $true; $script:srv = 'Running'; $script:nega = @(); $script:porta = '445'; $script:prot = 'TCP'
        $script:perfil = 'Domain', 'Private', 'Public' | ForEach-Object { [pscustomobject]@{ Name = $_; Enabled = 'True'; DefaultInboundAction = 'Block'; AllowInboundRules = 'True'; AllowLocalFirewallRules = 'True' } } }
    Mock Write-TT { $script:dito += $Msg }
    Mock Read-TTSimNao { $script:dito += $Pergunta; $script:sim }
    Mock Get-NetConnectionProfile { $script:redes }
    Mock Get-NetFirewallRule { if ($Group) { $script:propria } elseif ($Action) { $script:nega } else { $script:win } }
    Mock Get-NetFirewallPortFilter { [pscustomobject]@{ LocalPort = $script:porta; Protocol = $script:prot } }
    # Na memoria, sem gravar nada: o filtro de porta so aceita uma regra de verdade pelo pipeline
    function Bloqueio([int]$Perfis, [string]$Nome = '{1}') { New-CimInstance -ClientOnly -Namespace root/StandardCimv2 -ClassName MSFT_NetFirewallRule -Property @{ InstanceID = $Nome; DisplayName = 'Contra virus'; Profiles = [uint16]$Perfis } }
    Mock Get-NetFirewallProfile { $script:perfil }
    Mock Get-NetIPAddress { [pscustomobject]@{ IPAddress = '192.168.0.10' } }
    Mock Get-Service { [pscustomobject]@{ Status = $script:srv } }
    Mock Start-Service { $script:fez += 'liga servico' }
    Mock New-NetFirewallRule { $script:fez += "regra $Profile $RemoteAddress [$(($Description -split 'publicas: ')[1])]" }
    Mock Remove-NetFirewallRule { $script:fez += "tira $Group" }
    Mock Set-NetConnectionProfile { $script:fez += "rede $InterfaceIndex $NetworkCategory" }

    It 'le se esta fechado pelo tipo da rede: regra do Windows, regra propria ou firewall desligado liberam' {
        $script:redes = Rede 'Casa' Private
        (Get-TTFirewallPastas).Fechadas.Count | Should Be 1
        $script:win = Regra 'Private, Public'; (Get-TTFirewallPastas).Fechadas.Count | Should Be 0
        $script:win = Regra 'Domain'; (Get-TTFirewallPastas).Fechadas.Count | Should Be 1
        $script:win = Regra 'Any'; (Get-TTFirewallPastas).Fechadas.Count | Should Be 0
        $script:win = @(); $script:propria = Regra 'Private'; (Get-TTFirewallPastas).Fechadas.Count | Should Be 0
        $script:redes = Rede 'Hotel' Public; (Get-TTFirewallPastas).Fechadas.Count | Should Be 1
        $script:perfil[2].Enabled = 'False'; (Get-TTFirewallPastas).Fechadas.Count | Should Be 0
        $script:perfil[2].Enabled = 'True'; $script:propria = Regra 'Domain'; $script:redes = Rede 'empresa.local' DomainAuthenticated; (Get-TTFirewallPastas).Fechadas.Count | Should Be 0
    }
    It 'rede particular: cria as duas regras sem perguntar, nunca para rede publica, e diz o endereco' {
        $script:redes = Rede 'Casa' Private; Enable-TTFirewallPastas (Get-TTFirewallPastas)
        $script:fez -join ', ' | Should Be 'regra Private LocalSubnet [], regra Domain  []'
        $script:dito -join ' ' | Should Be "No outro PC, abra \\$env:COMPUTERNAME ou \\192.168.0.10"
    }
    It 'rede publica: so muda com o Sim e anota qual era; com o Nao, nada e alterado' {
        $script:redes = Rede 'Loja' Public 7; $script:sim = $false
        { Enable-TTFirewallPastas (Get-TTFirewallPastas) } | Should Throw 'cancelado'
        $script:fez.Count | Should Be 0
        $script:sim = $true; $script:srv = 'Stopped'; Enable-TTFirewallPastas (Get-TTFirewallPastas)
        $script:fez -join ', ' | Should Be 'liga servico, regra Private LocalSubnet [Loja], regra Domain  [Loja], rede 7 Private'
    }
    It 'politica que ignora as regras deste PC: avisa e nao altera nada' {
        $script:redes = Rede 'Casa' Private; $script:perfil[1].AllowLocalFirewallRules = 'False'
        { Enable-TTFirewallPastas (Get-TTFirewallPastas) } | Should Throw 'politica da empresa'
        $script:fez.Count | Should Be 0
    }
    It 'regra que o firewall ignora nao libera: politica da empresa ou bloqueio de toda entrada, na rede ligada' {
        $script:redes = Rede 'Casa' Private; $script:propria = Regra 'Private'
        # perfil mudado | propriedade | fechadas | motivo
        foreach ($c in '1 AllowLocalFirewallRules 1 politica', '1 AllowInboundRules 1 toda', '0 AllowLocalFirewallRules 0 -', '0 AllowInboundRules 0 -') {
            $i, $prop, $fechadas, $motivo = $c -split ' '
            $script:perfil[$i].$prop = 'False'
            $f = Get-TTFirewallPastas; $t = "$(Get-TTTravaFirewall $f $f.Redes)"
            "$i $prop $($f.Fechadas.Count) $(if (-not $t) { '-' } elseif ($t -match '^o firewall bloqueia toda') { 'toda' } elseif ($t -match '^a politica') { 'politica' })" | Should Be $c
            $script:perfil[$i].$prop = 'True'
        }
        # firewall desligado na rede: a politica nao bloqueia nada
        $script:perfil[1].AllowLocalFirewallRules = 'False'; $script:perfil[1].Enabled = 'False'; (Get-TTFirewallPastas).Fechadas.Count | Should Be 0
        $script:perfil[1].Enabled = 'True'
        # rede publica so abre virando particular, onde a politica ignora; com outra rede livre, da para abrir
        $script:redes = Rede 'Loja' Public; $f = Get-TTFirewallPastas; Get-TTTravaFirewall $f $f.Fechadas | Should Match 'politica da empresa'
        $script:perfil[1].Enabled = 'False'; $f = Get-TTFirewallPastas; $f.Fechadas.Count | Should Be 1; Get-TTTravaFirewall $f $f.Fechadas | Should BeNullOrEmpty   # sem firewall na particular, passar para ela abre
        $script:perfil[1].Enabled = 'True'
        $script:redes = (Rede 'Loja' Private), (Rede 'empresa.local' DomainAuthenticated); $f = Get-TTFirewallPastas; Get-TTTravaFirewall $f $f.Redes | Should BeNullOrEmpty
    }
    It 'entrada padrao liberada: aberto sem regra nenhuma, menos com o bloqueio de toda entrada' {
        $script:redes = Rede 'Casa' Private; $script:perfil[1].DefaultInboundAction = 'Allow'
        (Get-TTFirewallPastas).Fechadas.Count | Should Be 0
        $script:perfil[1].AllowLocalFirewallRules = 'False'; (Get-TTFirewallPastas).Fechadas.Count | Should Be 0
        $script:perfil[1].AllowInboundRules = 'False'; (Get-TTFirewallPastas).Fechadas.Count | Should Be 1
    }
    It 'regra que bloqueia a 445 vence a que libera; a de outra porta, de UDP, de outra rede ou de programa negado, nao' {
        $script:redes = Rede 'Casa' Private; $script:propria = Regra 'Private'
        # perfis da regra (0 = todos, 1 = dominio, 2 = particular, 4 = publica) | porta | protocolo | redes fechadas
        foreach ($c in '2 445 TCP 1', '0 445 TCP 1', '3 445 Any 1', '4 445 TCP 0', '2 3389 TCP 0', '2 Any Any 0', '2 445 UDP 0') {
            $perfil, $script:porta, $script:prot, $fechadas = $c -split ' '
            $script:nega = Bloqueio $perfil; $f = Get-TTFirewallPastas
            "$perfil $($script:porta) $($script:prot) $($f.Fechadas.Count)" | Should Be $c
            [bool](Get-TTTravaFirewall $f $f.Redes) | Should Be ($fechadas -eq '1')
        }
        $script:porta = '139', '445'; $script:prot = 'TCP'; $script:nega = Bloqueio 0; $f = Get-TTFirewallPastas
        Get-TTTravaFirewall $f $f.Fechadas | Should Match "^a regra 'Contra virus' do firewall bloqueia a porta 445"
        $script:perfil[1].DefaultInboundAction = 'Allow'; (Get-TTFirewallPastas).Fechadas.Count | Should Be 1   # bloqueio vence a entrada liberada
        $script:nega = Bloqueio 0 'TCP Query User{1}C:\x.exe'; (Get-TTFirewallPastas).Fechadas.Count | Should Be 0
    }
    It 'regra do TecnoTools desativada na mao nao libera' {
        $script:redes = Rede 'Casa' Private; $script:propria = Regra 'Private'; $script:propria.Enabled = 'False'
        (Get-TTFirewallPastas).Fechadas.Count | Should Be 1
    }
    It 'com a particular travada, nao pergunta nem muda a rede publica' {
        $script:perfil[1].AllowInboundRules = 'False'; $script:redes = Rede 'Loja' Public
        { Enable-TTFirewallPastas (Get-TTFirewallPastas) } | Should Throw 'bloqueia toda conexao'
        $script:dito.Count | Should Be 0; $script:fez.Count | Should Be 0
        $script:redes = (Rede 'Loja' Public 1), (Rede 'empresa.local' DomainAuthenticated 2); Enable-TTFirewallPastas (Get-TTFirewallPastas)
        $script:fez -join ', ' | Should Be 'regra Private LocalSubnet [], regra Domain  []'; $script:dito.Count | Should Be 1
        # a publica recusada nao esconde o motivo da outra
        $script:fez = @(); $script:sim = $false; $script:perfil[1].AllowInboundRules = 'True'; $script:perfil[0].AllowLocalFirewallRules = 'False'
        { Enable-TTFirewallPastas (Get-TTFirewallPastas) } | Should Throw 'politica da empresa'; $script:fez.Count | Should Be 0
    }
    It 'duas redes: a ja aberta nao entra na conta, e o endereco mostrado e o da rede que abriu' {
        Mock Get-NetIPAddress { [pscustomobject]@{ IPAddress = "10.0.0.$InterfaceIndex" } }
        $script:redes = (Rede 'empresa.local' DomainAuthenticated 1), (Rede 'Casa' Private 2); $script:perfil[0].AllowLocalFirewallRules = 'False'
        Enable-TTFirewallPastas (Get-TTFirewallPastas); $script:dito -join ' ' | Should Match '10\.0\.0\.2$'
        # a particular ja aberta: sobra so a do dominio, que a politica trava
        $script:fez = @(); $script:propria = Regra 'Private'
        { Enable-TTFirewallPastas (Get-TTFirewallPastas) } | Should Throw 'politica da empresa'
        $script:fez.Count | Should Be 0
    }
    It 'completar em outra rede guarda a anterior; desfazer tira a regra e devolve so as redes que eram publicas' {
        $script:propria = Regra 'Private' 'Loja'; $script:redes = Rede 'Filial' Public 3; Enable-TTFirewallPastas (Get-TTFirewallPastas)
        $script:fez[0] | Should Be 'tira TecnoTools: pastas compartilhadas'; $script:fez[1] | Should Be 'regra Private LocalSubnet [Loja|Filial]'
        $script:fez = @(); $script:propria = Regra 'Private' 'Loja|Filial'; $script:redes = (Rede 'Loja' Private 7), (Rede 'Casa' Private 8)
        Disable-TTFirewallPastas (Get-TTFirewallPastas)
        $script:fez -join ', ' | Should Be 'tira TecnoTools: pastas compartilhadas, rede 7 Public'
    }
}

Describe 'Reinicio pendente' {
    Mock Get-TTFirewallPastas { @{} }
    # netsh e DISM de mentira: uma funcao passa na frente do programa de mesmo nome
    function netsh.exe { $script:rodou += "netsh $args" }
    function Dism.exe { $script:rodou += "dism $args"; $global:LASTEXITCODE = $script:codigo }
    Mock Write-TT { $script:ditos += $Msg }
    Mock Write-TTSeg { }
    Mock Write-TTValor { }
    Mock Write-TTEspera { }
    Mock Add-TTLog { }
    Mock Test-TTRede { }
    Mock Clear-TTTela { }
    Mock Show-TTCabecalho { }
    Mock Read-TTSimNao { $true }
    Mock Read-TTEscolha { $Itens | Where-Object { $_.Nome -in $script:escolha } }
    Mock Get-CimInstance { foreach ($x in 'Client', 'Server', 'Deprecation') { [pscustomobject]@{ Name = "SMB1Protocol-$x"; InstallState = 2 } } }
    Mock Get-SmbServerConfiguration { [pscustomobject]@{ EnableSMB2Protocol = $true; RequireSecuritySignature = $true } }
    Mock Get-SmbClientConfiguration { [pscustomobject]@{ RequireSecuritySignature = $true } }
    BeforeEach { $script:TT_PrecisaReiniciar = $false; $script:rodou = @(); $script:ditos = @() }
    AfterEach { $script:TT_PrecisaReiniciar = $false }

    It 'o reset do Winsock liga o "Reiniciar agora"' {
        $script:escolha = 'Resetar Winsock e TCP/IP'; Invoke-TTRede
        $script:rodou -join ', ' | Should Be 'netsh winsock reset, netsh int ip reset'
        $script:TT_PrecisaReiniciar | Should Be $true
    }
    It 'o SMBv1 tambem, com um aviso so; se o DISM falhar, nem um nem outro' {
        $script:escolha = 'Aparelho antigo (SMBv1 cliente)', 'Remocao automatica do SMBv1'; $script:codigo = 3010; Invoke-TTSmb
        $script:rodou[0] | Should Match '^dism /Online /Enable-Feature .*SMB1Protocol-Client'
        $script:TT_PrecisaReiniciar | Should Be $true
        @($script:ditos -match 'mudanca no SMBv1 valer').Count | Should Be 1
        $script:TT_PrecisaReiniciar = $false; $script:ditos = @(); $script:codigo = 5; Invoke-TTSmb
        $script:TT_PrecisaReiniciar | Should Be $false
        @($script:ditos -match 'mudanca no SMBv1 valer').Count | Should Be 0
    }
    It 'o aviso geral nao fala em BIOS: o motivo pode ser um desinstalador, o Office, o SMBv1 ou a rede' {
        $script:TT_PrecisaReiniciar = $true; Show-TTMenu @()
        $script:ditos -join ' ' | Should Be 'Reinicie o computador para concluir as mudancas.'
        [IO.File]::ReadAllText($arquivo) | Should Not Match 'mudancas de BIOS valerem|aplicar a BIOS'
    }
}

Describe 'Ponto de restauracao' {
    It 'so diz "criado" se o Windows criou mesmo (com um das ultimas 24 h ele recusa sem dar erro)' {
        Mock Enable-ComputerRestore { }
        Mock Checkpoint-Computer { }
        Mock Write-TT { $script:dito = "$Tipo $Msg" }
        Mock Get-CimInstance { $script:pontos.Dequeue() -split ',' | Where-Object { $_ } | ForEach-Object { [pscustomobject]@{ SequenceNumber = [uint32]$_ } } }
        # numeros dos pontos antes > depois = o que o tecnico le
        foreach ($c in '5,7 > 5,7,8 = ok Ponto de restauracao criado.', ' > 1 = ok Ponto de restauracao criado.', '5,7 > 7,8 = ok Ponto de restauracao criado.',
                       '5,7 > 5,7 = dim Ponto de restauracao nao criado: o Windows so faz um a cada 24 h', ' >  = aviso Nao foi possivel confirmar') {
            $listas = ($c -split ' = ')[0]; $script:pontos = New-Object Collections.Generic.Queue[string]
            $listas -split ' > ' | ForEach-Object { $script:pontos.Enqueue($_) }
            New-TTPontoRestauracao
            "$listas = $($script:dito)" | Should Match ('^' + [regex]::Escape($c))
        }
    }
}

Describe 'Hibernacao' {
    It 'le o hiberfil.sys num lugar so, pelo IO.FileInfo: no 5.1, Get-Item e Test-Path dizem que ele nao existe' {
        $d = Join-Path $env:TEMP "tt-teste-$PID"; [void][IO.Directory]::CreateDirectory($d); $antes = $env:SystemDrive
        try {
            $env:SystemDrive = $d
            Get-TTHiberfil | Should BeNullOrEmpty
            [IO.File]::WriteAllBytes("$d\hiberfil.sys", (New-Object byte[] 2MB))
            (Get-TTHiberfil).Length | Should Be 2MB
        } finally { $env:SystemDrive = $antes; [IO.Directory]::Delete($d, $true) }
        [regex]::Matches([IO.File]::ReadAllText($arquivo), '\\hiberfil\.sys').Count | Should Be 1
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
    Context 'luz do teclado' {
        $luz = [pscustomobject]@{ AttributeName = 'KeyboardIllumination'; CurrentValue = 'Bright'; DefaultValue = 'Dim'; PossibleValue = @('Disabled', 'Dim', 'Bright') },
            [pscustomobject]@{ AttributeName = 'KbdBacklightTimeoutAc'; CurrentValue = '10s'; DefaultValue = '10s'; PossibleValue = @('5s', '10s', 'Never') },
            [pscustomobject]@{ AttributeName = 'KbdBacklightTimeoutBatt'; CurrentValue = 'Never'; DefaultValue = '10s'; PossibleValue = @('5s', '10s', 'Never') }
        Mock Clear-TTTela { }
        Mock Show-TTCabecalho { }
        Mock Wait-TT { }
        Mock Set-TTBios { $script:fez += "$Nome=$Valor"; $true }
        BeforeEach { $script:fez = @(); $script:TT_BiosDell = @{}; $luz | ForEach-Object { $script:TT_BiosDell[$_.AttributeName] = $_ } }
        AfterEach { $script:TT_BiosDell = $null; $script:TT_Janela = $null }

        It 'o menu B muda o brilho e o tempo de cada fonte; Enter mantem o atual e numero errado nao grava' {
            $script:resp = New-Object Collections.Queue
            foreach ($x in '4', '1', '5', '3', '6', '1', '4', '', '5', '9', '7', '0') { $script:resp.Enqueue($x) }
            Mock Read-TT { $script:resp.Dequeue() }
            Show-TTMenuBios
            $script:resp.Count | Should Be 0
            $script:fez -join ' ' | Should Be 'KeyboardIllumination=Disabled KbdBacklightTimeoutAc=Never KbdBacklightTimeoutBatt=5s KeyboardIllumination=Bright'
        }
        It 'na janela, cada linha mostra o valor de agora, e o modelo sem luz nao mostra as linhas' {
            $script:TT_Janela = @{}
            Mock Read-TTUma { $script:linhas = @($Itens | ForEach-Object { "$($_.Id) $($_.Estado)" }) -join '|'; '0' }
            Show-TTMenuBios; $script:linhas | Should Be '4 Bright|5 10s|6 Never'
            $script:TT_BiosDell = @{ ThermalManagement = [pscustomobject]@{ CurrentValue = 'Cool' } }
            Show-TTMenuBios; $script:linhas | Should Be '1 Cool'
        }
        It 'Restaurar padroes mostra a luz indo para o padrao que a BIOS informa, e cancelar nao grava' {
            Mock Show-TTEnergia { }
            Mock Read-TTSimNao { $false }   # so ate a confirmacao: dali em diante a funcao muda a energia do PC de verdade
            Mock Write-TTMuda { $script:muda += "$Rotulo $De>$Para" }
            $script:muda = @(); Restore-TTPadroes
            ($script:muda -match '^Luz') -join '|' | Should Be 'Luz do teclado Bright>Dim|Luz na tomada apaga em 10s>10s|Luz na bateria apaga em Never>10s'
            $script:fez.Count | Should Be 0
        }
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
    It 'com o BitLocker protegendo o disco, avisa da chave de recuperacao antes de perguntar; desligado ou suspenso, nao' {
        Mock Get-CimInstance -ParameterFilter { $ClassName -eq 'Win32_EncryptableVolume' } { [pscustomobject]@{ ProtectionStatus = $script:bde } }
        Mock Write-TT { $script:ditos += $Msg }
        Mock Write-TTSeg { }
        Mock Read-TT { if ($Pergunta -match '^Numero') { '1' } }
        Mock Read-TTOpcaoBios { 'Balanced' }
        Mock Read-TTSimNao { $script:ditos += 'pergunta'; $false }
        Mock Set-TTBios { $script:ditos += 'mudou' }
        $script:TT_BiosLenovo = $null
        foreach ($b in 1, 0, $null) {
            $script:bde = $b; $script:ditos = @(); Edit-TTLenovoOpcao
            $script:ditos -join ' | ' | Should Match $(if ($b) { '^O BitLocker esta ligado.*manage-bde -protectors -disable C: -RebootCount 1 \| pergunta$' } else { '^pergunta$' })
        }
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

Describe 'Hibernacao' {
    It 'quem diz se ligou ou desligou e o arquivo, nao o powercfg' {
        function powercfg { $script:pc = "$args" }
        (Get-Command powercfg).CommandType | Should Be 'Function'   # nunca o de verdade
        Mock Get-TTHiberfil { $script:hib }
        Mock Write-TT { $script:dito = $Tipo }
        foreach ($c in '1 on ok', '0 on erro', '0 off ok', '1 off erro') {
            $a = $c -split ' '; $script:hib = $(if ($a[0] -eq '1') { 'arquivo' })
            Switch-TTHibernacao ($a[1] -eq 'on'); "$($a[0]) $($script:pc -replace '/h ') $($script:dito)" | Should Be $c
        }
    }
}

Describe 'O que vale agora' {
    It 'nenhuma funcao cria uma variavel $e: ela esconderia o $E das cores do terminal' {
        $a = [Management.Automation.Language.Parser]::ParseFile($arquivo, [ref]$null, [ref]$null)
        $t = $a.FindAll({ param($n) $n -is [Management.Automation.Language.AssignmentStatementAst] }, $true)
        $jan = ($t | Where-Object { "$($_.Left)" -eq '$TT_JanelaCodigo' }).Extent   # roda em outro lugar, sem terminal
        @($t | Where-Object { "$($_.Left)" -eq '$e' -and ($_.Extent.StartOffset -lt $jan.StartOffset -or $_.Extent.StartOffset -gt $jan.EndOffset) } | ForEach-Object { "linha $($_.Extent.StartLineNumber)" }) -join ', ' | Should Match '^linha \d+$'   # so a das cores
    }
    It 'le a tomada e a bateria do powercfg em qualquer idioma; sem o ajuste, nada' {
        function powercfg { $script:pc = "$args"; $script:sai }
        (Get-Command powercfg).CommandType | Should Be 'Function'   # nunca o de verdade
        $script:sai = '  Configuracao Maxima Possivel: 0xffffffff', '  Unidades: MHz', '  Indice de Correntes Alternadas Atuais: 0x00000000', '  Indice de Correntes Continuas Atuais: 0x000005DC', ''
        $e = Get-TTEnergia SUB_PROCESSOR PROCFREQMAX; "$($e.AC) $($e.DC)" | Should Be '0 1500'
        $script:pc | Should Be '/qh SCHEME_CURRENT SUB_PROCESSOR PROCFREQMAX'
        $script:sai = '    Current AC Power Setting Index: 0x00000001', '    Current DC Power Setting Index: 0x00000003'
        $e = Get-TTEnergia SUB_BUTTONS LIDACTION; "$($TT_AcoesTampa[$e.AC]) $($TT_AcoesTampa[$e.DC])" | Should Be 'Suspender Desligar'
        $script:sai = $null; Get-TTEnergia SUB_BUTTONS LIDACTION | Should BeNullOrEmpty
    }
    It 'proxy do sistema: so o byte 8 com 2 conta; sem dados, nao tem' {
        Test-TTProxySistema (40, 0, 0, 0, 0, 0, 0, 0, 1, 0, 0, 0) | Should Be $false
        Test-TTProxySistema (40, 0, 0, 0, 0, 0, 0, 0, 3, 0, 0, 0) | Should Be $true
        Test-TTProxySistema $null | Should Be $false
    }
    Context 'cores' {
        It 'incompleto nunca sai em verde, nem quando marcar o item desfaz' {
            $itens = @(foreach ($c in 'incompleto', 'em parte', 'ligado') { [pscustomobject]@{ Nome = $c; Estado = $c; Ativo = $true } }) + [pscustomobject]@{ Nome = 'd'; Estado = 'desligado'; Ativo = $false }
            $script:cores = @(); Mock Write-TTSeg { if ($Texto.Trim() -in 'incompleto', 'em parte', 'ligado', 'desligado' -and $Cor -ne 'texto') { $script:cores += $Cor } }; Mock Read-TT { '0' }
            [void](Read-TTEscolha $itens); $script:cores -join ' ' | Should Be 'aviso aviso ok dim'
            $script:TT_Janela = @{}; Mock Read-TTMarcados { $script:cores = $Itens.Cor; '0' }
            try { [void](Read-TTEscolha $itens) } finally { $script:TT_Janela = $null }
            $script:cores -join ' ' | Should Be 'aviso aviso ok dim'
        }
    }
    It 'a tela da rede diz se ha proxy do usuario, do sistema ou por script' {
        Mock Test-TTRede { }; Mock Write-TT { }
        Mock Invoke-TTItens { $false }
        Mock Read-TTEscolha { $script:px = $Itens | Where-Object Nome -eq 'Desligar proxy' }
        Mock Get-ItemProperty { [pscustomobject]@{ ProxyEnable = $script:u; AutoConfigURL = $script:pac; WinHttpSettings = [byte[]](40, 0, 0, 0, 0, 0, 0, 0, $script:s) } } -ParameterFilter { "$Path" -like '*Internet Settings*' }
        foreach ($c in '0 1 - desligado', '1 1 - ligado', '0 3 - ligado', '0 1 PAC desligado') {
            $script:u, $script:s, $p, $sel = $c -split ' '; $script:u = [int]$script:u; $script:s = [byte]$script:s; $script:pac = $(if ($p -eq 'PAC') { 'http://x/p.pac' })
            Invoke-TTRede
            "$($script:u) $($script:s) $(if ($script:px.Detalhe -match 'script de proxy') { 'PAC' } else { '-' }) $($script:px.Estado)" | Should Be $c
        }
    }
    It 'ajuste gravado so em parte aparece "em parte", nao como se nada tivesse mudado' {
        Mock Get-TTPartesItem { $true, $false }
        (New-TTItemReg 'x' 'y' @(, @('HKCU:\x', 'a', 1))).Estado | Should Be 'em parte'
        Mock Get-TTPartesItem { $false }
        (New-TTItemReg 'x' 'y' @(, @('HKCU:\x', 'a', 1))).Estado | Should Be 'padrao'
    }
    It 'antes de confirmar, diz o que muda, o que fica igual e o que o equipamento nao tem' {
        Mock Write-TTValor { $script:v += "$Valor" }
        $script:v = @(); Write-TTMuda 'x' 'ligada' 'desligada'; Write-TTMuda 'x' 'Adaptive' 'Adaptive'; Write-TTMuda 'x' $null 'Adaptive'
        $script:v -join '|' | Should Be 'ligada -> desligada|Adaptive (sem mudanca)|nao existe neste modelo'
    }
    It 'toda tela de escolha informa o atual, ou esta na lista das que escolhem uma acao ou um objeto' {
        $semAtual = 'Invoke-TTEstresse', 'Invoke-TTRemoverOffice', 'Invoke-TTOfficeLocal', 'Show-TTMenuBiosLenovo', 'Edit-TTLenovoOpcao', 'Show-TTMenuBios', 'Invoke-TTImpressao', 'Read-TTAcaoConta'
        $a = [Management.Automation.Language.Parser]::ParseFile($arquivo, [ref]$null, [ref]$null)
        $sem = foreach ($c in $a.FindAll({ param($n) $n -is [Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Read-TTUma' }, $true)) {
            $p = $c.Parent; while ($p -and $p -isnot [Management.Automation.Language.FunctionDefinitionAst]) { $p = $p.Parent }
            if ($p.Name -notin $semAtual -and -not ($c.CommandElements | Where-Object { $_.ParameterName -eq 'Atual' })) { "$($p.Name) linha $($c.Extent.StartLineNumber)" }
        }
        $sem -join ', ' | Should BeNullOrEmpty
    }
}

Describe 'Resultado do SFC' {
    It 'le no log so o que ele nao conseguiu reparar nesta vez' {
        $log = "$TestDrive\CBS.log"
        '2026-12-25 09:00:00, Info CSI 1 [SR] Cannot repair member file antigo', '2026-12-25 10:00:01, Info CSI 2 [SR] Repairing 1 components', '2026-12-25 10:00:02, Info CSI 3 [SR] Cannot repair member file novo' | Set-Content $log
        @(Get-TTSfcFalhas '2026-12-25 10:00:00' $log).Line -join ';' | Should Match '^2026-12-25 10:00:02.*novo$'
        @(Get-TTSfcFalhas '2026-12-25 11:00:00' $log).Count | Should Be 0
        @(Get-TTSfcFalhas '2026-12-25 10:00:00' "$TestDrive\nao-existe.log").Count | Should Be 0
    }
}

Describe 'Janela (opcao J)' {
    It 'as duas interfaces carregam com os controles esperados' {
        Add-Type -AssemblyName PresentationFramework
        $antes = $env:TECNOTOOLS_INTERFACE
        $semMenu = $env:TECNOTOOLS_SEM_MENU
        try {
            $env:TECNOTOOLS_SEM_MENU = '1'
            foreach ($visual in 'classica','nova','invalida') {
                $env:TECNOTOOLS_INTERFACE = $visual
                . $arquivo
                $esperada = if ($visual -eq 'invalida') { $TT_InterfacePadrao } else { $visual }
                $TT_Interface | Should Be $esperada
                $w = [Windows.Markup.XamlReader]::Parse($TT_JanelaXaml)
                $busca = 'Sintoma','LimparBusca','DicaBusca','SemSintoma'
                $busca += 'AtArquivo','AtSalvo','AtPendente','AtResumo','AtRetomar','AtExcluir','AtTroca','AtAjuda','AtResponsavel','AtSenha','AtRepetir','AtConfirmaSenha','AtEscolher','AtCancelar'
                $busca += 'PagChamado','AtTempo','AtTitulo','AtAviso','AtRolagem','AtCadastro','AtN1','AtN2'
                $busca += 'AtNumero','AtAnalista','AtCliente','AtSolicitante','AtProblema','AtPC','AtIniciar','AtCabecalho'
                $busca += 'AtIdentidade','AtQueixa','AtContexto','AtTrabalho','AtRecebido','AtAnterior','AtFerramentas','AtImportar'
                $busca += 'AtNotas','AtResultado','AtPublico','AtValidado','AtEncerrar','AtEscalar','AtDescartar','AtLinhaTitulo'
                $busca += 'AtLinha','AtRevisao','AtInstrucao','AtCopiarInterno','AtTipoNota','AtInterno','AtCopiarCliente','AtResposta'
                $busca += 'AtDecisao','AtConfirmar','AtVoltar','AtPassagem','AtSucessor','AtAssumir','AtNova','AtAcesso'
                $busca += 'AcoesN1','RedeRapida','ResumoPC','TicketN1','ReparosN2','RelatorioN2','OfficeN1','OfficeN2','LegendaProblemas','FavoritosInicio'
                $busca += 'Limpar365','FerramentasBusca','Painel365','Guias365','Ficha365','Fechar365','Titulo365','Itens365','Notas365','Copiar365','Zerar365','Estado365'
                foreach ($nome in $busca) { [bool]$w.FindName($nome) | Should Be ($esperada -eq 'nova') }
                $faltam = @([regex]::Matches($TT_JanelaCodigo.ToString(), '\$c\.([A-Z]\w+)') | ForEach-Object { $_.Groups[1].Value } | Select-Object -Unique | Where-Object { $_ -notin $busca -and -not $w.FindName($_) })
                $faltam -join ', ' | Should BeNullOrEmpty
            }
        } finally {
            $env:TECNOTOOLS_INTERFACE = $antes
            $env:TECNOTOOLS_SEM_MENU = $semMenu
        }
    }
    It 'acompanha o chamado, separa os textos, transfere, encerra e limpa a ficha' {
        $antes=$env:TECNOTOOLS_INTERFACE
        $semMenu=$env:TECNOTOOLS_SEM_MENU
        try {
            $env:TECNOTOOLS_INTERFACE='nova'; $env:TECNOTOOLS_SEM_MENU='1'
            . $arquivo
            $script:TT_Maq=@{Equipamento='Notebook de teste';Portatil=$true;Marca='Dell'}
            $Elo=New-TTElo
            $Elo.Computador='PC-TESTE'
            $Elo.Preferencias=$Elo.ArquivoPC='INVALIDO'
            $testeAt='Software\TecnoTools-Teste'+[guid]::NewGuid().ToString('N')
            $Elo.ChaveAt=$testeAt
            $cenario={
                $ErrorActionPreference='Stop'
                $st.AvisoFav=$false; $st.Memoria=$false
                function Clicar($id) { $c[$id].RaiseEvent([Windows.RoutedEventArgs]::new($clique)) }
                Clicar AtAcesso
                if ($c.PagChamado.Visibility -ne 'Visible') {throw 'Ficha nao abriu'}
                Clicar AtIniciar
                if ($st.Ficha) {throw 'Aceitou ficha sem numero'}
                $c.AtNumero.Text='10482'
                $c.AtCliente.Text='Empresa Exemplo'
                $c.AtSolicitante.Text='Carla'
                $c.AtAnalista.Text='Lucas'
                $c.AtProblema.Text='Outlook fecha ao abrir anexos. A falha acontece desde ontem.'
                $st.WindowsAt='Windows 11 Pro (build 26300)'
                Clicar AtIniciar
                Clicar AtFerramentas
                $c.Guias365.Children[0].Tag.Marcados[0]=$true
                $c.Guias365.Children[0].Tag.Notas='teste privado'
                Tratar @{ T='inicio'; Tecla='office-n1'; Titulo='Outlook e OneDrive'; Detalhe='Diagnostico local' }
                Tratar @{ T='linha'; Tipo='aviso'; Texto='Aviso com dados confidenciais' }
                Tratar @{ T='fim'; Reiniciar=$false }
                IrAt
                Clicar AtImportar
                if ($c.AtNotas.Text -notmatch 'teste privado') {throw 'Notas nao importadas'}
                $c.AtNotas.Text='Falha reproduzida no aplicativo. O mesmo anexo abriu no navegador.'
                $c.AtResultado.Text='Verificar o perfil local e testar os suplementos do Outlook.'
                $c.AtPublico.Text='Confirmamos que o anexo abre pelo navegador.'
                Tratar @{ T='atividade'; Nome='DNS'; Estado='Executado'; Cor='ok'; Detalhe='Rede' }
                Clicar AtEscalar
                if ($st.Ficha.Relogio.IsRunning -or $c.AtInterno.Text -notmatch 'DNS') {throw 'Erro na revisao'}
                Clicar AtVoltar
                if (-not $st.Ficha.Relogio.IsRunning) {throw 'Tempo nao retomado'}
                Clicar AtEscalar
                if ($c.AtInterno.Text -notmatch 'Com aviso' -or $c.AtResposta.Text -match 'Lucas|suplementos|confidenciais') { throw 'Erro na separacao' }
                Clicar AtConfirmar
                if ($st.Ficha.Etapa -ne 'transferida') {throw 'Falha na passagem'}
                $c.AtSucessor.Text='Ana'
                Clicar AtAssumir
                if ($st.Ficha.Nivel -ne 'N2') { throw 'Erro nivel' }
                $c.AtResultado.Text='Abertura testada com o suplemento desativado.'
                if ($c.AtAnterior.Text -notmatch 'Lucas' -or $c.AtPublico.Text) {throw 'Erro no repasse'}
                Clicar AtEscalar
                if ($c.AtInterno.Text -notmatch 'N2 -> N1') {throw 'Destino incorreto'}
                Clicar AtVoltar
                Clicar AtEncerrar
                if ($c.AtResposta.Text -match 'resolvido') {throw 'Validacao presumida'}
                Clicar AtVoltar
                $c.AtValidado.IsChecked=$true
                Clicar AtEncerrar
                Clicar AtConfirmar
                if ($st.Ficha.Etapa -ne 'fechada') {throw 'Erro fechamento'}
                if ($c.AtResposta.Text -notmatch 'resolvido' -or $c.AtInterno.Text -notmatch 'Ana') {throw 'Erro na nota final'}
                Clicar AtNova
                if ($st.Ficha -or $c.AtNotas.CanUndo -or $c.AtAnterior.Text -or (TemNotas365)) {throw 'Restaram dados'}
                $Elo.Testado=$true
            }
            # Executa os cliques sem abrir a janela e confirma o descarte final.
            $codigo=$TT_JanelaCodigo.ToString().Replace('[void]$w.ShowDialog()',$cenario.ToString())
            $codigo=$codigo -replace '(?m)\[Windows.MessageBox\]::Show\(.*?\)(?= -ne ''Yes'')',"'Yes'"
            & ([scriptblock]::Create($codigo))
            $Elo.Erro | Should BeNullOrEmpty
            $Elo.Testado | Should Be $true
        } finally {
            if ($testeAt) { [Microsoft.Win32.Registry]::CurrentUser.DeleteSubKeyTree($testeAt,$false) }
            $env:TECNOTOOLS_INTERFACE=$antes
            $env:TECNOTOOLS_SEM_MENU=$semMenu
        }
    }
    It 'retoma a ficha protegida em outra janela e importa uma passagem autenticada em outro perfil' {
        $antes=$env:TECNOTOOLS_INTERFACE
        $semMenu=$env:TECNOTOOLS_SEM_MENU
        $raizAt='Software\TecnoTools-Teste'+[guid]::NewGuid().ToString('N')
        $pacoteTeste=Join-Path $TestDrive 'passagem.ttat'
        try {
            $env:TECNOTOOLS_INTERFACE='nova'; $env:TECNOTOOLS_SEM_MENU='1'
            . $arquivo
            function SimularJanelaAt($pc,$passos) {
                $Elo=New-TTElo
                $Elo.ChaveAt="$raizAt\$pc"; $Elo.Computador=$pc
                $Elo.Preferencias=$Elo.ArquivoPC='INVALIDO'
                $Elo.DestinoTeste=$pacoteTeste
                $codigo=$TT_JanelaCodigo.ToString().Replace('[void]$w.ShowDialog()',('$ErrorActionPreference="Stop"; '+$passos.ToString()+'; $Elo.Testado=$true'))
                $codigo=$codigo.Replace('if (-not $dlg.ShowDialog($w)) { return }','$dlg.FileName=$Elo.DestinoTeste')
                & ([scriptblock]::Create($codigo))
                $Elo.Erro | Should BeNullOrEmpty
                $Elo.Testado | Should Be $true
            }
            SimularJanelaAt 'PC-A' {
                $c.AtNumero.Text='234'; $c.AtAnalista.Text='Lucas'; $c.AtProblema.Text='Falha no Outlook'
                IniciarAt
                $c.AtNotas.Text='Somente interno'
                $c.Guias365.Children[0].Tag.Marcados[0]=$true
                $st.Ficha.Acumulado=[timespan]::FromMinutes(12)
                EventoAt 'Teste local' 'Com aviso' aviso 'verificar'
                if (-not $st.AlteradoAt -or -not (GravarAt)) { throw 'Nao salvou' }
                $local=[Microsoft.Win32.Registry]::GetValue("HKEY_CURRENT_USER\$($Elo.ChaveAt)",'Ficha',$null)
                if (-not $local -or [Text.Encoding]::UTF8.GetString($local) -match 'Somente interno') { throw 'Dados locais desprotegidos' }
            }
            SimularJanelaAt 'PC-A' {
                if (-not $st.PendenteAt.Ficha -or $st.PendenteAt.Ficha.Relogio.IsRunning) { throw 'Nao detectou a ficha pausada' }
                RestaurarAt $st.PendenteAt ''
                if ($c.AtNotas.Text -ne 'Somente interno' -or -not $c.Guias365.Children[0].Tag.Marcados[0] -or
                    $st.Ficha.Eventos[0].Nome -ne 'Teste local' -or (DuracaoAt $st.Ficha) -notlike '00:12:*') { throw 'Perdeu dados' }
                $c.AtResultado.Text='Verificar suplementos'
                RevisarAt $true
                $c.AtInterno.AppendText(' / revisado')
                if (-not (GravarAt)) { throw 'Nao salvou revisao' }
            }
            SimularJanelaAt 'PC-A' {
                RestaurarAt $st.PendenteAt ''
                if ($st.Ficha.Relogio.IsRunning -or $c.AtInterno.Text -notmatch 'revisado') { throw 'Revisao perdida' }
                ConfirmarAt
                TrocaAt
                $c.AtSenha.Password=$c.AtConfirmaSenha.Password='senha-ficticia-123'
                TransferirArquivoAt
                if (-not [IO.File]::Exists($Elo.DestinoTeste) -or $c.AtSenha.Password) { throw 'Erro ao exportar' }
            }
            SimularJanelaAt 'PC-B' {
                $pacote=[IO.File]::ReadAllBytes($Elo.DestinoTeste)
                if ([Text.Encoding]::UTF8.GetString($pacote) -match 'Somente interno|Lucas') { throw 'Arquivo em claro' }
                TrocaAt
                $c.AtSenha.Password='senha-errada-456'; $c.AtResponsavel.Text='Ana'
                TransferirArquivoAt
                if ($st.Ficha -or $st.RevisaoAt -or $c.AtSenha.Password) { throw 'Aceitou senha errada' }
                $pacote[40]=$pacote[40] -bxor 1
                $recusado=$false
                try { [void](PacoteAt $pacote 'senha-ficticia-123' $true) } catch { $recusado=$_.Exception.Message -eq 'Autenticacao invalida' }
                if (-not $recusado) { throw 'Arquivo alterado' }
                TrocaAt
                $c.AtSenha.Password='senha-ficticia-123'; $c.AtResponsavel.Text='Ana'
                TransferirArquivoAt
                if ($st.Ficha.Analista -ne 'Ana' -or $st.Ficha.Nivel -ne 'N2' -or $st.Ficha.PC -ne 'PC-A' -or
                    $c.AtAnterior.Text -notmatch 'revisado' -or $c.AtNotas.Text -ne 'Somente interno') { throw 'Erro ao assumir' }
            }
            SimularJanelaAt 'PC-B' {
                RestaurarAt $st.PendenteAt ''
                if ($st.Ficha.Analista -ne 'Ana' -or $st.Ficha.Etapa -ne 'ativa') { throw 'Novo responsavel perdido' }
                $c.AtResultado.Text='Testado'
                RevisarAt $false
                ConfirmarAt
                if ([Microsoft.Win32.Registry]::GetValue("HKEY_CURRENT_USER\$($Elo.ChaveAt)",'Ficha',$null)) { throw 'Ficha encerrada ficou salva' }
            }
        } finally {
            [Microsoft.Win32.Registry]::CurrentUser.DeleteSubKeyTree($raizAt,$false)
            $env:TECNOTOOLS_INTERFACE=$antes
            $env:TECNOTOOLS_SEM_MENU=$semMenu
        }
    }
    It 'a evidencia HTML escapa dados da maquina e nao permite scripts' {
        $html = ConvertTo-TTEvidencia @(@{ Nome='IP'; Valor='<script>teste</script>'; Cor='erro' }) (Get-Date)
        $html | Should Match '&lt;script&gt;'
        $html | Should Not Match '<script>'
    }
    It 'a triagem continua depois de uma falha DNS e nao altera a rede' {
        function Get-NetIPConfiguration { @{ NetAdapter=@{ Status='Up'; HardwareInterface=$true }; IPv4Address=@{IPAddress='169.254.1.1'} } }
        function Resolve-DnsName { throw 'falha simulada' }
        function Invoke-WebRequest { @{StatusCode=200} }
        $linhas = @(Get-TTProvasRede)
        ($linhas | Where-Object Nome -eq 'IPv4 local').Cor | Should Be 'aviso'
        ($linhas | Where-Object Nome -eq 'DNS do Windows').Cor | Should Be 'erro'
        ($linhas | Where-Object Nome -eq 'Internet HTTPS').Cor | Should Be 'ok'
    }
    It 'persiste favoritos e as ultimas 100 atividades sem texto do chamado' {
        foreach ($fn in $TT_JanelaCodigo.Ast.FindAll({ param($a) $a -is [Management.Automation.Language.FunctionDefinitionAst] },$true)) {
            if ($fn.Name -in 'IniciarPaineis','RegistrarAtividade','AlternarFavorito') { . ([scriptblock]::Create($fn.Extent.Text)) }
        }
        function AtalhosFavoritos {}
        $key = 'Software\TecnoTools-Teste-' + [guid]::NewGuid().ToString('N')
        $elo = @{ Preferencias="HKEY_CURRENT_USER\$key"; ArquivoPC="HKEY_CURRENT_USER\$key\pc1" }
        $todas = @(@{Id='N'})
        $st = @{ Tecla='N'; Frase='texto do chamado' }
        try {
            IniciarPaineis
            AlternarFavorito 'N'
            AlternarFavorito 'office-n1'
            AlternarFavorito 'inexistente'
            $st.Historico = @('2026-01-01 00:00:00|N|1|3') * 100
            $st.Relogio = [Diagnostics.Stopwatch]::StartNew()
            RegistrarAtividade 2
            $st = @{}; IniciarPaineis
            $st.Favoritos -join ',' | Should Be 'N,office-n1'
            $st.Historico.Count | Should Be 100
            $st.Historico[0] | Should Match '\|N\|2\|\d+$'
            $st.Historico -join ',' | Should Not Match 'chamado'
            AlternarFavorito 'N'
            AlternarFavorito 'office-n1'
            $elo.ArquivoPC = "HKEY_CURRENT_USER\$key\pc2"
            $st = @{}; IniciarPaineis
            $st.Favoritos.Count | Should Be 0
            $st.Historico.Count | Should Be 0
        } finally { [Microsoft.Win32.Registry]::CurrentUser.DeleteSubKeyTree($key,$false) }
    }
    It 'bloqueia pagina em impressora virtual, alterada ou sem confirmacao' {
        $p = @{ Name='Fila teste'; PortName='PORTPROMPT:'; DriverName='Teste' }
        $alvo = @{ Nome=$p.Name; Porta=$p.PortName; Driver=$p.DriverName }
        function Get-Printer { $p }
        function Write-TTValor {}
        function Write-TT {}
        function Read-TTSimNao { $controle.confirmou }
        function Invoke-TTPaginaTeste { $controle.enviou++ }
        $controle = @{ confirmou=$false; enviou=0 }
        { Invoke-TTFilaSelecionada $alvo -Testar } | Should Throw 'fila virtual'
        $p.PortName='USB001'
        { Invoke-TTFilaSelecionada $alvo -Testar } | Should Throw 'impressora mudou'
        $alvo.Porta=$p.PortName
        Invoke-TTFilaSelecionada $alvo -Testar
        $controle.enviou | Should Be 0
        $controle.confirmou=$true
        Invoke-TTFilaSelecionada $alvo -Testar
        $controle.enviou | Should Be 1
    }
    It 'a consulta da fila omite nome do documento e do autor' {
        function Get-Printer { @{ Name='Laser'; PortName='USB'; DriverName='XYZ' } }
        function Get-PrintJob { @{ Id=5; DocumentName='confidencial'; UserName='privado'; JobStatus='Printing'; TotalPages=4 } }
        function Write-TTValor($rotulo,$valor) { "$rotulo $valor" }
        $texto = (Invoke-TTFilaSelecionada @{Nome='Laser'; Porta='USB'; Driver='XYZ'}) -join ' '
        $texto | Should Match 'Printing'
        $texto | Should Not Match 'confidencial|privado'
    }
    It 'oferece apenas as acoes locais aplicaveis ao perfil' {
        $d = @{ Outlook='outlook.exe'; Drive='OneDrive.exe'; Ativos=@() }
        $a = @(Get-TTAcoesOfficeLocal $d)
        $a.Id -join ',' | Should Be '1,2,3,4'
        $a[0].Parametro | Should Be '/safe'
        $a[3].Parametro | Should Be '/reset'
        $a[3].Risco | Should Be $true
        $d.Ativos = 'OUTLOOK','OneDrive'
        @(Get-TTAcoesOfficeLocal $d).Id -join ',' | Should Be '2,4'
        @(Get-TTAcoesOfficeLocal @{}).Id -join ',' | Should Be '2'
    }
    It 'N1 consulta sem executar e N2 exige confirmacao antes do reset' {
        function Get-TTOfficeLocal { @{ Drive=(Get-Process -Id $PID).Path; Ativos=@(); Usuario='Teste' } }
        function Write-TTValor {}
        function Write-TT {}
        function Read-TTUma { $registro.escolhas++; '4' }
        function Read-TTSimNao($Pergunta,$Nivel) { $registro.nivel=$Nivel; $registro.aceita }
        function Start-TTOfficeLocal($Estado,$Acao) { $registro.acao=$Acao.Parametro }
        $registro = @{ escolhas=0; aceita=$false }
        Invoke-TTOfficeLocal
        $registro.escolhas | Should Be 0
        Invoke-TTOfficeLocal -Reparos
        $registro.nivel | Should Be 'perigo'
        $registro.acao | Should BeNullOrEmpty
        $registro.aceita=$true
        Invoke-TTOfficeLocal -Reparos
        $registro.acao | Should Be '/reset'
    }
    It 'recusa reparo se o usuario da sessao mudou' {
        function Get-TTOfficeLocal { @{ Sid='outro'; Sessao=1; Drive='OneDrive.exe' } }
        { Start-TTOfficeLocal @{Sid='original'; Sessao=1} @{Id=4; Exe='OneDrive.exe'} } | Should Throw 'sessao ou o aplicativo mudou'
    }
    It 'a nova interface filtra ferramentas e separa os roteiros e notas do Microsoft 365' {
        $antes = $env:TECNOTOOLS_INTERFACE
        $semMenu = $env:TECNOTOOLS_SEM_MENU
        try {
            $env:TECNOTOOLS_INTERFACE = 'nova'
            $env:TECNOTOOLS_SEM_MENU = '1'
            . $arquivo
        } finally {
            $env:TECNOTOOLS_INTERFACE = $antes
            $env:TECNOTOOLS_SEM_MENU = $semMenu
        }
        Add-Type -AssemblyName PresentationFramework
        $w = [Windows.Markup.XamlReader]::Parse($TT_JanelaXaml)
        $c = @{}
        foreach ($m in [regex]::Matches($TT_JanelaXaml, 'x:Name="([A-Z]\w+)"')) { $c[$m.Groups[1].Value] = $w.FindName($m.Groups[1].Value) }
        $pincel = $TT_CoresJanela; $fraco = @{ azul='Black' }
        $Elo = @{ Cenas=Get-TTCenas }
        $todas = @(Get-TTSecoesJanela | ForEach-Object { $_.Itens })
        foreach ($fn in $TT_JanelaCodigo.Ast.FindAll({ param($a) $a -is [Management.Automation.Language.FunctionDefinitionAst] },$true)) {
            if ($fn.Name -in 'TemNotas365','LimparFichas365','Preparar365','Abrir365','Atualizar365','Resumo365','FiltrarSintomas','Peca','Texto','Mostra','Conteudo','Desenho','Moldar','Ficha','Lado','Glifo') { . ([scriptblock]::Create($fn.Extent.Text)) }
        }
        Preparar365
        $c.Guias365.Children.Count | Should Be 4
        $clique = [Windows.Controls.Primitives.ButtonBase]::ClickEvent
        $c.Guias365.Children[0].RaiseEvent([Windows.RoutedEventArgs]::new($clique))
        $c.Itens365.Children[0].IsChecked = $true
        $c.Itens365.Children[0].RaiseEvent([Windows.RoutedEventArgs]::new($clique))
        $c.Notas365.Text = 'teste local'
        $resumo = Resumo365 $c.Ficha365.Tag
        $resumo | Should Match 'Verificado'
        $resumo | Should Match 'Pendente'
        $resumo | Should Match 'teste local'
        Abrir365 $c.Guias365.Children[1].Tag
        $c.Notas365.CanUndo | Should Be $false
        $c.Limpar365.Visibility | Should Be 'Visible'
        (Resumo365 $c.Ficha365.Tag) | Should Not Match 'teste local|Verificado'
        Abrir365 $c.Guias365.Children[0].Tag
        $c.Notas365.Text | Should Be 'teste local'
        $c.Sintoma.Text = 'onedrive'; FiltrarSintomas
        $c.OfficeN1.Visibility | Should Be 'Visible'
        $c.Guias365.Children[2].Visibility | Should Be 'Visible'
        $c.Ficha365.Visibility | Should Be 'Collapsed'
        $c.Sintoma.Text = 'DNS'; FiltrarSintomas
        $c.FerramentasBusca.Children[0].Tag | Should Be 'N'
        $c.Sintoma.Text = 'semresultadoxyz'; FiltrarSintomas
        $c.SemSintoma.Visibility | Should Be 'Visible'
        $c.Sintoma.Clear(); FiltrarSintomas
        $c.FerramentasBusca.Children.Count | Should Be 0
        $c.Painel365.Visibility | Should Be 'Visible'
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
    Context 'do problema ao chamado' {
        BeforeEach { $script:TT_Maq = [pscustomobject]@{ Marca = 'Dell'; Equipamento = 'Teste'; Portatil = $true; BiosWmi = $true } }
        It 'cada opcao tem a sua cena, e as cenas usam eixos que a janela conhece' {
            $cenas = Get-TTCenas; $ids = @(Get-TTSecoesJanela | ForEach-Object { $_.Itens } | ForEach-Object { $_.Id }) + 'reiniciar'
            @($ids | Where-Object { -not $cenas[$_] }) -join ' ' | Should BeNullOrEmpty
            $cenas.Count | Should Be $ids.Count
            @($cenas.Values | Where-Object { $_.Eixo -cnotin 'S', 'SX', 'SY', 'X', 'Y', 'G', 'O' -or $_.Passos.Count -lt 2 -or $_.Ms -lt 500 }).Count | Should Be 0
            @($cenas.Values | ForEach-Object { "$($_.Icone) $($_.Eixo)" } | Select-Object -Unique).Count | Should Be $cenas.Count   # nenhuma repetida
        }
        It 'todo caminho usa opcoes que existem e termina nos dados do chamado' {
            $ids = @(Get-TTItensMenu | ForEach-Object { $_.Tecla })
            foreach ($p in Get-TTProblemas) {
                @($p.Passos | Where-Object { $_.Id -cnotin $ids -or -not $_.Porque }).Count | Should Be 0
                $p.Passos.Count -ge 2 | Should Be $true
                $p.Passos[-1].Id | Should Be 'T'
            }
        }
        It 'sem bateria nem BIOS por WMI, esses passos saem do caminho' {
            $script:TT_Maq.Portatil = $false; $script:TT_Maq.BiosWmi = $false
            @(Get-TTProblemas | ForEach-Object { $_.Passos } | Where-Object { $_.Id -in '4', '7', 'B' }).Count | Should Be 0
        }
        It 'tampa, carga e suspensao so aparecem onde a opcao tem mesmo isso (B da Dell, notebook)' {
            $conta = { "$(@(Get-TTProblemas | ForEach-Object { $_.Passos } | Where-Object { $_.Porque -match '^(Modo de carga|N.o ligar|Suspenso)' }).Count) $(@(Get-TTProblemas | Where-Object { $_.Nome -like 'Bateria*' }).Count)" }
            & $conta | Should Be '4 1'
            $script:TT_Maq.Marca = 'Lenovo'; & $conta | Should Be '2 1'
            $script:TT_Maq.Marca = 'Dell'; $script:TT_Maq.Portatil = $false; & $conta | Should Be '0 0'
        }
    }
    It 'perigo so confirma no segundo toque, depois de o botao encher; o passo so conta se algo aconteceu' {
        $codigo = [Management.Automation.Language.Parser]::ParseInput($TT_JanelaCodigo.ToString(), [ref]$null, [ref]$null)
        foreach ($n in 'Cedo', 'Confirmar', 'Sim', 'Armou', 'Desarmar', 'Proximo', 'Escreveu', 'Pior', 'Tratar') { . ([scriptblock]::Create($codigo.Find({ param($x) $x -is [Management.Automation.Language.FunctionDefinitionAst] -and $x.Name -eq $n }.GetNewClosure(), $true).Extent.Text)) }
        foreach ($n in 'Anima', 'Treme', 'Encher', 'Avisa', 'Pausa', 'Barra', 'Trilha', 'Mostra', 'Voltar', 'NomeOpcao') { Set-Item "function:$n" { } }
        function Responder($R) { $script:deu += $R }
        $c = @{ Principal = @{}; Estado = @{}; Folha = @{} }; $Elo = @{ Txt = @{} }; $script:deu = ''
        $st = @{ Desde = (Get-Date).AddSeconds(-5); Perigo = $true; Arma = ''; Espera = 'pergunta'; Sim = 'Apagar' }
        Confirmar; Confirmar; Confirmar
        $script:deu | Should Be ''
        Armou; Desarmar; Confirmar
        $script:deu | Should Be ''
        Armou; Confirmar
        $script:deu | Should Be 's'
        $st.Desde = Get-Date; Confirmar   # duplo clique vindo da tela anterior
        $script:deu | Should Be 's'
        $st.Desde = (Get-Date).AddHours(1); Cedo | Should Be $false   # o relogio do Windows foi atrasado: os botoes seguem valendo

        $st = @{ Cam = @{ Passos = 1, 2, 3 }; Res = 'ok', $null, 'ok'; Passo = 1; Linhas = 0; Cancelou = $false; Pior = 0; Fez = 0; Frase = ''; Citadas = @(); Ir = $false }
        Proximo | Should Be 1   # os dados do chamado copiados no comeco nao encerram o caminho
        Escreveu dim 'Cancelado. Nada foi apagado.'; Tratar @{ T = 'fim' }
        $st.Res[1] | Should BeNullOrEmpty
        function Seguir { $st.Destino = Proximo }
        function Caminho { $st.Destino = -1 }
        $st.Res[2] = $null; $st.Pulando = $true; $st.Cancelou = $true
        Tratar @{ T = 'fim' }
        $st.Res[1] | Should Be 'pulado'
        $st.Destino | Should Be 2
        $st.Pulando | Should Be $false
        $st.Res[2] = 'ok'; $st.Pulando = $true
        Tratar @{ T = 'fim' }
        $st.Destino | Should Be -1
        $st.Fez = 1; Tratar @{ T = 'fim' }   # saiu pelo Voltar, mas ja tinha feito
        $st.Res[1] | Should Be 'ok'
        $st.Res[1] = $null; $st.Fim = $true; Proximo | Should Be -1
        Pior aviso 'primeiro'; Pior aviso 'segundo'; Pior ok 'terceiro'; "$($st.Pior) $($st.Frase)" | Should Be '2 primeiro'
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
        It 'a pergunta leva o nivel, o efeito e os nomes dos botoes; item perigoso sobe o nivel' {
            function Ultima { $m = $null; $u = $null; while ($script:TT_Janela.Fila.TryDequeue([ref]$m)) { if ($m.T -eq 'pergunta') { $u = $m } }; $u }
            Janela '0', '0', '0', '0', '0', '0'
            [void](Read-TTSimNao 'Tornar administrador? Nao = usuario comum' perigo 'Nao tem volta.' -Sim Administrador -Nao 'Usuario comum'); $m = Ultima
            "$($m.Nivel)|$($m.Sim)|$($m.Texto)" | Should Be 'perigo|Administrador|Tornar administrador?'
            $m.Nao | Should Be "Usu$([char]0xE1)rio comum"; $m.Efeito | Should Be "N$([char]0xE3)o tem volta."
            [void](Read-TTSimNao 'Abrir?'); $m = Ultima; "$($m.Nivel)|$($m.Sim)" | Should Be 'leve|Sim'
            $a = [pscustomobject]@{ Nome = 'a'; Acao = { }; Ativo = $null }; $b = [pscustomobject]@{ Nome = 'b'; Acao = { }; Ativo = $null; Perigo = 'Corta o acesso.' }
            [void](Invoke-TTItens @($a) 'x' -Efeito 'tem volta'); (Ultima).Nivel | Should Be 'cuidado'
            [void](Invoke-TTItens @($a, $b) 'x' -Efeito 'tem volta'); $m = Ultima; "$($m.Nivel) $($m.Efeito)" | Should Be 'perigo Corta o acesso. tem volta'
            Mock Get-TTAlvosLixo { [pscustomobject]@{ Id = 'a'; Nome = 'Cache'; Caminhos = @(); Padrao = $true; Aviso = '' }; [pscustomobject]@{ Id = 'b'; Nome = 'Lixeira'; Caminhos = @(); Padrao = $false; Aviso = '' } }
            Mock Get-TTTamanhoCaminhos { 5MB }; Mock Clear-TTAlvo { }
            Janela '1', '0'; Invoke-TTLimpeza; (Ultima).Nivel | Should Be 'cuidado'
            Janela '1,2', '0'; Invoke-TTLimpeza; $m = Ultima; $m.Nivel | Should Be 'perigo'; $m.Efeito | Should Match 'Lixeira'
        }
        It 'desistir dentro de um item nao e falha, e os outros itens seguem' {
            Mock Add-TTLog { }
            Janela 's'
            [void](Invoke-TTItens @([pscustomobject]@{ Nome = 'a'; Ativo = $null; Acao = { throw 'cancelado pelo tecnico' } }, [pscustomobject]@{ Nome = 'b'; Ativo = $null; Acao = { } }) 'x')
            $m = $null; $l = @(while ($script:TT_Janela.Fila.TryDequeue([ref]$m)) { if ($m.T -eq 'linha' -and $m.Tipo -ne 'titulo') { "$($m.Tipo) $($m.Texto -replace '\..*')" } })
            $l -join '|' | Should Be 'dim Cancelado|ok Feito'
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
        It 'a escolha marca o que vale agora: tampa, limite na bateria, BIOS e licenca do Office' {
            function Marcado { $m = $null; while ($script:TT_Janela.Fila.TryDequeue([ref]$m)) { if ($m.T -eq 'escolha') { (@($m.Itens | Where-Object { $_.Estado -eq 'atual' -and $_.Id -eq $m.Atual }).Nome) -join '+' } elseif ($m.T -eq 'campo') { "[$($m.Padrao)]" } } }
            Mock Invoke-PowerCfg { }
            Mock Get-TTEnergia { $script:vale }
            Mock Get-TTHiberfil { }
            $script:vale = [pscustomobject]@{ AC = 0; DC = 1 }
            Janela '2', '2'; Set-TTAcaoTampa; (Marcado) -join '|' | Should Be 'Nada|Suspender'
            foreach ($c in '2000=2000 MHz', '1500=1500 MHz', '3000=3000 MHz', '0=Sem limite', '1800=Outro valor') {
                $mhz, $nome = $c -split '='; $script:vale = [pscustomobject]@{ AC = 0; DC = [int64]$mhz }
                Janela '0'; [void](Read-TTLimiteBateria); (Marcado) -join '|' | Should Be $nome
            }
            Janela '5', '=900'; Read-TTLimiteBateria | Should Be 900; (Marcado) -join '|' | Should Be 'Outro valor|[1800]'
            $script:vale = $null   # leitura falhou: nenhuma marca, em vez de uma errada
            Janela '2', '2'; Set-TTAcaoTampa; ((Marcado) -join '') | Should BeNullOrEmpty
            Janela '0'; [void](Read-TTLimiteBateria); ((Marcado) -join '') | Should BeNullOrEmpty
            Mock Get-TTAtributoBios { [pscustomobject]@{ CurrentValue = 'Quiet'; PossibleValue = @('Optimized', 'Quiet') } }
            Janela '0'; [void](Read-TTOpcaoBios 'x' @{} 'Optimized'); Marcado | Should Be 'Quiet'
            Mock Get-TTAtributoBios { [pscustomobject]@{ CurrentValue = 'Fora'; PossibleValue = @('Optimized', 'Quiet') } }   # a BIOS diz um valor que nao esta na lista dela
            Janela '0'; [void](Read-TTOpcaoBios 'x' @{} 'Optimized'); $m = $null; [void]$script:TT_Janela.Fila.TryDequeue([ref]$m); $m.Pergunta | Should Be 'x (agora: Fora)'
            Mock Get-ItemProperty { [pscustomobject]@{ ProductReleaseIds = 'VisioProRetail,O365ProPlusRetail' } } -ParameterFilter { "$Path" -like '*ClickToRun*' }
            Janela '0'; [void](Read-TTProdutoOffice); Marcado | Should Be 'E3 ou E5'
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
            foreach ($p in 'limpar=cuidado', 'continuar=perigo') {   # limpar registros orfaos nao e tirar o Office
                Janela '0'; [void](Invoke-TTPrograma $ps "-NoProfile -Command `"Write-Host '##?##Digite SIM para $($p -replace '=.*')'; [void][Console]::In.ReadLine()`"" { })
                $m = $null; [void]$script:TT_Janela.Fila.TryDequeue([ref]$m); $m.Nivel | Should Be ($p -replace '.*=')
            }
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
    It 'conta os mesmos pontos que a tela e sai com acentos, sem mexer no que veio da maquina' {
        $script:TT_Maq = [pscustomobject]@{ Equipamento = 'Teste' }; $script:ditos = @()
        Mock Write-TT { $script:ditos += $Msg }
        Mock Write-TTValor { }
        $s = New-TTSecao 'Processador e memoria'
        Add-TTLinha $s 'Numero de serie' 'SERVICO-NAO-01'
        Add-TTLinha $s '  Memoria' 'so 4 GB' aviso
        Add-TTLinha $s '' 'Menos de 8 GB: nao e o ideal' aviso   # explica a linha de cima: nao e outro ponto
        Add-TTLinha $s 'Ativacao' 'NAO ativado' erro
        Show-TTSecoes @($s)
        $script:ditos[-1] | Should Be '2 ponto(s) de atencao, 1 critico(s).'
        $html = ConvertTo-TTHtml @($s)
        [regex]::Matches($html, '<div class="(aviso|erro)">').Count | Should Be 2
        $txt = [Net.WebUtility]::HtmlDecode($html); $a = [char]0xE3; $e = [char]0xE9; $o = [char]0xF3; $u = [char]0xFA; $c = [char]0xE7
        foreach ($p in "Processador e mem${o}ria</h2>", "N${u}mero de s${e}rie", 'SERVICO-NAO-01', "Mem${o}ria: s${o} 4 GB</div>", "n${a}o $e o ideal", "Ativa$c${a}o: N${a}o ativado</div>") {
            $txt.Contains($p) | Should Be $true
        }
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
