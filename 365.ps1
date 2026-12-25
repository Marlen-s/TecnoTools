# Tecnoporto 365 - executar no PowerShell comum do analista.
# irm https://raw.githubusercontent.com/Marlen-s/TecnoTools/main/365.ps1 | iex
& {
    param([switch]$SomenteVerificar)
    $ErrorActionPreference = 'Stop'
    $revisao = '8d98b33a7fe67b12a41819ab96ce2d6868ebc55d'
    $identidade = [Security.Principal.WindowsIdentity]::GetCurrent()
    if (([Security.Principal.WindowsPrincipal]$identidade).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
        throw 'Abra o PowerShell comum, sem administrador, no perfil do analista.'
    }

    function Localizar-Executavel([string]$Nome, [string]$Padrao) {
        if (Test-Path -LiteralPath $Padrao -PathType Leaf) { return $Padrao }
        (Get-Command $Nome -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1).Source
    }
    function Instalar-Dependencia([string]$Pacote) {
        if ($SomenteVerificar) { throw "Dependencia ausente: $Pacote" }
        if (-not (Get-Command winget.exe -ErrorAction SilentlyContinue)) {
            throw 'Atualize o Instalador de Aplicativo da Microsoft Store para habilitar o WinGet.'
        }
        Write-Host "Preparando $Pacote pelo WinGet..."
        & winget.exe install --source winget --exact --id $Pacote
        if ($LASTEXITCODE -ne 0) { throw "Nao foi possivel instalar $Pacote. Confira as permissoes da estacao." }
    }
    function Testar-PowerShell7($Caminho) {
        if (-not $Caminho) { return $false }
        & $Caminho -NoProfile -NonInteractive -Command 'if ($PSVersionTable.PSVersion -lt [version]::new(7,4) -or -not (Get-Command Save-PSResource -ErrorAction SilentlyContinue)) { exit 1 }'
        $LASTEXITCODE -eq 0
    }
    function Testar-LoginGitHub {
        # No Windows PowerShell 5.1 o aviso de login ausente tambem chega pelo stderr.
        $ErrorActionPreference = 'Continue'
        & $gh auth status --hostname github.com *> $null
        $LASTEXITCODE -eq 0
    }

    $psPadrao = "$env:ProgramFiles\PowerShell\7\pwsh.exe"
    $ghPadrao = "$env:ProgramFiles\GitHub CLI\gh.exe"
    $ps7 = Localizar-Executavel 'pwsh.exe' $psPadrao
    if (-not (Testar-PowerShell7 $ps7)) {
        Instalar-Dependencia 'Microsoft.PowerShell'
        $ps7 = Localizar-Executavel 'pwsh.exe' $psPadrao
        if (-not (Testar-PowerShell7 $ps7)) { throw 'Reabra o terminal e confira o PowerShell 7.4+ com PSResourceGet.' }
    }
    $gh = Localizar-Executavel 'gh.exe' $ghPadrao
    if (-not $gh) {
        Instalar-Dependencia 'GitHub.cli'
        $gh = Localizar-Executavel 'gh.exe' $ghPadrao
        if (-not $gh) { throw 'Reabra o terminal para reconhecer o GitHub CLI.' }
    }
    $envAnterior = $env:PATH
    try {
        $env:PATH = "$(Split-Path $gh);$envAnterior"
        if (-not (Testar-LoginGitHub)) {
            if ($SomenteVerificar) { throw 'Autentique o GitHub CLI.' }
            Write-Host 'Entre no GitHub com a conta autorizada pela Tecnoporto.'
            & $gh auth login --hostname github.com --web --git-protocol https
            if ($LASTEXITCODE -ne 0) { throw 'Login nao concluido.' }
        }
        $url = "repos/Marlen-s/TP-Equipe/contents/Scripts/ambiente-instalar-central.ps1?ref=$revisao"
        $conteudo = & $gh api --hostname github.com $url --jq .content
        if ($LASTEXITCODE -ne 0 -or -not $conteudo) { throw 'Verifique o acesso da conta ao repositorio privado TP-Equipe.' }
        $temp = Join-Path ([IO.Path]::GetTempPath()) ("tp365-" + [guid]::NewGuid().ToString('N') + '.ps1')
        try {
            [IO.File]::WriteAllBytes($temp,[Convert]::FromBase64String(($conteudo -join '')))
            $opcoes = @('-Revisao',$revisao,'-GitHubCli',$gh,'-PowerShell7',$ps7)
            if ($SomenteVerificar) { $opcoes += '-SomenteVerificar' }
            & $ps7 -NoProfile -STA -File $temp @opcoes
            if ($LASTEXITCODE -ne 0) { throw 'A instalacao nao foi concluida. Confira a mensagem anterior.' }
        } finally {
            if (Test-Path -LiteralPath $temp) { Remove-Item -LiteralPath $temp -Force }
        }
    } finally { $env:PATH = $envAnterior }
} @args
