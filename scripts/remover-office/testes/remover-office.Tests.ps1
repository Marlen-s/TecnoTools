# Testes das funções puras do remover-office.ps1 (não mexem na máquina).
# Rodar no Windows PowerShell 5.1 (Pester 3.4, que já vem no Windows):
#   powershell -NoProfile -Command "Invoke-Pester -Script .\testes\remover-office.Tests.ps1"

$env:OFFICE_REMOVER_SO_FUNCOES = '1'
. (Join-Path $PSScriptRoot '..\remover-office.ps1')
Remove-Item Env:\OFFICE_REMOVER_SO_FUNCOES

Describe 'ConvertTo-CodigoCompactado / ConvertFrom-CodigoCompactado' {
    It 'converte o componente Extensibility do Click-to-Run 2016+ (64 bits)' {
        ConvertTo-CodigoCompactado '{90160000-008C-0000-1000-0000000FF1CE}' | Should Be '00006109C80000000100000000F01FEC'
    }
    It 'todo código do Office termina em F01FEC no formato compactado' {
        ConvertTo-CodigoCompactado '{90160000-000F-0000-0000-0000000FF1CE}' | Should Match 'F01FEC$'
        ConvertTo-CodigoCompactado '{90150000-0011-0416-0000-0000000FF1CE}' | Should Match 'F01FEC$'
    }
    It 'ida e volta devolve o mesmo código' {
        foreach ($c in '{90160000-008C-0000-1000-0000000FF1CE}', '{90160000-00D1-0409-1000-0000000FF1CE}',
                       '{9AC08E99-230B-47E8-9721-4577B7F124EA}', '{6C1ADE97-24E1-4AE4-AEDD-86D3A209CE60}') {
            ConvertFrom-CodigoCompactado (ConvertTo-CodigoCompactado $c) | Should Be $c
        }
    }
    It 'aceita minúsculas e sem chaves' {
        ConvertTo-CodigoCompactado '90160000-008c-0000-1000-0000000ff1ce' | Should Be '00006109C80000000100000000F01FEC'
    }
    It 'recusa texto que não é código' {
        ConvertTo-CodigoCompactado 'Office16.PROPLUS' | Should BeNullOrEmpty
        ConvertFrom-CodigoCompactado 'ABC' | Should BeNullOrEmpty
        ConvertTo-CodigoCompactado '' | Should BeNullOrEmpty
    }
}

Describe 'Get-InfoCodigoOffice' {
    It 'reconhece o Mondo 2016 de 32 bits' {
        $i = Get-InfoCodigoOffice '{90160000-000F-0000-0000-0000000FF1CE}'
        $i.Versao | Should Be 16
        $i.SkuNome | Should Be 'Mondo'
        $i.Bits | Should Be '32'
        $i.Protegido | Should Be $false
    }
    It 'reconhece o Professional Plus de 64 bits' {
        $i = Get-InfoCodigoOffice '{90160000-0011-0000-1000-0000000FF1CE}'
        $i.SkuNome | Should Be 'Professional Plus'
        $i.Bits | Should Be '64'
    }
    It 'marca os componentes ocultos do Click-to-Run' {
        foreach ($sku in '007E', '008C', '008F', '00DD') {
            (Get-InfoCodigoOffice "{90160000-$sku-0000-1000-0000000FF1CE}").ComponenteC2R | Should Be $true
        }
        (Get-InfoCodigoOffice '{90160000-0011-0000-1000-0000000FF1CE}').ComponenteC2R | Should Be $false
    }
    It 'protege o Access Database Engine e o Access Runtime pelo código' {
        (Get-InfoCodigoOffice '{90160000-00D1-0409-1000-0000000FF1CE}').Protegido | Should Be $true
        (Get-InfoCodigoOffice '{90160000-001C-0416-0000-0000000FF1CE}').Protegido | Should Be $true
    }
    It 'protege pelo nome quando o código é desconhecido' {
        (Get-InfoCodigoOffice '{90160000-0ABC-0409-1000-0000000FF1CE}' 'Microsoft Access database engine 2016 (English)').Protegido | Should Be $true
        (Get-InfoCodigoOffice '{90140000-0ABC-0416-0000-0000000FF1CE}' 'Mecanismo de Banco de Dados do Access 2010').Protegido | Should Be $true
    }
    It 'reconhece 2007, 2010 e 2013' {
        (Get-InfoCodigoOffice '{90120000-0030-0000-0000-0000000FF1CE}').VersaoNome | Should Be '2007'
        (Get-InfoCodigoOffice '{90140000-0011-0000-0000-0000000FF1CE}').VersaoNome | Should Be '2010'
        (Get-InfoCodigoOffice '{90150000-0011-0000-1000-0000000FF1CE}').VersaoNome | Should Be '2013'
    }
    It 'ignora o que não é Office 2007+' {
        Get-InfoCodigoOffice '{90110416-6000-11D3-8CFE-0150048383C9}' | Should BeNullOrEmpty   # Office 2003
        Get-InfoCodigoOffice '{6C1ADE97-24E1-4AE4-AEDD-86D3A209CE60}' | Should BeNullOrEmpty
        Get-InfoCodigoOffice '{90110000-0011-0000-0000-0000000FF1CE}' | Should BeNullOrEmpty   # versão 11
    }
}

Describe 'Get-MotivoOrfao' {
    It 'P01: componente do Click-to-Run sem o Click-to-Run instalado' {
        (Get-MotivoOrfao -EmProducts $true -EmUserData $true -PacoteExiste $true -EmUninstall $true -ComponenteC2R $true -C2RInstalado $false).Codigo | Should Be 'P01'
    }
    It 'componente do Click-to-Run com o Click-to-Run instalado está OK' {
        Get-MotivoOrfao -EmProducts $true -EmUserData $true -PacoteExiste $true -EmUninstall $true -ComponenteC2R $true -C2RInstalado $true | Should BeNullOrEmpty
    }
    It 'P03: registro pela metade' {
        (Get-MotivoOrfao -EmProducts $true -EmUserData $false -PacoteExiste $null -EmUninstall $false -ComponenteC2R $false -C2RInstalado $false).Codigo | Should Be 'P03'
        (Get-MotivoOrfao -EmProducts $false -EmUserData $true -PacoteExiste $true -EmUninstall $true -ComponenteC2R $false -C2RInstalado $false).Codigo | Should Be 'P03'
    }
    It 'P03: .msi em cache apagado' {
        $m = Get-MotivoOrfao -EmProducts $true -EmUserData $true -PacoteExiste $false -EmUninstall $true -ComponenteC2R $false -C2RInstalado $false
        $m.Codigo | Should Be 'P03'
        $m.Texto | Should Match 'cache'
    }
    It 'P03 de cache apagado é só aviso (pode ser Office funcionando); registro pela metade não' {
        (Get-MotivoOrfao -EmProducts $true -EmUserData $true -PacoteExiste $false -EmUninstall $true -ComponenteC2R $false -C2RInstalado $true).SoAviso | Should Be $true
        (Get-MotivoOrfao -EmProducts $true -EmUserData $false -PacoteExiste $null -EmUninstall $false -ComponenteC2R $false -C2RInstalado $false).SoAviso | Should BeNullOrEmpty
    }
    It 'P04: só em Aplicativos' {
        (Get-MotivoOrfao -EmProducts $false -EmUserData $false -PacoteExiste $null -EmUninstall $true -ComponenteC2R $false -C2RInstalado $false).Codigo | Should Be 'P04'
    }
    It 'produto MSI íntegro está OK' {
        Get-MotivoOrfao -EmProducts $true -EmUserData $true -PacoteExiste $true -EmUninstall $true -ComponenteC2R $false -C2RInstalado $true | Should BeNullOrEmpty
    }
}

Describe 'Test-PodeRemoverProdutoInstaller (proteção do Access/ACE)' {
    $ace    = Get-InfoCodigoOffice '{90160000-00D1-0409-1000-0000000FF1CE}'
    $mui    = Get-InfoCodigoOffice '{90160000-0ABC-0409-1000-0000000FF1CE}'   # filho oculto desconhecido
    $proplus= Get-InfoCodigoOffice '{90160000-0011-0000-1000-0000000FF1CE}'
    $mui14  = Get-InfoCodigoOffice '{90140000-0ABC-0409-0000-0000000FF1CE}'
    It 'nunca remove o protegido' {
        Test-PodeRemoverProdutoInstaller $ace @(16) | Should Be $false
    }
    It 'na versão do protegido, poupa o que não conhece e remove o Office conhecido' {
        Test-PodeRemoverProdutoInstaller $mui @(16) | Should Be $false
        Test-PodeRemoverProdutoInstaller $proplus @(16) | Should Be $true
    }
    It 'em outra versão, ou sem protegido, remove tudo' {
        Test-PodeRemoverProdutoInstaller $mui14 @(16) | Should Be $true
        Test-PodeRemoverProdutoInstaller $mui @() | Should Be $true
    }
}

Describe 'Get-MotivoReinicio (só pede para reiniciar quando faz diferença)' {
    # Fila real de um notebook logo depois de o Office se atualizar
    $comum = '*1\??\C:\Program Files\Common Files\microsoft shared\ClickToRun\Updates\16.0.20625.20262', '*1\??\C:\Program Files\Common Files\microsoft shared\ClickToRun\Updates',
             '*2\??\C:\WINDOWS\fonts\OFFSYM.TTF', '*1\??\C:\Windows\System32\spool\V4Dirs\4AE9F0BB\94766af2.BUD', '*1\??\C:\Windows\SystemTemp\984f5ed3.tmp', ''
    It 'fontes, temporários e drivers na fila não pedem reinício' {
        Get-MotivoReinicio $comum $false $false | Should BeNullOrEmpty
        Get-MotivoReinicio $null $false $false | Should BeNullOrEmpty
    }
    It 'arquivo do Office na fila pede (o Windows apagaria o do Office novo)' {
        foreach ($a in 'C:\Program Files\Microsoft Office\root\Office16\msoshext.dll', 'C:\Program Files (x86)\Microsoft Office\Office16\GROOVEEX.DLL', 'C:\Program Files\Microsoft Office 15\root\x.dll',
                       'C:\Program Files\Common Files\Microsoft Shared\ClickToRun\OfficeClickToRun.exe', 'C:\Program Files\Common Files\microsoft shared\OFFICE16\MSO.DLL') {
            @(Get-MotivoReinicio ($comum + "\??\$a") $false $false).Count | Should Be 1
        }
    }
    It 'atualização do Windows e serviço preso também pedem' {
        @(Get-MotivoReinicio $null $true $true).Count | Should Be 2
    }
}

Describe 'Get-ExeDoDesinstalador / Get-CodigoMsiDoComando' {
    It 'lê o executável entre aspas' {
        Get-ExeDoDesinstalador '"C:\Program Files\Common Files\Microsoft Shared\ClickToRun\OfficeClickToRun.exe" scenario=install productstoremove=ProPlus2019Retail.16_pt-br_x-none' |
            Should Be 'C:\Program Files\Common Files\Microsoft Shared\ClickToRun\OfficeClickToRun.exe'
    }
    It 'lê o executável sem aspas, mesmo com espaço no caminho' {
        Get-ExeDoDesinstalador 'C:\Program Files\Common Files\Microsoft Shared\OFFICE16\Office Setup Controller\setup.exe /uninstall PROPLUS' |
            Should Be 'C:\Program Files\Common Files\Microsoft Shared\OFFICE16\Office Setup Controller\setup.exe'
    }
    It 'expande variáveis de ambiente' {
        Get-ExeDoDesinstalador '%SystemRoot%\x.exe /q' | Should Be "$env:SystemRoot\x.exe"
    }
    It 'acha o código do produto em comandos do MsiExec' {
        Get-CodigoMsiDoComando 'MsiExec.exe /X{90160000-008C-0000-1000-0000000FF1CE}' | Should Be '{90160000-008C-0000-1000-0000000FF1CE}'
        Get-CodigoMsiDoComando '"C:\Windows\system32\msiexec.exe" /i {90160000-0011-0000-0000-0000000ff1ce}' | Should Be '{90160000-0011-0000-0000-0000000FF1CE}'
    }
    It 'não confunde outros desinstaladores com MsiExec' {
        Get-CodigoMsiDoComando '"C:\Program Files\App\uninstall.exe" /S' | Should BeNullOrEmpty
    }
}

Describe 'ConvertTo-CaminhoReg' {
    It 'converte os formatos do PowerShell para o reg.exe' {
        ConvertTo-CaminhoReg 'HKLM:\SOFTWARE\Microsoft\Office' | Should Be 'HKLM\SOFTWARE\Microsoft\Office'
        ConvertTo-CaminhoReg 'Registry::HKEY_USERS\OFFCLEAN_1\Software' | Should Be 'HKU\OFFCLEAN_1\Software'
        ConvertTo-CaminhoReg 'Microsoft.PowerShell.Core\Registry::HKEY_LOCAL_MACHINE\SOFTWARE\Classes\Installer\Products\00006109C80000000100000000F01FEC' |
            Should Be 'HKLM\SOFTWARE\Classes\Installer\Products\00006109C80000000100000000F01FEC'
    }
    It 'recusa caminho que não é do registro' {
        ConvertTo-CaminhoReg 'C:\Program Files\Microsoft Office' | Should BeNullOrEmpty
    }
}

Describe 'Format-ValorReg (backup .reg)' {
    It 'texto com barra e aspas' {
        Format-ValorReg 'Caminho' 'C:\Pasta\"x"' 'String' | Should Be '"Caminho"="C:\\Pasta\\\"x\""'
    }
    It 'valor padrão vira @' {
        Format-ValorReg '' 'abc' 'String' | Should Be '@="abc"'
    }
    It 'DWORD negativo vira hexadecimal sem sinal' {
        Format-ValorReg 'n' -1 'DWord' | Should Be '"n"=dword:ffffffff'
        Format-ValorReg 'n' 1 'DWord' | Should Be '"n"=dword:00000001'
    }
    It 'texto expansível e várias linhas em UTF-16' {
        Format-ValorReg 'e' 'A' 'ExpandString' | Should Be '"e"=hex(2):41,00,00,00'
        Format-ValorReg 'm' @('A', 'B') 'MultiString' | Should Be '"m"=hex(7):41,00,00,00,42,00,00,00,00,00'
    }
    It 'binário' {
        Format-ValorReg 'b' ([byte[]](1, 255)) 'Binary' | Should Be '"b"=hex:01,ff'
    }
}

Describe 'Teams e OneDrive (opcionais)' {
    It 'reconhece o instalador de máquina, o suplemento e o Teams clássico' {
        Get-ClasseAppExtra 'Teams Machine-Wide Installer' | Should Be 'TeamsMaquina'
        Get-ClasseAppExtra 'Microsoft Teams Meeting Add-in for Microsoft Office' | Should Be 'TeamsSuplemento'
        Get-ClasseAppExtra 'Microsoft Teams' | Should Be 'TeamsClassico'
        Get-ClasseAppExtra 'Microsoft Teams classic' | Should Be 'TeamsClassico'
    }
    It 'reconhece o OneDrive' {
        Get-ClasseAppExtra 'Microsoft OneDrive' | Should Be 'OneDrive'
    }
    It 'não confunde com o Office nem com outros programas' {
        Get-ClasseAppExtra 'Microsoft 365 Apps for business - pt-br' | Should BeNullOrEmpty
        Get-ClasseAppExtra 'Microsoft OneDrive for Business 2013' | Should BeNullOrEmpty
        Get-ClasseAppExtra 'Microsoft Teams Rooms Pro' | Should BeNullOrEmpty
        Get-ClasseAppExtra '' | Should BeNullOrEmpty
    }
    It 'por padrão o menu não passa nada (Office sai, Teams e OneDrive ficam)' {
        $a = Get-ArgsRemocao $true $false $false
        $a.Count | Should Be 0
    }
    It 'passa só o que foi marcado' {
        (Get-ArgsRemocao $true $true $false) -join ' ' | Should Be '-RemoverTeams'
        (Get-ArgsRemocao $true $false $true) -join ' ' | Should Be '-RemoverOneDrive'
        (Get-ArgsRemocao $true $true $true) -join ' ' | Should Be '-RemoverTeams -RemoverOneDrive'
    }
    It 'Office desmarcado: remove só o Teams e/ou o OneDrive' {
        (Get-ArgsRemocao $false $true $false) -join ' ' | Should Be '-ManterOffice -RemoverTeams'
        (Get-ArgsRemocao $false $false $true) -join ' ' | Should Be '-ManterOffice -RemoverOneDrive'
    }
    It 'chave do registro só com subchaves vazias não conta como sobra' {
        $k = 'HKCU:\Software\TesteRemoverOffice'
        try {
            New-Item "$k\WEF\TrustedCatalogs" -Force | Out-Null
            Test-ChaveComValores $k | Should Be $false
            New-ItemProperty "$k\WEF" -Name x -Value 1 | Out-Null
            Test-ChaveComValores $k | Should Be $true
            Test-ChaveComValores "$k\NaoExiste" | Should Be $false
        } finally { Remove-Item $k -Recurse -Force -ErrorAction SilentlyContinue }
    }
    It 'um valor gravado errado por um instalador não derruba a lista de programas (Get-ItemProperty aborta no 5.1)' {
        if (-not ('TTOffTeste.Reg' -as [type])) {
            Add-Type -Namespace TTOffTeste -Name Reg -MemberDefinition '[DllImport("advapi32.dll", CharSet=CharSet.Unicode)] public static extern int RegSetValueEx(Microsoft.Win32.SafeHandles.SafeRegistryHandle h, string nome, int res, int tipo, byte[] dado, int tam);'
        }
        $hkcu = [Microsoft.Win32.Registry]::CurrentUser
        try {
            foreach ($n in 'A', 'B', 'C') {
                $c = $hkcu.CreateSubKey("Software\TecnoTools-Teste-Office\$n"); $c.SetValue('DisplayName', "App $n")
                if ($n -eq 'B') { [TTOffTeste.Reg]::RegSetValueEx($c.Handle, 'NoModify', 0, 4, [byte[]](1, 0, 0, 0, 0, 0, 0, 0), 8) | Should Be 0 }   # REG_DWORD de 8 bytes
                $c.Close()
            }
            $r = @(Get-ProgramasRegistro 'HKCU:\Software\TecnoTools-Teste-Office')
            ($r | ForEach-Object { "$($_.PSChildName)=$($_.DisplayName)" }) -join ' ' | Should Be 'A=App A B=App B C=App C'
        } finally { $hkcu.DeleteSubKeyTree('Software\TecnoTools-Teste-Office', $false) }
    }
    It 'linha do menu mostra MANTER ou REMOVER' {
        Format-LinhaMarcacao 'T' 'Teams' $false | Should Be '[T] Teams ......... MANTER'
        Format-LinhaMarcacao 'O' 'OneDrive' $true | Should Be '[O] OneDrive ...... REMOVER'
    }
    It 'detecta Área de Trabalho/Documentos dentro do OneDrive' {
        Test-PastaNoOneDrive 'C:\Users\ana\OneDrive - Empresa\Desktop' | Should Be $true
        Test-PastaNoOneDrive '%USERPROFILE%\OneDrive\Documents' | Should Be $true
        Test-PastaNoOneDrive 'C:\Users\ana\Desktop' | Should Be $false
        Test-PastaNoOneDrive 'C:\Users\ana\OneDriveBackup\Documents' | Should Be $false
        Test-PastaNoOneDrive '' | Should Be $false
    }
}
