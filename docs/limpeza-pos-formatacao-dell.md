# Limpeza pós-formatação — Notebooks Dell (Windows 11)

Testado em: Dell Latitude 3420, Windows 11 Pro, dez/2026.

> **No TecnoTools, tudo isto já está no menu:** opção **A** (apps de fábrica e de consumo) e opção **C** (Privacidade e IA, que também remove o app Copilot). Use os comandos abaixo só em máquinas onde o TecnoTools não for rodar.

## 1. Adware da Dell
- Depois de uma formatação limpa, **não vem nada da Dell**: sem SupportAssist, Dell Optimizer, Dell Update, Dell Command ou McAfee.
- **Não remover o Waves Audio (MaxxAudio).** Ele faz parte do driver de som, e tirar pode prejudicar o áudio.
- **Manter** Intel Arc Software e Thunderbolt Control Center (são drivers da Intel).

## 2. Apps de consumo removidos
Rodar como o usuário, sem administrador. Todos podem ser reinstalados pela Microsoft Store.

```powershell
$apps = 'Microsoft.MicrosoftSolitaireCollection','Microsoft.BingNews','Microsoft.BingWeather',
        'Microsoft.GamingApp','Microsoft.XboxGamingOverlay','Microsoft.XboxSpeechToTextOverlay',
        'Microsoft.Xbox.TCUI','Clipchamp.Clipchamp','Microsoft.WindowsFeedbackHub',
        'Microsoft.Windows.DevHome','Microsoft.Todos',
        'Microsoft.OutlookForWindows',      # Outlook novo (o clássico do Office continua)
        'Microsoft.PowerAutomateDesktop',
        'Microsoft.MicrosoftOfficeHub',     # app "Copilot" do Microsoft 365
        'aimgr'                             # Local AI Manager for Microsoft 365
foreach ($n in $apps) { Get-AppxPackage -Name $n | Remove-AppxPackage }
```

**App Copilot do Windows** (é Win32, instalado para a máquina toda, e pede administrador):
```powershell
& "C:\Program Files (x86)\Microsoft\Copilot\Application\<versão>\Installer\copilot_setup.exe" --uninstall --mscopilot --channel=stable --system-level --force-uninstall
```
O caminho exato aparece em: Registro → `HKLM\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\Microsoft Copilot`.

## 3. Desativar Copilot e IA por política
Usar o script [`scripts/desativar-ia.ps1`](../scripts/desativar-ia.ps1). Ele grava as configurações do usuário e depois pede administrador para gravar as da máquina. **Reiniciar o computador no final.** Para conferir o Edge, abrir `edge://policy`.

| Onde | O que desliga |
|---|---|
| Windows | Copilot e botão na barra de tarefas, Recall, Click to Do, assistente de IA das Configurações |
| Paint | Cocreator, preenchimento generativo, criador de imagens |
| Bloco de Notas | Recursos de IA |
| Edge | Barra lateral/Copilot, ícone do M365 Copilot, acesso do Copilot às páginas, "escrever com IA", busca no histórico por IA, modelo de IA local |

**O que não fica coberto:** o botão Copilot dentro do Word, Excel e Outlook. Desativar pelo Centro de administração do M365 → Configurações → Copilot (vale para o tenant inteiro).

**Observação:** os comandos do item 2 removem os apps só do usuário logado. Se outro usuário entrar pela primeira vez, o Windows pode reinstalar esses apps. A opção A do TecnoTools não tem esse problema: remove para todos os usuários e também tira o app da imagem do Windows.

Como rodar (como o usuário, **sem** abrir o PowerShell como administrador) e aprovar a janela de administrador (UAC):

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\desativar-ia.ps1
```

O resultado de cada chave fica em `scripts\desativar-ia.log` (`OK` ou `FAIL`).
