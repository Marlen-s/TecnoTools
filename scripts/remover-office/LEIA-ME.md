# Remover o Office por completo

Tira da máquina qualquer versão do Office, junto com as sobras de registro, pastas, Windows Installer, licenças, tarefas agendadas e restos de ativação não oficial. Serve para:

- trocar um Office antigo (2016, 2019, 2021, "Mondo", de fábrica, da Store) pelo Microsoft 365;
- quando o instalador diz que **já existe outro Office**, mas nada aparece em Aplicativos para desinstalar;
- licença antiga presa ("Professional Plus" continua aparecendo depois de instalar o 365).

> **Beta:** passou em 44 testes automáticos e numa remoção real do Microsoft 365 (Click-to-Run), com o Office reinstalado e ativado depois. No Windows Sandbox, removeu sem sobras o LTSC 2021 (com Visio e Project), o LTSC 2024, o 2019 e o 2016 varejo. Ainda falta testar o Office MSI (2016/Mondo) e o Office da Store. Comece sempre pelo **[1] Verificar**.

Não baixa nada da internet: usa o desinstalador que o próprio Office deixou na máquina. **Nunca** remove o Access Database Engine nem o Access Runtime, porque sistemas (ERP, relatórios) usam. Teams e OneDrive ficam, a não ser que sejam marcados.

## Como abrir

**Pelo TecnoTools (recomendado):** PowerShell como administrador, `irm https://tecnotools.temlugar.dev | iex`, opção **O**. O TecnoTools baixa este script do GitHub e abre o menu dele. Log e backup ficam em `C:\ProgramData\TecnoTools\office` (só administradores gravam).

**Sem internet ou sem o TecnoTools:** copie para **a mesma pasta** da máquina (por exemplo, `C:\Temp\RemoverOffice`) os arquivos `0-Abrir.bat`, `1-Verificar.bat`, `2-Remover.bat` e `remover-office.ps1`. Dois cliques no `0-Abrir.bat`; ele pede administrador sozinho. Se aparecer **"O Windows protegeu o computador"**: **Mais informações > Executar assim mesmo**. Nesse caso, log e backup ficam em `C:\Temp`.

| Arquivo | Para que serve |
|---|---|
| `0-Abrir.bat` | Abre o menu com todas as opções |
| `1-Verificar.bat` | Atalho para a opção 1: mostra o Office instalado e o que sobrou. **Não apaga nada** |
| `2-Remover.bat` | Atalho para a opção 2: remove o Office. Antes de apagar, faz backup e pede para digitar **SIM** |
| `remover-office.ps1` | O script que faz o trabalho. Os `.bat` só chamam ele |

A pasta `testes` não vai para a máquina do cliente.

## O menu

```
             [1] Verificar (nao muda nada)
             [2] Remover o Office por completo
                 (ou so o Teams / OneDrive: escolha o que sai)
             [3] Limpar so registros orfaos
                 (instalador diz que ja tem Office, mas nao tem)
             __________________________________________________

             [4] Abrir a pasta do ultimo log
             [5] Reiniciar o computador
             [0] Sair
```

Aperte só o número (sem Enter). Ao terminar cada opção, ele volta para o menu. O **0** volta para o TecnoTools.

### Teams e OneDrive

Na opção **2** aparece antes uma tela para marcar o que sai:

```
             [X] Office ........ REMOVER
             [T] Teams ......... MANTER
             [O] OneDrive ...... MANTER

             [C] Ver o plano (nada sai antes de digitar SIM)
             [0] Voltar ao menu
```

- Por padrão, **o Office sai** e o **Teams e o OneDrive ficam** instalados e funcionando.
- Desmarque o Office (**X**) para tirar **só o Teams e/ou o OneDrive**, quando o problema é só neles: o Office não é tocado.
- Aperte **X**, **T** ou **O** para trocar entre MANTER e REMOVER. Depois, **C** mostra o plano; nada sai antes de digitar `SIM`.
- O que for marcado sai **por completo e de todos os usuários** da máquina. O Teams sai de um jeito que ele **não volta sozinho** no próximo logon.
- Os **arquivos** do OneDrive nunca são apagados: continuam na pasta OneDrive de cada usuário e na nuvem. Os que estavam "somente online" (ícone de nuvem) deixam de abrir no PC até instalar o OneDrive de novo. Se a Área de Trabalho ou os Documentos estão dentro do OneDrive, o script avisa (`[P34]`) antes de pedir o SIM.

Só remova se o cliente pediu.

## Passo a passo

### 1. Antes de começar

- Confirme que o usuário tem licença do Microsoft 365 **com aplicativos** e que o cliente autorizou a troca.
- Peça para **salvar e fechar** Word, Excel, Outlook e Teams (o script fecha o que ficar aberto).
- A máquina precisa estar **com internet**: sem ela, a desinstalação do Office moderno pode falhar (P20).
- Se o usuário tem arquivo de e-mail antigo (PST), o script avisa onde está. Copie antes de digitar SIM.

### 2. Verificar (não muda nada)

Menu > **1**. Leia o resultado: a tabela [O que significa o resultado](#o-que-significa-o-resultado) explica as mensagens.

### 3. Remover

1. Menu > **2**.
2. Marque o Teams (**T**) ou o OneDrive (**O**) **só se o cliente pediu**. Aperte **C**.
3. Espere aparecer **"Digite SIM para continuar"**, digite `SIM` e aperte **Enter**.
4. Espere terminar: de 5 a 15 minutos (Office de fábrica em vários idiomas passa de 20). **Não feche a janela**, mesmo que pareça parada em "Aguardando conclusão".
5. Leia a última linha. **"Nao precisa reiniciar"**: pode seguir. **"Reinicie antes de instalar o Office novo"**: ela diz o motivo; use Menu > **5** e depois `S`.

### 4. Conferir

1. Abra de novo (depois do reinício, se ele foi pedido) e aperte **1**.
2. O esperado é **"RESULTADO: nenhuma sobra do Office encontrada."**
3. Se ainda sobrar algo (geralmente arquivo que estava em uso), aperte **2** mais uma vez e reinicie.

### 5. Instalar o Office oficial

microsoft365.com > **Instalar aplicativos**, logado como o usuário. Depois, abrir o Excel, entrar com o e-mail da empresa e conferir em **Arquivo > Conta**: deve aparecer "Produto de assinatura · Microsoft 365".

Se houver política de canal, Access Database Engine de 32 bits ou for preciso escolher o canal, use o ODT (`setup.exe /configure config.xml`):

```xml
<Configuration>
  <Add OfficeClientEdition="64" Channel="MonthlyEnterprise">
    <Product ID="O365BusinessRetail">
      <Language ID="pt-br" />
    </Product>
  </Add>
  <Display Level="Full" AcceptEULA="TRUE" />
</Configuration>
```

`O365BusinessRetail` para planos Business. `O365ProPlusRetail` para Enterprise/Apps for enterprise. `OfficeClientEdition` igual aos bits do Access Database Engine, se ele existir.

Conferir a licença com o **vNextDiag** (o `ospp.vbs` não enxerga as licenças novas):

```powershell
& "$env:ProgramFiles\Microsoft Office\Office16\vnextdiag.ps1" -action list
```

Esperado: uma licença `EWW_...` com o e-mail da empresa. `CWW_...` é licença doméstica e não serve em máquina da empresa. Para tirar uma licença errada: `-action remove -LicenseId <id>`.

### Só o instalador reclamando ("outro produto do Office já instalado")

Quando o Office atual funciona (ou não tem Office nenhum), mas o instalador diz que já existe outro: menu > **3**, digite `SIM` e tente instalar de novo. Essa opção **não desinstala** o Office que funciona: só limpa registros que ficaram para trás.

## O que significa o resultado

| Mensagem | O que quer dizer |
|---|---|
| `Instalado : [C2R] ...` | Office moderno (2016 em diante ou Microsoft 365) |
| `Instalado : [MSI] ...` | Office antigo (2007 a 2016, instalado por CD/ISO) |
| `Encontrado sppc.dll dentro da pasta do Office` | O Office foi ativado de forma **não oficial**. Mais um motivo para remover tudo |
| `Tarefas de ativacao NAO oficial` | Idem: sobra de programa de ativação não oficial |
| `ATENCAO: componentes que sistemas ... usam` | A máquina tem um componente que sistemas (ERP, relatórios) usam para ler Excel/Access. Se o sistema reclamar depois, reinstale esse componente |
| `Windows ... OEM_DM channel` | Windows original, com licença de fábrica |
| `ATENCAO: o Windows aponta para o servidor KMS` | O **Windows** também pode estar ativado de forma não oficial. Avise o responsável |
| `[P01]`, `[P02]`... | Problema conhecido: ver [Problemas comuns](#problemas-comuns) |
| `[ORFAO]` | Registro que sobrou de um Office que não existe mais. A opção 2 ou 3 limpa |
| `[PROTEGIDO]` | Componente que sistemas usam (Access). **Nunca** é removido |
| `Teams : ... -> fica` / `OneDrive : ... -> fica` | Encontrado e **não** marcado: continua instalado |
| `... -> sera REMOVIDO` | Foi marcado na tela do Teams/OneDrive |
| `[EXISTE]` (na verificação) | Ainda está na máquina |
| `[REMOVIDO]` | Foi apagado |
| `[FALHA]` | Não deu para apagar (normalmente arquivo em uso). Reinicie e rode a remoção de novo |

## Onde ficam o backup e o registro do que foi feito

Pasta `Backup-Office-<data>-<hora>` (remoção), `Orfaos-Office-<data>-<hora>` (limpeza de órfãos) ou `Verificacao-Office-<data>-<hora>` (verificação), dentro de `C:\ProgramData\TecnoTools\office` (pelo TecnoTools) ou `C:\Temp` (pelos `.bat`). A opção **4** do menu abre a mais recente.

- `log.txt`: tudo o que apareceu na tela. Anexe ou cole no chamado.
- Pasta com o nome de cada usuário: as **assinaturas do Outlook** (`Signatures`, e `Signatures-Store` se era o Office da Store) e o backup das configurações do Office.
- `HKLM_Office.reg` e `HKLM_Office_32bits.reg`: as chaves do Office da máquina, de 64 e de 32 bits.
- `Registro`: cópia (`.reg`) de cada chave do registro apagada.
- `PSTs_encontrados.csv`: lista de arquivos de e-mail antigos (só a lista, não a cópia).

Para devolver as assinaturas, copie a pasta `Signatures` do backup para `C:\Users\<usuário>\AppData\Roaming\Microsoft\` depois de instalar o Office novo.

**Desfazer:** a remoção não tem "voltar"; se precisar do Office antes de resolver a licença, instale o Microsoft 365. Só importe um `.reg` do backup se for muito necessário, porque ele traz de volta as configurações antigas. Os `.reg` de usuários que não estavam logados apontam para `HKU\OFFCLEAN_n`: o arquivo `perfis-carregados.txt` diz de quem é cada um, e é preciso carregar o `NTUSER.DAT` com esse nome (`reg load`) antes do `reg import`.

## Problemas comuns

| Código / sintoma | Causa provável | O que fazer |
|---|---|---|
| **P01** · Instalador diz "outro produto do Office instalado", nada em Aplicativos | Pedaço escondido do Office moderno (componente do Click-to-Run) ficou registrado sem o Office | Menu > **[3] Limpar só registros órfãos** |
| **P02** · "Click-to-Run e MSI na mesma máquina não é suportado" | Office 2016 antigo (CD/ISO, inclusive "Mondo") junto com o Office moderno | Remover tudo (opção 2) e instalar só o Microsoft 365 |
| **P03** · Desinstalação do Office antigo falha | Registro pela metade ou o instalador guardado em `C:\Windows\Installer` foi apagado | O script limpa o registro (opção 2 ou 3) |
| **P04** · Office aparece em Aplicativos, mas "Desinstalar" dá erro ou não faz nada | O desinstalador não existe mais | O script apaga a entrada (com backup) |
| **P05** · "Não é possível instalar a versão de 64 bits porque foram encontrados programas de 32 bits" | Office/Visio/Project/Access de bits diferentes | Remover tudo. Se for o Access Database Engine, instalar o Office nos mesmos bits dele |
| **P06/P07** · Erro 30094, 30015, 30088 ou 30180 na instalação | Sobra do Click-to-Run ou cache de instalação estragado | Opção 2 ou 3, reiniciar e instalar de novo |
| **P08** · "Outra instalação está em andamento" (0-1018, 17003-2031) | Instalação/atualização rodando, ou reinício pendente que atrapalha o Office (arquivo do Office preso ou atualização do Windows). Fontes, temporários e drivers na fila não contam | Reiniciar e tentar de novo |
| **P09** · Erro 1402/1406 (não consegue abrir/gravar chave do registro) | Permissão errada no registro ou antivírus bloqueando | Corrigir a permissão da chave citada no erro (Administradores e SYSTEM com Controle Total). Fora do script |
| **P10** · Instalação para no meio | Pouco espaço em disco | Liberar ao menos 5 GB |
| **P11** · Depois de instalar, continua aparecendo "Professional Plus 2016/2019" ou "Mondo" | Chave ou licença de volume antiga presa no licenciamento do Windows | Remover tudo (opção 2), reiniciar, instalar. A opção 2 tira as chaves **e** as licenças do Office (tirar só a chave deixa a licença lá) |
| **P12** · "Produto não licenciado" ou pede conta errada depois de instalar | Licença/identidade antiga do Office presa no perfil do usuário | A opção 2 limpa em todos os perfis. Se continuar, em **Arquivo > Conta** sair e entrar com a conta certa |
| **P13** · Office pede "licença por dispositivo" ou "computador compartilhado" | Configuração de ativação esquecida | A opção 2 limpa. Se vier de política (GPO/Intune), ajustar na origem |
| **P14** · Aviso de KMS, Ohook ou "gancho de ativação" | Ativação não oficial | Remover tudo (opção 2). Se o **Windows** também usa, avisar o responsável |
| **P15** · Office "Home"/"de fábrica" ou da Microsoft Store | Office que veio no computador novo | Remover tudo (opção 2); o script remove também o pacote da Store que voltaria para usuário novo |
| **P17** · Sistema (ERP, relatórios) parou de ler Excel/Access | Componente "Access Database Engine" afetado | Reinstalar (ou reparar) o componente nos mesmos bits que o sistema usa |
| **P17** · Sumiu o botão "Reunião do Teams" no Outlook | Suplemento do Teams afetado pela troca do Office | Abrir o Teams novo uma vez e reiniciar o Outlook. Se não voltar, reinstalar o Teams |
| **P18** · Remoção trava ou dá "feche os programas do Office" (0x0000426E) | Teams ou Outlook novo abertos | O script fecha sozinho. Se insistir, fechar o Teams na bandeja e rodar de novo |
| **P19** · Antivírus acusa `HackTool:Win32/AutoKMS` / KMSpico depois da remoção | Programa de ativação não oficial deixou tarefa, serviço, exceção no Defender ou regra de firewall | O script só lista. Revisar com o responsável |
| **P20** · Desinstalação falha com 30088-44 (1610) | Sem internet (o Click-to-Run baixa partes para remover) | Ligar a internet e rodar de novo |
| **P21** · Erro 30016-4 ao desinstalar | Pasta TEMP em outra unidade (ex.: D:) | O script corrige sozinho na remoção |
| **P24** · "Produtos do Office incompatíveis" ou 30088-1021 ao instalar o Microsoft 365 | Visio, Project, Publisher, OneNote 2013 ou "OneDrive for Business" (Groove) antigos, instalados por CD/ISO | Saem junto na opção 2. Se o cliente tem licença própria de Visio/Project, reinstalar depois na versão moderna (Click-to-Run), nos mesmos bits |
| **P25** · Continua pedindo ativação depois de remover tudo e instalar o oficial | Licença de outro produto que ninguém via (teste do Project, Office de fábrica) | A opção 2 remove todas as chaves e licenças do Office. Se continuar, conferir com o `vnextdiag` (passo 5) |
| **P26** · Tela de abertura ou o ícone "Email" do Painel de Controle mostram a versão antiga | Imagem guardada, não é a licença | Atualizar o Office e reiniciar. Só agir se **Arquivo > Conta** mostrar o produto errado (P11/P25) |
| **P28** · Teams clássico volta sozinho depois de removido | Instalador de máquina do Teams (Machine-Wide Installer) recria o Teams em cada logon | Opção 2 com **[T] Teams** marcado: tira o instalador de máquina e o Teams de **todos** os perfis |
| **P29** · Fica muito tempo em "Aguardando conclusão" | Desinstalação ainda rodando. Office de fábrica com vários idiomas passa fácil de 20 min | Esperar. O script espera até 40 min e depois força a limpeza sozinho |
| **P30** · Depois de instalar, os ícones ficam brancos e os apps não abrem | Instalação incompleta, comum depois de trocar 32 → 64 bits | Configurações > Aplicativos > Microsoft 365 > Modificar > **Reparo Online**. Confirmar que reiniciou entre a remoção e a instalação |
| **P31** · Outlook não abre ou não cria perfil novo, preso ao arquivo antigo (`.ost`) | Perfil do Outlook da instalação anterior, com o Teams segurando o arquivo | Fechar o Teams, mover o `.ost` antigo para outra pasta (nunca apagar) e criar o perfil antes de abrir o Outlook |
| **P32** · Windows Update/WSUS continua pedindo atualizações do Office 2016 removido | Registro do Windows Installer pela metade | Opção 3 (órfãos). Conferir com **[1] Verificar** se sobrou `[ORFAO]` |
| **P33** · Office novo trava ao abrir, mesmo reinstalado | Perfil móvel ou AppData na rede trazendo o Office antigo | O script avisa. Testar com um perfil de usuário novo |
| **P34** · Área de Trabalho/Documentos sumiram ou estão vazios depois de tirar o OneDrive | As pastas estavam dentro do OneDrive e os arquivos eram "somente online" | Os arquivos estão na nuvem (onedrive.com). Reinstalar o OneDrive e entrar com a conta. O script avisa antes de remover |
| Instalação falha com 1935 (`Vbe.Interop`) em notebook que veio com Office da Store | Sobra do Office da Store em `HKLM\SOFTWARE\Microsoft\AppModel` | Último recurso, à mão e com backup: exportar e renomear a chave. Não está no script porque a chave é do Windows |
| Office de fábrica (Home 2024) volta sozinho depois de removido | Reinstalação pelo fabricante/Windows Update (causa não confirmada) | Depois de reiniciar, rodar **[1] Verificar** de novo antes de instalar. Se voltou, remover outra vez |
| Depois de instalar, continua aparecendo "Mondo", "LTSC" ou "Office 2021" | Licença antiga guardada ou outra conta ligada ao Office | Remoção completa limpa isso. Em **Arquivo > Conta**, deixar só a conta da empresa. Conferir com o `vnextdiag` |
| Teams clássico sumiu depois da troca de bits (32 → 64) | O Office novo remove o Teams clássico | Instalar o Teams novo |
| Teams ou OneDrive sumiram sem ninguém pedir | Não foi o script: sem marcar, ele não mexe neles | Ver no `log.txt` se aparece "5e" ou "5f". Se não, reinstalar pelo site da Microsoft |
| Lync 2010 continua na máquina | Não é coberto pelo script nem pela Microsoft | Desinstalar em Aplicativos |
| ODT `<Remove All="TRUE"/>` dá 30088 "Do not have a valid installation" depois do script | Não há Office para remover | Normal: ignorar |
| O `.bat` abre e fecha na hora | Os arquivos não estão na mesma pasta | Colocar `.bat` e `.ps1` juntos |
| "O Windows protegeu o computador" | Arquivo baixado da internet | **Mais informações > Executar assim mesmo** |
| `[FALHA]` em pastas | Arquivo em uso | Reiniciar e rodar a remoção de novo |
| Erro "can't be installed on the selected update channel" | Sobrou política de canal (GPO/Intune) | Ver no relatório a política `OfficeUpdate`. Ajustar na origem ou instalar pelo ODT com o canal certo |
| Rodou como admin com outra conta e não achou o arquivo | `$env:USERPROFILE` é da conta admin | Usar o caminho completo `C:\Users\<pasta>\...` |
| O script não resolveu | Caso fora do que ele conhece | [Plano B](#plano-b-ferramenta-da-microsoft) |

## Plano B (ferramenta da Microsoft)

Se o script não resolver: **Get Help** da Microsoft (substituiu o SaRA, retirado do Windows em 03/2026), em linha de comando como administrador:

```powershell
GetHelpCmd.exe -S OfficeScrubScenario -AcceptEula -OfficeVersion All
```

Códigos de saída: `0` ok (reiniciar), `6` Office aberto, `8` várias versões (usar `-OfficeVersion 2024`, `2021`, `2019`, `2016`, `M365`...), `9` falha (usar a versão com janela), `10` sem administrador, `66` versão não encontrada, `67` versão inválida, `68` nenhum Office. Copie o comando do bloco acima: travessão (–) no lugar do hífen dá erro de argumento. Depois rode a verificação do script de novo.

Não use o OffScrub antigo: o repositório oficial foi apagado em 2026 e há relatos de que ele não remove 2021/2024.

**P27:** o Get Help pode falhar (código 1, sem log) em Office de volume instalado pelo ODT. Nesse caso, remova com o próprio ODT, usando o ID lido em `HKLM\SOFTWARE\Microsoft\Office\ClickToRun\Configuration\ProductReleaseIds` (um `<Product>` por ID), e depois rode o script de novo:

```xml
<Configuration>
  <Remove>
    <Product ID="ProPlus2021Volume" />
  </Remove>
  <Property Name="FORCEAPPSHUTDOWN" Value="TRUE" />
  <Display Level="None" AcceptEULA="TRUE" />
</Configuration>
```

`<Remove All="TRUE"/>` não remove Office 2013 nem MSI: para esses, use o script (opção 2).

## Rodar pelo PowerShell (para analistas)

PowerShell **como administrador**, na pasta dos arquivos:

```powershell
# menu
powershell -ExecutionPolicy Bypass -File .\remover-office.ps1 -Menu

# só verificar
powershell -ExecutionPolicy Bypass -File .\remover-office.ps1 -SomenteVerificar

# só limpar registros órfãos (não desinstala o Office que funciona)
powershell -ExecutionPolicy Bypass -File .\remover-office.ps1 -SomenteOrfaos

# remover (Teams e OneDrive ficam)
powershell -ExecutionPolicy Bypass -File .\remover-office.ps1

# remover tirando também o Teams e/ou o OneDrive
powershell -ExecutionPolicy Bypass -File .\remover-office.ps1 -RemoverTeams -RemoverOneDrive

# remover SÓ o Teams (o Office e o OneDrive ficam)
powershell -ExecutionPolicy Bypass -File .\remover-office.ps1 -ManterOffice -RemoverTeams

# remover mantendo as configurações de cada usuário (perfil do Outlook etc.)
powershell -ExecutionPolicy Bypass -File .\remover-office.ps1 -PreservarConfigUsuario

# log e backup em outra pasta (padrão: C:\Temp)
powershell -ExecutionPolicy Bypass -File .\remover-office.ps1 -Menu -PastaBase D:\Logs
```

## Segurança

Ao apagar pastas, o script nunca entra em junções nem atalhos de pasta: apaga o atalho e deixa o destino intacto. Sem isso, no Windows PowerShell 5.1, um usuário comum poderia criar dentro do próprio perfil uma junção apontando para uma pasta do sistema e fazer o administrador apagá-la junto com o Office.
