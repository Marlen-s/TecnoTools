# TecnoTools

Menu em PowerShell para diagnosticar e otimizar notebooks: Dell e Lenovo corporativos, e o básico do Windows em qualquer marca.

## Como rodar na máquina do cliente

Abra o **PowerShell como administrador** e cole:

```powershell
irm https://tecnotools.temlugar.dev | iex
```

O endereço curto é uma regra de redirecionamento 302 na Cloudflare (domínio `temlugar.dev`) que aponta para o arquivo no ramo `estavel` do GitHub. Se o link curto não responder, use o endereço completo:

```powershell
irm https://raw.githubusercontent.com/Marlen-s/TecnoTools/estavel/tecnotools.ps1 | iex
```

Para rodar localmente:

```powershell
powershell -ExecutionPolicy Bypass -File .\tecnotools.ps1
```

Funciona no Windows PowerShell 5.1 e no PowerShell 7. A tela usa uma paleta própria de cores. Em terminais antigos, cai para as 16 cores do console. Para copiar texto da tela com o mouse, espere o menu fazer uma pergunta: durante uma tarefa a seleção fica desligada, porque no Windows um clique na janela congela o que está rodando.

## Janela (beta)

O TecnoTools abre direto em uma janela, com os mesmos grupos do menu à esquerda. Fechar a janela encerra o TecnoTools.

- **Uma tela só:** todas as opções rodam dentro da janela, e o PowerShell que a abriu fica escondido até ela fechar. Se o terminal tiver outras abas abertas, ele só minimiza.
- **Listas com caixas de marcar:** o que está marcado aparece embaixo, em "Selecionados", e um clique ali desmarca. O botão mostra quantos itens vão. Já vem marcado o recomendado.
- **Perguntas com Não e Sim:** pelo teclado, `S` ou `N`. Enter nunca confirma sozinho.
- **Atalhos:** o número ou a letra de cada linha abre a opção, e Esc volta ou cancela.
- **Reinício:** quando uma mudança pede para reiniciar, aparece um aviso com o botão "Reiniciar agora" à esquerda.
- **Menu de texto:** o link no canto de baixo da janela troca para ele, e a tecla `J` volta para a janela. Ele também entra sozinho se a janela não puder abrir (acesso por SSH, por exemplo). Para começar sempre por ele, rode `$env:TECNOTOOLS_TEXTO = '1'` antes do comando.
- É leve de propósito: sem animação e sem varrer o disco ao abrir. O tamanho do lixo só é calculado ao entrar em Limpeza de disco.
- Nada muda nas confirmações: a janela usa as mesmas funções do menu. Trocar de grupo ou apertar Esc com uma lista aberta cancela sem mudar nada. Durante uma tarefa a janela não fecha.

## Opções do menu

| Tecla | Opção | Observação |
|---|---|---|
| 1 | Resumo da máquina | Só leitura |
| 2 | Diagnóstico completo + relatório HTML | Só leitura. Hardware, Windows e ativação, memória por slot, SSD (saúde, vida útil, temperatura e, opcionalmente, velocidade pelo WinSAT), bateria, BIOS, telas azuis e lixo. O relatório fica em `C:\ProgramData\TecnoTools\relatorios` |
| 3 | Teste de estresse da CPU | De 1 a 10 min com todos os núcleos em 100%. Mostra a frequência ao vivo e dá um veredito (estável, queda térmica ou abaixo da base). O resultado entra no próximo relatório. O Gerenciador de Tarefas pode mostrar a velocidade parada (bug do Windows desde nov/2026): vale a medição do TecnoTools |
| 4 | Relatório de bateria do Windows | HTML na Área de Trabalho |
| E | Tela azul (BSOD) | Só leitura. Telas azuis dos últimos 180 dias pelo log do Windows e pelos arquivos de despejo (`C:\Windows\Minidump`): código, o que costuma ser, o que fazer e o driver provável. O driver vem do BlueScreenView (NirSoft, gratuito), que a opção oferece baixar quando há despejos, sem instalar. Avisa o driver que se repete, os desligamentos inesperados sem tela azul e oferece ligar o minidump se estiver desligado. A tabela de erros e drivers fica no `tecnotools.ps1` (`Get-TTCatalogoBsod` e `Get-TTDriverBsod`): caso novo resolvido entra lá |
| 5 | Perfil de desempenho | BIOS: escolhe o perfil térmico (padrão Optimized na Dell, Balanced na Lenovo). Windows: desempenho máximo na tomada (o processador ainda desce quando está parado, estado mínimo 5%) e limite de frequência na bateria (padrão 2000 MHz; aceita de 800 a 9999, ou 0 para nenhum) |
| 6 | Hibernação | Desligar apaga o `hiberfil.sys` (10 a 30+ GB) |
| 7 | Ação ao fechar a tampa | Separada para tomada e bateria |
| 8 | Aplicar recomendado | Perfil de desempenho + hibernação desligada. Na Dell também: não ligar ao abrir a tampa e carga da bateria Adaptive |
| M | Melhorias do Windows (tweaks) | **Recomendadas para a empresa** (já vêm marcadas): desliga widgets e notícias, gravação de jogos e Xbox, telas de "terminar a configuração", Inicialização Rápida e serviços sem uso (mapas, demonstração de loja, compartilhamento do Media Player); Edge e Chrome saem da memória ao fechar; o notebook suspenso na bateria fica sem rede. **Adicionais** (só se você escolher): menos efeitos visuais, menu clássico do botão direito, Explorador em Este Computador, pastas cheias mais rápidas, extensão dos arquivos à mostra, "Finalizar tarefa" na barra, varredura do antivírus mais leve, indexação só na tomada, Vincular ao Celular, apps da Store em segundo plano, coleta de dados (DiagTrack) e SysMain. Mostra o estado de cada item, e escolher um já aplicado desfaz. Só aparece o que serve para a máquina: a Inicialização Rápida, por exemplo, só com a hibernação ligada, e o SysMain só com HD. Algumas mudanças valem depois de sair e entrar no Windows |
| 9 | Limpeza de disco | Mostra cada item com o tamanho, você escolhe e só então ele apaga. Os despejos de memória não vêm marcados: são a prova da tela azul (veja a opção E antes) |
| A | Apps de fábrica e de consumo | Mostra o que encontrou, você escolhe e só então ele remove. Também lista Paciência, Notícias, Clima, Xbox, Clipchamp, Hub de Comentários e Dev Home (recomendados), além de Outlook novo, To Do, Power Automate e o app Copilot do M365 (só se você escolher). Remove para todos os usuários, e o Windows não reinstala esses apps quando alguém novo entra |
| D | Desinstalar aplicativos | Qualquer programa ou app da Store, com busca pelo nome. Drivers, áudio, segurança, componentes do Windows e a Microsoft Store não aparecem |
| P | Programas que iniciam com o Windows | Registro (Run), pasta Inicializar e apps da Store (Teams novo), do usuário logado e de todos. Desliga como o Gerenciador de Tarefas, sem desinstalar, e escolher de novo religa. Já vem marcado o que costuma sobrar (Teams, Spotify, Discord, Steam, Edge...); antivírus, drivers, OneDrive, VPN e acesso remoto aparecem em amarelo |
| C | Privacidade e IA | Copilot do Windows (app da Store ou programa), Recall, Click to Do e IA das Configurações, IA do Paint e do Bloco de Notas, Copilot do Edge, sugestões e propaganda, telemetria no mínimo da edição (obrigatória no Pro, desligada no Enterprise). Mostra o estado de cada item. Não mexe no Copilot dentro do Word, Excel e Outlook (isso se desliga no Centro de administração do M365) |
| O | Office: remover por completo ou limpar sobras (beta) | Abre o removedor de Office: verificar (só leitura), remover qualquer Office (2007 a 365, de fábrica, da Store) ou só limpar registros órfãos quando o instalador diz que "já tem Office". Teams e OneDrive ficam, a não ser que sejam marcados; dá também para tirar só o Teams ou só o OneDrive. No fim, só pede para reiniciar se houver motivo, e diz qual. Detalhes em [`scripts/remover-office/LEIA-ME.md`](scripts/remover-office/LEIA-ME.md) |
| I | Impressão | Mostra o spooler e as impressoras. Opções: limpar a fila e reiniciar o spooler (com Enter), página de teste, remover impressora (e a porta) e correção do erro 0x0000011b / 0x00000709, que afrouxa uma proteção e pode ser desfeita ali mesmo |
| S | SMB | SMBv1 cliente (com Enter), servidor e remoção automática; SMB v2/v3; acesso convidado e assinatura SMB (o que mais quebra NAS e scanner no Windows 11 24H2). Mostra o estado de cada um, e escolher um item já ativo desfaz. SMBv1 pede reinício |
| N | Rede | Testa roteador → DNS → internet e diz onde parou. Roteador que ignora ping, comum em firewall de empresa, não conta como defeito se a internet funciona. Se o PC não recebeu IP do roteador (169.254.x.x), ele diz isso e sugere "Renovar IP". Opções: limpar DNS (com Enter), renovar IP (o acesso remoto pode cair), resetar Winsock/TCP-IP (pede reinício e perde IP fixo), desligar proxy |
| W | Reparo do Windows | DISM + SFC (com Enter, 10 a 30 min) e reset do Windows Update. As pastas antigas são renomeadas, e a limpeza (9) apaga depois |
| H | Hora | Mostra hora, fuso e serviço; avisa se o relógio não sincroniza com nenhum servidor; sincroniza. Fora de domínio, usa time.windows.com se não houver fonte |
| T | Dados para o chamado | Computador, usuário logado, Windows, serial, IP, MAC, disco e memória, copiados para colar no ticket |
| F | Ferramentas portáteis | Nada é instalado: baixa do site do fabricante, confere, abre e guarda em `C:\ProgramData\TecnoTools\ferramentas` para a próxima vez. **Disco e arquivos:** CrystalDiskInfo, CrystalDiskMark, WinDirStat, Everything e PhotoRec. **Hardware:** HWMonitor, CPU-Z e HWiNFO. **Rede:** Advanced IP Scanner, WinMTR, TCPView e PuTTY. **Windows:** Autoruns, Process Explorer, Process Monitor, ShellExView, BlueScreenView, Microsoft Safety Scanner, Rufus e DriverStore Explorer. Se a ferramenta já estiver instalada, abre a instalada. O Advanced IP Scanner não tem pacote portátil: na tela dele, marque "Executar" em vez de "Instalar". HWiNFO gratuito é só para uso pessoal: em empresa, use o HWMonitor ou a licença Pro. A última linha da lista apaga tudo o que foi baixado. Nada de terceiros fica no repositório |
| B | Opções de BIOS | Dell: perfil térmico, ligar ao abrir a tampa, modo de carga da bateria, Turbo e Speed Shift. Lenovo: perfil térmico e qualquer outra opção exposta pela BIOS; com o BitLocker ligado, ele avisa antes, porque mudar boot, Secure Boot ou TPM pode fazer o Windows pedir a chave de recuperação |
| R | Restaurar padrões | Planos de energia padrão, hibernação ligada e BIOS nos padrões do fabricante. Pergunta à parte se desfaz Privacidade e IA (o app Copilot só volta pela Microsoft Store) e as melhorias da opção M |
| J | Abrir em janela (beta) | Volta do menu de texto para a janela (veja acima) |

## Segurança das ações

- **Nada é apagado nem alterado sem mostrar antes e pedir confirmação.**
- Antes do perfil de desempenho, das melhorias do Windows, da privacidade e da remoção de apps, ele pede ao Windows um ponto de restauração. O Windows só faz um a cada 24 horas: se já houver um recente, o TecnoTools avisa que não criou outro e segue.
- **Limpeza:** apaga só o conteúdo das pastas, nunca as pastas. Nunca entra em Área de Trabalho, Documentos, Downloads, Imagens, Músicas, Vídeos ou OneDrive. Se uma dessas pastas for um atalho (junção) para outro lugar, ela é ignorada. Lixeira e `Windows.old` só saem se forem escolhidos.
- **Apps de fábrica:** a lista fica em `Get-TTCatalogoApps`, e a primeira regra que bate decide.
  - **Nunca remove:** drivers, firmware, áudio, teclas e caneta da Lenovo, Dell Command Configure/Monitor, gerenciadores de periféricos Dell e ferramentas de segurança.
  - **Recomenda remover:** SupportAssist, Dell Optimizer, Digital Delivery, My Dell, Lenovo Now/Welcome, McAfee de teste (o de empresa, como o McAfee Agent, não vem marcado), Norton e outras propagandas, além dos apps de consumo do Windows (jogos, notícias, Xbox, Clipchamp).
  - **Remove só se você escolher:** Outlook novo, To Do, Power Automate e o app Copilot do Microsoft 365.
  - **Remove só se você escolher, com aviso:** os atualizadores do fabricante (Dell Command Update, Lenovo System Update/Vantage).
- **BIOS:** as mudanças só valem depois de reiniciar. Se a BIOS tiver senha, ele pede uma vez por sessão e não grava em lugar nenhum.
- **Privacidade e IA:** só políticas de registro, que podem ser desfeitas pela opção R. As configurações do usuário (sugestões, ID de anúncio) valem para quem está logado na tela, mesmo com o PowerShell aberto por outra conta de administrador. Em máquina com Intune, as políticas da empresa podem sobrescrever.
- **Melhorias do Windows:** só ajustes conhecidos e que dá para desfazer: políticas documentadas da Microsoft, opções das Configurações e serviços sem uso em empresa. Ficam de fora de propósito o Windows Search (a busca do Outlook depende dele), as proteções de segurança e do processador, os serviços de atualização, o IPv6 e os ajustes "mágicos" de rede e de jogos. Os widgets são desligados pela política local (a mesma do `gpedit.msc`), porque o Windows protege essa configuração e não deixa o PowerShell gravar no registro; as outras políticas que a máquina já tiver ficam intactas. Desfazer volta ao padrão do Windows, não a algo que o cliente tivesse mudado à mão. Uma atualização grande do Windows pode religar algum item: é só aplicar de novo.
- Log de tudo em `C:\ProgramData\TecnoTools\tecnotools.log`. Ao abrir, o TecnoTools confere essa pasta. Se o dono não for o grupo Administradores ou o SYSTEM, ou se houver um atalho (junção) dentro dela, ele a renomeia para `TecnoTools.suspeita-<data>` e cria uma nova. Na pasta nova, só administradores podem gravar. Isso impede que um usuário comum desvie o log ou os relatórios para outro lugar do sistema.
- **Desinstaladores:** antes de confirmar, aparece o comando que vai rodar como administrador. Programas registrados só para o usuário (HKCU) nunca vêm marcados como recomendados e aparecem com aviso: qualquer programa sem administrador consegue criar essas entradas. Se o desinstalador terminar e deixar algo aberto (uma pesquisa no navegador, por exemplo), o TecnoTools espera 30 segundos e segue.
- **Ferramentas (opção F):** rodam como administrador. Por isso, cada download é conferido antes de abrir: pela assinatura do fabricante, quando o link entrega sempre a última versão, ou pelo SHA256 do arquivo testado, quando o link tem a versão. Se não bater, o arquivo é apagado e nada abre. As baixadas ficam na pasta protegida do TecnoTools, e a pasta temporária que elas usam também. As instaladas só são procuradas em `Arquivos de Programas`, nunca em pastas que o usuário comum consegue alterar. Para atualizar uma ferramenta com versão no link, troque o `Url` e o `Sha` juntos em `Get-TTListaFerramentas`.

## Suporte por marca

| Marca | BIOS | Observação |
|---|---|---|
| Dell comercial (Latitude, Precision, OptiPlex, Vostro) | Interface WMI da Dell, sem instalar nada | Testado no Latitude 3420 |
| Lenovo Think (ThinkPad, ThinkCentre, ThinkStation) | Interface WMI da Lenovo (`root\wmi`) | Testado só com BIOS simulada: **conferir num ThinkPad antes de usar em cliente** |
| Outras | Não mexe na BIOS | Diagnóstico, Windows, limpeza e apps funcionam normalmente |

A temperatura da CPU aparece só onde o Windows informa (sensor ACPI, aproximado). Muitos modelos, como os Latitude, não informam.

## Estrutura

| Caminho | O que é |
|---|---|
| `tecnotools.ps1` | O menu (o que o comando de uma linha roda). Arquivo 100% ASCII de propósito |
| `scripts/dell-desempenho.ps1` | Perfil Dell sem menu e com parâmetros: para Intune, RMM ou GPO, roda como SYSTEM |
| `scripts/desativar-ia.ps1` | Mesmas políticas de IA da opção C, sem menu. Roda como o usuário e pede administrador para a parte da máquina |
| `scripts/remover-office/` | Removedor de Office (opção O). O TecnoTools baixa o `remover-office.ps1` do GitHub quando é aberto pelo link curto. Também roda sozinho pelos `.bat`, em máquina sem internet. Testes em `testes/` |
| `docs/limpeza-pos-formatacao-dell.md` | Roteiro de limpeza depois de formatar um Dell: o que manter, apps de consumo a remover e uso do `desativar-ia.ps1` |
| `testes/` | Testes do menu: catálogo de apps, desinstaladores, ferramentas (download simulado), melhorias do Windows (serviços, tarefas e política local simulados), leitura da BIOS (WMI simulado), telas azuis (eventos, despejos e XML do BlueScreenView simulados), janela, relatório HTML e checagens do próprio `tecnotools.ps1` |
| `assets/` | Logo: só no notebook, fora do GitHub (`.gitignore`) |

Variáveis de ambiente para testes: `TECNOTOOLS_SEM_MENU=1` carrega as funções sem abrir o menu; `TECNOTOOLS_TEXTO=1` começa no menu de texto; `TECNOTOOLS_CORES=16` força as cores clássicas; `TECNOTOOLS_RAMO=main` baixa o removedor de Office do `main` em vez do `estavel`.

Testes automáticos (sem administrador, nada muda na máquina). Rode na pasta do repositório antes de cada envio; o esperado é `Failed: 0`:

```powershell
powershell -NoProfile -Command "Invoke-Pester -Script .\testes\tecnotools.Tests.ps1"
```

Uso do script sem menu (como administrador):

```powershell
.\scripts\dell-desempenho.ps1 -SomenteLer
.\scripts\dell-desempenho.ps1 -PerfilTermico UltraPerformance -LimiteBateriaMHz 2000
```

## Segurança da distribuição

Quem roda `irm | iex` executa código remoto como administrador. Para proteger os clientes:
- O repositório deve ficar sob controle da empresa, com 2FA na conta.
- A conta da Cloudflare que tem o `temlugar.dev` também precisa de 2FA: quem altera a regra de redirecionamento decide o que o link curto entrega.
- O link curto entrega o ramo `estavel`, e o removedor de Office também é baixado dele. O `main` é onde se trabalha: o que for enviado ao `main` só chega aos clientes depois de promovido. O link `https://tecnotools.temlugar.dev/main` entrega o `main` e serve só para teste: não use em cliente. Na Cloudflare, a regra dele precisa ficar antes da regra geral.
- A cada envio, suba `$TT_Versao` no `tecnotools.ps1`. A versão aparece no cabeçalho, no log e no relatório, e mostra qual versão o técnico rodou.
- Combine com o cliente antes de alterar a BIOS da máquina dele.

### Testar, promover e voltar

1. Trabalhe e envie ao `main` como sempre, com os testes em `Failed: 0`.
2. Teste o `main` num notebook próprio, como administrador. A variável vale só para aquela janela e faz o removedor de Office também vir do `main`:

   ```powershell
   $env:TECNOTOOLS_RAMO = 'main'
   irm https://tecnotools.temlugar.dev/main | iex
   ```

3. Deu certo: promova. Os clientes recebem a versão nova em até 5 minutos (cache do GitHub):

   ```powershell
   git push origin main:estavel
   ```

4. Escapou um problema: volte o `estavel` para a versão boa anterior, sem mexer no `main`. Pegue o código da versão em `git log --oneline main`:

   ```powershell
   git push --force origin CODIGO:estavel
   ```

Nunca faça commit direto no `estavel`: ele só recebe o `main` já testado.
