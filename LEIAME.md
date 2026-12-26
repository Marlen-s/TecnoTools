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

O TecnoTools abre direto em uma janela e pergunta o que está acontecendo. Fechar a janela encerra o TecnoTools.

- **Do problema ao chamado:** a tela inicial lista 15 problemas comuns (PC lento, não imprime, sem internet, tela azul...). Cada um abre um caminho com as opções na ordem em que um analista usaria, e o motivo de cada passo. No fim de cada passo, o botão principal já leva ao próximo. O passo só conta como feito se algo aconteceu: recusar a confirmação volta ao caminho sem marcar nada. Não quer aplicar o passo? "Pular" marca como pulado e abre o próximo. Resolveu antes? "Resolvido" pula para os dados do chamado, que fecham todo caminho. Nada roda sozinho, e o passo que não serve para a máquina (bateria em um desktop, por exemplo) não aparece. Os caminhos ficam em `Get-TTProblemas`.
- **Todas as opções à esquerda:** Entender, Resolver, Programas e Ajustar, os mesmos grupos do menu de texto. O número ou a letra abre a opção, e Esc volta ou cancela.
- **Uma tela só:** todas as opções rodam dentro da janela, e o PowerShell que a abriu fica escondido até ela fechar. Se o terminal tiver outras abas abertas, ele só minimiza.
- **Movimento com função:** cada opção tem o próprio ícone, que se move só enquanto ela trabalha. Parado, a janela está esperando você. No fim, um sinal verde, amarelo ou vermelho resume o resultado em uma frase.
- **Perguntas:** os botões dizem o que fazem ("Desinstalar", "Manter a pasta") e a pergunta explica o efeito. Pelo teclado, `S` ou `N`. Enter nunca confirma sozinho.
- **O que vale agora:** toda tela que muda uma configuração marca a opção atual com o selo "atual" e já abre nela, ou mostra o estado de cada item. Aplicar recomendado e Restaurar padrões mostram o valor de agora e como vai ficar, antes de você confirmar. O menu de texto mostra o mesmo.
- **Atos perigosos pedem dois toques:** é o caso do que não tem volta ou pode cortar o acesso de alguém. A tela fica com borda vermelha, o primeiro toque enche o botão enquanto você lê o aviso, e só o segundo confirma. Sem o segundo toque em 6 segundos, o botão desarma.
- **Listas com caixas de marcar:** o que está marcado aparece embaixo, em "Selecionados", e um clique ali desmarca (em janela baixa essa parte some, e o espaço fica para a lista). O botão mostra quantos itens vão. Já vem marcado o recomendado, e o item perigoso avisa em vermelho já na lista.
- **Fechar com uma tarefa rodando:** ele pergunta antes, também com dois toques. Feche só se ela travou, porque o trabalho pode ficar pela metade.
- **Reinício:** quando uma mudança pede para reiniciar, aparece um aviso com o botão "Reiniciar agora" à esquerda.
- **Menu de texto:** o link no canto de baixo da janela troca para ele, e a tecla `J` volta para a janela. Ele também entra sozinho se a janela não puder abrir (acesso por SSH, por exemplo). Para começar sempre por ele, rode `$env:TECNOTOOLS_TEXTO = '1'` antes do comando.
- **Leve:** a janela não varre o disco ao abrir. As animações se desligam sozinhas na Área de Trabalho Remota, sem aceleração de vídeo ou com os efeitos de animação desligados no Windows; os avisos e os dois toques continuam.
- Trocar de grupo ou apertar Esc com uma lista aberta cancela sem mudar nada.

## Opções do menu

| Tecla | Opção | Observação |
|---|---|---|
| 1 | Resumo da máquina | Só leitura |
| T | Dados para o chamado | Computador, usuário logado, Windows, serial, IP, MAC, disco e memória, copiados para colar no ticket |
| 2 | Diagnóstico completo + relatório HTML | Só leitura. Hardware, Windows e ativação, memória por slot, SSD (saúde, vida útil, temperatura e, opcionalmente, velocidade pelo WinSAT), bateria, BIOS, telas azuis e lixo. O relatório fica em `C:\ProgramData\TecnoTools\relatorios` |
| E | Tela azul (BSOD) | Só leitura. Telas azuis dos últimos 180 dias pelo log do Windows e pelos arquivos de despejo (`C:\Windows\Minidump`): código, o que costuma ser, o que fazer e o driver provável. O driver vem do BlueScreenView (NirSoft, gratuito), que a opção oferece baixar quando há despejos, sem instalar. Avisa o driver que se repete, os desligamentos inesperados sem tela azul e oferece ligar o minidump se estiver desligado. A tabela de erros e drivers fica no `tecnotools.ps1` (`Get-TTCatalogoBsod` e `Get-TTDriverBsod`): caso novo resolvido entra lá |
| 3 | Teste de estresse da CPU | De 1 a 10 min com todos os núcleos em 100%. Mostra a frequência ao vivo e dá um veredito (estável, queda térmica ou abaixo da base). O resultado entra no próximo relatório. O Gerenciador de Tarefas pode mostrar a velocidade parada (bug do Windows desde nov/2026): vale a medição do TecnoTools |
| 4 | Relatório de bateria do Windows | HTML na Área de Trabalho |
| F | Ferramentas portáteis | Nada é instalado: baixa do site do fabricante, confere, abre e guarda em `C:\ProgramData\TecnoTools\ferramentas` para a próxima vez. **Disco e arquivos:** CrystalDiskInfo, CrystalDiskMark, WinDirStat, Everything e PhotoRec. **Hardware:** HWMonitor, CPU-Z, HWiNFO e AIDA64 Engineer. **Rede:** Advanced IP Scanner, WinMTR, TCPView, PuTTY e AnyDesk sem instalar. **Windows:** Autoruns, Process Explorer, Process Monitor, ShellExView, BlueScreenView, Microsoft Safety Scanner, Rufus, Media Creation Tool e DriverStore Explorer. Se a ferramenta já estiver instalada, abre a instalada. O Advanced IP Scanner não tem pacote portátil: na tela dele, marque "Executar" em vez de "Instalar". A última linha da lista apaga tudo o que foi baixado. Nada de terceiros fica no repositório. **Licenças:** HWiNFO e AnyDesk gratuitos são só para uso pessoal; em empresa, use o HWMonitor ou as versões pagas. O AIDA64 funciona 30 dias como teste, com parte dos dados escondida, e depois pede a licença Engineer; ela não deixa o programa ficar na máquina do cliente, então apague no fim do atendimento |
| N | Rede | Testa roteador → DNS → internet e diz onde parou. Roteador que ignora ping, comum em firewall de empresa, não conta como defeito se a internet funciona. Se o PC não recebeu IP do roteador (169.254.x.x), ele diz isso e sugere "Renovar IP". Opções: limpar DNS (com Enter), renovar IP (o acesso remoto pode cair), resetar Winsock/TCP-IP (pede reinício e perde IP fixo), desligar proxy |
| I | Impressão | Mostra o spooler e as impressoras. Spooler: limpar a fila e reiniciar (com Enter), só reiniciar, iniciar ou parar, uma opção por vez; mostra a hora e o processo, que provam o resultado. Outras opções: página de teste (acompanha na fila, diz o motivo se ficar presa e pergunta se saiu no papel; PDF e OneNote ficam de fora, porque só geram arquivo), remover impressora (e a porta) e correção do erro 0x0000011b / 0x00000709, que afrouxa uma proteção e pode ser desfeita ali mesmo |
| S | SMB | Separado por quem abre a pasta de quem. **Este PC abre pasta de outro aparelho:** aparelho antigo (SMBv1 cliente), pasta sem senha (convidado; já dispensa a assinatura, porque com ela o Windows recusa) e sem assinatura. **Outro aparelho abre pasta deste PC:** aparelho antigo (SMBv1 servidor), liberar as pastas no firewall (só em rede particular ou de domínio; se a rede está como pública, pergunta antes de mudar; se a política da empresa ignora as regras deste PC, se o firewall bloqueia toda entrada ou se uma regra bloqueia a porta 445, ele diz o motivo em vez de "liberado"), sem assinatura e religar o SMB v2/v3, se alguém desligou. Mais a remoção automática do SMBv1 e "Voltar tudo ao padrão". Nada vem marcado, fora religar o v2/v3; as opções que não combinam se desmarcam; marcar um item ligado desliga. SMBv1 pede reinício |
| W | Reparo do Windows | DISM + SFC (com Enter, 10 a 30 min) e reset do Windows Update. Se o SFC achar arquivo que não conseguiu reparar, a opção termina em erro. As pastas antigas são renomeadas, e a limpeza (9) apaga depois |
| H | Hora | Mostra hora, fuso e serviço; avisa se o relógio não sincroniza com nenhum servidor; sincroniza. Fora de domínio, usa time.windows.com se não houver fonte |
| O | Office: remover por completo ou limpar sobras (beta) | Abre o removedor de Office: verificar (só leitura), remover qualquer Office (2007 a 365, de fábrica, da Store) ou só limpar registros órfãos quando o instalador diz que "já tem Office". Teams e OneDrive ficam, a não ser que sejam marcados; dá também para tirar só o Teams ou só o OneDrive. No fim, só pede para reiniciar se houver motivo, e diz qual. Detalhes em [`scripts/remover-office/LEIA-ME.md`](scripts/remover-office/LEIA-ME.md) |
| 9 | Limpeza de disco | Mostra cada item com o tamanho, você escolhe e só então ele apaga. Os despejos de memória não vêm marcados: são a prova da tela azul (veja a opção E antes) |
| U | Usuários da máquina | Mostra a que a máquina está ligada (Entra ID, domínio ou nada) e a lista das contas: administradores, comuns e desativadas. **Clique numa conta, com qualquer botão do mouse,** para abrir o que dá para fazer com ela (no menu de texto, digite o número da conta e depois o da ação). A lista volta atualizada depois de cada ação. **Tornar ou tirar de administrador:** vale quando a pessoa sair do Windows e entrar de novo. **Trocar a senha** (conta local): não pede a antiga; a pessoa perde as senhas salvas no navegador e os arquivos criptografados. **Desativar ou reativar** (conta local): bloqueia a entrada sem apagar nada. **Excluir** (conta local): não tem volta; pergunta se apaga também a pasta da pessoa, e o padrão é manter. No alto da lista: **Criar usuário local** pergunta o nome, a senha (duas vezes, ou em branco para criar sem senha) e se vai ser administrador; a senha não vence. **Adicionar administrador pelo e-mail ou nome** aceita usuário local, `DOMINIO\usuario` (na rede da empresa) e, com a máquina no Entra ID, o e-mail do Microsoft 365. Se a pessoa nunca entrou no PC, o Windows tenta achar pelo e-mail; se não conseguir, aceita o ID de objeto do portal do Entra |
| L | Instalar aplicativos | Baixa o instalador do site do fabricante, confere, instala e apaga o instalador. Mostra o que já está instalado. **Microsoft 365 (Office):** pergunta o plano do cliente (com o plano errado o Office não ativa), instala no idioma do Windows e mostra o andamento na janela do próprio Office. Se já houver um Office, avisa antes. **Teams** novo, para todos os usuários da máquina. **Microsoft Edge**, para quem removeu e quer de volta. **Visual C++** x64 e x86, para o erro de `VCRUNTIME140.dll` faltando. **Google Chrome**, **Adobe Acrobat Reader** (sem a extensão que ele põe no Chrome), **7-Zip** e **WinRAR** em português. O 7-Zip é grátis em empresa; o WinRAR funciona 40 dias como teste e depois pede uma licença por computador. **AnyDesk:** abre junto com o Windows, e o TecnoTools mostra o ID da máquina no fim; em empresa, pede licença paga. Microsoft, Chrome, WinRAR e AnyDesk vêm sempre na última versão. O Reader e o 7-Zip têm a versão fixa no `tecnotools.ps1`, e o Reader se atualiza sozinho depois. Para tirar: opção D, ou O para o Office |
| D | Desinstalar aplicativos | Qualquer programa ou app da Store, com busca pelo nome. Drivers, áudio, segurança, componentes do Windows e a Microsoft Store não aparecem. O Edge também sai por aqui (veja a opção A) |
| A | Apps de fábrica e de consumo | Mostra o que encontrou, você escolhe e só então ele remove. Também lista Paciência, Notícias, Clima, Xbox, Clipchamp, Hub de Comentários e Dev Home (recomendados), além de Outlook novo, To Do, Power Automate, o app Copilot do M365 e o **Microsoft Edge** (só se você escolher). Remove para todos os usuários, e o Windows não reinstala esses apps quando alguém novo entra. **Edge:** usa o desinstalador da própria Microsoft. Favoritos e senhas ficam no perfil, e o WebView2, que o Teams e o Outlook usam, não é tocado. Se for o único navegador da máquina, ele não sai. PDF e links dos widgets que abriam no Edge passam a pedir outro programa. A Microsoft não dá suporte a essa remoção fora da Europa, e uma atualização do Windows pode trazer o Edge de volta |
| P | Programas que iniciam com o Windows | Registro (Run), pasta Inicializar e apps da Store (Teams novo), do usuário logado e de todos. Desliga como o Gerenciador de Tarefas, sem desinstalar, e escolher de novo religa. Já vem marcado o que costuma sobrar (Teams, Spotify, Discord, Steam, Edge...); antivírus, drivers, OneDrive, VPN e acesso remoto aparecem em amarelo |
| 8 | Aplicar recomendado | Perfil de desempenho + hibernação desligada. Na Dell também: não ligar ao abrir a tampa e carga da bateria Adaptive |
| 5 | Perfil de desempenho | BIOS: escolhe o perfil térmico (padrão Optimized na Dell, Balanced na Lenovo). Windows: desempenho máximo na tomada (o processador ainda desce quando está parado, estado mínimo 5%) e limite de frequência na bateria (padrão 2000 MHz; aceita de 800 a 9999, ou 0 para nenhum) |
| M | Melhorias do Windows (tweaks) | **Recomendadas para a empresa** (já vêm marcadas): desliga widgets e notícias, gravação de jogos e Xbox, telas de "terminar a configuração", Inicialização Rápida e serviços sem uso (mapas, demonstração de loja, compartilhamento do Media Player); Edge e Chrome saem da memória ao fechar; o notebook suspenso na bateria fica sem rede. **Adicionais** (só se você escolher): menos efeitos visuais, menu clássico do botão direito, Explorador em Este Computador, pastas cheias mais rápidas, extensão dos arquivos à mostra, "Finalizar tarefa" na barra, varredura do antivírus mais leve, indexação só na tomada, Vincular ao Celular, apps da Store em segundo plano, coleta de dados (DiagTrack) e SysMain. Mostra o estado de cada item, e escolher um já aplicado desfaz. Só aparece o que serve para a máquina: a Inicialização Rápida, por exemplo, só com a hibernação ligada, e o SysMain só com HD. Algumas mudanças valem depois de sair e entrar no Windows |
| C | Privacidade e IA | Copilot do Windows (app da Store ou programa), Recall, Click to Do e IA das Configurações, IA do Paint e do Bloco de Notas, Copilot do Edge, sugestões e propaganda, telemetria no mínimo da edição (obrigatória no Pro, desligada no Enterprise). Mostra o estado de cada item. Não mexe no Copilot dentro do Word, Excel e Outlook (isso se desliga no Centro de administração do M365) |
| 6 | Hibernação | Desligar apaga o `hiberfil.sys` (10 a 30+ GB) |
| 7 | Ação ao fechar a tampa | Separada para tomada e bateria |
| B | Opções de BIOS | Dell: perfil térmico, ligar ao abrir a tampa, modo de carga da bateria, Turbo, Speed Shift e luz do teclado (brilho e tempo até apagar sem uso, separado para tomada e bateria, de 5 segundos a nunca). Lenovo: perfil térmico e qualquer outra opção exposta pela BIOS; com o BitLocker ligado, ele avisa antes, porque mudar boot, Secure Boot ou TPM pode fazer o Windows pedir a chave de recuperação |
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
- **Desinstaladores:** antes de confirmar, aparece o comando que vai rodar como administrador. Programas registrados só para o usuário (HKCU) nunca vêm marcados como recomendados e aparecem com aviso: qualquer programa sem administrador consegue criar essas entradas. Com o TecnoTools aberto por outra conta de administrador, a lista mostra os programas de quem está logado na tela, e o desinstalador deles roda na conta dessa pessoa, sem administrador. Se o desinstalador terminar e deixar algo aberto (uma pesquisa no navegador, por exemplo), o TecnoTools espera 30 segundos e segue.
- **Ferramentas (opção F):** rodam como administrador. Por isso, cada download é conferido antes de abrir: pela assinatura do fabricante, quando o link entrega sempre a última versão, ou pelo SHA256 do arquivo testado, quando o link tem a versão. Se não bater, o arquivo é apagado e nada abre. As baixadas ficam na pasta protegida do TecnoTools, e a pasta temporária que elas usam também. As instaladas só são procuradas em `Arquivos de Programas`, nunca em pastas que o usuário comum consegue alterar. Para atualizar uma ferramenta com versão no link, troque o `Url` e o `Sha` juntos em `Get-TTListaFerramentas`.
- **Instalar aplicativos (opção L):** a mesma conferência das ferramentas (assinatura ou SHA256) e a mesma pasta protegida, inclusive a temporária. Os links são só dos fabricantes: Microsoft, Google, Adobe, AnyDesk, RARLAB (WinRAR) e o GitHub do 7-Zip. O WinRAR não tem link fixo: o TecnoTools acha a versão mais nova na página oficial e confere a assinatura. No fim, ele confere se o programa apareceu mesmo na máquina: código de erro do instalador ou programa ausente vira falha, com o motivo na tela e no log. Para atualizar o Reader ou o 7-Zip, troque o `Url` e o `Sha` juntos em `Get-TTListaApps`.
- **Usuários (opção U):** a senha digitada não aparece na tela nem vai para o log. A opção nunca deixa a máquina sem um administrador que consiga entrar (conta desativada ou apagada não conta), nem ao desativar ou excluir. Não desativa nem exclui a conta que abriu o TecnoTools, não exclui conta em uso nem reativa conta que nunca teve senha (caso do Administrador interno). Criar conta sem senha pede um Sim à parte: qualquer pessoa na frente do computador entra nela, e o Windows não a aceita em acesso remoto nem em pasta de rede. Se a política da máquina exigir senha, a conta não é criada. A conta interna do Windows não sai dos administradores. Os administradores do domínio e as funções do Entra ID aparecem, mas não mudam por ali. Grupos que valem para todo mundo (Todos, Usuários do Domínio) são recusados. Funciona em Windows de qualquer idioma.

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
| `testes/` | Testes do menu: catálogo de apps, desinstaladores, ferramentas (download simulado), instalação de aplicativos e usuários da máquina (simulados), melhorias do Windows (serviços, tarefas e política local simulados), leitura da BIOS (WMI simulado), telas azuis (eventos, despejos e XML do BlueScreenView simulados), janela, relatório HTML e checagens do próprio `tecnotools.ps1` |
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
- O link curto entrega o ramo `estavel`, e o removedor de Office também é baixado dele. Toda alteração vai para os dois ramos, `main` e `estavel`. Só fica apenas no `main` o que for separado de propósito para teste. O link `https://tecnotools.temlugar.dev/main` entrega o `main` e serve só para teste: não use em cliente. Na Cloudflare, a regra dele precisa ficar antes da regra geral.
- A cada envio, suba `$TT_Versao` no `tecnotools.ps1`. A versão aparece no cabeçalho, no log e no relatório, e mostra qual versão o técnico rodou.
- Combine com o cliente antes de alterar a BIOS da máquina dele.

### Modo atendimento na interface nova (2.21)

1. Abra **Novo atendimento** e informe número do chamado, analista e problema relatado. Escolha N1 ou N2. Cliente e solicitante são opcionais.
2. Inicie a ficha e use as ferramentas normalmente. Volte por **Atendimento** para consultar a linha do tempo e registrar observações. A execução de uma ferramenta não comprova que a falha foi resolvida.
3. Para **Escalar para N2** ou **Devolver ao N1**, descreva o que falta fazer. Para encerrar, descreva o resultado e marque a validação somente se o solicitante confirmou a solução.
4. Revise e copie separadamente a nota interna e a resposta ao cliente. Somente o campo público complementa a mensagem sugerida ao cliente. O cronômetro pausa durante a revisão e enquanto o próximo analista não assume.
5. Confirme a passagem ou o encerramento. Na mesma janela, o próximo analista pode informar o nome e assumir a ficha com a linha do tempo. Para outro computador, use a exportação abaixo.

**A confirmação é local.** O TecnoTools não envia mensagens nem atualiza o sistema de chamados. Copie os textos para esse sistema antes de encerrar. Confirmar o encerramento ou descartar a ficha remove a cópia de recuperação. Os arquivos exportados continuam onde foram salvos.

#### Continuar depois de reiniciar

O salvamento começa em **Iniciar atendimento**. Há uma ficha pendente por perfil do Windows. O TecnoTools salva após alterações, a cada dez segundos de atendimento ativo e ao fechar. Antes de reiniciar, confira o horário de **Salvo neste perfil do Windows**. Em uma interrupção abrupta, vale a última gravação concluída.

Abra a interface nova novamente com a mesma conta que executou o PowerShell elevado e selecione **Continuar atendimento**. O tempo fora do aplicativo fica excluído. A ficha recupera o estágio, as notas, os roteiros 365, a linha do tempo e os textos em revisão. Uma tarefa interrompida não é executada de novo.

A ficha usa a proteção de dados do Windows (DPAPI, usuário atual) em `HKCU\Software\TecnoTools\Atendimento`, separada do histórico. Quem usa a mesma conta do Windows pode retomar a ficha. Em máquinas de clientes com conta compartilhada, transfira e descarte a ficha local antes de deixar o equipamento.

#### Transferir para outro analista ou PC

1. Na ficha ativa, clique em **Exportar .ttat**. Para mudar de nível, confirme a passagem antes de exportar. Se estiver revisando, volte à ficha ou confirme a passagem.
2. Crie e confirme uma senha exclusiva com pelo menos 12 caracteres. Salve com um nome novo. A cópia inclui notas internas e roteiros 365. Envie o arquivo por um canal autorizado e a senha por outro. Não há recuperação da senha.
3. No destino, abra **Novo atendimento → Importar .ttat** com o formulário vazio. Informe o nome de quem assume, a senha e escolha o arquivo. Uma ficha pendente precisa ser concluída ou descartada antes da importação.
4. Confira o chamado, o nível e o equipamento de origem. **As ferramentas atuam no PC onde o TecnoTools está aberto.** Importar não estabelece acesso remoto. As cópias são independentes e não sincronizam. Após confirmar o recebimento, descarte a cópia de origem e remova o arquivo quando não for mais necessário.

O formato TTAT1 usa PBKDF2-HMAC-SHA256 com 600 mil iterações e sal aleatório, AES-256-CBC com IV aleatório e HMAC-SHA256 verificado antes da decifragem. O limite da ficha é 1.000.000 bytes de JSON e 5.000 eventos.

### Painéis da interface nova

| Painel | Uso no atendimento |
|---|---|
| Saúde do PC | Enquanto aberto, consulta CPU, RAM, espaço ocupado na unidade do Windows, tempo ligado e carga da bateria quando disponível. Aguarda cinco segundos entre leituras. Amarelo a partir de 85% e vermelho a partir de 95% para CPU, RAM e espaço ocupado. Use o diagnóstico completo para investigar a causa. |
| Favoritos | Clique na estrela ao lado de uma ferramenta para fixá-la no início. Clique de novo para remover. Os atalhos são salvos no perfil do Windows que abriu o TecnoTools, inclusive quando você usa outra conta para elevar. |
| Impressoras | Use **Atualizar** para recarregar filas, portas, drivers e estado do spooler. **Ver fila** mostra identificadores, estados, páginas e horários, sem autor ou título. A página de teste pede confirmação e só aparece para filas reconhecidas como físicas. **Spooler e reparos** abre a opção I sem pré-selecionar a limpeza. |
| Histórico | Reúne as últimas 100 execuções de ferramentas da interface nova neste Windows. Mostra data, ferramenta, duração e resultado. Use **Copiar resumo** para revisar e colar no chamado. O estado indica o resultado da execução, não a resolução do chamado. |

Os favoritos ficam em `HKCU\Software\TecnoTools`. O histórico fica em `HKLM\SOFTWARE\TecnoTools\Historico`, separado pelo identificador da instalação do Windows ou pelo nome do PC quando o identificador não estiver disponível. Guarda apenas horário, código da ferramenta, duração e estado. Não importa logs antigos nem sincroniza entre computadores. Se faltar permissão para gravar, o painel avisa e mantém os dados na sessão.

### Outlook e OneDrive no computador atendido

Na interface nova, use **N1 → Microsoft 365 → Diagnosticar Outlook e OneDrive neste PC** para consultar versões, processos e quantidades de perfis e contas na sessão atual. O diagnóstico não comprova que os arquivos estão sincronizados.

Em **N2 → Outlook e OneDrive**, escolha o modo seguro do Outlook clássico, o reparo guiado em Aplicativos instalados, a inicialização ou a redefinição do OneDrive. Feche o Outlook clássico para liberar o modo seguro. Antes de redefinir o OneDrive, confira arquivos pendentes e salve o trabalho. Depois, valide a sincronização e as pastas selecionadas. O TecnoTools usa uma tarefa temporária sem elevação na sessão do usuário e pede confirmação antes de iniciar cada ação.

Essas funções são locais e dispensam GitHub, Graph e PowerShell 7. Os rótulos N1 e N2 organizam a interface e não concedem permissões.

### Escolher a interface padrão

As interfaces `classica` e `nova` usam as mesmas rotinas. A nova inclui busca por sintoma com Ctrl+F. Para testar só na janela atual do PowerShell como administrador, escolha uma das duas e carregue o código do ramo de testes:

```powershell
$env:TECNOTOOLS_INTERFACE = 'nova'
irm https://raw.githubusercontent.com/Marlen-s/TecnoTools/main/tecnotools.ps1 | iex
```

Para voltar ao padrão, execute `Remove-Item Env:TECNOTOOLS_INTERFACE -ErrorAction SilentlyContinue` antes de abrir novamente.

No GitHub Mobile, a conta proprietária pode [criar a issue de controle](https://github.com/Marlen-s/TecnoTools/issues/new?title=Interface%20TecnoTools&body=%2Fclassica) com o título exato `Interface TecnoTools` e o texto `/classica`. Mantenha essa issue para as próximas trocas. Envie um comentário novo contendo apenas `/nova` ou `/classica`. A criação também aceita um desses comandos no corpo. Editar um comentário antigo não dispara a troca. A issue é pública.

Confira a execução em [Actions](https://github.com/Marlen-s/TecnoTools/actions/workflows/interface.yml). Pelo navegador, também é possível usar **Run workflow** no ramo `main`, escolher o visual e desmarcar **Simular sem publicar** para aplicar.

A primeira troca para `nova` na versão 2.15.2 publica a 2.16.0 (commit `4d286ca`). Depois, a ação altera o padrão em `estavel` e integra a alteração em `main`, sem levar outros commits de `main` para os clientes. Se houver conflito, nenhum dos dois ramos é atualizado. Faça `git pull --ff-only origin main` antes de continuar o desenvolvimento local. O endereço curto continua igual. O visual muda nas próximas execuções após a atualização do cache, salvo escolha local.

### Publicar e voltar

1. Rode os testes: `Failed: 0`. Suba `$TT_Versao`.
2. Envie aos dois ramos. Os clientes recebem a versão nova em até 5 minutos (cache do GitHub):

   ```powershell
   git push origin main main:estavel
   ```

3. Se uma mudança precisa de teste antes de chegar aos clientes, envie só ao `main` (`git push origin main`) e teste num notebook próprio, como administrador. A variável vale só para aquela janela e faz o removedor de Office também vir do `main`:

   ```powershell
   $env:TECNOTOOLS_RAMO = 'main'
   irm https://tecnotools.temlugar.dev/main | iex
   ```

   Deu certo: `git push origin main:estavel`.

4. Escapou um problema: volte o `estavel` para a versão boa anterior, sem mexer no `main`. Pegue o código da versão em `git log --oneline main`:

   ```powershell
   git push --force origin CODIGO:estavel
   ```

Nunca faça commit direto no `estavel`: ele só recebe o que está no `main`.
