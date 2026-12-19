# Testes do removedor de Office

Esta pasta **não vai para a máquina do cliente**. Serve para testar o script antes de enviar alterações ao GitHub.

| Arquivo | O que testa | Onde roda |
|---|---|---|
| `remover-office.Tests.ps1` | As contas do script: conversão de códigos do Windows Installer, versão/bits/Mondo, o que é órfão, o que é protegido (Access/ACE), backup `.reg` | No PC do analista, sem administrador |
| `sandbox-orfaos.wsb` + `teste-sandbox.ps1` | A limpeza de verdade: cria uma instalação quebrada falsa (P01, P03, P04, P06, P07 e um ACE protegido), roda Verificar e Limpar órfãos, confere e desfaz pelo backup | Só no **Windows Sandbox** (some ao fechar) |

## Testes das contas (1 minuto)

Na pasta `scripts\remover-office`:

```powershell
powershell -NoProfile -Command "Invoke-Pester -Script .\testes\remover-office.Tests.ps1"
```

Esperado: `Failed: 0`.

## Teste no Windows Sandbox

1. O Windows Sandbox precisa estar ligado (uma vez só, pede reinício): **Ativar ou desativar recursos do Windows > Área Restrita do Windows**.
2. Se o repositório não estiver em `C:\Projetos Claude\TecnoTools`, ajuste `HostFolder` no `sandbox-orfaos.wsb`.
3. Dois cliques em `sandbox-orfaos.wsb`. Aceite o pedido de administrador dentro do Sandbox.
4. O teste mostra a verificação, pede **SIM** para limpar e no final mostra `[PASSOU]`/`[FALHOU]` em cada item.
5. Esperado: **"RESULTADO DO TESTE: tudo passou."** Feche o Sandbox (tudo é apagado).

O `teste-sandbox.ps1` se recusa a rodar fora do Sandbox, porque cria chaves falsas no registro.

## Teste com Office de verdade (várias versões)

`sandbox-versoes.wsb` + `teste-versoes.ps1`: para cada versão, instala o Office pela ODT da Microsoft (sem licença), roda Verificar, remove e roda Verificar de novo. Versões: 2016 MSI (se houver mídia), LTSC 2021 com Visio e Project, LTSC 2024, 2019, 2016 varejo e Mondo. Leva de 1 a 3 horas e precisa de internet.

1. Crie a pasta `C:\Temp\tt-sandbox` (o relatório e os logs ficam lá, mesmo depois de fechar o Sandbox).
2. Office 2016 MSI (opcional): copie a mídia (a pasta com o `setup.exe`) para `C:\Temp\tt-sandbox\msi2016`.
3. Dois cliques em `sandbox-versoes.wsb` e aceite o pedido de administrador dentro do Sandbox.
4. No fim aparece o resumo, com `PASSOU`/`FALHOU` por versão. O relatório fica em `C:\Temp\tt-sandbox\relatorio-versoes-*.txt`.

Para rodar só algumas versões, no PowerShell do Sandbox: `C:\office-remover\testes\teste-versoes.ps1 -Casos LTSC2021,Mondo`.
