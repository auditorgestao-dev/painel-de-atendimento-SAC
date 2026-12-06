# Painel de Gestão — entregajá

Link: https://auditorgestao-dev.github.io/painel-de-atendimento-SAC/

Painel web (sem Power BI) com as páginas Painel CEO, SLA, Motoristas (por placa), Pedidos parados,
Retornos e extravios e Torre de controle. A página recarrega os dados a cada 10 minutos.

> O link é público (sem login). O arquivo de dados contém só indicadores agregados — sem nome,
> telefone ou endereço de destinatários e sem nome de atendentes.

## Como os dados são atualizados

A tarefa **"EntregaJa - Painel (10 min)"** do Agendador de Tarefas do Windows roda
`scripts/atualizar_e_publicar.ps1` a cada 10 minutos (com o usuário logado e o computador ligado):

1. `scripts/gerar_dados.ps1` processa as fontes com `scripts/Etl.cs` (mesmas regras do modelo Power BI):
   - **ESL** e **portal Boticário**: exportação CSV mais recente na pasta Downloads (até haver acesso por API);
   - **ConnectOmni**: API de relatórios (`/api/reports/atendimento`) se a chave estiver configurada;
     senão, o `relatorio atendimento.xlsx`.
2. O resultado (`data/painel.json`) é publicado no branch `dados`, sempre como um único commit.

O cabeçalho do painel mostra a data de cada fonte. Log: `%LOCALAPPDATA%\EntregaJa\atualizacao.log`.

## Configurar a chave da API do ConnectOmni

1. No ConnectOmni: Sistema → Chaves de API → criar chave com escopo **Relatórios**.
2. No PowerShell deste computador (a chave fica criptografada para o seu usuário do Windows):

```powershell
New-Item -ItemType Directory -Force "$env:LOCALAPPDATA\EntregaJa" | Out-Null; Read-Host "Cole a chave cok_ do ConnectOmni" -AsSecureString | ConvertFrom-SecureString | Set-Content "$env:LOCALAPPDATA\EntregaJa\connectomni.key"
```

## Pendências

- ESL: solicitar ao suporte da ESL acesso por API ao Data Export (templates Performance e Margem de Contribuição).
- Portal Boticário e Rota Livre: sem API de leitura liberada; seguem por exportação manual.
