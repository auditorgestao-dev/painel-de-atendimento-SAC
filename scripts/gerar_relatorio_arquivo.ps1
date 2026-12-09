# Gera o painel como um arquivo HTML único (dados embutidos), para anexar ao e-mail diário.
# Não publica nada: grava só em %USERPROFILE%\EntregaJa\relatorio\.
# Fontes: exportações mais recentes de ESL e Boticário na pasta Downloads + API do ConnectOmni.
param([string]$Saida)
$ErrorActionPreference = "Stop"
$base = Join-Path $env:USERPROFILE "EntregaJa"; $dir = Join-Path $base "relatorio"
New-Item -ItemType Directory -Force $dir | Out-Null
if (-not $Saida) { $Saida = Join-Path $dir ("Painel_EntregaJa_{0:yyyy-MM-dd}.html" -f (Get-Date)) }
$json = Join-Path $dir "painel.json"

& "$PSScriptRoot\gerar_dados.ps1" -Saida $json

$dados = [IO.File]::ReadAllText($json, [Text.Encoding]::UTF8).Replace("</", "<\/")
$html = [IO.File]::ReadAllText((Join-Path $PSScriptRoot "..\index.html"), [Text.Encoding]::UTF8)
$marca = "<script>`nconst PAGES"
if (-not $html.Contains($marca)) { throw "Estrutura do index.html mudou; ponto de inserção não encontrado." }
$html = $html.Replace($marca, "<script>window.DADOS_EMBUTIDOS = $dados;</script>`n" + $marca)
[IO.File]::WriteAllText($Saida, $html, (New-Object Text.UTF8Encoding($false)))

# guarda só os últimos 7 relatórios
Get-ChildItem $dir -Filter "Painel_EntregaJa_*.html" | Sort-Object LastWriteTime -Descending | Select-Object -Skip 7 | Remove-Item -ErrorAction SilentlyContinue
Write-Host ("Relatório gerado: {0} ({1:n0} KB)" -f $Saida, ((Get-Item $Saida).Length / 1KB))
