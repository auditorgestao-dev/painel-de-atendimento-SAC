# Executado pelo Agendador de Tarefas a cada 10 minutos.
# 1) gera os dados agregados; 2) publica data/painel.json no branch "dados" do GitHub,
# sempre como um único commit (o branch é sobrescrito), para não acumular histórico de dados.
# O painel (index.html no GitHub Pages) lê esse arquivo e recarrega a cada 10 minutos.
param([string]$Remoto = "https://github.com/auditorgestao-dev/painel-de-atendimento-SAC.git")
$ErrorActionPreference = "Stop"
$base = Join-Path $env:LOCALAPPDATA "EntregaJa"; $pub = Join-Path $base "publicacao"; $log = Join-Path $base "atualizacao.log"
New-Item -ItemType Directory -Force $pub | Out-Null
function Log($m) {
  $l = "{0:yyyy-MM-dd HH:mm:ss} {1}" -f (Get-Date), $m; Write-Host $l
  for ($i = 0; $i -lt 5; $i++) { try { [IO.File]::AppendAllText($log, $l + "`r`n", [Text.Encoding]::UTF8); break } catch { Start-Sleep -Milliseconds 300 } }
}

# evita duas execuções ao mesmo tempo
$mtx = New-Object Threading.Mutex($false, "Global\EntregaJaPainel")
if (-not $mtx.WaitOne(0)) { Log "Execução anterior ainda em andamento; pulando."; exit 0 }
try {
  & "$PSScriptRoot\gerar_dados.ps1" -Saida (Join-Path $pub "data\painel.json") *>&1 | ForEach-Object { Log $_ }
  Push-Location $pub
  $ErrorActionPreference = "Continue"   # git escreve avisos no stderr; o resultado é conferido pelo código de saída
  try {
    if (-not (Test-Path ".git")) { git init -q; git remote add origin $Remoto }
    git config user.name "painel-entregaja"; git config user.email "painel@entregajalog.com.br"
    git checkout -q --orphan publicar 2>$null
    git add -A data
    git commit -q -m ("Dados do painel {0:dd/MM/yyyy HH:mm}" -f (Get-Date)) | Out-Null
    git branch -D dados 2>$null | Out-Null
    git branch -m dados
    git push -q -f origin dados 2>&1 | ForEach-Object { Log $_ }
    if ($LASTEXITCODE -ne 0) { throw "git push falhou ($LASTEXITCODE)" }
    git reflog expire --expire=now --all; git gc -q --prune=now
    Log "Publicado."
  } finally { Pop-Location }
} catch { Log ("ERRO: " + $_.Exception.Message); exit 1 }
finally { $mtx.ReleaseMutex() }
# mantém o log com as últimas 2000 linhas
try { $linhas = [IO.File]::ReadAllLines($log); if ($linhas.Count -gt 2000) { [IO.File]::WriteAllLines($log, ($linhas | Select-Object -Last 2000)) } } catch { }
