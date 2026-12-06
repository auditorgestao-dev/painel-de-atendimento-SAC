# Grava a chave de API do ConnectOmni (cok_...) criptografada para o usuário do Windows (DPAPI).
# Rode no PowerShell normal do seu usuário (o mesmo que executa a tarefa agendada).
$dir = Join-Path $env:LOCALAPPDATA "EntregaJa"
New-Item -ItemType Directory -Force $dir | Out-Null
$sec = Read-Host "Cole a chave cok_ do ConnectOmni e tecle Enter" -AsSecureString
if ($sec.Length -lt 10) { Write-Host "Chave vazia ou curta demais. Nada foi gravado." -ForegroundColor Red; return }
$sec | ConvertFrom-SecureString | Set-Content (Join-Path $dir "connectomni.key")
Write-Host "Chave gravada em $dir\connectomni.key" -ForegroundColor Green
