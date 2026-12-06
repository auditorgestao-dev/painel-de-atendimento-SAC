# Coleta os tickets do ConnectOmni pela API de relatórios (GET /api/reports/atendimento) e grava
# um arquivo texto Unicode (tabulação) no mesmo layout do relatório xlsx, para o Etl.cs.
# Guarda um cache local incremental SEM dados pessoais (só placa extraída do contato, sem nome nem telefone).
# A chave de API (cok_...) fica criptografada para o usuário do Windows (DPAPI) em %LOCALAPPDATA%\EntregaJa\connectomni.key.
param(
  [string]$BaseUrl = "https://entregaja.connectomni.com.br/api",
  [string]$Saida,
  [int]$DiasHistorico = 120,
  [int]$DiasReconsulta = 2
)
$ErrorActionPreference = "Stop"
$dir = Join-Path $env:LOCALAPPDATA "EntregaJa"; New-Item -ItemType Directory -Force $dir | Out-Null
$keyFile = Join-Path $dir "connectomni.key"; $cacheFile = Join-Path $dir "atendimentos_cache.json"
if (-not (Test-Path $keyFile)) { throw "Chave do ConnectOmni não configurada ($keyFile)." }
$sec = Get-Content $keyFile | ConvertTo-SecureString
$key = [Runtime.InteropServices.Marshal]::PtrToStringBSTR([Runtime.InteropServices.Marshal]::SecureStringToBSTR($sec))
$headers = @{ Authorization = "Bearer $key"; "Content-Type" = "application/json"; Accept = "application/json" }
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

$rx = [regex]'^[A-Z]{3}[0-9][A-Z0-9][0-9]{2}$'
function PlacaTexto($t) { if (-not $t) { return "" }; foreach ($k in ($t.ToUpperInvariant().Replace("-", "") -split '[ .,;:/()_|*#]')) { if ($rx.IsMatch($k)) { return $k } }; "" }

$cache = @{}
if (Test-Path $cacheFile) { foreach ($t in (Get-Content $cacheFile -Raw -Encoding UTF8 | ConvertFrom-Json)) { $cache[[string]$t.id] = $t } }
$hoje = (Get-Date).Date
$ini = if ($cache.Count -eq 0) { $hoje.AddDays(-$DiasHistorico) } else { $hoje.AddDays(-$DiasReconsulta) }

# A API aceita até 366 dias por consulta; consulta em janelas de 31 dias
$janela = $ini
while ($janela -le $hoje) {
  $fim = $janela.AddDays(30); if ($fim -gt $hoje) { $fim = $hoje }
  $page = 1
  do {
    $url = "$BaseUrl/reports/atendimento?data_inicial=$($janela.ToString('yyyy-MM-dd'))&data_final=$($fim.ToString('yyyy-MM-dd'))&per_page=200&page=$page&atualizar=1"
    $tent = 0
    while ($true) {
      try { $r = Invoke-RestMethod -Uri $url -Headers $headers -Method Get -TimeoutSec 60; break }
      catch { $code = $_.Exception.Response.StatusCode.value__; if ($code -eq 429 -and $tent -lt 5) { $tent++; Start-Sleep -Seconds 15 } else { throw } }
    }
    foreach ($t in $r.data) {
      # a placa vem no nome do contato (cliente_nome); só a placa extraída é guardada
      $contato = if ($t.PSObject.Properties["cliente_nome"]) { $t.cliente_nome } elseif ($t.PSObject.Properties["cliente"]) { $t.cliente } else { "" }
      $cache[[string]$t.id] = [pscustomobject]@{ id = $t.id; ini = $t.iniciado_em; dep = $t.departamento; sid = $t.status_id; st = $t.status
        hum = [bool]$t.humano; dur = $t.duracao_total_segundos; placa = (PlacaTexto ([string]$contato)) }
    }
    $paginas = [int]$r.meta.paginas; $page++
    Start-Sleep -Milliseconds 1100   # limite: 60 requisições/minuto
  } while ($page -le $paginas)
  $janela = $fim.AddDays(1)
}
# descarta o que passou da janela de histórico
$corte = $hoje.AddDays(-$DiasHistorico)
$vals = @($cache.Values | Where-Object { $_.ini -and ([datetime]$_.ini) -ge $corte })
[IO.File]::WriteAllText($cacheFile, (ConvertTo-Json @($vals) -Depth 3 -Compress), (New-Object Text.UTF8Encoding($false)))

# arquivo no layout do relatório (o Etl.cs lê Unicode + tabulação)
$sb = New-Object Text.StringBuilder
[void]$sb.AppendLine("Departamento`tCliente`tHumano`tData in$([char]0xED)cio`tDura$([char]0xE7)$([char]0xE3)o Total`tStatus")
foreach ($t in $vals) {
  $st = switch ([int]$t.sid) { 3 { "Conclu$([char]0xED)do" } 5 { "Fora do Hor$([char]0xE1)rio" } default { [string]$t.st } }
  $dur = if ($null -ne $t.dur) { [TimeSpan]::FromSeconds([double]$t.dur).ToString("c") } else { "" }
  $ini = ([datetimeoffset]$t.ini).LocalDateTime.ToString("dd/MM/yyyy HH:mm:ss")
  [void]$sb.AppendLine("$($t.dep)`t$($t.placa)`t$(if ($t.hum) { 'Sim' } else { "N$([char]0xE3)o" })`t$ini`t$dur`t$st")
}
[IO.File]::WriteAllText($Saida, $sb.ToString(), [Text.Encoding]::Unicode)
Write-Host "ConnectOmni: $($vals.Count) tickets no cache"
