# Envia o e-mail diário (08:00) com o link do painel, pelo Outlook deste computador.
# Destinatários: %USERPROFILE%\EntregaJa\destinatarios.txt (um e-mail por linha; fora do repositório público).
#   -Rascunho : só abre o e-mail no Outlook, sem enviar
#   -Teste    : envia apenas para a própria conta do Outlook
param([switch]$Rascunho, [switch]$Teste)
$ErrorActionPreference = "Stop"
$link = "https://auditorgestao-dev.github.io/painel-de-atendimento-SAC/"
$base = Join-Path $env:USERPROFILE "EntregaJa"; $log = Join-Path $base "atualizacao.log"
function Log($m) {
  $l = "{0:yyyy-MM-dd HH:mm:ss} [e-mail] {1}" -f (Get-Date), $m; Write-Host $l
  for ($i = 0; $i -lt 5; $i++) { try { [IO.File]::AppendAllText($log, $l + "`r`n", [Text.Encoding]::UTF8); break } catch { Start-Sleep -Milliseconds 300 } }
}
try {
  $dest = @(Get-Content (Join-Path $base "destinatarios.txt") -Encoding UTF8 | ForEach-Object { $_.Trim() } | Where-Object { $_ -match '^[^@\s]+@[^@\s]+$' })
  if ($dest.Count -eq 0) { throw "Lista de destinatários vazia." }

  # gera o relatório do dia (arquivo HTML único) para ir em anexo
  $anexo = Join-Path $base ("relatorio\Painel_EntregaJa_{0:yyyy-MM-dd}.html" -f (Get-Date))
  try { & "$PSScriptRoot\gerar_relatorio_arquivo.ps1" -Saida $anexo *>&1 | ForEach-Object { Log $_ } }
  catch { Log ("Relatório em anexo não gerado: " + $_.Exception.Message); $anexo = $null }

  # data de cada fonte, lida do relatório do dia (ou do último publicado)
  $linhas = ""; $alerta = $false; $proc = ""
  $arq = Join-Path $base "relatorio\painel.json"
  if (-not ($anexo -and (Test-Path $arq))) { $arq = Join-Path $base "publicacao\data\painel.json" }
  if (Test-Path $arq) {
    $j = Get-Content $arq -Raw -Encoding UTF8 | ConvertFrom-Json
    $proc = ([datetime]$j.geradoEm).ToString("dd/MM/yyyy HH:mm")
    foreach ($f in $j.fontes) {
      $dt = [datetime]$f.atualizadoEm; $velha = ((Get-Date) - $dt).TotalHours -gt 24; if ($velha) { $alerta = $true }
      $cor = if ($velha) { "#B42318" } else { "#1A7F37" }
      $linhas += "<tr><td style='padding:4px 12px 4px 0'>$($f.nome)</td><td style='padding:4px 12px 4px 0'>$($dt.ToString('dd/MM/yyyy HH:mm'))</td><td style='padding:4px 0;color:$cor'>$($f.origem)$(if ($velha) { ' &middot; desatualizada' })</td></tr>"
    }
  }
  $aviso = if ($alerta) { "<p style='color:#B42318;margin:12px 0 0'>Há fonte com mais de 24 h sem atualização: os números dela no painel são da data indicada.</p>" } else { "" }
  $hoje = (Get-Date).ToString("dd/MM/yyyy")
  $html = @"
<div style="font-family:Montserrat,Segoe UI,Arial,sans-serif;font-size:14px;color:#1d1d1f;max-width:620px">
  <div style="background:#0D285B;color:#fff;padding:16px 20px;border-bottom:4px solid #EFB70E">
    <div style="font-size:18px;font-weight:700">entregaj&aacute; &middot; Painel de Gest&atilde;o</div>
    <div style="font-size:12px;opacity:.85">Resumo di&aacute;rio &middot; $hoje</div>
  </div>
  <div style="padding:16px 20px">
    <p style="margin:0 0 14px">Bom dia. $(if ($anexo) { "O painel de hoje est&aacute; <b>em anexo</b>: abra o arquivo no navegador (Chrome ou Edge). Ele tem as mesmas p&aacute;ginas e filtros do painel on-line." } else { "O relat&oacute;rio em anexo n&atilde;o p&ocirc;de ser gerado hoje; use o link abaixo." })</p>
    <p style="margin:0 0 18px;font-size:12px">Painel on-line: <a href="$link" style="color:#0D285B">$link</a></p>
    <p style="margin:0 0 6px;font-weight:700;color:#0D285B">Situa&ccedil;&atilde;o das fontes$(if ($proc) { " (processado em $proc)" })</p>
    <table style="font-size:13px;border-collapse:collapse">$linhas</table>
    $aviso
    <p style="font-size:11px;color:#666;margin:18px 0 0">P&aacute;ginas: Painel CEO, SLA, Motoristas (placa), Pedidos parados, Retornos e extravios e Torre de controle. Envio autom&aacute;tico &middot; Qualidade e Atendimento.</p>
  </div>
</div>
"@
  $ol = New-Object -ComObject Outlook.Application
  $m = $ol.CreateItem(0)
  $m.Subject = "Painel de Gestão entregajá · $hoje"
  $m.HTMLBody = $html
  if ($anexo -and (Test-Path $anexo)) { [void]$m.Attachments.Add($anexo) }
  if ($Teste) { $m.To = $ol.Session.CurrentUser.Address; if (-not $m.To) { $m.To = $ol.Session.Accounts.Item(1).SmtpAddress } }
  else { $m.To = ($dest -join "; ") }
  if ($Rascunho) { $m.Display(); Log "Rascunho aberto no Outlook ($($dest.Count) destinatários)."; return }
  $m.Send()
  Log ("Enviado para " + $(if ($Teste) { "teste (própria conta)" } else { "$($dest.Count) destinatários" }) + ".")
} catch { Log ("ERRO: " + $_.Exception.Message); exit 1 }
