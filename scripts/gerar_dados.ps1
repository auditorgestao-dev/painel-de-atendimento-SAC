# Gera data/painel.json (somente indicadores agregados) a partir das exportações do ESL, portal Boticário e ConnectOmni.
# Processamento em scripts/Etl.cs (mesmas regras do modelo Power BI EntregaJa_Gestao).
param(
  [string]$Pasta = "$env:USERPROFILE\Downloads",
  [string]$ArqESL = "Relat$([char]0xF3)rio ESL completo.csv",
  [string]$ArqBotMulti = "f6bb9b692ea49ae0e03dec01849a64ec2c6ccef7.csv",
  [string]$ArqBotMono = "O Botic$([char]0xE1)rio Monomarca.csv",
  [string]$ArqAtend = "relatorio atendimento.xlsx",
  [string]$Parametros = "$env:USERPROFILE\Downloads\EntregaJa_PowerBI\Dados_Gestao\Parametros.csv",
  [string]$Saida = "$PSScriptRoot\..\data\painel.json"
)
$ErrorActionPreference = "Stop"
$sw = [Diagnostics.Stopwatch]::StartNew()
if (-not ("EtlPainel" -as [type])) {
  Add-Type -Path "$PSScriptRoot\Etl.cs" -ReferencedAssemblies Microsoft.VisualBasic, System.Core
}
$etl = New-Object EtlPainel
$br = [Globalization.CultureInfo]::GetCultureInfo("pt-BR")
foreach ($l in (Get-Content $Parametros -Encoding UTF8 | Select-Object -Skip 1)) {
  $c = $l.Split(";"); if ($c.Count -gt 1 -and $c[1]) { $etl.Par[$c[0]] = [double]::Parse($c[1], $br) }
}
# Atendimento: converte o xlsx em texto Unicode (tabulação) com o Excel instalado
$csvAt = $null; $xlsx = Join-Path $Pasta $ArqAtend
if (Test-Path $xlsx) {
  $csvAt = Join-Path $env:TEMP ("atend_" + [guid]::NewGuid().ToString() + ".csv")
  $xl = New-Object -ComObject Excel.Application; $xl.DisplayAlerts = $false
  try { $wb = $xl.Workbooks.Open($xlsx, 0, $true); $wb.SaveAs($csvAt, 42); $wb.Close($false) }
  finally { $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }
}
try {
  $json = $etl.Run((Join-Path $Pasta $ArqESL), (Join-Path $Pasta $ArqBotMulti), (Join-Path $Pasta $ArqBotMono), $csvAt)
} finally { if ($csvAt) { Remove-Item $csvAt -ErrorAction SilentlyContinue } }
$etl.Log | ForEach-Object { Write-Host $_ }
$dir = Join-Path $PSScriptRoot "..\data"; New-Item -ItemType Directory -Force $dir | Out-Null
$out = Join-Path (Resolve-Path $dir).Path "painel.json"
[IO.File]::WriteAllText($out, $json, (New-Object Text.UTF8Encoding($false)))
Write-Host ("Gerado {0} ({1:n0} KB) em {2:n0}s" -f $out, ((Get-Item $out).Length / 1KB), $sw.Elapsed.TotalSeconds)
