# Gera data/painel.json (somente indicadores agregados) a partir de:
#   ESL e portal Boticário: exportação CSV mais recente na pasta (até haver acesso por API);
#   ConnectOmni: API de relatórios, se a chave estiver configurada; senão, o relatorio atendimento.xlsx.
# Processamento em scripts/Etl.cs (mesmas regras do modelo Power BI EntregaJa_Gestao).
param(
  [string]$Pasta = "$env:USERPROFILE\Downloads",
  [string]$PadraoESL = "Relat$([char]0xF3)rio ESL completo*.csv",
  [string]$ArqBotMulti = "f6bb9b692ea49ae0e03dec01849a64ec2c6ccef7.csv",
  [string]$PadraoBotMono = "O Botic$([char]0xE1)rio Monomarca*.csv",
  [string]$ArqAtend = "relatorio atendimento.xlsx",
  [string]$Parametros = "$env:USERPROFILE\Downloads\EntregaJa_PowerBI\Dados_Gestao\Parametros.csv",
  [string]$Saida = "$PSScriptRoot\..\data\painel.json"
)
$ErrorActionPreference = "Stop"
$sw = [Diagnostics.Stopwatch]::StartNew()
if (-not ("EtlPainel" -as [type])) { Add-Type -Path "$PSScriptRoot\Etl.cs" -ReferencedAssemblies Microsoft.VisualBasic, System.Core }
function Recente($padrao) { $f = Get-ChildItem -Path $Pasta -Filter $padrao -File | Sort-Object LastWriteTime -Descending | Select-Object -First 1; if (-not $f) { throw "Arquivo não encontrado: $padrao em $Pasta" }; $f }
function Fonte($nome, $origem, $quando) { '{"nome":"' + $nome + '","origem":"' + $origem + '","atualizadoEm":"' + $quando.ToString("yyyy-MM-ddTHH:mm:ss") + '"}' }

$etl = New-Object EtlPainel
$br = [Globalization.CultureInfo]::GetCultureInfo("pt-BR")
foreach ($l in (Get-Content $Parametros -Encoding UTF8 | Select-Object -Skip 1)) { $c = $l.Split(";"); if ($c.Count -gt 1 -and $c[1]) { $etl.Par[$c[0]] = [double]::Parse($c[1], $br) } }

$fESL = Recente $PadraoESL; $fMulti = Get-Item (Join-Path $Pasta $ArqBotMulti); $fMono = Recente $PadraoBotMono
$fontes = @((Fonte "ESL" "exporta$([char]0xE7)$([char]0xE3)o manual" $fESL.LastWriteTime), (Fonte "Portal Botic$([char]0xE1)rio" "exporta$([char]0xE7)$([char]0xE3)o manual" ($(if ($fMulti.LastWriteTime -lt $fMono.LastWriteTime) { $fMulti.LastWriteTime } else { $fMono.LastWriteTime }))))

# Atendimento (torre de controle)
$tmpAt = Join-Path $env:TEMP ("atend_" + [guid]::NewGuid().ToString() + ".txt")
$keyFile = Join-Path $env:LOCALAPPDATA "EntregaJa\connectomni.key"
if (Test-Path $keyFile) {
  & "$PSScriptRoot\coletar_connectomni.ps1" -Saida $tmpAt
  $fontes += (Fonte "ConnectOmni" "API" (Get-Date))
} else {
  $xlsx = Join-Path $Pasta $ArqAtend
  $xl = New-Object -ComObject Excel.Application; $xl.DisplayAlerts = $false
  try { $wb = $xl.Workbooks.Open($xlsx, 0, $true); $wb.SaveAs($tmpAt, 42); $wb.Close($false) }
  finally { $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }
  $fontes += (Fonte "ConnectOmni" "exporta$([char]0xE7)$([char]0xE3)o manual" (Get-Item $xlsx).LastWriteTime)
}
$etl.FontesJson = "[" + ($fontes -join ",") + "]"
try { $json = $etl.Run($fESL.FullName, $fMulti.FullName, $fMono.FullName, $tmpAt) }
finally { Remove-Item $tmpAt -ErrorAction SilentlyContinue }
$etl.Log | ForEach-Object { Write-Host $_ }
$dirOut = Split-Path $Saida; New-Item -ItemType Directory -Force $dirOut | Out-Null
$out = Join-Path (Resolve-Path $dirOut).Path (Split-Path $Saida -Leaf)
[IO.File]::WriteAllText($out, $json, (New-Object Text.UTF8Encoding($false)))
Write-Host ("Gerado {0} ({1:n0} KB) em {2:n0}s" -f $out, ((Get-Item $out).Length / 1KB), $sw.Elapsed.TotalSeconds)
