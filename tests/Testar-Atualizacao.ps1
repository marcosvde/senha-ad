<#
.SYNOPSIS
    Teste funcional da atualização automática do Senha AD, usando as funções reais do app.
    Simula uma máquina com versão antiga lendo o canal (pasta ou https) e confere:
      1. encontra a versão nova e as notas
      2. baixa, confere o SHA-256 do .zip e de cada arquivo e deixa pronta para instalar
      3. o pacote traz o canal embutido (as máquinas continuam se atualizando)
      4. recusa um .zip adulterado (SHA-256 diferente do publicado)
      5. recusa instalar se um arquivo baixado for alterado depois
      6. máquina já atualizada = "em dia"; versão pulada não volta a incomodar
    Não instala nada: usa uma chave de registro e pastas temporárias só do teste.
#>
param(
    [Parameter(Mandatory)][string]$Canal,
    [string]$VersaoEsperada = '',
    [string]$CanalEmbutido = '',
    [string]$App = (Join-Path (Split-Path $PSScriptRoot -Parent) 'AD-SenhaMonitor.ps1')
)
$ErrorActionPreference = 'Stop'
$falhas = 0
function Ok([bool]$Cond, [string]$Msg) {
    if ($Cond) { Write-Host "[OK]    $Msg" -ForegroundColor Green } else { Write-Host "[FALHA] $Msg" -ForegroundColor Red; $script:falhas++ }
}
function Esperar([scriptblock]$Bloco, [int]$Segundos = 120) {
    $limite = (Get-Date).AddSeconds($Segundos)
    while ((Get-Date) -lt $limite) { $r = & $Bloco; if ($null -ne $r) { return $r }; Start-Sleep -Milliseconds 300 }
    throw "Tempo esgotado ($Segundos s)."
}

# Carrega as funções e variáveis do app sem executar a interface
$ast = [System.Management.Automation.Language.Parser]::ParseFile((Resolve-Path $App).Path, [ref]$null, [ref]$null)
$variaveis = 'ChaveReg', 'DirLogs', 'DirApp', 'PsExe', 'ArquivosApp', 'DirAtualizacoes', 'ChaveAtualizacao', 'ScriptBuscaAtualizacao', 'CanalAtualizacaoPadrao', 'VersaoApp'
foreach ($st in $ast.EndBlock.Statements) {
    if ($st -is [System.Management.Automation.Language.FunctionDefinitionAst]) { . ([scriptblock]::Create($st.Extent.Text)) }
    elseif ($st -is [System.Management.Automation.Language.AssignmentStatementAst] -and ($st.Left.Extent.Text.TrimStart('$') -in $variaveis)) {
        . ([scriptblock]::Create($st.Extent.Text))
    }
}
Ok ([bool](Get-Command Complete-VerificacaoAtualizacao -ErrorAction SilentlyContinue)) 'funções de atualização do app carregadas'

# Isola o teste (registro e pastas próprios)
$id = [guid]::NewGuid().ToString('N').Substring(0, 8)
$ChaveReg = "HKCU:\Software\SenhaAD-Teste-$id"
$ChaveAtualizacao = Join-Path $ChaveReg 'Atualizacao'
$base = Join-Path $env:TEMP "SenhaAD-Teste-$id"
$DirAtualizacoes = Join-Path $base 'atualizacoes'
$DirLogs = Join-Path $base 'logs'
New-Item -ItemType Directory $DirAtualizacoes, $DirLogs -Force | Out-Null
New-Item $ChaveReg -Force | Out-Null

try {
    Write-Host "`nCanal: $Canal`n"
    # 1) máquina antiga encontra a versão nova
    $VersaoApp = '0.0.1'
    Set-ConfigAtualizacao @{ Canal = $Canal; Modo = 'Automatico' }
    $e = Invoke-VerificacaoAtualizacao -Manual
    Ok (-not $e) 'verificação iniciada'
    $r = Esperar { Complete-VerificacaoAtualizacao } 90
    Ok ($r.Estado -eq 'Nova') "canal anuncia versão nova (estado: $($r.Estado) $($r.Mensagem))"
    if ($r.Estado -ne 'Nova') { throw 'Sem versão nova: os demais cenários dependem dela.' }
    $v = [string]$r.Manifesto.Versao
    if ($VersaoEsperada) { Ok ($v -eq $VersaoEsperada) "versão anunciada = $VersaoEsperada (veio $v)" }
    $notas = Get-NotasManifesto $r.Manifesto
    Ok ($notas.Contains($v) -and @($notas[$v]).Count -gt 0) "notas da versão $v presentes ($(@($notas[$v]).Count) itens)"

    # 2) download automático + validação
    Start-DownloadSilencioso $r.Manifesto $r.Canal
    $d = Esperar { Complete-DownloadSilencioso } 600
    Ok ([bool]$d.Ok) "download e SHA-256 do .zip conferidos $(if (-not $d.Ok) { $d.Erro })"
    $p = Get-AtualizacaoPendente
    Ok ($p -and $p.Versao -eq $v) 'atualização pronta para instalar na próxima inicialização'
    Ok ((Test-Pacote $p.Pasta).Ok) 'SHA-256 de cada arquivo do pacote confere'

    # 3) canal embutido no pacote
    $codigo = [IO.File]::ReadAllText((Join-Path $p.Pasta 'AD-SenhaMonitor.ps1'))
    Ok ($codigo -match ("(?m)^\`$VersaoApp\s*=\s*'" + [regex]::Escape($v) + "'")) "pacote contém o app na versão $v"
    if ($CanalEmbutido) { Ok ($codigo.Contains("`$CanalAtualizacaoPadrao = '$CanalEmbutido'")) 'pacote traz o canal do GitHub embutido' }

    # 4) .zip adulterado é recusado
    $falso = $r.Manifesto.PSObject.Copy(); $falso.Sha256 = ('0' * 64)
    $zip = Join-Path $base 'baixado-de-novo.zip'
    $b = Start-BuscaAtualizacao $r.Canal 'Pacote' ([string]$r.Manifesto.Pacote) $zip
    $rb = Esperar { Receive-BuscaAtualizacao $b } 600
    $recusou = $false
    try { [void](Save-PacoteBaixado $zip $falso) } catch { $recusou = ($_.Exception.Message -match 'SHA-256') }
    Ok $recusou '.zip com SHA-256 diferente do publicado é recusado'

    # 5) arquivo alterado depois do download: não instala
    Set-ConfigAtualizacao @{ Pendente = $p.Pasta; PendenteVersao = $v }
    Add-Content -LiteralPath (Join-Path $p.Pasta 'Instalar.cmd') -Value 'rem alterado'
    $VersaoApp = '0.0.1'
    Ok (-not (Install-AtualizacaoPendente)) 'arquivo alterado após o download: instalação bloqueada'
    Ok (-not (Get-AtualizacaoPendente)) 'pacote alterado descartado'

    # 6) máquina já atualizada / versão pulada
    $VersaoApp = $v
    [void](Invoke-VerificacaoAtualizacao -Manual)
    $r2 = Esperar { Complete-VerificacaoAtualizacao } 90
    Ok ($r2.Estado -eq 'EmDia') "máquina na $v fica em dia (estado: $($r2.Estado))"
    $VersaoApp = '0.0.1'
    Set-ConfigAtualizacao @{ VersaoPulada = $v }
    [void](Invoke-VerificacaoAtualizacao)
    $r3 = Esperar { Complete-VerificacaoAtualizacao } 90
    Ok ($r3.Estado -eq 'Pulada') "versão pulada não volta a perguntar (estado: $($r3.Estado))"
} catch {
    Ok $false "erro inesperado: $($_.Exception.Message)"
} finally {
    Remove-Item $ChaveReg -Recurse -Force -ErrorAction SilentlyContinue
    Remove-Item $base -Recurse -Force -ErrorAction SilentlyContinue
}

if ($falhas) { Write-Host "`n$falhas falha(s) no teste de atualização." -ForegroundColor Red; exit 1 }
Write-Host "`nTeste de atualização concluído sem falhas." -ForegroundColor Green
