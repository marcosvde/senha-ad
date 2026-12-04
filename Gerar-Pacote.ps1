<#
.SYNOPSIS
    Gera o pacote de uma versão nova do Senha AD e, se pedido, publica no canal de atualização automática.

.DESCRIPTION
    1. Grava a nova versão no AD-SenhaMonitor.ps1 ($VersaoApp) e, com -Canal, o canal padrão das instalações.
    2. Lê as notas da versão em $NotasVersao (AD-SenhaMonitor.ps1). Elas são obrigatórias para publicar.
    3. Calcula o SHA-256 de cada arquivo e cria o versao.json (o app recusa arquivos alterados).
    4. Compacta tudo em SenhaAD-<versão>.zip.
    5. Cria o ultima.json (versão, SHA-256 do .zip e notas de todas as versões).
    6. Com -Publicar <canal>: copia o .zip e, por último, o ultima.json para o canal.
       As máquinas veem a versão nova só depois que o .zip já está lá.

    Canal = pasta de rede (\\servidor\SenhaAD), pasta do OneDrive/SharePoint sincronizada, ou a pasta local que você
    envia para um servidor https. Dê permissão de ESCRITA no canal só a quem publica versões.

.EXAMPLE
    .\Gerar-Pacote.ps1 -Versao 3.12.0
    .\Gerar-Pacote.ps1 -Versao 3.12.0 -Publicar '\\servidor\Ferramentas\SenhaAD'
    .\Gerar-Pacote.ps1 -Versao 3.12.0 -Canal '\\servidor\Ferramentas\SenhaAD' -Publicar '\\servidor\Ferramentas\SenhaAD'
#>
param(
    [Parameter(Mandatory)][ValidatePattern('^\d+\.\d+(\.\d+){0,2}$')][string]$Versao,
    [string]$Notas = '',          # resumo curto opcional (o detalhe vem de $NotasVersao)
    [string]$Pasta = $PSScriptRoot,
    [string]$Saida = '',
    [string]$Canal = $null,       # grava $CanalAtualizacaoPadrao no app (vale para novas instalações e para quem atualizar)
    [string]$Publicar = ''        # pasta do canal onde publicar .zip + ultima.json
)
$ErrorActionPreference = 'Stop'
$arquivos = 'AD-SenhaMonitor.ps1', 'Instalar.ps1', 'Instalar.cmd', 'Gerar-Pacote.ps1', 'SenhaAD.ico'
$utf8Bom = New-Object Text.UTF8Encoding $true
$utf8 = New-Object Text.UTF8Encoding $false

# 1) versão (e canal) dentro do script (UTF-8 com BOM, exigido pelo PowerShell 5.1 para os acentos)
$app = Join-Path $Pasta 'AD-SenhaMonitor.ps1'
$texto = [IO.File]::ReadAllText($app).TrimStart([char]0xFEFF)
$texto = [regex]::Replace($texto, "(?m)^\`$VersaoApp\s*=\s*'[^']*'", "`$`$VersaoApp = '$Versao'")   # `$`$ = cifrão literal
if ($PSBoundParameters.ContainsKey('Canal')) {
    $canalLit = $Canal.Replace("'", "''").Replace('$', '$$')
    $texto = [regex]::Replace($texto, "(?m)^\`$CanalAtualizacaoPadrao\s*=\s*'[^']*'", "`$`$CanalAtualizacaoPadrao = '$canalLit'")
    Write-Host "Canal padrão gravado no app: $(if ($Canal) { $Canal } else { '(nenhum)' })"
}
[IO.File]::WriteAllText($app, $texto, $utf8Bom)

# 2) notas de versão ($NotasVersao) lidas do próprio script
$ast = [System.Management.Automation.Language.Parser]::ParseFile($app, [ref]$null, [ref]$null)
$atrib = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and $n.Left.Extent.Text -eq '$NotasVersao' }, $false)
if (-not $atrib) { throw 'Não encontrei $NotasVersao no AD-SenhaMonitor.ps1.' }
$todasNotas = Invoke-Expression $atrib.Right.Extent.Text
if (-not $todasNotas.Contains($Versao)) {
    $msg = "A versão $Versao não tem notas em `$NotasVersao (AD-SenhaMonitor.ps1). Elas aparecem para os usuários antes de atualizar."
    if ($Publicar) { throw "$msg Acrescente-as antes de publicar." } else { Write-Warning $msg }
}
if (-not $Notas -and $todasNotas.Contains($Versao)) { $Notas = (@($todasNotas[$Versao]) | Select-Object -First 1) }

# 3) manifesto do pacote com SHA-256 de cada arquivo
$hashes = [ordered]@{}
foreach ($a in $arquivos) {
    $p = Join-Path $Pasta $a
    if (-not (Test-Path $p)) { throw "Arquivo não encontrado: $a" }
    $hashes[$a] = (Get-FileHash $p -Algorithm SHA256).Hash
}
$manifesto = [ordered]@{ Versao = $Versao; Data = (Get-Date -Format 'yyyy-MM-dd'); Notas = $Notas; Arquivos = $hashes }
$json = Join-Path $Pasta 'versao.json'
[IO.File]::WriteAllText($json, ($manifesto | ConvertTo-Json -Depth 4), $utf8)

# 4) zip
if (-not $Saida) { $Saida = Join-Path $Pasta "SenhaAD-$Versao.zip" }
$itens = @($arquivos | ForEach-Object { Join-Path $Pasta $_ }) + $json
Compress-Archive -LiteralPath $itens -DestinationPath $Saida -Force
Write-Host "Pacote gerado: $Saida" -ForegroundColor Green

# 5) ultima.json do canal
$notasOrd = [ordered]@{}
foreach ($k in $todasNotas.Keys) { $notasOrd[[string]$k] = @($todasNotas[$k]) }
$ultima = [ordered]@{
    Versao  = $Versao
    Data    = (Get-Date -Format 'yyyy-MM-dd')
    Pacote  = [IO.Path]::GetFileName($Saida)
    Sha256  = (Get-FileHash $Saida -Algorithm SHA256).Hash
    Tamanho = (Get-Item $Saida).Length
    Notas   = $notasOrd
}
$ultimaArq = Join-Path (Split-Path $Saida -Parent) 'ultima.json'
[IO.File]::WriteAllText($ultimaArq, ($ultima | ConvertTo-Json -Depth 5), $utf8)
Write-Host "Manifesto do canal: $ultimaArq"

# 6) publicação: .zip primeiro, ultima.json por último (troca atômica)
if ($Publicar) {
    if (-not (Test-Path -LiteralPath $Publicar)) { New-Item -ItemType Directory -Path $Publicar -Force | Out-Null }
    Copy-Item -LiteralPath $Saida -Destination (Join-Path $Publicar ([IO.Path]::GetFileName($Saida))) -Force
    $tmp = Join-Path $Publicar 'ultima.json.tmp'
    Copy-Item -LiteralPath $ultimaArq -Destination $tmp -Force
    Move-Item -LiteralPath $tmp -Destination (Join-Path $Publicar 'ultima.json') -Force
    # mantém só os 3 pacotes mais recentes no canal
    Get-ChildItem -LiteralPath $Publicar -Filter 'SenhaAD-*.zip' | Sort-Object LastWriteTime -Descending | Select-Object -Skip 3 | Remove-Item -Force
    Write-Host "Publicado no canal: $Publicar  (as máquinas verão a versão $Versao na próxima verificação)" -ForegroundColor Green
}
