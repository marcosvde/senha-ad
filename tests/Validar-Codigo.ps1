<#
.SYNOPSIS
    Validação do código do Senha AD (roda no GitHub Actions, em Windows, antes de publicar).
    - sintaxe de todos os scripts PowerShell
    - codificação: UTF-8 com um único BOM (o PowerShell 5.1 precisa dele para os acentos)
    - compilação do código C# embutido (componentes visuais) e checagens básicas
    - notas da versão em $NotasVersao
#>
param([string]$Versao = '')
$ErrorActionPreference = 'Stop'
$raiz = Split-Path $PSScriptRoot -Parent
$falhas = 0
function Ok([bool]$Cond, [string]$Msg) {
    if ($Cond) { Write-Host "[OK]    $Msg" -ForegroundColor Green } else { Write-Host "[FALHA] $Msg" -ForegroundColor Red; $script:falhas++ }
}

# 1) sintaxe e codificação
foreach ($arq in 'AD-SenhaMonitor.ps1', 'Gerar-Pacote.ps1', 'Instalar.ps1', 'tests\Testar-Atualizacao.ps1', 'tests\Validar-Codigo.ps1', 'tests\Gerar-NotasRelease.ps1') {
    $p = Join-Path $raiz $arq
    $tok = $null; $erros = $null
    [void][System.Management.Automation.Language.Parser]::ParseFile($p, [ref]$tok, [ref]$erros)
    Ok (-not $erros.Count) "sintaxe: $arq"
    foreach ($e in $erros) { Write-Host "        linha $($e.Extent.StartLineNumber): $($e.Message)" -ForegroundColor Red }
    $b = [IO.File]::ReadAllBytes($p)
    $temBom = ($b.Length -ge 3 -and $b[0] -eq 0xEF -and $b[1] -eq 0xBB -and $b[2] -eq 0xBF)
    $duplo = ($b.Length -ge 6 -and $temBom -and $b[3] -eq 0xEF -and $b[4] -eq 0xBB -and $b[5] -eq 0xBF)
    Ok ($temBom -and -not $duplo) "codificação UTF-8 com um único BOM: $arq"
}

# 2) C# embutido
$app = Join-Path $raiz 'AD-SenhaMonitor.ps1'
$ast = [System.Management.Automation.Language.Parser]::ParseFile($app, [ref]$null, [ref]$null)
$atr = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] }, $false))
$cs = ($atr | Where-Object { $_.Left.Extent.Text -eq '$CodigoCs' } | Select-Object -First 1)
Ok ([bool]$cs) 'código C# encontrado'
try {
    $fonte = Invoke-Expression $cs.Right.Extent.Text
    Add-Type -TypeDefinition $fonte -ReferencedAssemblies System.Windows.Forms, System.Drawing, System.Core -Language CSharp
    Ok $true 'C# compila'
    foreach ($ic in 'usuario', 'novaconta', 'dominio', 'senha', 'etiqueta', 'servidor', 'terminal', 'olho', 'olhofechado', 'monitor', 'ferramenta', 'atualizar', 'sino', 'engrenagem', 'mais') {
        $bmp = [SenhaAD.Kit]::IconeCampo($ic, 32, [System.Drawing.Color]::White)
        Ok ($bmp.Width -eq 32) "ícone '$ic'"
        $bmp.Dispose()
    }
    $emb = [psobject]::AsPSObject((New-Object SenhaAD.Acoes))
    Ok ([SenhaAD.Kit]::Base($emb) -is [SenhaAD.Acoes]) 'células recebem o objeto real (PSObject desembrulhado)'
    $btn = New-Object SenhaAD.IconButton
    Ok ($null -ne $btn) 'botão de ícone (atualização/sino) cria'
    Ok ([bool]([SenhaAD.NetOnly].GetMethod('Iniciar'))) 'entrada nativa (CreateProcessWithLogonW) compilada'
} catch { Ok $false "C# compila: $($_.Exception.Message)" }

# 3) notas da versão
$notas = Invoke-Expression (($atr | Where-Object { $_.Left.Extent.Text -eq '$NotasVersao' } | Select-Object -First 1).Right.Extent.Text)
Ok ($notas.Count -gt 0) "notas de versão: $($notas.Count) versões"
if ($Versao) { Ok ($notas.Contains($Versao) -and @($notas[$Versao]).Count -gt 0) "notas da versão $Versao" }

# 4) sem dados internos no código publicado
$texto = [IO.File]::ReadAllText($app)
Ok ($texto -notmatch '(?i)essilor|otavio\.venco') 'sem domínio/conta internos no código'

if ($falhas) { Write-Host "`n$falhas falha(s)." -ForegroundColor Red; exit 1 }
Write-Host "`nValidação concluída sem falhas." -ForegroundColor Green
