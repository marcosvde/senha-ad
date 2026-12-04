<#
.SYNOPSIS
    Monta o texto da Release (notas da versão) a partir do ultima.json gerado pelo Gerar-Pacote.ps1.
#>
param([Parameter(Mandatory)][string]$Versao, [string]$Pasta = 'saida')
$ErrorActionPreference = 'Stop'
$u = Get-Content (Join-Path $Pasta 'ultima.json') -Raw -Encoding UTF8 | ConvertFrom-Json
$linhas = @("## Novidades da versão $Versao", '')
foreach ($n in @($u.Notas."$Versao")) { $linhas += "- $n" }
$linhas += ''
$linhas += '**Instalação nova:** baixe o `.zip` abaixo, extraia e dê duplo clique em **Instalar.cmd**.'
$linhas += ''
$linhas += 'Quem já tem o Senha AD 3.13.0 ou mais novo recebe esta versão automaticamente, com estas notas.'
[IO.File]::WriteAllText((Join-Path $Pasta 'notas.md'), ($linhas -join "`n"), (New-Object Text.UTF8Encoding $false))
Write-Host ($linhas -join "`n")
