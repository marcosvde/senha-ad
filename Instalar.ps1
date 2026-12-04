<#
.SYNOPSIS
    Atalho de linha de comando para o instalador do Senha AD.
    O jeito mais prático é dar duplo clique em Instalar.cmd.

.EXAMPLE
    .\Instalar.ps1               # abre o instalador gráfico
    .\Instalar.ps1 -Silencioso   # instala/atualiza sem perguntar
    .\Instalar.ps1 -Remover      # desinstala
#>
param([switch]$Silencioso, [switch]$Remover, [switch]$CompilarExe)

$app = Join-Path $PSScriptRoot 'AD-SenhaMonitor.ps1'
$modo = if ($Remover) { 'Desinstalar' } else { 'Instalar' }
$argumentos = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-STA', '-File', $app, '-Modo', $modo)
if ($Silencioso) { $argumentos += '-Silencioso' }
& (Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe') @argumentos
