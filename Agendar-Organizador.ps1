<#
.SYNOPSIS
    Agenda o Organizar-Downloads.ps1 para rodar toda semana, sozinho.

.DESCRIPTION
    Cria (ou atualiza) uma tarefa no Agendador de Tarefas do Windows que roda o
    Organizar-Downloads.ps1 uma vez por semana, no dia e na hora escolhidos.

    - Simulação por padrão: a tarefa só gera o plano e o relatório HTML. Para que
      ela mova os arquivos de verdade, agende com -Executar.
    - Roda como o seu usuário, sem privilégio de administrador e sem guardar senha.
    - Se o computador estiver desligado na hora marcada, roda assim que ele ligar.
    - Rodar de novo com outro dia ou hora só atualiza a tarefa (não duplica).

.PARAMETER Dia
    Dia da semana: domingo, segunda, terça, quarta, quinta, sexta ou sábado
    (com ou sem acento, com ou sem "-feira"). Padrão: sexta.

.PARAMETER Hora
    Hora no formato 24 h, HH:mm. Padrão: 17:30.

.PARAMETER Executar
    A tarefa move os arquivos de verdade. Sem ele, a tarefa só simula.

.PARAMETER Pasta
    Pasta a organizar. Padrão: Downloads do usuário.

.PARAMETER SemVersoes
    Repassa -SemVersoes ao organizador (não separa versões antigas).

.PARAMETER NomeTarefa
    Nome da tarefa dentro da pasta "\Organizador de Downloads\" do Agendador.
    Padrão: Semanal. Use nomes diferentes para agendar mais de uma pasta.

.EXAMPLE
    .\Agendar-Organizador.ps1                          # toda sexta às 17:30, só simulando
    .\Agendar-Organizador.ps1 -Dia segunda -Hora 08:15 -Executar
    .\Agendar-Organizador.ps1 -WhatIf                  # mostra o que faria, sem agendar

.LINK
    https://github.com/Euller-Pinheiro/organizador-downloads
#>
[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [string]$Dia = 'sexta',
    [string]$Hora = '17:30',
    [switch]$Executar,
    [string]$Pasta = (Join-Path $HOME 'Downloads'),
    [switch]$SemVersoes,
    [ValidatePattern('^[^\\/:*?"<>|]+$')]
    [string]$NomeTarefa = 'Semanal'
)

$ErrorActionPreference = 'Stop'
$CaminhoTarefa = '\Organizador de Downloads\'

# ============================================================================
#  FUNÇÕES (sem efeito colateral: os testes carregam e testam cada uma)
# ============================================================================
function Remover-Acentos([string]$Texto) {
    $d = $Texto.Normalize([Text.NormalizationForm]::FormD)
    $sb = New-Object System.Text.StringBuilder
    foreach ($ch in $d.ToCharArray()) {
        if ([Globalization.CharUnicodeInfo]::GetUnicodeCategory($ch) -ne [Globalization.UnicodeCategory]::NonSpacingMark) { [void]$sb.Append($ch) }
    }
    $sb.ToString()
}

# Nomes em português, na ordem do enum [DayOfWeek] (domingo = 0).
$NomesDosDias = @('domingo', 'segunda', 'terça', 'quarta', 'quinta', 'sexta', 'sábado')

# "Terça-feira", "terca", " SÁBADO " -> [DayOfWeek]
function ConverterPara-DiaDaSemana([string]$Texto) {
    $chave = (Remover-Acentos $Texto).Trim().ToLowerInvariant() -replace '-feira$', ''
    for ($i = 0; $i -lt $NomesDosDias.Count; $i++) {
        if ((Remover-Acentos $NomesDosDias[$i]) -eq $chave) { return [DayOfWeek]$i }
    }
    throw "Dia inválido: '$Texto'. Use domingo, segunda, terça, quarta, quinta, sexta ou sábado."
}

# "toda sexta", "todo sábado" (o gênero muda no fim de semana)
function Descrever-Dia([DayOfWeek]$Dia) {
    $nome = $NomesDosDias[[int]$Dia]
    if ($Dia -eq [DayOfWeek]::Saturday -or $Dia -eq [DayOfWeek]::Sunday) { "todo $nome" } else { "toda $nome" }
}

# "17:30" -> [TimeSpan] 17:30:00. Formato 24 h; "7:05" também vale.
function Ler-Hora([string]$Texto) {
    if ($Texto -notmatch '^\s*([01]?\d|2[0-3]):([0-5]\d)\s*$') {
        throw "Hora inválida: '$Texto'. Use o formato 24 h, HH:mm (ex.: 17:30)."
    }
    New-Object TimeSpan ([int]$Matches[1]), ([int]$Matches[2]), 0
}

# Põe um argumento entre aspas para a linha de comando do Windows.
# Regra do Windows: a barra invertida só é especial quando vem antes de uma aspa.
# Por isso "C:\" quebraria: o \" final vira uma aspa literal e a aspa de
# fechamento some. Dobrar as barras do fim resolve ("C:\\" -> C:\).
function Citar-ArgumentoWindows([string]$Valor) {
    if ($Valor.Contains('"')) { throw "Caminho com aspas não é suportado: $Valor" }
    $barrasDoFim = ''
    if ($Valor -match '(\\+)$') { $barrasDoFim = $Matches[1] }
    '"' + $Valor + $barrasDoFim + '"'
}

# Argumentos que a tarefa passa ao PowerShell. Sempre explícita sobre o modo:
# -Simular ou -Executar, nunca "o padrão", para ninguém ter surpresa ao ler a tarefa.
function Montar-Argumentos {
    param(
        [Parameter(Mandatory = $true)][string]$Script,
        [Parameter(Mandatory = $true)][string]$Pasta,
        [switch]$Executar,
        [switch]$SemVersoes
    )
    $partes = @(
        '-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-WindowStyle', 'Hidden',
        '-File', (Citar-ArgumentoWindows $Script),
        '-Pasta', (Citar-ArgumentoWindows $Pasta)
    )
    if ($Executar) { $partes += '-Executar' } else { $partes += '-Simular' }
    if ($SemVersoes) { $partes += '-SemVersoes' }
    $partes -join ' '
}

# O organizador move tudo o que está solto na raiz da pasta, inclusive pastas.
# Se o próprio script estiver lá dentro (o caso típico: baixou o .zip do GitHub e
# extraiu em Downloads), a primeira execução o move e a tarefa quebra na semana seguinte.
function Testar-DentroDaPasta([string]$Caminho, [string]$Pasta) {
    $sep = [IO.Path]::DirectorySeparatorChar
    $c = $Caminho.TrimEnd('\', '/') + $sep
    $p = $Pasta.TrimEnd('\', '/') + $sep
    $comparacao = [StringComparison]::Ordinal
    if ($sep -eq '\') { $comparacao = [StringComparison]::OrdinalIgnoreCase }   # Windows não diferencia maiúsculas
    $c.StartsWith($p, $comparacao)
}

function Obter-PowerShell {
    if ($PSVersionTable.PSEdition -eq 'Core') { Join-Path $PSHOME 'pwsh.exe' } else { Join-Path $PSHOME 'powershell.exe' }
}

function Registrar-Tarefa {
    param(
        [string]$Nome, [string]$Executavel, [string]$Argumentos, [string]$DiretorioTrabalho,
        [DayOfWeek]$Dia, [TimeSpan]$Hora, [string]$Descricao
    )
    $acao = New-ScheduledTaskAction -Execute $Executavel -Argument $Argumentos -WorkingDirectory $DiretorioTrabalho
    $gatilho = New-ScheduledTaskTrigger -Weekly -WeeksInterval 1 -DaysOfWeek $Dia -At ([datetime]::Today.Add($Hora))
    # StartWhenAvailable: notebook desligado na sexta às 17:30 roda quando ligar.
    # IgnoreNew: se uma execução ainda estiver rodando, a próxima não começa por cima.
    $config = New-ScheduledTaskSettingsSet -StartWhenAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries `
        -ExecutionTimeLimit (New-TimeSpan -Hours 1) -MultipleInstances IgnoreNew
    # Interactive + Limited: roda como você, só com você logado, sem senha guardada e sem elevação.
    $usuario = [Security.Principal.WindowsIdentity]::GetCurrent().Name
    $principal = New-ScheduledTaskPrincipal -UserId $usuario -LogonType Interactive -RunLevel Limited
    Register-ScheduledTask -TaskPath $CaminhoTarefa -TaskName $Nome -Action $acao -Trigger $gatilho `
        -Settings $config -Principal $principal -Description $Descricao -Force
}

# Carregado com ". .\Agendar-Organizador.ps1" (como fazem os testes): só as funções.
if ($MyInvocation.InvocationName -eq '.') { return }

# ============================================================================
#  EXECUÇÃO
# ============================================================================
$ehWindows = ($PSVersionTable.PSEdition -ne 'Core') -or $IsWindows

$diaSemana = ConverterPara-DiaDaSemana $Dia
$horario = Ler-Hora $Hora

$organizador = Join-Path $PSScriptRoot 'Organizar-Downloads.ps1'
if (-not (Test-Path -LiteralPath $organizador -PathType Leaf)) {
    throw "Não encontrei $organizador. Deixe Agendar-Organizador.ps1 na mesma pasta do Organizar-Downloads.ps1."
}
if (-not (Test-Path -LiteralPath $Pasta -PathType Container)) { throw "A pasta a organizar não existe: $Pasta" }
$Pasta = (Resolve-Path -LiteralPath $Pasta).Path
if (Testar-DentroDaPasta $PSScriptRoot $Pasta) {
    throw ("Os scripts estão dentro da pasta que será organizada ($PSScriptRoot). " +
        "A primeira execução os moveria e a tarefa pararia de funcionar. " +
        "Copie a pasta do organizador para outro lugar (ex.: Documentos\Scripts) e agende de lá.")
}

if (-not $ehWindows) {
    throw 'O Agendador de Tarefas só existe no Windows.'
}

$argumentos = Montar-Argumentos -Script $organizador -Pasta $Pasta -Executar:$Executar -SemVersoes:$SemVersoes
$executavel = Obter-PowerShell
$modo = 'SIMULAÇÃO (só gera o plano e o relatório; nada é movido)'
if ($Executar) { $modo = 'EXECUÇÃO (move os arquivos; cada execução grava um Desfazer.ps1)' }
$quando = '{0} às {1:hh\:mm}' -f (Descrever-Dia $diaSemana), $horario
$descricao = "Organizar-Downloads: $quando. Modo: $modo. Pasta: $Pasta"

if (-not $PSCmdlet.ShouldProcess("$CaminhoTarefa$NomeTarefa ($quando)", 'Agendar o organizador')) {
    Write-Host "Comando da tarefa: `"$executavel`" $argumentos"
    return
}

if ($Executar) {
    Write-Warning 'A tarefa vai MOVER arquivos sem perguntar. Rode antes uma simulação e confira o relatório.'
}
Registrar-Tarefa -Nome $NomeTarefa -Executavel $executavel -Argumentos $argumentos -DiretorioTrabalho $PSScriptRoot `
    -Dia $diaSemana -Hora $horario -Descricao $descricao | Out-Null
$info = Get-ScheduledTaskInfo -TaskPath $CaminhoTarefa -TaskName $NomeTarefa

Write-Host ''
Write-Host "Tarefa agendada: $CaminhoTarefa$NomeTarefa" -ForegroundColor Green
Write-Host "  Quando:  $quando (se o computador estiver desligado, roda assim que ligar)"
Write-Host "  Modo:    $modo"
Write-Host "  Pasta:   $Pasta"
Write-Host ('  Próxima: {0:dd/MM/yyyy HH:mm}' -f $info.NextRunTime)
Write-Host '  Relatórios e logs ficam em _Organização, dentro da pasta organizada.'
