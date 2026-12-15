# Testes do Agendar-Organizador.ps1 (sem dependências).
# Uso: pwsh ./tests/Testar-Agendamento.ps1     (ou: powershell -File .\tests\Testar-Agendamento.ps1)
#
# 1. Em qualquer sistema: as regras puras (dia, hora, aspas, crontab, resultados).
# 2. No Linux e no macOS: a saída de -Cron e as recusas.
# 3. No Windows: registra uma tarefa DE VERDADE no Agendador, roda, confere e remove.
# Sai com código 1 se qualquer verificação falhar.

$ErrorActionPreference = 'Stop'
$raiz    = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$script  = Join-Path $raiz 'Agendar-Organizador.ps1'
$base    = Join-Path ([IO.Path]::GetTempPath()) ("agenda-teste-" + [guid]::NewGuid().ToString('N').Substring(0, 8))
New-Item -ItemType Directory -Path $base | Out-Null
$falhas  = 0
$ehWindows = ($PSVersionTable.PSEdition -ne 'Core') -or $IsWindows

function Ok([bool]$cond, [string]$msg) {
    if ($cond) { Write-Host "  [ok]    $msg" -ForegroundColor Green }
    else       { Write-Host "  [FALHA] $msg" -ForegroundColor Red; $script:falhas++ }
}
# Mensagem do erro, ou $null se não houve erro.
function Erro([scriptblock]$bloco) {
    try { & $bloco *> $null; return $null } catch { return $_.Exception.Message }
}
# Roda o script e devolve tudo o que ele escreveu (Write-Host inclusive) como texto.
function Saida([hashtable]$parametros) {
    & $script @parametros *>&1 | Out-String
}

# Carrega só as funções (o script para antes da parte que executa).
. $script

try {
# ---------------------------------------------------------------- 1. regras
Write-Host "1. Regras (dia, hora, aspas, crontab)"
Ok ((ConverterPara-DiaDaSemana 'sexta') -eq [DayOfWeek]::Friday)          'sexta -> Friday'
Ok ((ConverterPara-DiaDaSemana 'Terça-feira') -eq [DayOfWeek]::Tuesday)   'Terça-feira (acento, maiúscula, -feira) -> Tuesday'
Ok ((ConverterPara-DiaDaSemana ' SABADO ') -eq [DayOfWeek]::Saturday)     'SABADO sem acento e com espaços -> Saturday'
$nfd = 'sa' + [char]0x0301 + 'bado'                                        # "sábado" decomposto (NFD)
Ok ((ConverterPara-DiaDaSemana $nfd) -eq [DayOfWeek]::Saturday)           'sábado em NFD -> Saturday'
Ok ((ConverterPara-DiaDaSemana 'domingo') -eq [DayOfWeek]::Sunday)        'domingo -> Sunday (0, como no cron)'
Ok ((Erro { ConverterPara-DiaDaSemana 'friday' }) -like 'Dia inválido*')  'dia em inglês é recusado com mensagem clara'
Ok ((Descrever-Dia Friday) -eq 'toda sexta')                              'toda sexta'
Ok ((Descrever-Dia Sunday) -eq 'todo domingo')                            'todo domingo (gênero do fim de semana)'

Ok ((Ler-Hora '17:30') -eq (New-TimeSpan -Hours 17 -Minutes 30))          '17:30'
Ok ((Ler-Hora '7:05') -eq (New-TimeSpan -Hours 7 -Minutes 5))             '7:05 sem zero à esquerda'
Ok ((Ler-Hora '00:00') -eq [TimeSpan]::Zero)                              '00:00 (meia-noite)'
Ok ((Ler-Hora '23:59') -eq (New-TimeSpan -Hours 23 -Minutes 59))          '23:59'
foreach ($ruim in @('24:00', '12:60', '17h30', '5 PM', '17', '')) {
    Ok ((Erro { Ler-Hora $ruim }) -like 'Hora inválida*') "hora '$ruim' é recusada"
}

Ok ((Citar-ArgumentoWindows 'C:\Users\Ana Maria\Downloads') -eq '"C:\Users\Ana Maria\Downloads"') 'caminho com espaço vai entre aspas'
Ok ((Citar-ArgumentoWindows 'C:\') -eq '"C:\\"')                          'C:\ vira "C:\\" (a barra não escapa a aspa)'
Ok ((Citar-ArgumentoWindows '\\servidor\share\') -eq '"\\servidor\share\\"') 'compartilhamento com barra no fim'
Ok ((Erro { Citar-ArgumentoWindows 'C:\a"b' }) -like '*aspas*')           'caminho com aspas é recusado'

$a = Montar-Argumentos -Script 'C:\Scripts\Organizar-Downloads.ps1' -Pasta 'D:\Meus Downloads'
Ok ($a -match '-File "C:\\Scripts\\Organizar-Downloads\.ps1"')            'argumentos: -File com o script entre aspas'
Ok ($a -match '-Pasta "D:\\Meus Downloads"')                              'argumentos: -Pasta entre aspas'
Ok ($a -match '-Simular$' -and $a -notmatch '-Executar')                  'sem -Executar a tarefa é explícita: -Simular'
Ok ($a -match '-NoProfile' -and $a -match '-NonInteractive' -and $a -match '-WindowStyle Hidden') 'sem perfil, sem perguntas, janela oculta'
$a = Montar-Argumentos -Script 'C:\s.ps1' -Pasta 'D:\d' -Executar -SemVersoes
Ok ($a -match '-Executar -SemVersoes$' -and $a -notmatch '-Simular')      'com -Executar e -SemVersoes'

$sep = [IO.Path]::DirectorySeparatorChar
$pastaDown = Join-Path $base 'Downloads'
Ok (Testar-DentroDaPasta $pastaDown $pastaDown)                           'script na própria pasta organizada é detectado'
Ok (Testar-DentroDaPasta (Join-Path $pastaDown 'organizador-main') $pastaDown) 'script extraído do .zip dentro de Downloads é detectado'
Ok (-not (Testar-DentroDaPasta "$pastaDown-antigos" $pastaDown))          'pasta "Downloads-antigos" NÃO é confundida com "Downloads"'
Ok (-not (Testar-DentroDaPasta (Join-Path $base 'Scripts') $pastaDown))   'script em outra pasta é aceito'
if ($sep -eq '\') {
    Ok (Testar-DentroDaPasta 'c:\users\ana\downloads\org' 'C:\Users\Ana\Downloads') 'no Windows a comparação ignora maiúsculas'
}

$c = Montar-LinhaCron -Dia Sunday -Hora (Ler-Hora '20:05') -Executavel '/opt/microsoft/powershell/7/pwsh' `
    -Script '/home/ana/bin/Organizar-Downloads.ps1' -Pasta "/home/ana/Down 100% d'ela"
Ok ($c.StartsWith('5 20 * * 0 '))                                         'crontab: minuto, hora e domingo = 0'
Ok ($c -like "* '/opt/microsoft/powershell/7/pwsh' -NoProfile *")         'crontab: pwsh com caminho completo'
Ok ($c -like "*-Pasta '/home/ana/Down 100\% d'\''ela' -Simular")          'crontab: aspas do sh, apóstrofo e % escapados, -Simular'
$c = Montar-LinhaCron -Dia Saturday -Hora (Ler-Hora '7:00') -Executavel '/usr/bin/pwsh' -Script '/s.ps1' -Pasta '/d' -Executar
Ok ($c -like '0 7 * * 6 *-Executar')                                      'crontab: sábado = 6, com -Executar'

Ok ((Descrever-Resultado 0) -eq 'sucesso')                                'resultado 0 = sucesso'
Ok ((Descrever-Resultado 267011) -eq 'ainda não rodou')                   'resultado 0x41303 = ainda não rodou'
Ok ((Descrever-Resultado 2147946720) -like 'recusada*')                   'resultado 0x800710E0 (positivo, como vem do Agendador)'
Ok ((Descrever-Resultado 5) -eq 'erro 0x00000005')                        'código desconhecido aparece em hexadecimal'
Ok ((Formatar-Data ([datetime]'1999-11-30')) -eq 'nunca')                 'data "nunca" do Agendador'
Ok ((Formatar-Data ([datetime]'2026-12-18 17:30')) -eq '18/12/2026 17:30') 'data no formato brasileiro'

# ---------------------------------------------------------------- 2/3. por sistema
$pasta = Join-Path $base 'Downloads'
New-Item -ItemType Directory -Path $pasta | Out-Null
[IO.File]::WriteAllText((Join-Path $pasta 'contrato.pdf'), 'PDF')
[IO.File]::WriteAllText((Join-Path $pasta 'foto.jpg'), 'JPG')

if (-not $ehWindows) {
    Write-Host "2. Linux/macOS: -Cron"
    $s = Saida @{ Cron = $true; Pasta = $pasta; Dia = 'quarta'; Hora = '12:15' }
    $linha = ($s -split "`r?`n" | Where-Object { $_ -match '^\d' } | Select-Object -First 1)
    Ok ($linha -like '15 12 * * 3 *')                                     '-Cron mostra a linha com o dia e a hora'
    Ok ($linha -like "*-Pasta '$pasta' -Simular")                         '-Cron usa a pasta resolvida e simula por padrão'
    Ok ($s -match 'crontab -e')                                           '-Cron explica como instalar'
    Ok ((Erro { & $script -Pasta $pasta }) -like '*só existe no Windows*-Cron*') 'sem -Cron, explica que o Agendador é do Windows'
    Ok ((Erro { & $script -Cron -Pasta (Join-Path $base 'nao-existe') }) -like '*não existe*') 'pasta inexistente é recusada'
    Ok ((Erro { & $script -Cron -Pasta $raiz }) -like '*dentro da pasta que será organizada*') 'scripts dentro da pasta organizada: recusado'
    Ok ((Erro { & $script -Cron -Pasta $pasta -Dia 'sextou' }) -like 'Dia inválido*') 'dia inválido chega ao usuário'
    Ok ((Erro { & $script -Cron -Status }) -ne $null)                     '-Cron com -Status é recusado'
}
else {
    Write-Host "3. Windows: tarefa de verdade no Agendador"
    $nome = 'Teste-' + [guid]::NewGuid().ToString('N').Substring(0, 8)
    $caminho = '\Organizador de Downloads\'
    function Tarefa { Get-ScheduledTask -TaskPath $caminho -TaskName $nome -ErrorAction SilentlyContinue }

    # Aspas na linha de comando: o que o Windows entrega ao script é o que montamos?
    $eco = Join-Path $base 'eco.ps1'
    [IO.File]::WriteAllText($eco, 'param([string]$Pasta, [switch]$Simular) [IO.File]::WriteAllText($env:ECO_SAIDA, "$Pasta|$Simular")')
    $exe = Obter-PowerShell
    foreach ($p in @('C:\', (Join-Path $base 'com espaço'))) {
        $env:ECO_SAIDA = Join-Path $base 'eco.txt'
        $argsEco = (Montar-Argumentos -Script $eco -Pasta $p) -replace '-WindowStyle Hidden ', ''
        Start-Process -FilePath $exe -ArgumentList $argsEco -Wait -NoNewWindow
        Ok ([IO.File]::ReadAllText($env:ECO_SAIDA) -eq "$p|True") "o Windows entrega '$p' intacto ao script"
    }

    Ok ((Erro { & $script -Cron -Pasta $pasta }) -like '*No Windows, rode sem -Cron*') '-Cron no Windows é recusado'
    Ok ((Erro { & $script -Pasta $raiz -NomeTarefa $nome }) -like '*dentro da pasta que será organizada*') 'scripts dentro da pasta organizada: recusado'

    $s = Saida @{ Pasta = $pasta; NomeTarefa = $nome; WhatIf = $true }
    Ok ($null -eq (Tarefa) -and $s -match '-Simular')                     '-WhatIf mostra o comando e não agenda'

    $s = Saida @{ Pasta = $pasta; NomeTarefa = $nome; Dia = 'terça-feira'; Hora = '07:05' }
    $t = Tarefa
    Ok ($null -ne $t -and $s -match 'Tarefa agendada')                    'tarefa criada'
    Ok ($s -match 'toda terça às 07:05')                                  'resumo em português'
    Ok ($t.Triggers[0].DaysOfWeek -eq 4)                                  'gatilho semanal na terça (bit 4)'
    Ok ($t.Triggers[0].StartBoundary -match 'T07:05:00')                  'gatilho às 07:05'
    Ok ($t.Actions[0].Arguments -match '-Simular$')                       'a tarefa só simula'
    Ok ($t.Actions[0].Arguments -like "*-Pasta `"$pasta`"*")              'a tarefa aponta para a pasta certa'
    Ok (Test-Path -LiteralPath $t.Actions[0].Execute)                     'o executável do PowerShell existe'
    Ok ($t.Principal.RunLevel -eq 'Limited' -and $t.Principal.LogonType -eq 'Interactive') 'sem elevação e sem senha guardada'
    Ok ($t.Settings.StartWhenAvailable -and $t.Settings.MultipleInstances -eq 'IgnoreNew') 'roda ao ligar e não sobrepõe execuções'
    Ok ($t.Settings.ExecutionTimeLimit -eq 'PT1H')                        'tempo limite de 1 hora'

    $s = Saida @{ Status = $true; NomeTarefa = $nome }
    Ok ($s -match 'ainda não rodou' -and $s -match 'Próxima execução: \d\d/\d\d/\d{4}') '-Status antes da primeira execução'

    # Roda a tarefa agora e espera terminar
    Start-ScheduledTask -TaskPath $caminho -TaskName $nome
    $limite = (Get-Date).AddSeconds(90)
    do {
        Start-Sleep -Seconds 2
        $info = Get-ScheduledTaskInfo -TaskPath $caminho -TaskName $nome
    } while (((Tarefa).State -eq 'Running' -or $info.LastTaskResult -eq 267011) -and (Get-Date) -lt $limite)
    $info = Get-ScheduledTaskInfo -TaskPath $caminho -TaskName $nome
    Ok ($info.LastTaskResult -eq 0)                                       "a tarefa rodou com sucesso (resultado $($info.LastTaskResult))"
    $planos = @(Get-ChildItem -LiteralPath (Join-Path $pasta '_Organização') -Filter 'plano-simulacao-*.html' -ErrorAction SilentlyContinue)
    Ok ($planos.Count -eq 1)                                              'a execução agendada gerou o relatório da simulação'
    Ok ((Test-Path (Join-Path $pasta 'contrato.pdf')) -and (Test-Path (Join-Path $pasta 'foto.jpg'))) 'em simulação nada foi movido'
    $s = Saida @{ Status = $true; NomeTarefa = $nome }
    Ok ($s -match 'Último resultado: sucesso')                            '-Status mostra o sucesso'

    $s = Saida @{ Pasta = $pasta; NomeTarefa = $nome; Dia = 'sábado'; Hora = '23:59'; Executar = $true }
    $t = Tarefa
    Ok ($s -match 'Tarefa atualizada')                                    'agendar de novo atualiza'
    Ok (@(Get-ScheduledTask -TaskPath $caminho | Where-Object TaskName -eq $nome).Count -eq 1) 'continua uma tarefa só'
    Ok ($t.Triggers[0].DaysOfWeek -eq 64 -and $t.Triggers[0].StartBoundary -match 'T23:59:00') 'novo dia e hora (sábado, 23:59)'
    Ok ($t.Actions[0].Arguments -match '-Executar$' -and $t.Actions[0].Arguments -notmatch '-Simular') 'agora com -Executar'

    $s = Saida @{ Remover = $true; NomeTarefa = $nome }
    Ok ($null -eq (Tarefa) -and $s -match 'Tarefa removida')              '-Remover apaga a tarefa'
    $s = Saida @{ Remover = $true; NomeTarefa = $nome }
    Ok ($s -match 'Nada a remover')                                       '-Remover de novo não dá erro'
    $global:LASTEXITCODE = 0
    $s = Saida @{ Status = $true; NomeTarefa = $nome }
    Ok ($s -match 'Nenhuma tarefa' -and $LASTEXITCODE -eq 1)              '-Status sem tarefa sai com 1'
}
}
finally {
    if ($ehWindows -and $nome) {
        Unregister-ScheduledTask -TaskPath '\Organizador de Downloads\' -TaskName $nome -Confirm:$false -ErrorAction SilentlyContinue
    }
    Remove-Item -LiteralPath $base -Recurse -Force -ErrorAction SilentlyContinue
}

Write-Host ""
if ($falhas -gt 0) { Write-Host "$falhas verificação(ões) falharam" -ForegroundColor Red; exit 1 }
Write-Host "Todos os testes do agendamento passaram." -ForegroundColor Green
# Saída explícita: o último -Status deixou $LASTEXITCODE = 1 de propósito, e o
# executor do GitHub Actions (e quem chama via powershell -File) usaria esse valor.
exit 0
