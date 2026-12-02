# Testes das regras em JSON do Organizar-Downloads.ps1 (sem dependências).
# Uso: pwsh ./tests/Testar-Regras.ps1     (ou: powershell -File .\tests\Testar-Regras.ps1)
# Sai com código 1 se qualquer verificação falhar.

$ErrorActionPreference = 'Stop'
$raiz   = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$script = Join-Path $raiz 'Organizar-Downloads.ps1'
$falhas = 0
$sep    = [IO.Path]::DirectorySeparatorChar
$utf8   = New-Object System.Text.UTF8Encoding($false)

function Ok([bool]$cond, [string]$msg) {
    if ($cond) { Write-Host "  [ok]    $msg" -ForegroundColor Green }
    else       { Write-Host "  [FALHA] $msg" -ForegroundColor Red; $script:falhas++ }
}
function Nova-Pasta {
    $p = Join-Path ([IO.Path]::GetTempPath()) ("org-regras-" + [guid]::NewGuid().ToString('N').Substring(0, 8))
    New-Item -ItemType Directory -Path $p | Out-Null
    return $p
}
function Escrever([string]$base, [string]$nome, [string]$conteudo) {
    [IO.File]::WriteAllText((Join-Path $base ($nome -replace '[\\/]', $sep)), $conteudo, $utf8)
}
function Rel([string]$base, [string]$r) { Join-Path $base ($r -replace '\\', $sep) }
function Plano([string]$base) {
    $csv = Get-ChildItem -LiteralPath (Join-Path $base '_Organização') -Filter 'plano-simulacao-*.csv' | Select-Object -First 1
    @(Import-Csv -LiteralPath $csv.FullName -Delimiter ';')
}
# Roda o script e devolve a mensagem do erro (ou $null se não lançou).
function Erro-Ao-Rodar([string]$base, [string]$json) {
    $arq = Join-Path $base 'teste-regras.json'
    [IO.File]::WriteAllText($arq, $json, $utf8)
    try { & $script -Pasta $base -ArquivoRegras $arq *> $null; return $null }
    catch { return $_.Exception.Message }
    finally { Remove-Item -LiteralPath $arq -Force }
}

# ---------------------------------------------------------------- 1. prioridade e classificação
Write-Host "`n1. Regras do JSON vêm antes das genéricas"
$base = Nova-Pasta
Escrever $base 'nf-1234.pdf'          'NF'
Escrever $base 'Nota Fiscal março.pdf' 'NF2'      # acento e maiúsculas
Escrever $base 'planta-baixa.DWG'     'CAD'       # extensão em maiúsculas
Escrever $base 'manual.pdf'           'PDF'       # continua na regra genérica
Escrever $base 'importante-leia.txt'  'FICA'      # ignorado
Escrever $base 'sem-tipo.xyz'         'XYZ'
New-Item -ItemType Directory -Path (Join-Path $base 'em-andamento') | Out-Null
New-Item -ItemType Directory -Path (Join-Path $base '_Organização') | Out-Null
Escrever $base '_Organização/regras.json' @'
{
  "$schema": "../regras.schema.json",
  "versao": 1,
  "regras": [
    { "padrao": "nota.?fiscal|^nf[-_ ]", "destino": "Financeiro/Notas fiscais", "descricao": "Notas fiscais" },
    { "extensoes": [".dwg", "dxf"], "destino": "Projetos\\CAD" }
  ],
  "ignorar": ["^importante", "^em-andamento$"]
}
'@

& $script -Pasta $base *> $null      # sem -ArquivoRegras: usa _Organização/regras.json
$plano = Plano $base
$dest = @{}; $motivo = @{}
foreach ($l in $plano) { $dest[$l.Item] = $l.Destino; $motivo[$l.Item] = $l.Motivo }
Ok ($dest['nf-1234.pdf'] -eq 'Financeiro\Notas fiscais') 'regra do JSON vence a genérica de PDF'
Ok ($dest['Nota Fiscal março.pdf'] -eq 'Financeiro\Notas fiscais') 'padrão casa sem acento e sem diferenciar maiúsculas'
Ok ($dest['planta-baixa.DWG'] -eq 'Projetos\CAD') 'extensões com ou sem ponto, em qualquer caixa'
Ok ($dest['manual.pdf'] -eq 'Documentos\PDF') 'o que não casa com o JSON segue as regras genéricas'
Ok ($dest['sem-tipo.xyz'] -eq '_Revisar (sem categoria)') 'sem regra continua indo para revisão'
Ok (-not $dest.ContainsKey('importante-leia.txt')) '"ignorar" deixa o arquivo fora do plano'
Ok (-not $dest.ContainsKey('em-andamento')) '"ignorar" vale também para pastas soltas'
Ok ($motivo['nf-1234.pdf'] -eq 'regra do JSON #1: Notas fiscais') 'motivo cita a regra e a descrição'
Ok ($motivo['planta-baixa.DWG'] -eq 'regra do JSON #2: extensões .dwg, .dxf') 'sem descrição, o motivo lista as extensões'
Ok ($motivo['sem-tipo.xyz'] -eq 'nenhuma regra reconheceu o nome') 'motivo explica o sem categoria'
$html = [IO.File]::ReadAllText((Get-ChildItem -LiteralPath (Join-Path $base '_Organização') -Filter 'plano-simulacao-*.html')[0].FullName)
Ok ($html.Contains('regra do JSON #1: Notas fiscais')) 'motivo aparece no relatório HTML'

& $script -Pasta $base -Executar *> $null
Ok (Test-Path -LiteralPath (Rel $base 'Financeiro\Notas fiscais\nf-1234.pdf')) 'execução cria a subpasta do destino'
Ok (Test-Path -LiteralPath (Rel $base 'Projetos\CAD\planta-baixa.DWG')) 'execução move para o destino com barra invertida'
Ok (Test-Path -LiteralPath (Join-Path $base 'importante-leia.txt')) 'item ignorado continua na raiz'
Ok (Test-Path -LiteralPath (Join-Path $base 'em-andamento')) 'pasta ignorada continua na raiz'
Ok (Test-Path -LiteralPath (Rel $base '_Organização\regras.json')) 'o arquivo de regras não é movido'
$antes = @(Get-ChildItem -LiteralPath $base -Recurse -Force | ForEach-Object FullName | Sort-Object)
& $script -Pasta $base -Executar *> $null
$depois = @(Get-ChildItem -LiteralPath $base -Recurse -Force | Where-Object { $_.FullName -notlike '*_Organização*' } | ForEach-Object FullName | Sort-Object)
Ok ((Compare-Object @($antes | Where-Object { $_ -notlike '*_Organização*' }) $depois) -eq $null) 'rodar de novo não move as pastas de destino do JSON'
Remove-Item -LiteralPath $base -Recurse -Force

# ---------------------------------------------------------------- 2. arquivo explícito
Write-Host "`n2. -ArquivoRegras"
$base = Nova-Pasta
Escrever $base 'livro.epub' 'EPUB'
$lancou = $false
try { & $script -Pasta $base -ArquivoRegras (Join-Path $base 'nao-existe.json') *> $null } catch { $lancou = $true }
Ok $lancou 'arquivo de regras inexistente é recusado'
& $script -Pasta $base -ArquivoRegras (Join-Path $raiz 'exemplos/regras.json') *> $null
Ok ((Plano $base)[0].Destino -eq 'Livros') 'exemplos/regras.json é válido e funciona'
Remove-Item -LiteralPath $base -Recurse -Force

# Arquivo de regras solto na própria pasta: não pode ser organizado junto.
$base = Nova-Pasta
Escrever $base 'minhas-regras.json' '{ "versao": 1, "regras": [] }'
Escrever $base 'foto.jpg' 'JPG'
& $script -Pasta $base -ArquivoRegras (Join-Path $base 'minhas-regras.json') -Executar *> $null
Ok (Test-Path -LiteralPath (Join-Path $base 'minhas-regras.json')) 'arquivo de regras na raiz não vai para "Código"'
Remove-Item -LiteralPath $base -Recurse -Force

# ---------------------------------------------------------------- 3. validação
Write-Host "`n3. Arquivo inválido nunca move nada"
$base = Nova-Pasta
Escrever $base 'foto.jpg' 'JPG'
$casos = [ordered]@{
    'JSON malformado'            = @('{ "versao": 1, "regras": [ ', 'não é um JSON válido')
    'lista em vez de objeto'     = @('[]', 'precisa ser um objeto JSON')
    'versão errada'              = @('{ "versao": 2, "regras": [] }', '"versao" precisa ser 1')
    'falta "regras"'             = @('{ "versao": 1 }', 'falta a lista "regras"')
    'chave desconhecida na raiz' = @('{ "versao": 1, "regras": [], "regra": [] }', 'chave desconhecida na raiz: "regra"')
    'chave com erro de digitação'= @('{ "versao": 1, "regras": [ { "padrao": "a", "destno": "X" } ] }', 'chave desconhecida "destno"')
    'padrão e extensões juntos'  = @('{ "versao": 1, "regras": [ { "padrao": "a", "extensoes": ["b"], "destino": "X" } ] }', 'exatamente um dos dois')
    'regex inválida'             = @('{ "versao": 1, "regras": [ { "padrao": "([a-", "destino": "X" } ] }', 'expressão regular válida')
    'extensões vazias'           = @('{ "versao": 1, "regras": [ { "extensoes": [], "destino": "X" } ] }', 'pelo menos uma extensão')
    'extensão com curinga'       = @('{ "versao": 1, "regras": [ { "extensoes": ["p*f"], "destino": "X" } ] }', 'extensão inválida')
    'destino absoluto (Windows)' = @('{ "versao": 1, "regras": [ { "padrao": "a", "destino": "C:\\Windows" } ] }', 'precisa ser relativo')
    'destino absoluto (Unix)'    = @('{ "versao": 1, "regras": [ { "padrao": "a", "destino": "/etc" } ] }', 'precisa ser relativo')
    'destino com ..'             = @('{ "versao": 1, "regras": [ { "padrao": "a", "destino": "Docs/../../fora" } ] }', 'não pode usar . ou ..')
    'destino com caractere ruim' = @('{ "versao": 1, "regras": [ { "padrao": "a", "destino": "Docs?" } ] }', 'caractere proibido')
    'destino terminando em ponto'= @('{ "versao": 1, "regras": [ { "padrao": "a", "destino": "Docs." } ] }', 'terminar em ponto')
    'destino _Organização'       = @('{ "versao": 1, "regras": [ { "padrao": "a", "destino": "_Organização/x" } ] }', 'pasta de logs')
    'ignorar inválido'           = @('{ "versao": 1, "regras": [], "ignorar": ["("] }', 'ignorar #1')
}
foreach ($k in $casos.Keys) {
    $msg = Erro-Ao-Rodar $base $casos[$k][0]
    Ok ($null -ne $msg -and $msg.Contains($casos[$k][1])) "recusa: $k"
}
# Vários erros num arquivo só: todos aparecem de uma vez.
$msg = Erro-Ao-Rodar $base '{ "versao": 1, "regras": [ { "padrao": "(", "destino": "X" }, { "padrao": "a", "destino": "../y" } ] }'
Ok ($null -ne $msg -and $msg.Contains('regra #1') -and $msg.Contains('regra #2') -and $msg.Contains('2 erro(s)')) 'lista todos os erros de uma vez'
Ok (Test-Path -LiteralPath (Join-Path $base 'foto.jpg')) 'nenhum arquivo foi movido'
Ok (-not (Test-Path -LiteralPath (Join-Path $base '_Organização'))) 'nem a pasta de logs foi criada'
Remove-Item -LiteralPath $base -Recurse -Force

# ---------------------------------------------------------------- fim
Write-Host ""
if ($falhas -gt 0) { Write-Host "$falhas verificação(ões) falharam." -ForegroundColor Red; exit 1 }
Write-Host "Todos os testes de regras passaram." -ForegroundColor Green
exit 0
