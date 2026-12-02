<#
.SYNOPSIS
    Organiza a pasta Downloads em categorias, separa duplicatas e versões antigas — sem apagar nada.

.DESCRIPTION
    Organizar-Downloads lê os itens soltos na raiz de uma pasta (por padrão, a sua Downloads)
    e move cada um para uma categoria pelo tipo e pelo nome do arquivo.

    - Simulação por padrão: mostra e grava o plano; só move com -Executar.
    - Nunca apaga: duplicatas idênticas (mesmo SHA-256) e arquivos vazios vão para "_Revisar e apagar".
    - Versões: "relatorio-v2.pdf" e "relatorio-v3.pdf" -> fica a v3, a v2 vai para "Versões antigas".
    - Desfazer: cada execução grava um log CSV e um script que devolve tudo para o lugar.
    - Idempotente: rodar de novo só mexe no que chegou depois.
    - Funciona no Windows PowerShell 5.1 e no PowerShell 7 (Windows, Linux, macOS).

.PARAMETER Pasta
    Pasta a organizar. Padrão: Downloads do usuário.

.PARAMETER Simular
    Só simula (é o padrão). Existe para deixar a intenção explícita em atalhos e
    tarefas agendadas. Não pode ser usado junto com -Executar.

.PARAMETER Executar
    Sem ele, nada é movido (simulação).

.PARAMETER AbrirRelatorio
    Abre o relatório HTML no navegador padrão ao terminar.

.PARAMETER SemVersoes
    Não separa versões antigas (mantém v1, v2, v3... lado a lado).

.PARAMETER ArquivoRegras
    Arquivo JSON com regras pessoais. Padrão: "_Organização\regras.json" dentro da
    pasta organizada, se existir. As regras do JSON vêm antes de todas as outras.
    Um arquivo inválido interrompe o script antes de mover qualquer coisa.

.EXAMPLE
    .\Organizar-Downloads.ps1                 # simulação
    .\Organizar-Downloads.ps1 -Simular -AbrirRelatorio   # simula e abre o relatório
    .\Organizar-Downloads.ps1 -Executar       # organiza de verdade
    .\Organizar-Downloads.ps1 -ArquivoRegras .\minhas-regras.json   # usa regras em JSON

.LINK
    https://github.com/Euller-Pinheiro/organizador-downloads
#>
[CmdletBinding()]
param(
    [string]$Pasta = (Join-Path $HOME 'Downloads'),
    [switch]$Simular,
    [switch]$Executar,
    [switch]$SemVersoes,
    [switch]$AbrirRelatorio,
    [string]$ArquivoRegras
)

$ErrorActionPreference = 'Stop'
if ($Simular -and $Executar) {
    throw 'Use -Simular OU -Executar, não os dois. Sem nenhum deles, o padrão é simular.'
}
$Pasta = (Resolve-Path -LiteralPath $Pasta).Path
$PastaLog = Join-Path $Pasta '_Organização'
$Agora = Get-Date -Format 'yyyyMMdd-HHmmss'

# ============================================================================
#  REGRAS
#  Cada regra: expressão regular (sobre o nome do arquivo, sem acentos e sem
#  diferenciar maiúsculas) -> pasta de destino. A primeira que casar vence.
# ============================================================================
# Motivo: o texto que aparece no CSV e no relatório explicando a decisão.
function Nova-Regra([string]$Re, [string]$Dest, [string]$Motivo = 'classificado por tipo/nome') {
    [pscustomobject]@{ Re = $Re; Dest = $Dest; Motivo = $Motivo }
}

# --- SUAS REGRAS: coloque aqui as específicas, elas vêm antes das genéricas.
$RegrasPessoais = @(
    # Nova-Regra 'cliente-acme|acme'          'Clientes\Acme'
    # Nova-Regra '^proposta'                  'Comercial\Propostas'
    # Nova-Regra 'nota.?fiscal|^nf[-_ ]'      'Financeiro\Notas fiscais'
)

foreach ($r in $RegrasPessoais) { $r.Motivo = "regra pessoal do script: $($r.Re)" }

# --- Regras genéricas, por tipo de arquivo
$RegrasGenericas = @(
    (Nova-Regra '^~\$'                                                       '_Revisar e apagar\Temporários do Office'),
    (Nova-Regra '\.(pfx|p12|pem|key|ovpn|kdbx|ppk)$'                         'Sensível - Certificados e Chaves'),
    (Nova-Regra '\.(exe|msi|msix|appx|iso|img|dmg|pkg|deb|rpm|apk)$'         'Instaladores'),
    (Nova-Regra '\.(zip|rar|7z|tar|gz|tgz|bz2|xz)$'                          'Compactados'),
    (Nova-Regra '\.pdf$'                                                     'Documentos\PDF'),
    (Nova-Regra '\.(docx?|odt|rtf|txt|md)$'                                  'Documentos\Texto'),
    (Nova-Regra '\.(xlsx?|ods|csv|tsv)$'                                     'Planilhas'),
    (Nova-Regra '\.(pptx?|odp|key)$'                                         'Apresentações'),
    (Nova-Regra '\.(png|jpe?g|gif|webp|svg|heic|bmp|tiff?|ico)$'             'Imagens'),
    (Nova-Regra '\.(mp4|mov|mkv|webm|avi|wmv)$'                              'Vídeos'),
    (Nova-Regra '\.(mp3|wav|ogg|m4a|flac|aac)$'                              'Áudio'),
    (Nova-Regra '\.(ttf|otf|woff2?)$'                                        'Fontes'),
    (Nova-Regra '\.(py|js|ts|php|ps1|psm1|sh|bat|cmd|sql|html?|css|json|ya?ml|xml|java|c|cpp|cs|go|rb|ipynb)$' 'Código')
)

# ============================================================================
#  REGRAS EM JSON
#  Para quem não quer editar o script: as regras ficam num arquivo à parte,
#  que sobrevive a atualizações do script e pode ser copiado entre máquinas.
#  Tudo é validado ANTES de olhar a pasta: um JSON errado nunca move nada.
# ============================================================================
$ChavesRaiz  = @('$schema', 'versao', 'regras', 'ignorar')
$ChavesRegra = @('padrao', 'extensoes', 'destino', 'descricao')

function Tem-Chave($obj, [string]$nome) { @($obj.PSObject.Properties.Name) -contains $nome }

# Devolve o destino normalizado ("Financeiro\Notas") ou lança com o motivo.
function Validar-Destino([string]$dest) {
    if ([string]::IsNullOrWhiteSpace($dest)) { throw '"destino" está vazio' }
    if ($dest -match '^[A-Za-z]:' -or $dest -match '^[\\/]') {
        throw "destino ""$dest"" precisa ser relativo à pasta organizada (sem C:\ nem / no início)"
    }
    $partes = @($dest -split '[\\/]' | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' })
    foreach ($p in $partes) {
        if ($p -eq '.' -or $p -eq '..') { throw "destino ""$dest"" não pode usar . ou .. (sairia da pasta organizada)" }
        if ($p -match '[<>:"|?*]' -or $p -match '[\x00-\x1f]') { throw "destino ""$dest"" tem caractere proibido em nome de pasta no Windows" }
        if ($p -match '[. ]$') { throw "destino ""$dest"": no Windows, nome de pasta não pode terminar em ponto ou espaço" }
    }
    if ($partes[0] -eq '_Organização') { throw '"_Organização" é a pasta de logs do script e não pode ser destino' }
    return ($partes -join '\')
}

function Ler-RegrasJson([string]$caminho) {
    try { $texto = Get-Content -LiteralPath $caminho -Raw -Encoding UTF8 }
    catch { throw "Não consegui ler o arquivo de regras '$caminho': $($_.Exception.Message)" }
    try { $j = $texto | ConvertFrom-Json }
    catch { throw "O arquivo de regras '$caminho' não é um JSON válido: $($_.Exception.Message)" }
    if ($null -eq $j -or $j -is [array] -or $j -isnot [System.Management.Automation.PSCustomObject]) {
        throw "O arquivo de regras '$caminho' precisa ser um objeto JSON: { ""versao"": 1, ""regras"": [ ... ] }"
    }

    # Junta TODOS os erros antes de lançar: quem edita o arquivo corrige tudo de uma vez.
    $erros = New-Object System.Collections.ArrayList
    foreach ($k in $j.PSObject.Properties.Name) {
        if ($ChavesRaiz -notcontains $k) { [void]$erros.Add("chave desconhecida na raiz: ""$k"" (aceitas: $($ChavesRaiz -join ', '))") }
    }
    if (-not (Tem-Chave $j 'versao') -or "$($j.versao)" -ne '1') { [void]$erros.Add('"versao" precisa ser 1') }
    if (-not (Tem-Chave $j 'regras')) { [void]$erros.Add('falta a lista "regras"') }

    $saida = New-Object System.Collections.ArrayList
    $n = 0
    foreach ($r in @($j.regras)) {
        if ($null -eq $r) { continue }
        $n++
        $quem = "regra #$n"
        if ($r -isnot [System.Management.Automation.PSCustomObject]) { [void]$erros.Add("${quem}: precisa ser um objeto { ""padrao"" ou ""extensoes"", ""destino"" }"); continue }
        foreach ($k in $r.PSObject.Properties.Name) {
            if ($ChavesRegra -notcontains $k) { [void]$erros.Add("${quem}: chave desconhecida ""$k"" (aceitas: $($ChavesRegra -join ', '))") }
        }
        $temPadrao = Tem-Chave $r 'padrao'
        $temExt    = Tem-Chave $r 'extensoes'
        if ($temPadrao -eq $temExt) { [void]$erros.Add("${quem}: use ""padrao"" OU ""extensoes"" (exatamente um dos dois)"); continue }

        $re = $null
        if ($temPadrao) {
            $re = [string]$r.padrao
            if ([string]::IsNullOrWhiteSpace($re)) { [void]$erros.Add("${quem}: ""padrao"" está vazio"); continue }
            try { [void][regex]::new($re) }
            catch {
                $ex = $_.Exception; if ($ex.InnerException) { $ex = $ex.InnerException }   # chamada de método embrulha a exceção
                [void]$erros.Add("${quem}: ""padrao"" não é uma expressão regular válida: $($ex.Message)"); continue
            }
        } else {
            $exts = @($r.extensoes | ForEach-Object { "$_".Trim().TrimStart('.').ToLowerInvariant() } | Where-Object { $_ -ne '' })
            if ($exts.Count -eq 0) { [void]$erros.Add("${quem}: ""extensoes"" precisa ter pelo menos uma extensão"); continue }
            $ruins = @($exts | Where-Object { $_ -notmatch '^[a-z0-9_+-]+(\.[a-z0-9_+-]+)*$' })
            if ($ruins.Count -gt 0) { [void]$erros.Add("${quem}: extensão inválida: $($ruins -join ', ')"); continue }
            # Extensão é texto literal, não regex: "c++" vira "c\+\+".
            $re = '\.(' + (($exts | ForEach-Object { [regex]::Escape($_) }) -join '|') + ')$'
        }
        if (-not (Tem-Chave $r 'destino')) { [void]$erros.Add("${quem}: falta ""destino"""); continue }
        try { $dest = Validar-Destino ([string]$r.destino) }
        catch { [void]$erros.Add("${quem}: $($_.Exception.Message)"); continue }

        # No relatório, a descrição (se houver) explica melhor que a regex.
        $desc = if ((Tem-Chave $r 'descricao') -and -not [string]::IsNullOrWhiteSpace($r.descricao)) { [string]$r.descricao }
                elseif ($temPadrao) { $re } else { 'extensões ' + (($exts | ForEach-Object { ".$_" }) -join ', ') }
        [void]$saida.Add((Nova-Regra $re $dest "regra do JSON #${n}: $desc"))
    }

    # "ignorar": nomes que nunca saem da raiz (ex.: um arquivo que outro programa espera ali).
    $ign = New-Object System.Collections.ArrayList
    if (Tem-Chave $j 'ignorar') {
        $n = 0
        foreach ($p in @($j.ignorar)) {
            $n++
            if ($p -isnot [string] -or [string]::IsNullOrWhiteSpace($p)) { [void]$erros.Add("ignorar #${n}: precisa ser um texto com uma expressão regular"); continue }
            try { [void][regex]::new($p); [void]$ign.Add($p) }
            catch {
                $ex = $_.Exception; if ($ex.InnerException) { $ex = $ex.InnerException }
                [void]$erros.Add("ignorar #${n}: expressão regular inválida: $($ex.Message)")
            }
        }
    }

    if ($erros.Count -gt 0) {
        # Lista na tela, uma linha por erro (a mensagem da exceção pode ser exibida numa linha só).
        Write-Host "Arquivo de regras inválido: $caminho" -ForegroundColor Red
        foreach ($e in $erros) { Write-Host "  - $e" -ForegroundColor Red }
        throw ("Arquivo de regras inválido ('$caminho'), $($erros.Count) erro(s). Nada foi movido. Corrija:`n  - " + ($erros -join "`n  - "))
    }
    $script:IgnorarJson = $ign.ToArray()
    return $saida.ToArray()
}

$RegrasJson = @()
$IgnorarJson = @()
$OrigemRegras = $null
if ($ArquivoRegras) {
    if (-not (Test-Path -LiteralPath $ArquivoRegras -PathType Leaf)) { throw "Arquivo de regras não encontrado: $ArquivoRegras" }
    $OrigemRegras = (Resolve-Path -LiteralPath $ArquivoRegras).Path
} else {
    $padrao = Join-Path $PastaLog 'regras.json'
    if (Test-Path -LiteralPath $padrao -PathType Leaf) { $OrigemRegras = $padrao }
}
if ($OrigemRegras) { $RegrasJson = @(Ler-RegrasJson $OrigemRegras) }

# Ordem de prioridade: JSON -> $RegrasPessoais (no script) -> genéricas.
$Regras = @($RegrasJson) + @($RegrasPessoais) + @($RegrasGenericas)

$REV = '_Revisar (sem categoria)'
$LIX = '_Revisar e apagar'
$ANT = 'Versões antigas'

# Pastas criadas por este script: nunca são movidas
$Raizes = @($Regras | ForEach-Object { ($_.Dest -split '\\')[0] }) + @($REV, $LIX, '_Organização', 'Pastas') | Select-Object -Unique

# ============================================================================
#  FUNÇÕES
# ============================================================================
function Sem-Acento([string]$t) {
    $d = $t.Normalize([Text.NormalizationForm]::FormD)
    $sb = New-Object System.Text.StringBuilder
    foreach ($ch in $d.ToCharArray()) {
        if ([Globalization.CharUnicodeInfo]::GetUnicodeCategory($ch) -ne [Globalization.UnicodeCategory]::NonSpacingMark) { [void]$sb.Append($ch) }
    }
    $sb.ToString()
}

# Primeira regra que casa com o nome, ou $null (sem categoria).
function Achar-Regra([string]$nome) {
    $n = Sem-Acento $nome
    foreach ($r in $Regras) { if ($n -match $r.Re) { return $r } }
    return $null
}

function Destino-Por-Regra([string]$nome) {
    $r = Achar-Regra $nome
    if ($r) { return $r.Dest }
    return $REV
}

function Tem-MarcaDeCopia([string]$nome) {
    $b = [IO.Path]::GetFileNameWithoutExtension($nome)
    return ($b -match '\(\d+\)\s*$' -or $b -match '_\d$')
}

# "app-v12.3-final.zip" -> @{ Serie = "app--final.zip"; Versao = [version]12.3 }
function Ler-Versao([string]$nome) {
    $n = $nome.ToLowerInvariant()
    $m = [regex]::Match($n, '(?<![a-z0-9])v(\d+(?:\.\d+){0,3})(?![0-9])')
    if (-not $m.Success) { return $null }
    $txt = $m.Groups[1].Value
    if ($txt -notmatch '\.') { $txt = "$txt.0" }
    $serie = $n.Remove($m.Index, $m.Length)
    $serie = $serie -replace '\s*\(\d+\)', '' -replace '\d{4}-\d{2}-\d{2}', ''
    return [pscustomobject]@{ Serie = $serie; Versao = [version]$txt }
}

function Destino-Livre([string]$dir, [string]$nome) {
    $alvo = Join-Path $dir $nome
    if (-not (Test-Path -LiteralPath $alvo)) { return $alvo }
    $b = [IO.Path]::GetFileNameWithoutExtension($nome); $x = [IO.Path]::GetExtension($nome)
    for ($i = 2; ; $i++) {
        $alvo = Join-Path $dir ("{0} ({1}){2}" -f $b, $i, $x)
        if (-not (Test-Path -LiteralPath $alvo)) { return $alvo }
    }
}

function Caminho-Local([string]$rel) { Join-Path $Pasta ($rel -replace '\\', [IO.Path]::DirectorySeparatorChar) }

# ============================================================================
#  RELATÓRIO HTML
#  Uma página só, sem JavaScript e sem nada externo: abre em qualquer navegador,
#  pode ir por e-mail e imprime bem. Todo texto vindo de nome de arquivo passa
#  por HtmlEncode — um arquivo chamado "<script>.txt" não pode virar código.
# ============================================================================
$PtBr = [Globalization.CultureInfo]::GetCultureInfo('pt-BR')

function Html([string]$t) { [Net.WebUtility]::HtmlEncode($t) }

function Formatar-Tamanho([int64]$bytes) {
    $unidades = @('B', 'KB', 'MB', 'GB', 'TB')
    $v = [double]$bytes; $i = 0
    while ($v -ge 1024 -and $i -lt $unidades.Count - 1) { $v = $v / 1024; $i++ }
    if ($i -eq 0) { return '{0} B' -f $bytes }
    return [string]::Format($PtBr, '{0:N1} {1}', $v, $unidades[$i])
}

function Somar([object[]]$itens) {
    $s = ($itens | Measure-Object -Property Tamanho -Sum).Sum
    if ($null -eq $s) { return [int64]0 }
    return [int64]$s
}

function Novo-RelatorioHtml {
    param(
        [object[]]$Plano,
        [string]$Pasta,
        [string]$Titulo,
        [string]$Aviso,
        # Só na execução: Origem -> @{ Status = 'OK'|'ERRO'; Detalhe = destino final ou mensagem }
        [hashtable]$Resultado
    )
    $comStatus = $null -ne $Resultado
    $porTipo = @{}
    foreach ($t in 'Vazio', 'Duplicata', 'Versao', 'Categoria', 'SemCategoria', 'Pasta') {
        $porTipo[$t] = @($Plano | Where-Object { $_.Tipo -eq $t })
    }
    $cartoes = @(
        @{ Rotulo = 'Itens no plano';          Qtd = $Plano.Count;                     Bytes = (Somar $Plano);                   Nota = 'total a organizar' }
        @{ Rotulo = 'Duplicatas idênticas';    Qtd = $porTipo['Duplicata'].Count;      Bytes = (Somar $porTipo['Duplicata']);    Nota = 'espaço que pode liberar' }
        @{ Rotulo = 'Versões antigas';         Qtd = $porTipo['Versao'].Count;         Bytes = (Somar $porTipo['Versao']);       Nota = 'mantida só a mais nova' }
        @{ Rotulo = 'Arquivos vazios';         Qtd = $porTipo['Vazio'].Count;          Bytes = $null;                            Nota = '0 bytes' }
        @{ Rotulo = 'Sem categoria';           Qtd = $porTipo['SemCategoria'].Count;   Bytes = (Somar $porTipo['SemCategoria']); Nota = 'para você decidir' }
    )
    if ($comStatus) {
        $falhos = @($Plano | Where-Object { $Resultado[$_.Origem].Status -ne 'OK' })
        $cartoes += @{ Rotulo = 'Não movidos'; Qtd = $falhos.Count; Bytes = $null; Nota = 'geralmente arquivo aberto' }
    }

    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append(@'
<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta name="generator" content="Organizar-Downloads">
'@)
    [void]$sb.AppendLine("<title>$(Html $Titulo)</title>")
    [void]$sb.Append(@'
<style>
:root { --fundo:#f6f7fb; --papel:#fff; --texto:#1b2333; --suave:#5b6478; --linha:#e3e6ee; --marca:#0d1b3e; --destaque:#c9a84c; --alerta:#9a3412; }
@media (prefers-color-scheme: dark) {
  :root { --fundo:#0f1420; --papel:#171e2e; --texto:#e8ebf2; --suave:#a3abbd; --linha:#2a3347; --marca:#c9a84c; --destaque:#c9a84c; --alerta:#fdba74; }
}
* { box-sizing: border-box; }
body { margin:0; font:15px/1.5 system-ui, "Segoe UI", Roboto, sans-serif; background:var(--fundo); color:var(--texto); }
main { max-width:1100px; margin:0 auto; padding:24px 16px 48px; }
h1 { margin:0 0 4px; font-size:1.6rem; color:var(--marca); }
h2 { margin:32px 0 8px; font-size:1.15rem; }
.meta { margin:0; color:var(--suave); }
.aviso { margin:16px 0; padding:12px 16px; border-left:4px solid var(--destaque); background:var(--papel); border-radius:6px; }
.cartoes { display:grid; grid-template-columns:repeat(auto-fit, minmax(170px, 1fr)); gap:12px; margin:20px 0 0; padding:0; list-style:none; }
.cartoes li { background:var(--papel); border:1px solid var(--linha); border-radius:8px; padding:12px 14px; }
.cartoes strong { display:block; font-size:1.6rem; line-height:1.2; }
.cartoes span { display:block; color:var(--suave); font-size:.85rem; }
section { background:var(--papel); border:1px solid var(--linha); border-radius:8px; margin-top:16px; overflow-x:auto; }
section h3 { margin:0; padding:10px 14px; font-size:1rem; border-bottom:1px solid var(--linha); }
section h3 small { color:var(--suave); font-weight:normal; }
table { width:100%; min-width:640px; border-collapse:collapse; font-size:.9rem; table-layout:fixed; }
col.c-item { width:40%; } col.c-tam { width:12%; } col.c-data { width:18%; } col.c-motivo { width:30%; }
th, td { text-align:left; padding:6px 14px; border-bottom:1px solid var(--linha); vertical-align:top; }
th { color:var(--suave); font-weight:600; }
td.num, th.num { text-align:right; white-space:nowrap; }
td.nome { word-break:break-all; }
td.erro { color:var(--alerta); font-weight:600; overflow-wrap:anywhere; }
table.status col.c-item { width:30%; } table.status col.c-tam { width:10%; } table.status col.c-data { width:16%; }
table.status col.c-motivo { width:24%; } table.status col.c-status { width:20%; }
tr.sensivel td.nome::after { content:" · sensível"; color:var(--alerta); font-size:.8rem; }
footer { margin-top:32px; color:var(--suave); font-size:.8rem; }
@media print { body { background:#fff; } section, .cartoes li { break-inside:avoid; } }
</style>
</head>
<body>
<main>
'@)
    [void]$sb.AppendLine("<h1>$(Html $Titulo)</h1>")
    [void]$sb.AppendLine("<p class=""meta"">Pasta: <code>$(Html $Pasta)</code> &middot; gerado em $(Get-Date -Format 'dd/MM/yyyy HH:mm')</p>")
    if ($Aviso) { [void]$sb.AppendLine("<p class=""aviso"">$(Html $Aviso)</p>") }

    [void]$sb.AppendLine('<ul class="cartoes" aria-label="Resumo">')
    foreach ($c in $cartoes) {
        $det = if ($null -ne $c.Bytes) { "$(Formatar-Tamanho $c.Bytes) &middot; $(Html $c.Nota)" } else { Html $c.Nota }
        [void]$sb.AppendLine("<li><strong>$($c.Qtd)</strong>$(Html $c.Rotulo)<span>$det</span></li>")
    }
    [void]$sb.AppendLine('</ul>')

    $subtitulo = if ($comStatus) { 'Para onde foi cada item' } else { 'Para onde vai cada item' }
    [void]$sb.AppendLine("<h2>$subtitulo</h2>")
    foreach ($g in ($Plano | Group-Object DestDir | Sort-Object Name)) {
        $itens = @($g.Group | Sort-Object Nome)
        [void]$sb.AppendLine('<section>')
        [void]$sb.AppendLine("<h3>$(Html ($g.Name -replace '\\', ' / ')) <small>&middot; $($itens.Count) item(ns), $(Formatar-Tamanho (Somar $itens))</small></h3>")
        $colStatus = ''; $thStatus = ''
        if ($comStatus) { $colStatus = '<col class="c-status">'; $thStatus = '<th scope="col">Resultado</th>' }
        $classeTabela = ''
        if ($comStatus) { $classeTabela = ' class="status"' }
        [void]$sb.AppendLine("<table$classeTabela><colgroup><col class=""c-item""><col class=""c-tam""><col class=""c-data""><col class=""c-motivo"">$colStatus</colgroup><thead><tr><th scope=""col"">Item</th><th scope=""col"" class=""num"">Tamanho</th><th scope=""col"">Modificado</th><th scope=""col"">Motivo</th>$thStatus</tr></thead><tbody>")
        foreach ($p in $itens) {
            $classe = if ($p.DestDir -like 'Sensível*') { ' class="sensivel"' } else { '' }
            $nome = $p.Nome
            if ($p.Tipo -eq 'Pasta') { $nome = "$nome/" }
            $tdStatus = ''
            if ($comStatus) {
                $r = $Resultado[$p.Origem]
                if ($r -and $r.Status -eq 'OK') {
                    $tdStatus = "<td title=""$(Html $r.Detalhe)"">movido</td>"
                } else {
                    $msg = if ($r) { $r.Detalhe } else { 'não processado' }
                    $tdStatus = "<td class=""erro"">ERRO: $(Html $msg)</td>"
                }
            }
            [void]$sb.AppendLine(("<tr{0}><td class=""nome"">{1}</td><td class=""num"">{2}</td><td>{3}</td><td>{4}</td>{5}</tr>" -f
                $classe, (Html $nome), (Formatar-Tamanho $p.Tamanho), $p.Modificado.ToString('dd/MM/yyyy HH:mm'), (Html $p.Motivo), $tdStatus))
        }
        [void]$sb.AppendLine('</tbody></table></section>')
    }

    [void]$sb.AppendLine('<footer>Organizar-Downloads &middot; nada é apagado: duplicatas e vazios vão para &ldquo;_Revisar e apagar&rdquo; e quem decide é você.</footer>')
    [void]$sb.AppendLine('</main></body></html>')
    return $sb.ToString()
}

function Gravar-Html([string]$caminho, [string]$conteudo) {
    [IO.File]::WriteAllText($caminho, $conteudo, (New-Object System.Text.UTF8Encoding($false)))
    if ($AbrirRelatorio) {
        # Abrir é conveniência: se não houver navegador (servidor, sessão remota), só avisa.
        try { Invoke-Item -LiteralPath $caminho } catch { Write-Warning "Não consegui abrir o relatório: $($_.Exception.Message)" }
    }
}

# ============================================================================
#  INVENTÁRIO
# ============================================================================
$euMesmo = $MyInvocation.MyCommand.Path
$itens = Get-ChildItem -LiteralPath $Pasta -Force | Where-Object {
    $_.Name -ne 'desktop.ini' -and $_.Name -ne '.DS_Store' -and $_.FullName -ne $euMesmo -and $_.FullName -ne $OrigemRegras -and $Raizes -notcontains $_.Name
}
# Itens que casam com "ignorar" do JSON ficam onde estão (comparação sem acento, como nas regras).
$nIgnorados = 0
if ($IgnorarJson.Count -gt 0) {
    $itens = @($itens | Where-Object {
        $n = Sem-Acento $_.Name
        $casou = $false
        foreach ($re in $IgnorarJson) { if ($n -match $re) { $casou = $true; break } }
        if ($casou) { $script:nIgnorados++ }
        -not $casou
    })
}
$arquivos = @($itens | Where-Object { -not $_.PSIsContainer })
$pastas   = @($itens | Where-Object { $_.PSIsContainer })

Write-Host ""
Write-Host "Pasta: $Pasta"
if ($OrigemRegras) { Write-Host ("Regras em JSON: {0} (de {1}); ignorados por regra: {2}" -f $RegrasJson.Count, $OrigemRegras, $nIgnorados) }
Write-Host ("Itens soltos na raiz: {0} arquivos, {1} pastas" -f $arquivos.Count, $pastas.Count)

$plano = New-Object System.Collections.ArrayList
$tratado = @{}
# Tamanho de uma pasta = soma dos arquivos dentro dela (para o relatório).
function Tamanho-Item($item) {
    if (-not $item.PSIsContainer) { return [int64]$item.Length }
    $soma = (Get-ChildItem -LiteralPath $item.FullName -Recurse -File -Force -ErrorAction SilentlyContinue |
        Measure-Object -Property Length -Sum).Sum
    if ($null -eq $soma) { return [int64]0 }
    return [int64]$soma
}

# Cada item do plano guarda POR QUE foi para onde vai (Tipo), além do destino.
# Tipo: Vazio | Duplicata | Versao | Categoria | SemCategoria | Pasta
function Planejar($item, [string]$dest, [string]$motivo, [string]$tipo) {
    [void]$plano.Add([pscustomobject]@{
        Origem     = $item.FullName
        Nome       = $item.Name
        DestDir    = $dest
        Motivo     = $motivo
        Tipo       = $tipo
        Tamanho    = (Tamanho-Item $item)
        Modificado = $item.LastWriteTime
    })
    $tratado[$item.FullName] = $true
}

# 1) Vazios
foreach ($f in $arquivos) { if ($f.Length -eq 0) { Planejar $f "$LIX\Arquivos vazios" 'arquivo vazio (0 bytes)' 'Vazio' } }

# 2) Duplicatas idênticas: mesmo tamanho e mesmo SHA-256
Write-Host "Procurando duplicatas idênticas..."
$nDup = 0
foreach ($g in ($arquivos | Where-Object { -not $tratado.ContainsKey($_.FullName) } | Group-Object Length | Where-Object { $_.Count -gt 1 })) {
    $porHash = @{}
    foreach ($f in $g.Group) {
        try { $h = (Get-FileHash -LiteralPath $f.FullName -Algorithm SHA256).Hash } catch { continue }
        if (-not $porHash.ContainsKey($h)) { $porHash[$h] = New-Object System.Collections.ArrayList }
        [void]$porHash[$h].Add($f)
    }
    foreach ($lista in $porHash.Values) {
        if ($lista.Count -lt 2) { continue }
        # Fica: o que tem categoria; o de nome sem "(1)"; o de nome mais curto; o mais antigo
        $fica = $lista | Sort-Object @{E={ [int]((Destino-Por-Regra $_.Name) -eq $REV) }}, @{E={ [int](Tem-MarcaDeCopia $_.Name) }}, @{E={ $_.Name.Length }}, LastWriteTime | Select-Object -First 1
        foreach ($f in $lista) {
            if ($f.FullName -ne $fica.FullName) { Planejar $f "$LIX\Duplicatas idênticas" "cópia idêntica de: $($fica.Name)" 'Duplicata'; $nDup++ }
        }
    }
}

# 3) Classificação + versões
$restantes = @($arquivos | Where-Object { -not $tratado.ContainsKey($_.FullName) } | ForEach-Object {
    $regra = Achar-Regra $_.Name
    $dest = if ($regra) { $regra.Dest } else { $REV }
    $motivo = if ($regra) { $regra.Motivo } else { 'nenhuma regra reconheceu o nome' }
    [pscustomobject]@{ Arq = $_; Dest = $dest; Motivo = $motivo; Ver = (Ler-Versao $_.Name) }
})
$nAnt = 0
if (-not $SemVersoes) {
    $comVersao = $restantes | Where-Object { $_.Ver } | Group-Object { $_.Dest + '|' + $_.Ver.Serie } | Where-Object { $_.Count -gt 1 }
    foreach ($g in $comVersao) {
        $ord = @($g.Group | Sort-Object @{E={ $_.Ver.Versao }; Descending = $true}, @{E={ $_.Arq.LastWriteTime }; Descending = $true})
        for ($i = 1; $i -lt $ord.Count; $i++) {
            Planejar $ord[$i].Arq "$($ord[$i].Dest)\$ANT" "versão antiga (mais recente: $($ord[0].Arq.Name))" 'Versao'
            $nAnt++
        }
    }
}
foreach ($c in $restantes) {
    if (-not $tratado.ContainsKey($c.Arq.FullName)) {
        $tipo = if ($c.Dest -eq $REV) { 'SemCategoria' } else { 'Categoria' }
        Planejar $c.Arq $c.Dest $c.Motivo $tipo
    }
}

# 4) Pastas soltas (ex.: zips já extraídos)
foreach ($d in $pastas) { Planejar $d 'Pastas' 'pasta solta' 'Pasta' }

# ============================================================================
#  RESUMO
# ============================================================================
Write-Host ""
Write-Host "=========== PLANO ===========" -ForegroundColor Cyan
$plano | Group-Object DestDir | Sort-Object Name | ForEach-Object { Write-Host ("{0,5}  {1}" -f $_.Count, $_.Name) }
Write-Host "-----------------------------"
Write-Host ("{0,5}  itens ({1} duplicatas idênticas, {2} versões antigas)" -f $plano.Count, $nDup, $nAnt)
Write-Host ""

if ($plano.Count -eq 0) { Write-Host "Nada para organizar." -ForegroundColor Green; return }
if (-not (Test-Path -LiteralPath $PastaLog)) { New-Item -ItemType Directory -Path $PastaLog | Out-Null }

if (-not $Executar) {
    $arq = Join-Path $PastaLog "plano-simulacao-$Agora.csv"
    $plano | Select-Object @{N='Item';E={ Split-Path -Leaf $_.Origem }}, @{N='Destino';E={ $_.DestDir }}, Motivo |
        Sort-Object Destino, Item | Export-Csv -LiteralPath $arq -NoTypeInformation -Encoding UTF8 -Delimiter ';'
    $html = Join-Path $PastaLog "plano-simulacao-$Agora.html"
    Gravar-Html $html (Novo-RelatorioHtml -Plano $plano -Pasta $Pasta -Titulo 'Simulação do Organizar-Downloads' `
        -Aviso 'Simulação: nada foi movido. Confira o plano e rode de novo com -Executar para organizar de verdade.')
    Write-Host "SIMULAÇÃO: nada foi movido." -ForegroundColor Yellow
    Write-Host "Plano detalhado: $arq"
    Write-Host "Relatório HTML:  $html"
    Write-Host "Para organizar de verdade, rode de novo com -Executar"
    return
}

# ============================================================================
#  EXECUÇÃO
# ============================================================================
$log = New-Object System.Collections.ArrayList
$ok = 0; $erros = 0
foreach ($p in $plano) {
    $destDir = Caminho-Local $p.DestDir
    try {
        if (-not (Test-Path -LiteralPath $destDir)) { New-Item -ItemType Directory -Path $destDir -Force | Out-Null }
        $alvo = Destino-Livre $destDir (Split-Path -Leaf $p.Origem)
        Move-Item -LiteralPath $p.Origem -Destination $alvo
        [void]$log.Add([pscustomobject]@{ Status = 'OK'; Origem = $p.Origem; Destino = $alvo; Motivo = $p.Motivo }); $ok++
    } catch {
        [void]$log.Add([pscustomobject]@{ Status = 'ERRO'; Origem = $p.Origem; Destino = $destDir; Motivo = $_.Exception.Message }); $erros++
    }
}
$arqLog = Join-Path $PastaLog "log-$Agora.csv"
$log | Export-Csv -LiteralPath $arqLog -NoTypeInformation -Encoding UTF8 -Delimiter ';'

$resultado = @{}
foreach ($l in $log) {
    $det = if ($l.Status -eq 'OK') { $l.Destino } else { $l.Motivo }
    $resultado[$l.Origem] = @{ Status = $l.Status; Detalhe = $det }
}
$arqHtml = Join-Path $PastaLog "relatorio-$Agora.html"
$avisoExec = if ($erros -gt 0) { "$erros item(ns) não foram movidos e continuam na raiz. Feche os arquivos abertos e rode de novo." } else { 'Tudo movido. Para voltar atrás, rode _Organização/Desfazer.ps1.' }
Gravar-Html $arqHtml (Novo-RelatorioHtml -Plano $plano -Pasta $Pasta -Titulo 'Organizar-Downloads: o que foi feito' -Aviso $avisoExec -Resultado $resultado)

$desfazer = @'
# Desfazer.ps1 — devolve para a raiz tudo o que o Organizar-Downloads moveu (usa o log mais recente)
param([string]$Log = "")
$aqui = Split-Path -Parent $MyInvocation.MyCommand.Path
if ([string]::IsNullOrWhiteSpace($Log)) {
    $Log = (Get-ChildItem -LiteralPath $aqui -Filter 'log-*.csv' | Sort-Object Name -Descending | Select-Object -First 1).FullName
}
Write-Host "Desfazendo a partir de: $Log"
$linhas = @(Import-Csv -LiteralPath $Log -Delimiter ';' | Where-Object { $_.Status -eq 'OK' })
[array]::Reverse($linhas)
$n = 0
foreach ($l in $linhas) {
    if ((Test-Path -LiteralPath $l.Destino) -and -not (Test-Path -LiteralPath $l.Origem)) {
        Move-Item -LiteralPath $l.Destino -Destination $l.Origem; $n++
    } else { Write-Host "Pulado: $($l.Destino)" -ForegroundColor Yellow }
}
Rename-Item -LiteralPath $Log -NewName ((Split-Path -Leaf $Log) -replace '^log-', 'desfeito-')
Write-Host "$n itens devolvidos."
'@
$arqDesfazer = Join-Path $PastaLog 'Desfazer.ps1'
[IO.File]::WriteAllText($arqDesfazer, $desfazer, (New-Object System.Text.UTF8Encoding($true)))

Write-Host ("Concluído: {0} itens movidos, {1} erros." -f $ok, $erros) -ForegroundColor Green
Write-Host "Log: $arqLog"
Write-Host "Relatório HTML: $arqHtml"
Write-Host "Para desfazer: `"$arqDesfazer`""
if ($erros -gt 0) { Write-Host "Itens com ERRO (geralmente arquivo aberto) ficaram na raiz; feche-os e rode de novo." -ForegroundColor Yellow }
