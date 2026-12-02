# Organizador de Downloads

[![Testes](https://github.com/Euller-Pinheiro/organizador-downloads/actions/workflows/testes.yml/badge.svg)](https://github.com/Euller-Pinheiro/organizador-downloads/actions/workflows/testes.yml)
![PowerShell 5.1 | 7](https://img.shields.io/badge/PowerShell-5.1%20%7C%207-5391FE?logo=powershell&logoColor=white)
![Licença MIT](https://img.shields.io/badge/licen%C3%A7a-MIT-green)

**[English below](#english)**

Script em PowerShell que organiza a pasta **Downloads** em categorias. Ele também separa as **duplicatas** e as **versões antigas**, e **nunca apaga nada**.

Nasceu de um problema real: eu tinha 858 arquivos soltos na minha pasta Downloads, em 20 GB, com dezenas de `arquivo (1).pdf` e pacotes `app-v9.zip` até `app-v55.zip`. Depois de rodar o script, sobraram só as pastas de categoria. Cada movimento ficou registrado em log, com um botão de desfazer.

## O que ele faz

```
Antes                              Depois
Downloads/                         Downloads/
├── contrato.pdf                   ├── Documentos/PDF/contrato.pdf
├── contrato (1).pdf   ← idêntico  ├── Compactados/app-v1.10.zip
├── app-v1.2.zip                   │   └── Versões antigas/app-v1.2.zip
├── app-v1.10.zip                  ├── Instaladores/setup-vscode.exe
├── setup-vscode.exe               ├── Sensível - Certificados e Chaves/certificado-a1.pfx
├── certificado-a1.pfx             ├── Planilhas/planilha-custos.xlsx
├── planilha-custos.xlsx           ├── _Revisar e apagar/
├── vazio.txt                      │   ├── Duplicatas idênticas/contrato (1).pdf
└── arquivo-estranho.xyz           │   └── Arquivos vazios/vazio.txt
                                   └── _Revisar (sem categoria)/arquivo-estranho.xyz
```

- **Categorias por tipo:** PDF, documentos de texto, planilhas, apresentações, imagens, vídeos, áudio, compactados, instaladores, código, fontes. Certificados e chaves (`.pfx`, `.pem`, `.ovpn`, `.kdbx`…) vão para uma pasta própria, marcada como **Sensível**.
- **Duplicatas de verdade:** compara o conteúdo pelo hash SHA-256, não pelo nome. Entre cópias idênticas, fica a que tem nome "limpo" e categoria. As outras vão para `_Revisar e apagar`.
- **Versões:** reconhece `v2`, `v2.1`, `v10` no nome e compara como número, então `v1.10` é mais nova que `v1.2`. Fica a mais recente, e as anteriores vão para `Versões antigas`.
- **Funciona com qualquer nome:** acentos (inclusive os que vêm do macOS), colchetes, espaços. Se já existir um arquivo com o mesmo nome no destino, o novo vira `nome (2).ext` e nada é sobrescrito.

## Garantias

| | |
|---|---|
| **Simulação por padrão** | Sem `-Executar`, nada é movido. Ele só mostra o plano e o grava em CSV (para abrir no Excel) e num **relatório HTML** (para ler no navegador). |
| **Nunca apaga** | Duplicatas e arquivos vazios vão para `_Revisar e apagar`, e quem decide apagar é você. |
| **Desfazer** | Toda execução grava `_Organização/log-*.csv` e um `Desfazer.ps1`, que devolve tudo para o lugar. |
| **Idempotente** | Rodar de novo só mexe no que chegou depois. |
| **Arquivo aberto** | É pulado, registrado como erro, e o resto continua normalmente. |

## Como usar

1. Baixe o [`Organizar-Downloads.ps1`](Organizar-Downloads.ps1) e salve na pasta Downloads.
2. Abra o PowerShell nessa pasta e rode a **simulação**, já abrindo o relatório:
   ```powershell
   powershell -ExecutionPolicy Bypass -File .\Organizar-Downloads.ps1 -Simular -AbrirRelatorio
   ```
3. Confira o plano. Se estiver como você quer, rode de verdade:
   ```powershell
   powershell -ExecutionPolicy Bypass -File .\Organizar-Downloads.ps1 -Executar
   ```
4. Se não gostar do resultado:
   ```powershell
   powershell -ExecutionPolicy Bypass -File .\_Organização\Desfazer.ps1
   ```

| Parâmetro | O que faz |
|---|---|
| `-Pasta <caminho>` | Organiza outra pasta (o padrão é a Downloads do usuário). |
| `-Simular` | Só simula (já é o padrão). Deixa a intenção explícita em atalhos e tarefas agendadas. Não aceita `-Executar` junto. |
| `-Executar` | Move de verdade. Sem ele, só simula. |
| `-AbrirRelatorio` | Abre o relatório HTML no navegador ao terminar. |
| `-SemVersoes` | Não separa versões antigas. |
| `-ArquivoRegras <arquivo.json>` | Usa suas regras em JSON (veja [Personalizando](#personalizando)). Sem ele, o script procura `_Organização/regras.json` dentro da pasta. |

## Relatório HTML

Toda simulação grava `_Organização/plano-simulacao-<data>.html`, e toda execução grava `_Organização/relatorio-<data>.html`. É uma página só, que abre em qualquer navegador:

- **Cartões de resumo:** quantos itens serão movidos, quantas duplicatas idênticas existem e **quanto espaço elas liberam**, quantas versões antigas, arquivos vazios e itens sem categoria.
- **Uma tabela por destino:** cada arquivo com tamanho, data de modificação e o **motivo** da decisão (por exemplo, `cópia idêntica de: contrato.pdf` ou `versão antiga (mais recente: app-v1.10.zip)`). Certificados e chaves aparecem marcados como *sensível*.
- **Na execução**, uma coluna a mais diz se o item foi movido ou, se deu erro, qual foi a mensagem (quase sempre um arquivo aberto em outro programa).

### Decisões de projeto (e o que dá para aprender com elas)

| Decisão | Por quê |
|---|---|
| **Todo nome de arquivo passa por `HtmlEncode`** | No Linux e no macOS um arquivo pode se chamar `<img src=x onerror=alert(1)>.txt`. Se o nome entrasse cru na página, o navegador executaria o código ao abrir o relatório: é *XSS* vindo de um lugar que ninguém imagina, o nome de um arquivo baixado da internet. O teste automatizado cria exatamente esse arquivo e confere que ele aparece como texto. |
| **Sem JavaScript e sem nada externo** | A página funciona offline, pode ir por e-mail como anexo e não vaza para nenhum servidor quais arquivos você tem. |
| **Tamanhos no formato brasileiro** | `1,5 MB` em vez de `1.5 MB`, sem depender do idioma do Windows de quem roda. |
| **Tema escuro e impressão** | `prefers-color-scheme` acompanha o tema do sistema, e `@media print` evita cortar uma tabela no meio da página. |
| **CSV continua existindo** | O HTML é para ler. O CSV é para filtrar, somar e cruzar no Excel. Os dois saem do mesmo plano, então nunca discordam (o teste confere que listam os mesmos itens). |

## Personalizando

### Regras em JSON (recomendado)

As suas regras ficam num arquivo separado do script. Assim você atualiza o script sem perder nada e leva as mesmas regras para outra máquina. Copie [`exemplos/regras.json`](exemplos/regras.json) para `Downloads/_Organização/regras.json` e ajuste. O script encontra o arquivo sozinho. Se preferir guardar em outro lugar, use `-ArquivoRegras`.

```json
{
  "$schema": "https://raw.githubusercontent.com/Euller-Pinheiro/organizador-downloads/main/regras.schema.json",
  "versao": 1,
  "regras": [
    { "padrao": "nota.?fiscal|^nf-?e?[-_ ]|^danfe", "destino": "Financeiro/Notas fiscais", "descricao": "Notas fiscais e DANFEs" },
    { "padrao": "boleto|fatura",                    "destino": "Financeiro/Boletos" },
    { "extensoes": ["dwg", "dxf", "skp"],           "destino": "Projetos/CAD", "descricao": "Desenhos técnicos" }
  ],
  "ignorar": ["^importante", "^em-andamento$"]
}
```

| Chave | O que é |
|---|---|
| `versao` | Sempre `1`. Existe para que o formato possa evoluir sem quebrar arquivos antigos. |
| `regras` | Lista avaliada **em ordem**: a primeira que casar define o destino. Coloque as mais específicas primeiro. |
| `padrao` | Expressão regular aplicada ao nome do arquivo **sem acentos** e **sem diferenciar maiúsculas**. `nota.?fiscal` casa com `Nota Fiscal março.pdf` e com `notafiscal.pdf`. |
| `extensoes` | Alternativa a `padrao` para o caso mais comum: `["dwg", ".dxf"]`. É texto literal, não regex, então `c++` funciona sem escape. Use `padrao` **ou** `extensoes`, nunca os dois. |
| `destino` | Pasta relativa à pasta organizada. Pode usar `/` ou `\` para subpastas. |
| `descricao` | Opcional. Aparece como **motivo** no CSV e no relatório HTML, por exemplo `regra do JSON #1: Notas fiscais`. |
| `ignorar` | Opcional. Expressões regulares de nomes (arquivos **ou** pastas) que nunca saem da raiz. |

**Ordem de prioridade:** regras do JSON → `$RegrasPessoais` dentro do script → regras genéricas por tipo.

**Autocompletar no editor.** Com a chave `$schema`, o VS Code usa o [`regras.schema.json`](regras.schema.json) para sugerir as chaves, mostrar a explicação de cada uma e sublinhar erros enquanto você digita.

**Teste antes de executar.** Rode a simulação: o relatório mostra, item por item, qual regra decidiu o destino. Se um arquivo caiu no lugar errado, o motivo diz qual regra casou.

#### Decisões de projeto

| Decisão | Por quê |
|---|---|
| **Validar tudo antes de olhar a pasta** | Um erro de digitação no JSON não pode virar 300 arquivos na pasta errada. Se o arquivo tiver qualquer problema, o script para antes de criar até a pasta de logs. |
| **Listar todos os erros de uma vez** | Quem edita o arquivo corrige tudo numa rodada só, em vez de descobrir um erro por execução. |
| **Recusar chaves desconhecidas** | Sem isso, `"destno": "Financeiro"` seria ignorado em silêncio e a regra mandaria os arquivos para lugar nenhum. Ser rígido aqui é o que torna o formato seguro. |
| **Destino sempre relativo, sem `..`** | Um arquivo de regras compartilhado não pode mandar seus arquivos para `C:\Windows` nem para fora da pasta organizada (é o mesmo cuidado contra *path traversal* de um servidor web). |
| **Nomes proibidos no Windows são erro em qualquer sistema** | `Docs?` funcionaria no Linux, mas quebraria quando o mesmo `regras.json` fosse usado no Windows. |
| **JSON em vez de PowerShell** | Um `.ps1` de configuração executaria qualquer código que alguém colocasse ali. JSON é só dado: abrir um arquivo de regras recebido de outra pessoa não executa nada. |

Exemplo do que aparece quando o arquivo tem problemas:

```
Arquivo de regras inválido: C:\Users\voce\Downloads\_Organização\regras.json
  - regra #2: chave desconhecida "destno" (aceitas: padrao, extensoes, destino, descricao)
  - regra #2: falta "destino"
  - regra #4: destino "../fora" não pode usar . ou .. (sairia da pasta organizada)
```

### Regras dentro do script

Também dá para escrever regras direto no bloco `$RegrasPessoais`, no início do script. Elas ficam abaixo das regras do JSON na prioridade:

```powershell
$RegrasPessoais = @(
    Nova-Regra 'cliente-acme|acme'        'Clientes\Acme'
    Nova-Regra '^proposta'                'Comercial\Propostas'
    Nova-Regra 'nota.?fiscal|^nf[-_ ]'    'Financeiro\Notas fiscais'
)
```

A desvantagem é que essas regras se perdem quando você baixa uma versão nova do script.

## Testes

[`tests/Testar.ps1`](tests/Testar.ps1) monta uma pasta de teste com os casos difíceis: duplicatas, versões `v2`/`v10`, nomes com acentos em NFD, colchetes, colisão de nomes, arquivo vazio, pasta solta e nomes que precisam de escape no HTML (`&`, apóstrofo e, no Linux, `<img onerror=…>`). Depois ele verifica quatro coisas:

1. a simulação não move nada, e o relatório HTML lista os mesmos itens do CSV com todos os nomes escapados (e `-Simular -Executar` é recusado);
2. a execução põe cada arquivo no lugar certo **sem perder nenhum**, conferindo pelo hash, e o relatório marca cada item como movido;
3. rodar de novo não muda nada;
4. o desfazer devolve **exatamente** o estado original.

[`tests/Testar-Regras.ps1`](tests/Testar-Regras.ps1) cobre as regras em JSON: prioridade sobre as genéricas, nomes com acento e maiúsculas, extensões, `ignorar`, o motivo no relatório e 17 arquivos inválidos diferentes, conferindo que nenhum deles move um arquivo sequer. Um job à parte valida o `regras.schema.json` e o exemplo.

O GitHub Actions roda esses testes a cada push, no **Windows PowerShell 5.1**, no **PowerShell 7 (Windows)** e no **PowerShell 7 (Linux)**.

```powershell
pwsh ./tests/Testar.ps1
pwsh ./tests/Testar-Regras.ps1
```

## Autor

**Euller Pinheiro**, Diretor Técnico da [ESX Tecnologia](https://esxtecnologia.com). A ESX cuida de TI gerenciada, infraestrutura e desenvolvimento de sistemas em São Paulo.

Precisa de uma automação parecida para a sua empresa? [Fale com a ESX](https://esxtecnologia.com).

---

<a name="english"></a>
## English

A PowerShell script that tidies up your **Downloads** folder: it sorts files into categories and separates **exact duplicates** (by SHA-256) and **older versions** (`v1.2` < `v1.10`, compared numerically). It **never deletes anything**.

- **Dry-run by default:** nothing moves without `-Executar`. The plan is saved as a CSV and as a self-contained **HTML report** (summary cards, one table per destination, the reason for every decision). Every filename is HTML-encoded, so a file named `<img onerror=…>` cannot inject code into the report.
- **Never deletes:** duplicates and empty files go to `_Revisar e apagar` ("review and delete").
- **Undo:** every run writes a CSV log and a `Desfazer.ps1` ("undo") script.
- **Idempotent and safe with any filename:** accents (NFC/NFD), brackets, name collisions.
- Tested in CI on Windows PowerShell 5.1, PowerShell 7 on Windows, and PowerShell 7 on Linux.

```powershell
.\Organizar-Downloads.ps1                            # dry-run
.\Organizar-Downloads.ps1 -Simular -AbrirRelatorio   # dry-run and open the HTML report
.\Organizar-Downloads.ps1 -Executar                  # do it
```

Folder and message names are in Portuguese.

**Custom rules in JSON:** put your rules in `_Organização/regras.json` (or pass `-ArquivoRegras`). Each rule has a regex `padrao` *or* a list of `extensoes`, plus a relative `destino`; an optional `ignorar` list keeps matching files and folders in place. The file is fully validated before anything is touched (unknown keys, invalid regexes, absolute paths or `..` are rejected, and all errors are listed at once), and a JSON Schema ([`regras.schema.json`](regras.schema.json)) gives you autocompletion in VS Code. See [`exemplos/regras.json`](exemplos/regras.json).

Licensed under [MIT](LICENSE).
