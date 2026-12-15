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

No início do script existe um bloco `$RegrasPessoais`. As regras que você colocar ali têm prioridade sobre as genéricas:

```powershell
$RegrasPessoais = @(
    Nova-Regra 'cliente-acme|acme'        'Clientes\Acme'
    Nova-Regra '^proposta'                'Comercial\Propostas'
    Nova-Regra 'nota.?fiscal|^nf[-_ ]'    'Financeiro\Notas fiscais'
)
```

Cada regra é uma expressão regular aplicada ao nome do arquivo, sem acentos e sem diferenciar maiúsculas de minúsculas. A primeira que casar define o destino.

## Testes

[`tests/Testar.ps1`](tests/Testar.ps1) monta uma pasta de teste com os casos difíceis: duplicatas, versões `v2`/`v10`, nomes com acentos em NFD, colchetes, colisão de nomes, arquivo vazio, pasta solta e nomes que precisam de escape no HTML (`&`, apóstrofo e, no Linux, `<img onerror=…>`). Depois ele verifica quatro coisas:

1. a simulação não move nada, e o relatório HTML lista os mesmos itens do CSV com todos os nomes escapados (e `-Simular -Executar` é recusado);
2. a execução põe cada arquivo no lugar certo **sem perder nenhum**, conferindo pelo hash, e o relatório marca cada item como movido;
3. rodar de novo não muda nada;
4. o desfazer devolve **exatamente** o estado original.

O GitHub Actions roda esses testes a cada push, no **Windows PowerShell 5.1**, no **PowerShell 7 (Windows)** e no **PowerShell 7 (Linux)**.

```powershell
pwsh ./tests/Testar.ps1
```

## Agendamento semanal

Organizar a pasta uma vez é fácil. O difícil é lembrar de fazer isso toda semana. O [`Agendar-Organizador.ps1`](Agendar-Organizador.ps1) cria uma tarefa no **Agendador de Tarefas do Windows** que roda o organizador sozinho:

```powershell
.\Agendar-Organizador.ps1                                  # toda sexta às 17:30, só simulando
.\Agendar-Organizador.ps1 -Dia segunda -Hora 08:15         # outro dia e hora
.\Agendar-Organizador.ps1 -Executar                        # a tarefa passa a mover os arquivos
.\Agendar-Organizador.ps1 -WhatIf                          # mostra o comando, sem agendar
.\Agendar-Organizador.ps1 -Status                          # próxima execução e resultado da última
.\Agendar-Organizador.ps1 -Remover
```

```
Tarefa agendada: \Organizador de Downloads\Semanal
  Quando:  toda sexta às 17:30 (se o computador estiver desligado, roda assim que ligar)
  Modo:    SIMULAÇÃO (só gera o plano e o relatório; nada é movido)
  Pasta:   C:\Users\voce\Downloads
  Próxima: 18/12/2026 17:30
```

Comece simulando. Depois de uma ou duas semanas conferindo o relatório em `_Organização`, agende de novo com `-Executar`: o comando só **atualiza** a tarefa, não cria outra. Cada execução de verdade continua gravando o seu `Desfazer.ps1`.

| Parâmetro | O que faz |
|---|---|
| `-Dia` | `domingo` a `sábado`, com ou sem acento, com ou sem "-feira". Padrão: `sexta`. |
| `-Hora` | Formato 24 h, `HH:mm`. Padrão: `17:30`. |
| `-Executar` | A tarefa move os arquivos. Sem ele, a tarefa roda com `-Simular`. |
| `-Pasta`, `-SemVersoes` | Repassados ao organizador. |
| `-NomeTarefa` | Para agendar mais de uma pasta (padrão: `Semanal`). |
| `-Status`, `-Remover` | Consultam ou removem a tarefa. |
| `-Cron` | Linux e macOS: mostra a linha pronta para o `crontab`. |

**Linux e macOS.** Não existe Agendador de Tarefas, então o script não instala nada: ele gera a linha do cron e você cola com `crontab -e`.

```bash
pwsh ./Agendar-Organizador.ps1 -Cron -Dia domingo -Hora 20:00
# 0 20 * * 0 '/opt/microsoft/powershell/7/pwsh' -NoProfile -NonInteractive -File '/home/voce/organizador/Organizar-Downloads.ps1' -Pasta '/home/voce/Downloads' -Simular
```

No macOS, o `cron` precisa de **Acesso Total ao Disco** (Ajustes do Sistema › Privacidade e Segurança) para enxergar a pasta Downloads.

**Testes.** [`tests/Testar-Agendamento.ps1`](tests/Testar-Agendamento.ps1) confere as regras de dia, hora e aspas em qualquer sistema e a linha do cron no Linux e no macOS. No **Windows**, o CI cria uma tarefa de verdade no Agendador, roda essa tarefa, confere que ela gerou o relatório sem mover nada, atualiza e remove (`pwsh ./tests/Testar-Agendamento.ps1`).

### Decisões do agendamento (e o que dá para aprender com elas)

| Decisão | Por quê |
|---|---|
| **A tarefa diz `-Simular` por extenso** | Sem `-Executar`, o organizador já simula. Mas quem abre a tarefa no Agendador daqui a um ano não precisa saber disso: o modo fica escrito no comando. |
| **Recusa agendar se os scripts estão dentro da pasta organizada** | O caminho mais comum é baixar o `.zip` do GitHub e extrair em Downloads. A primeira execução moveria a pasta do próprio organizador para `Pastas\` e a tarefa quebraria na semana seguinte, sem ninguém ver. O script pede para copiar para outro lugar (ex.: `Documentos\Scripts`). |
| **`"C:\"` vira `"C:\\"` no comando** | Na linha de comando do Windows, a barra invertida só é especial antes de uma aspa. Em `"C:\"`, o `\"` vira uma aspa literal e o argumento não fecha. Dobrar as barras do fim resolve. O teste no Windows confere que o script recebe `C:\` intacto. |
| **Usuário atual, `Interactive` e `Limited`** | A tarefa roda como você, só com você logado, **sem guardar senha** e **sem privilégio de administrador**. Organizar Downloads não precisa de mais que isso. |
| **`StartWhenAvailable`, `IgnoreNew` e limite de 1 hora** | Notebook desligado na sexta às 17:30 roda quando ligar. Uma execução lenta nunca começa por cima da anterior, e nada fica preso rodando para sempre. |
| **`-ExecutionPolicy Bypass` só nesse processo** | Scripts baixados da internet são bloqueados pela política padrão, e a tarefa falharia em silêncio. O `Bypass` vale só para a execução da tarefa e não muda a política do computador. Por isso guarde os scripts numa pasta onde só você escreve. |
| **"Último resultado" traduzido** | O Agendador mostra `0x41303`. O `-Status` mostra "ainda não rodou". |
| **No cron, caminho completo do `pwsh` e `%` escapado** | O cron roda com `PATH` mínimo, e no `crontab` um `%` no comando vira quebra de linha. Uma pasta chamada `100% pronto` quebraria a linha sem aviso. |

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
- **Weekly schedule:** `Agendar-Organizador.ps1` registers a Windows Task Scheduler task that runs the organizer once a week (Friday 17:30 by default), as the current user, without elevation or a stored password. It dry-runs unless you pass `-Executar`; `-Status` and `-Remover` inspect or delete the task, and on Linux/macOS `-Cron` prints a ready-to-paste crontab line. CI registers, runs and removes a real scheduled task on Windows.

```powershell
.\Organizar-Downloads.ps1                            # dry-run
.\Organizar-Downloads.ps1 -Simular -AbrirRelatorio   # dry-run and open the HTML report
.\Organizar-Downloads.ps1 -Executar                  # do it
```

Folder and message names are in Portuguese. You can add your own rules in `$RegrasPessoais`.

Licensed under [MIT](LICENSE).
