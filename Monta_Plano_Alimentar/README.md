# Monta Plano Alimentar (versão 5)

O programa lê o PDF **"Plano alimentar ativo"** exportado do Dietbox e gera
automaticamente o plano no **modelo Word personalizado**, já com a capa, e
uma **cópia em PDF**.

## Regras aplicadas

| Dietbox               | Word        |
|-----------------------|-------------|
| Refeição principal    | OPÇÃO 1     |
| Substituição 1        | OPÇÃO 2     |
| Substituição 2        | OPÇÃO 3     |
| Substituição 3        | OPÇÃO 4     |
| Substituição 4        | OPÇÃO 5     |
| Substituição 5        | OPÇÃO 6     |
| Substituição 6        | OPÇÃO 7     |
| Substituição 7        | OPÇÃO 8     |

- Planos com **até 8 opções** por refeição. As opções 1 a 4 ficam lado a lado;
  as opções 5 a 8 formam um **2º bloco** logo abaixo, com a mesma estrutura de
  4 colunas: uma faixa com os títulos (mesma cor do cabeçalho) seguida dos
  alimentos.
  - **5 opções:** a OPÇÃO 5 ocupa as 4 colunas;
  - **6 opções:** OPÇÃO 5 e OPÇÃO 6 lado a lado, cada uma com 2 colunas;
  - **7 opções:** OPÇÕES 5, 6 e 7, uma por coluna; a 4ª coluna recebe "-";
  - **8 opções:** OPÇÕES 5 a 8, uma em cada coluna (novo na versão 4).
- Refeições com 4 a 8 opções podem aparecer no mesmo plano.

- Cada refeição aparece como **NOME DA REFEIÇÃO – HHhMM** (ex.: `ALMOÇO – 12h30`).
- A **Obs** da refeição principal (ex.: *Composição do Almoço…*) vira uma
  **célula mesclada** abaixo de todas as opções.
- A refeição com **uma única opção** (ex.: Ceia) ocupa as 4 colunas.
- Refeição com 2 ou 3 opções: as colunas que sobram recebem **"-"**.
- Refeição longa demais para uma página (comum com 5 opções) tem a fonte
  reduzida automaticamente de 14 pt para **12 pt** (ou 11 pt), para não ser
  cortada. O programa avisa quando isso acontece.
- A palavra **OU** é destacada em negrito.
- O cabeçalho (PACIENTE / Data / REFEIÇÕES / OPÇÕES) se repete em cada página,
  e nenhuma refeição é cortada entre duas páginas.

## Instalação (uma única vez)

1. Instale o Python 3.10 ou mais recente em https://www.python.org
   (marque **"Add Python to PATH"** durante a instalação).
   O Tkinter (usado pela interface) já vem com o instalador oficial do Python.
2. Abra o terminal na pasta `Monta_Plano_Alimentar` e rode:

```bash
pip install -r requirements.txt
```

O PDF é gerado pelo **Microsoft Word**. Se o Word não estiver instalado,
o programa usa o **LibreOffice**, se ele estiver disponível.

## Como usar

Há duas janelas. As duas usam o mesmo programa e as mesmas preferências:

| Atalho (duplo clique) | Para quê |
|-----------------------|----------|
| `Gerar Plano Alimentar (assistente).bat` | **Assistente em 4 passos**: o jeito mais simples de gerar o plano. |
| `Gerar Plano Alimentar.bat` | **Interface completa**: para editar refeições e opções, e mudar a formatação. |
| `Gerar Plano Alimentar (assistente - rosé metálico).bat` | Assistente com os **botões em rosé metálico**. |
| `Gerar Plano Alimentar (interface completa - rosé metálico).bat` | Interface completa com os **botões em rosé metálico**. |

As versões **rosé metálico** são iguais às outras; só muda o fundo dos botões, que
ganha o degradê rosa metálico das letras e das asas do logotipo do modelo (escuro
em cima, brilho no meio). Os botões principais (Escolher PDF, Avançar, Gerar) usam
o degradê mais intenso; os demais, uma versão suave. Pelo terminal, basta
acrescentar `--metalico` (ex.: `python assistente.py --metalico`).

### Assistente em passos (interface simplificada)

Botões **Voltar / Avançar** levam por quatro telas:

1. **Origem**: escolher o(s) PDF(s) "Plano alimentar ativo" do Dietbox.
2. **Destino**: pasta de saída; gerar Word e PDF, somente Word ou somente PDF;
   abrir a pasta ao terminar. Essas escolhas ficam salvas para a próxima vez.
3. **Conferir**: paciente e data (podem ser corrigidos), e as refeições com as
   opções lidas do PDF (clique no ▸ para ver os alimentos), mais os avisos.
4. **Gerar**: gera os arquivos e oferece **Abrir pasta**, **Abrir PDF** e
   **Gerar outro plano**.

A formatação (fonte, cor do cabeçalho, "OU" em negrito) e o nome do arquivo
seguem o que foi definido na interface completa.

## Interface completa (versão 5)

**Duplo clique** em `Gerar Plano Alimentar.bat`. A janela tem três abas:

### 1. Revisar e editar
- **+ PDFs… / + Pasta…** adicionam os PDFs do Dietbox à lista (com a pasta, entram
  os PDFs com "ativo" no nome). Também dá para arrastar PDFs sobre o `.bat`.
- Ao selecionar um PDF, o plano lido aparece para conferência e edição:
  - **Paciente** e **Data**;
  - **Refeições**: mudar horário e nome (a prévia mostra como fica no Word,
    ex.: `ALMOÇO – 12h30`), subir/descer, incluir ou excluir;
  - **Opções** de cada refeição: subir/descer, nova, duplicar, excluir, e editar
    os **alimentos (um por linha)** e a **Obs**. A OPÇÃO 1 é a refeição principal;
    a Obs dela vira a linha mesclada abaixo de todas as opções.
- Planos editados ficam marcados com **✎** na lista. **Desfazer edições** lê o PDF
  de novo. As edições valem só para o plano gerado; o PDF do Dietbox não é alterado.
- Opções deixadas vazias são ignoradas na hora de gerar.

### 2. Formatação
- **Tamanho da fonte** das refeições (10 a 16 pt; padrão 14 pt).
- **Redução automática** da fonte (até 11 pt) quando a refeição não couber numa
  página — pode ser desligada.
- **Cor do cabeçalho** (faixas REFEIÇÕES / OPÇÃO n), com seletor de cores.
- **Destacar "OU" em negrito** (liga/desliga).

As duas janelas usam a mesma paleta clara, definida em `tema.py`.

### 3. Saída e arquivos
- Gerar **Word e PDF**, **somente Word** ou **somente PDF**.
- **Pasta de saída** e **modelo Word** (em branco = padrão).
- **Nome do arquivo** com `{paciente}` e `{data}`
  (padrão: `Plano Alimentar - {paciente} - {data}`), com exemplo ao vivo.
- Ao terminar: **abrir a pasta** e/ou **abrir o PDF** gerado.

As escolhas das abas Formatação e Saída ficam salvas em `preferencias.json`
(nesta pasta) e são lembradas na próxima vez.

**Gerar plano selecionado** gera o plano em edição; **Gerar todos** gera todos os
PDFs da lista (cada um com as suas edições). O andamento e os avisos aparecem na
parte de baixo da janela.

## Modo terminal (sem interface)

`Gerar Plano Alimentar (terminal).bat` mantém o funcionamento antigo: escolhe os
PDFs e gera direto. Ou pelo terminal:

```bash
python gerar_plano.py "Plano alimentar ativo de Fulana.pdf"
```

Opções:

- `--saida PASTA`: salva os arquivos em outra pasta.
- `--nao-abrir`: não abre a pasta de saída no final.
- `--sem-pdf`: gera somente o Word.
- `--modelo ARQ.docx`: usa outro modelo de Word.
- É possível informar uma **pasta**. Nesse caso, o programa processa todos os PDFs
  da pasta que tenham "ativo" no nome.

Os arquivos são salvos na pasta **`Monta_Plano_Alimentar/output`**, com o nome
`Plano Alimentar - <Paciente> - <dd-mm-aaaa>.docx` e `.pdf`.

## Modelo

O modelo fica em `Monta_Plano_Alimentar/modelo/Modelo_Plano_Alimentar.docx` e contém
somente a capa, o cabeçalho e o rodapé. Para mudar a capa ou o logotipo, basta
editar esse arquivo no Word. As tabelas são criadas pelo programa.
