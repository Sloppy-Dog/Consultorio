# Monta Plano Alimentar (versão 5)

O programa lê o PDF **"Plano alimentar ativo"** exportado do Dietbox e gera
automaticamente o plano no **modelo Word personalizado**, já com a capa, e
uma **cópia em PDF**.

Na versão 5, o programa ganhou janelas (interface gráfica). Há duas, para gostos
diferentes:

- **Assistente em passos**: o jeito mais simples. Escolher o PDF, onde salvar,
  conferir e gerar.
- **Interface completa**: para corrigir o plano antes de gerar (refeições,
  opções e alimentos), mudar a formatação e escolher detalhes da saída.

Cada uma pode abrir com a **aparência clara** ou com os **botões em rosé metálico**
(o degradê do logotipo do modelo). O modo terminal, sem janela, continua disponível.

## Instalação (uma única vez)

1. Instale o Python 3.10 ou mais recente em https://www.python.org
   (marque **"Add Python to PATH"** durante a instalação).
   O Tkinter, usado pelas janelas, já vem com o instalador oficial do Python.
2. Abra o terminal na pasta `Monta_Plano_Alimentar` e rode:

```bash
pip install -r requirements.txt
```

O que o `requirements.txt` instala:

| Pacote | Para quê |
|--------|----------|
| `pdfplumber` | Ler o PDF do Dietbox. |
| `python-docx` | Montar o plano no Word. |
| `docx2pdf` (Windows e Mac) | Gerar o PDF pelo Microsoft Word. |
| `pywin32` (só Windows) | Gerar o PDF pelo Word em segundo plano, sem travar a janela. |

O PDF é gerado pelo **Microsoft Word**. Se o Word não estiver instalado,
o programa usa o **LibreOffice**, se ele estiver disponível.

Quem já tinha instalado antes da versão 5 não precisa fazer nada; rodar o
comando de novo também não faz mal.

## Qual atalho usar

Dê **duplo clique** no atalho desejado, dentro da pasta `Monta_Plano_Alimentar`:

| Atalho | Abre |
|--------|------|
| `Gerar Plano Alimentar (assistente).bat` | **Assistente em 4 passos**, aparência clara. |
| `Gerar Plano Alimentar (assistente - rosé metálico).bat` | Assistente com os **botões em rosé metálico**. |
| `Gerar Plano Alimentar.bat` | **Interface completa**, aparência clara. |
| `Gerar Plano Alimentar (interface completa - rosé metálico).bat` | Interface completa com os **botões em rosé metálico**. |
| `Gerar Plano Alimentar (terminal).bat` | Modo antigo, sem janela: escolhe os PDFs e gera direto. |

Também é possível **arrastar PDFs do Dietbox sobre um atalho**: eles já abrem na lista.

Todas as janelas usam o mesmo programa e **as mesmas preferências**: o que for
escolhido em uma vale para a outra.

## Assistente em passos

Os botões **Voltar / Avançar** levam por quatro telas. O topo mostra em que passo
você está; os passos concluídos ganham um ✓.

1. **Origem**: escolher o(s) PDF(s) "Plano alimentar ativo" do Dietbox
   (pode ser mais de um, para gerar vários planos de uma vez).
2. **Destino**: pasta de saída; gerar **Word e PDF**, **somente Word** ou
   **somente PDF**; abrir a pasta ao terminar.
3. **Conferir**: paciente e data (podem ser corrigidos aqui) e as refeições com as
   opções lidas do PDF. Clique no ▸ de uma refeição para ver os alimentos. Os
   avisos da leitura e o nome do arquivo que será criado aparecem embaixo.
4. **Gerar**: gera os arquivos, mostra o andamento e oferece **Abrir pasta**,
   **Abrir PDF** e **Gerar outro plano**.

A formatação (fonte, cor do cabeçalho, "OU" em negrito) e o padrão do nome do
arquivo seguem o que foi definido na interface completa. Para editar refeições e
opções, use a interface completa.

## Interface completa

À esquerda fica a lista de PDFs; à direita, três abas. Embaixo, o andamento, os
avisos e os botões **Gerar plano selecionado**, **Gerar todos** e
**Abrir pasta de saída**.

### Aba "Revisar e editar"
- **+ PDFs… / + Pasta…** adicionam os PDFs do Dietbox à lista (com a pasta, entram
  os PDFs com "ativo" no nome). **Remover** tira o PDF selecionado da lista.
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

### Aba "Formatação"
- **Tamanho da fonte** das refeições (10 a 16 pt; padrão 14 pt).
- **Redução automática** da fonte (até 11 pt) quando a refeição não couber numa
  página. Pode ser desligada.
- **Cor do cabeçalho** (faixas REFEIÇÕES / OPÇÃO n), com seletor de cores.
- **Destacar "OU" em negrito** (liga/desliga).
- **Restaurar padrão** volta tudo ao original do modelo.

### Aba "Saída e arquivos"
- Gerar **Word e PDF**, **somente Word** ou **somente PDF**.
- **Pasta de saída** e **modelo Word** (em branco = padrão).
- **Nome do arquivo** com `{paciente}` e `{data}`
  (padrão: `Plano Alimentar - {paciente} - {data}`), com exemplo ao vivo.
- Ao terminar: **abrir a pasta** e/ou **abrir o PDF** gerado.

**Gerar plano selecionado** gera o plano em edição; **Gerar todos** gera todos os
PDFs da lista, cada um com as suas edições.

## Preferências

As escolhas de formatação e de saída ficam salvas em `preferencias.json`, nesta
pasta, e são lembradas na próxima vez, nas duas janelas. Esse arquivo é pessoal
de cada computador e não vai para o GitHub. Para voltar ao padrão, basta apagá-lo.

## Aparência

- **Clara** (padrão): fundo quase branco e quente, campos brancos e contornos
  suaves. Os botões principais (Escolher PDF, Avançar, Gerar) são rosa com texto
  branco, para o usuário saber onde clicar.
- **Rosé metálico**: igual à clara, mas o fundo dos botões ganha o degradê rosa
  metálico das letras e das asas do logotipo do modelo (escuro em cima, brilho no
  meio, escurecendo embaixo). Os botões principais usam o degradê intenso; os
  demais, uma versão suave, baseada nas ondas dos cantos do modelo.

As cores ficam em `tema.py`. Para ajustar o rosé metálico (por exemplo, um brilho
mais forte ou mais sutil), altere as cores de `METAL_PRINCIPAL` e `METAL_SUAVE`.
Pelo terminal, a versão rosé metálico abre com `--metalico`:

```bash
python assistente.py --metalico
```

```bash
python interface.py --metalico
```

## Regras aplicadas no plano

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
  - **8 opções:** OPÇÕES 5 a 8, uma em cada coluna.
- Refeições com 4 a 8 opções podem aparecer no mesmo plano.
- Cada refeição aparece como **NOME DA REFEIÇÃO – HHhMM** (ex.: `ALMOÇO – 12h30`).
- A **Obs** da refeição principal (ex.: *Composição do Almoço…*) vira uma
  **célula mesclada** abaixo de todas as opções.
- A refeição com **uma única opção** (ex.: Ceia) ocupa as 4 colunas.
- Refeição com 2 ou 3 opções: as colunas que sobram recebem **"-"**.
- Refeição longa demais para uma página (comum com 5 opções ou mais) tem a fonte
  reduzida automaticamente de 14 pt para **12 pt** (ou 11 pt), para não ser
  cortada. O programa avisa quando isso acontece. *(Configurável na aba Formatação.)*
- A palavra **OU** é destacada em negrito. *(Configurável na aba Formatação.)*
- O cabeçalho (PACIENTE / Data / REFEIÇÕES / OPÇÕES) se repete em cada página,
  e nenhuma refeição é cortada entre duas páginas.

## Modo terminal (sem janela)

`Gerar Plano Alimentar (terminal).bat` mantém o funcionamento antigo: abre a
janela para escolher os PDFs e gera direto. Ou pelo terminal:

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

No modo terminal valem a formatação padrão e o nome padrão do arquivo. Os
arquivos são salvos na pasta **`Monta_Plano_Alimentar/output`**, com o nome
`Plano Alimentar - <Paciente> - <dd-mm-aaaa>.docx` e `.pdf`.

## Modelo

O modelo fica em `Monta_Plano_Alimentar/modelo/Modelo_Plano_Alimentar.docx` e contém
somente a capa, o cabeçalho e o rodapé. Para mudar a capa ou o logotipo, basta
editar esse arquivo no Word. As tabelas são criadas pelo programa. Também é
possível usar outro modelo, escolhido na aba **Saída e arquivos**.

## Arquivos da pasta

| Arquivo | O que é |
|---------|---------|
| `assistente.py` | Assistente em passos. |
| `interface.py` | Interface completa. |
| `gerar_plano.py` | Núcleo: lê o PDF e monta o Word e o PDF. Também é o modo terminal. |
| `tema.py` | Cores e aparência das janelas (clara e rosé metálico). |
| `*.bat` | Atalhos de duplo clique (veja "Qual atalho usar"). |
| `requirements.txt` | Pacotes do Python a instalar. |
| `modelo/` | Modelo Word (capa, cabeçalho e rodapé). |
| `output/` | Planos gerados (não vão para o GitHub). |
| `preferencias.json` | Preferências salvas pelas janelas (criado no primeiro uso). |
