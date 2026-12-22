# Processador de Alarmes

Aplicativo desktop em Windows Forms (.NET 10) para leitura, agrupamento e geração de resumos de alarmes industriais a partir de planilhas Excel (`.xlsx`).

## Funcionalidades

- **Importação facilitada:** suporte a *Drag & Drop* (arrastar e soltar) ou seleção manual do arquivo `.xlsx`.
- **Botão Limpar:** descarta o arquivo selecionado para escolher outro antes de processar.
- **Agrupamento inteligente:** lê a aba `Alarmes`, soma as ocorrências por `AL_GROUP + AL_TAG + AL_MESSAGE` e captura a primeira data/hora de ocorrência.
- **Geração automática de 3 abas:**
  1. `Alarmes` — dados consolidados e ordenados.
  2. `Resumo Alarmes Geral` — visão geral agrupada por grupo, tag e mensagem.
  3. `Resumo Alarmes` — planilha operacional com colunas de limites (`LLL/SDL_L`, `LL/SOL_L`, `L/NOL_L`, `H/NOL_H`, `HH/SOL_H`, `HHH/SDL_H`), leitura, setor, responsável, ação, última ação, total de ocorrências e primeira ocorrência.
- **Identificação automática de Setor:** preenche a coluna `SETOR` com base no prefixo da TAG (ex.: `DF70B` → `GVAP`, `DF20B` → `RPE`, `DF90C` → `ETA`).
- **Formatação pronta para uso:**
  - Cabeçalhos com fundo `RGB 0,79,0` e fonte `RGB 155,255,0`, negrito, centralizado e com quebra de linha.
  - Coluna `LEITURA` centralizada, com fundo azul (`RGB 0,176,240`) via formatação condicional ao ser preenchida.
  - Colunas de limites `C` a `H` com fundo cinza (`RGB 191,191,191`) via formatação condicional ao receber qualquer valor (inclusive `-` ou números decimais), sobrescrevendo cores manuais (ex.: amarelo).
  - Colunas numéricas `C` a `I` formatadas com 2 casas decimais (`0.00`).
  - Coluna `AÇÃO` com largura máxima de ~400 px (57 caracteres) e quebra de texto automática.
  - Filtro automático, primeira linha congelada, bordas finas e linhas de grade ativadas.
- **Nome de saída automático:** ao carregar `12_ALARMES_30112026_06122026.xlsx`, sugere salvar como `ALARMES_PROCESSADO_30112026_06122026.xlsx`.
- **Identidade visual:** logo do **ALE GROUP** exibido no topo da janela e ícone do executável/janela definido pelo `app.ico` — ambos embutidos no `.exe` (via `EmbeddedResource` + `ApplicationIcon`).

## Pré-requisitos

- Windows 10/11 x64
- [.NET 10 SDK](https://dotnet.microsoft.com/download) (apenas para compilar)
- O executável gerado é **autocontido**: não exige .NET instalado na máquina de destino.

## Como compilar e executar

Na raiz do projeto:

```bash
dotnet restore
dotnet build
dotnet run