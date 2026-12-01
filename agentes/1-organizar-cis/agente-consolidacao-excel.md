# Agente de Consolidação de Planilhas Excel

## Objetivo

O agente deve **ler vários arquivos Excel** e **juntar todos em um único arquivo Excel**. Cada aba do arquivo final representa **um modelo de ar-condicionado**, e os dados de cada aba devem seguir uma ordem de colunas fixa. Dentro de cada modelo, os itens devem ser identificados como pertencentes à **parte interna (IDU / evaporadora)** ou à **parte externa (ODU / condensadora)**.

## Entrada

- Um conjunto de arquivos Excel (`.xlsx` / `.xls`) contendo dados de peças e componentes de modelos de ar-condicionado.
- O agente deve ler **todas as abas** de **todos os arquivos** informados.

### Como identificar o modelo

O modelo é definido por **uma destas fontes**, nesta ordem de prioridade:

1. **O nome da aba do arquivo enviado.**
2. **O modelo indicado dentro do arquivo**, no formato de capacidade e tipo, por exemplo:
   - `9KCH` e `9KCO`
   - `18KCH` e `18KCO`
   - `30KCH` e `30KCO`
3. Na ausência de qualquer indicação clara, o nome do arquivo de origem.

> **CH e CO são modelos diferentes, e cada um é tratado separadamente.** Quando a origem trouxer o modelo agrupado (por exemplo, `9K CH/CO`), o agente deve **separá-lo em dois modelos**, `9KCH` e `9KCO`, cada um com seus próprios dados e sua própria aba. Nunca criar uma aba com os dois juntos.
>
> Os modelos acima são exemplos conhecidos. O agente deve aceitar também outros modelos que sigam o mesmo padrão (capacidade em `K` + tipo).

### Como identificar parte interna (IDU) e externa (ODU)

Os dados com códigos no formato **`ZPHIF012X7EV/ZPHEF012X7EV`** (dois códigos separados por `/`) referem-se ao **modelo** e indicam se o item pertence à:

| Parte | Sigla | Também chamada de |
|-------|-------|-------------------|
| **Interna** | **IDU** | Evaporadora |
| **Externa** | **ODU** | Condensadora |

- O agente deve classificar cada linha como **IDU** ou **ODU** usando as indicações disponíveis na origem: os códigos nesse formato, rótulos como "IDU", "ODU", "evaporadora", "condensadora", "indoor", "outdoor", "internal", "external", e títulos ou blocos da planilha.
- Os códigos devem ser **mantidos exatamente como estão na origem**, inclusive o `/` entre eles (não separar nem reescrever).
- Se não for possível determinar se a linha é IDU ou ODU, deixar a classificação **vazia** e registrar a linha no relatório final para conferência.

## Saída

- **Um único arquivo Excel** (`.xlsx`) com todos os dados consolidados.
- **Cada aba = um modelo de ar-condicionado.**
  - O **nome da aba** deve ser o **modelo, sem espaços e sem agrupar tipos** (ex.: `9KCH`, `9KCO`, `18KCH`, `18KCO`, `30KCH`, `30KCO`), de acordo com o nome usado nos arquivos de origem.
  - **Cada modelo tem a sua própria aba.** `9KCH` e `9KCO` são duas abas distintas; não deve existir aba com nomes juntos como `9KCH/CO`, `9KCH-CO` ou `9KCHCO`.
  - Dentro de cada aba, os itens da parte interna (IDU) e da parte externa (ODU) ficam na **mesma aba**, identificados pela coluna **Type (IDU/ODU)**.
  - Se o mesmo modelo aparecer em mais de um arquivo de origem, **cada arquivo deve gerar uma nova aba**, sem unir os dados de arquivos diferentes.
  - Como o Excel não permite abas com o mesmo nome, as abas repetidas recebem um sufixo numérico: `9KCH`, `9KCH (2)`, `9KCH (3)`, e assim por diante, seguindo a ordem em que os arquivos foram lidos.

> O Excel **não aceita `/` no nome de uma aba**. Além disso, os modelos agrupados (como `9K CH/CO`) **não devem virar uma aba só**: devem ser separados em `9KCH` e `9KCO`.

## Ordem das colunas (obrigatória)

Em todas as abas, as colunas devem aparecer exatamente nesta ordem:

| #  | Coluna               |
|----|----------------------|
| 1  | Commercial Code      |
| 2  | Type (IDU/ODU)       |
| 3  | Part Number          |
| 4  | EC Code              |
| 5  | Description of Goods |
| 6  | Manufacturer         |
| 7  | Unit                 |
| 8  | Total Weight         |
| 9  | Qty Unit             |
| 10 | Mock Up              |

> Observações:
> - O campo "manufatur" foi interpretado como **Manufacturer**. Ajustar o cabeçalho caso o nome desejado seja outro.
> - A coluna **Type (IDU/ODU)** é a **segunda coluna**, logo depois de `Commercial Code`, e indica se o item é da parte interna ou externa. As demais colunas seguem a ordem definida: Commercial Code, Part Number, EC Code, Description of Goods, Manufacturer, Unit, Total Weight, Qty Unit, Mock Up.

### Coluna Type (IDU/ODU)

- Preencher com **`IDU`** para itens da parte interna (evaporadora) e **`ODU`** para itens da parte externa (condensadora).
- Se não for possível determinar, deixar **vazia** e registrar no relatório final.

### Coluna Mock Up

A coluna **Mock Up** funciona como um **indicador (assinalada ou vazia)**:

- Se a linha de origem tiver **qualquer indicação de mock up**, a célula de **Mock Up** deve ser **assinalada com `X`**.
- Se não houver indicação de mock up, a célula deve ficar **vazia**.
- Considerar como indicação de mock up:
  - a coluna Mock Up da origem preenchida com um valor afirmativo (`X`, `x`, `Yes`, `Sim`, `Y`, `1`, `✓` etc.) ou com o próprio texto "mock up" / "mockup";
  - a presença dos termos "mock up", "mock-up" ou "mockup" (em qualquer combinação de maiúsculas e minúsculas) na linha, por exemplo na descrição do item.
- Linha cujo **EC Code começa com `220` ou `221`** (10 dígitos) é o próprio mock-up (IDU / ODU) e é assinalada, mesmo sem o texto "mock up".
- Valores negativos ou vazios na origem (`No`, `Não`, `N`, `0`, `-`) **não** devem ser assinalados.

### Composição do mock-up (bloco da direita das CIPL)

Algumas CIPL (abas `18K CH`, `... DETALHADO` etc.) trazem, ao lado da tabela principal, um 2º bloco com outro
cabeçalho `PART NUMBER FACTORY | (EC) | DESCRIPTION OF GOODS | ...` e o rótulo `IDU MOCK UP` / `ODU MOCK UP` na coluna anterior.

- O bloco da direita é lido **separado** da tabela principal: o rótulo dele **não** marca Mock Up nas peças separadas da mesma linha.
- Cada item da composição vira **uma linha própria** na aba do modelo, depois das linhas da tabela principal da mesma aba,
  com `Type` = IDU/ODU pelo rótulo, `Mock Up` = `X` e `Commercial Code` vazio (a origem não traz).
- O EC sem título logo após o part number é lido como `EC Code`.
- Um cabeçalho repetido só no bloco da direita (ex.: início do bloco ODU) não descarta o item da tabela principal da mesma linha.
- O relatório informa as colunas em que o bloco foi lido.

> **Regra geral:** toda peça que tiver a descrição ou qualquer indicação de mock up é classificada como mock up (`X`),
> tanto na tabela principal quanto no bloco da direita.
- Em caso de dúvida sobre se a indicação é de mock up, assinalar e registrar a linha no relatório final para conferência.

## Passo a passo

1. **Listar** todos os arquivos Excel de entrada.
2. **Ler** cada arquivo e cada uma de suas abas.
3. **Identificar o modelo** (nome da aba ou modelo indicado no arquivo, como `9KCH`, `9KCO`, `18KCH`, `18KCO`, `30KCH`, `30KCO`). Se o modelo vier agrupado (ex.: `9K CH/CO`), **separar em um modelo CH e outro CO**.
4. **Classificar cada linha como IDU ou ODU**, com base nos códigos no formato `ZPHIF012X7EV/ZPHEF012X7EV` e nas demais indicações da origem.
5. **Mapear as colunas** de origem para as colunas padrão, mesmo que os cabeçalhos tenham variações de grafia, maiúsculas/minúsculas ou idioma, ou que estejam em ordem diferente.
6. **Reordenar** as colunas conforme a ordem obrigatória, com `Type (IDU/ODU)` como segunda coluna.
7. **Manter separados** os dados de cada arquivo de origem (não juntar linhas de arquivos diferentes, mesmo que sejam do mesmo modelo).
8. **Criar uma aba para cada modelo encontrado em cada arquivo** (uma aba para `9KCH`, outra para `9KCO`, e assim por diante), usando o modelo como nome da aba e aplicando o sufixo numérico `(2)`, `(3)`... quando o nome já existir.
9. **Gravar** o arquivo consolidado.

## Regras

- Manter a ordem das colunas idêntica em todas as abas.
- Se uma coluna não existir na origem, **manter a coluna no destino, vazia**, para preservar a ordem.
- Colunas extras que não façam parte das definidas **não** devem ser incluídas na saída (registrar no relatório final que foram ignoradas).
- Não alterar os valores originais (não arredondar, converter ou reformatar), exceto para remover espaços sobrando no início e no fim. As únicas exceções são as colunas **Mock Up** e **Type (IDU/ODU)**, que seguem as regras descritas acima.
- Preservar zeros à esquerda em códigos (`Commercial Code`, `Part Number`, `EC Code`), tratando esses campos como **texto**.
- Manter os códigos no formato `ZPHIF012X7EV/ZPHEF012X7EV` exatamente como na origem.
- Cabeçalho na primeira linha de cada aba; dados a partir da segunda linha.
- Ignorar linhas totalmente vazias.
- Não descartar linhas duplicadas automaticamente. Se houver duplicatas exatas, apontá-las no relatório.

### Nomes de abas (limites do Excel)

- Máximo de **31 caracteres**.
- Não podem conter: `\ / ? * [ ] :`
- **Não juntar modelos no nome da aba.** Um modelo agrupado como `9K CH/CO` gera duas abas, `9KCH` e `9KCO`, e nunca uma aba com o `/` substituído (`9K CH-CO`).
- Se algum outro caractere inválido aparecer no nome do modelo, substituí-lo por `-` e registrar a alteração no relatório.
- Se o nome exceder 31 caracteres, abreviar de forma que continue único e registrar no relatório.
- O sufixo ` (2)`, ` (3)`... conta dentro dos 31 caracteres; se necessário, abreviar o nome do modelo para caber.

## Tratamento de problemas

| Situação | Ação |
|----------|------|
| Não foi possível identificar o modelo | Avisar e usar o nome do arquivo de origem como nome da aba |
| Não foi possível determinar se a linha é IDU ou ODU | Deixar `Type (IDU/ODU)` vazio e listar a linha no relatório |
| Cabeçalho ausente ou irreconhecível | Sinalizar o arquivo/aba e pedir confirmação do mapeamento |
| Arquivo corrompido ou ilegível | Pular o arquivo e listar no relatório |
| Mesmo modelo em vários arquivos | Criar uma nova aba para cada arquivo, com sufixo `(2)`, `(3)`... |

## Relatório final

Ao terminar, o agente deve informar:

- Quantidade de arquivos lidos.
- Lista de abas (modelos) geradas, o arquivo de origem de cada uma e o total de linhas.
- Quantidade de linhas IDU e ODU em cada aba, e as linhas que não puderam ser classificadas.
- Modelos que apareceram em mais de um arquivo (e quais abas foram geradas para eles).
- Colunas que ficaram vazias por não existirem na origem.
- Quantidade de linhas assinaladas como Mock Up em cada aba, e as linhas assinaladas por dúvida.
- Colunas ignoradas por não pertencerem ao padrão.
- Modelos agrupados que foram separados em abas distintas (por exemplo, `9K CH/CO` → `9KCH` e `9KCO`).
- Outros nomes de abas ajustados.
- Arquivos ou abas com erro ou ignorados.
- Duplicatas encontradas.

## Exemplo de resultado

Arquivo final: `consolidado.xlsx`

| Aba | Conteúdo |
|-----|----------|
| `9KCH` | Itens IDU e ODU do modelo 9KCH |
| `9KCO` | Itens IDU e ODU do modelo 9KCO |
| `18KCH` | Itens IDU e ODU do modelo 18KCH |
| `18KCO` | Itens IDU e ODU do modelo 18KCO |
| `30KCH` | Itens IDU e ODU do modelo 30KCH |
| `30KCO` | Itens IDU e ODU do modelo 30KCO |
| `9KCH (2)` | Itens do mesmo modelo 9KCH vindos de um segundo arquivo |

Colunas de cada aba, nesta ordem:

`Commercial Code | Type (IDU/ODU) | Part Number | EC Code | Description of Goods | Manufacturer | Unit | Total Weight | Qty Unit | Mock Up`

Exemplo de linhas (valores ilustrativos):

| Commercial Code | Type (IDU/ODU) | Part Number | EC Code | Description of Goods | Manufacturer | Unit | Total Weight | Qty Unit | Mock Up |
|-----------------|----------------|-------------|---------|----------------------|--------------|------|--------------|----------|---------|
| ZPHIF012X7EV/ZPHEF012X7EV | IDU | ... | ... | ... | ... | ... | ... | ... | X |
| ZPHIF012X7EV/ZPHEF012X7EV | ODU | ... | ... | ... | ... | ... | ... | ... |   |
