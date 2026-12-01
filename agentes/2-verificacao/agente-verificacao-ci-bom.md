# Agente de Verificação CI x BOM

## Objetivo

Comparar as **CIs** (Commercial Invoice / CIPL do fornecedor) com o **BOM mais recente**
(`B.O.M. - EXEMPLO FICTICIO.xlsx`) e informar, **por modelo**, tudo o que estiver diferente.

## Entrada

- **BOM:** o arquivo mais recente do `B.O.M. - EXEMPLO FICTICIO`. Pode ser indicado de três formas:
  1. arrastando o arquivo sobre `VERIFICAR.bat` junto com as CIs;
  2. colocando o arquivo na pasta `ENTRADA` (o nome deve começar com `B.O.M`);
  3. escolhendo na janela que abre quando nenhum BOM foi indicado.
- **CIs:** um ou mais arquivos `.xlsx` no formato das CIPL do fornecedor (abas por modelo, cabeçalho com
  `COMMERCIAL CODE | PART NUMBER FACTORY | EC CODE | DESCRIPTION OF GOODS | ... | NET WEIGHT PER ITEM | ... | QTY UNIT`).

### Como a CI é lida

| Parte da CI | Como é interpretada |
|---|---|
| Nome da aba (`18K CH`, `30K CO DETALHADO`, `12K ECO CH`) | Modelo. Sem nome reconhecível, usa o código comercial. |
| Código comercial `ZPHI…` / `ZPHE…` | `I` = IDU (evaporadora), `E` = ODU (condensadora); `Q` = CH, `F` = CO; final `EV` = ECO |
| Bloco da esquerda, linha com EC `220…`/`221…` ou "IDU/ODU MOCK UP" | O próprio mock-up |
| Bloco da esquerda, demais linhas | Peças **separadas** (mock-up = NÃO) |
| Coluna "Packing Type" = MOCK UP (quando existir) | Peça do mock-up (SIM) |
| **Qualquer** indicação de "mock up" / "mock-up" / "mockup" na linha (descrição, EC, Packing Type…) | Peça do mock-up (SIM) — regra geral |
| Bloco da direita, linhas "IDU MOCK UP" / "ODU MOCK UP" | **Composição do mock-up** (mock-up = SIM) |
| Linha sem EC code | O código é encontrado pelo part number (CODIGOS col. Q, abas dos modelos col. V, outras linhas da CI) |

- Se existirem `X` e `X DETALHADO` no mesmo arquivo, só a aba DETALHADO é usada (a outra é a mesma lista sem a composição).
- Abas `PL` (packing list), `Planilha…` e abas de **PCB** (componentes eletrônicos das placas) são ignoradas e listadas nos avisos.
- O `12K ECO CH` da CI corresponde à aba `12K ECO` do BOM. Modelo da CI sem aba no BOM (ex.: `12K ECO CO`) é informado como "Modelo da CI não existe no BOM".

## O que é verificado (por modelo)

| Tipo | Regra |
|---|---|
| Na CI e não no modelo do BOM | Código existe na CODIGOS, mas não está marcado no modelo |
| Na CI e não cadastrado no BOM | Código (ou part number) não existe na CODIGOS |
| No BOM (importado) e não na CI | Item com origem IMPORTADO no modelo que não aparece em nenhuma CI do modelo. Se a CI do modelo só tiver o mock-up, só os itens de mock-up são cobrados |
| Unidade IDU/ODU diferente | Unidades da CI x REF do BOM |
| Quantidade diferente | Soma por aparelho na CI (separadas + composição do mock-up) x soma da Qtd do BOM |
| Part number diferente | Part number da CI não está entre os códigos do fabricante do BOM (aba do modelo e CODIGOS) |
| Peso diferente | Peso líquido por item da CI x peso do BOM, acima da tolerância (padrão 5%, `TOL_PESO` no script) |
| Mock-up diferente | SIM / NÃO / SIM / NÃO por unidade (só quando a CI traz a composição do mock-up) |

Quando há várias CIs do mesmo modelo, os itens são reunidos; a quantidade é conferida em cada CI separadamente
(sem somar CIs diferentes), dando preferência às que trazem a composição do mock-up.

## Saída

Na pasta `SAIDA`:

- `verificacao_CI_x_BOM_AAAA-MM-DD_HHMM.xlsx`
  - **Resumo**: uma linha por modelo, com a quantidade de diferenças de cada tipo e as CIs usadas;
  - **Diferenças**: todas as diferenças, com filtro (Modelo, Tipo, Código, Part number, Descrição, Unidade,
    Valor na CI, Valor no BOM, Observação, Fonte);
  - **uma aba por modelo** com as diferenças daquele modelo;
  - **Avisos**: abas ignoradas, linhas sem modelo, arquivos ilegíveis.
- `verificacao_CI_x_BOM_AAAA-MM-DD_HHMM.txt`: o resumo em texto.

## Regras

- Nunca alterar o BOM nem as CIs (só leitura).
- O BOM precisa ter sido salvo pelo Excel (o script lê os valores calculados das fórmulas).
- **Mock-up:** toda peça com descrição ou indicação de mock up é classificada como mock-up (SIM), na CI e no BOM
  (no BOM, descrição com "mock up" e coluna Mock-up vazia conta como SIM).
- Itens nacionais e locais (adesivos, etiquetas, gás, grampo, manuais) não são cobrados na CI.
