# Conferência CI x BOM — agentes para ar-condicionado

Três agentes em Python que automatizam a conferência entre as **Commercial Invoices (CI / CIPL)** de um fornecedor
e o **B.O.M.** (lista de materiais) de modelos de ar-condicionado:

| # | Agente | O que faz | Saída |
|---|---|---|---|
| 1 | [Organizar CIs](agentes/1-organizar-cis) | Junta várias CIs num único Excel, uma aba por modelo, colunas padronizadas, IDU/ODU e Mock Up | `consolidado.xlsx` + relatório |
| 2 | [Verificação CI x BOM](agentes/2-verificacao) | Compara as CIs com o BOM e lista, por modelo, tudo o que está diferente | `verificacao_CI_x_BOM_<data>.xlsx` + `.txt` |
| 3 | [Adicionar novos itens](agentes/3-adicionar-novos-itens) | A partir do relatório do agente 2, propõe e grava no BOM os itens que faltam | proposta, BOM atualizado (com backup) |

Cada pasta tem a especificação do agente (`agente-*.md`), o script, os `.bat` para rodar com dois cliques e a
definição para o Claude Code em `.claude/agents/`.

> **Todos os dados deste repositório são fictícios.** Empresas, endereços, banco, modelos, códigos comerciais,
> part numbers, códigos B.O.M./EC, descrições, pesos, quantidades e preços foram inventados para teste e
> demonstração. O padrão de código comercial `ZPH[I/E][Q/F]nnnX7..` e a variante de produto `ECO` também são
> fictícios.

## Estrutura

```
agentes/
  1-organizar-cis/          consolidar_excel.py, CONSOLIDAR.bat, ENTRADA/, SAIDA/
  2-verificacao/            verificar_ci_bom.py, VERIFICAR.bat, ENTRADA/, SAIDA/
  3-adicionar-novos-itens/  adicionar_itens_bom.py, 1 - PREPARAR.bat, 2 - SIMULAR.bat, 3 - APLICAR NO BOM.bat
dados-ficticios/
  CIs/CI FICTICIA - formato agentes.xlsx       5 modelos (9K CH, 12K CO, 18K CH, 24K CO, 30K CH)
  BOM/B.O.M. - EXEMPLO FICTICIO.xlsx           BOM com 68 códigos e 11 abas de modelo
ferramentas/
  codificacao_exemplo.json    codificação de 10 dígitos de exemplo (tipos, grupos, subgrupos, origens)
  aplicar_codificacao.py      grava a codificação do JSON nas abas de estrutura do BOM
  gerar_dados_ficticios.py    gera a CI fictícia e o bom_spec.json (semente fixa)
  montar_bom_ficticio.py      monta o BOM fictício a partir de um BOM-modelo + bom_spec.json
  recalcular_no_excel.py      abre/salva no Excel para calcular as fórmulas
```

## Requisitos

- Python 3.10+ e `pip install -r requirements.txt`
- **Windows + Microsoft Excel** para a etapa APLICAR/SIMULAR do agente 3 e para as ferramentas que gravam no BOM
  (as fórmulas do BOM são preservadas porque a gravação é feita pelo próprio Excel). Os agentes 1 e 2 e a
  etapa PREPARAR do agente 3 só precisam do `openpyxl`.

## Exemplo completo com os dados fictícios

```bash
# 1) Organizar as CIs
python agentes/1-organizar-cis/consolidar_excel.py "dados-ficticios/CIs"

# 2) Verificar CI x BOM
python agentes/2-verificacao/verificar_ci_bom.py "dados-ficticios/CIs" --bom "dados-ficticios/BOM/B.O.M. - EXEMPLO FICTICIO.xlsx" --sem-janela

# 3) Adicionar os itens que faltam
python agentes/3-adicionar-novos-itens/adicionar_itens_bom.py preparar          # usa o relatório mais recente do agente 2
#    revise a proposta em agentes/3-adicionar-novos-itens/SAIDA (Aplicar, Qtd, Descrição em Português dos códigos novos)
python agentes/3-adicionar-novos-itens/adicionar_itens_bom.py aplicar --simular # grava numa cópia em SAIDA
python agentes/3-adicionar-novos-itens/adicionar_itens_bom.py aplicar           # grava no BOM (faz backup em BACKUPS/)
```

A base fictícia traz divergências de propósito, para os agentes encontrarem:

| Modelo | Divergência plantada | Quem trata |
|---|---|---|
| 9KCH | módulo Wi-Fi na CI, cadastrado mas não marcado no modelo | agente 3 (inclui no modelo) |
| 12KCO | código novo `1130610500` (barra de terminais) | agente 3 (cadastra) |
| 18KCH | código novo `1120310500` (espuma, no mock-up); amortecedor fora do modelo; quantidade diferente | agente 3 / relatório |
| 24KCO | abraçadeira em ODU e IDU fora do modelo (vira `XX`); part number diferente | agente 3 / relatório |
| 30KCH | código novo `1150810500`; código `1559990500` fora da codificação (fica para o usuário); quantidade diferente; item só no BOM | agente 3 / relatório |

Resultado esperado: o agente 2 aponta 4 itens fora do modelo e 4 códigos novos; o agente 3 aplica 7 linhas e
ignora 1 (`1559990500`, cujo grupo 55 não existe); rodando o agente 2 de novo, restam só as diferenças que o
agente 3 não trata (quantidade, part number, itens só no BOM) e o código ignorado.

## Regras principais

- **Modelo** pelo nome da aba da CI (`9K CH`, `18K CO`, `12K ECO CH`) ou pelo código comercial
  (`ZPH` + `I`=IDU/`E`=ODU + `Q`=CH/`F`=CO + capacidade + `X7` + sufixo; sufixo `EV` = variante ECO).
- **Mock-up:** toda peça com descrição ou indicação de *mock up* é classificada como mock-up; EC `220…`/`221…`
  é o próprio mock-up (IDU/ODU); o bloco da direita das CIPL (`IDU/ODU MOCK UP`) é a composição do mock-up.
- **Codificação B.O.M. de 10 dígitos** (exemplo, em [`ferramentas/codificacao_exemplo.json`](ferramentas/codificacao_exemplo.json)):

  | Dígitos | Campo | Valores |
  |---|---|---|
  | 1 | Tipo | `1` Componente, `2` Conjunto |
  | 2–3 | Grupo | `10` Gabinete e Plásticos, `11` Tubos e Trocadores, `12` Borrachas e Vedações, `13` Eletrônica, `14` Motores e Compressores, `15` Chaparia e Fixação, `16` Embalagem e Documentos, `17` Válvulas de Serviço, `20` Mock-up Interno, `21` Mock-up Externo, `30` Rótulos Técnicos, `90` Diversos |
  | 4–5 | Subgrupo | `01`, `02`… conforme a aba `Mapa Grupo x Subgrupo`; `99` = Outros |
  | 6 | Origem | `0` Nacional, `1` Importado, `2` Fabricação Interna |
  | 7–10 | Sequencial | único por tipo + grupo + subgrupo (a origem não reinicia o contador) |

  Exemplo: `1 13 04 1 0500` = componente, eletrônica, módulo de conectividade, importado, sequencial 0500.
  As fórmulas e listas do BOM leem a codificação das abas `Mapa Grupo x Subgrupo` e `CODIFICAÇÃO_AC`; para usar
  outra codificação, edite o JSON e rode `ferramentas/aplicar_codificacao.py` (se mudar os grupos de mock-up,
  ajuste também `PREFIXO_MOCKUP` em `verificar_ci_bom.py` e `RE_EC_MOCKUP` em `consolidar_excel.py`).
- Os agentes **nunca alteram as CIs**; o agente 3 só grava no BOM depois de backup e confere se o arquivo não foi
  aberto/alterado durante a gravação.

## Regerar os dados fictícios

```bash
python ferramentas/aplicar_codificacao.py "dados-ficticios/BOM/B.O.M. - EXEMPLO FICTICIO.xlsx" ferramentas/codificacao_exemplo.json
python ferramentas/gerar_dados_ficticios.py dados-ficticios/CIs ferramentas/bom_spec.json
python ferramentas/recalcular_no_excel.py "dados-ficticios/CIs/CI FICTICIA - formato agentes.xlsx"
python ferramentas/montar_bom_ficticio.py "dados-ficticios/BOM/B.O.M. - EXEMPLO FICTICIO.xlsx" ferramentas/bom_spec.json "dados-ficticios/BOM/B.O.M. - EXEMPLO FICTICIO.xlsx"
```
