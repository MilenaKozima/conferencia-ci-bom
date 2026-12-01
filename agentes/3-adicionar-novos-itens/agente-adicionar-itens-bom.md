# Agente "Adicionar novos itens no BOM"

## Objetivo

Incluir no **B.O.M. - EXEMPLO FICTICIO** os itens que o **Agente de Verificação CI x BOM** apontou como
faltando, a partir da planilha de saída dele (`verificacao_CI_x_BOM_AAAA-MM-DD_HHMM.xlsx`).

Tipos de diferença tratados:

| Tipo no relatório | O que o agente faz |
|---|---|
| Na CI e não no modelo do BOM | Código já existe na CODIGOS → marca X/XX no modelo e cria a(s) linha(s) na DADOS_MODELOS |
| Na CI e não cadastrado no BOM | Código novo → cria a linha na CODIGOS (codificação do BOM), marca o modelo e cria a(s) linha(s) na DADOS_MODELOS |

As outras diferenças (quantidade, peso, part number, unidade, mock-up, itens do BOM que não estão na CI) **não** são
alteradas por este agente.

## Etapas

### 1 - PREPARAR (`1 - PREPARAR.bat`)

- Entrada: o relatório do verificador (arrastado sobre o .bat, ou o mais recente de `ENTRADA` ou de `..\2-verificacao\SAIDA`).
- Os valores de cada item vêm da **própria CI**, pela coluna "Fonte" do relatório: REF (ODU/IDU), Qtd, part number,
  descrição do fabricante, mock-up (SIM = composição do mock-up, NÃO = peça separada) e peso.
  As CIs são procuradas em `ENTRADA`, na pasta do relatório, em `..\2-verificacao\ENTRADA` e em
  `dados-ficticios\CIs` (outras pastas: `--cis PASTA`).
- Quando o mesmo item aparece em várias CIs, usa a CI que traz a composição do mock-up (DETALHADO) e cita as outras na Observação.
- Item em ODU **e** IDU → duas linhas (Seq 1 = ODU, Seq 2 = IDU → XX na CODIGOS).
- Saída: `SAIDA\proposta_novos_itens_<data>.xlsx`, aba **PROPOSTA** (uma linha por linha a criar na DADOS_MODELOS),
  abas LISTAS (listas suspensas da codificação) e INFO.

### 2 - Revisão pelo usuário (na proposta)

- **Aplicar** = SIM / NÃO.
- Conferir REF, Qtd, Mock-up e Peso.
- **Código novo** (linhas amarelas): preencher TIPO, GRUPO, SUBGRUPO, ORIGEM e Descrição em Português
  (a Descrição em Inglês já vem da CI). Basta preencher a 1ª linha de cada part number: as outras linhas do mesmo
  PN (outros modelos) usam o mesmo código.
  - Se a CI já traz um código de 10 dígitos que segue a codificação do BOM (ex.: `1130410500`), a codificação vem preenchida
    pelos dígitos e o código é criado **com esse mesmo número**.
  - Se o item já tem código no BOM (com outro part number), digitar o Código B.O.M. em vez da codificação.

### 3 - SIMULAR (`2 - SIMULAR.bat`) — opcional

Faz tudo numa cópia: `SAIDA\BOM SIMULADO - novos itens <data>.xlsx`. O BOM não muda.

### 4 - APLICAR (`3 - APLICAR NO BOM.bat`)

- Pede confirmação. O BOM precisa estar **fechado** (se estiver aberto por alguém, o agente para).
- Edita uma cópia local pelo Excel (fórmulas preservadas) e, no fim, confere se o BOM não foi aberto/alterado
  nesse meio tempo; então grava o **backup** em `BACKUPS\ (ao lado do BOM)\... - backup antes de novos itens CI <data>.xlsx`
  e substitui o BOM.
- Gravação:
  - **CODIGOS** (código novo): A–D (codificação), J (sequencial = próximo livre do TIPO+GRUPO+SUBGRUPO, a origem
    não reinicia; ou os 4 últimos dígitos do código da CI), L, M, O (peso de referência), Q (part number).
    Se o part number já existir na CODIGOS, usa o código existente.
  - **CODIGOS** colunas R–AB: `X` (1 linha) ou `XX` (ODU + IDU) no modelo.
  - **DADOS_MODELOS**: B Modelo, C Código, D Seq, F REF, G Qtd, H Código fabricante, I Descrição fabricante,
    J Remark ("Incluído pelo agente (CI …) em dd/mm/aaaa"), K Mock-up, L Peso do modelo.
- Conferência depois de recalcular: Verificador da DADOS_MODELOS = OK e Pendências da CODIGOS = OK.
- Saída: `SAIDA\resultado_aplicacao_<data>.xlsx` (APLICADA / APLICADA - CONFERIR / IGNORADA, com o motivo).

## Regras

- **Mock-up:** toda peça com descrição ou indicação de mock up (texto "mock up" na CI ou no BOM, ou código 220…/221…)
  vai com Mock-up = SIM na proposta.

- Nunca sobrescreve: item que já está no modelo (X na CODIGOS ou linha na DADOS_MODELOS) é ignorado.
- Linha de código novo sem codificação completa é ignorada (e informada).
- Codificação que não fecha (subgrupo fora do grupo, ou que gera código diferente do da CI) é desfeita e informada.
- Limites atuais: CODIGOS até a linha 700, DADOS_MODELOS até a linha 3000 (o agente para se faltar linha com fórmula).
- Usa as funções de leitura de CI do `..\2-verificacao\verificar_ci_bom.py` (mesma interpretação das CIs).
- Depois de aplicar, rodar o verificador de novo para conferir.
