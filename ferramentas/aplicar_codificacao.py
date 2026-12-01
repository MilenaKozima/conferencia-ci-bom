# Escreve a codificação de codificacao_exemplo.json nas abas de estrutura de um B.O.M.:
# 'Mapa Grupo x Subgrupo', 'CODIFICAÇÃO_AC' (tipos e origens), 'Regra de Codificação' e 'Próximo Sequencial'.
# As fórmulas do BOM (listas suspensas, código, verificador) passam a usar a codificação nova automaticamente.
# Os dados (CODIGOS / DADOS_MODELOS) NÃO são convertidos: rode depois montar_bom_ficticio.py.
# Uso (Windows + Excel): python aplicar_codificacao.py "<BOM.xlsx>" codificacao_exemplo.json
import json
import os
import sys

import win32com.client as w32

bom, cfg_p = sys.argv[1:3]
cfg = json.load(open(cfg_p, encoding="utf-8"))
COLS_GRUPO = ["C", "D", "E", "F", "G", "H", "I", "J", "K", "L", "M", "CX"]  # colunas lidas pela CODIFICAÇÃO_AC
assert len(cfg["grupos"]) == len(COLS_GRUPO), "o modelo de BOM tem 12 posições de grupo"
tipo_nome = {c: n for n, c in cfg["tipos"]}

xl = w32.DispatchEx("Excel.Application")
xl.Visible = False
xl.DisplayAlerts = False
try:
    wb = xl.Workbooks.Open(os.path.abspath(bom), UpdateLinks=0)
    xl.Calculation = -4135

    # 1) Mapa Grupo x Subgrupo
    M = wb.Worksheets("Mapa Grupo x Subgrupo")
    M.Range("C2:CX102").ClearContents()
    codigos_linha = [str(M.Cells(r, 1).Text).zfill(2) for r in range(3, 103)]
    for col, g in zip(COLS_GRUPO, cfg["grupos"]):
        M.Range(f"{col}2").Value = f"{g['nome']}\n[{g['cod']}]"
        usados = sorted(s for s in g["subs"] if s != "99")
        ult = max(int(s) for s in usados) if usados else 0
        vals = []
        for cod in codigos_linha:
            if cod in g["subs"]:
                vals.append((g["subs"][cod],))
            elif int(cod) <= ult:
                vals.append(("—",))
            else:
                vals.append(("",))
        M.Range(f"{col}3:{col}102").Value = vals

    # 2) CODIFICAÇÃO_AC: tipos (A2:B3) e origens (A12:B14)
    A = wb.Worksheets("CODIFICAÇÃO_AC")
    A.Range("A2:B3").Value = [(n, int(c)) for n, c in cfg["tipos"]]
    A.Range("A12:B14").Value = [(n, int(c)) for n, c in cfg["origens"]]

    # 3) Regra de Codificação
    R = wb.Worksheets("Regra de Codificação")
    R.Range("A3:F7").ClearContents()
    grupos_txt = " | ".join(f"{g['cod']}={g['nome']}" for g in cfg["grupos"])
    tipos_txt = "\n".join(f"{c} = {n}" for n, c in cfg["tipos"])
    orig_txt = "\n".join(f"{c} = {n}" for n, c in cfg["origens"])
    g0 = cfg["grupos"][1]
    R.Range("A3:F7").Value = [
        ("1", "1", "Tipo de item", tipos_txt, "1xxxxxxxxx → Componente\n2xxxxxxxxx → Conjunto", "Primeiro dígito à esquerda"),
        ("2–3", "2", "Código do grupo", grupos_txt, f"1 {g0['cod']} xx x xxxx → {g0['nome']}",
         "Grupos definidos na aba 'Mapa Grupo x Subgrupo'"),
        ("4–5", "2", "Código do subgrupo", "01, 02, … = linha do subgrupo no Mapa\n99 = Outros",
         f"1 {g0['cod']} 01 x xxxx → {g0['subs']['01']}", "Ver aba 'Mapa Grupo x Subgrupo'"),
        ("6", "1", "Origem do item", orig_txt, f"1 {g0['cod']}01 1 xxxx → {g0['subs']['01']} importado",
         "A origem NÃO reinicia o sequencial."),
        ("7–10", "4", "Sequencial", "0001 a 9999\nÚnico por Tipo + Grupo + Subgrupo",
         f"1 {g0['cod']}01 0 0001\n1 {g0['cod']}01 1 0002", "Contador contínuo, independente da origem"),
    ]

    # 4) Próximo Sequencial: tabela TIPO + GRUPO + SUBGRUPO
    P = wb.Worksheets("Próximo Sequencial")
    P.Range("A2").Value = ("Regra: o sequencial (dígitos 7–10) é único por TIPO + GRUPO + SUBGRUPO; a origem (dígito 6) "
                           f"NÃO reinicia o contador. Exemplo: {g0['subs']['01']} (1|{g0['cod']}|01) pode ter "
                           "0001-Nacional, 0002-Importado, 0003-Nacional…")
    ult_linha = P.UsedRange.Row + P.UsedRange.Rows.Count - 1
    linhas = []
    for g in cfg["grupos"]:
        t = g["tipo"]
        for s, nome in sorted(g["subs"].items()):
            linhas.append((f"{t} – {tipo_nome[t]}", "'" + g["cod"], g["nome"], "'" + s, nome, "'" + t + g["cod"] + s))
    assert len(linhas) <= ult_linha - 3, "faltam linhas com fórmula na aba Próximo Sequencial"
    P.Range(f"A4:F{ult_linha}").ClearContents()
    P.Range(f"A4:F{len(linhas) + 3}").Value = linhas
    P.Range(f"G{len(linhas) + 4}:H{ult_linha}").ClearContents()

    xl.Calculation = -4105
    xl.CalculateFull()
    wb.RemovePersonalInformation = True
    wb.Save()
    wb.Close(False)
    print(f"Codificação aplicada: {len(cfg['grupos'])} grupos, {len(linhas)} combinações tipo+grupo+subgrupo.")
finally:
    xl.Quit()
