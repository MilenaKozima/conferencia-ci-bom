# Monta um B.O.M. fictício a partir de um BOM-modelo (a estrutura: abas, fórmulas, codificação) e do
# bom_spec.json gerado por gerar_dados_ficticios.py. Apaga os dados digitados do modelo e grava os da spec.
# Uso (Windows + Excel):
#   python montar_bom_ficticio.py "<BOM modelo.xlsx>" bom_spec.json "<destino.xlsx>"
import json
import os
import re
import shutil
import sys

import openpyxl
import win32com.client as w32

modelo, spec_p, dst = sys.argv[1:4]
spec = json.load(open(spec_p, encoding="utf-8"))
COLS = {"9KCO": "R", "9KCH": "S", "12KCO": "T", "12KCH": "U", "12K ECO": "V", "18KCO": "W", "18KCH": "X",
        "24KCO": "Y", "24KCH": "Z", "30KCO": "AA", "30KCH": "AB"}

# codificação (grupos/subgrupos) lida da aba "Mapa Grupo x Subgrupo" do modelo
M = openpyxl.load_workbook(modelo, data_only=True)["Mapa Grupo x Subgrupo"]
mapa = {}
for c in range(3, M.max_column + 1):
    h = M.cell(2, c).value
    m = re.search(r"\[(\d\d)\]", str(h or ""))
    if m:
        mapa[m.group(1)] = {"nome": " ".join(str(h).split()),
                            "subs": {str(M.cell(r, 1).value): str(M.cell(r, c).value) for r in range(3, 103)
                                     if M.cell(r, c).value and str(M.cell(r, c).value).strip() not in ("—", "-")}}


# tipos (A2:B3) e origens (A12:B14) da aba CODIFICAÇÃO_AC
AC = openpyxl.load_workbook(modelo, data_only=True)["CODIFICAÇÃO_AC"]
tipos = {str(AC.cell(r, 2).value): AC.cell(r, 1).value for r in (2, 3)}
origens = {str(AC.cell(r, 2).value): AC.cell(r, 1).value for r in (12, 13, 14)}


def codif(cod):
    t, g, s, o = cod[0], cod[1:3], cod[3:5], cod[5]
    return tipos[t], mapa[g]["nome"], mapa[g]["subs"][s], origens[o], cod[6:]


if os.path.abspath(modelo) != os.path.abspath(dst):
    shutil.copyfile(modelo, dst)
xl = w32.DispatchEx("Excel.Application")
xl.Visible = False
xl.DisplayAlerts = False
try:
    wb = xl.Workbooks.Open(os.path.abspath(dst), UpdateLinks=0)
    xl.Calculation = -4135  # manual
    C, D = wb.Worksheets("CODIGOS"), wb.Worksheets("DADOS_MODELOS")
    for ws in (C, D):
        if ws.AutoFilterMode and ws.FilterMode:
            ws.ShowAllData()
    # só as colunas DIGITADAS são apagadas/gravadas (as demais têm fórmulas)
    for rng in ("A2:D700", "J2:J700", "L2:Q700", "R2:AB700"):
        C.Range(rng).ClearContents()
    for rng in ("B2:D3000", "F2:L3000"):
        D.Range(rng).ClearContents()

    marca = {}
    for mod, linhas in spec["modelos"].items():
        for ln in linhas:
            marca.setdefault(ln["cod"], {}).setdefault(mod, 0)
            marca[ln["cod"]][mod] += 1
    rows = []
    for cod in sorted(spec["codigos"]):
        c = spec["codigos"][cod]
        tipo, g, s, o, seq = codif(cod)
        row = {"A": tipo, "B": g, "C": s, "D": o, "J": "'" + seq, "L": c["pt"], "M": c["en"],
               "O": c["peso"] if c["peso"] is not None else "", "Q": "'" + c["pn"]}
        for mod, n in marca.get(cod, {}).items():
            row[COLS[mod]] = "X" * n
        rows.append(row)
    letras = [chr(65 + i) for i in range(26)] + ["AA", "AB"]
    n = len(rows) + 1
    for a, b in (("A", "D"), ("J", "J"), ("L", "Q"), ("R", "AB")):
        cols = letras[letras.index(a):letras.index(b) + 1]
        C.Range(f"{a}2:{b}{n}").Value = [tuple(r.get(L, "") for L in cols) for r in rows]

    drows = []
    for mod, linhas in spec["modelos"].items():
        por_cod = {}
        for ln in linhas:
            por_cod.setdefault(ln["cod"], []).append(ln)
        for cod in sorted(por_cod):
            for seq, ln in enumerate(sorted(por_cod[cod], key=lambda l: 0 if l["und"] == "ODU" else 1), 1):
                drows.append((mod, "'" + cod, seq, ln["und"], ln["qtd"], "'" + ln["pn"], ln["fab"], "", ln["mock"],
                              ln["peso"] if ln["peso"] is not None else ""))
    D.Range(f"B2:D{len(drows) + 1}").Value = [r[:3] for r in drows]
    D.Range(f"F2:L{len(drows) + 1}").Value = [r[3:] for r in drows]
    xl.Calculation = -4105
    xl.CalculateFull()
    wb.RemovePersonalInformation = True
    wb.Save()
    wb.Close(False)
    print(f"CODIGOS: {len(rows)} códigos | DADOS_MODELOS: {len(drows)} linhas -> {dst}")
finally:
    xl.Quit()
