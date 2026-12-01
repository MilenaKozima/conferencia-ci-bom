# -*- coding: utf-8 -*-
"""
Agente "Adicionar novos itens no BOM" - Ar-Condicionado
Especificação: agente-adicionar-itens-bom.md (nesta pasta).

Lê a planilha de saída do Agente de Verificação CI x BOM (verificacao_CI_x_BOM_*.xlsx) e inclui no
B.O.M. - EXEMPLO FICTICIO os itens que estão na CI e faltam no BOM. Trabalha em DUAS etapas:

  1. PREPARAR  -> gera SAIDA\\proposta_novos_itens_<data>.xlsx (uma linha por linha a criar na DADOS_MODELOS).
                  Os dados (REF, Qtd, part number, descrição, mock-up, peso) vêm da própria CI, pela coluna
                  "Fonte" do relatório. Itens sem código no BOM ficam com a codificação para o usuário preencher.
  2. APLICAR   -> lê a proposta revisada (só as linhas com Aplicar = SIM) e grava no BOM pelo Excel:
                  CODIGOS (código novo + X/XX do modelo) e DADOS_MODELOS (uma linha por Modelo+Código+Seq).
                  Sempre faz backup antes, na pasta BACKUPS do BOM.

Uso:
    python adicionar_itens_bom.py preparar [RELATORIO.xlsx] [--bom BOM] [--cis PASTA ...]
    python adicionar_itens_bom.py aplicar  [PROPOSTA.xlsx]  [--bom BOM] [--simular]
Sem arquivo: preparar usa o relatório mais recente da pasta ENTRADA (ou de ..\\2-verificacao\\SAIDA);
aplicar usa a proposta mais recente da pasta SAIDA.
--simular grava o resultado numa cópia em SAIDA, sem tocar no BOM original.
"""
import argparse
import datetime as dt
import glob
import importlib.util
import os
import re
import shutil
import sys
import tempfile
import threading
import time
from collections import OrderedDict, defaultdict

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

AQUI = os.path.dirname(os.path.abspath(__file__))
BOM_PADRAO = os.path.join(os.path.dirname(os.path.dirname(AQUI)), "dados-ficticios", "BOM", "B.O.M. - EXEMPLO FICTICIO.xlsx")
PASTAS_CI_PADRAO = [os.path.join(os.path.dirname(os.path.dirname(AQUI)), "dados-ficticios", "CIs")]
LIMITE_CODIGOS = 700      # fórmulas da CODIGOS vão até esta linha
LIMITE_DADOS = 3000       # fórmulas da DADOS_MODELOS vão até esta linha
TEMPO_MAX_EXCEL = 15 * 60  # segundos; depois disso a instância do Excel aberta pelo script é encerrada

# ------------------------------------------------------------------ funções do verificador (mesma leitura de CI)
_cands = [os.path.join(AQUI, "verificar_ci_bom.py"),
          os.path.join(os.path.dirname(AQUI), "2-verificacao", "verificar_ci_bom.py")]
_vpath = next((p for p in _cands if os.path.isfile(p)), None)
if not _vpath:
    raise SystemExit("ERRO: não achei verificar_ci_bom.py (deve estar na pasta 2-verificacao ao lado desta).")
_spec = importlib.util.spec_from_file_location("verificar_ci_bom", _vpath)
V = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(V)
norm, txt, num, fmt = V.norm, V.txt, V.num, V.fmt

TIPO_NAO_NO_MODELO = "Na CI e não no modelo do BOM"
TIPO_NAO_CADASTRADO = "Na CI e não cadastrado no BOM"

COLS = OrderedDict([  # chave -> (título, largura)
    ("aplicar", ("Aplicar\n(SIM / NÃO)", 10)),
    ("situacao", ("Situação", 26)),
    ("modelo_ci", ("Modelo (CI)", 11)),
    ("aba", ("Aba no BOM", 10)),
    ("codigo", ("Código B.O.M.\n(vazio = código novo)", 14)),
    ("seq", ("Seq", 5)),
    ("ref", ("REF\n(ODU / IDU)", 8)),
    ("qtd", ("Qtd.", 7)),
    ("pn", ("Código Fabricante\n(part number)", 17)),
    ("desc_fab", ("Descrição Fabricante (CI)", 40)),
    ("mock", ("Mock-up\n(SIM / NÃO)", 10)),
    ("peso", ("Peso Líquido\ndo Modelo (kg)", 11)),
    ("remark", ("Remark", 30)),
    ("tipo", ("TIPO\n(código novo)", 22)),
    ("grupo", ("GRUPO\n(código novo)", 24)),
    ("subgrupo", ("SUBGRUPO\n(código novo)", 24)),
    ("origem", ("ORIGEM\n(código novo)", 11)),
    ("desc_pt", ("Descrição em Português\n(código novo)", 40)),
    ("desc_en", ("Descrição em Inglês\n(código novo)", 40)),
    ("desc_bom", ("Descrição na CODIGOS\n(informativo)", 40)),
    ("fonte", ("Fonte (CI / aba / linha)", 45)),
    ("obs", ("Observação", 50)),
])
CHAVES = list(COLS)


def col(k):
    return CHAVES.index(k) + 1


# =========================================================================================== PREPARAR
def ler_relatorio(caminho):
    wb = openpyxl.load_workbook(caminho, data_only=True, read_only=True)
    if "Diferenças" not in wb.sheetnames:
        raise SystemExit(f"ERRO: '{os.path.basename(caminho)}' não é um relatório do verificador (sem aba Diferenças).")
    info = {"bom": None, "cis": [], "abas": {}}
    rs = [list(r) for r in wb["Resumo"].iter_rows(values_only=True)] if "Resumo" in wb.sheetnames else []
    for r in rs[:4]:
        s = txt(r[0]) if r else ""
        if s.startswith("BOM:"):
            info["bom"] = s[4:].strip()
        if s.startswith("CIs:"):
            info["cis"] = [x.strip() for x in s[4:].split(";") if x.strip()]
    hi = next((i for i, r in enumerate(rs) if r and txt(r[0]) == "Modelo (CI)"), None)
    if hi is not None:
        for r in rs[hi + 1:]:
            if r and txt(r[0]):
                info["abas"][txt(r[0])] = txt(r[1])
    rows = [list(r) for r in wb["Diferenças"].iter_rows(values_only=True)]
    h = [norm(x) for x in rows[0]]
    ix = lambda key: next(i for i, x in enumerate(h) if x.startswith(norm(key)))
    c = {k: ix(t) for k, t in (("modelo", "Modelo"), ("tipo", "Tipo de diferen"), ("codigo", "Codigo"),
                                 ("pn", "Part number"), ("desc", "Descri"), ("unid", "Unidade"),
                                 ("fonte", "Fonte"))}
    difs = []
    for r in rows[1:]:
        tipo = txt(r[c["tipo"]])
        if tipo not in (TIPO_NAO_NO_MODELO, TIPO_NAO_CADASTRADO):
            continue
        difs.append({"modelo": txt(r[c["modelo"]]), "tipo": tipo, "codigo": txt(r[c["codigo"]]),
                     "pn": txt(r[c["pn"]]), "desc": txt(r[c["desc"]]), "unid": txt(r[c["unid"]]),
                     "fonte": txt(r[c["fonte"]])})
    return info, difs


def parse_fontes(s):
    out = []
    for parte in s.split(";"):
        m = re.match(r"^\s*(.+?) / (.+?) L(\d+)\s*$", parte)
        if m:
            out.append((m.group(1).strip(), m.group(2).strip(), int(m.group(3))))
    return out


def achar_ci(nome, pastas):
    for p in pastas:
        if not p or not os.path.isdir(p):
            continue
        f = os.path.join(p, nome)
        if os.path.isfile(f):
            return f
    for p in pastas:  # procura também em subpastas (1 nível)
        if p and os.path.isdir(p):
            achados = glob.glob(os.path.join(p, "*", nome))
            if achados:
                return achados[0]
    return None


def preparar(a):
    relatorio = a.arquivo or mais_recente([os.path.join(AQUI, "ENTRADA", "verificacao_CI_x_BOM_*.xlsx"),
                                           os.path.join(os.path.dirname(AQUI), "2-verificacao", "SAIDA",
                                                        "verificacao_CI_x_BOM_*.xlsx")])
    if not relatorio:
        print("ERRO: nenhum relatório do verificador encontrado (coloque-o em ENTRADA ou arraste sobre o .bat).")
        return 2
    print(f"Relatório: {relatorio}")
    info, difs = ler_relatorio(relatorio)
    bom = a.bom or info["bom"] or BOM_PADRAO
    bom = bom.replace("/", "\\") if bom.startswith("//") else bom
    if not os.path.isfile(bom):
        bom = BOM_PADRAO
    print(f"BOM:       {bom}")
    if not difs:
        print("O relatório não tem itens a incluir (tipos 'Na CI e não no modelo' / 'Na CI e não cadastrado').")
        return 0
    codigos, modelos = V.ler_bom(bom)
    listas = ler_listas(bom)

    # --- lê as CIs citadas nas fontes
    pastas = (a.cis or []) + [os.path.join(AQUI, "ENTRADA"), os.path.dirname(os.path.abspath(relatorio)),
                              os.path.join(os.path.dirname(AQUI), "2-verificacao", "ENTRADA")] + PASTAS_CI_PADRAO
    avisos, cache = [], {}

    def fonte_itens(arq, aba):
        if arq not in cache:
            p = achar_ci(arq, pastas)
            cache[arq] = V.ler_ci(p, avisos) if p else None
            if not p:
                avisos.append(f"CI não encontrada: {arq} (use --cis PASTA ou copie para ENTRADA). "
                              "Qtd, peso e mock-up desses itens ficaram em branco.")
        return [it for f in (cache[arq] or []) if f["aba"] == aba for it in f["itens"]], \
            any(f["detalhe"] for f in (cache[arq] or []) if f["aba"] == aba)

    # --- agrupa: (modelo, código ou PN) -> dados por unidade
    grupos = OrderedDict()
    for d in difs:
        chave = (d["modelo"], d["codigo"] or "PN:" + d["pn"])
        g = grupos.setdefault(chave, {"d": d, "fontes": []})
        g["fontes"] += [f for f in parse_fontes(d["fonte"]) if f not in g["fontes"]]

    linhas = []
    for (modelo, chave), g in grupos.items():
        d = g["d"]
        aba = info["abas"].get(modelo) or V.aba_bom(modelo, list(modelos)) or ""
        cod = d["codigo"]
        pn_rel = V.pns(d["pn"])
        por_fonte = []
        for arq, abaci, _ in g["fontes"]:
            its, detalhe = fonte_itens(arq, abaci)
            sel = [it for it in its if it["tipo"] != "PRODUTO_MOCK" and it.get("modelo") in (modelo, None) and
                   ((cod and it["ec"] == cod) or (it["pn"] and it["pn"] in pn_rel))]
            if sel:
                por_fonte.append((detalhe, f"{arq} / {abaci}", sel))
        por_fonte.sort(key=lambda x: not x[0])  # CIs com composição do mock-up primeiro
        unidades = OrderedDict()
        if por_fonte:
            _, src, sel = por_fonte[0]
            for it in sel:
                u = unidades.setdefault(it["unidade"] or "", {"qtd": 0.0, "mock": set(), "peso": None,
                                                              "pn": [], "desc": "", "src": src, "tem_qtd": False})
                if it["qtd"] is not None:
                    u["qtd"] += it["qtd"]
                    u["tem_qtd"] = True
                u["mock"].add("SIM" if it["tipo"] == "MOCK" or V.tem_mock(it["desc"]) else "NÃO")
                if u["peso"] is None and it["peso"] is not None:
                    u["peso"] = it["peso"]
                if it["pn"] and it["pn"] not in u["pn"]:
                    u["pn"].append(it["pn"])
                u["desc"] = u["desc"] or it["desc"]
        else:
            for un in (d["unid"].split("/") if d["unid"] else [""]):
                unidades[un] = {"qtd": None, "mock": set(), "peso": None, "pn": sorted(pn_rel), "desc": d["desc"],
                                "src": "", "tem_qtd": False}
        outras = []
        for _, src, sel in por_fonte[1:]:
            q = sum(it["qtd"] or 0 for it in sel)
            outras.append(f"{src}: qtd {fmt(q)}")
        ordem = sorted(unidades, key=lambda u: {"ODU": 0, "IDU": 1}.get(u, 2))
        ja_no_modelo = bool(cod) and aba in modelos and cod in modelos[aba]
        for seq, un in enumerate(ordem, 1):
            u = unidades[un]
            obs = []
            if ja_no_modelo:
                obs.append("O BOM atual JÁ tem este código no modelo (relatório desatualizado?) - não aplicar.")
            if not u["tem_qtd"]:
                obs.append("Qtd não encontrada na CI - preencher.")
            if len(u["mock"]) == 2:
                obs.append("Na CI aparece como peça separada e no mock-up.")
            if outras:
                obs.append("Outras CIs: " + "; ".join(outras))
            if not aba:
                obs.append("Modelo sem aba no BOM - não pode ser aplicado.")
            novo = d["tipo"] == TIPO_NAO_CADASTRADO or (cod and cod not in codigos)
            codif = codificacao_do_codigo(cod, listas) if novo and cod else None
            if novo and codif:
                obs.insert(0, f"Código novo {cod} (vem da CI): codificação preenchida pelos dígitos - conferir e "
                              "preencher a Descrição em Português.")
            elif novo and cod:
                obs.insert(0, f"Código {cod} da CI não segue a codificação do BOM: apague-o e preencha TIPO, GRUPO, "
                              "SUBGRUPO, ORIGEM e Descrição em Português (ou digite um Código B.O.M. existente).")
            elif novo:
                obs.insert(0, "Código novo: preencher TIPO, GRUPO, SUBGRUPO, ORIGEM e Descrição em Português "
                              "(ou digitar um Código B.O.M. já existente).")
            linhas.append({
                "aplicar": "NÃO" if (ja_no_modelo or not aba) else "SIM",
                "situacao": "Código novo (cadastrar)" if novo else "Cadastrado - incluir no modelo",
                "modelo_ci": modelo, "aba": aba, "codigo": cod, "seq": seq, "ref": un,
                "qtd": (int(u["qtd"]) if u["qtd"] is not None and float(u["qtd"]).is_integer() else u["qtd"])
                if u["tem_qtd"] else None,
                "pn": ", ".join(u["pn"]) or d["pn"], "desc_fab": u["desc"] or d["desc"],
                "mock": "SIM / NÃO" if len(u["mock"]) == 2 else (next(iter(u["mock"])) if u["mock"] else
                                                                 # REGRA: descrição/código de mock-up = SIM
                                                                 "SIM" if (str(cod or "")[:3] in V.PREFIXOS_MOCKUP or
                                                                           any(V.tem_mock(x) for x in (u["desc"], d["desc"],
                                                                               codigos.get(cod, {}).get("desc", "")))) else ""),
                "peso": u["peso"],
                "remark": f"Incluído pelo agente (CI {u['src'] or d['fonte']}) em {dt.date.today():%d/%m/%Y}",
                "tipo": codif[0] if codif else "", "grupo": codif[1] if codif else "",
                "subgrupo": codif[2] if codif else "",
                "origem": codif[3] if codif else ("Importado" if novo else ""),
                "desc_pt": "", "desc_en": (u["desc"] or d["desc"]) if novo else "",
                "desc_bom": codigos.get(cod, {}).get("desc", "") if cod else "",
                "fonte": "; ".join(f"{a_} / {b_} L{c_}" for a_, b_, c_ in g["fontes"]),
                "obs": " ".join(obs)})

    saida = gravar_proposta(linhas, listas, relatorio, bom, avisos, a.saida)
    n_novo = sum(1 for l in linhas if l["situacao"].startswith("Código novo"))
    print(f"\n{len(linhas)} linha(s) proposta(s) para a DADOS_MODELOS "
          f"({len(linhas) - n_novo} de códigos já cadastrados, {n_novo} de códigos novos).")
    for m in sorted({l["modelo_ci"] for l in linhas}):
        ls = [l for l in linhas if l["modelo_ci"] == m]
        print(f"  {m}: {len(ls)} linha(s) - " + ", ".join(l["codigo"] or ("PN " + l["pn"]) for l in ls))
    for av in avisos:
        print("AVISO:", av)
    print(f"\nProposta: {saida}")
    print("Revise a proposta (coluna Aplicar, Qtd, códigos novos) e depois rode APLICAR.")
    return 0


def ler_listas(bom):
    wb = openpyxl.load_workbook(bom, data_only=True, read_only=True)
    ws = wb["Mapa Grupo x Subgrupo"]
    rows = [list(r) for r in ws.iter_rows(min_row=2, max_row=102, values_only=True)]
    ac = wb["CODIFICAÇÃO_AC"]
    # grupos válidos = lista LISTA_GRUPO da CODIGOS (CODIFICAÇÃO_AC!D3:D14); colunas vazias do Mapa ("[11]"...) ficam fora
    validos = {txt(r[0]) for r in ac.iter_rows(min_row=3, max_row=14, min_col=4, max_col=4, values_only=True)
               if txt(r[0]) and not re.fullmatch(r"\[\d\d\]", txt(r[0]))}
    grupos, sub_cod = OrderedDict(), {}
    for ci, h in enumerate(rows[0]):
        if ci >= 2 and h and re.search(r"\[\d\d\]", str(h)):
            nome = str(h).replace("\n", " ").strip()
            if re.fullmatch(r"\[\d\d\]", nome) or (validos and nome not in validos):
                continue
            pares = [(txt(r[0]).zfill(2), txt(r[ci])) for r in rows[1:]
                     if ci < len(r) and txt(r[ci]) not in ("", "—", "-")]
            grupos[nome] = [s for _, s in pares]
            sub_cod[re.search(r"\[(\d\d)\]", nome).group(1)] = (nome, dict(pares))
    ac = wb["CODIFICAÇÃO_AC"]
    vals = [list(r) for r in ac.iter_rows(min_row=1, max_row=14, max_col=2, values_only=True)]
    tipos = [(txt(vals[i][0]), txt(vals[i][1])) for i in (1, 2) if txt(vals[i][0])]
    origens = [(txt(vals[i][0]), txt(vals[i][1])) for i in (11, 12, 13) if txt(vals[i][0])]
    return {"grupos": grupos, "sub_cod": sub_cod,
            "tipos": [t for t, _ in tipos] or ["Componente", "Conjunto"],
            "origens": [o for o, _ in origens] or ["Nacional", "Importado", "Fabricação Interna"],
            "tipo_cod": {c: t for t, c in tipos}, "origem_cod": {c: o for o, c in origens}}


def codificacao_do_codigo(cod, listas):
    """'1130410500' -> (TIPO, GRUPO, SUBGRUPO, ORIGEM) pelos dígitos; vazio se não reconhecer."""
    if not re.fullmatch(r"\d{10}", cod or ""):
        return None
    t, g, s, o = cod[0], cod[1:3], cod[3:5], cod[5]
    if t not in listas["tipo_cod"] or g not in listas["sub_cod"] or o not in listas["origem_cod"]:
        return None
    nome_g, subs = listas["sub_cod"][g]
    if s not in subs:
        return None
    return listas["tipo_cod"][t], nome_g, subs[s], listas["origem_cod"][o]


def gravar_proposta(linhas, listas, relatorio, bom, avisos, pasta):
    os.makedirs(pasta, exist_ok=True)
    caminho = os.path.join(pasta, f"proposta_novos_itens_{dt.datetime.now():%Y-%m-%d_%H%M}.xlsx")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "PROPOSTA"
    hfill, hfont = PatternFill("solid", fgColor="1F4E78"), Font(bold=True, color="FFFFFF")
    amarelo, cinza = PatternFill("solid", fgColor="FFF2CC"), PatternFill("solid", fgColor="EDEDED")
    for i, (k, (t, w)) in enumerate(COLS.items(), 1):
        c = ws.cell(1, i, t)
        c.fill, c.font, c.alignment = hfill, hfont, Alignment(wrap_text=True, vertical="center")
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[1].height = 45
    for l in linhas:
        ws.append([l[k] for k in CHAVES])
        r = ws.max_row
        for k in ("codigo", "pn"):
            ws.cell(r, col(k)).number_format = "@"
        if l["situacao"].startswith("Código novo"):
            for k in ("codigo", "tipo", "grupo", "subgrupo", "origem", "desc_pt", "desc_en"):
                ws.cell(r, col(k)).fill = amarelo
        for k in ("situacao", "modelo_ci", "desc_bom", "fonte", "obs"):
            ws.cell(r, col(k)).fill = cinza
    n = max(ws.max_row, 2)
    ws.freeze_panes = "F2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(CHAVES))}{n}"

    # listas
    wl = wb.create_sheet("LISTAS")
    wl["A1"], wl["B1"], wl["C1"] = "TIPO", "ORIGEM", "SIM/NÃO"
    for i, t in enumerate(listas["tipos"], 2):
        wl.cell(i, 1, t)
    for i, t in enumerate(listas["origens"], 2):
        wl.cell(i, 2, t)
    for i, t in enumerate(["SIM", "NÃO"], 2):
        wl.cell(i, 3, t)
    wl.cell(1, 5, "GRUPO →")
    for j, (g, subs) in enumerate(listas["grupos"].items(), 6):
        wl.cell(1, j, g)
        for i, s in enumerate(subs, 2):
            wl.cell(i, j, s)
    ultima = get_column_letter(5 + max(len(listas["grupos"]), 1))
    gl = get_column_letter(col("grupo"))
    dvs = [
        (DataValidation(type="list", formula1="=LISTAS!$C$2:$C$3"), "aplicar"),
        (DataValidation(type="list", formula1="=LISTAS!$A$2:$A$10"), "tipo"),
        (DataValidation(type="list", formula1=f"=LISTAS!$F$1:${ultima}$1"), "grupo"),
        (DataValidation(type="list", formula1=f"=INDEX(LISTAS!$F$2:${ultima}$100,0,"
                                              f"MATCH(${gl}2,LISTAS!$F$1:${ultima}$1,0))"), "subgrupo"),
        (DataValidation(type="list", formula1="=LISTAS!$B$2:$B$10"), "origem"),
        (DataValidation(type="list", formula1='"ODU,IDU"'), "ref"),
        (DataValidation(type="list", formula1='"SIM,NÃO,SIM / NÃO"'), "mock"),
    ]
    for dv, k in dvs:
        dv.allow_blank = True
        dv.showErrorMessage = False
        ws.add_data_validation(dv)
        L = get_column_letter(col(k))
        dv.add(f"{L}2:{L}{n + 200}")

    wi = wb.create_sheet("INFO")
    for r in [["Proposta de novos itens no BOM", f"{dt.datetime.now():%d/%m/%Y %H:%M}"],
              ["Relatório do verificador", relatorio], ["BOM", bom], [],
              ["Como usar"],
              ["1", "Revise a aba PROPOSTA. Só as linhas com Aplicar = SIM serão gravadas."],
              ["2", "Confira REF, Qtd, Mock-up e Peso (vêm da CI)."],
              ["3", "Código novo (linhas amarelas): preencha TIPO, GRUPO, SUBGRUPO, ORIGEM e Descrição em Português. "
                    "Basta preencher na 1ª linha de cada part number; as outras linhas do mesmo PN usam o mesmo código. "
                    "Se o item já tiver código no BOM com outro part number, digite o Código B.O.M. em vez da codificação."],
              ["4", "Salve e rode APLICAR.bat (arraste esta proposta sobre ele). O BOM precisa estar FECHADO."],
              [], ["Avisos"]] + [[a_] for a_ in avisos]:
        wi.append(r)
    wi.column_dimensions["A"].width, wi.column_dimensions["B"].width = 28, 140
    wb.save(caminho)
    return caminho


# =========================================================================================== APLICAR
def ler_proposta(caminho):
    wb = openpyxl.load_workbook(caminho, data_only=True)
    ws = wb["PROPOSTA"]
    bom = None
    if "INFO" in wb.sheetnames:
        for r in wb["INFO"].iter_rows(values_only=True):
            if r and txt(r[0]) == "BOM":
                bom = txt(r[1])
    titulos = [txt(c.value) for c in ws[1]]
    mapa = {k: titulos.index(t) for k, (t, _) in COLS.items() if t in titulos}
    falta = [COLS[k][0] for k in COLS if k not in mapa]
    if falta:
        raise SystemExit(f"ERRO: a proposta não tem as colunas: {falta}")
    linhas = []
    for i, r in enumerate(ws.iter_rows(min_row=2, values_only=True), 2):
        l = {k: r[j] for k, j in mapa.items()}
        if not txt(l["modelo_ci"]) and not txt(l["codigo"]) and not txt(l["pn"]):
            continue
        l["linha"] = i
        for k in ("aplicar", "codigo", "aba", "ref", "pn", "tipo", "grupo", "subgrupo", "origem", "desc_pt",
                  "desc_en", "desc_fab", "mock", "remark"):
            l[k] = txt(l[k])
        l["codigo"] = re.sub(r"\.0$", "", l["codigo"])
        l["seq"] = int(num(l["seq"]) or 1)
        linhas.append(l)
    return linhas, bom


def chave_novo(l):
    return l["codigo"] or "PN:" + l["pn"]


def pid_do_excel(xl):
    try:
        import win32process
        return win32process.GetWindowThreadProcessId(xl.Hwnd)[1]
    except Exception:
        return None


def encerrar_excel(pid, por_tempo=False):
    """Encerra SÓ a instância do Excel criada por este script (pelo PID), se ainda estiver aberta."""
    if not pid:
        return
    time.sleep(1)
    try:
        import win32api
        import win32con
        h = win32api.OpenProcess(win32con.PROCESS_TERMINATE | win32con.PROCESS_QUERY_INFORMATION, False, pid)
    except Exception:
        return  # já terminou
    try:
        import win32process
        if win32process.GetExitCodeProcess(h) == 259:  # STILL_ACTIVE
            if por_tempo:
                print(f"\nERRO: o Excel não respondeu em {TEMPO_MAX_EXCEL // 60} min; a instância foi encerrada. "
                      "Nada foi gravado no BOM.", flush=True)
            win32api.TerminateProcess(h, 1)
    finally:
        win32api.CloseHandle(h)


def arquivo_livre(p):
    try:
        with open(p, "r+b"):
            return True
    except PermissionError:
        return False


def aplicar(a):
    proposta = a.arquivo or mais_recente([os.path.join(AQUI, "SAIDA", "proposta_novos_itens_*.xlsx")])
    if not proposta:
        print("ERRO: nenhuma proposta encontrada em SAIDA (rode PREPARAR antes).")
        return 2
    if not arquivo_livre(proposta):
        print(f"ERRO: a proposta está aberta no Excel. Salve, feche e rode de novo.\n  {proposta}")
        return 2
    linhas, bom_prop = ler_proposta(proposta)
    bom = a.bom or bom_prop or BOM_PADRAO
    bom = bom.replace("/", "\\") if bom.startswith("//") else bom
    print(f"Proposta: {proposta}\nBOM:      {bom}")
    sel = [l for l in linhas if norm(l["aplicar"]) == "SIM"]
    if not sel:
        print("Nenhuma linha com Aplicar = SIM.")
        return 0

    # --- valida e agrupa
    res = []          # (linha proposta, status, detalhe)
    ok_rows = []
    for l in sel:
        erro = None
        if not l["aba"]:
            erro = "Sem aba no BOM."
        elif l["seq"] not in (1, 2):
            erro = "Seq deve ser 1 ou 2."
        elif not l["codigo"] and not (l["tipo"] and l["grupo"] and l["subgrupo"] and l["origem"] and l["desc_pt"]):
            # pode herdar a codificação de outra linha do mesmo PN
            erro = "CODIF"
        if erro and erro != "CODIF":
            res.append((l, "IGNORADA", erro))
        else:
            ok_rows.append(l)
    # herança de codificação entre linhas do mesmo código (ou do mesmo part number, quando sem código)
    cod_por_chave = {}
    for l in ok_rows:
        if l["tipo"] and l["grupo"] and l["subgrupo"] and l["origem"] and l["desc_pt"]:
            cod_por_chave.setdefault(chave_novo(l), l)
    for l in ok_rows:
        l["_base"] = cod_por_chave.get(chave_novo(l))
        if not l["codigo"]:
            if l["_base"] is None:
                res.append((l, "IGNORADA", "Código novo sem codificação completa (TIPO, GRUPO, SUBGRUPO, ORIGEM, "
                                           "Descrição em Português) e sem Código B.O.M."))
                l["_ignorar"] = True
    ok_rows = [l for l in ok_rows if not l.get("_ignorar")]
    por_modelo_cod = defaultdict(list)
    for l in ok_rows:
        k = (l["aba"], chave_novo(l))
        por_modelo_cod[k].append(l)
    for k, ls in list(por_modelo_cod.items()):
        seqs = sorted(x["seq"] for x in ls)
        if seqs not in ([1], [1, 2]):
            for x in ls:
                res.append((x, "IGNORADA", f"Seqs {seqs} inválidas para {k[1]} no {k[0]} (use 1, ou 1 e 2)."))
            del por_modelo_cod[k]
    if not por_modelo_cod:
        return gravar_resultado(res, proposta, bom, None, a)

    # --- BOM: trava, cópia local, backup
    if not os.path.isfile(bom):
        print(f"ERRO: BOM não encontrado: {bom}")
        return 2
    if not arquivo_livre(bom):
        print("ERRO: o BOM está aberto (no seu Excel ou no de outra pessoa). Feche-o e rode de novo.")
        return 2
    mtime0 = os.path.getmtime(bom)
    tmpdir = tempfile.mkdtemp(prefix="bom_add_")
    local = os.path.join(tmpdir, os.path.basename(bom))
    shutil.copy2(bom, local)

    import pythoncom
    import win32com.client as win32
    pythoncom.CoInitialize()
    xl = win32.DispatchEx("Excel.Application")
    xl.Visible, xl.DisplayAlerts, xl.ScreenUpdating = False, False, False
    xl.AskToUpdateLinks, xl.EnableEvents = False, False
    pid_excel = pid_do_excel(xl)
    # se o Excel travar (ex.: janela de aviso escondida), encerra a instância criada por este script
    vigia = threading.Timer(TEMPO_MAX_EXCEL, encerrar_excel, args=(pid_excel, True))
    vigia.daemon = True
    vigia.start()
    novos_cod, marcados, dados_novos = {}, [], []
    wb = C = D = None
    try:
        wb = xl.Workbooks.Open(local, UpdateLinks=0, ReadOnly=False, IgnoreReadOnlyRecommended=True,
                               Notify=False, AddToMru=False)
        C, D = wb.Worksheets("CODIGOS"), wb.Worksheets("DADOS_MODELOS")
        for ws in (C, D):
            if ws.FilterMode:
                ws.ShowAllData()
        hdr = [txt(x) for x in C.Range("A1:BC1").Value[0]]
        cm = {h.split("\n")[0]: i + 1 for i, h in enumerate(hdr)}
        c_mod = {h: i + 1 for i, h in enumerate(hdr) if 18 <= i + 1 <= 28}  # R..AB
        cBB, cAO, cAP, cAC, cBC = cm["ID"], cm["SeqNum"], cm["CHAVE"], cm["Verificador de Código"], cm["Pendências"]

        def ler_codigos():
            v = C.Range(f"A1:BC{LIMITE_CODIGOS}").Value
            return v

        cv = ler_codigos()
        id_row = {txt(r[cBB - 1]): i + 1 for i, r in enumerate(cv) if i > 0 and txt(r[cBB - 1])}
        pn_row = {}
        for i, r in enumerate(cv):
            if i > 0:
                for p in V.pns(r[16]):
                    pn_row.setdefault(p, i + 1)
        ultimo = max([i + 1 for i, r in enumerate(cv) if i > 0 and (txt(r[1]) or txt(r[11]))] or [1])

        # 1) códigos novos na CODIGOS
        for (aba, chave), ls in por_modelo_cod.items():
            l0 = ls[0]
            fixo = l0["codigo"]
            if (fixo and fixo in id_row) or chave in novos_cod:
                continue
            base = l0["_base"]
            if base is None:
                novos_cod[chave] = (None, None, f"Código {fixo} não existe na CODIGOS e a linha não tem a codificação "
                                                "(TIPO, GRUPO, SUBGRUPO, ORIGEM, Descrição em Português).")
                continue
            pn = base["pn"]
            if not fixo and pn and V.pns(pn) & set(pn_row):
                existente = txt(cv[pn_row[next(iter(V.pns(pn) & set(pn_row)))] - 1][cBB - 1])
                novos_cod[chave] = (existente, None, "part number já cadastrado na CODIGOS - usado o código existente")
                continue
            ultimo += 1
            if ultimo > LIMITE_CODIGOS:
                raise SystemExit(f"ERRO: CODIGOS chegou na linha {LIMITE_CODIGOS}; estenda as fórmulas antes.")
            r = ultimo
            C.Cells(r, 1).Value = base["tipo"]
            C.Cells(r, 2).Value = base["grupo"]
            C.Cells(r, 3).Value = base["subgrupo"]
            C.Cells(r, 4).Value = base["origem"]
            xl.Calculate()
            e_cod, f_cod, g_cod = (txt(C.Cells(r, c).Value) for c in (5, 6, 7))
            if not (e_cod and f_cod and g_cod):
                C.Range(f"A{r}:D{r}").ClearContents()
                ultimo -= 1
                novos_cod[chave] = (None, None, f"Codificação inválida: TIPO '{base['tipo']}', GRUPO '{base['grupo']}', "
                                             f"SUBGRUPO '{base['subgrupo']}' (subgrupo não pertence ao grupo?).")
                continue
            # sequencial: único por TIPO+GRUPO+SUBGRUPO (a origem não reinicia), igual à aba Próximo Sequencial
            chave_tgs = e_cod + f_cod + g_cod
            vals = C.Range(f"AO2:AP{LIMITE_CODIGOS}").Value
            seqs = [int(num(x[0])) for x in vals if num(x[0]) is not None and txt(x[1]) == chave_tgs]
            prox = fixo[-4:] if fixo else f"{(max(seqs) if seqs else 0) + 1:04d}"
            C.Cells(r, 10).NumberFormat = "@"
            C.Cells(r, 10).Value = prox
            C.Cells(r, 12).Value = base["desc_pt"]
            if base["desc_en"]:
                C.Cells(r, 13).Value = base["desc_en"]
            if base["peso"] not in (None, ""):
                C.Cells(r, 15).Value = num(base["peso"])
            C.Cells(r, 17).NumberFormat = "@"
            C.Cells(r, 17).Value = pn
            xl.Calculate()
            k = txt(C.Cells(r, 11).Value)
            if fixo and k != fixo:
                for rg in (f"A{r}:D{r}", f"J{r}", f"L{r}:M{r}", f"O{r}", f"Q{r}"):  # só os dados; fórmulas ficam
                    C.Range(rg).ClearContents()
                ultimo -= 1
                novos_cod[chave] = (None, None, f"A codificação informada gera {k}, diferente do código {fixo}.")
                continue
            novos_cod[chave] = (k, r, f"código novo {k} criado na CODIGOS linha {r}")
            id_row[k] = r

        # 2) X/XX na CODIGOS + linhas na DADOS_MODELOS
        dv = D.Range(f"A1:M{LIMITE_DADOS}").Value
        existentes = {(txt(r[1]), txt(r[2]), int(num(r[3]) or 0)) for r in dv[1:] if txt(r[1])}
        livre = max([i + 1 for i, r in enumerate(dv) if i > 0 and txt(r[1])] or [1]) + 1
        for (aba, chave), ls in por_modelo_cod.items():
            l0 = ls[0]
            if l0["codigo"] and chave not in novos_cod:
                cod, info_cod = l0["codigo"], ""
            else:
                cod, _, info_cod = novos_cod.get(chave, (None, None, "sem código"))
            if not cod:
                for x in ls:
                    res.append((x, "IGNORADA", info_cod))
                continue
            r = id_row.get(cod)
            if not r:
                for x in ls:
                    res.append((x, "IGNORADA", f"Código {cod} não existe na CODIGOS (coluna ID)."))
                continue
            if aba not in c_mod:
                for x in ls:
                    res.append((x, "IGNORADA", f"Aba '{aba}' não é coluna de modelo na CODIGOS."))
                continue
            atual = txt(C.Cells(r, c_mod[aba]).Value)
            ja = [s for s in (1, 2) if (aba, cod, s) in existentes]
            if atual or ja:
                for x in ls:
                    res.append((x, "IGNORADA", f"{cod} já está no {aba} (CODIGOS = '{atual}', DADOS seq {ja})."))
                continue
            C.Cells(r, c_mod[aba]).Value = "X" * len(ls)
            marcados.append((aba, cod, r))
            for x in sorted(ls, key=lambda z: z["seq"]):
                if livre > LIMITE_DADOS:
                    raise SystemExit(f"ERRO: DADOS_MODELOS chegou na linha {LIMITE_DADOS}; estenda as fórmulas antes.")
                rr = livre
                livre += 1
                D.Cells(rr, 2).Value = aba
                D.Cells(rr, 3).NumberFormat = "@"
                D.Cells(rr, 3).Value = cod
                D.Cells(rr, 4).Value = x["seq"]
                D.Cells(rr, 6).Value = x["ref"]
                if num(x["qtd"]) is not None:
                    D.Cells(rr, 7).Value = num(x["qtd"])
                D.Cells(rr, 8).NumberFormat = "@"
                D.Cells(rr, 8).Value = x["pn"]
                D.Cells(rr, 9).Value = x["desc_fab"]
                D.Cells(rr, 10).Value = x["remark"]
                D.Cells(rr, 11).Value = x["mock"]
                if num(x["peso"]) is not None:
                    D.Cells(rr, 12).Value = num(x["peso"])
                dados_novos.append((x, rr, cod, info_cod))
        xl.CalculateFull()

        # 3) conferência
        for x, rr, cod, info_cod in dados_novos:
            ver = txt(D.Cells(rr, 13).Value)
            r = id_row[cod]
            pend = txt(C.Cells(r, cBC).Value)
            vc = txt(C.Cells(r, cAC).Value)
            det = f"DADOS_MODELOS linha {rr}: {ver}; CODIGOS linha {r}: pendências {pend}"
            if vc:
                det += f"; verificador {vc}"
            if info_cod:
                det = info_cod + ". " + det
            res.append((x, "APLICADA" if ver == "OK" and pend == "OK" else "APLICADA - CONFERIR", det))
        if not dados_novos:
            wb.Close(False)
            wb = None
            print("Nada foi gravado.")
            nada = True
        else:
            nada = False
            wb.Save()
            wb.Close(False)
            wb = None
    finally:
        vigia.cancel()
        try:
            if wb is not None:
                wb.Close(False)
        except Exception:
            pass
        try:
            xl.Quit()
        except Exception:
            pass
        wb = C = D = xl = None
        pythoncom.CoUninitialize()
        encerrar_excel(pid_excel)  # garante que a instância oculta não fique aberta
    if nada:
        shutil.rmtree(tmpdir, ignore_errors=True)
        return gravar_resultado(res, proposta, bom, None, a)

    stamp = dt.datetime.now().strftime("%Y-%m-%d %H%M")
    if a.simular:
        destino = os.path.join(a.saida, f"BOM SIMULADO - novos itens {stamp}.xlsx")
        shutil.copy2(local, destino)
        print(f"\nSIMULAÇÃO: o BOM NÃO foi alterado. Resultado em:\n  {destino}")
    else:
        if os.path.getmtime(bom) != mtime0 or not arquivo_livre(bom):
            destino = os.path.join(a.saida, f"BOM com novos itens {stamp}.xlsx")
            shutil.copy2(local, destino)
            print("ERRO: o BOM foi aberto/alterado durante a aplicação. Ele NÃO foi sobrescrito.\n"
                  f"  Versão com os novos itens: {destino}")
            gravar_resultado(res, proposta, bom, destino, a)
            return 2
        pasta_bk = os.path.join(os.path.dirname(bom), "BACKUPS")
        os.makedirs(pasta_bk, exist_ok=True)
        nome, ext = os.path.splitext(os.path.basename(bom))
        bk = os.path.join(pasta_bk, f"{nome} - backup antes de novos itens CI {stamp}{ext}")
        shutil.copy2(bom, bk)
        shutil.copy2(local, bom)
        destino = bom
        print(f"\nBackup: {bk}\nBOM atualizado: {bom}")
    shutil.rmtree(tmpdir, ignore_errors=True)
    return gravar_resultado(res, proposta, bom, destino, a)


def gravar_resultado(res, proposta, bom, destino, a):
    os.makedirs(a.saida, exist_ok=True)
    caminho = os.path.join(a.saida, f"resultado_aplicacao_{dt.datetime.now():%Y-%m-%d_%H%M}.xlsx")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Resultado"
    cab = ["Linha da proposta", "Status", "Modelo", "Código", "Seq", "REF", "Qtd", "Part number", "Detalhe"]
    ws.append(cab)
    for i, w in enumerate([10, 20, 10, 14, 5, 6, 7, 18, 120], 1):
        ws.cell(1, i).font = Font(bold=True, color="FFFFFF")
        ws.cell(1, i).fill = PatternFill("solid", fgColor="1F4E78")
        ws.column_dimensions[get_column_letter(i)].width = w
    cores = {"APLICADA": "E2EFDA", "APLICADA - CONFERIR": "FFF2CC", "IGNORADA": "FCE4D6"}
    for l, st, det in sorted(res, key=lambda z: z[0]["linha"]):
        ws.append([l["linha"], st, l["aba"], l["codigo"] or ("PN " + l["pn"]), l["seq"], l["ref"], l["qtd"], l["pn"], det])
        ws.cell(ws.max_row, 2).fill = PatternFill("solid", fgColor=cores.get(st, "FFFFFF"))
    ws.append([])
    ws.append(["Proposta", proposta])
    ws.append(["BOM", bom])
    ws.append(["Gravado em", destino or "(nada gravado)"])
    ws.freeze_panes = "A2"
    wb.save(caminho)
    cont = defaultdict(int)
    for _, st, _ in res:
        cont[st] += 1
    print("\nRESULTADO: " + ", ".join(f"{k}: {v}" for k, v in cont.items()))
    for l, st, det in res:
        if st != "APLICADA":
            print(f"  [{st}] proposta L{l['linha']} {l['aba']} {l['codigo'] or 'PN ' + l['pn']}: {det}")
    print(f"Detalhes: {caminho}")
    return 0


# =========================================================================================== principal
def mais_recente(padroes):
    arqs = [p for pad in padroes for p in glob.glob(pad) if not os.path.basename(p).startswith("~$")]
    return max(arqs, key=os.path.getmtime) if arqs else None


def main():
    ap = argparse.ArgumentParser(description="Adicionar novos itens no BOM a partir do relatório CI x BOM")
    ap.add_argument("etapa", choices=["preparar", "aplicar"])
    ap.add_argument("arquivo", nargs="?")
    ap.add_argument("--bom")
    ap.add_argument("--cis", nargs="*", help="pastas onde procurar as CIs citadas no relatório")
    ap.add_argument("--simular", action="store_true", help="aplicar numa cópia (não altera o BOM)")
    ap.add_argument("-o", "--saida", default=os.path.join(AQUI, "SAIDA"))
    a = ap.parse_args()
    return preparar(a) if a.etapa == "preparar" else aplicar(a)


if __name__ == "__main__":
    sys.exit(main())
