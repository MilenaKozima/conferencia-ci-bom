# -*- coding: utf-8 -*-
"""
Agente de Verificação CI x BOM - Ar-Condicionado
Especificação: agente-verificacao-ci-bom.md (nesta pasta).

Compara as CIs (Commercial Invoice / CIPL do fornecedor) com o B.O.M. - EXEMPLO FICTICIO e informa,
por modelo, o que há de diferente:
  1. Item na CI que não está no modelo do BOM (ou código não cadastrado no BOM)
  2. Item importado do BOM que não aparece na CI
  3. Unidade (IDU/ODU) diferente
  4. Quantidade por aparelho diferente
  5. Part number (código do fabricante) diferente
  6. Peso líquido por item diferente (tolerância TOL_PESO, padrão 5%)
  7. Classificação de mock-up diferente (SIM / NÃO / SIM / NÃO)
  8. Modelo da CI que não existe no BOM

Uso:
    python verificar_ci_bom.py                       -> BOM e CIs da pasta ENTRADA (se não houver BOM, abre janela para escolher)
    python verificar_ci_bom.py BOM.xlsx CI1.xlsx ... -> arquivos informados (o BOM é o arquivo cujo nome começa com "B.O.M")
    Opções:
        --bom ARQUIVO      indica o BOM explicitamente
        -o / --saida PASTA pasta de saída (padrão: SAIDA ao lado deste script)
        --sem-janela       não abre janela de seleção (para uso automático)
"""
import argparse
import datetime as dt
import glob
import os
import re
import sys
import unicodedata
from collections import defaultdict, OrderedDict

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

AQUI = os.path.dirname(os.path.abspath(__file__))
TOL_PESO = 0.05  # 5 % (ajuste aqui se quiser outra tolerância)

TIPOS = OrderedDict([
    ("MODELO_INEXISTENTE", "Modelo da CI não existe no BOM"),
    ("CI_NAO_NO_BOM", "Na CI e não no modelo do BOM"),
    ("CI_NAO_CADASTRADO", "Na CI e não cadastrado no BOM"),
    ("BOM_NAO_NA_CI", "No BOM (importado) e não na CI"),
    ("UNIDADE", "Unidade IDU/ODU diferente"),
    ("QTD", "Quantidade diferente"),
    ("PN", "Part number diferente"),
    ("PESO", "Peso diferente"),
    ("MOCKUP", "Mock-up diferente"),
])


# ----------------------------------------------------------------------------------------- utilidades
def norm(s):
    s = unicodedata.normalize("NFKD", str(s or "")).encode("ascii", "ignore").decode().upper()
    return re.sub(r"\s+", " ", s).strip()


def txt(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def codigo_ec(v):
    """Código B.O.M./EC: 8 a 10 dígitos (aceita '1100110500 (BOM)')."""
    m = re.match(r"^\s*(\d{8,10})(?:\.0)?\b", txt(v))
    return m.group(1) if m else None


def part_number(v):
    s = txt(v)
    s = re.sub(r"\.0$", "", s)
    return s if re.fullmatch(r"\d{11,14}(-\d+)?", s) else None


def pns(v):
    return {p for p in (part_number(x) for x in re.split(r"[/;,\s]+", txt(v))) if p}


def fmt(v):
    if v is None or v == "":
        return ""
    if isinstance(v, float):
        return f"{v:g}".replace(".", ",")
    return str(v)


# ----------------------------------------------------------------------------------------- modelos
# Prefixo (tipo + grupo) do código B.O.M. do próprio mock-up, por unidade (codificação do BOM de exemplo)
PREFIXO_MOCKUP = {"IDU": "220", "ODU": "221"}
PREFIXOS_MOCKUP = tuple(PREFIXO_MOCKUP.values())

RE_MODELO = re.compile(r"(\d{1,2})\s*K\s*(ECO)?\s*(CH|CO)\b")
RE_COMERCIAL = re.compile(r"ZPH([IE])([QF])(\d{3})X7([A-Z]{2})")


def modelo_de_texto(s):
    m = RE_MODELO.search(norm(s).replace("-", " "))
    if not m:
        return None
    cap, eco, tipo = m.groups()
    return f"{int(cap)}K ECO {tipo}" if eco else f"{int(cap)}K{tipo}"


def modelo_de_comercial(s):
    m = RE_COMERCIAL.search(norm(s))
    if not m:
        return None
    _, qf, cap, suf = m.groups()
    tipo = "CH" if qf == "Q" else "CO"
    return f"{int(cap)}K ECO {tipo}" if suf == "EV" else f"{int(cap)}K{tipo}"


RE_MOCK = re.compile(r"MOCK[\s\-_]*UPS?")


def tem_mock(v):
    """Texto com indicação de mock up ('mock up', 'mock-up', 'mockup')."""
    return isinstance(v, str) and bool(RE_MOCK.search(norm(v)))


def unidade_de_comercial(s):
    m = RE_COMERCIAL.search(norm(s))
    return None if not m else ("IDU" if m.group(1) == "I" else "ODU")


def aba_bom(modelo, abas_bom):
    """'12K ECO CH' -> '12K ECO' (nome da aba no BOM). Retorna None se não existir."""
    cands = [modelo, modelo.replace(" ", "")]
    if modelo.endswith(" CH") and " ECO " in modelo:
        cands.append(modelo[:-3])  # 12K ECO CH -> 12K ECO (no BOM o ECO é quente/frio)
    for c in cands:
        for a in abas_bom:
            if norm(a).replace(" ", "") == norm(c).replace(" ", ""):
                return a
    return None


# ----------------------------------------------------------------------------------------- leitura do BOM
def ler_bom(caminho):
    wb = openpyxl.load_workbook(caminho, data_only=True, read_only=False)
    if "CODIGOS" not in wb.sheetnames:
        raise SystemExit(f"ERRO: '{os.path.basename(caminho)}' não tem a aba CODIGOS. Indique o B.O.M. - EXEMPLO FICTICIO.")
    C = wb["CODIGOS"]
    hdr = {norm(C.cell(1, c).value): c for c in range(1, C.max_column + 1) if C.cell(1, c).value}
    col = lambda *keys: next((c for h, c in hdr.items() if all(k in h for k in keys)), None)
    cK, cL, cQ, cD = col("CODIGO B.O.M"), col("DESCRICAO EM PORTUGUES"), col("CODIGO FABRICANTE"), col("ORIGEM")
    codigos = {}
    for r in range(2, C.max_row + 1):
        k, l = txt(C.cell(r, cK).value), txt(C.cell(r, cL).value)
        cod = k if k else (l.split(" - ")[0] if " - " in l else "")
        if cod:
            codigos[cod] = {"desc": l, "fab": pns(C.cell(r, cQ).value) if cQ else set(),
                            "origem": norm(C.cell(r, cD).value) if cD else ""}
    modelos = {}
    for ws in wb.worksheets:
        if not RE_MODELO.search(norm(ws.title) + " CH") and not re.search(r"\d+K", ws.title):
            continue
        h = {norm(ws.cell(1, c).value): c for c in range(1, ws.max_column + 1) if ws.cell(1, c).value}
        g = lambda *keys: next((c for hh, c in h.items() if all(k in hh for k in keys)), None)
        cREF, cCOD, cQTD, cDES = g("REF"), g("CODIGO B.O.M"), g("QTD"), g("DESCRICAO EM PORTUGUES")
        cPES, cFAB, cMOC, cORI = g("PESO LIQUIDO", "NET WEIGHT"), g("CODIGO FABRICANTE"), g("MOCK"), g("ORIGEM")
        if not (cREF and cCOD and cQTD and cDES):
            continue
        itens = OrderedDict()
        for r in range(2, ws.max_row + 1):
            ref, cod, des = txt(ws.cell(r, cREF).value), txt(ws.cell(r, cCOD).value), txt(ws.cell(r, cDES).value)
            if not cod and " - " in des and re.match(r"^\w{6,14} - ", des):
                cod = des.split(" - ")[0]
            if not cod:
                continue
            it = itens.setdefault(cod, {"linhas": [], "desc": des, "linha_aba": r,
                                        "origem": norm(ws.cell(r, cORI).value) if cORI else ""})
            it["linhas"].append({"ref": norm(ref), "qtd": num(ws.cell(r, cQTD).value),
                                 "peso": num(ws.cell(r, cPES).value) if cPES else None,
                                 "fab": pns(ws.cell(r, cFAB).value) if cFAB else set(),
                                 "mock": txt(ws.cell(r, cMOC).value) if cMOC else "", "linha": r})
        modelos[ws.title] = itens
    if not modelos:
        raise SystemExit("ERRO: nenhuma aba de modelo reconhecida no BOM.")
    return codigos, modelos


def unidades_bom(it):
    us = set()
    for ln in it["linhas"]:
        us |= {u for u in ("ODU", "IDU") if u in ln["ref"]}
    return us


def mock_bom(it):
    """Retorna {unidade: 'SIM'|'NÃO'|'SIM / NÃO'} a partir da coluna Mock-up das linhas."""
    out = {}
    for ln in it["linhas"]:
        m = ln["mock"]
        if not m and tem_mock(it["desc"]):
            m = "SIM"  # REGRA: descrição com "mock up" = mock-up, mesmo com a coluna Mock-up vazia
        if not m:
            continue
        us = [u for u in ("ODU", "IDU") if u in ln["ref"]] or ["ODU", "IDU"]
        if "|" in m or ":" in m:
            for parte in m.split("|"):
                if ":" in parte:
                    u, v = parte.split(":", 1)
                    if v.strip() not in ("", "—", "-"):
                        out[norm(u)] = norm(v).replace("NAO", "NÃO")
        else:
            for u in us:
                out[u] = norm(m).replace("NAO", "NÃO")
    return out


# ----------------------------------------------------------------------------------------- leitura das CIs
def ler_ci(caminho, avisos):
    """Retorna lista de 'fontes': {modelo, arquivo, aba, detalhe(bool), itens:[...]}."""
    fontes = []
    try:
        wb = openpyxl.load_workbook(caminho, data_only=True, read_only=True)
    except Exception as e:
        avisos.append(f"Arquivo ilegível, ignorado: {os.path.basename(caminho)} ({e})")
        return fontes
    nomes = wb.sheetnames
    for ws in wb.worksheets:
        nome = ws.title.strip()
        n = norm(nome)
        if n.startswith("PL") or n.startswith("PLANILHA") or "PACKING" in n:
            continue
        if "PCB" in n:
            avisos.append(f"Aba de componentes de placa (PCB) ignorada: {os.path.basename(caminho)} / {nome}")
            continue
        base = re.sub(r"\s*DETALHADO\s*$", "", nome, flags=re.I).strip()
        if not re.search(r"DETALHADO", nome, re.I) and any(norm(x).strip() == norm(base) + " DETALHADO" for x in nomes):
            avisos.append(f"Aba '{nome}' ignorada: existe '{base} DETALHADO' no mesmo arquivo ({os.path.basename(caminho)}).")
            continue
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        hi = next((i for i, r in enumerate(rows) if any(norm(x) == "EC CODE" for x in r if x is not None)), None)
        if hi is None:
            avisos.append(f"Aba sem cabeçalho 'EC CODE', ignorada: {os.path.basename(caminho)} / {nome}")
            continue
        h = [norm(x) for x in rows[hi]]
        idx = lambda key, start=0: next((i for i in range(start, len(h)) if key in h[i]), None)
        cCOM, cPN, cEC, cDES = idx("COMMERCIAL CODE"), idx("PART NUMBER"), idx("EC CODE"), idx("DESCRIPTION")
        cPES, cQTD, cPACK = idx("NET WEIGHT PER ITEM"), idx("QTY UNIT"), idx("PACKING TYPE")
        fim_esq = (cQTD or 0) + 3
        cPN2 = idx("PART NUMBER", fim_esq)
        direita = None
        if cPN2 is not None:
            cDES2 = idx("DESCRIPTION", cPN2)
            direita = {"lab": cPN2 - 1, "pn": cPN2, "des": cDES2,
                       "ec": cPN2 + 1 if cDES2 and cDES2 - cPN2 == 2 else None,
                       "pes": idx("NET WEIGHT PER ITEM", cPN2), "qtd": idx("QTY UNIT", cPN2)}
        modelo_aba = modelo_de_texto(nome)
        get = lambda r, c: r[c] if c is not None and c < len(r) else None
        itens = []
        for i, r in enumerate(rows[hi + 1:], start=hi + 2):
            # bloco esquerdo
            com = txt(get(r, cCOM))
            pn, ec, des = part_number(get(r, cPN)), codigo_ec(get(r, cEC)), txt(get(r, cDES))
            if (pn or ec) and RE_COMERCIAL.search(norm(com)):
                ectxt = norm(get(r, cEC))
                produto_mock = (ec and ec[:3] in PREFIXOS_MOCKUP) or "MOCK UP" in ectxt or norm(des).startswith(("IDU MOCK UP", "ODU MOCK UP"))
                pack = norm(get(r, cPACK)) if cPACK is not None else ""
                # REGRA: qualquer indicação de mock up na linha (descrição, EC, Packing Type...) = peça do mock-up
                indica_mock = any(tem_mock(get(r, c)) for c in range(0, fim_esq) if c != cCOM)
                itens.append({"modelo": modelo_aba or modelo_de_comercial(com), "unidade": unidade_de_comercial(com),
                              "pn": pn, "ec": ec if not produto_mock or (ec and ec[:3] in PREFIXOS_MOCKUP) else None,
                              "desc": des, "peso": num(get(r, cPES)), "qtd": num(get(r, cQTD)),
                              "tipo": "PRODUTO_MOCK" if produto_mock else ("MOCK" if indica_mock else "SEPARADO"),
                              "linha": i, "comercial": com})
            # bloco direito (composição do mock-up)
            if direita:
                lab = norm(get(r, direita["lab"]))
                if lab.endswith("MOCK UP") or (tem_mock(get(r, direita["des"])) and ("IDU" in lab or "ODU" in lab)):
                    pn2 = part_number(get(r, direita["pn"]))
                    ec2 = codigo_ec(get(r, direita["ec"])) if direita["ec"] is not None else None
                    if ec2 is None:  # algumas abas trazem o EC numa coluna sem título
                        ec2 = next((codigo_ec(x) for x in r[direita["pn"] + 1:direita["pn"] + 3] if codigo_ec(x)), None)
                    if pn2 or ec2:
                        itens.append({"modelo": modelo_aba, "unidade": "IDU" if lab.startswith("IDU") else "ODU",
                                      "pn": pn2, "ec": ec2, "desc": txt(get(r, direita["des"])),
                                      "peso": num(get(r, direita["pes"])), "qtd": num(get(r, direita["qtd"])),
                                      "tipo": "MOCK", "linha": i, "comercial": ""})
        tem_detalhe = bool(direita) or cPACK is not None
        porm = defaultdict(list)
        for it in itens:
            porm[it["modelo"] or "?"].append(it)
        for m, its in porm.items():
            if m == "?":
                avisos.append(f"{len(its)} linha(s) sem modelo identificado: {os.path.basename(caminho)} / {nome}")
                continue
            fontes.append({"modelo": m, "arquivo": os.path.basename(caminho), "aba": nome,
                           "detalhe": tem_detalhe, "itens": its})
    return fontes


# ----------------------------------------------------------------------------------------- comparação
def comparar(fontes, codigos, modelos_bom, avisos):
    pn2ec = defaultdict(set)
    for cod, c in codigos.items():
        for p in c["fab"]:
            pn2ec[p].add(cod)
    for itens in modelos_bom.values():
        for cod, it in itens.items():
            for ln in it["linhas"]:
                for p in ln["fab"]:
                    pn2ec[p].add(cod)
    for f in fontes:
        for it in f["itens"]:
            if it["pn"] and it["ec"]:
                pn2ec[it["pn"]].add(it["ec"])

    por_modelo = defaultdict(list)
    for f in fontes:
        por_modelo[f["modelo"]].append(f)

    difs, resumo = [], []
    for modelo, fs in sorted(por_modelo.items()):
        aba = aba_bom(modelo, list(modelos_bom))
        origem = "; ".join(f"{f['arquivo']} / {f['aba']}" for f in fs)
        if not aba:
            n = sum(len(f["itens"]) for f in fs)
            difs.append({"modelo": modelo, "tipo": "MODELO_INEXISTENTE", "codigo": "", "pn": "", "desc": f"{n} itens na CI",
                         "unidade": "", "ci": modelo, "bom": "—", "obs": "Criar o modelo no BOM ou conferir o nome da aba da CI.",
                         "fonte": origem})
            resumo.append({"modelo": modelo, "aba": "—", "fontes": origem, "itens_ci": n, "itens_bom": 0})
            continue
        bom = modelos_bom[aba]
        mock_cods = {u: next((c for c in bom if c.startswith(p)), None) for u, p in PREFIXO_MOCKUP.items()}
        ci = OrderedDict()   # código -> dados agregados
        sem_cod = []
        for f in fs:
            por_cod = defaultdict(list)
            for it in f["itens"]:
                cod = it["ec"]
                if not cod and it["tipo"] == "PRODUTO_MOCK":
                    cod = mock_cods.get(it["unidade"])
                if not cod and it["pn"]:
                    cs = pn2ec.get(it["pn"], set())
                    noms = sorted(c for c in cs if c in bom) or sorted(cs)
                    cod = noms[0] if noms else None
                    if len(cs) > 1:
                        it["obs_pn"] = f"PN ligado a mais de um código: {', '.join(sorted(cs))}"
                if not cod:
                    sem_cod.append((f, it))
                    continue
                por_cod[cod].append(it)
            for cod, its in por_cod.items():
                d = ci.setdefault(cod, {"unid": set(), "pn": set(), "peso": None, "desc": its[0]["desc"],
                                        "qtds": [], "mock": defaultdict(set), "fontes": set(), "obs": set()})
                d["fontes"].add(f"{f['arquivo']} / {f['aba']} L{its[0]['linha']}")
                for it in its:
                    if it["unidade"]:
                        d["unid"].add(it["unidade"])
                    if it["pn"]:
                        d["pn"].add(it["pn"])
                    if d["peso"] is None and it["peso"] is not None and it["tipo"] != "PRODUTO_MOCK":
                        d["peso"] = it["peso"]
                    if it.get("obs_pn"):
                        d["obs"].add(it["obs_pn"])
                    if it["tipo"] != "PRODUTO_MOCK" and it["unidade"]:
                        d["mock"][it["unidade"]].add("SIM" if it["tipo"] == "MOCK" else "NÃO")
                q = sum(it["qtd"] or 0 for it in its if it["tipo"] != "PRODUTO_MOCK") if any(
                    it["tipo"] != "PRODUTO_MOCK" for it in its) else None
                if q is not None:
                    d["qtds"].append((q, f["detalhe"], f"{f['arquivo']} / {f['aba']}"))
        tem_composicao = any(f["detalhe"] for f in fs)
        so_mock = not any(it["tipo"] == "SEPARADO" for f in fs for it in f["itens"])

        def add(tipo, cod, unidade="", vci="", vbom="", obs="", desc=None, pn="", fonte=""):
            difs.append({"modelo": modelo, "tipo": tipo, "codigo": cod, "pn": pn,
                         "desc": desc if desc is not None else (bom[cod]["desc"] if cod in bom else ci.get(cod, {}).get("desc", "")),
                         "unidade": unidade, "ci": fmt(vci), "bom": fmt(vbom), "obs": obs, "fonte": fonte})

        for f, it in sem_cod:
            add("CI_NAO_CADASTRADO", "", it["unidade"], it["pn"] or "", "—",
                "Part number sem código no BOM (não encontrado na CODIGOS nem nas abas).", desc=it["desc"], pn=it["pn"] or "",
                fonte=f"{f['arquivo']} / {f['aba']} L{it['linha']}")
        for cod, d in ci.items():
            fonte = "; ".join(sorted(d["fontes"]))
            pn_ci = ", ".join(sorted(d["pn"]))
            if cod not in bom:
                if cod in codigos:
                    outros = [m for m, its in modelos_bom.items() if cod in its]
                    add("CI_NAO_NO_BOM", cod, "/".join(sorted(d["unid"])), "presente", "ausente",
                        "Cadastrado na CODIGOS" + (f"; usado em: {', '.join(outros)}" if outros else "; sem modelo marcado")
                        + ". Marcar X no modelo e incluir na DADOS_MODELOS.",
                        desc=codigos[cod]["desc"], pn=pn_ci, fonte=fonte)
                else:
                    add("CI_NAO_CADASTRADO", cod, "/".join(sorted(d["unid"])), "presente", "—",
                        "Código não existe na CODIGOS.", desc=d["desc"], pn=pn_ci, fonte=fonte)
                continue
            b = bom[cod]
            ub = unidades_bom(b)
            if d["unid"] and ub and d["unid"] != ub:
                add("UNIDADE", cod, "", "/".join(sorted(d["unid"])), "/".join(sorted(ub)), "", pn=pn_ci, fonte=fonte)
            qb = sum(ln["qtd"] or 0 for ln in b["linhas"]) if any(ln["qtd"] is not None for ln in b["linhas"]) else None
            boas = [q for q in d["qtds"] if q[1]] or d["qtds"]
            agrup = OrderedDict()  # mesmo valor vindo de várias abas/CIs -> uma linha só
            for q, _, src in boas:
                agrup.setdefault(round(q, 6), []).append(src)
            for q, srcs in agrup.items():
                src = "; ".join(dict.fromkeys(srcs))
                if qb is None or abs(q - qb) > 1e-6:
                    obs = "BOM sem quantidade." if qb is None else ""
                    if not tem_composicao and "SIM" in "".join(mock_bom(b).values()):
                        obs = (obs + " CI sem a composição do mock-up: a quantidade pode estar incompleta.").strip()
                    add("QTD", cod, "/".join(sorted(d["unid"])), q, qb if qb is not None else "(vazio)", obs, pn=pn_ci, fonte=src)
            fab_b = set().union(*[ln["fab"] for ln in b["linhas"]]) | codigos.get(cod, {}).get("fab", set())
            if d["pn"] and cod[:3] not in PREFIXOS_MOCKUP and not (d["pn"] & fab_b):
                add("PN", cod, "/".join(sorted(d["unid"])), pn_ci, ", ".join(sorted(fab_b)) or "(vazio)",
                    "; ".join(sorted(d["obs"])), pn=pn_ci, fonte=fonte)
            pb = next((ln["peso"] for ln in b["linhas"] if ln["peso"] is not None), None)
            if d["peso"] is not None and pb is not None and pb > 0 and abs(d["peso"] - pb) / pb > TOL_PESO:
                add("PESO", cod, "/".join(sorted(d["unid"])), d["peso"], pb, f"diferença {abs(d['peso'] - pb) / pb:.0%}",
                    pn=pn_ci, fonte=fonte)
            if tem_composicao and cod[:3] not in PREFIXOS_MOCKUP:
                mb = mock_bom(b)
                for u, vals in d["mock"].items():
                    vci = "SIM / NÃO" if len(vals) == 2 else next(iter(vals))
                    vb = mb.get(u, "")
                    if vb != vci:
                        add("MOCKUP", cod, u, vci, vb or "(vazio)", "", pn=pn_ci, fonte=fonte)
        for cod, b in bom.items():
            if cod in ci:
                continue
            importado = "IMPORT" in b["origem"] or "IMPORT" in codigos.get(cod, {}).get("origem", "")
            if not importado:
                continue
            mb = mock_bom(b)
            obs = ""
            if so_mock:
                if not any("SIM" in v for v in mb.values()):
                    continue  # CI só traz o mock-up: peças separadas não dá para conferir
                obs = "CI deste modelo só traz a composição do mock-up."
            add("BOM_NAO_NA_CI", cod, "/".join(sorted(unidades_bom(b))), "ausente", "presente", obs,
                pn=", ".join(sorted(set().union(*[ln["fab"] for ln in b["linhas"]]))), fonte=f"BOM aba {aba} L{b['linha_aba']}")
        resumo.append({"modelo": modelo, "aba": aba, "fontes": origem, "itens_ci": len(ci) + len(sem_cod),
                       "itens_bom": len(bom), "so_mock": so_mock, "composicao": tem_composicao})
    return difs, resumo


# ----------------------------------------------------------------------------------------- saída
def gravar(difs, resumo, avisos, bom_path, ci_paths, pasta):
    os.makedirs(pasta, exist_ok=True)
    stamp = dt.datetime.now().strftime("%Y-%m-%d_%H%M")
    xlsx = os.path.join(pasta, f"verificacao_CI_x_BOM_{stamp}.xlsx")
    txtp = os.path.join(pasta, f"verificacao_CI_x_BOM_{stamp}.txt")
    wb = openpyxl.Workbook()
    hfill, hfont = PatternFill("solid", fgColor="1F4E78"), Font(bold=True, color="FFFFFF")

    def cab(ws, cols, larg):
        ws.append(cols)
        for i, w in enumerate(larg, 1):
            ws.cell(1, i).fill, ws.cell(1, i).font = hfill, hfont
            ws.cell(1, i).alignment = Alignment(wrap_text=True, vertical="center")
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.freeze_panes = "A2"

    ws = wb.active
    ws.title = "Resumo"
    ws.append([f"Verificação CI x BOM — {dt.datetime.now():%d/%m/%Y %H:%M}"])
    ws.append([f"BOM: {bom_path}"])
    ws.append([f"CIs: {'; '.join(os.path.basename(p) for p in ci_paths)}"])
    ws.append([])
    cols = ["Modelo (CI)", "Aba no BOM", "Itens na CI", "Itens no BOM"] + list(TIPOS.values()) + ["Total", "Fontes (arquivo / aba)"]
    ws.append(cols)
    hr = ws.max_row
    for i, c in enumerate(cols, 1):
        ws.cell(hr, i).fill, ws.cell(hr, i).font = hfill, hfont
        ws.cell(hr, i).alignment = Alignment(wrap_text=True, vertical="center")
        ws.column_dimensions[get_column_letter(i)].width = 14
    ws.column_dimensions["A"].width, ws.column_dimensions[get_column_letter(len(cols))].width = 14, 90
    cont = defaultdict(lambda: defaultdict(int))
    for d in difs:
        cont[d["modelo"]][d["tipo"]] += 1
    for r in resumo:
        c = cont[r["modelo"]]
        ws.append([r["modelo"], r["aba"], r["itens_ci"], r["itens_bom"]] + [c.get(t, 0) for t in TIPOS] + [sum(c.values()), r["fontes"]])
    ws.freeze_panes = ws.cell(hr + 1, 2)

    colsd = ["Modelo", "Tipo de diferença", "Código", "Part number (CI)", "Descrição", "Unidade", "Valor na CI",
             "Valor no BOM", "Observação", "Fonte"]
    larg = [12, 30, 13, 18, 50, 9, 18, 22, 50, 50]
    wd = wb.create_sheet("Diferenças")
    cab(wd, colsd, larg)
    ordem = list(TIPOS)
    for d in sorted(difs, key=lambda x: (x["modelo"], ordem.index(x["tipo"]), x["codigo"])):
        wd.append([d["modelo"], TIPOS[d["tipo"]], d["codigo"], d["pn"], d["desc"], d["unidade"], d["ci"], d["bom"], d["obs"], d["fonte"]])
    wd.auto_filter.ref = f"A1:{get_column_letter(len(colsd))}{max(wd.max_row, 1)}"
    for r in resumo:
        nome = re.sub(r"[\\/?*\[\]:]", "-", r["modelo"])[:31]
        w = wb.create_sheet(nome)
        cab(w, colsd[1:], larg[1:])
        for d in sorted((x for x in difs if x["modelo"] == r["modelo"]), key=lambda x: (ordem.index(x["tipo"]), x["codigo"])):
            w.append([TIPOS[d["tipo"]], d["codigo"], d["pn"], d["desc"], d["unidade"], d["ci"], d["bom"], d["obs"], d["fonte"]])
        if w.max_row == 1:
            w.append(["Nenhuma diferença encontrada."])
    wa = wb.create_sheet("Avisos")
    cab(wa, ["Aviso"], [140])
    for a in avisos or ["Nenhum aviso."]:
        wa.append([a])
    wb.save(xlsx)

    linhas = [f"VERIFICAÇÃO CI x BOM - {dt.datetime.now():%d/%m/%Y %H:%M}", f"BOM: {bom_path}", "CIs:"]
    linhas += [f"  - {os.path.basename(p)}" for p in ci_paths]
    linhas += ["", "RESUMO POR MODELO:"]
    for r in resumo:
        c = cont[r["modelo"]]
        linhas.append(f"  {r['modelo']} (aba BOM: {r['aba']}) - {sum(c.values())} diferença(s)")
        for t, n in c.items():
            linhas.append(f"      {TIPOS[t]}: {n}")
        if r.get("so_mock"):
            linhas.append("      Obs.: a CI deste modelo só traz o mock-up (sem lista de peças separadas).")
    if avisos:
        linhas += ["", "AVISOS:"] + [f"  - {a}" for a in avisos]
    linhas += ["", f"Relatório completo: {xlsx}"]
    with open(txtp, "w", encoding="utf-8-sig") as fh:
        fh.write("\n".join(linhas))
    return xlsx, txtp, "\n".join(linhas)


# ----------------------------------------------------------------------------------------- principal
def escolher_bom_janela():
    try:
        import tkinter as tk
        from tkinter import filedialog
        root = tk.Tk()
        root.withdraw()
        inicial = os.path.join(os.path.dirname(os.path.dirname(AQUI)), "dados-ficticios", "BOM")
        p = filedialog.askopenfilename(title="Selecione o BOM mais recente (B.O.M. - EXEMPLO FICTICIO)",
                                       initialdir=inicial if os.path.isdir(inicial) else AQUI,
                                       filetypes=[("Excel", "*.xlsx *.xlsm")])
        root.destroy()
        return p or None
    except Exception:
        return None


def main():
    ap = argparse.ArgumentParser(description="Verificação CI x BOM (ar-condicionado)")
    ap.add_argument("entradas", nargs="*")
    ap.add_argument("--bom")
    ap.add_argument("-o", "--saida", default=os.path.join(AQUI, "SAIDA"))
    ap.add_argument("--sem-janela", action="store_true")
    a = ap.parse_args()

    arquivos = []
    for e in (a.entradas or [os.path.join(AQUI, "ENTRADA")]):
        if os.path.isdir(e):
            arquivos += sorted(glob.glob(os.path.join(e, "*.xlsx")) + glob.glob(os.path.join(e, "*.xlsm")))
        elif os.path.isfile(e):
            arquivos.append(e)
    arquivos = [p for p in arquivos if not os.path.basename(p).startswith("~$")]
    bom = a.bom or next((p for p in arquivos if norm(os.path.basename(p)).startswith("B.O.M")), None)
    cis = [p for p in arquivos if os.path.abspath(p) != os.path.abspath(bom or "") and not norm(os.path.basename(p)).startswith("B.O.M")]
    if not bom and not a.sem_janela:
        bom = escolher_bom_janela()
    if not bom:
        print("ERRO: indique o BOM (coloque-o na pasta ENTRADA, arraste-o sobre o .bat ou use --bom).")
        return 2
    if not cis:
        print("ERRO: nenhuma CI encontrada (coloque as CIs na pasta ENTRADA ou arraste-as sobre o .bat).")
        return 2
    print(f"BOM: {bom}")
    print(f"CIs: {len(cis)} arquivo(s)")
    avisos = []
    codigos, modelos = ler_bom(bom)
    fontes = []
    for p in cis:
        fontes += ler_ci(p, avisos)
    if not fontes:
        print("ERRO: nenhuma aba de CI reconhecida.")
        return 2
    difs, resumo = comparar(fontes, codigos, modelos, avisos)
    xlsx, txtp, texto = gravar(difs, resumo, avisos, bom, cis, a.saida)
    print()
    print(texto)
    return 0


if __name__ == "__main__":
    sys.exit(main())
