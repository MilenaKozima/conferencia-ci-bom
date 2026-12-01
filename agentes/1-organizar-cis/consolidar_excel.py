# -*- coding: utf-8 -*-
"""
Agente de Consolidação de Planilhas Excel - Ar-Condicionado
Implementa a especificação "agente-consolidacao-excel.md" (versão com IDU/ODU, modelos CH/CO e Mock Up).

- Uma aba por modelo: itens do mesmo modelo vindos de vários arquivos/abas ficam juntos. Modelos no padrão capacidade+K+tipo: 9KCH, 9KCO, 18KCH...
  Modelos agrupados (ex.: "9K CH/CO") são separados em 9KCH e 9KCO.
- Colunas fixas: Commercial Code | Type (IDU/ODU) | Part Number | EC Code | Description of Goods |
  Manufacturer | Unit | Total Weight | Qty Unit | Mock Up
- Itens gravados em sequência, sem linhas em branco entre eles.

Uso:
    python consolidar_excel.py                      -> lê a pasta ENTRADA ao lado deste script
    python consolidar_excel.py PASTA_OU_ARQUIVOS... -> lê as pastas/arquivos informados
    Opções:
        -o / --saida ARQUIVO.xlsx   caminho do consolidado (padrão: SAIDA\\consolidado.xlsx)
        -m / --mapeamento ARQ.json  mapeamento manual (padrão: mapeamento.json ao lado do script)

Mapeamento manual (mapeamento.json) - para cabeçalhos não reconhecidos ou para forçar o modelo:
{
  "ARQUIVO.xlsx|NomeDaAba": {
    "linha_cabecalho": 3,
    "modelo": "9KCH",                         (opcional; aceita "9K CH/CO" para separar)
    "colunas": {"Commercial Code": "A", "Part Number": "C", "Description of Goods": "D"}
  }
}
"""
import argparse
import datetime as dt
import json
import os
import re
import sys
import unicodedata
from collections import OrderedDict
from copy import copy

import openpyxl
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.styles import Font, PatternFill, Alignment

try:
    import xlrd
except ImportError:  # .xls só é suportado se xlrd estiver instalado
    xlrd = None

AQUI = os.path.dirname(os.path.abspath(__file__))

COL_TYPE = "Type (IDU/ODU)"
COL_MOCK = "Mock Up"
COL_MODELO = "__modelo__"  # coluna de origem com o modelo por linha (não vai para a saída)
COLUNAS = [
    "Commercial Code",
    COL_TYPE,
    "Part Number",
    "EC Code",
    "Description of Goods",
    "Manufacturer",
    "Unit",
    "Total Weight",
    "Qty Unit",
    COL_MOCK,
]
COLUNAS_CODIGO = {"Commercial Code", "Part Number", "EC Code"}
COLUNAS_DE_ITEM = {"Part Number", "EC Code", "Qty Unit", "Total Weight"}  # indicam que a linha é item

# Sinônimos (já normalizados: minúsculas, sem acento, só letras/números, sem texto entre parênteses)
SINONIMOS = {
    "Commercial Code": ["commercialcode", "comercialcode", "codigocomercial", "codcomercial",
                        "commcode", "comcode", "commercialno", "commercialnumber", "codcom"],
    COL_TYPE: ["type", "tipo", "iduodu", "oduidu", "typeiduodu", "unittype", "tipodeunidade",
               "parte", "indooroutdoor", "internaexterna", "evaporadoracondensadora", "section", "secao"],
    "Part Number": ["partnumber", "partno", "partnum", "pn", "partn", "partcode", "numerodapeca",
                    "numeropeca", "codigodapeca", "codigopeca", "codpeca", "partnumbers",
                    "suppliercode", "codigofornecedor", "factorycode", "partnumberfactory", "materialcode", "itemcode"],
    "EC Code": ["eccode", "ec", "codigoec", "codec", "ecno", "ecnumber"],
    "Description of Goods": ["descriptionofgoods", "description", "descriptions", "goodsdescription",
                             "descricao", "descricaodamercadoria", "descricaodosbens",
                             "descricaodasmercadorias", "descricaomercadoria", "desc", "partname",
                             "nomedapeca", "descripcion", "englishdescription", "descriptionenglish",
                             "descricaoingles", "descricaoemingles"],
    "Manufacturer": ["manufacturer", "manufactur", "manufatur", "manufacture", "manufacturers",
                     "fabricante", "mfr", "mfg", "maker", "fabricant"],
    "Unit": ["unit", "unidade", "un", "und", "unid", "uom", "unitofmeasure", "unitofmeasurement",
             "unidadedemedida", "unidad", "units"],
    "Total Weight": ["totalweight", "pesototal", "weight", "peso", "totalwt", "totweight",
                     "weighttotal", "pesobruto", "grossweight"],
    "Qty Unit": ["qtyunit", "qtyunits", "qty", "quantity", "quantidade", "qtd", "qtde", "qtdunit",
                 "qtyperunit", "quantityperunit", "qtdporunidade", "qtdeunit", "cantidad", "usage"],
    COL_MOCK: ["mockup", "mock", "mockups", "maquete"],
    COL_MODELO: ["model", "modelo", "models", "modelos", "modelname", "modelno", "modelnumber"],
}
MAPA_SINONIMOS = {s: col for col, lista in SINONIMOS.items() for s in lista}

NOMES_ABA_GENERICOS = re.compile(
    r"^(sheet|planilha|plan|folha|tabela|hoja|feuil|data|dados|bom|lista|list|parts|pecas|"
    r"export|relatorio|report)\s*\d*$", re.I)
ROTULO_MODELO = re.compile(
    r"^\s*(?:modelo|model)\b(?:\s*(?:number|name|nome|no|n[º°o]))?\.?\s*[:\-]?\s*(.*)$", re.I)
INVALIDOS_ABA = re.compile(r"[\\/?*\[\]:]")
FORMATO_ZEROS = re.compile(r"^0+$")

# Modelo: capacidade + K + tipo (CH/CO); aceita agrupados "9K CH/CO", "9KCH-CO", "9K CH / 9K CO"
RE_MODELO = re.compile(
    r"(?<![A-Z0-9])(\d{1,3}(?:[.,]\d)?)\s*K\s*(?:(ECO)\s*)?(CH|CO)(?:\s*(ECO))?"
    r"(?:\s*[/\-&+]?\s*(?:(\d{1,3}(?:[.,]\d)?)\s*K\s*)?(CH|CO))?(?![A-Z])", re.I)
# Código comercial do modelo (ex.: ZPHIQ009X7SV / ZPHEQ009X7SV): 4ª letra I = IDU, E = ODU
RE_CODIGO_MODELO = re.compile(r"^\s*[A-Z]{3}([IE])[A-Z]\d{3}[A-Z0-9]*\s*:?\s*$", re.I)
# Rodapé da invoice: a partir dessa linha não há mais itens
RE_RODAPE = re.compile(r"^\s*(net\s*wgt|net\s*weight\s*total|total\s*amount|qty\s*of\s*packages|"
                       r"sub\s*-?\s*total|total\s*:?)\s*$", re.I)

# IDU / ODU
RE_IDU = re.compile(r"\b(idu|indoor|internal|interna|interno|evaporadora|evaporador|evaporator)\b", re.I)
RE_ODU = re.compile(r"\b(odu|outdoor|external|externa|externo|condensadora|condensador|condenser)\b", re.I)
TIPO_CURTO = {"i": "IDU", "in": "IDU", "int": "IDU", "e": "ODU", "ext": "ODU", "out": "ODU"}
RE_PAR_CODIGOS = re.compile(r"^\s*([A-Z0-9][A-Z0-9.\-]{4,})\s*/\s*([A-Z0-9][A-Z0-9.\-]{4,})\s*$", re.I)

# Mock Up
# Código B.O.M./EC do próprio mock-up: 220… (interno/IDU) e 221… (externo/ODU) na codificação de exemplo
RE_EC_MOCKUP = re.compile(r"22[01]\d{7}")
TERMO_MOCK = re.compile(r"mock[\s\-_]*ups?", re.I)
MOCK_AFIRMATIVOS = {"x", "yes", "sim", "y", "s", "1", "true", "verdadeiro", "ok",
                    "✓", "✔", "☑", "✅", "●", "•"}
MOCK_NEGATIVOS = {"no", "não", "nao", "n", "0", "-", "--", "false", "falso"}

# Packing list: a aba é copiada para o consolidado exatamente como está (sem padronizar colunas)
RE_PACKING = re.compile(r"packing\s*list", re.I)
RE_NOME_PL = re.compile(r"^\s*PL\s*\d*\s*$", re.I)
LINHAS_BUSCA_CABECALHO = 40
MIN_COLUNAS_RECONHECIDAS = 3


def normalizar(texto):
    if texto is None:
        return ""
    t = str(texto)
    t = re.sub(r"\(.*?\)|\[.*?\]", "", t)  # remove "(kg)", "(IDU/ODU)" etc.
    t = unicodedata.normalize("NFKD", t).encode("ascii", "ignore").decode()
    return re.sub(r"[^a-z0-9]", "", t.lower())


def coluna_padrao(cabecalho):
    bruto = unicodedata.normalize("NFKD", str(cabecalho)).encode("ascii", "ignore").decode().lower()
    n = normalizar(cabecalho)
    if "idu" in bruto and "odu" in bruto:
        return COL_TYPE
    if not n:
        return None
    if n in MAPA_SINONIMOS:
        return MAPA_SINONIMOS[n]
    # regras de aproximação (ordem importa)
    if "commercial" in n or "comercial" in n:
        return "Commercial Code"
    if n.startswith("partn") or "partnumber" in n or n.startswith("partynumber"):
        return "Part Number"
    if n.startswith("eccode") or n.startswith("codigoec"):
        return "EC Code"
    if ("descri" in n) and not any(x in n for x in ("chinese", "chines", "china", "cn")):
        return "Description of Goods"
    if n.startswith("manufact") or n.startswith("manufat") or n.startswith("fabric"):
        return "Manufacturer"
    if "mockup" in n:
        return COL_MOCK
    if "weight" in n or n.startswith("peso"):
        if "per" in n or "unit" in n or "unitario" in n:  # peso por item não é o peso total
            return None
        return "Total Weight"
    if n.startswith("unitof") or n.startswith("unidadede"):
        return "Unit"
    if n.startswith("qty") or n.startswith("qtd") or n.startswith("quant"):
        return "Qty Unit"
    return None


def vazio(v):
    return v is None or (isinstance(v, str) and v.strip() == "")


def modelos_em(texto):
    """'9K CH/CO' -> (['9KCH', '9KCO'], ['9K CH/CO']); '18KCO' -> (['18KCO'], [])."""
    achados, agrupados = [], []
    for m in RE_MODELO.finditer(str(texto or "")):
        cap1 = m.group(1).replace(",", ".").lstrip("0") or "0"
        pre, suf = (m.group(2) or "").upper(), (m.group(4) or "").upper()
        lista = [f"{cap1}K{pre}{m.group(3).upper()}{suf}"]
        if m.group(6):
            cap2 = (m.group(5) or m.group(1)).replace(",", ".").lstrip("0") or "0"
            outro = f"{cap2}K{pre}{m.group(6).upper()}{suf}"
            if outro not in lista:
                lista.append(outro)
                agrupados.append(m.group(0).strip())
        for x in lista:
            if x not in achados:
                achados.append(x)
    return achados, agrupados


def tipo_de_texto(texto):
    """Retorna 'IDU', 'ODU', 'conflito' ou None."""
    s = str(texto)
    idu, odu = bool(RE_IDU.search(s)), bool(RE_ODU.search(s))
    if idu and odu:
        return "conflito"
    return "IDU" if idu else "ODU" if odu else None


# ---------------------------------------------------------------- leitura
class Aba:
    """Grade uniforme de células: linhas -> lista de (valor, formato)."""

    def __init__(self, nome, linhas, ws=None):
        self.nome = nome
        self.linhas = linhas
        self.ws = ws  # planilha openpyxl de origem (para copiar formatação), quando .xlsx


def ler_xlsx(caminho):
    wb = openpyxl.load_workbook(caminho, data_only=True)
    abas = []
    for ws in wb.worksheets:
        linhas = [[(c.value, c.number_format) for c in row] for row in ws.iter_rows()]
        abas.append(Aba(ws.title, linhas, ws))
    return abas


def ler_xls(caminho):
    if xlrd is None:
        raise RuntimeError("biblioteca xlrd não instalada (necessária para .xls)")
    try:
        book = xlrd.open_workbook(caminho, formatting_info=True)
        com_formato = True
    except Exception:
        book = xlrd.open_workbook(caminho)
        com_formato = False
    abas = []
    for sh in book.sheets():
        linhas = []
        for r in range(sh.nrows):
            linha = []
            for c in range(sh.ncols):
                cel = sh.cell(r, c)
                fmt = "General"
                if com_formato:
                    try:
                        xf = book.xf_list[cel.xf_index]
                        fmt = book.format_map[xf.format_key].format_str
                    except Exception:
                        pass
                v = cel.value
                if cel.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK, xlrd.XL_CELL_ERROR):
                    v = None
                elif cel.ctype == xlrd.XL_CELL_DATE:
                    try:
                        v = xlrd.xldate.xldate_as_datetime(v, book.datemode)
                    except Exception:
                        pass
                elif cel.ctype == xlrd.XL_CELL_BOOLEAN:
                    v = bool(v)
                elif cel.ctype == xlrd.XL_CELL_NUMBER and float(v).is_integer():
                    v = int(v)
                linha.append((v, fmt))
            linhas.append(linha)
        abas.append(Aba(sh.name, linhas))
    return abas


def ler_arquivo(caminho):
    ext = os.path.splitext(caminho)[1].lower()
    if ext in (".xlsx", ".xlsm"):
        return ler_xlsx(caminho)
    if ext == ".xls":
        return ler_xls(caminho)
    raise RuntimeError("extensão não suportada: " + ext)


# ---------------------------------------------------------------- cabeçalho
def mapear_linha(linha):
    mapa, vistos = {}, set()
    for j, (v, _) in enumerate(linha):
        col = coluna_padrao(v) if isinstance(v, str) else None
        if col and col not in vistos:
            mapa[j] = col
            vistos.add(col)
    return mapa


def achar_cabecalho(aba):
    """Retorna (indice_linha, {indice_coluna: coluna}, extras, repetidas) ou None."""
    melhor = None
    for i, linha in enumerate(aba.linhas[:LINHAS_BUSCA_CABECALHO]):
        mapa = mapear_linha(linha)
        uteis = len([c for c in mapa.values() if c != COL_MODELO])
        if melhor is None or uteis > melhor[2]:
            melhor = (i, mapa, uteis)
    if melhor is None or melhor[2] < MIN_COLUNAS_RECONHECIDAS:
        return None
    return completar_cabecalho(aba, melhor[0], melhor[1])


def completar_cabecalho(aba, i, mapa):
    extras, repetidas = [], []
    usados = set(mapa.values())
    for j, (v, _) in enumerate(aba.linhas[i]):
        if j in mapa or vazio(v):
            continue
        col = coluna_padrao(v) if isinstance(v, str) else None
        rotulo = f"{str(v).strip()} ({get_column_letter(j + 1)})"
        if col and col in usados:
            repetidas.append(f"{rotulo} -> já mapeada como '{col}'")
        else:
            extras.append(rotulo)
    return i, mapa, extras, repetidas


def bloco_direito(cab_linha, mapa):
    """CIPL com composição do mock-up ao lado: um 2º 'PART NUMBER' depois das colunas do bloco principal.
    Retorna (indice_do_part_number, {indice: coluna}) ou (None, {}). O rótulo ('IDU MOCK UP') fica na coluna anterior."""
    if not mapa:
        return None, {}
    fim = max(mapa)
    ini = next((j for j, (v, _) in enumerate(cab_linha) if j > fim and isinstance(v, str)
                and coluna_padrao(v) == "Part Number"), None)
    if ini is None:
        return None, {}
    md, vistos = {}, set()
    for j in range(ini, len(cab_linha)):
        v = cab_linha[j][0]
        col = coluna_padrao(v) if isinstance(v, str) else None
        if col and col not in vistos and col not in (COL_MOCK, COL_TYPE):
            md[j] = col
            vistos.add(col)
    if "EC Code" not in vistos:  # EC sem título, logo depois do part number (antes da descrição)
        j_des = next((j for j, c in md.items() if c == "Description of Goods"), None)
        if j_des == ini + 2 and vazio(cab_linha[ini + 1][0]):
            md[ini + 1] = "EC Code"
    return ini, md


def eh_cabecalho_repetido(linha):
    return len([c for c in mapear_linha(linha).values() if c != COL_MODELO]) >= MIN_COLUNAS_RECONHECIDAS


# ---------------------------------------------------------------- modelo
def modelo_da_aba(aba, i_cab, nome_arq):
    """Modelo(s) da aba inteira: (lista_modelos, origem, agrupados_texto).
    Prioridade: 1) nome da aba  2) modelo indicado no arquivo (acima do cabeçalho)  3) nome do arquivo."""
    ms, ag = modelos_em(aba.nome)
    if ms:
        return ms, "nome da aba", ag

    acima = [v for linha in aba.linhas[:i_cab] for v, _ in linha if isinstance(v, str) and v.strip()]
    rotulo_sem_padrao = None
    for linha in aba.linhas[:i_cab]:  # rótulo "Modelo: ..." (valor na mesma célula ou à direita)
        for j, (v, _) in enumerate(linha):
            m = ROTULO_MODELO.match(v) if isinstance(v, str) else None
            if not m:
                continue
            valor = m.group(1).strip()
            if not valor:
                valor = next((str(v2).strip() for v2, _ in linha[j + 1:] if not vazio(v2)), "")
            if not valor:
                continue
            ms, ag = modelos_em(valor)
            if ms:
                return ms, "modelo indicado no arquivo", ag
            if rotulo_sem_padrao is None and not RE_CODIGO_MODELO.match(valor) and not RE_PAR_CODIGOS.match(valor):
                rotulo_sem_padrao = valor
    todos, ags = [], []
    for v in acima:
        ms, ag = modelos_em(v)
        todos += [x for x in ms if x not in todos]
        ags += ag
    if todos:
        return todos, "modelo indicado no arquivo", ags

    nome = aba.nome.strip()
    if nome and not NOMES_ABA_GENERICOS.match(nome):
        return [nome], "nome da aba", []
    if rotulo_sem_padrao:
        return [rotulo_sem_padrao], "rótulo Modelo no arquivo", []

    base = os.path.splitext(nome_arq)[0].strip()
    ms, ag = modelos_em(base)
    if ms:
        return ms, "nome do arquivo", ag
    return [base], "nome do arquivo (modelo não identificado)", []


# ---------------------------------------------------------------- valores
def tratar_valor(col, valor, formato):
    """Sem arredondar/converter; só tira espaços. Códigos viram texto preservando zeros."""
    if isinstance(valor, str):
        valor = valor.strip()
        return (valor if valor != "" else None), formato
    if col in COLUNAS_CODIGO and valor is not None and not isinstance(valor, (dt.datetime, dt.date, bool)):
        texto = str(int(valor)) if isinstance(valor, float) and valor.is_integer() else str(valor)
        fmt = (formato or "").strip()
        if FORMATO_ZEROS.match(fmt) and texto.isdigit():
            texto = texto.zfill(len(fmt))  # zeros à esquerda exibidos pelo formato de origem
        return texto, "@"
    return valor, formato


def avaliar_mockup(linha, j_mock):
    """Regra Mock Up: retorna (assinalar_com_X, motivo_da_duvida_ou_None)."""
    tem_termo = any(isinstance(v, str) and TERMO_MOCK.search(v)
                    for k, (v, _) in enumerate(linha) if k != j_mock)
    val = linha[j_mock][0] if j_mock is not None and j_mock < len(linha) else None

    if vazio(val):
        return tem_termo, None
    if isinstance(val, bool):
        estado = "sim" if val else "nao"
    elif isinstance(val, (int, float)):
        estado = "sim" if val == 1 else "nao" if val == 0 else "duvida"
    else:
        s = str(val).strip().lower()
        if s in MOCK_NEGATIVOS:
            estado = "nao"
        elif s in MOCK_AFIRMATIVOS or TERMO_MOCK.search(s):
            estado = "sim"
        else:
            estado = "duvida"

    if estado == "sim":
        return True, None
    if estado == "nao":
        if tem_termo:
            return True, f"coluna Mock Up = '{val}', mas o termo 'mock up' aparece na linha"
        return False, None
    return True, f"valor não reconhecido na coluna Mock Up: '{val}'"


def coletar_pares(aba, i_cab):
    """Códigos 'INTERNO/EXTERNO' (ex.: ZPHIF012X7EV/ZPHEF012X7EV): 1º = IDU, 2º = ODU."""
    idu, odu = set(), set()
    for linha in aba.linhas:
        for v, _ in linha:
            if isinstance(v, str):
                m = RE_PAR_CODIGOS.match(v)
                if m and re.search(r"\d", m.group(1)) and re.search(r"[A-Z]", m.group(1), re.I):
                    idu.add(m.group(1).upper())
                    odu.add(m.group(2).upper())
    return idu, odu


def tipo_por_codigo(valor):
    m = RE_CODIGO_MODELO.match(str(valor)) if isinstance(valor, str) else None
    return None if not m else ("IDU" if m.group(1).upper() == "I" else "ODU")


def avaliar_tipo(linha, j_type, pares, bloco_tipo, j_cc=None):
    """Retorna (IDU|ODU|None, motivo_quando_vazio)."""
    if j_type is not None and j_type < len(linha) and not vazio(linha[j_type][0]):
        v = str(linha[j_type][0]).strip()
        t = TIPO_CURTO.get(v.lower()) or tipo_de_texto(v)
        if t in ("IDU", "ODU"):
            return t, None
        motivo_col = f"valor '{v}' na coluna Type não identifica IDU/ODU"
    else:
        motivo_col = None

    if j_cc is not None and j_cc < len(linha):
        t = tipo_por_codigo(linha[j_cc][0])
        if t:
            return t, None

    achados = set()
    for k, (v, _) in enumerate(linha):
        if k == j_type or not isinstance(v, str):
            continue
        t = tipo_de_texto(v)
        if t == "conflito":
            achados |= {"IDU", "ODU"}
        elif t:
            achados.add(t)
    if len(achados) == 1:
        return achados.pop(), None

    idu_cod, odu_cod = pares
    por_codigo = set()
    for v, _ in linha:
        if not isinstance(v, str) or RE_PAR_CODIGOS.match(v):
            continue  # o par completo pertence ao modelo, não indica a parte
        for tok in re.split(r"[\s;,]+", v.upper()):
            if tok in idu_cod:
                por_codigo.add("IDU")
            if tok in odu_cod:
                por_codigo.add("ODU")
    if len(por_codigo) == 1:
        return por_codigo.pop(), None

    if len(achados) == 2:
        return None, "indicações de IDU e ODU na mesma linha"
    if motivo_col:
        return None, motivo_col
    if bloco_tipo:
        return bloco_tipo, None
    return None, "sem indicação de IDU/ODU"


def ler_titulo(linha, inverso):
    """Linha de título/bloco (ex.: '9KCH', 'IDU', 'Evaporadora'): devolve (modelos, tipo) ou None."""
    preenchidas = [(j, v) for j, (v, _) in enumerate(linha) if not vazio(v)]
    if not preenchidas or len(preenchidas) > 2:
        return None
    if any(not isinstance(v, str) for _, v in preenchidas):
        return None
    if any(inverso.get(c) == j for c in COLUNAS_DE_ITEM for j, _ in preenchidas):
        return None
    texto = " ".join(v.strip() for _, v in preenchidas)
    if len(texto) > 80:
        return None
    ms, ag = modelos_em(texto)
    tipo = tipo_de_texto(texto)
    tipo = tipo if tipo in ("IDU", "ODU") else None
    if not ms and not tipo and len(preenchidas) == 1 and RE_CODIGO_MODELO.match(texto):
        return [], [], None, texto  # título com o código do modelo (packing list): não define a parte
    if not ms and not tipo:
        return None
    return ms, ag, tipo, texto


# ---------------------------------------------------------------- nomes de aba
class Nomeador:
    def __init__(self):
        self.usados = set()

    def nome(self, modelo):
        ajustes = []
        base = INVALIDOS_ABA.sub("-", modelo).strip().strip("'")
        if base != modelo:
            ajustes.append("caracteres inválidos substituídos por '-'" if INVALIDOS_ABA.search(modelo)
                           else "espaços/apóstrofos das pontas removidos")
        if not base:
            base = "Modelo"
            ajustes.append("nome vazio substituído por 'Modelo'")
        n = 1
        while True:
            sufixo = "" if n == 1 else f" ({n})"
            corpo = base
            if len(corpo) + len(sufixo) > 31:
                corpo = corpo[:31 - len(sufixo)].rstrip()
            candidato = corpo + sufixo
            if candidato.lower() not in self.usados:
                break
            n += 1
        if len(base) + len(sufixo) > 31:
            ajustes.append("abreviado para caber em 31 caracteres")
        self.usados.add(candidato.lower())
        return candidato, ajustes


# ---------------------------------------------------------------- principal
def listar_entradas(caminhos, saida):
    arquivos = []
    for c in caminhos:
        if os.path.isdir(c):
            for nome in sorted(os.listdir(c), key=str.lower):
                p = os.path.join(c, nome)
                if os.path.isfile(p):
                    arquivos.append(p)
        elif os.path.isfile(c):
            arquivos.append(c)
        else:
            print(f"[aviso] caminho não encontrado: {c}")
    saida_abs = os.path.abspath(saida).lower()
    validos = []
    for p in arquivos:
        nome = os.path.basename(p)
        if nome.startswith("~$"):
            continue
        if os.path.splitext(nome)[1].lower() not in (".xlsx", ".xlsm", ".xls"):
            continue
        if os.path.abspath(p).lower() == saida_abs:
            continue
        validos.append(p)
    return validos


def carregar_mapeamento(caminho):
    if caminho and os.path.isfile(caminho):
        with open(caminho, encoding="utf-8") as f:
            return json.load(f)
    return {}


def mapeamento_manual(regra, aba):
    i = int(regra["linha_cabecalho"]) - 1
    mapa = {}
    for col, letra in regra.get("colunas", {}).items():
        if col not in COLUNAS:
            raise ValueError(f"coluna desconhecida no mapeamento: {col}")
        mapa[column_index_from_string(str(letra).strip().upper()) - 1] = col
    if i < 0 or i >= len(aba.linhas):
        raise ValueError("linha_cabecalho fora da planilha")
    return completar_cabecalho(aba, i, mapa)


def completar_tipo_por_part_number(grupos_do_arquivo, nome_arq):
    """Linha sem IDU/ODU recebe a parte que o mesmo Part Number tem em outra linha do MESMO arquivo."""
    i_pn, i_type = COLUNAS.index("Part Number"), COLUNAS.index(COL_TYPE)
    prefixo = nome_arq + " / "
    conhecidos = {}
    for g in grupos_do_arquivo:
        for origem, _, valores, _, _ in g["linhas"]:
            if not origem.startswith(prefixo):
                continue
            pn, tipo = valores[i_pn][0], valores[i_type][0]
            if pn and tipo:
                conhecidos.setdefault(str(pn), set()).add(tipo)
    for g in grupos_do_arquivo:
        for k, (aba_nome, lin, valores, duvida_mock, motivo) in enumerate(g["linhas"]):
            pn = valores[i_pn][0]
            if not aba_nome.startswith(prefixo) or valores[i_type][0] or not pn or str(pn) not in conhecidos:
                continue
            tipos = conhecidos[str(pn)]
            if len(tipos) == 1:
                valores[i_type] = (next(iter(tipos)), "General")
                g["linhas"][k] = (aba_nome, lin, valores, duvida_mock, None)
            else:
                g["linhas"][k] = (aba_nome, lin, valores, duvida_mock,
                                  f"Part Number {pn} aparece como IDU e como ODU neste arquivo")


def faixas(nums):
    """[3,4,5,9] -> 'linhas 3-5, 9'"""
    partes, ini = [], None
    for i, n in enumerate(nums):
        if ini is None:
            ini = n
        if i + 1 == len(nums) or nums[i + 1] != n + 1:
            partes.append(f"{ini}-{n}" if n != ini else f"{n}")
            ini = None
    return "linhas " + ", ".join(partes)


def eh_packing_list(aba):
    if RE_NOME_PL.match(aba.nome):
        return True
    return any(isinstance(v, str) and RE_PACKING.search(v)
               for linha in aba.linhas[:30] for v, _ in linha)


def copiar_aba(aba, ws):
    """Copia valores, formatação, mesclagens, larguras e alturas sem alterar nada."""
    if aba.ws is None:  # .xls: só valores e formato numérico
        for r, linha in enumerate(aba.linhas, 1):
            for c, (v, fmt) in enumerate(linha, 1):
                if v is not None:
                    cel = ws.cell(r, c, v)
                    cel.number_format = fmt or "General"
        return
    src = aba.ws
    for row in src.iter_rows():
        for c in row:
            if c.value is None and not c.has_style:
                continue
            n = ws.cell(c.row, c.column)
            if c.value is not None:
                n.value = c.value
            if c.has_style:
                n.font, n.fill, n.border = copy(c.font), copy(c.fill), copy(c.border)
                n.alignment, n.protection = copy(c.alignment), copy(c.protection)
                n.number_format = c.number_format
    for faixa in src.merged_cells.ranges:
        ws.merge_cells(str(faixa))
    for letra, d in src.column_dimensions.items():
        ws.column_dimensions[letra].width = d.width
        ws.column_dimensions[letra].hidden = d.hidden
    for num, d in src.row_dimensions.items():
        if d.height is not None:
            ws.row_dimensions[num].height = d.height
    ws.freeze_panes = src.freeze_panes
    ws.sheet_view.showGridLines = src.sheet_view.showGridLines


def novo_grupo(nome_arq, modelo):
    return {"arquivos": [], "modelo": modelo, "origens_modelo": [], "abas_origem": [],
            "linhas": [], "colunas_encontradas": set(), "extras": [], "repetidas": []}


def consolidar(arquivos, saida, mapeamento):
    rel = {"lidos": 0, "abas": [], "erros": [], "ignoradas": [], "pendentes": [], "info": [],
           "ajustes_nome": [], "modelos_sem_id": [], "agrupados": [], "comuns": [], "copias": []}
    grupos = OrderedDict()  # ("modelo", modelo) -> dados; ("__copia__", n) -> packing list

    for caminho in arquivos:
        nome_arq = os.path.basename(caminho)
        try:
            abas = ler_arquivo(caminho)
        except Exception as e:
            rel["erros"].append(f"{nome_arq}: arquivo ilegível/corrompido ({e}) - pulado")
            continue
        rel["lidos"] += 1

        for aba in abas:
            onde = f"{nome_arq} / aba '{aba.nome}'"
            chave_map = f"{nome_arq}|{aba.nome}"
            if not any(not vazio(v) for linha in aba.linhas for v, _ in linha):
                rel["ignoradas"].append(f"{onde}: vazia")
                continue
            if eh_packing_list(aba) and chave_map not in mapeamento:
                grupos[("__copia__", len(grupos))] = {"copia": aba, "arquivo": nome_arq}
                continue
            regra = mapeamento.get(chave_map)
            try:
                cab = mapeamento_manual(regra, aba) if regra else achar_cabecalho(aba)
            except Exception as e:
                rel["erros"].append(f"{chave_map}: mapeamento manual inválido ({e})")
                continue
            if cab is None:
                vistos = []
                for linha in aba.linhas[:LINHAS_BUSCA_CABECALHO]:
                    textos = [str(v).strip() for v, _ in linha if not vazio(v)]
                    if len(textos) >= 2:
                        vistos = textos[:12]
                        break
                rel["pendentes"].append(
                    f"{onde}: cabeçalho ausente ou irreconhecível (primeira linha com dados: {vistos}). "
                    f"Confirme o mapeamento em mapeamento.json com a chave \"{chave_map}\".")
                continue
            i_cab, mapa, extras, repetidas = cab
            inverso = {col: j for j, col in mapa.items()}
            dir_ini, mapa_dir = (None, {}) if regra else bloco_direito(aba.linhas[i_cab], mapa)
            if dir_ini is not None:
                def dentro(x, lim=dir_ini):  # coluna (letra) do extra/repetida está no bloco da direita?
                    m = re.search(r"\(([A-Z]{1,3})\)(?: ->|$)", x)
                    return bool(m) and column_index_from_string(m.group(1)) >= lim
                extras = [x for x in extras if not dentro(x)]
                repetidas = [x for x in repetidas if not dentro(x)]
                rel["info"].append(f"{onde}: bloco da direita (composição do mock-up) lido nas colunas "
                                   f"{get_column_letter(dir_ini)}:{get_column_letter(max(mapa_dir) + 1)} - "
                                   f"cada item vira uma linha própria (Mock Up = X)")
            itens_dir = []

            if regra and regra.get("modelo"):
                ms, ag = modelos_em(regra["modelo"])
                ms_aba, origem_aba = (ms or [str(regra["modelo"]).strip()]), "mapeamento manual"
            else:
                ms_aba, origem_aba, ag = modelo_da_aba(aba, i_cab, nome_arq)
            for texto in ag:
                rel["agrupados"].append(f"'{texto}' ({onde}, via {origem_aba}) -> {', '.join(ms_aba)}")
            fixo = len(ms_aba) == 1 and (origem_aba == "mapeamento manual" or
                                         (origem_aba == "nome da aba" and bool(modelos_em(aba.nome)[0])))

            pares = coletar_pares(aba, i_cab)
            j_mod = inverso.get(COL_MODELO)
            bloco_modelos, bloco_tipo = None, None
            usou_fallback = False
            abas_tocadas = set()
            fora_do_padrao = []

            for r in range(i_cab + 1, len(aba.linhas)):
                linha = aba.linhas[r]
                if all(vazio(v) for v, _ in linha):
                    continue  # linha em branco não vira linha na saída
                linha_toda = linha
                if dir_ini is not None:
                    linha = linha_toda[:dir_ini - 1]  # bloco principal (sem o rótulo nem a composição)
                    lab = linha_toda[dir_ini - 1][0] if dir_ini - 1 < len(linha_toda) else None
                    vd = [(None, "General")] * len(COLUNAS)
                    for j, col in mapa_dir.items():
                        if j < len(linha_toda):
                            vd[COLUNAS.index(col)] = tratar_valor(col, *linha_toda[j])
                    cab_dir = eh_cabecalho_repetido(linha_toda[dir_ini - 1:])  # cabeçalho do bloco repetido (ex.: início do ODU)
                    if not cab_dir and any(vd[COLUNAS.index(c)][0] is not None for c in ("Part Number", "EC Code", "Description of Goods")):
                        t_lab = tipo_de_texto(lab) if not vazio(lab) else None
                        vd[COLUNAS.index(COL_TYPE)] = (t_lab if t_lab in ("IDU", "ODU") else None, "General")
                        eh_mock = any(isinstance(v, str) and bool(TERMO_MOCK.search(v)) for v, _ in linha_toda[dir_ini - 1:])
                        vd[COLUNAS.index(COL_MOCK)] = ("X" if eh_mock else None, "General")
                        itens_dir.append((r, vd, None if eh_mock else f"rótulo do bloco da direita sem 'mock up': '{lab}'",
                                          None if vd[COLUNAS.index(COL_TYPE)][0] else "rótulo do bloco da direita sem IDU/ODU"))
                    if all(vazio(v) for v, _ in linha):
                        continue  # só havia composição do mock-up nesta linha
                if any(isinstance(v, str) and RE_RODAPE.match(v) for v, _ in linha):
                    rel["info"].append(f"{onde}: rodapé a partir da linha {r + 1} não copiado "
                                       f"({next(v.strip() for v, _ in linha if isinstance(v, str) and RE_RODAPE.match(v))})")
                    break
                if eh_cabecalho_repetido(linha):
                    rel["info"].append(f"{onde} linha {r + 1}: cabeçalho repetido - não copiado")
                    continue
                tit = ler_titulo(linha, inverso)
                if tit:
                    ms_t, ag_t, tipo_t, texto = tit
                    if ms_t:
                        bloco_modelos = ms_t
                        bloco_tipo = tipo_t  # novo modelo zera a parte, salvo se o título já indicar
                        for t in ag_t:
                            rel["agrupados"].append(f"'{t}' ({onde}, título na linha {r + 1}) -> {', '.join(ms_t)}")
                    elif tipo_t:
                        bloco_tipo = tipo_t
                    rel["info"].append(f"{onde} linha {r + 1}: título de bloco '{texto}' - usado para "
                                       f"{'modelo ' + '/'.join(ms_t) if ms_t else ''}"
                                       f"{' e ' if ms_t and tipo_t else ''}{'parte ' + tipo_t if tipo_t else ''}"
                                       f" (não copiado como item)")
                    continue

                # ---- modelo(s) da linha
                if fixo:
                    alvo, origem_linha = ms_aba, origem_aba
                else:
                    da_linha = []
                    if j_mod is not None and j_mod < len(linha) and not vazio(linha[j_mod][0]):
                        valor = str(linha[j_mod][0]).strip()
                        da_linha = modelos_em(valor)[0] or [valor]
                    alvo = da_linha or bloco_modelos or ms_aba
                    origem_linha = ("coluna Modelo" if da_linha else
                                    "título de bloco no arquivo" if bloco_modelos else origem_aba)
                    if not da_linha and not bloco_modelos:
                        usou_fallback = True
                comum = False
                if len(alvo) > 1:  # modelo agrupado: tenta achar CH/CO na própria linha
                    dicas = []
                    for v, _ in linha:
                        if isinstance(v, str):
                            dicas += [m for m in modelos_em(v)[0] if m in alvo and m not in dicas]
                    if dicas:
                        alvo = dicas
                    comum = len(alvo) > 1

                # ---- colunas
                valores = []
                for col in COLUNAS:
                    j = inverso.get(col)
                    if col in (COL_MOCK, COL_TYPE) or j is None or j >= len(linha):
                        valores.append((None, "General"))
                    else:
                        valores.append(tratar_valor(col, *linha[j]))
                marcar, duvida_mock = avaliar_mockup(linha, inverso.get(COL_MOCK))
                j_ec = inverso.get("EC Code")
                ec_txt = str(linha[j_ec][0] or "").strip().split(".")[0] if j_ec is not None and j_ec < len(linha) else ""
                if not marcar and RE_EC_MOCKUP.fullmatch(ec_txt):
                    marcar = True  # EC 220…/221… = o próprio mock-up (IDU/ODU)
                if all(v is None for v, _ in valores):
                    fora_do_padrao.append(r + 1)
                    continue
                tipo, motivo_tipo = avaliar_tipo(linha, inverso.get(COL_TYPE), pares, bloco_tipo,
                                                 inverso.get("Commercial Code"))
                if marcar:
                    valores[COLUNAS.index(COL_MOCK)] = ("X", "General")
                if tipo:
                    valores[COLUNAS.index(COL_TYPE)] = (tipo, "General")
                if comum:  # modelo agrupado sem indicação de CH/CO: não entra em aba, só no relatório
                    resumo = " | ".join(str(v) for v, _ in valores if v is not None)
                    rel["comuns"].append(f"{onde} linha {r + 1}: sem indicação de "
                                         f"{' ou '.join(alvo)} - NÃO copiada [{resumo}]")
                    continue

                for modelo in alvo:
                    g = grupos.setdefault(("modelo", modelo.lower()), novo_grupo(nome_arq, modelo))
                    if nome_arq not in g["arquivos"]:
                        g["arquivos"].append(nome_arq)
                    if f"{nome_arq} / {aba.nome}" not in g["abas_origem"]:
                        g["abas_origem"].append(f"{nome_arq} / {aba.nome}")
                    if origem_linha not in g["origens_modelo"]:
                        g["origens_modelo"].append(origem_linha)
                    if id(g) not in abas_tocadas:
                        abas_tocadas.add(id(g))
                        g["colunas_encontradas"].update(mapa.values())
                        g["extras"] += [f"[{nome_arq} / {aba.nome}] {x}" for x in extras]
                        g["repetidas"] += [f"[{nome_arq} / {aba.nome}] {x}" for x in repetidas]
                    g["linhas"].append((f"{nome_arq} / {aba.nome}", r + 1, list(valores), duvida_mock, motivo_tipo))

            for r, vd, duv, mot in itens_dir:
                for modelo in (ms_aba if fixo else (bloco_modelos or ms_aba)):
                    g = grupos.setdefault(("modelo", modelo.lower()), novo_grupo(nome_arq, modelo))
                    if nome_arq not in g["arquivos"]:
                        g["arquivos"].append(nome_arq)
                    if f"{nome_arq} / {aba.nome}" not in g["abas_origem"]:
                        g["abas_origem"].append(f"{nome_arq} / {aba.nome}")
                    if id(g) not in abas_tocadas:
                        abas_tocadas.add(id(g))
                        g["colunas_encontradas"].update(mapa.values())
                    g["linhas"].append((f"{nome_arq} / {aba.nome} (composição do mock-up)", r + 1, list(vd), duv, mot))
            if fora_do_padrao:
                rel["ignoradas"].append(f"{onde}: {len(fora_do_padrao)} linha(s) só com dados em colunas fora do "
                                        f"padrão (ex.: tabela ao lado) - não copiadas: {faixas(fora_do_padrao)}")
            if usou_fallback and origem_aba.startswith("nome do arquivo (modelo"):
                rel["modelos_sem_id"].append(f"{onde}: modelo não identificado - usado '{ms_aba[0]}'")

        completar_tipo_por_part_number([g for g in grupos.values() if "copia" not in g], nome_arq)

    return gravar(grupos, saida, rel)


def gravar(grupos, saida, rel):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    nomeador = Nomeador()
    por_modelo = OrderedDict()
    negrito = Font(bold=True)
    fundo = PatternFill("solid", fgColor="D9E1F2")
    i_type, i_mock = COLUNAS.index(COL_TYPE), COLUNAS.index(COL_MOCK)

    for g in grupos.values():
        if "copia" in g:  # packing list copiada como está
            nome_aba, ajustes = nomeador.nome(g["copia"].nome.strip())
            if ajustes:
                rel["ajustes_nome"].append(f"'{g['copia'].nome}' ({g['arquivo']}) -> '{nome_aba}': {'; '.join(ajustes)}")
            copiar_aba(g["copia"], wb.create_sheet(nome_aba))
            rel["copias"].append(f"'{nome_aba}' <- {g['arquivo']} (aba '{g['copia'].nome}', "
                                 f"{len(g['copia'].linhas)} linhas)")
            continue
        nome_aba, ajustes = nomeador.nome(g["modelo"])
        if ajustes:
            rel["ajustes_nome"].append(f"'{g['modelo']}' -> '{nome_aba}': {'; '.join(ajustes)}")
        ws = wb.create_sheet(nome_aba)
        for c, titulo in enumerate(COLUNAS, 1):
            cel = ws.cell(1, c, titulo)
            cel.font, cel.fill = negrito, fundo
            cel.alignment = Alignment(vertical="center")
        ws.freeze_panes = "A2"
        larguras = [len(t) for t in COLUNAS]
        vistos, duplicatas, mock_duvidas, sem_tipo = {}, [], [], []
        por_item = OrderedDict()  # (Commercial Code, Part Number) -> [(linha, arquivo)]
        i_cc, i_pn = COLUNAS.index("Commercial Code"), COLUNAS.index("Part Number")
        cont = {"IDU": 0, "ODU": 0, "mock": 0}

        # itens gravados em sequência (linha 2, 3, 4...) - nunca há linha em branco entre eles
        for k, (aba_orig, lin_orig, valores, duvida_mock, motivo_tipo) in enumerate(g["linhas"], 2):
            origem = f"{aba_orig} linha {lin_orig}"
            tipo = valores[i_type][0]
            if tipo in cont:
                cont[tipo] += 1
            else:
                sem_tipo.append(f"linha {k} ({origem}): {motivo_tipo}")
            if valores[i_mock][0] == "X":
                cont["mock"] += 1
            if duvida_mock:
                mock_duvidas.append(f"linha {k} ({origem}): {duvida_mock}")
            for c, (v, fmt) in enumerate(valores, 1):
                cel = ws.cell(k, c)
                cel.number_format = "@" if COLUNAS[c - 1] in COLUNAS_CODIGO else (fmt or "General")
                cel.value = v
                if v is not None:
                    larguras[c - 1] = max(larguras[c - 1], min(len(str(v)), 60))
            if valores[i_pn][0]:
                por_item.setdefault((valores[i_cc][0], valores[i_pn][0]), []).append(
                    (k, aba_orig.split(" / ")[0]))
            chave = tuple(v for v, _ in valores)
            if chave in vistos:
                duplicatas.append(f"linha {k} = linha {vistos[chave]} ({origem})")
            else:
                vistos[chave] = k
        for c, w in enumerate(larguras, 1):
            ws.column_dimensions[get_column_letter(c)].width = w + 2
        ws.auto_filter.ref = f"A1:{get_column_letter(len(COLUNAS))}{max(1, len(g['linhas']) + 1)}"

        # conferência: nenhuma linha em branco entre o cabeçalho e o último item
        brancas = [r for r in range(2, ws.max_row + 1)
                   if all(vazio(ws.cell(r, c).value) for c in range(1, len(COLUNAS) + 1))]

        info = {
            "aba": nome_aba, "modelo": g["modelo"], "arquivo": ", ".join(g["arquivos"]),
            "arquivos": g["arquivos"],
            "abas_origem": g["abas_origem"], "origem_modelo": ", ".join(g["origens_modelo"]),
            "linhas": len(g["linhas"]), "idu": cont["IDU"], "odu": cont["ODU"], "sem_tipo": sem_tipo,
            "vazias": [c for c in COLUNAS if c not in g["colunas_encontradas"]],
            "extras": g["extras"], "repetidas": g["repetidas"], "duplicatas": duplicatas,
            "mock_x": cont["mock"], "mock_duvidas": mock_duvidas, "brancas": brancas,
            "entre_cis": [(chave, ocorr) for chave, ocorr in por_item.items()
                          if len({arq for _, arq in ocorr}) > 1],
        }
        rel["abas"].append(info)
        por_modelo.setdefault(g["modelo"].lower(), []).append(info)

    rel["multi"] = [i for i in rel["abas"] if len(i["arquivos"]) > 1]

    if not wb.worksheets:
        print("\nNenhuma aba gerada - arquivo consolidado NÃO foi gravado.")
        return rel, None

    os.makedirs(os.path.dirname(os.path.abspath(saida)), exist_ok=True)
    try:
        wb.save(saida)
    except PermissionError:
        raiz, ext = os.path.splitext(saida)
        saida = f"{raiz}_{dt.datetime.now():%Y%m%d_%H%M%S}{ext}"
        wb.save(saida)
        rel["erros"].append(f"arquivo de saída estava aberto/bloqueado - gravado como {os.path.basename(saida)}")
    return rel, saida


def montar_relatorio(rel, arquivos, saida):
    L = []
    nenhum = ["   (nenhum)"]
    L.append("RELATÓRIO DE CONSOLIDAÇÃO - AR-CONDICIONADO")
    L.append(f"Data: {dt.datetime.now():%d/%m/%Y %H:%M}")
    L.append(f"Arquivo gerado: {saida or '(nenhum)'}")
    L.append("")
    L.append(f"1. Arquivos lidos: {rel['lidos']} de {len(arquivos)} encontrados")
    L += [f"   - {os.path.basename(a)}" for a in arquivos]
    L.append("")
    L.append(f"2. Abas de modelo geradas: {len(rel['abas'])}")
    for i in rel["abas"]:
        L.append(f"   - '{i['aba']}' <- {'; '.join(i['abas_origem'])} ("
                 f"modelo via {i['origem_modelo']}): {i['linhas']} linhas")
    if rel["copias"]:
        L.append(f"   Packing lists copiadas como estão (sem padronizar colunas, IDU/ODU ou Mock Up): {len(rel['copias'])}")
        L += [f"   - {x}" for x in rel["copias"]]
    brancas = [i for i in rel["abas"] if i["brancas"]]
    if brancas:
        for i in brancas:
            L.append(f"   ATENÇÃO: '{i['aba']}' tem linhas em branco entre itens: {i['brancas']}")
    elif rel["abas"]:
        L.append("   Conferido: nenhuma linha em branco entre os itens de nenhuma aba.")
    L.append("")
    L.append("3. Linhas IDU / ODU por aba:")
    for i in rel["abas"]:
        L.append(f"   - '{i['aba']}': IDU {i['idu']}, ODU {i['odu']}, sem classificação {len(i['sem_tipo'])}")
        L += [f"       {x}" for x in i["sem_tipo"]]
    if not rel["abas"]:
        L += nenhum
    L.append("")
    L.append("4. Modelos presentes em mais de um arquivo (itens reunidos em uma única aba):")
    for i in rel["multi"]:
        L.append(f"   - {i['modelo']}: aba '{i['aba']}' com itens de {', '.join(i['arquivos'])}")
    if not rel["multi"]:
        L += nenhum
    L.append("")
    L.append("5. Colunas que ficaram vazias (não existiam na origem):")
    vaz = [i for i in rel["abas"] if i["vazias"]]
    for i in vaz:
        L.append(f"   - '{i['aba']}': {', '.join(i['vazias'])}")
    if not vaz:
        L.append("   (nenhuma)")
    L.append("   Obs.: Type (IDU/ODU) e Mock Up são preenchidas pelas regras mesmo sem coluna na origem.")
    L.append("")
    L.append("6. Linhas assinaladas como Mock Up (X):")
    for i in rel["abas"]:
        L.append(f"   - '{i['aba']}': {i['mock_x']} linha(s)"
                 + (f", {len(i['mock_duvidas'])} por dúvida (conferir):" if i["mock_duvidas"] else ""))
        L += [f"       {d}" for d in i["mock_duvidas"]]
    if not rel["abas"]:
        L += nenhum
    L.append("")
    L.append("7. Colunas ignoradas (fora do padrão):")
    ign = [i for i in rel["abas"] if i["extras"] or i["repetidas"]]
    for i in ign:
        L.append(f"   - '{i['aba']}':")
        L += [f"       {x}" for x in i["extras"]]
        L += [f"       {x} (coluna repetida)" for x in i["repetidas"]]
    if not ign:
        L.append("   (nenhuma)")
    L.append("")
    L.append("8. Modelos agrupados separados em abas distintas:")
    L += [f"   - {x}" for x in dict.fromkeys(rel["agrupados"])] or nenhum
    if rel["comuns"]:
        L.append(f"   Linhas sem indicação de CH/CO, NÃO incluídas em nenhuma aba ({len(rel['comuns'])}) - conferir:")
        L += [f"       {x}" for x in rel["comuns"]]
    L.append("")
    L.append("9. Outros nomes de abas ajustados:")
    L += [f"   - {x}" for x in rel["ajustes_nome"]] or nenhum
    L.append("")
    L.append("10. Arquivos/abas com erro, ignorados ou pendentes:")
    itens = ([f"   - [ERRO] {x}" for x in rel["erros"]]
             + [f"   - [PENDENTE - confirmar mapeamento] {x}" for x in rel["pendentes"]]
             + [f"   - [AVISO] {x}" for x in rel["modelos_sem_id"]]
             + [f"   - [IGNORADO] {x}" for x in rel["ignoradas"]]
             + [f"   - [INFO] {x}" for x in rel["info"]])
    L += itens or nenhum
    L.append("")
    L.append("11. Duplicatas e itens repetidos (mantidos na saída, nada é somado):")
    ent = [i for i in rel["abas"] if i["entre_cis"]]
    if ent:
        L.append("   Itens repetidos em CIs diferentes (mesmo Commercial Code + Part Number) - mantidos em linhas")
        L.append("   separadas, SEM somar quantidades ou pesos:")
        for i in ent:
            L.append(f"   - '{i['aba']}': {len(i['entre_cis'])} item(ns)")
            for (cc, pn), ocorr in i["entre_cis"]:
                L.append(f"       {cc or '(sem Commercial Code)'} / {pn}: "
                         + "; ".join(f"linha {k} ({arq})" for k, arq in ocorr))
    dup = [i for i in rel["abas"] if i["duplicatas"]]
    if dup:
        L.append("   Duplicatas exatas (linhas idênticas em todas as colunas):")
    for i in dup:
        L.append(f"   - '{i['aba']}': {len(i['duplicatas'])}")
        L += [f"       {d}" for d in i["duplicatas"]]
    if not dup:
        L.append("   Duplicatas exatas: (nenhuma)")
    return "\n".join(L)


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser(description="Consolida planilhas Excel de modelos de ar-condicionado.")
    ap.add_argument("entradas", nargs="*", help="pastas e/ou arquivos Excel (padrão: pasta ENTRADA)")
    ap.add_argument("-o", "--saida", default=os.path.join(AQUI, "SAIDA", "consolidado.xlsx"))
    ap.add_argument("-m", "--mapeamento", default=os.path.join(AQUI, "mapeamento.json"))
    args = ap.parse_args()

    entradas = args.entradas
    if not entradas:
        pasta = os.path.join(AQUI, "ENTRADA")
        if not os.path.isdir(pasta):
            os.makedirs(pasta)
            print(f"Pasta criada: {pasta}\nColoque os arquivos Excel nela e rode novamente.")
            return 1
        entradas = [pasta]

    arquivos = listar_entradas(entradas, args.saida)
    if not arquivos:
        print("Nenhum arquivo Excel (.xlsx/.xlsm/.xls) encontrado nas entradas informadas.")
        return 1

    mapeamento = carregar_mapeamento(args.mapeamento)
    rel, saida = consolidar(arquivos, args.saida, mapeamento)
    texto = montar_relatorio(rel, arquivos, saida)
    print(texto)
    if saida:
        caminho_rel = os.path.splitext(saida)[0] + "_relatorio.txt"
        with open(caminho_rel, "w", encoding="utf-8-sig") as f:
            f.write(texto)
        print(f"\nRelatório gravado em: {caminho_rel}")
    return 2 if rel["pendentes"] else 0


if __name__ == "__main__":
    sys.exit(main())
