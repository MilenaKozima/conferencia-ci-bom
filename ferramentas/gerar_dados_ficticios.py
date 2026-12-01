# Gera (1) a CI fictícia no formato lido pelos agentes e (2) a especificação do BOM fictício (bom_spec.json),
# usada por montar_bom_ficticio.py. Todos os dados são inventados (semente fixa: o resultado é sempre o mesmo).
# Uso: python gerar_dados_ficticios.py <pasta_da_ci> <bom_spec.json>
import random, datetime, sys, json, os
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill

random.seed(4242)
OUT_DIR, SPEC = sys.argv[1], sys.argv[2]

CAPS = ["9K", "12K", "18K", "24K", "30K"]
CAPI = {c: i for i, c in enumerate(CAPS)}
# modelo BOM, aba CI, cap, CH/CO, qtd conjuntos, CI detalhada (com composição do mock-up)?
MODELOS = [("9KCH", "9K CH", "9K", "CH", 1800, False), ("12KCO", "12K CO", "12K", "CO", 2600, False),
           ("18KCH", "18K CH", "18K", "CH", 1500, True), ("24KCO", "24K CO", "24K", "CO", 1200, True),
           ("30KCH", "30K CH", "30K", "CH", 900, False)]

used = set()
def pn():
    while True:
        v = "9" + str(random.randint(1, 8)) + "".join(str(random.randint(0, 9)) for _ in range(12))
        if v not in used:
            used.add(v); return v

# ---------------------------------------------------------------- catálogo de peças fictícias
# (codigo, PT, EN, und('IDU','ODU','AMBAS'), mock(True = composição do mock-up), peso kg, qtd, só CH?, origem)
P = []
def add(cod, pt, en, und, mock, peso, qtd=1, so_ch=False, origem="Importado", caps=None):
    P.append(dict(cod=cod, pt=pt, en=en, und=und, mock=mock, peso=peso, qtd=qtd, so_ch=so_ch,
                  origem=origem, caps=caps, pn=pn()))
# peças separadas
add("1150110500", "PARAFUSO AUTOATARRAXANTE CABEÇA PANELA ST4,2X12", "SELF-TAPPING SCREW PAN HEAD ST4.2X12", "AMBAS", False, 0.0014, 4)
add("1150110501", "PARAFUSO SEXTAVADO FLANGEADO ST4,8X16", "HEX FLANGE TAPPING SCREW ST4.8X16", "ODU", False, 0.0033, 6)
add("1150110502", "PORCA FLANGEADA M8 ZINCADA", "FLANGE NUT M8 ZINC PLATED", "ODU", False, 0.0045, 3)
add("1120110500", "ABRAÇADEIRA NYLON 3,6X160 PRETA", "NYLON CABLE TIE 3.6X160 BLACK", "AMBAS", False, 0.0007, 2)
add("1120110501", "ABRAÇADEIRA NYLON ALTA TEMPERATURA 4,8X150", "NYLON CABLE TIE HEAT RESISTANT 4.8X150", "ODU", False, 0.0008, 2)
add("1130110500", "SENSOR NTC 10K TUBULAÇÃO", "NTC TEMPERATURE PROBE 10K PIPE", "ODU", False, 0.028)
add("1130110501", "SENSOR NTC 10K AMBIENTE", "NTC TEMPERATURE PROBE 10K ROOM", "IDU", False, 0.021)
add("1130410500", "MÓDULO WI-FI WLM-2", "SMART CONTROL MODULE WLM-2", "IDU", False, 0.0095)
add("1130710500", "COMANDO SEM FIO RC-Z7 SEM PILHAS", "REMOTE CONTROLLER RC-Z7 WITHOUT BATTERY", "IDU", False, 0.071)
add("1900110500", "ELETRODO DE BRASAGEM COBRE-FÓSFORO 2,5X500", "BRAZING ROD COPPER-PHOSPHOR 2.5X500", "ODU", False, 0.0035)
add("1900110501", "ELETRODO DE BRASAGEM PRATA 2% 2,0X500", "BRAZING ROD SILVER 2% 2.0X500", "ODU", False, 0.0006)
add("1110710500", "VÁLVULA 4 VIAS STV-10 230V", "4-WAY VALVE BODY STV-10 230V", "ODU", False, 0.108, so_ch=True)
add("1130210500", "BOBINA DA VÁLVULA 4 VIAS 230V", "4-WAY VALVE SOLENOID COIL 230V", "ODU", False, 0.101, so_ch=True)
add("1110410500", "CHICOTE DE ALIMENTAÇÃO DO COMPRESSOR 3P", "COMPRESSOR POWER HARNESS 3P", "ODU", False, 0.061)
add("1120210500", "AMORTECEDOR DE BORRACHA DO COMPRESSOR", "COMPRESSOR RUBBER DAMPER", "ODU", False, 0.012, 3)
add("1160410500", "SACO PLÁSTICO PE EVAPORADORA", "PE PACKING BAG INDOOR UNIT", "IDU", False, 0.045)
# itens nacionais (só no BOM; a CI não cobra)
add("1160100500", "MANUAL DE INSTALAÇÃO PT/ES", "INSTALLATION MANUAL PT/ES", "IDU", False, 0.045, origem="Nacional")
add("1160300500", "ETIQUETA DE IDENTIFICAÇÃO DO PRODUTO", "PRODUCT RATING LABEL", "ODU", False, 0.002, origem="Nacional")
# composição do mock-up IDU
add("1100110500", "GABINETE DA EVAPORADORA", "INDOOR CASING", "IDU", True, 0.92)
add("1100210500", "TAMPA FRONTAL DA EVAPORADORA", "INDOOR FRONT PANEL", "IDU", True, 0.64)
add("1100310500", "DEFLETOR DE AR HORIZONTAL", "HORIZONTAL LOUVER", "IDU", True, 0.18)
add("1100410500", "HÉLICE TANGENCIAL DA EVAPORADORA", "CROSS FLOW FAN WHEEL", "IDU", True, 0.31)
add("1100910500", "FILTRO DE AR (PAR)", "AIR FILTER MESH PAIR", "IDU", True, 0.06)
add("1140310500", "MOTOR DO VENTILADOR DA EVAPORADORA DC 310V", "INDOOR FAN MOTOR DC 310V", "IDU", True, 0.74)
add("1140410500", "MOTOR DE OSCILAÇÃO 12V", "SWING MOTOR 12V", "IDU", True, 0.04)
add("1130310500", "PLACA DE CONTROLE DA EVAPORADORA", "INDOOR CONTROL PCB ASSEMBLY", "IDU", True, 0.21)
add("1100710500", "CAIXA PLÁSTICA DOS ELÉTRICOS", "MAIN CONTROL BOX HOUSING", "IDU", True, 0.15)
add("1160210500", "EMBALAGEM DE PAPELÃO DA EVAPORADORA", "CARTON BOX INDOOR UNIT", "IDU", True, 0.95)
add("1160510500", "CALÇO DE EPS DA EVAPORADORA", "EPS PACKING SET INDOOR UNIT", "IDU", True, 0.22)
for c in CAPS:  # evaporadora por capacidade
    add(f"111061{500 + CAPI[c]:04d}", f"EVAPORADORA {c}", f"EVAPORATOR COIL ASSEMBLY {c}", "IDU", True,
        round(1.6 + CAPI[c] * 0.7, 3), caps=[c])
# composição do mock-up ODU
add("1100510500", "HÉLICE DA CONDENSADORA", "OUTDOOR AXIAL FAN BLADE", "ODU", True, 0.38)
add("1100610500", "GRADE DE PROTEÇÃO DA HÉLICE", "FAN PROTECTIVE GRILLE", "ODU", True, 0.27)
add("1140210500", "MOTOR DO VENTILADOR DA CONDENSADORA", "OUTDOOR FAN MOTOR", "ODU", True, 1.45)
add("1150210500", "COBERTURA SUPERIOR DA CONDENSADORA", "OUTDOOR TOP COVER", "ODU", True, 0.82)
add("1150310500", "LATERAL DIREITA DA CONDENSADORA", "SIDE PANEL RIGHT", "ODU", True, 0.66)
add("1150410500", "TAMPA FRONTAL DA CONDENSADORA", "OUTDOOR FRONT PANEL", "ODU", True, 1.21)
add("1150510500", "BANDEJA BASE DA CONDENSADORA", "BASE PAN ASSEMBLY", "ODU", True, 1.56)
add("1150610500", "CAVALETE DO MOTOR DO VENTILADOR", "FAN MOTOR BRACKET", "ODU", True, 0.29)
add("1150710500", "DIVISÓRIA DA CONDENSADORA", "PARTITION PLATE", "ODU", True, 0.34)
add("1170110500", "REGISTRO DE SERVIÇO - LINHA DE GÁS 3/8", "SERVICE VALVE 3/8 GAS SIDE", "ODU", True, 0.21)
add("1170210500", "REGISTRO DE SERVIÇO - LINHA DE LÍQUIDO 1/4", "SERVICE VALVE 1/4 LIQUID SIDE", "ODU", True, 0.14)
add("1130310501", "PLACA DE CONTROLE DA CONDENSADORA", "OUTDOOR CONTROL PCB ASSEMBLY", "ODU", True, 0.33)
add("1160210501", "EMBALAGEM DE PAPELÃO DA CONDENSADORA", "CARTON BOX OUTDOOR UNIT", "ODU", True, 1.35)
add("1160510501", "CALÇO DE EPS DA CONDENSADORA", "EPS PACKING SET OUTDOOR UNIT", "ODU", True, 0.31)
for c in CAPS:
    add(f"111051{500 + CAPI[c]:04d}", f"TROCADOR DE CALOR DA CONDENSADORA {c}",
        f"CONDENSER COIL ASSEMBLY {c}", "ODU", True, round(2.4 + CAPI[c] * 0.9, 3), caps=[c])
    add(f"114011{500 + CAPI[c]:04d}", f"COMPRESSOR ROTATIVO {c}", f"ROTARY COMPRESSOR {c}",
        "ODU", True, round(7.5 + CAPI[c] * 2.1, 3), caps=[c])

for p in P:
    assert len(p["cod"]) == 10 and p["cod"].isdigit(), p["cod"]

def mock_prod(m):
    mod, aba, cap, t, qty, det = m
    ss = f"{CAPI[cap] + 1:02d}"; seq = "0500" if t == "CH" else "0501"   # subgrupo 01 = 9K ... 05 = 30K
    return (dict(cod=f"220{ss}1{seq}", pt=f"MOCK-UP INTERNO {cap}{t}", en=f"IDU MOCK UP {cap}{t}", und="IDU", pn=pn()),
            dict(cod=f"221{ss}1{seq}", pt=f"MOCK-UP EXTERNO {cap}{t}", en=f"ODU MOCK UP {cap}{t}", und="ODU", pn=pn()))

def itens_modelo(m):
    mod, aba, cap, t, qty, det = m
    out = []
    for p in P:
        if p["so_ch"] and t != "CH": continue
        if p["caps"] and cap not in p["caps"]: continue
        peso = round(p["peso"] * (1 + 0.12 * CAPI[cap]) if p["mock"] else p["peso"], 6)
        for u in (["ODU", "IDU"] if p["und"] == "AMBAS" else [p["und"]]):
            out.append(dict(p, und=u, peso=peso))
    return out

# ---------------------------------------------------------------- divergências propositais
# (aplicadas SÓ na CI ou SÓ no BOM, para os agentes acharem)
NOVOS_CI = {  # códigos que existem só na CI (não cadastrados no BOM)
    "12KCO": [dict(cod="1130610500", pt="", en="TERMINAL BLOCK 5 WAYS", und="ODU", mock=False, peso=0.034, qtd=1, pn=pn())],
    "18KCH": [dict(cod="1120310500", pt="", en="PIPE SEALING FOAM 20MM", und="IDU", mock=True, peso=0.012, qtd=2, pn=pn())],
    "30KCH": [dict(cod="1150810500", pt="", en="VALVE MOUNTING PLATE", und="ODU", mock=False, peso=0.41, qtd=1, pn=pn()),
              dict(cod="1559990500", pt="", en="ANTI-CORROSION COATING KIT", und="ODU", mock=False, peso=0.05, qtd=1, pn=pn())],
}
FORA_DO_MODELO = {  # cadastrados na CODIGOS, mas o modelo não tem X (BOM) — CI traz
    "9KCH": ["1130410500"],          # Wi-Fi
    "24KCO": ["1120110500"],         # abraçadeira ODU + IDU -> XX
    "18KCH": ["1120210500"],         # amortecedor
}
QTD_DIF = {("18KCH", "1150110500", "ODU"): 5, ("30KCH", "1150110501", "ODU"): 4}   # qtd no BOM diferente da CI
PESO_DIF = {("18KCH", "1140310500"): 0.95, ("12KCO", "1100510500"): 0.52}           # peso no BOM diferente
SO_BOM = {"30KCH": ["1120210500"]}   # importado no BOM que não vem na CI (CI não traz)
PN_DIF = {("24KCO", "1130110500"): "PN alterado na CI"}

# ---------------------------------------------------------------- CI
thin = Side(style="thin"); B = Border(left=thin, right=thin, top=thin, bottom=thin)
AR = lambda sz=10, b=False: Font(name="Arial", size=sz, bold=b)
FILL = PatternFill("solid", fgColor="D9E1F2")
CEN = Alignment(horizontal="center", vertical="center", wrap_text=True); WR = Alignment(vertical="center", wrap_text=True)
EXP = "BOREALIS CLIMATE TRADING CO. LTD. (FICTICIO)"
FAB = ["ALTAIR HVAC COMPONENTS CO., LTD. (FICTICIO)", "VELTRA ELECTRONIC PARTS CO., LTD. (FICTICIO)",
       "KESTREL FLUID CONTROL CO., LTD. (FICTICIO)"]

def cabecalho(ws, inv, com, qty, last):
    ws.merge_cells(f"A1:{last}1"); ws["A1"] = EXP; ws["A1"].font = AR(16, True); ws["A1"].alignment = CEN
    ws.merge_cells(f"A2:{last}2"); ws["A2"] = "UNIT 7, 100 EXAMPLE HARBOUR ROAD, SAMPLE CITY 000000 (ENDERECO FICTICIO)"; ws["A2"].alignment = CEN
    ws.merge_cells(f"A5:{last}5"); ws["A5"] = "ORIGINAL COMMERCIAL INVOICE"; ws["A5"].font = AR(14, True); ws["A5"].alignment = CEN
    L = [(6, "EXPORTER:", EXP), (8, "PHONE:", "+00 000 0000-0000"), (9, "CONTACT:", "MR. JOHN SAMPLE (sales@example.com)"),
         (13, "IMPORTER - CONSIGNEE:", "INDUSTRIA MODELO LTDA (FICTICIA)"),
         (14, "ADDRESS", "AV. EXEMPLO, 1000, CIDADE EXEMPLO - BRASIL"), (15, "CNPJ:", "00.000.000/0001-00"),
         (19, "BENEFICIARY NAME:", EXP), (20, "BANK:", "BANCO EXEMPLO INTERNACIONAL S.A. (FICTICIO)"),
         (21, "SWIFT:", "XXXXXX00XXX"), (22, "ACCOUNT NO:", "000-000000-000"), (23, "PAYMENT TERMS:", "30% TT BEFORE PRODUCTION, 70% OA 60DAYS")]
    for r, k, v in L:
        ws.cell(r, 1, k).font = AR(10, True); ws.cell(r, 3, v).font = AR(10, True)
    R = [(6, "INVOICE NR:", inv), (8, "DATE:", datetime.date(2026, 10, 20)), (10, "AS PER PROFORMA INVOICE NO.", inv.replace("INV", "PI")),
         (11, "QUANTITY OF GOODS:", qty), (12, "MODEL:", com), (13, "SHIPMENT BY:", "SEA"), (15, "PORT OF ORIGIN", "SAMPLE PORT"),
         (16, "PORT OF DESTINATION", "DESTINATION PORT (EXAMPLE)"), (18, "SALE TERMS:", "FOB SAMPLE PORT - INCOTERMS 2020"),
         (22, "ORIGIN AND PROCEDENCE:", "COUNTRY (EXAMPLE)")]
    for r, k, v in R:
        ws.cell(r, 7, k).font = AR(10, True); c = ws.cell(r, 10, v)
        if isinstance(v, datetime.date): c.number_format = "DD/MM/YYYY"

HEAD = ["COMMERCIAL CODE (PRODUCT)", "PART NUMBER FACTORY", "EC CODE", "DESCRIPTION OF GOODS", "MANUFACTUR",
        "NET WEIGHT PER ITEM(KG)", "UNIT OF MEASUREMENT", "TOTAL NET WEIGHT(KG)", "QTY UNIT", "QTY \nPCS", "UNIT PRICE (USD)", "AMOUNT (USD)"]
SIDE = [None, "PART NUMBER FACTORY", None, "DESCRIPTION OF GOODS", "NET WEIGHT PER ITEM(KG)", "UNIT OF MEASUREMENT",
        "TOTAL NET WEIGHT(KG)", "QTY UNIT", "QTY \nPCS", "UNIT PRICE (USD)", "AMOUNT (USD)"]

def linha(ws, r, vals, wrap_col=4):
    for c, v in enumerate(vals, 1):
        x = ws.cell(r, c, v); x.border = B; x.font = AR(10); x.alignment = WR if c == wrap_col else CEN

spec = {"codigos": {}, "modelos": {}}
wb = Workbook(); wb.remove(wb.active)
for m in MODELOS:
    mod, aba, cap, t, qty, det = m
    q_or_f = "Q" if t == "CH" else "F"
    comI, comO = f"ZPHI{q_or_f}{int(cap[:-1]):03d}X7ZX", f"ZPHE{q_or_f}{int(cap[:-1]):03d}X7ZX"
    mpI, mpO = mock_prod(m)
    its = itens_modelo(m)
    novos = NOVOS_CI.get(mod, [])
    ci_its = [i for i in its if i["origem"] == "Importado" and i["cod"] not in SO_BOM.get(mod, [])] + novos
    ws = wb.create_sheet(aba)
    last = "W" if det else "L"
    cabecalho(ws, f"INV99{random.randint(1000000, 9999999)}-{mod}", f"{comI}/{comO}", qty, last)
    for c, h in enumerate(HEAD, 1):
        x = ws.cell(24, c, h); x.font = AR(10, True); x.fill = FILL; x.alignment = CEN; x.border = B
    r = 25
    for und, mp, com in (("IDU", mpI, comI), ("ODU", mpO, comO)):
        comp = [i for i in ci_its if i["mock"] and i["und"] == und]
        peso = round(sum(i["peso"] * i["qtd"] for i in comp), 4)
        preco = round(sum(i["peso"] * i["qtd"] for i in comp) * random.uniform(4, 6), 4)
        desc = f"{und} MOCK UP CONSISTS OF: " + ", ".join(i["en"] for i in comp)
        linha(ws, r, [com, mp["pn"], int(mp["cod"]), desc, FAB[0], peso, "KG", f"=F{r}*J{r}", 1, qty, preco, f"=K{r}*J{r}"])
        ws.row_dimensions[r].height = 90; r += 1
        for i in [i for i in ci_its if not i["mock"] and i["und"] == und]:
            p_ci = i["pn"] if (mod, i["cod"]) not in PN_DIF else pn()
            linha(ws, r, [com, p_ci, int(i["cod"]), i["en"], random.choice(FAB), i["peso"], "KG", f"=F{r}*J{r}",
                          i["qtd"], i["qtd"] * qty, round(random.uniform(0.004, 2.5), 4), f"=K{r}*J{r}"]); r += 1
    end = r - 1
    ws.cell(r, 7, "NET WGT").font = AR(10, True); ws.cell(r, 8, f"=SUM(H25:H{end})")
    ws.cell(r, 10, "TOTAL AMOUNT:").font = AR(10, True); ws.cell(r, 12, f"=SUM(L25:L{end})")
    ws.cell(r + 1, 1, "MODEL"); ws.cell(r + 1, 2, aba)
    ws.cell(r + 3, 1, "MANUFACTURER:").font = AR(10, True)
    for k, f in enumerate(FAB): ws.cell(r + 4 + k, 1, f + " - ENDERECO FICTICIO")
    if det:  # composição do mock-up (bloco direito)
        for k, h in enumerate(SIDE):
            if h:
                x = ws.cell(24, 13 + k, h); x.font = AR(10, True); x.fill = FILL; x.alignment = CEN; x.border = B
        rr = 25
        for und in ("IDU", "ODU"):
            for i in [i for i in ci_its if i["mock"] and i["und"] == und]:
                p_ci = i["pn"] if (mod, i["cod"]) not in PN_DIF else pn()
                vals = [f"{und} MOCK UP ", p_ci, int(i["cod"]), i["en"], i["peso"], "KG", f"=Q{rr}*U{rr}", i["qtd"],
                        f"=T{rr}*$J$11", round(random.uniform(0.05, 9), 4), f"=U{rr}*V{rr}"]
                for k, v in enumerate(vals):
                    x = ws.cell(rr, 13 + k, v); x.border = B; x.font = AR(10); x.alignment = WR if k == 3 else CEN
                rr += 1
    for k, w in dict(A=18, B=18, C=13, D=60, E=40, F=12, G=10, H=12, I=8, J=10, K=11, L=14, M=14, N=18, O=13, P=40,
                     Q=11, R=9, S=11, T=7, U=9, V=10, W=12).items():
        ws.column_dimensions[k].width = w
    ws.freeze_panes = "A25"

    # ---- BOM: o que o modelo tem
    linhas = []
    fora = FORA_DO_MODELO.get(mod, [])
    for mp in (mpO, mpI):
        spec["codigos"].setdefault(mp["cod"], dict(pt=mp["pt"], en=mp["en"], peso=None, pn=mp["pn"], origem="Importado"))
        linhas.append(dict(cod=mp["cod"], und=mp["und"], qtd=1, pn=mp["pn"], fab=mp["en"], mock="SIM", peso=None))
    for i in its:
        spec["codigos"].setdefault(i["cod"], dict(pt=i["pt"], en=i["en"], peso=i["peso"], pn=i["pn"], origem=i["origem"]))
        if i["cod"] in fora: continue
        q = QTD_DIF.get((mod, i["cod"], i["und"]), i["qtd"])
        pe = PESO_DIF.get((mod, i["cod"]), i["peso"])
        linhas.append(dict(cod=i["cod"], und=i["und"], qtd=q, pn=i["pn"], fab=i["en"],
                           mock=("SIM" if i["mock"] else "NÃO") if i["origem"] == "Importado" else "", peso=pe))
    spec["modelos"][mod] = linhas

# (as explicações sobre a base ficam no README do repositório)
os.makedirs(OUT_DIR, exist_ok=True)
ci_path = os.path.join(OUT_DIR, "CI FICTICIA - formato agentes.xlsx")
wb.save(ci_path)
json.dump(spec, open(SPEC, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("CI:", ci_path, "| codigos BOM:", len(spec["codigos"]), "| linhas:", {k: len(v) for k, v in spec["modelos"].items()})
