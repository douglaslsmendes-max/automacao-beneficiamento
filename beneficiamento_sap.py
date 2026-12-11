"""
Automação do beneficiamento no SAP.

Lê o romaneio da carga, atualiza a planilha de acompanhamento e executa no SAP:
consulta de estoque (MB52) e carteira, transferência de estoque (MIGO),
correção do fator de conversão dos lotes (MSC2N), conversão das ordens
planejadas em ordens de produção (CO40) e a POIT.

Os valores específicos da empresa ficam em config.py (veja config.example.py).
"""
import win32com.client
import openpyxl
import datetime
import pandas as pd
from time import sleep
import os
from copy import copy
from openpyxl import load_workbook
from openpyxl.formula.translate import Translator

import config as cfg

DIA_OP = cfg.DIAS_OP  # calculo dias benefi na OP
Planilha = cfg.PLANILHA_ROMANEIO  # nome da planilha romaneio, com a extensão "XLSX"
COL_ITEM_ROMA = cfg.COL_ITEM_CLIENTE_ROMANEIO
COL_ITEM_ACOMP = cfg.COL_ITEM_CLIENTE_ACOMP

#Colunas para conferir (CARGA, OV-ITEM, OBRA, NF, PT, ITEM CLIENTE, QTD, ITEM)

wb = openpyxl.Workbook()
aba = wb.active

usu = os.getlogin()

data = str(datetime.date.today())
ano = data[0:4]
mes = data[5:7]
dia = data[8:]

def append_df_to_ws(ws, df, start_row, colunas):
    for i, row in enumerate(df.values, start=start_row):
        for j, value in enumerate(row, start=1):
            ws.cell(row=i, column=colunas[j-1], value=value)

# Pasta beneficiamento
arquivo = cfg.PLANILHA_ACOMPANHAMENTO
print("Abrindo planilha do Beneficiamento...")
wb = load_workbook(arquivo, data_only=False)  # data_only=False -> preserva fórmulas
print("Planilha aberta com sucesso.")
ws = wb[cfg.ABA_CLIENTE]

print("Extraindo DataFrame do Romaneio...")
# Romaneio
df_roma = pd.read_excel(f"{cfg.PASTA_ROMANEIO}/{Planilha}", sheet_name="ROMANEIO", usecols=["CARGA", "OV-ITEM", "OBRA", "NF", "PT", COL_ITEM_ROMA, "QTD", "ITEM"], header=1)
print("Extraido com sucesso.")


# Le a quantidade de linhas novas a serem adicionadas no beneficiamento
qtd_linhas_novas = df_roma["CARGA"].count() - 1

# Colunas que devem ser limpas após copiar
cols_limpar = list(range(1, 12)) + list(range(13, 16)) + list(range(21, 25)) + [35]

# Descobre última linha atual
last_row = ws.max_row
ultima_linha = ws.max_row

new_row = last_row + 1   # calcula onde a nova linha vai cair

# Copia cada célula da última linha existente (last_row) para a nova linha
for col in range(1, ws.max_column + 1):
    src = ws.cell(row=last_row, column=col)
    dst = ws.cell(row=new_row, column=col)

    # Copiar estilo
    if src.has_style:
        dst.font = copy(src.font)
        dst.fill = copy(src.fill)
        dst.border = copy(src.border)
        dst.alignment = copy(src.alignment)
        dst.number_format = src.number_format
        dst.protection = copy(src.protection)

    val = src.value
    if isinstance(val, str) and val.startswith("="):
        # Se for fórmula, traduz para a nova linha
        dst.value = Translator(val, origin=src.coordinate).translate_formula(dst.coordinate)
    else:
        dst.value = val

# Limpa os campos específicos da nova linha
for c in cols_limpar:
    ws.cell(row=new_row, column=c).value = None

last_row = last_row + 1  # atualiza a última linha

new_row = last_row + 1   # calcula onde a nova linha vai cair

for i in range(qtd_linhas_novas):
    new_row = last_row + 1 + i   # calcula onde a nova linha vai cair

    # Copia cada célula da última linha existente (last_row) para a nova linha
    for col in range(1, ws.max_column + 1):
        src = ws.cell(row=last_row, column=col)
        dst = ws.cell(row=new_row, column=col)

        # Copiar estilo
        if src.has_style:
            dst.font = copy(src.font)
            dst.fill = copy(src.fill)
            dst.border = copy(src.border)
            dst.alignment = copy(src.alignment)
            dst.number_format = src.number_format
            dst.protection = copy(src.protection)

        val = src.value
        if isinstance(val, str) and val.startswith("="):
            # Se for fórmula, traduz para a nova linha
            dst.value = Translator(val, origin=src.coordinate).translate_formula(dst.coordinate)
        else:
            dst.value = val

df_roma["OV"] = df_roma["OV-ITEM"].str.split('-', expand=True)[0]
df_roma["CARGA"] = cfg.PREFIXO_CARGA + df_roma["CARGA"].astype(str)
append_df_to_ws(ws, df_roma, ultima_linha + 1, colunas=[3, 1, 15, 2, 11, 4, 13, 10, 9])
df_roma["LOTE"] = (df_roma["NF"].fillna(0).astype(int).astype(str) + "-" + (df_roma["ITEM"].fillna(0) / 10).astype(int).astype(str))

df_roma["LOTE"].to_clipboard(index=False, header=False)

try:
    SapGuiAuto = win32com.client.GetObject("SAPGUI")
    application = SapGuiAuto.GetScriptingEngine
    connection = application.Children(0)
    session = connection.Children(0)
    print("SAP conectado")
except:
    print("Algo deu errado, verifique se o seu SAP esta Logado")
    exit()

session.findById("wnd[0]").maximize()
session.findById("wnd[0]/tbar[0]/okcd").text = "/nmb52"
session.findById("wnd[0]").sendVKey(0)
session.findById("wnd[0]/usr/ctxtWERKS-LOW").text = cfg.CENTRO
session.findById("wnd[0]/usr/ctxtLGORT-LOW").text = cfg.DEPOSITO_ORIGEM
session.findById("wnd[0]/usr/btn%_CHARG_%_APP_%-VALU_PUSH").press()
session.findById("wnd[1]/tbar[0]/btn[24]").press()
session.findById("wnd[1]/tbar[0]/btn[8]").press()
session.findById("wnd[0]/usr/ctxtP_VARI").text = cfg.LAYOUT_MB52
session.findById("wnd[0]/tbar[1]/btn[8]").press()
session.findById("wnd[0]/mbar/menu[0]/menu[1]/menu[1]").select()
session.findById("wnd[1]/usr/subSUB_CONFIGURATION:SAPLSALV_GUI_CUL_EXPORT_AS:0512/txtGS_EXPORT-FILE_NAME").text = "MB52_Benefi" + dia + mes + ano
session.findById("wnd[1]/tbar[0]/btn[20]").press()
session.findById("wnd[1]/usr/ctxtDY_PATH").text = cfg.PASTA_RELATORIOS
session.findById("wnd[1]/tbar[0]/btn[0]").press()

session.findById("wnd[0]/tbar[0]/okcd").text = "/n" + cfg.TRANSACAO_CARTEIRA
session.findById("wnd[0]").sendVKey(0)
session.findById("wnd[0]/usr/ctxtS_WERKS-LOW").text = cfg.CENTRO
session.findById("wnd[0]/usr/ctxtS_DISPO-LOW").text = cfg.PLANEJADOR_MRP
session.findById("wnd[0]/usr/ctxtS_STRGR-LOW").text = cfg.GRUPO_ESTRATEGIA
session.findById("wnd[0]/usr/ctxtP_VARIAN").text = cfg.LAYOUT_CARTEIRA
session.findById("wnd[0]/tbar[1]/btn[8]").press()

for i in range(5):
    try:
        df_MB52 = pd.read_excel(f"relatorios\\MB52_Benefi" + dia + mes + ano + ".xlsx", usecols=["Lote", "Utilização livre"])
        print("Arquivo MB52 carregado")
        break
    except FileNotFoundError:
        sleep(1)

for i, valor in enumerate(df_roma["LOTE"]):
    df_filtrado = df_MB52[df_MB52["Lote"] == valor]
    df_filtrado = df_filtrado.drop(columns=["Lote"])
    append_df_to_ws(ws, df_filtrado, ultima_linha + i + 1, colunas=[14])

session.findById("wnd[0]/mbar/menu[0]/menu[3]/menu[1]").select()
session.findById("wnd[1]/usr/subSUB_CONFIGURATION:SAPLSALV_GUI_CUL_EXPORT_AS:0512/txtGS_EXPORT-FILE_NAME").text = "CARTEIRA_Benefi" + dia + mes + ano
session.findById("wnd[1]/tbar[0]/btn[20]").press()
session.findById("wnd[1]/usr/ctxtDY_PATH").text = cfg.PASTA_RELATORIOS
session.findById("wnd[1]/tbar[0]/btn[0]").press()

for i in range(5):
    try:
        df_CARTEIRA = pd.read_excel(f"relatorios\\CARTEIRA_Benefi" + dia + mes + ano + ".xlsx", usecols=["Ord. Venda", "Item", "Material", "Número", "ACABAMENTO EXTRUDADO", "COR", "COMPRIMENTO PERFIL", "CAMADA"])
        print("Arquivo CARTEIRA carregado")
        break
    except FileNotFoundError:
        sleep(1)

df_CARTEIRA["OV-ITEM"] = df_CARTEIRA["Ord. Venda"].astype(str) + "-" + df_CARTEIRA["Item"].astype(str)
df_CARTEIRA = df_CARTEIRA.drop(["Ord. Venda", "Item"], axis=1)

for i, valor in enumerate(df_roma["OV-ITEM"]):
    df_filtrado = df_CARTEIRA[df_CARTEIRA["OV-ITEM"] == valor]
    df_filtrado = df_filtrado.drop(columns=["OV-ITEM"])
    append_df_to_ws(ws, df_filtrado, ultima_linha + i + 1, colunas=[21, 22, 5, 6, 7, 8])

wb.save(arquivo)
print("Planilha salva com sucesso.")
print("Iniciando transferencia de estoque no SAP...")

#------------------------------------------------Roda a tranferencia de estoque------------------------------------------------#

session.findById("wnd[0]").maximize()
session.findById("wnd[0]/tbar[0]/okcd").Text = "/nmigo"
session.findById("wnd[0]").sendVKey(0)
session.findById("wnd[0]/shellcont/shell/shellcont[1]/shell[1]").topNode = "          1"

# Tenta definir ação e referência
try:
    session.findById("wnd[0]/usr/ssubSUB_MAIN_CARRIER:SAPLMIGO:0003/subSUB_FIRSTLINE:SAPLMIGO:0011/cmbGODYNPRO-ACTION").Key = "A08"
    session.findById("wnd[0]/usr/ssubSUB_MAIN_CARRIER:SAPLMIGO:0007/subSUB_FIRSTLINE:SAPLMIGO:0011/cmbGODYNPRO-REFDOC").Key = "R10"
except:
    pass

i = ultima_linha + 1
while True:
    cell_U = ws[f"U{i}"].value
    if cell_U is None:
        break

    Material = ws[f"U{i}"].value
    Peso = ws[f"N{i}"].value
    Lote = df_roma.at[i - ultima_linha - 1, "LOTE"]

    # Preenchimento no SAP
    session.findById("wnd[0]/usr/ssubSUB_MAIN_CARRIER:SAPLMIGO:0007/subSUB_FIRSTLINE:SAPLMIGO:0011/ctxtGODEFAULT_TV-BWART").Text = "311"
    session.findById("wnd[0]").sendVKey(0)
    session.findById("wnd[1]/tbar[0]/btn[0]").press()

    session.findById("wnd[0]/usr/ssubSUB_MAIN_CARRIER:SAPLMIGO:0007/"
                        "subSUB_ITEMDETAIL:SAPLMIGO:0303/subSUB_DETAIL:SAPLMIGO:0305/"
                        "tabsTS_GOITEM/tabpOK_GOITEM_TRANS/"
                        "ssubSUB_TS_GOITEM_TRANS:SAPLMIGO:0390/ctxtGODYNPRO-MAKTX").Text = cfg.MATERIAL_BENEFI
    session.findById("wnd[0]").sendVKey(0)

    session.findById("wnd[0]/usr/ssubSUB_MAIN_CARRIER:SAPLMIGO:0007/"
                        "subSUB_ITEMDETAIL:SAPLMIGO:0303/subSUB_DETAIL:SAPLMIGO:0305/"
                        "tabsTS_GOITEM/tabpOK_GOITEM_TRANS/"
                        "ssubSUB_TS_GOITEM_TRANS:SAPLMIGO:0390/ctxtGODYNPRO-NAME1").Text = cfg.CENTRO
    session.findById("wnd[0]").sendVKey(0)

    session.findById("wnd[0]/usr/ssubSUB_MAIN_CARRIER:SAPLMIGO:0007/"
                        "subSUB_ITEMDETAIL:SAPLMIGO:0303/subSUB_DETAIL:SAPLMIGO:0305/"
                        "tabsTS_GOITEM/tabpOK_GOITEM_TRANS/"
                        "ssubSUB_TS_GOITEM_TRANS:SAPLMIGO:0390/ctxtGODYNPRO-LGOBE").Text = cfg.DEPOSITO_ORIGEM
    session.findById("wnd[0]").sendVKey(0)

    session.findById("wnd[0]/usr/ssubSUB_MAIN_CARRIER:SAPLMIGO:0007/"
                        "subSUB_ITEMDETAIL:SAPLMIGO:0303/subSUB_DETAIL:SAPLMIGO:0305/"
                        "tabsTS_GOITEM/tabpOK_GOITEM_TRANS/"
                        "ssubSUB_TS_GOITEM_TRANS:SAPLMIGO:0390/ctxtGOITEM-UMLGOBE").Text = cfg.DEPOSITO_DESTINO
    session.findById("wnd[0]").sendVKey(0)

    session.findById("wnd[0]/usr/ssubSUB_MAIN_CARRIER:SAPLMIGO:0007/"
                        "subSUB_ITEMDETAIL:SAPLMIGO:0303/subSUB_DETAIL:SAPLMIGO:0305/"
                        "tabsTS_GOITEM/tabpOK_GOITEM_TRANS/"
                        "ssubSUB_TS_GOITEM_TRANS:SAPLMIGO:0390/ctxtGODYNPRO-CHARG").Text = Lote
    session.findById("wnd[0]/usr/ssubSUB_MAIN_CARRIER:SAPLMIGO:0007/"
                        "subSUB_ITEMDETAIL:SAPLMIGO:0303/subSUB_DETAIL:SAPLMIGO:0305/"
                        "tabsTS_GOITEM/tabpOK_GOITEM_TRANS/"
                        "ssubSUB_TS_GOITEM_TRANS:SAPLMIGO:0390/ctxtGODYNPRO-UMCHA").text = Lote
    session.findById("wnd[0]").sendVKey(0)

    session.findById("wnd[0]/usr/ssubSUB_MAIN_CARRIER:SAPLMIGO:0007/"
                        "subSUB_ITEMDETAIL:SAPLMIGO:0303/subSUB_DETAIL:SAPLMIGO:0305/"
                        "tabsTS_GOITEM/tabpOK_GOITEM_TRANS/ssubSUB_TS_GOITEM_TRANS:SAPLMIGO:0390/"
                        "txtGODYNPRO-ERFMG").text = Peso
    session.findById("wnd[0]").sendVKey(0)

    session.findById("wnd[0]/usr/ssubSUB_MAIN_CARRIER:SAPLMIGO:0007/"
    "subSUB_ITEMDETAIL:SAPLMIGO:0303/subSUB_DETAIL:SAPLMIGO:0305/"
    "tabsTS_GOITEM/tabpOK_GOITEM_TRANS/ssubSUB_TS_GOITEM_TRANS:SAPLMIGO:0390/"
    "txtGODYNPRO-ERFME").text = "KG"
    session.findById("wnd[0]").sendVKey(0)
    session.findById("wnd[0]/tbar[1]/btn[7]").press()

    # Pressiona pop-ups, se existirem
    try:
        session.findById("wnd[1]/tbar[0]/btn[0]").press()
    except:
        pass

    session.findById("wnd[0]/tbar[1]/btn[23]").press()

    i += 1
print("Transferencia de estoque concluida")
print("Iniciando correção do fator de conversão no SAP...")
#------------------------------------------------Inserir fator de correção------------------------------------------------#

df_benefi = pd.read_excel(cfg.PLANILHA_ACOMPANHAMENTO, sheet_name=cfg.ABA_CLIENTE, engine='openpyxl', usecols=["Carga", "LOTE", "PEÇAS", "PESO", "ACABAMENTO", COL_ITEM_ACOMP, "ORDEM PLAN", "MATERIAL PA"], header=1)
df_benefi["PEÇAS"] = pd.to_numeric(df_benefi["PEÇAS"], errors="coerce")
df_benefi["PESO"]  = pd.to_numeric(df_benefi["PESO"], errors="coerce")
df_benefi["FATOR SAP CORRIGIDO"] = (df_benefi["PESO"] / df_benefi["PEÇAS"]).apply(
    lambda x: f"{str(x).split('.')[0]}.{str(x).split('.')[1][:3]:<03}" if '.' in str(x) else f"{x}.000"
)
df_benefi["FATOR SAP CORRIGIDO"] = df_benefi["FATOR SAP CORRIGIDO"].apply(lambda x: str(x).replace(".", ","))
df_benefi = df_benefi.iloc[ultima_linha-2:].reset_index(drop=True)

X = 0  # linha inicial (mesma do VBA)

while (X) < len(df_roma):  # enquanto X for menor ou igual a ultima linha com dados
    # Acessa transação
    session.findById("wnd[0]/tbar[0]/okcd").Text = "/NMSC2N"
    session.findById("wnd[0]").sendVKey(0)

    # Preenche Material, Lote, Planta
    session.findById("wnd[0]/usr/subSUBSCR_BATCH_MASTER:SAPLCHRG:1111/"
                        "subSUBSCR_HEADER:SAPLCHRG:1501/ctxtDFBATCH-MATNR").Text = cfg.MATERIAL_BENEFI
    session.findById("wnd[0]/usr/subSUBSCR_BATCH_MASTER:SAPLCHRG:1111/"
                        "subSUBSCR_HEADER:SAPLCHRG:1501/ctxtDFBATCH-CHARG").Text = df_roma.at[X, "LOTE"]
    session.findById("wnd[0]/usr/subSUBSCR_BATCH_MASTER:SAPLCHRG:1111/"
                        "subSUBSCR_HEADER:SAPLCHRG:1501/ctxtDFBATCH-WERKS").Text = cfg.CENTRO
    session.findById("wnd[0]/usr/subSUBSCR_BATCH_MASTER:SAPLCHRG:1111/"
                        "subSUBSCR_HEADER:SAPLCHRG:1501/ctxtDFBATCH-LGORT").Text = ""
    session.findById("wnd[0]").sendVKey(0)

    # Abre aba de classificação
    session.findById("wnd[0]/usr/subSUBSCR_BATCH_MASTER:SAPLCHRG:1111/"
                         "subSUBSCR_TABSTRIP:SAPLCHRG:2000/tabsTS_BODY/tabpCLAS").Select()

    try:
        session.findById("wnd[0]/usr/subSUBSCR_BATCH_MASTER:SAPLCHRG:1111/"
                            "subSUBSCR_TABSTRIP:SAPLCHRG:2000/tabsTS_BODY/tabpCLAS/"
                            "ssubSUBSCR_BODY:SAPLCHRG:2300/btnCLASS_CREATE").press()
    except:
        pass

    # Procura a característica do fator de conversão do lote
    texto = session.findById("wnd[0]/usr/subSUBSCR_BATCH_MASTER:SAPLCHRG:1111/"
                                "subSUBSCR_TABSTRIP:SAPLCHRG:2000/tabsTS_BODY/tabpCLAS/"
                                "ssubSUBSCR_BODY:SAPLCHRG:2300/ssubSUBSCR_CLASS:SAPLCTMS:5000/"
                                "tabsTABSTRIP_CHAR/tabpTAB1/ssubTABSTRIP_CHAR_GR:SAPLCTMS:5100/"
                                "tblSAPLCTMSCHARS_S/ctxtRCTMS-MNAME[0,0]").Text

    rolagem = 1
    while texto != cfg.CARACTERISTICA_FATOR:
        tbl = session.findById("wnd[0]/usr/subSUBSCR_BATCH_MASTER:SAPLCHRG:1111/"
                                "subSUBSCR_TABSTRIP:SAPLCHRG:2000/tabsTS_BODY/tabpCLAS/"
                                "ssubSUBSCR_BODY:SAPLCHRG:2300/ssubSUBSCR_CLASS:SAPLCTMS:5000/"
                                "tabsTABSTRIP_CHAR/tabpTAB1/ssubTABSTRIP_CHAR_GR:SAPLCTMS:5100/"
                                "tblSAPLCTMSCHARS_S")
        tbl.verticalScrollbar.Position = rolagem
        rolagem += 1

        texto = session.findById("wnd[0]/usr/subSUBSCR_BATCH_MASTER:SAPLCHRG:1111/"
                                    "subSUBSCR_TABSTRIP:SAPLCHRG:2000/tabsTS_BODY/tabpCLAS/"
                                    "ssubSUBSCR_BODY:SAPLCHRG:2300/ssubSUBSCR_CLASS:SAPLCTMS:5000/"
                                    "tabsTABSTRIP_CHAR/tabpTAB1/ssubTABSTRIP_CHAR_GR:SAPLCTMS:5100/"
                                    "tblSAPLCTMSCHARS_S/ctxtRCTMS-MNAME[0,0]").Text

    # Atualiza valor com o fator corrigido calculado na planilha
    valor = df_benefi.at[X, "FATOR SAP CORRIGIDO"]
    session.findById("wnd[0]/usr/subSUBSCR_BATCH_MASTER:SAPLCHRG:1111/"
                        "subSUBSCR_TABSTRIP:SAPLCHRG:2000/tabsTS_BODY/tabpCLAS/"
                        "ssubSUBSCR_BODY:SAPLCHRG:2300/ssubSUBSCR_CLASS:SAPLCTMS:5000/"
                        "tabsTABSTRIP_CHAR/tabpTAB1/ssubTABSTRIP_CHAR_GR:SAPLCTMS:5100/"
                        "tblSAPLCTMSCHARS_S/ctxtRCTMS-MWERT[1,0]").Text = valor

    session.findById("wnd[0]").sendVKey(0)
    session.findById("wnd[0]").sendVKey(0)

    # Salva
    session.findById("wnd[0]/tbar[0]/btn[11]").press()
    try:
        session.findById("wnd[1]/usr/btnPBUTTON01").press()
    except:
        pass

    X += 1

print("Fator de conversão corrigido com sucesso.")
print("Iniciando geração de OP no SAP...")
#------------------------------------------------Gerar OP------------------------------------------------#

df_benefi["ORDEM PLAN"] = df_benefi["ORDEM PLAN"].fillna(0).astype(int).astype(str)

df_benefi["PESO"] = df_benefi["PESO"].apply(lambda x: str(x).replace(".", ","))

# ---- Datas OP ----
dt_fim = (datetime.datetime.now() + datetime.timedelta(DIA_OP)).strftime("%d.%m.%Y")

df_benefi["OBSERVAÇÃO"] = (df_benefi["Carga"].astype(str) + "-" + df_benefi[COL_ITEM_ACOMP].astype(str) + "-" + df_benefi["ACABAMENTO"].astype(str))

linha_ini = ultima_linha + 1

CT = cfg.CENTRO_TRABALHO
CM = cfg.CHAVE_MODELO

# ---- Loop sobre o DataFrame ----
for idx, row in df_benefi.iterrows():

    nr_ordem = str(row["ORDEM PLAN"])
    nr_peso = row["PESO"]
    str_observacao = str(row["OBSERVAÇÃO"])
    str_acab = str(row["ACABAMENTO"])[:3]   # pega só 3 letras
    # ---- SAP Navegação ----
    session.findById("wnd[0]").maximize()
    session.findById("wnd[0]/tbar[0]/okcd").Text = "/nco40"
    session.findById("wnd[0]").sendVKey(0)

    session.findById("wnd[0]/usr/ctxtAFPOD-PLNUM").Text = nr_ordem
    session.findById("wnd[0]/usr/ctxtAUFPAR-PP_AUFART").Text = cfg.TIPO_ORDEM
    session.findById("wnd[0]").sendVKey(0)

    try:
        session.findById("wnd[0]/usr/tabsTABSTRIP_0115/tabpKOZE/ssubSUBSCR_0115:SAPLCOKO1:0120/txtCAUFVD-GAMNG").Text = str(nr_peso)
    except:
        str_op = session.findById("wnd[0]/sbar").Text
        if "não existe" in str_op:
            print(f"A ordem {nr_ordem} não existe. Pulando para a próxima...")
            linha_ini += 1
            continue

    session.findById("wnd[0]/usr/tabsTABSTRIP_0115/tabpKOZE/ssubSUBSCR_0115:SAPLCOKO1:0120/ctxtCAUFVD-GLTRP").Text = dt_fim
    session.findById("wnd[0]/usr/tabsTABSTRIP_0115/tabpKOZE/ssubSUBSCR_0115:SAPLCOKO1:0120/ctxtCAUFVD-GSTRP").Text = dt_fim
    session.findById("wnd[0]/usr/tabsTABSTRIP_0115/tabpKOZE/ssubSUBSCR_0115:SAPLCOKO1:0120/cmbCAUFVD-TERKZ").key = "3"
    session.findById("wnd[0]/tbar[1]/btn[32]").press()
    session.findById("wnd[0]").sendVKey(0)

    session.findById("wnd[0]/tbar[1]/btn[5]").press()

    # ---- Ajuste do roteiro por acabamento ----
    if str_acab == "ANO":  # anodizado
        session.findById("wnd[0]/usr/tblSAPLCOVGTCTRL_0100/ctxtAFVGD-ARBPL[4,0]").Text = CT["ANODIZACAO"]
        session.findById("wnd[0]/usr/tblSAPLCOVGTCTRL_0100/ctxtAFVGD-ARBPL[4,1]").Text = CT["EMBALAGEM"]
        session.findById("wnd[0]/usr/tblSAPLCOVGTCTRL_0100/ctxtAFVGD-KTSCH[7,0]").Text = CM["ANODIZACAO"]
        session.findById("wnd[0]/usr/tblSAPLCOVGTCTRL_0100/ctxtAFVGD-KTSCH[7,1]").Text = CM["EMBALAGEM"]
        session.findById("wnd[0]/usr/tblSAPLCOVGTCTRL_0100/txtAFVGD-LTXA1[8,0]").Text = "ANODIZACAO"
        session.findById("wnd[0]/usr/tblSAPLCOVGTCTRL_0100/txtAFVGD-LTXA1[8,1]").Text = "EMBALAGEM"
        session.findById("wnd[0]/usr/tblSAPLCOVGTCTRL_0100").getAbsoluteRow(2).Selected = True
        session.findById("wnd[0]/usr/subBUTTONS:SAPLCOVG:0050/btnDELETE").press()
        session.findById("wnd[0]").sendVKey(0)
        session.findById("wnd[0]").sendVKey(0)
        session.findById("wnd[0]").sendVKey(0)
        session.findById("wnd[0]").sendVKey(0)
        session.findById("wnd[0]").sendVKey(0)
        session.findById("wnd[0]").sendVKey(0)
        try:
            session.findById("wnd[1]/usr/btnSPOP-OPTION1").press()
            session.findById("wnd[1]/usr/btnSPOP-OPTION1").press()
            session.findById("wnd[1]/usr/btnSPOP-VAROPTION1").press()
        except:
            pass
    elif str_acab == "POL":  # polido
        session.findById("wnd[0]/usr/tblSAPLCOVGTCTRL_0100/ctxtAFVGD-ARBPL[4,0]").Text = CT["POLIMENTO"]
        session.findById("wnd[0]/usr/tblSAPLCOVGTCTRL_0100/ctxtAFVGD-ARBPL[4,1]").Text = CT["ANODIZACAO"]
        session.findById("wnd[0]/usr/tblSAPLCOVGTCTRL_0100/ctxtAFVGD-ARBPL[4,2]").Text = CT["EMBALAGEM"]
        session.findById("wnd[0]/usr/tblSAPLCOVGTCTRL_0100/ctxtAFVGD-KTSCH[7,0]").Text = CM["JATEAMENTO"]
        session.findById("wnd[0]/usr/tblSAPLCOVGTCTRL_0100/ctxtAFVGD-KTSCH[7,1]").Text = CM["ANODIZACAO"]
        session.findById("wnd[0]/usr/tblSAPLCOVGTCTRL_0100/ctxtAFVGD-KTSCH[7,2]").Text = CM["EMBALAGEM"]
        session.findById("wnd[0]/usr/tblSAPLCOVGTCTRL_0100/txtAFVGD-LTXA1[8,0]").Text = "JATEAMENTO"
        session.findById("wnd[0]/usr/tblSAPLCOVGTCTRL_0100/txtAFVGD-LTXA1[8,1]").Text = "ANODIZACAO"
        session.findById("wnd[0]/usr/tblSAPLCOVGTCTRL_0100/txtAFVGD-LTXA1[8,2]").Text = "EMBALAGEM"
        session.findById("wnd[0]/usr/tblSAPLCOVGTCTRL_0100").getAbsoluteRow(3).Selected = True
        session.findById("wnd[0]/usr/subBUTTONS:SAPLCOVG:0050/btnDELETE").press()
        session.findById("wnd[0]").sendVKey(0)
        session.findById("wnd[0]").sendVKey(0)
        session.findById("wnd[0]").sendVKey(0)
        session.findById("wnd[0]").sendVKey(0)
        session.findById("wnd[0]").sendVKey(0)
        session.findById("wnd[0]").sendVKey(0)
    elif str_acab == "PIN":  # pintado
        session.findById("wnd[0]/usr/tblSAPLCOVGTCTRL_0100/ctxtAFVGD-ARBPL[4,0]").Text = CT["PINTURA"]
        session.findById("wnd[0]/usr/tblSAPLCOVGTCTRL_0100/ctxtAFVGD-ARBPL[4,1]").Text = CT["EMBALAGEM"]
        session.findById("wnd[0]/usr/tblSAPLCOVGTCTRL_0100/ctxtAFVGD-KTSCH[7,0]").Text = CM["ANODIZACAO"]
        session.findById("wnd[0]/usr/tblSAPLCOVGTCTRL_0100/ctxtAFVGD-KTSCH[7,1]").Text = CM["EMBALAGEM"]
        session.findById("wnd[0]/usr/tblSAPLCOVGTCTRL_0100/txtAFVGD-LTXA1[8,0]").Text = "PINTURA"
        session.findById("wnd[0]/usr/tblSAPLCOVGTCTRL_0100/txtAFVGD-LTXA1[8,1]").Text = "EMBALAGEM"
        session.findById("wnd[0]/usr/tblSAPLCOVGTCTRL_0100").getAbsoluteRow(2).Selected = True
        session.findById("wnd[0]/usr/tblSAPLCOVGTCTRL_0100").getAbsoluteRow(3).Selected = True
        session.findById("wnd[0]/usr/tblSAPLCOVGTCTRL_0100").getAbsoluteRow(4).Selected = True
        session.findById("wnd[0]/usr/tblSAPLCOVGTCTRL_0100").getAbsoluteRow(5).Selected = True
        session.findById("wnd[0]/usr/subBUTTONS:SAPLCOVG:0050/btnDELETE").press()
        session.findById("wnd[0]").sendVKey(0)
        session.findById("wnd[0]").sendVKey(0)
        session.findById("wnd[0]").sendVKey(0)
        session.findById("wnd[0]").sendVKey(0)
        session.findById("wnd[0]").sendVKey(0)
        session.findById("wnd[0]").sendVKey(0)
        try:
            session.findById("wnd[1]/usr/btnSPOP-OPTION1").press()
            session.findById("wnd[1]/usr/btnSPOP-OPTION1").press()
            session.findById("wnd[1]/usr/btnSPOP-VAROPTION1").press()
        except:
            pass
    elif str_acab == "NAT":  # natural
        session.findById("wnd[0]/usr/tblSAPLCOVGTCTRL_0100/ctxtAFVGD-ARBPL[4,0]").Text = CT["EMBALAGEM"]
        session.findById("wnd[0]/usr/tblSAPLCOVGTCTRL_0100/ctxtAFVGD-KTSCH[7,0]").Text = CM["EMBALAGEM"]
        session.findById("wnd[0]/usr/tblSAPLCOVGTCTRL_0100/txtAFVGD-LTXA1[8,0]").Text = "EMBALAGEM"
        session.findById("wnd[0]/usr/tblSAPLCOVGTCTRL_0100").getAbsoluteRow(1).Selected = True
        session.findById("wnd[0]/usr/tblSAPLCOVGTCTRL_0100").getAbsoluteRow(2).Selected = True
        session.findById("wnd[0]/usr/tblSAPLCOVGTCTRL_0100").getAbsoluteRow(3).Selected = True
        session.findById("wnd[0]/usr/tblSAPLCOVGTCTRL_0100").getAbsoluteRow(4).Selected = True
        session.findById("wnd[0]/usr/tblSAPLCOVGTCTRL_0100").getAbsoluteRow(5).Selected = True
        session.findById("wnd[0]/usr/subBUTTONS:SAPLCOVG:0050/btnDELETE").press()
        session.findById("wnd[0]").sendVKey(0)
        session.findById("wnd[0]").sendVKey(0)
        session.findById("wnd[0]").sendVKey(0)
        session.findById("wnd[0]").sendVKey(0)
        session.findById("wnd[0]").sendVKey(0)
        try:
            session.findById("wnd[1]/usr/btnSPOP-OPTION1").press()
            session.findById("wnd[1]/usr/btnSPOP-OPTION1").press()
            session.findById("wnd[1]/usr/btnSPOP-VAROPTION1").press()
        except:
            pass

    # ---- Estoque e observação ----
    session.findById("wnd[0]/tbar[1]/btn[6]").press()
    session.findById("wnd[0]/usr/tblSAPLCOMKTCTRL_0120/ctxtRESBD-LGORT[9,0]").Text = cfg.DEPOSITO_DESTINO
    session.findById("wnd[0]/usr/tblSAPLCOMKTCTRL_0120/ctxtRESBD-LGORT[9,1]").Text = cfg.DEPOSITO_COMPONENTE_2
    session.findById("wnd[0]").sendVKey(0)

    session.findById("wnd[0]/usr/tblSAPLCOMKTCTRL_0120/ctxtRESBD-SOBKZ_D[16,0]").Text = ""
    session.findById("wnd[0]").sendVKey(0)

    session.findById("wnd[0]/tbar[1]/btn[20]").press()
    session.findById("wnd[0]/usr/tblSAPLCOVGTCTRL_0200/txtAFFLD-LTXA1[4,0]").Text = str_observacao
    session.findById("wnd[0]").sendVKey(0)

    session.findById("wnd[0]/tbar[1]/btn[25]").press()
    session.findById("wnd[0]/tbar[0]/btn[11]").press()
    try:
        session.findById("wnd[1]/usr/btnSPOP-OPTION1").press()
    except:
        pass
    try:
        session.findById("wnd[1]/usr/btnSPOP-OPTION1").press()
    except:
        pass

    str_op = session.findById("wnd[0]/sbar").Text[-8:]
    print(str_op)

    # Grava o número da OP criada na planilha
    ws[f"W{linha_ini}"] = str_op
    wb.save(arquivo)
    linha_ini += 1

print("OPs criadas com sucesso")
print("Salvando planilha...")
wb.save(arquivo)
print("Planilha salva com sucesso.")
print("Rodando POIT...")

#------------------------------------------------POIT------------------------------------------------#
session.findById("wnd[0]/tbar[0]/okcd").text = "/npoit"
session.findById("wnd[0]").sendVKey (0)
session.findById("wnd[0]/usr/radPRO_LO").select()
session.findById("wnd[0]/usr/ctxtOPT_SYS").text = cfg.SISTEMA_POIT
session.findById("wnd[0]/usr/ctxtWERKS_GL-LOW").text = cfg.CENTRO
session.findById("wnd[0]/usr/ctxtWERKS_PR-LOW").text = cfg.CENTRO
session.findById("wnd[0]/usr/ctxtMATNR_PR-LOW").text = cfg.MATERIAL_POIT
session.findById("wnd[0]/usr/btn%_MATNR_PR_%_APP_%-VALU_PUSH").press()
df_benefi["MATERIAL PA"].to_clipboard(index=False, header=False)
session.findById("wnd[1]/tbar[0]/btn[24]").press()
session.findById("wnd[1]/tbar[0]/btn[8]").press()
session.findById("wnd[0]/tbar[1]/btn[8]").press()
session.findById("wnd[1]/tbar[0]/btn[0]").press()

print("POIT executada com sucesso")
print("Inicie o processo no RISK")
print("Feita pelo Estag. Douglas Lopes dia 15/07/2025")
exit()
