# Configuração da automação de beneficiamento.
#
# Copie este arquivo para "config.py" e preencha com os valores reais da empresa.
# O config.py está no .gitignore, então nenhum dado interno (IPs, caminhos de rede,
# códigos do SAP, nomes de clientes) vai para o repositório.

# ---------------------------------------------------------------- Planilhas
PLANILHA_ACOMPANHAMENTO = r"dados/Acompanhamento de Beneficiamento.xlsx"
ABA_CLIENTE = "Cliente"                  # aba da planilha de acompanhamento
PASTA_ROMANEIO = "Romaneio"
PLANILHA_ROMANEIO = "CLIENTE-001.xlsx"   # romaneio da carga, com a extensão .xlsx
PREFIXO_CARGA = "CLIENTE-"               # prefixo usado no número da carga
CARGA = "CLIENTE-001"                    # carga que o script do Risk vai apontar

# Nomes das colunas com o código do item do cliente
COL_ITEM_CLIENTE_ROMANEIO = "ITEM CLIENTE"
COL_ITEM_CLIENTE_ACOMP = "Item-Cliente"

# ---------------------------------------------------------------- SAP
PASTA_RELATORIOS = r"C:\caminho\para\relatorios"  # onde o SAP salva as exportações
CENTRO = "0000"
DEPOSITO_ORIGEM = "0001"
DEPOSITO_DESTINO = "0002"
DEPOSITO_COMPONENTE_2 = "0003"
LAYOUT_MB52 = "/LAYOUT_ESTOQUE"
TRANSACAO_CARTEIRA = "ZCARTEIRA"         # transação Z que lista a carteira
PLANEJADOR_MRP = "XXX"
GRUPO_ESTRATEGIA = "XX"
LAYOUT_CARTEIRA = "/LAYOUT_CARTEIRA"
MATERIAL_BENEFI = "0000000"              # material usado na transferência e no lote
MATERIAL_POIT = "0000000"
TIPO_ORDEM = "ZP00"
CARACTERISTICA_FATOR = "FATOR CONVERSAO LOTE"
SISTEMA_POIT = "SISTEMA"
DIAS_OP = 29                             # prazo, em dias, das ordens de produção

# Centros de trabalho e chaves de modelo usados no roteiro de cada acabamento
CENTRO_TRABALHO = {
    "ANODIZACAO": "CT_ANODIZACAO",
    "EMBALAGEM": "CT_EMBALAGEM",
    "POLIMENTO": "CT_POLIMENTO",
    "PINTURA": "CT_PINTURA",
}
CHAVE_MODELO = {
    "ANODIZACAO": "CM_ANODIZACAO",
    "EMBALAGEM": "CM_EMBALAGEM",
    "JATEAMENTO": "CM_JATEAMENTO",
}

# ---------------------------------------------------------------- Risk (Telnet)
RISK_HOST = "0.0.0.0"   # IP do servidor do Risk
RISK_PORT = 23
