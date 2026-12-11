"""
Automação dos apontamentos de beneficiamento no Risk (sistema acessado por Telnet).

Conecta no servidor do Risk, entra no gerenciador da Extrusão e, para cada OP da
carga, confere OP, peças e peso na tela, informa a cesta e o lote e confirma o
apontamento, sem digitação manual.

Usuário e senha são digitados na hora de rodar (a senha não aparece na tela e não
fica salva). O IP do servidor e a carga ficam em config.py (veja config.example.py).
"""
import pandas as pd
import asyncio
import telnetlib3
import re
import getpass

import config as cfg

print("Macro Risk: Macro de consumo")

HOST = cfg.RISK_HOST  # IP do servidor do Risk
PORT = cfg.RISK_PORT  # porta do Telnet

carga = cfg.CARGA

df_benefi = pd.read_excel(cfg.PLANILHA_ACOMPANHAMENTO, sheet_name=cfg.ABA_CLIENTE, engine='openpyxl', usecols=["Carga","OP", "PEÇAS", "PESO", "NF", "ITEM"], header=1)
df_benefi["LOTE"] = (df_benefi["NF"].fillna(0).astype(int).astype(str) + "-" + (df_benefi["ITEM"].fillna(0) / 10).astype(int).astype(str))
df_benefi = df_benefi[df_benefi["Carga"] == carga].reset_index(drop=True)
df_benefi["PESO"] = df_benefi["PESO"].map(lambda x: f"{x:.3f}")
df_benefi["PESO"] = df_benefi["PESO"].apply(lambda x: str(x).replace(".", ","))

TELNET_BUFFER = 1920

KEY = {
    "F1": "\x1bOP",
    "F2": "\x1bOQ",
    "F3": "\x1bOR",
    "F4": "\x1bOS",
    "F5": "\x1bOT",
    "F6": "\x1b[17~",
    "F7": "\x1b[18~",
    "F8": "\x1b[19~",
    "F9": "\x1b[20~",
    "F10": "\x1b[21~",
    "F11": "\x1b[23~",
    "F12": "\x1b[24~",

    "Insert": "\x1b[2~",
    "Delete": "\x1b[3~",
    "PageUp": "\x1b[5~",
    "PageDown": "\x1b[6~",

    "Up": "\x1b[A",
    "Down": "\x1b[B",
    "Right": "\x1b[C",
    "Left": "\x1b[D",

    "ESC": "\x1b",
    "Enter": "\r\n",  # ou apenas "\r" dependendo do sistema
    "Tab": "\t",

    "Ctrl+c": "\x03"
}
#leitura telnet com timeout
async def read_with_timeout(reader, timeout=5):
    """Lê do buffer Telnet com timeout."""
    try:
        return await asyncio.wait_for(reader.read(TELNET_BUFFER), timeout)
    except asyncio.TimeoutError:
        return False


def limpar_ansi(texto: str) -> str:
    if texto:
        return re.sub(r'\x1b\[[0-9;]*[mHJKABCDsu]', '', texto)
    return texto

async def buscar_texto_na_tela(response, texto_procurado):
    """Verifica se o texto procurado está na resposta da tela Telnet."""

    print(response)
    if response:
        response = limpar_ansi(response)
        if texto_procurado in response:
            return True
        return False

async def enviar_comando(writer, reader, comando, delay=0.1):
    writer.write(comando)
    await asyncio.sleep(delay)
    response = await read_with_timeout(reader)
    print(response)
    return response

async def extrair_item_selecionado_ansi(response, texto):
    """
    Extrai o item que está com destaque ANSI (\x1b[0;7m ... \x1b[0m)
    """
    if response != False:
        print(response)
        match = re.findall(r'\x1b\[0;7m\s*(.*?)\s*\x1b', response)
        if match:
            for item in match:
                if texto == item:
                    return True
    return None

usuario = input("Digite seu usuario: ")
senha = getpass.getpass("Digite sua senha: ")

async def main():
    global usuario
    global senha

    async def logar(writer, reader):
        global usuario, senha

        writer.write(usuario + "\n")
        await asyncio.sleep(0.1)
        writer.write(senha + "\n")
        await asyncio.sleep(0.1)

        while True:
            response = await read_with_timeout(reader)
            print(response)
            response = limpar_ansi(response)
            if "MENU ESPECIALISTA" in response:
                return
            if "possui 2 conexao" in response:
                writer.write(input() + "\n")
                await asyncio.sleep(0.1)
                while True:
                    response2 = await read_with_timeout(reader)
                    if response2  == False:
                        break
                    else:
                        response = response2
                        print(response)
            if "Login incorrect" in response:
                writer.write(input() + "\n")
                await asyncio.sleep(0.1)
                writer.write(getpass.getpass() + "\n")
                await asyncio.sleep(0.1)


    # Conectar ao Telnet
    reader, writer = await telnetlib3.open_connection(host=HOST, port=PORT, shell=None)

    #conecta com o Risk
    await logar(writer, reader)
    await enviar_comando(writer, reader, "++\n")
    response = await enviar_comando(writer, reader, "\n")

    #inicia o programa da Extrusão
    response = await enviar_comando(writer, reader, "b")
    acho = False
    while True:
        while True:
            response2 = await read_with_timeout(reader, timeout=0.1)
            if response2  == False:
                break
            else:
                response = response2
                print(response)
        if await extrair_item_selecionado_ansi(response, "GERE"):
            response = await enviar_comando(writer, reader, KEY["Enter"])
            while True:
                if await extrair_item_selecionado_ansi(response, "Gerenciador"):
                    response = await enviar_comando(writer, reader, KEY["Enter"])
                    acho = True
                    break
                response = await read_with_timeout(reader, timeout=5)
                if response == False:
                    response = await enviar_comando(writer, reader, KEY["Ctrl+c"])
            if acho:
                break
        response = await enviar_comando(writer, reader, KEY["Down"])

    response = await enviar_comando(writer, reader, "b")

    cesta = 0
    for i in range(len(df_benefi)):
        while True:
            response2 = await read_with_timeout(reader, timeout=1)
            if response2  == False:
                break
            else:
                response = response2
                print(response)
        if response != False:
            match = re.findall(r'\x1b\[0;7m\s*(.*?)\s*\x1b', response)
            if match:
                df_filtrado = df_benefi[df_benefi["OP"].astype(str) == match[0]]
                for op, peca, peso, lote in zip(df_filtrado["OP"].astype(str), df_filtrado["PEÇAS"].astype(str), df_filtrado["PESO"].astype(str), df_filtrado["LOTE"].astype(str)):
                    if await extrair_item_selecionado_ansi(response, op):
                        if await extrair_item_selecionado_ansi(response, peca):
                            if await extrair_item_selecionado_ansi(response, peso):
                                cesta = cesta + 1
                                await enviar_comando(writer, reader, KEY["F9"])
                                response = await enviar_comando(writer, reader, KEY["F11"])
                                while True:
                                    if await buscar_texto_na_tela(response, "Informeacesta.:"):
                                        break
                                await enviar_comando(writer, reader, str(cesta))
                                await enviar_comando(writer, reader, KEY["Enter"])
                                while True:
                                    response2 = await read_with_timeout(reader, timeout=1)
                                    if response2  == False:
                                        break
                                    else:
                                        response = response2
                                        print(response)
                                await enviar_comando(writer, reader, KEY["F11"])
                                await enviar_comando(writer, reader, KEY["F6"])
                                while True:
                                    response2 = await read_with_timeout(reader, timeout=1)
                                    if response2  == False:
                                        break
                                    else:
                                        response = response2
                                        print(response)
                                while True:
                                    if await buscar_texto_na_tela(response, "Informeoloteaserpesquisado"):
                                        break
                                await enviar_comando(writer, reader, lote)
                                await enviar_comando(writer, reader, KEY["Enter"])
                                await enviar_comando(writer, reader, KEY["F9"])
                                await enviar_comando(writer, reader, KEY["ESC"])
                                while True:
                                    response2 = await read_with_timeout(reader, timeout=1)
                                    if response2  == False:
                                        break
                                    else:
                                        response = response2
                                        print(response)
                                await enviar_comando(writer, reader, KEY["ESC"])
                                await enviar_comando(writer, reader, "s")
                                while True:
                                    response2 = await read_with_timeout(reader, timeout=1)
                                    if response2  == False:
                                        break
                                    else:
                                        response = response2
                                        print(response)
                                await enviar_comando(writer, reader, KEY["Enter"])
                                while True:
                                    response2 = await read_with_timeout(reader, timeout=1)
                                    if response2  == False:
                                        break
                                    else:
                                        response = response2
                                        print(response)
                                while True:
                                    if await buscar_texto_na_tela(response, "Desejaimprimiroformul"):
                                        break
                                response = await enviar_comando(writer, reader, KEY["Enter"])
                                while True:
                                    response2 = await read_with_timeout(reader, timeout=0.1)
                                    if response2  == False:
                                        break
                                    else:
                                        response = response2
                                        print(response)

    writer.close()
# Executa
asyncio.run(main())

print("Processo finalizado")
