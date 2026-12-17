import os
import glob
import threading
import re
import io
import xml.etree.ElementTree as ET
import telebot
from telebot import types
from flask import Flask
from openpyxl import load_workbook, Workbook
from datetime import datetime, date

TOKEN = os.getenv("BOT_TOKEN") or os.getenv("TOKEN")
bot = telebot.TeleBot(TOKEN)
app = Flask(__name__)
ARQUIVO = "programacao.xlsx"

@app.route('/')
def home():
    return "Bot online!"

def entender_data(texto):
    texto = str(texto).strip()
    for formato in ("%d/%m/%y", "%d/%m/%Y", "%d-%m-%y", "%d-%m-%Y", "%Y/%m/%d", "%Y-%m-%d"):
        try:
            return datetime.strptime(texto, formato).date()
        except:
            pass
    return None

def limpar_numero(v):
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v)

def menu_principal(chat_id, texto="👋 Olá!\n🔴 <b>BEM VINDO AO BOT\nDA EXPANSÃO NOROESTE</b>\nEscolha uma opção:"):
    botao = types.InlineKeyboardMarkup()
    botao.row(types.InlineKeyboardButton("📋 Programação de Hoje", callback_data="hoje"))
    botao.row(types.InlineKeyboardButton("🔍 Buscar Nota", callback_data="buscar_nota"))
    botao.row(types.InlineKeyboardButton("🏙️ Por Município", callback_data="por_municipio"))
    bot.send_message(chat_id, texto, reply_markup=botao, parse_mode="HTML")

def ler_programacao():
    wb = load_workbook(ARQUIVO, data_only=True)
    ws = wb.active
    cabecalho = [str(c.value).strip() if c.value is not None else "" for c in next(ws.iter_rows(min_row=1, max_row=1))]
    idx = {nome: i for i, nome in enumerate(cabecalho) if nome}
    linhas = []
    for linha in ws.iter_rows(min_row=2, values_only=True):
        def pega(nome):
            i = idx.get(nome)
            if i is None or i >= len(linha):
                return ""
            v = linha[i]
            if v is None:
                return ""
            if nome == "apptnumber":
                return limpar_numero(v)
            return str(v).strip()
        equipe = ""
        for n in ["Equipe", "EQUIPE", "equipe", "EQ_Equipe"]:
            if pega(n):
                equipe = pega(n)
                break
        municipio = ""
        for n in ["Municipio", "MUNICIPIO", "Município", "EQ_Municipio", "Cidade"]:
            if pega(n):
                municipio = pega(n)
                break
        inicio = fim = None
        if len(linha) > 10 and linha[10]:
            inicio = linha[10].date() if isinstance(linha[10], datetime) else entender_data(linha[10])
        if len(linha) > 11 and linha[11]:
            fim = linha[11].date() if isinstance(linha[11], datetime) else entender_data(linha[11])
        linhas.append({"id": pega("external_id"), "nota": pega("apptnumber"), "pep": pega("EQ_GI_obr_pep"), "obs": pega("EQ_ObservacaoCriacao"), "equipe": equipe, "municipio": municipio, "inicio": inicio, "fim": fim if fim else inicio})
    return linhas

def buscar_dados_programacao(numero):
    for d in ler_programacao():
        if d["nota"] == str(numero).strip() or d["nota"].lstrip("0") == str(numero).strip().lstrip("0"):
            return d
    return {"equipe": "", "municipio": "", "pep": "", "obs": "", "id": "", "nota": numero}

def texto_resumo(d):
    return f"🆔 ID: {d['id']}\n🔹 Nota: {d['nota']}\n🏗️ Pep: {d['pep']}\n📝 Obs: {d['obs']}"

def enviar_lista(chat_id, titulo, lista):
    if not lista:
        bot.send_message(chat_id, "Nenhuma programação encontrada 😕")
        menu_principal(chat_id, "Escolha outra opção:")
        return
    texto = f"{titulo} - Total: {len(lista)}\n\n" + "\n\n---\n\n".join([texto_resumo(d) for d in lista])
    botoes = types.InlineKeyboardMarkup()
    for d in lista:
        botoes.row(types.InlineKeyboardButton(f"Nota {d['nota']}", callback_data=f"nota_{d['nota']}"))
    botoes.row(types.InlineKeyboardButton("⬅️ Voltar", callback_data="voltar"))
    bot.send_message(chat_id, texto, reply_markup=botoes)

def buscar_xml_obra(numero):
    numero_limpo = numero.strip().lstrip("0")
    arquivos = glob.glob("*.xml") + glob.glob("XML/*.xml") + glob.glob("**/*.xml", recursive=True)
    for caminho in arquivos:
        if numero_limpo in os.path.basename(caminho):
            return caminho
        try:
            raiz = ET.parse(caminho).getroot()
            nome = raiz.findtext("Nome") or ""
            if numero_limpo in nome.lstrip("0"):
                return caminho
        except:
            pass
    return None

def buscar_planilha_obra(numero):
    numero_limpo = numero.strip().lstrip("0")
    for caminho in [f"{numero}.xls", f"{numero}.xlsx"]:
        if os.path.exists(caminho):
            return caminho
    for caminho in glob.glob("*.xls") + glob.glob("*.xlsx") + glob.glob("**/*.xls", recursive=True) + glob.glob("**/*.xlsx", recursive=True):
        if numero_limpo in os.path.basename(caminho):
            return caminho
    return None

def buscar_clientes_por_nota(numero):
    numero = str(numero).strip().lstrip("0")
    clientes = []
    idx_az = 51
    arquivos = glob.glob("*.xlsx") + glob.glob("**/*.xlsx", recursive=True) + glob.glob("*.xls") + glob.glob("**/*.xls", recursive=True)
    for caminho in arquivos:
        abas = []
        try:
            if caminho.lower().endswith(".xlsx"):
                wb = load_workbook(caminho, read_only=True, data_only=True)
                for ws in wb.worksheets:
                    abas.append(list(ws.iter_rows(values_only=True)))
            else:
                import xlrd
                wb = xlrd.open_workbook(caminho)
                for i in range(wb.nsheets):
                    ws = wb.sheet_by_index(i)
                    abas.append([tuple(ws.row_values(r)) for r in range(ws.nrows)])
        except:
            continue
        for linhas in abas:
            if not linhas:
                continue
            cabecalho = [str(c).strip().lower() if c is not None else "" for c in linhas[0]]
            tem_nota_na_az = any(len(l) > idx_az and l[idx_az] not in (None, "") and str(l[idx_az]).strip().lstrip("0").split(".")[0] == numero for l in linhas[1:] if l)
            if not tem_nota_na_az:
                continue
            def acha_coluna(pal
