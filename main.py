import os
import glob
import threading
import urllib.request
import json
import xml.etree.ElementTree as ET
import telebot
from telebot import types
from flask import Flask
from openpyxl import load_workbook
from datetime import datetime, date

TOKEN = os.getenv("TOKEN")
bot = telebot.TeleBot(TOKEN)
app = Flask(__name__)
ARQUIVO = "programacao.xlsx"
_cache_municipio = {}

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

def buscar_municipio(lat, lon):
    try:
        url = f"https://nominatim.openstreetmap.org/reverse?format=json&lat={lat}&lon={lon}&zoom=10&addressdetails=1"
        req = urllib.request.Request(url, headers={"User-Agent": "bot-programacao/1.0"})
        with urllib.request.urlopen(req, timeout=5) as resp:
            dados = json.loads(resp.read().decode("utf-8"))
            addr = dados.get("address", {})
            cidade = addr.get("city") or addr.get("town") or addr.get("village") or addr.get("municipality") or addr.get("county") or ""
            estado = addr.get("state") or ""
            if cidade:
                return f"{cidade} - {estado}" if estado else cidade
            return dados.get("display_name", "").split(",")[0]
    except Exception:
        return ""

def buscar_xml_obra(numero):
    numero_limpo = str(numero).strip().lstrip("0")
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

def buscar_arquivo(numero, pastas, extensoes):
    numero_limpo = str(numero).strip()
    for pasta in pastas:
        for ext in extensoes:
            caminho = os.path.join(pasta, f"{numero_limpo}{ext}") if pasta else f"{numero_limpo}{ext}"
            if os.path.exists(caminho):
                return caminho
    for pasta in pastas:
        padrao = os.path.join(pasta, "*") if pasta else "*"
        for caminho in glob.glob(padrao):
            if numero_limpo in os.path.basename(caminho) and any(caminho.lower().endswith(e) for e in extensoes):
                return caminho
    return None

def buscar_municipio_por_nota(numero):
    numero = str(numero).strip()
    if numero in _cache_municipio:
        return _cache_municipio[numero]
    municipio = ""
    try:
        caminho = buscar_xml_obra(numero)
        if caminho:
            raiz = ET.parse(caminho).getroot()
            postes = raiz.findall(".//Postes/Poste")
            if postes:
                p = postes[0].find("Ponto")
                if p is not None:
                    lat = float(p.findtext("Lat"))
                    lon = float(p.findtext("Long"))
                    municipio = buscar_municipio(lat, lon)
    except Exception:
        municipio = ""
    _cache_municipio[numero] = municipio
    return municipio

def buscar_quant_cliente(numero):
    try:
        caminho = buscar_xml_obra(numero)
        if not caminho:
            return "—"
        raiz = ET.parse(caminho).getroot()
        clientes = raiz.findall(".//Clientes/Cliente")
        if clientes:
            return str(len(clientes))
        clientes2 = raiz.findall(".//Cliente")
        if clientes2:
            return str(len(clientes2))
        return "—"
    except:
        return "—"

def buscar_por_data(data_procurada):
    wb = load_workbook(ARQUIVO)
    ws = wb.active
    cabecalho = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
    idx = {nome: i for i, nome in enumerate(cabecalho) if nome}
    resultados = []
    vistos = set()
    for linha in ws.iter_rows(min_row=2, values_only=True):
        if not linha or len(linha) <= 11:
            continue
        inicio = None
        fim = None
        if isinstance(linha[10], datetime):
            inicio = linha[10].date()
        elif linha[10]:
            inicio = entender_data(linha[10])
        if isinstance(linha[11], datetime):
            fim = linha[11].date()
        elif linha[11]:
            fim = entender_data(linha[11])
        if not inicio:
            continue
        if not fim:
            fim = inicio
        if inicio <= data_procurada <= fim:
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
            chave = (pega("external_id"), pega("apptnumber"), pega("EQ_GI_obr_pep"))
            if chave in vistos:
                continue
            vistos.add(chave)
            municipio = buscar_municipio_por_nota(pega("apptnumber"))
            if not municipio:
                municipio = pega("EQ_ObservacaoCriacao")
            resultados.append({
                "id": pega("external_id"),
                "nota": pega("apptnumber"),
                "pep": pega("EQ_GI_obr_pep"),
                "obs": pega("EQ_ObservacaoCriacao"),
                "municipio": municipio
            })
    return resultados

def menu_principal():
    botoes = types.InlineKeyboardMarkup()
    botoes.row(types.InlineKeyboardButton("📋 Programação de Hoje", callback_data="menu_hoje"))
    botoes.row(types.InlineKeyboardButton("🔍 Buscar Nota", callback_data="menu_buscar"))
    botoes.row(types.InlineKeyboardButton("🏙️ Por Município", callback_data="menu_municipio"))
    return botoes

def mostrar_lista(chat_id, resultados, titulo):
    texto = f"{titulo}\nTotal: {len(resultados)}\n\n"
    for r in resultados:
        texto += f"🔹 Nota: {r['nota']}\n🏗️ PEP: {r['pep']}\n👷 Equipe: {r['id']}\n--------------------\n"
    texto += "--------------------"
    botoes = types.InlineKeyboardMarkup()
    for r in resultados:
        botoes.row(types.InlineKeyboardButton(f"Nota {r['nota']}", callback_data=f"nota_{r['nota']}"))
    botoes.row(types.InlineKeyboardButton("⬅️ Voltar", callback_data="menu_voltar"))
    bot.send_message(chat_id, texto, reply_markup=botoes)

def mostrar_nota(chat_id, numero):
    numero = str(numero).strip()
    caminho = buscar_xml_obra(numero)
    if not caminho:
        bot.send_message(chat_id, f"❌ Obra {numero} não encontrada nos XMLs.")
        return
    try:
        raiz = ET.parse(caminho).getroot()
        postes = raiz.findall(".//Postes/Poste")
        trechos = raiz.findall(".//Trechos/Trecho")
        total = len(postes)
        mt = len([t for t in trechos if (t.findtext("Tipotr") or "") == "PA"])
        bt = len([t for t in trechos if (t.findtext("Tipotr") or "") == "SA"])
        lat = lon = None
        if postes:
            p = postes[0].find("Ponto")
            if p is not None:
                lat = float(p.findtext("Lat"))
                lon = float(p.findtext("Long"))
        municipio = buscar_municipio(lat, lon) if lat and lon else ""
        dados_planilha = {"id": "", "pep": "", "obs": ""}
        try:
            wb = load_workbook(ARQUIVO)
            ws = wb.active
            cabecalho = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
            idx = {nome: i for i, nome in enumerate(cabecalho) if nome}
            for linha in ws.iter_rows(min_row=2, values_only=True):
                def pega2(nome):
                    i = idx.get(nome)
                    if i is None or i >= len(linha):
                        return ""
                    v = linha[i]
                    if v is None:
                        return ""
                    if nome == "apptnumber":
                        return limpar_numero(v)
                    return str(v).strip()
                if pega2("apptnumber") == numero or pega2("apptnumber").lstrip("0") == numero.lstrip("0"):
                    dados_planilha = {"id": pega2("external_id"), "pep": pega2("EQ_GI_obr_pep"), "obs": pega2("EQ_ObservacaoCriacao")}
                    break
        except:
            pass
        quant = buscar_quant_cliente(numero)
        texto = f"🚧 OBRA {numero}\n👷 Equipe: {dados_planilha['id']}\n🔹 Nota: {numero}\n🏗️ PEP: {dados_planilha['pep']}\n🏙️ Município: {municipio}\n📝 Obs: {dados_planilha['obs']}\n🏗️ Postes: MT: {mt} | BT: {bt} | Total: {total}\n👥 Quant Cliente: {quant}"
        botao = types
