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
            chave = (pega("apptnumber"), pega("external_id"), pega("EQ_GI_obr_pep"))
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
        botoes.row(types.InlineKeyboardButton(f"{r['nota']} | {r['id']}", callback_data=f"nota_{r['nota']}"))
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
        botao = types.InlineKeyboardMarkup()
        botao.row(types.InlineKeyboardButton("📍 Ver no Mapa", callback_data=f"mapa_{numero}"))
        botao.row(types.InlineKeyboardButton("📄 Baixar XML", callback_data=f"xmlproj_{numero}"),
                  types.InlineKeyboardButton("📐 Baixar DWG", callback_data=f"cad_{numero}"))
        botao.row(types.InlineKeyboardButton("⬅️ Voltar", callback_data="menu_voltar"))
        bot.send_message(chat_id, texto, reply_markup=botao)
    except Exception as e:
        bot.send_message(chat_id, f"Erro ao ler o XML: {e}")

@bot.message_handler(commands=['start'])
def start(m):
    bot.reply_to(m, "👋 Bem vindo a Noroeste!\nO que você quer fazer?", reply_markup=menu_principal())

@bot.message_handler(commands=['programacao', 'nota'])
def atalhos(m):
    if m.text.startswith("/nota"):
        msg = bot.reply_to(m, "Informe a nota / obra:")
        bot.register_next_step_handler(msg, receber_nota)
    else:
        hoje = date.today()
        resultados = buscar_por_data(hoje)
        if not resultados:
            bot.reply_to(m, f"Nenhuma programação para hoje {hoje.strftime('%d/%m/%y')} 😕", reply_markup=menu_principal())
            return
        mostrar_lista(m.chat.id, resultados, f"📋 Programação de hoje - {hoje.strftime('%d/%m/%y')}")

def receber_nota(m):
    numero = m.text.strip()
    if numero.startswith("/"):
        return
    mostrar_nota(m.chat.id, numero)

@bot.callback_query_handler(func=lambda call: True)
def botoes(call):
    dados = call.data
    bot.answer_callback_query(call.id)
    if dados == "menu_voltar":
        bot.send_message(call.message.chat.id, "👋 Bem vindo a Noroeste!\nO que você quer fazer?", reply_markup=menu_principal())
        return
    if dados == "menu_hoje":
        hoje = date.today()
        resultados = buscar_por_data(hoje)
        if not resultados:
            bot.send_message(call.message.chat.id, f"Nenhuma programação para hoje {hoje.strftime('%d/%m/%y')} 😕")
            return
        mostrar_lista(call.message.chat.id, resultados, f"📋 Programação de hoje - {hoje.strftime('%d/%m/%y')}")
        return
    if dados == "menu_buscar":
        msg = bot.send_message(call.message.chat.id, "Informe a nota / obra:")
        bot.register_next_step_handler(msg, receber_nota)
        return
    if dados == "menu_municipio":
        hoje = date.today()
        resultados = buscar_por_data(hoje)
        municipios = {}
        for r in resultados:
            mun = r["municipio"] or "Sem município"
            municipios.setdefault(mun, []).append(r)
        if not municipios:
            bot.send_message(call.message.chat.id, "Nenhuma programação para hoje.")
            return
        botoes = types.InlineKeyboardMarkup()
        for mun, lista in municipios.items():
            botoes.row(types.InlineKeyboardButton(f"{mun} - {len(lista)} obras", callback_data=f"mun_{mun}"))
        botoes.row(types.InlineKeyboardButton("⬅️ Voltar", callback_data="menu_voltar"))
        bot.send_message(call.message.chat.id, "🏙️ Escolha o município:", reply_markup=botoes)
        return
    if dados.startswith("mun_"):
        mun_escolhido = dados.replace("mun_", "", 1)
        hoje = date.today()
        resultados = [r for r in buscar_por_data(hoje) if (r["municipio"] or "Sem município") == mun_escolhido]
        mostrar_lista(call.message.chat.id, resultados, f"🏙️ {mun_escolhido}")
        return
    if dados.startswith("nota_"):
        numero = dados.split("_")[-1]
        mostrar_nota(call.message.chat.id, numero)
        return
    if dados.startswith("mapa_"):
        numero = dados.split("_")[-1]
        caminho = buscar_xml_obra(numero)
        try:
            raiz = ET.parse(caminho).getroot()
            postes = raiz.findall(".//Postes/Poste")
            if postes:
                p = postes[0].find("Ponto")
                lat = float(p.findtext("Lat"))
                lon = float(p.findtext("Long"))
                bot.send_location(call.message.chat.id, lat, lon)
            else:
                bot.send_message(call.message.chat.id, "❌ Sem coordenadas.")
        except Exception as e:
            bot.send_message(call.message.chat.id, f"Erro no mapa: {e}")
        return
    if dados.startswith("xmlproj_"):
        numero = dados.split("_")[-1]
        caminho = buscar_xml_obra(numero)
        if caminho:
            with open(caminho, "rb") as f:
                bot.send_document(call.message.chat.id, f, caption=f"📄 XML - Obra {numero}")
        else:
            bot.send_message(call.message.chat.id, "❌ XML não encontrado.")
        return
    if dados.startswith("cad_"):
        numero = dados.split("_")[-1]
        caminho = buscar_arquivo(numero, ["CAD", "DWG", ""], [".dwg"])
        if caminho:
            with open(caminho, "rb") as f:
                bot.send_document(call.message.chat.id, f, caption=f"CAD DWG - Obra {numero}")
        else:
            bot.send_message(call.message.chat.id, "❌ DWG não encontrado na pasta CAD.")
        return

if __name__ == "__main__":
    threading.Thread(target=lambda: app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 10000)))).start()
    bot.infinity_polling()
