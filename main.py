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
from datetime import datetime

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
            s = f"🆔 ID: {pega('external_id')}\n🔹 Nota: {pega('apptnumber')}\n🏗️ Pep: {pega('EQ_GI_obr_pep')}\n🏙️ Município: {municipio}"
            resultados.append(s)
    return resultados

@bot.message_handler(commands=['start'])
def start(m):
    bot.reply_to(m, "Olá! 👋\nManda /programacao para ver a programação por data.")

@bot.message_handler(commands=['programacao'])
def pedir_data(m):
    msg = bot.reply_to(m, "Informe a data! 📅\nExemplo: 16/12/26")
    bot.register_next_step_handler(msg, receber_data)

def receber_data(m):
    data = entender_data(m.text)
    if not data:
        bot.reply_to(m, "Data inválida! 😅\nManda assim: 16/12/26\nTenta de novo com /programacao")
        return
    resultados = buscar_por_data(data)
    if not resultados:
        bot.reply_to(m, f"Nenhuma programação encontrada para {data.strftime('%d/%m/%y')} 😕")
        return
    texto = f"📋 Programação de {data.strftime('%d/%m/%y')} - Total: {len(resultados)}\n\n" + "\n\n----------------------------------------\n\n".join(resultados) + "\n\n----------------------------------------\n\n👋 Bem vindo a Noroeste, selecione a nota de destino."
    botoes = types.InlineKeyboardMarkup()
    for r in resultados:
        num = ""
        for linha_txt in str(r).split("\n"):
            if "Nota:" in linha_txt:
                num = linha_txt.split("Nota:")[-1].strip()
        if num:
            botoes.row(types.InlineKeyboardButton(f"Nota {num}", callback_data=f"nota_{num}"))
    bot.reply_to(m, texto, reply_markup=botoes)

@bot.message_handler(commands=['nota'])
def pedir_nota(m):
    msg = bot.reply_to(m, "Informe a nota / obra:")
    bot.register_next_step_handler(msg, receber_nota)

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
        linha_municipio = f"\n🏙️ Município: {municipio}" if municipio else ""
        texto = f"🚧 Obra: {numero}\n📍 Coordenadas: {lat:.4f}, {lon:.4f}{linha_municipio}\n🏗️ Postes: MT: {mt} | BT: {bt} | Total: {total}"
        botao = types.InlineKeyboardMarkup()
        botao.row(types.InlineKeyboardButton("📄 Baixar XML", callback_data=f"xmlproj_{numero}"),
                  types.InlineKeyboardButton("📐 Baixar DWG", callback_data=f"cad_{numero}"))
        botao.row(types.InlineKeyboardButton("📊 Baixar Planilha", callback_data=f"planilha_{numero}"),
                  types.InlineKeyboardButton("📏 Ver Metragem", callback_data=f"metragem_{numero}"))
        botao.row(types.InlineKeyboardButton("📚 Normas", callback_data=f"normas_{numero}"))
        bot.send_message(chat_id, texto, reply_markup=botao)
        if lat and lon:
            bot.send_location(chat_id, lat, lon)
    except Exception as e:
        bot.send_message(chat_id, f"Erro ao ler o XML: {e}")

def receber_nota(m):
    numero = m.text.strip()
    if numero.startswith("/"):
        return
    mostrar_nota(m.chat.id, numero)

@bot.callback_query_handler(func=lambda call: True)
def botoes_nota(call):
    dados = call.data
    numero = dados.split("_")[-1]
    bot.answer_callback_query(call.id)
    if dados.startswith("nota_"):
        mostrar_nota(call.message.chat.id, numero)
        return
    if dados.startswith("xmlproj_"):
        caminho = buscar_xml_obra(numero)
        if caminho:
            with open(caminho, "rb") as f:
                bot.send_document(call.message.chat.id, f, caption=f"📄 XML - Obra {numero}")
        else:
            bot.send_message(call.message.chat.id, "❌ XML não encontrado na pasta XML.")
        return
    if dados.startswith("xmltomb_"):
        caminho = buscar_arquivo(numero, ["XML", "XML_TOMBAMENTO", ""], [".xml"])
        if caminho and "tomb" in os.path.basename(caminho).lower():
            with open(caminho, "rb") as f:
                bot.send_document(call.message.chat.id, f, caption=f"📄 XML Tombamento - Obra {numero}")
        else:
            bot.send_message(call.message.chat.id, f"📄 XML Tombamento da obra {numero} ainda não foi enviado.\nSuba o arquivo {numero}_tombamento.xml na pasta XML que eu mando aqui!")
        return
    if dados.startswith("planilha_"):
        caminho = buscar_arquivo(numero, ["PLANILHAS", "PLANILHA", "XLS", ""], [".xls", ".xlsx"])
        if caminho:
            with open(caminho, "rb") as f:
                bot.send_document(call.message.chat.id, f, caption=f"Planilha - Obra {numero}")
        else:
            bot.send_message(call.message.chat.id, "❌ Planilha não encontrada na pasta PLANILHAS.")
        return
    elif dados.startswith("cad_"):
        caminho = buscar_arquivo(numero, ["CAD", "DWG", ""], [".dwg"])
        if caminho:
            with open(caminho, "rb") as f:
                bot.send_document(call.message.chat.id, f, caption=f"CAD DWG - Obra {numero}")
        else:
            bot.send_message(call.message.chat.id, "❌ DWG não encontrado na pasta CAD.")
        return
    if dados.startswith("metragem_"):
        caminho = buscar_xml_obra(numero)
        try:
            raiz = ET.parse(caminho).getroot()
            trechos = raiz.findall(".//Trechos/Trecho")
            total_m = 0
            for t in trechos:
                comp = t.findtext("Comp") or t.findtext("Comprimento") or "0"
                try:
                    total_m += float(comp)
                except:
                    pass
            bot.send_message(call.message.chat.id, f"📏 Metragem obra {numero}:\nTrechos: {len(trechos)}\nComprimento total: {total_m:.1f} m")
        except Exception as e:
            bot.send_message(call.message.chat.id, f"Não consegui calcular a metragem: {e}")
        return
    if dados.startswith("normas_"):
        bot.send_message(call.message.chat.id, "📚 Normas:\n- NBR 15688\n- ND 2.1 Equatorial\n- Mantenha distância de segurança da rede MT!")
        return

if __name__ == "__main__":
    threading.Thread(target=lambda: app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 10000)))).start()
    bot.infinity_polling()
