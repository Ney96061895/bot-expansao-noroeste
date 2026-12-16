import os
import glob
import threading
import re
import xml.etree.ElementTree as ET
import telebot
from telebot import types
from flask import Flask
from openpyxl import load_workbook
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

def contar_clientes_planilha(numero):
    caminho = buscar_planilha_obra(numero)
    if not caminho:
        return None
    try:
        if caminho.lower().endswith(".xlsx"):
            wb = load_workbook(caminho, read_only=True, data_only=True)
            ws = wb.active
            total = 0
            for i, linha in enumerate(ws.iter_rows(values_only=True)):
                if i == 0:
                    continue
                if any(v is not None and str(v).strip() != "" for v in linha):
                    total += 1
            return total
        import xlrd
        wb = xlrd.open_workbook(caminho)
        ws = wb.sheet_by_index(0)
        total = 0
        for r in range(1, ws.nrows):
            if any(str(v).strip() != "" for v in ws.row_values(r)):
                total += 1
        return total
    except Exception as e:
        print(f"Erro planilha {numero}: {e}")
        return None

def contar_clientes_xml(raiz):
    if raiz is None:
        return None
    for el in raiz.iter():
        tag = el.tag.lower()
        if ("qtd" in tag or "quant" in tag or "total" in tag) and "cliente" in tag:
            try:
                return int(float(str(el.text).strip()))
            except:
                pass
    for caminho in [".//Clientes/Cliente", ".//Cliente", ".//RelacaoClientes/Cliente", ".//UC", ".//Ligacao"]:
        lista = raiz.findall(caminho)
        if lista:
            return len(lista)
    total = 0
    for el in raiz.iter():
        if el.tag.lower().endswith("cliente"):
            total += 1
    return total if total else 0

# --- NOVO: Equipe e Municipio do XML ---
def extrair_equipe_municipio_xml(raiz):
    equipe = ""
    municipio = ""
    estado = ""
    for el in raiz.iter():
        tag = (el.tag or "").lower()
        txt = (el.text or "").strip()
        if txt:
            if not equipe and ("equipe" in tag or "prefixo" in tag or "turma" in tag):
                equipe = txt
            if not municipio and ("municipio" in tag or "município" in tag or "cidade" in tag or tag == "mun"):
                municipio = txt
            if not estado and ("estado" in tag or tag == "uf"):
                estado = txt
    # Fallback Equipe: qualquer texto no formato MA-PHO-O302M
    if not equipe:
        for el in raiz.iter():
            txt = (el.text or "").strip()
            if re.match(r"^MA-[A-Z]+-[A-Z0-9]+$", txt):
                equipe = txt
                break
            for v in el.attrib.values():
                if isinstance(v, str) and re.match(r"^MA-[A-Z]+-[A-Z0-9]+$", v.strip()):
                    equipe = v.strip()
                    break
            if equipe:
                break
    # Se achou Municipio e Estado separados, junta: Matinha - Maranhão
    if municipio and estado and "-" not in municipio and estado.lower() not in municipio.lower():
        municipio = f"{municipio} - {estado}"
    return equipe, municipio

@bot.message_handler(commands=['start'])
def start(m):
    menu_principal(m.chat.id)

@bot.message_handler(commands=['programacao'])
def cmd_programacao(m):
    hoje = date.today()
    lista = [d for d in ler_programacao() if d["inicio"] and d["fim"] and d["inicio"] <= hoje <= d["fim"]]
    enviar_lista(m.chat.id, f"📋 Programação de {hoje.strftime('%d/%m/%y')}", lista)

@bot.message_handler(commands=['nota'])
def pedir_nota(m):
    msg = bot.reply_to(m, "Informe a nota / obra:")
    bot.register_next_step_handler(msg, receber_nota)

def receber_nota(m):
    numero = m.text.strip()
    if numero.startswith("/"):
        return
    mostrar_nota(m.chat.id, numero)

def mostrar_nota(chat_id, numero):
    numero = str(numero).strip()
    dados = buscar_dados_programacao(numero)
    qtd_planilha = contar_clientes_planilha(numero)
    qtd_txt = str(qtd_planilha) if qtd_planilha is not None else "—"
    postes_txt = "MT: — | BT: — | Total: —"
    qtd_xml_txt = "—"
    caminho_xml = buscar_xml_obra(numero)
    if caminho_xml:
        try:
            raiz = ET.parse(caminho_xml).getroot()
            postes = raiz.findall(".//Postes/Poste")
            trechos = raiz.findall(".//Trechos/Trecho")
            total_postes = len(postes)
            mt_p = len([t for t in trechos if (t.findtext("Tipotr") or "") == "PA"])
            bt_p = len([t for t in trechos if (t.findtext("Tipotr") or "") == "SA"])
            postes_txt = f"MT: {mt_p} | BT: {bt_p} | Total: {total_postes}"
            qtd_xml = contar_clientes_xml(raiz)
            qtd_xml_txt = str(qtd_xml) if qtd_xml is not None else "—"
            # --- NOVO: Equipe e Municipio do XML sobrescrevem os da planilha ---
            equipe_xml, municipio_xml = extrair_equipe_municipio_xml(raiz)
            if equipe_xml:
                dados['equipe'] = equipe_xml
            if municipio_xml:
                dados['municipio'] = municipio_xml
        except Exception as e:
            print(f"Erro XML {numero}: {e}")
    texto = (
        f"🚧 Obra: {numero}\n"
        f"Equipe: {dados['equipe']}\n"
        f"Nota: {numero}\n"
        f"PEP: {dados['pep']}\n"
        f"Município: {dados['municipio']}\n"
        f"Obs: {dados['obs']}\n"
        f"Postes: {postes_txt}\n"
        f"👥 Quant Cliente: {qtd_txt}\n"
        f"👥 Clientes projetados: {qtd_xml_txt}\n"
        f"NOTA PROJ: {numero}"
    )
    botao = types.InlineKeyboardMarkup()
    botao.row(types.InlineKeyboardButton("📍 Ver no Mapa", callback_data=f"mapa_{numero}"))
    botao.row(types.InlineKeyboardButton("📄 Baixar XML", callback_data=f"xmlproj_{numero}"),
              types.InlineKeyboardButton("📐 Baixar DWG", callback_data=f"cad_{numero}"))
    botao.row(types.InlineKeyboardButton("📥 Baixar Relação de Clientes", callback_data=f"relacao_{numero}"))
    botao.row(types.InlineKeyboardButton("⬅️ Voltar", callback_data="voltar"))
    bot.send_message(chat_id, texto, reply_markup=botao)

@bot.callback_query_handler(func=lambda call: True)
def botoes(call):
    dados = call.data
    bot.answer_callback_query(call.id)
    chat_id = call.message.chat.id
    if dados == "voltar":
        menu_principal(chat_id)
        return
    if dados == "hoje":
        hoje =
