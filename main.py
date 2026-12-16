import os
import glob
import threading
import xml.etree.ElementTree as ET
import telebot
from telebot import types
from flask import Flask
from openpyxl import load_workbook
from datetime import datetime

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

# ---------- PROGRAMACAO ----------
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
            s = f"🆔 ID: {pega('external_id')}\n🔹 Nota: {pega('apptnumber')}\n🏗️ Pep: {pega('EQ_GI_obr_pep')}\n📝 Obs: {pega('EQ_ObservacaoCriacao')}"
            resultados.append(s)
    return resultados

def buscar_dados_programacao(numero):
    # Pega Equipe, Municipio, Obs, PEP da programacao.xlsx pela Nota
    try:
        wb = load_workbook(ARQUIVO, data_only=True)
        ws = wb.active
        cabecalho = [str(c.value).strip() if c.value is not None else "" for c in next(ws.iter_rows(min_row=1, max_row=1))]
        idx = {nome: i for i, nome in enumerate(cabecalho) if nome}
        for linha in ws.iter_rows(min_row=2, values_only=True):
            def pega(nome):
                i = idx.get(nome)
                if i is None or i >= len(linha):
                    return ""
                v = linha[i]
                if v is None:
                    return ""
                return str(v).strip()
            nota = pega("apptnumber")
            if nota == str(numero).strip() or nota.lstrip("0") == str(numero).strip().lstrip("0"):
                # tenta varios nomes possiveis de coluna
                equipe = ""
                for n in ["Equipe", "EQUIPE", "equipe", "EQ_Equipe", "Equipe_Execucao"]:
                    if pega(n):
                        equipe = pega(n)
                        break
                municipio = ""
                for n in ["Municipio", "MUNICIPIO", "Município", "EQ_Municipio", "Cidade"]:
                    if pega(n):
                        municipio = pega(n)
                        break
                return {
                    "equipe": equipe,
                    "municipio": municipio,
                    "pep": pega("EQ_GI_obr_pep"),
                    "obs": pega("EQ_ObservacaoCriacao"),
                    "id": pega("external_id"),
                }
    except Exception as e:
        print(f"Erro programacao: {e}")
    return {"equipe": "", "municipio": "", "pep": "", "obs": "", "id": ""}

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
    texto = f"📋 Programação de {data.strftime('%d/%m/%y')} - Total: {len(resultados)}\n\n" + "\n\n---\n\n".join(resultados)
    botoes = types.InlineKeyboardMarkup()
    for r in resultados:
        num = ""
        for linha_txt in str(r).split("\n"):
            if "Nota:" in linha_txt:
                num = linha_txt.split("Nota:")[-1].strip()
        if num:
            botoes.row(types.InlineKeyboardButton(f"Nota {num}", callback_data=f"nota_{num}"))
    bot.reply_to(m, texto, reply_markup=botoes)

# ---------- XML / PLANILHA ----------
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
    # Quant Cliente / Clientes cadastrados = da PLANILHA .xls da obra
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
            linha = ws.row_values(r)
            if any(str(v).strip() != "" for v in linha):
                total += 1
        return total
    except Exception as e:
        print(f"Erro planilha {numero}: {e}")
        return None

def contar_clientes_xml(raiz):
    # Clientes projetados = do XML
    # 1. Se o XML ja tem um campo de quantidade, usa ele
    for el in raiz.iter():
        tag = el.tag.lower()
        if ("qtd" in tag or "quant" in tag or "total" in tag) and "cliente" in tag:
            try:
                return int(float(str(el.text).strip()))
            except:
                pass
    # 2. Conta tags Cliente / UC / Ligacao
    for caminho in [".//Clientes/Cliente", ".//Cliente", ".//RelacaoClientes/Cliente", ".//UC", ".//Ligacao", ".//Ligacoes/Ligacao"]:
        lista = raiz.findall(caminho)
        if lista:
            return len(lista)
    # 3. Fallback: qualquer tag que termine com cliente
    total = 0
    for el in raiz.iter():
        if el.tag.lower().endswith("cliente"):
            total += 1
    return total

# ---------- /NOTA ----------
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
        total_postes = len(postes)
        mt_p = len([t for t in trechos if (t.findtext("Tipotr") or "") == "PA"])
        bt_p = len([t for t in trechos if (t.findtext("Tipotr") or "") == "SA"])

        lat = lon = None
        if postes:
            p = postes[0].find("Ponto")
            if p is not None:
                try:
                    lat = float(p.findtext("Lat"))
                    lon = float(p.findtext("Long"))
                except:
                    pass

        dados = buscar_dados_programacao(numero)
        qtd_planilha = contar_clientes_planilha(numero)
        qtd_xml = contar_clientes_xml(raiz)
        qtd_planilha_txt = str(qtd_planilha) if qtd_planilha is not None else "—"

        texto = (
            f"🚧 Obra: {numero}\n"
            f"Equipe: {dados['equipe']}\n"
            f"Nota: {numero}\n"
            f"PEP: {dados['pep']}\n"
            f"Município: {dados['municipio']}\n"
            f"Obs: {dados['obs']}\n"
            f"Postes: MT: {mt_p} | BT: {bt_p} | Total: {total_postes}\n"
            f"👥 Quant Cliente: {qtd_planilha_txt}\n"
            f"👥 Clientes projetados: {qtd_xml}\n"
            f"NOTA PROJ: {numero}"
        )
        botao = types.InlineKeyboardMarkup()
        botao.row(types.InlineKeyboardButton("📍 Ver no Mapa", callback_data=f"mapa_{numero}"))
        botao.row(types.InlineKeyboardButton("📄 Baixar XML", callback_data=f"xmlproj_{numero}"),
                  types.InlineKeyboardButton("📐 Baixar DWG", callback_data=f"cad_{numero}"))
        botao.row(types.InlineKeyboardButton("📥 Baixar Relação de Clientes", callback_data=f"relacao_{numero}"))
        botao.row(types.InlineKeyboardButton("⬅️ Voltar", callback_data="voltar"))
        bot.send_message(chat_id, texto, reply_markup=botao)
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
    bot.answer_callback_query(call.id)
    if dados == "voltar":
        bot.send_message(call.message.chat.id, "Manda /programacao para ver a programação por data.")
        return
    numero = dados.split("_")[-1]
    if dados.startswith("nota_"):
        mostrar_nota(call.message.chat.id, numero)
        return
    if dados.startswith("mapa_"):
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
                bot.send_message(call.message.chat.id, "❌ Sem coordenadas nessa obra.")
        except Exception as e:
            bot.send_message(call.message.chat.id, f"Não consegui abrir o mapa: {e}")
        return
    if dados.startswith("xmlproj_"):
        caminho = buscar_xml_obra(numero)
        if caminho:
            with open(caminho, "rb") as f:
                bot.send_document(call.message.chat.id, f, caption=f"📄 XML PROJ - Obra {numero}")
        else:
            bot.send_message(call.message.chat.id, "❌ XML não encontrado.")
        return
    if dados.startswith("cad_"):
        caminho = f"{numero}.dwg"
        if not os.path.exists(caminho):
            # procura dwg com o numero no nome
            achados = [c for c in glob.glob("*.dwg") + glob.glob("**/*.dwg", recursive=True) if numero.lstrip("0") in os.path.basename(c)]
            caminho = achados[0] if achados else caminho
        if os.path.exists(caminho):
            with open(caminho, "rb") as f:
                bot.send_document(call.message.chat.id, f, caption=f"CAD - Obra {numero}")
        else:
            bot.send_message(call.message.chat.id, "❌ CAD não encontrado.")
        return
    if dados.startswith("relacao_"):
        caminho = buscar_xml_obra(numero)
        try:
            raiz = ET.parse(caminho).getroot()
            qtd = contar_clientes_xml(raiz)
            bot.send_message(call.message.chat.id, f"📥 Relação de Clientes - Obra {numero}\nTOTAL: {qtd} clientes projetados")
        except Exception as e:
            bot.send_message(call.message.chat.id, f"Não consegui gerar a relação: {e}")
        return

if __name__ == "__main__":
    threading.Thread(target=lambda: app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 10000)))).start()
    bot.infinity_polling()
