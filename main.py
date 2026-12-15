import os
import telebot
from flask import Flask
from openpyxl import load_workbook
from datetime import datetime

TOKEN = os.getenv("TOKEN")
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
            resultados.append(f"🔹 {pega('external_id')}\nAppt: {pega('apptnumber')}\nPEP: {pega('EQ_GI_obr_pep')}\nObs: {pega('EQ_ObservacaoCriacao')}")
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
    texto = f"📋 Programação de {data.strftime('%d/%m/%y')} - Total: {len(resultados)}\n\n" + "\n\n---\n\n".join(resultados)
    for i in range(0, len(texto), 4000):
        bot.reply_to(m, texto[i:i+4000])

if __name__ == "__main__":
    import threading
    threading.Thread(target=lambda: app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 10000)))).start()
    bot.infinity_polling()
