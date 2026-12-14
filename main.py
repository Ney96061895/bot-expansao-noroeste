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
    texto = texto.strip()
    for formato in ("%d/%m/%y", "%d/%m/%Y", "%d-%m-%y", "%d-%m-%Y"):
        try:
            return datetime.strptime(texto, formato).date()
        except:
            pass
    return None

def buscar_por_data(data_procurada):
    wb = load_workbook(ARQUIVO)
    ws = wb.active
    resultados = []
    for linha in ws.iter_rows(min_row=2, values_only=True):
        if not linha or not linha[0]:
            continue
        data_linha = None
        if isinstance(linha[0], datetime):
            data_linha = linha[0].date()
        else:
            data_linha = entender_data(str(linha[0]))
        if data_linha == data_procurada:
            resto = " | ".join([str(c) for c in linha[1:] if c is not None and str(c).strip() != ""])
            resultados.append(resto if resto else str(linha))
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
    texto = f"📋 Programação de {data.strftime('%d/%m/%y')}:\n\n" + "\n".join([f"• {r}" for r in resultados])
    bot.reply_to(m, texto)

if __name__ == "__main__":
    import threading
    threading.Thread(target=lambda: app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 10000)))).start()
    bot.infinity_polling()
