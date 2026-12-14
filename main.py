import os
import telebot
from datetime import datetime, timezone
from zoneinfo import ZoneInfo
from flask import Flask
import threading

# Aceita os dois nomes: BOT_TOKEN ou TOKEN
TOKEN = os.environ.get("BOT_TOKEN") or os.environ.get("TOKEN")
bot = telebot.TeleBot(TOKEN)

app = Flask(__name__)

@app.route('/')
def home():
    return "Bot online!"

@bot.message_handler(commands=['start'])
def start(message):
    bot.reply_to(message, "Fala! Bot da Expansão Noroeste online!")

@bot.message_handler(commands=['ajuda'])
def ajuda(message):
    bot.reply_to(message, "Comandos:\n/start - começar\n/ajuda - ajuda\n/data - data de hoje")

@bot.message_handler(commands=['data'])
def data(message):
    agora = datetime.now(ZoneInfo("America/Sao_Paulo"))
    bot.reply_to(message, f"Hoje é {agora.strftime('%d/%m/%Y %H:%M')}")

@bot.message_handler(commands=['programacao'])
def enviar_programacao(message):
    texto = """📅 PROGRAMACAO 14/12 - 3E EFICIENCIA

PREFIXO | NOTA | PED | MUNICIPIO

301 | 440065372 | MA-2601012LPT5.H.0055
R2VH+35Q Matinha, Maranhao

302 | 430022114 | MA-2601012LPT5.H.0006
VX5V+QW3 Matinha, Maranhao

303 | 440136969 | MA-2601012LPT5.J.0010
9GVH+RMR Curva Grande, Santa Helena - MA

304 | 440136969 | MA-2601012LPT5.J.0010
9GVH+RMR Curva Grande, Santa Helena - MA

305 | 440031639 | MA-2601012LPT5.E.0016
CJFX+J8F Presidente Sarney, Maranhao

v305 | 430022114 | MA-2601012LPT5.H.0006
VX5V+QW3 Matinha, Maranhao
"""
    bot.reply_to(message, texto)

def rodar_bot():
    bot.infinity_polling()

if __name__ == "__main__":
    threading.Thread(target=rodar_bot).start()
    port = int(os.environ.get("PORT", 10000))
    app.run(host="0.0.0.0", port=port)

