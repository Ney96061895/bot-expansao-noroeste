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

def rodar_bot():
    bot.infinity_polling()

if __name__ == "__main__":
    threading.Thread(target=rodar_bot).start()
    port = int(os.environ.get("PORT", 10000))
    app.run(host="0.0.0.0", port=port)
