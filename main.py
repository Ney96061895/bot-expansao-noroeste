import os
import telebot
from datetime import datetime, timezone
from zoneinfo import ZoneInfo

TOKEN = os.environ.get("BOT_TOKEN")
bot = telebot.TeleBot(TOKEN)

@bot.message_handler(commands=['start'])
def start(message):
    bot.reply_to(message, "Fala! Bot da Expansao Noroeste ligado!\n\nUse /data para ver a data de hoje.\nUse /ajuda para ver todos os comandos.")

@bot.message_handler(commands=['ajuda', 'help'])
def ajuda(message):
    bot.reply_to(message, "Comandos:\n/data - Mostra a data de hoje\n/pep - Em breve, consulta do PEP\n/ajuda - Mostra essa ajuda")

@bot.message_handler(commands=['data'])
def data(message):
    agora = datetime.now(ZoneInfo("America/Sao_Paulo"))
    texto = agora.strftime("Hoje e %d/%m/%Y - %H:%M")
    bot.reply_to(message, texto)

@bot.message_handler(commands=['pep'])
def pep(message):
    bot.reply_to(message, "O comando /pep ainda esta em construcao. Em breve vai consultar o PEP do SIGA.")

@bot.message_handler(func=lambda m: True)
def qualquer(message):
    bot.reply_to(message, "Use /ajuda para ver os comandos.")

print("Bot ligado...")
bot.polling(none_stop=True)
