import telebot
from datetime import datetime, date
import os

TOKEN = os.environ.get("BOT_TOKEN")
bot = telebot.TeleBot(TOKEN)

ARQUIVO = "programacao.xlsx"
EQUIPES = ["O301M", "O302M", "O303M", "O304M", "O305M", "V305M"]

def carregar():
    try:
        from openpyxl import load_workbook
        wb = load_workbook(ARQUIVO, data_only=True)
        ws = wb.active
        dados = []
        for row in list(ws.iter_rows(values_only=True))[1:]:
            # colunas: date=1, external_id=2, apptnumber=4, EQ_ObservacaoCriacao=6
            if not row[1] or not row[2]:
                continue
            d = row[1]
            if hasattr(d, "date"):
                d = d.date()
            elif isinstance(d, str):
                try:
                    d = datetime.strptime(d[:10], "%Y-%m-%d").date()
                except:
                    continue
            equipe = str(row[2]).replace("MA-PHO-", "")
            nota = str(row[4]) if row[4] else ""
            desc = str(row[6]) if row[6] else ""
            # encurta descricao: pega so o final, nome
            desc_curto = desc.split("-")[-1].strip() if "-" in desc else desc[:30]
            dados.append({"data": d, "equipe": equipe, "nota": nota, "desc": desc, "nome": desc_curto})
        return dados
    except Exception as e:
        return []

def formatar(data_desejada, dados):
    do_dia = [x for x in dados if x["data"] == data_desejada]
    dia = data_desejada.strftime("%d/%m")
    dias = ["SEGUNDA","TERCA","QUARTA","QUINTA","SEXTA","SABADO","DOMINGO"]
    nome_dia = dias[data_desejada.weekday()]
    if not do_dia:
        return f"📅 PROGRAMACAO - {nome_dia} {dia}\n\n😴 EQUIPE DE FOLGA\nNenhuma programacao hoje."
    texto = f"📅 PROGRAMACAO - {nome_dia} {dia}\n\n"
    for x in sorted(do_dia, key=lambda y: y["equipe"]):
        texto += f"🔹 {x['equipe']} - NOTA {x['nota']}\n{x['desc']}\n\n"
    return texto.strip()

@bot.message_handler(commands=['programacao'])
def programacao(message):
    dados = carregar()
    if not dados:
        bot.reply_to(message, "Ainda nao carreguei o Excel. Manda o arquivo programacao.xlsx no GitHub e faz Deploy.")
        return
    partes = message.text.split()
    # /programacao 16/12  ou  /programacao O301M
    data_desejada = date.today()
    filtro_equipe = None
    if len(partes) > 1:
        arg = partes[1].upper()
        if "/" in arg:
            try:
                dia, mes = arg.split("/")
                data_desejada = date(date.today().year, int(mes), int(dia))
            except:
                pass
        else:
            filtro_equipe = arg.replace("MA-PHO-", "")
    if filtro_equipe:
        do_dia = [x for x in dados if x["data"] == data_desejada and filtro_equipe in x["equipe"]]
        if not do_dia:
            bot.reply_to(message, f"{filtro_equipe} - EQUIPE DE FOLGA em {data_desejada.strftime('%d/%m')}")
            return
        texto = f"📅 {filtro_equipe} - {data_desejada.strftime('%d/%m')}\n\n"
        for x in do_dia:
            texto += f"NOTA {x['nota']}\n{x['desc']}\n"
        bot.reply_to(message, texto)
        return
    bot.reply_to(message, formatar(data_desejada, dados))

@bot.message_handler(commands=['data'])
def data_hoje(message):
    agora = datetime.now()
    bot.reply_to(message, f"Hoje e {agora.strftime('%d/%m/%Y')}")

@bot.message_handler(commands=['start', 'help'])
def start(message):
    bot.reply_to(message, "Use /programacao para ver a do dia\n/programacao 16/12 para outro dia\n/programacao O301M para uma equipe")

bot.infinity_polling()
