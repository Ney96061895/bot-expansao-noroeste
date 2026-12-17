import os, glob, threading, re, io, unicodedata, urllib.request, json
import xml.etree.ElementTree as ET
import telebot
from telebot import types
from flask import Flask
from openpyxl import load_workbook, Workbook
from datetime import datetime, date
TOKEN=os.getenv("BOT_TOKEN") or os.getenv("TOKEN")
bot=telebot.TeleBot(TOKEN); app=Flask(__name__); ARQUIVO="programacao.xlsx"
@app.route('/')
def home(): return "Bot online!"
def entender_data(t):
 for f in ("%d/%m/%y","%d/%m/%Y","%d-%m-%y","%d-%m-%Y","%Y/%m/%d","%Y-%m-%d"):
  try: return datetime.strptime(str(t).strip(),f).date()
  except: pass
def limpar(v): return str(int(v)) if isinstance(v,float) and v.is_integer() else str(v)
def menu(chat_id,texto="👋 Olá!\n🔴 <b>BEM VINDO AO BOT\nDA EXPANSÃO NOROESTE</b>\nEscolha uma opção:"):
 b=types.InlineKeyboardMarkup()
 b.row(types.InlineKeyboardButton("📋 Programação de Hoje",callback_data="hoje"))
 b.row(types.InlineKeyboardButton("🔍 Buscar Nota",callback_data="buscar_nota"))
 b.row(types.InlineKeyboardButton("🏙️ Por Município",callback_data="por_municipio"))
 bot.send_message(chat_id,texto,reply_markup=b,parse_mode="HTML")
def ler_programacao():
 ws=load_workbook(ARQUIVO,data_only=True).active
 cab=[str(c.value).strip() if c.value is not None else "" for c in next(ws.iter_rows(min_row=1,max_row=1))]
 idx={n:i for i,n in enumerate(cab) if n}; linhas=[]
 for linha in ws.iter_rows(min_row=2,values_only=True):
  def pega(nome):
   i=idx.get(nome)
   if i is None or i>=len(linha) or linha[i] is None: return ""
   return limpar(linha[i]) if nome=="apptnumber" else str(linha[i]).strip()
  equipe=next((pega(n) for n in ["Equipe","EQUIPE","equipe","EQ_Equipe"] if pega(n)),"")
  mun=next((pega(n) for n in ["Municipio","MUNICIPIO","Município","EQ_Municipio","Cidade"] if pega(n)),"")
  ini=fim=None
  if len(linha)>10 and linha[10]: ini=linha[10].date() if isinstance(linha[10],datetime) else entender_data(linha[10])
  if len(linha)>11 and linha[11]: fim=linha[11].date() if isinstance(linha[11],datetime) else entender_data(linha[11])
  linhas.append({"id":pega("external_id"),"nota":pega("apptnumber"),"pep":pega("EQ_GI_obr_pep"),"obs":pega("EQ_ObservacaoCriacao"),"equipe":equipe,"municipio":mun,"inicio":ini,"fim":fim or ini})
 vistos=set(); unicas=[]
 for d in linhas:
  chave=d["nota"].strip().lstrip("0")
  if not chave or chave in vistos: continue
  vistos.add(chave); unicas.append(d)
 return unicas
def dados_prog(numero):
 for d in ler_programacao():
  if d["nota"].lstrip("0")==str(numero).strip().lstrip("0"): return d
 return {"equipe":"","municipio":"","pep":"","obs":"","id":"","nota":numero}
def enviar_lista(chat_id,titulo,lista):
 if not lista:
  bot.send_message(chat_id,"Nenhuma programação encontrada 😕"); menu(chat_id,"Escolha outra opção:"); return
 texto=f"{titulo} - Total: {len(lista)}\n\n"+"\n\n---\n\n".join([f"🆔 ID: {d['id']}\n🔹 Nota: {d['nota']}\n🏗️ Pep: {d['pep']}\n📝 Obs: {d['obs']}" for d in lista])
 b=types.InlineKeyboardMarkup()
 for d in lista: b.row(types.InlineKeyboardButton(f"Nota {d['nota']}",callback_data=f"nota_{d['nota']}"))
 b.row(types.InlineKeyboardButton("⬅️ Voltar",callback_data="voltar"))
 bot.send_message(chat_id,texto,reply_markup=b)
def listar_xml():
 return sorted(set(c for c in glob.glob("**/*",recursive=True) if c.lower().endswith(".xml")))
def buscar_xml(numero):
 n=str(numero).strip().lstrip("0")
 for c in listar_xml():
  if n in os.path.basename(c): return c
 for c in listar_xml():
  try:
   nome=ET.parse(c).getroot().findtext("Nome") or ""
   if n in nome.lstrip("0"): return c
  except: pass
def buscar_clientes(numero):
 numero=str(numero).strip().lstrip("0"); clientes=[]
 arqs=glob.glob("*.xlsx")+glob.glob("**/*.xlsx",recursive=True)
 for caminho in arqs:
  if "programacao" in caminho.lower(): continue
  try: wb=load_workbook(caminho,read_only=True,data_only=True)
  except: continue
  for ws in wb.worksheets:
   ws.reset_dimensions()
   for linha in ws.iter_rows(min_row=2,values_only=True):
    if not linha or len(linha)<=51 or linha[51] in (None,""): continue
    if re.sub(r"\D","",str(linha[51]).split(".")[0]).lstrip("0")!=numero: continue
    def pega(i): return limpar(linha[i]).strip() if i<len(linha) and linha[i] not in (None,"") else ""
    clientes.append([pega(24),pega(15),pega(13),pega(19),pega(80)])
   if clientes: return clientes
 return clientes
def gerar_excel(numero,clientes):
 wb=Workbook(); ws=wb.active; ws.title="Clientes"
 ws.append(["Nome","Endereço","Município","Conta Contrato","Telefone"])
 for c in clientes: ws.append(c)
 arq=io.BytesIO(); wb.save(arq); arq.seek(0); arq.name=f"clientes_{numero}.xlsx"; return arq
def sem_acento(t):
 return "".join(c for c in unicodedata.normalize("NFKD",str(t)) if not unicodedata.combining(c)).lower()
def contar_xml(raiz):
 total=0
 for el in raiz.iter():
  if sem_acento(el.tag.split("}")[-1])=="instalacoes":
   total+=sum(1 for f in el.iter() if sem_acento(f.tag.split("}")[-1])=="instalacao")
 return total or sum(1 for el in raiz.iter() if sem_acento(el.tag.split("}")[-1])=="instalacao")
def equipe_mun_xml(raiz):
 equipe=municipio=estado=""
 for el in raiz.iter():
  tag=(el.tag or "").lower(); txt=(el.text or "").strip()
  if not txt: continue
  if not equipe and ("equipe" in tag or "prefixo" in tag or "turma" in tag): equipe=txt
  if not municipio and ("municipio" in tag or "cidade" in tag or tag=="mun"): municipio=txt
  if not estado and ("estado" in tag or tag=="uf"): estado=txt
 if not equipe:
  for el in raiz.iter():
   txt=(el.text or "").strip()
   if re.match(r"^MA-[A-Z]+-[A-Z0-9]+$",txt): equipe=txt; break
 if municipio and estado and estado.lower() not in municipio.lower(): municipio=f"{municipio} - {estado}"
 return equipe,municipio
_cache_mun={}
_lista_mun=[]
def municipio_coord(lat,lon):
 chave=f"{round(lat,3)},{round(lon,3)}"
 if chave in _cache_mun: return _cache_mun[chave]
 mun=""
 try:
  url=f"https://nominatim.openstreetmap.org/reverse?format=json&lat={lat}&lon={lon}&zoom=10&addressdetails=1"
  req=urllib.request.Request(url,headers={"User-Agent":"bot-expansao-noroeste/1.0"})
  with urllib.request.urlopen(req,timeout=5) as r: addr=json.loads(r.read().decode()).get("address",{})
  mun=addr.get("city") or addr.get("town") or addr.get("village") or addr.get("municipality") or addr.get("county") or ""
 except: pass
 _cache_mun[chave]=mun; return mun
def municipio_nota(d):
 if d["municipio"]: return d["municipio"]
 caminho=buscar_xml(d["nota"])
 if not caminho: return ""
 try:
  p=ET.parse(caminho).getroot().findall(".//Postes/Poste")[0].find("Ponto")
  return municipio_coord(float(p.findtext("Lat")),float(p.findtext("Long")))
 except: return ""
def mostrar_municipios(chat_id):
 global _lista_mun
 bot.send_message(chat_id,"🏙️ Procurando municípios pelas coordenadas, espera um pouquinho...")
 grupos={}
 for d in ler_programacao():
  mun=municipio_nota(d)
  if mun: grupos.setdefault(mun,[]).append(d)
 if not grupos:
  bot.send_message(chat_id,"❌ Nenhum município encontrado. Só aparece nota que tem XML com coordenada."); menu(chat_id,"Escolha outra opção:"); return
 _lista_mun=sorted(grupos)
 b=types.InlineKeyboardMarkup()
 for i,mun in enumerate(_lista_mun): b.row(types.InlineKeyboardButton(f"🏙️ {mun} ({len(grupos[mun])})",callback_data=f"mun_{i}"))
 b.row(types.InlineKeyboardButton("⬅️ Voltar",callback_data="voltar"))
 bot.send_message(chat_id,"Escolha o município:",reply_markup=b)
@bot.message_handler(commands=['start'])
def start(m): menu(m.chat.id)
@bot.message_handler(commands=['arquivos'])
def arquivos(m):
 xmls=listar_xml()
 bot.send_message(m.chat.id,f"Total XML: {len(xmls)}\n"+"\n".join(xmls[:30]))
@bot.message_handler(commands=['programacao'])
def cmd_prog(m):
 hoje=date.today(); enviar_lista(m.chat.id,f"📋 Programação de {hoje.strftime('%d/%m/%y')}",[d for d in ler_programacao() if d["inicio"] and d["fim"] and d["inicio"]<=hoje<=d["fim"]])
@bot.message_handler(commands=['nota'])
def pedir(m): bot.register_next_step_handler(bot.reply_to(m,"Informe a nota / obra:"),receber_nota)
def receber_nota(m):
 if not m.text.strip().startswith("/"): mostrar_nota(m.chat.id,m.text.strip())
def mostrar_nota(chat_id,numero):
 numero=str(numero).strip(); dados=dados_prog(numero); clientes=buscar_clientes(numero)
 if clientes and clientes[0][2] and not dados['municipio']: dados['municipio']=clientes[0][2]
 postes="MT: — | BT: — | Total: —"; qtd_xml="—"; caminho=buscar_xml(numero)
 if caminho:
  try:
   raiz=ET.parse(caminho).getroot(); trechos=raiz.findall(".//Trechos/Trecho")
   mt=len([t for t in trechos if (t.findtext("Tipotr") or "")=="PA"])
   bt=len([t for t in trechos if (t.findtext("Tipotr") or "")=="SA"])
   postes=f"MT: {mt} | BT: {bt} | Total: {len(raiz.findall('.//Postes/Poste'))}"
   qtd_xml=str(contar_xml(raiz))
   eq,mun=equipe_mun_xml(raiz)
   if eq: dados['equipe']=eq
   if mun: dados['municipio']=mun
   if not dados['municipio']:
    p=raiz.findall(".//Postes/Poste")[0].find("Ponto")
    dados['municipio']=municipio_coord(float(p.findtext("Lat")),float(p.findtext("Long")))
  except Exception as e: print(e)
 texto=f"🚧 Obra: {numero}\nEquipe: {dados['equipe']}\nNota: {numero}\nPEP: {dados['pep']}\nMunicípio: {dados['municipio']}\nObs: {dados['obs']}\nPostes: {postes}\n👥 Pedido: {len(clientes)}\n👥 Clientes projetados: {qtd_xml}\nNOTA PROJ: {numero}"
 b=types.InlineKeyboardMarkup()
 b.row(types.InlineKeyboardButton("📍 Ver no Mapa",callback_data=f"mapa_{numero}"))
 b.row(types.InlineKeyboardButton("📄 Baixar XML",callback_data=f"xmlproj_{numero}"),types.InlineKeyboardButton("📐 Baixar DWG",callback_data=f"cad_{numero}"))
 b.row(types.InlineKeyboardButton("📥 Baixar Relação de Clientes",callback_data=f"relacao_{numero}"))
 b.row(types.InlineKeyboardButton("⬅️ Voltar",callback_data="voltar"))
 bot.send_message(chat_id,texto,reply_markup=b)
@bot.callback_query_handler(func=lambda call:True)
def botoes(call):
 dados=call.data; bot.answer_callback_query(call.id); chat_id=call.message.chat.id
 if dados=="voltar": menu(chat_id); return
 if dados=="hoje":
  hoje=date.today(); enviar_lista(chat_id,f"📋 Programação de {hoje.strftime('%d/%m/%y')}",[d for d in ler_programacao() if d["inicio"] and d["fim"] and d["inicio"]<=hoje<=d["fim"]]); return
 if dados=="buscar_nota":
  bot.register_next_step_handler(bot.send_message(chat_id,"Informe a nota / obra:"),receber_nota); return
 if dados=="por_municipio": mostrar_municipios(chat_id); return
 if dados.startswith("mun_"):
  mun=_lista_mun[int(dados.split("_")[1])]
  enviar_lista(chat_id,f"🏙️ Município: {mun}",[d for d in ler_programacao() if municipio_nota(d)==mun]); return
 numero=dados.split("_")[-1]
 if dados.startswith("nota_"): mostrar_nota(chat_id,numero)
 elif dados.startswith("mapa_"):
  caminho=buscar_xml(numero)
  if not caminho: bot.send_message(chat_id,"❌ Sem XML ainda, sem mapa."); return
  try:
   p=ET.parse(caminho).getroot().findall(".//Postes/Poste")[0].find("Ponto")
   bot.send_location(chat_id,float(p.findtext("Lat")),float(p.findtext("Long")))
  except Exception as e: bot.send_message(chat_id,f"Não consegui abrir o mapa: {e}")
 elif dados.startswith("xmlproj_"):
  caminho=buscar_xml(numero)
  if caminho:
   with open(caminho,"rb") as f: bot.send_document(chat_id,f,caption=f"📄 XML PROJ - Obra {numero}")
  else: bot.send_message(chat_id,"❌ XML ainda não enviado.")
 elif dados.startswith("cad_"):
  achados=[c for c in glob.glob("**/*",recursive=True) if c.lower().endswith(".dwg") and numero.lstrip("0") in os.path.basename(c)]
  if achados:
   with open(achados[0],"rb") as f: bot.send_document(chat_id,f,caption=f"CAD - Obra {numero}")
  else: bot.send_message(chat_id,"❌ CAD não encontrado.")
 elif dados.startswith("relacao_"):
  clientes=buscar_clientes(numero)
  if not clientes: bot.send_message(chat_id,f"❌ Nenhum cliente na coluna AZ para a nota {numero}.")
  else: bot.send_document(chat_id,gerar_excel(numero,clientes),caption=f"📥 Relação de Clientes - Obra {numero}\nTotal: {len(clientes)} clientes")
if __name__=="__main__":
 threading.Thread(target=lambda:app.run(host="0.0.0.0",port=int(os.environ.get("PORT",10000)))).start()
 bot.infinity_polling()
