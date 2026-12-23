import os, glob, threading, re, io, unicodedata, time
import xml.etree.ElementTree as ET
import telebot
from telebot import types
from flask import Flask
from PIL import Image, ImageDraw, ImageFont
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
def e_de_hoje(d,hoje):
 # Igual da manha: sem data = mostra tambem, com data = so se hoje estiver entre inicio e fim
 if not d["inicio"] or not d["fim"]:
  return True
 return d["inicio"]<=hoje<=d["fim"]
_cache_prog=None; _cache_prog_tempo=0
def ler_programacao():
 global _cache_prog,_cache_prog_tempo
 if _cache_prog is not None and time.time()-_cache_prog_tempo<300:
  return _cache_prog
 ws=load_workbook(ARQUIVO,data_only=True).active
 cab=[str(c.value).strip() if c.value is not None else "" for c in next(ws.iter_rows(min_row=1,max_row=1))]
 idx={n:i for i,n in enumerate(cab) if n}; linhas=[]
 for linha in ws.iter_rows(min_row=2,values_only=True):
  def pega(nome):
   i=idx.get(nome)
   if i is None or i>=len(linha) or linha[i] is None: return ""
   return limpar(linha[i]) if nome=="apptnumber" else str(linha[i]).strip()
  equipe=next((pega(n) for n in ["Equipe","EQUIPE","equipe","EQ_Equipe"] if pega(n)),pega("external_id"))
  mun=next((pega(n) for n in ["Municipio","MUNICIPIO","Município","EQ_Municipio","Cidade"] if pega(n)),"")
  ini=fim=None
  if len(linha)>10 and linha[10]: ini=linha[10].date() if isinstance(linha[10],datetime) else entender_data(linha[10])
  if len(linha)>11 and linha[11]: fim=linha[11].date() if isinstance(linha[11],datetime) else entender_data(linha[11])
  linhas.append({"id":pega("external_id"),"nota":pega("apptnumber"),"pep":pega("EQ_GI_obr_pep"),"obs":pega("EQ_ObservacaoCriacao"),"equipe":equipe,"municipio":mun,"inicio":ini,"fim":fim or ini})
 _cache_prog=linhas; _cache_prog_tempo=time.time()
 return linhas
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
_cache_xml=None; _cache_xml_tempo=0
def listar_xml():
 global _cache_xml,_cache_xml_tempo
 if _cache_xml is not None and time.time()-_cache_xml_tempo<300:
  return _cache_xml
 _cache_xml=sorted(set(c for c in glob.glob("**/*.xml",recursive=True) if c.lower().endswith(".xml")))
 _cache_xml_tempo=time.time()
 return _cache_xml
def buscar_xml(numero):
 n=str(numero).strip().lstrip("0")
 for c in listar_xml():
  if n in os.path.basename(c):
   return c
 for c in listar_xml():
  try:
   nome=ET.parse(c).getroot().findtext("Nome") or ""
   if n in nome.lstrip("0"):
    return c
  except: pass
 return None
def _xlsx_base():
 out=[]
 for c in glob.glob("*.xlsx"):
  if "programacao" in c.lower(): continue
  if c.lower().startswith("clientes_"): continue
  out.append(c)
 return out
def buscar_clientes(numero):
 numero=str(numero).strip().lstrip("0"); clientes=[]
 for caminho in _xlsx_base():
  try: wb=load_workbook(caminho,read_only=True,data_only=True)
  except: continue
  for ws in wb.worksheets:
   try:
    ws.reset_dimensions()
    for linha in ws.iter_rows(min_row=2,values_only=True):
     if not linha or len(linha)<=51 or linha[51] in (None,""): continue
     try:
      if re.sub(r"\D","",str(linha[51]).split(".")[0]).lstrip("0")!=numero: continue
     except: continue
     def pega(i): return limpar(linha[i]).strip() if i<len(linha) and linha[i] not in (None,"") else ""
     clientes.append([pega(24),pega(15),pega(13),pega(19),pega(80)])
     if len(clientes)>=200: return clientes
   except: continue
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
_mapa_mun_clientes=None
def carregar_mapa_mun_clientes():
 global _mapa_mun_clientes
 if _mapa_mun_clientes is not None: return _mapa_mun_clientes
 mapa={}
 for caminho in _xlsx_base():
  try: wb=load_workbook(caminho,read_only=True,data_only=True)
  except: continue
  for ws in wb.worksheets:
   ws.reset_dimensions()
   try:
    for linha in ws.iter_rows(min_row=2,values_only=True):
     if not linha or len(linha)<=51 or linha[51] in (None,""): continue
     nota=re.sub(r"\D","",str(linha[51]).split(".")[0]).lstrip("0")
     if not nota or nota in mapa: continue
     mun=str(linha[13]).strip() if len(linha)>13 and linha[13] not in (None,"") else ""
     if mun: mapa[nota]=mun
   except: pass
 _mapa_mun_clientes=mapa
 return mapa
def municipio_rapido(d, mapa=None):
 if d.get("municipio"): return d["municipio"]
 if mapa is None: mapa=carregar_mapa_mun_clientes()
 return mapa.get(str(d.get("nota","")).strip().lstrip("0"),"")
def municipio_final(d):
 mun=municipio_rapido(d)
 if mun: return mun
 try:
  caminho=buscar_xml(str(d.get("nota","")).strip().lstrip("0"))
  if caminho:
   eq,mun_xml=equipe_mun_xml(ET.parse(caminho).getroot())
   if mun_xml: return mun_xml
 except: pass
 return ""
_lista_mun=[]
_grupos_mun={}
def mostrar_municipios(chat_id):
 global _lista_mun, _grupos_mun
 bot.send_message(chat_id,"🏙️ Buscando municípios de hoje...")
 hoje=date.today()
 prog=[d for d in ler_programacao() if e_de_hoje(d,hoje)]
 mapa=carregar_mapa_mun_clientes()
 grupos={}
 for d in prog:
  mun=municipio_rapido(d, mapa)
  if mun: grupos.setdefault(mun,[]).append(d)
 if not grupos:
  bot.send_message(chat_id,"❌ Nenhum município com programação hoje."); menu(chat_id,"Escolha outra opção:"); return
 _lista_mun=sorted(grupos); _grupos_mun=grupos
 b=types.InlineKeyboardMarkup()
 for i,mun in enumerate(_lista_mun): b.row(types.InlineKeyboardButton(f"🏙️ {mun} ({len(grupos[mun])})",callback_data=f"mun_{i}"))
 b.row(types.InlineKeyboardButton("⬅️ Voltar",callback_data="voltar"))
 bot.send_message(chat_id,"Escolha o município de hoje:",reply_markup=b)
@bot.message_handler(commands=['start'])
def start(m): menu(m.chat.id)
@bot.message_handler(commands=['arquivos'])
def arquivos(m):
 xmls=listar_xml()
 bot.send_message(m.chat.id,f"Total XML: {len(xmls)}\n"+"\n".join(xmls[:30]))
@bot.message_handler(commands=['programacao'])
def cmd_prog(m):
 hoje=date.today(); enviar_lista(m.chat.id,f"📋 Programação de {hoje.strftime('%d/%m/%y')}",[d for d in ler_programacao() if e_de_hoje(d,hoje)])
@bot.message_handler(commands=['nota'])
def pedir(m): bot.register_next_step_handler(bot.reply_to(m,"Informe a nota / obra:"),receber_nota)
def receber_nota(m):
 if m.text and not m.text.strip().startswith("/"): mostrar_nota(m.chat.id,m.text.strip())
def gerar_card(numero, dados, postes, qtd_clientes, qtd_xml):
    import textwrap
    W, H = 1100, 900
    card = Image.new("RGB", (W, H), (255, 255, 255))
    d = ImageDraw.Draw(card)
    VERDE = (0, 150, 80)
    d.rounded_rectangle([0, 0, W, 150], radius=20, fill=VERDE)
    d.rectangle([0, 120, W, 150], fill=VERDE)
    try:
        f = ImageFont.truetype("DejaVuSans-Bold.ttf", 42)
        fb = ImageFont.truetype("DejaVuSans-Bold.ttf", 48)
        fs = ImageFont.truetype("DejaVuSans-Bold.ttf", 38)
    except:
        f = fb = fs = ImageFont.load_default()
    d.text((36, 48), f"OBRA {numero}", fill=(255, 255, 255), font=fb)
    linhas = [
        (f"PEP: {dados['pep']}", f),
        (f"Municipio: {dados['municipio']}", f),
        (f"Obs: {dados['obs']}", fs),
        (f"Postes: {postes}", f),
        (f"Pedido: {qtd_clientes}", f),
        (f"Clientes projetados: {qtd_xml}", f),
    ]
    y = 190
    for texto, fonte in linhas:
        for parte in textwrap.wrap(texto, width=42) or [""]:
            d.text((36, y), parte, fill=(0, 0, 0), font=fonte)
            y += 62
        y += 8
    try:
        munck = Image.open("munck.png").convert("RGBA")
        munck.thumbnail((480, 380))
        card.paste(munck, (W - munck.width - 20, H - munck.height - 20), munck)
    except Exception as e:
        print("Sem munck.png:", e)
    arq = io.BytesIO()
    card.save(arq, format="PNG")
    arq.seek(0)
    arq.name = f"obra_{numero}.png"
    return arq
def mostrar_nota(chat_id, numero):
    numero = str(numero).strip()
    todas = [d for d in ler_programacao() if d["nota"].lstrip("0") == numero.lstrip("0")]
    if not todas:
        todas = [dados_prog(numero)]
    dados = todas[0]
    clientes = buscar_clientes(numero)
    if clientes and clientes[0][2] and not dados['municipio']:
        dados['municipio'] = clientes[0][2]
    postes = "MT: — | BT: — | Total: —"
    qtd_xml = "—"
    caminho = buscar_xml(numero)
    if caminho:
        try:
            raiz = ET.parse(caminho).getroot()
            trechos = raiz.findall(".//Trechos/Trecho")
            try:
                postes_todos = raiz.findall('.//Postes/Poste')
                id_para_poste = {}
                for p in postes_todos:
                    pid = None
                    for campo in ["Id","ID","Codigo","Cod","Numero","Num"]:
                        v = p.findtext(campo)
                        if v:
                            pid = v.strip()
                            break
                    if pid:
                        id_para_poste[pid] = p
                def eh_proj(p):
                    try:
                        txt_p = " ".join([(c.text or "") for c in list(p.iter())]).upper()
                    except:
                        txt_p = ""
                    return "EXISTENTE" not in txt_p
                postes_mt = set()
                postes_bt = set()
                for t in trechos:
                    tipo = (t.findtext("Tipotr") or "").strip().upper()
                    ids = []
                    for campo in ["PosteInicio","PosteFim","PosteIni","Poste1","Poste2","IdPosteInicio","IdPosteFim","IdPoste1","IdPoste2"]:
                        v = t.findtext(campo)
                        if v:
                            ids.append(v.strip())
                    if not ids:
                        continue
                    ids_proj = []
                    for pid in ids:
                        p_elem = id_para_poste.get(pid)
                        if p_elem is None:
                            ids_proj.append(pid)
                        elif eh_proj(p_elem):
                            ids_proj.append(pid)
                    if not ids_proj:
                        continue
                    if tipo == "PA":
                        postes_mt.update(ids_proj)
                    elif tipo == "SA":
                        postes_bt.update(ids_proj)
                mt = len(postes_mt)
                bt = len(postes_bt)
                total = len(postes_mt | postes_bt)
                if total == 0:
                    total = len([p for p in postes_todos if eh_proj(p)])
                    mt = total
                    bt = 0
                postes = f"MT: {mt} | BT: {bt} | Total: {total}"
            except Exception as e:
                print("erro postes:", e)
                mt = len([t for t in trechos if (t.findtext("Tipotr") or "") == "PA"])
                bt = len([t for t in trechos if (t.findtext("Tipotr") or "") == "SA"])
                postes = f"MT: {mt} | BT: {bt} | Total: {len(raiz.findall('.//Postes/Poste'))}"
            qtd_xml = str(contar_xml(raiz))
            eq, mun = equipe_mun_xml(raiz)
            if mun: dados['municipio'] = mun
        except Exception as e:
            print(e)
    else:
        bot.send_message(chat_id, f"⚠️ XML da nota {numero} não encontrado.")
    foto = gerar_card(numero, dados, postes, len(clientes), qtd_xml)
    b = types.InlineKeyboardMarkup()
    b.row(types.InlineKeyboardButton("📍 Ver no Mapa", callback_data=f"mapa_{numero}"))
    b.row(types.InlineKeyboardButton("📄 Baixar XML", callback_data=f"xmlproj_{numero}"),
          types.InlineKeyboardButton("📐 Baixar DWG", callback_data=f"cad_{numero}"))
    b.row(types.InlineKeyboardButton("📥 Baixar Relação de Clientes", callback_data=f"relacao_{numero}"))
    b.row(types.InlineKeyboardButton("⬅️ Voltar", callback_data="voltar"))
    bot.send_photo(chat_id, foto, reply_markup=b)
@bot.callback_query_handler(func=lambda call:True)
def botoes(call):
 dados=call.data; bot.answer_callback_query(call.id); chat_id=call.message.chat.id
 if dados=="voltar": menu(chat_id); return
 if dados=="hoje":
  hoje=date.today(); enviar_lista(chat_id,f"📋 Programação de {hoje.strftime('%d/%m/%y')}",[d for d in ler_programacao() if e_de_hoje(d,hoje)]); return
 if dados=="buscar_nota":
  bot.register_next_step_handler(bot.send_message(chat_id,"Informe a nota / obra:"),receber_nota); return
 if dados=="por_municipio": mostrar_municipios(chat_id); return
 if dados.startswith("mun_"):
  try: mun=_lista_mun[int(dados.split("_")[1])]
  except: bot.send_message(chat_id,"Lista expirou, clica em Por Município de novo."); return
  enviar_lista(chat_id,f"🏙️ Município: {mun}",_grupos_mun.get(mun,[])); return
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
  achados=[c for c in glob.glob("**/*.dwg",recursive=True) if numero.lstrip("0") in os.path.basename(c)]
  if achados:
   with open(achados[0],"rb") as f: bot.send_document(chat_id,f,caption=f"CAD - Obra {numero}")
  else: bot.send_message(chat_id,"❌ CAD não encontrado.")
 elif dados.startswith("relacao_"):
  clientes=buscar_clientes(numero)
  if not clientes: bot.send_message(chat_id,f"❌ Nenhum cliente na coluna AZ para a nota {numero}.")
  else: bot.send_document(chat_id,gerar_excel(numero,clientes),caption=f"📥 Relação de Clientes - Obra {numero}\nTotal: {len(clientes)} clientes")
if __name__=="__main__":
 threading.Thread(target=lambda:app.run(host="0.0.0.0",port=int(os.environ.get("PORT",10000)))).start()
 bot.infinity_polling(skip_pending=True, timeout=20, long_polling_timeout=20)
