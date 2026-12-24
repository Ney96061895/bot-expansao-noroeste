import os
import glob
import threading
import re
import io
import unicodedata
import time
import logging
import xml.etree.ElementTree as ET
from collections import defaultdict
from datetime import datetime, date
from functools import lru_cache

import telebot
from telebot import types
from flask import Flask
from PIL import Image, ImageDraw, ImageFont
from openpyxl import load_workbook, Workbook

TOKEN = os.getenv('BOT_TOKEN') or os.getenv('TOKEN')
if not TOKEN:
    raise RuntimeError('Configure BOT_TOKEN ou TOKEN nas variaveis de ambiente.')
bot = telebot.TeleBot(TOKEN)
app = Flask(__name__)
ARQUIVO = 'programacao.xlsx'
log = logging.getLogger(__name__)

@app.route('/')
def home():
    return 'Bot online!'


def entender_data(t):
    if isinstance(t, datetime):
        return t.date()
    if isinstance(t, date):
        return t
    for f in ('%d/%m/%y', '%d/%m/%Y', '%d-%m-%y', '%d-%m-%Y', '%Y/%m/%d', '%Y-%m-%d'):
        try:
            return datetime.strptime(str(t).strip(), f).date()
        except (ValueError, TypeError):
            pass
    return None


def limpar(v):
    return str(int(v)) if isinstance(v, float) and v.is_integer() else str(v)


def chave_nota(v):
    return str(v).strip().lstrip('0') or '0'


def menu(chat_id, texto='👋 Olá!\n🔴 <b>BEM VINDO AO BOT\nDA EXPANSÃO NOROESTE</b>\nEscolha uma opção:'):
    b = types.InlineKeyboardMarkup()
    b.row(types.InlineKeyboardButton('📋 Programação de Hoje', callback_data='hoje'))
    b.row(types.InlineKeyboardButton('🔍 Buscar Nota', callback_data='buscar_nota'))
    b.row(types.InlineKeyboardButton('🏙️ Por Município', callback_data='por_municipio'))
    bot.send_message(chat_id, texto, reply_markup=b, parse_mode='HTML')


def assinatura(path):
    try:
        s = os.stat(path)
        return (s.st_mtime_ns, s.st_size)
    except OSError:
        return None


# Cache com invalidacao por alteracao do arquivo; protege leituras concorrentes.
_lock_prog = threading.RLock()
_prog_sig = None
_prog_linhas = None


def ler_programacao():
    global _prog_sig, _prog_linhas
    sig = assinatura(ARQUIVO)
    with _lock_prog:
        if _prog_linhas is not None and sig == _prog_sig:
            return _prog_linhas
        if sig is None:
            raise FileNotFoundError(f'Arquivo nao encontrado: {ARQUIVO}')
        wb = load_workbook(ARQUIVO, read_only=True, data_only=True)
        try:
            ws = wb.active
            linhas_iter = ws.iter_rows(values_only=True)
            cab = [str(c).strip() if c is not None else '' for c in next(linhas_iter, ())]
            idx = {n: i for i, n in enumerate(cab) if n}
            linhas = []
            for linha in linhas_iter:
                def pega(nome):
                    i = idx.get(nome)
                    if i is None or i >= len(linha) or linha[i] is None:
                        return ''
                    return limpar(linha[i]) if nome == 'apptnumber' else str(linha[i]).strip()
                equipe = next((pega(n) for n in ('Equipe', 'EQUIPE', 'equipe', 'EQ_Equipe') if pega(n)), pega('external_id'))
                mun = next((pega(n) for n in ('Municipio', 'MUNICIPIO', 'Município', 'EQ_Municipio', 'Cidade') if pega(n)), '')
                ini = entender_data(linha[10]) if len(linha) > 10 and linha[10] else None
                fim = entender_data(linha[11]) if len(linha) > 11 and linha[11] else None
                linhas.append({'id': pega('external_id'), 'nota': pega('apptnumber'), 'pep': pega('EQ_GI_obr_pep'), 'obs': pega('EQ_ObservacaoCriacao'), 'equipe': equipe, 'municipio': mun, 'inicio': ini, 'fim': fim or ini})
        finally:
            wb.close()
        _prog_sig, _prog_linhas = sig, linhas
        return linhas


def dados_prog(numero):
    for d in ler_programacao():
        if chave_nota(d['nota']) == chave_nota(numero):
            return d.copy()
    return {'equipe': '', 'municipio': '', 'pep': '', 'obs': '', 'id': '', 'nota': numero}


def enviar_lista(chat_id, titulo, lista):
    if not lista:
        bot.send_message(chat_id, 'Nenhuma programação encontrada 😕')
        menu(chat_id, 'Escolha outra opção:')
        return
    b = types.InlineKeyboardMarkup()
    for d in lista:
        b.row(types.InlineKeyboardButton(f"Nota {d['nota']}", callback_data=f"nota_{d['nota']}"))
    b.row(types.InlineKeyboardButton('⬅️ Voltar', callback_data='voltar'))
    # Telegram limita o texto de cada mensagem; divide a lista em blocos.
    cab = f'{titulo} - Total: {len(lista)}\n\n'
    partes = [f"🆔 ID: {d['id']}\n🔹 Nota: {d['nota']}\n🏗️ Pep: {d['pep']}\n📝 Obs: {d['obs']}" for d in lista]
    bloco = cab
    for p in partes:
        item = p + '\n\n---\n\n'
        if len(bloco) + len(item) > 3800:
            bot.send_message(chat_id, bloco)
            bloco = ''
        bloco += item
    bot.send_message(chat_id, bloco or cab, reply_markup=b)


# Indice de arquivos: uma varredura por intervalo curto, sem varrer a cada clique.
_lock_files = threading.RLock()
_files_at = 0.0
_xml_files = []
_dwg_files = []
_client_files = []
_xml_path = {}
_dwg_path = {}
_XML_INDEX_TTL = 60  # segundos: detecta arquivos novos/substituidos


def arquivos_indexados():
    global _files_at, _xml_files, _dwg_files, _client_files, _xml_path, _dwg_path
    with _lock_files:
        if time.monotonic() - _files_at < _XML_INDEX_TTL:
            return
        xmls, dwgs, xlsxs = [], [], []
        for raiz, _, arquivos in os.walk('.'):
            for nome in arquivos:
                path = os.path.join(raiz, nome)
                ext = os.path.splitext(nome)[1].lower()
                if ext == '.xml':
                    xmls.append(path)
                elif ext == '.dwg':
                    dwgs.append(path)
                elif ext == '.xlsx' and not nome.startswith('~$') and 'programacao' not in path.lower():
                    xlsxs.append(path)
        xmls.sort(); dwgs.sort(); xlsxs.sort()
        if xmls != _xml_files:
            _xml_path = {}
        if dwgs != _dwg_files:
            _dwg_path = {}
        _xml_files, _dwg_files, _client_files = xmls, dwgs, xlsxs
        _files_at = time.monotonic()


def listar_xml():
    arquivos_indexados()
    with _lock_files:
        return list(_xml_files)


def buscar_xml(numero):
    n = chave_nota(numero)
    arquivos_indexados()
    with _lock_files:
        anterior = _xml_path.get(n)
        if anterior and os.path.isfile(anterior):
            return anterior
        arquivos = list(_xml_files)
    for c in arquivos:
        # Evita coincidencia de notas como 123 dentro de 1234.
        nome = os.path.splitext(os.path.basename(c))[0]
        numeros = re.findall(r'\d+', nome)
        if any(chave_nota(x) == n for x in numeros):
            with _lock_files:
                _xml_path[n] = c
            return c
    # Fallback para XMLs cujo nome nao contem a nota.
    for c in arquivos:
        try:
            nome = ET.parse(c).getroot().findtext('Nome') or ''
            numeros = re.findall(r'\d+', nome)
            if any(chave_nota(x) == n for x in numeros):
                with _lock_files:
                    _xml_path[n] = c
                return c
        except (ET.ParseError, OSError):
            continue
    return None


def buscar_dwg(numero):
    n = chave_nota(numero)
    arquivos_indexados()
    with _lock_files:
        anterior = _dwg_path.get(n)
        if anterior and os.path.isfile(anterior):
            return anterior
        arquivos = list(_dwg_files)
    for c in arquivos:
        numeros = re.findall(r'\d+', os.path.splitext(os.path.basename(c))[0])
        if any(chave_nota(x) == n for x in numeros):
            with _lock_files:
                _dwg_path[n] = c
            return c
    return None


# Um unico indice atende a busca de clientes e o mapa de municipios.
_lock_clientes = threading.RLock()
_clientes_sig = None
_clientes_por_nota = {}
_municipios_por_nota = {}


def carregar_indice_clientes():
    global _clientes_sig, _clientes_por_nota, _municipios_por_nota
    arquivos_indexados()
    with _lock_files:
        arqs = list(_client_files)
    sig = tuple((c, assinatura(c)) for c in arqs)
    with _lock_clientes:
        if sig == _clientes_sig:
            return
        clientes = defaultdict(list)
        mapa = {}
        # Mantem a regra original: para cada nota, usar a primeira planilha/aba encontrada.
        origem = {}
        for caminho in arqs:
            try:
                wb = load_workbook(caminho, read_only=True, data_only=True)
            except Exception as e:
                log.warning('Nao foi possivel abrir %s: %s', caminho, e)
                continue
            try:
                for ws in wb.worksheets:
                    ws.reset_dimensions()
                    try:
                        for linha in ws.iter_rows(min_row=2, values_only=True):
                            if not linha or len(linha) <= 51 or linha[51] in (None, ''):
                                continue
                            nota = re.sub(r'\D', '', str(linha[51]).split('.')[0]).lstrip('0')
                            if not nota:
                                continue
                            if nota not in mapa and len(linha) > 13 and linha[13] not in (None, ''):
                                mapa[nota] = str(linha[13]).strip()
                            chave_origem = (caminho, ws.title)
                            if nota in origem and origem[nota] != chave_origem:
                                continue
                            origem.setdefault(nota, chave_origem)
                            def pega(i):
                                return limpar(linha[i]).strip() if i < len(linha) and linha[i] not in (None, '') else ''
                            clientes[nota].append([pega(24), pega(15), pega(13), pega(19), pega(80)])
                    except Exception as e:
                        log.warning('Erro na aba %s de %s: %s', ws.title, caminho, e)
            finally:
                wb.close()
        _clientes_por_nota = dict(clientes)
        _municipios_por_nota = mapa
        _clientes_sig = sig


def buscar_clientes(numero):
    carregar_indice_clientes()
    with _lock_clientes:
        return list(_clientes_por_nota.get(chave_nota(numero), []))


def carregar_mapa_mun_clientes():
    carregar_indice_clientes()
    with _lock_clientes:
        return dict(_municipios_por_nota)


def gerar_excel(numero, clientes):
    wb = Workbook()
    ws = wb.active
    ws.title = 'Clientes'
    ws.append(['Nome', 'Endereço', 'Município', 'Conta Contrato', 'Telefone'])
    for c in clientes:
        ws.append(c)
    arq = io.BytesIO()
    wb.save(arq)
    arq.seek(0)
    arq.name = f'clientes_{numero}.xlsx'
    return arq


def sem_acento(t):
    return ''.join(c for c in unicodedata.normalize('NFKD', str(t)) if not unicodedata.combining(c)).lower()


def contar_xml(raiz):
    return sum(1 for el in raiz.iter() if sem_acento(el.tag.split('}')[-1]) == 'instalacao')


def contar_postes_projetados(raiz):
    # No XML validado, Tipo=P e projetado e Tipo=E e existente.
    return sum(1 for p in raiz.findall('.//Postes/Poste') if (p.findtext('Tipo') or '').strip().upper() == 'P')


def equipe_mun_xml(raiz):
    equipe = municipio = estado = ''
    for el in raiz.iter():
        tag = (el.tag or '').lower()
        txt = (el.text or '').strip()
        if not txt:
            continue
        if not equipe and ('equipe' in tag or 'prefixo' in tag or 'turma' in tag):
            equipe = txt
        if not municipio and ('municipio' in tag or 'cidade' in tag or tag == 'mun'):
            municipio = txt
        if not estado and ('estado' in tag or tag == 'uf'):
            estado = txt
    if not equipe:
        for el in raiz.iter():
            txt = (el.text or '').strip()
            if re.match(r'^MA-[A-Z]+-[A-Z0-9]+$', txt):
                equipe = txt
                break
    if municipio and estado and estado.lower() not in municipio.lower():
        municipio = f'{municipio} - {estado}'
    return equipe, municipio


def municipio_rapido(d, mapa=None):
    if d.get('municipio'):
        return d['municipio']
    if mapa is None:
        mapa = carregar_mapa_mun_clientes()
    return mapa.get(chave_nota(d.get('nota', '')), '')


def municipio_final(d):
    mun = municipio_rapido(d)
    if mun:
        return mun
    try:
        caminho = buscar_xml(d.get('nota', ''))
        if caminho:
            _, mun_xml = equipe_mun_xml(ET.parse(caminho).getroot())
            return mun_xml
    except Exception:
        log.exception('Falha ao buscar municipio no XML')
    return ''


_lock_mun = threading.RLock()
_grupos_mun = {}
_lista_mun = []


def mostrar_municipios(chat_id):
    global _lista_mun, _grupos_mun
    bot.send_message(chat_id, '🏙️ Buscando municípios de hoje...')
    hoje = date.today()
    prog = [d for d in ler_programacao() if d['inicio'] and d['fim'] and d['inicio'] <= hoje <= d['fim']]
    mapa = carregar_mapa_mun_clientes()
    grupos = {}
    for d in prog:
        mun = municipio_rapido(d, mapa)
        if mun:
            grupos.setdefault(mun, []).append(d)
    if not grupos:
        bot.send_message(chat_id, '❌ Nenhum município com programação hoje.')
        menu(chat_id, 'Escolha outra opção:')
        return
    with _lock_mun:
        _lista_mun = sorted(grupos)
        _grupos_mun = grupos
        nomes = list(_lista_mun)
    b = types.InlineKeyboardMarkup()
    for i, mun in enumerate(nomes):
        b.row(types.InlineKeyboardButton(f'🏙️ {mun} ({len(grupos[mun])})', callback_data=f'mun_{i}'))
    b.row(types.InlineKeyboardButton('⬅️ Voltar', callback_data='voltar'))
    bot.send_message(chat_id, 'Escolha o município de hoje:', reply_markup=b)


@bot.message_handler(commands=['start'])
def start(m):
    menu(m.chat.id)


@bot.message_handler(commands=['arquivos'])
def arquivos(m):
    xmls = listar_xml()
    bot.send_message(m.chat.id, f'Total XML: {len(xmls)}\n' + '\n'.join(xmls[:30]))


@bot.message_handler(commands=['programacao'])
def cmd_prog(m):
    hoje = date.today()
    enviar_lista(m.chat.id, f"📋 Programação de {hoje.strftime('%d/%m/%y')}", [d for d in ler_programacao() if d['inicio'] and d['fim'] and d['inicio'] <= hoje <= d['fim']])


@bot.message_handler(commands=['nota'])
def pedir(m):
    bot.register_next_step_handler(bot.reply_to(m, 'Informe a nota / obra:'), receber_nota)


def receber_nota(m):
    if m.text and not m.text.strip().startswith('/'):
        mostrar_nota(m.chat.id, m.text.strip())


def gerar_card(numero, dados, postes, qtd_clientes, qtd_xml):
    import textwrap
    W, H = 1100, 900
    card = Image.new('RGB', (W, H), (255, 255, 255))
    d = ImageDraw.Draw(card)
    VERDE = (0, 150, 80)
    d.rounded_rectangle([0, 0, W, 150], radius=20, fill=VERDE)
    d.rectangle([0, 120, W, 150], fill=VERDE)
    try:
        f = ImageFont.truetype('DejaVuSans-Bold.ttf', 42)
        fb = ImageFont.truetype('DejaVuSans-Bold.ttf', 48)
        fs = ImageFont.truetype('DejaVuSans-Bold.ttf', 38)
    except OSError:
        f = fb = fs = ImageFont.load_default()
    d.text((36, 48), f'OBRA {numero}', fill=(255, 255, 255), font=fb)
    linhas = [
        (f"PEP: {dados['pep']}", f),
        (f"Municipio: {dados['municipio']}", f),
        (f"Obs: {dados['obs']}", fs),
        (f'Postes projetados: {postes}', f),
        (f'Pedido: {qtd_clientes}', f),
        (f'Clientes projetados: {qtd_xml}', f),
    ]
    y = 190
    for texto, fonte in linhas:
        for parte in textwrap.wrap(texto, width=42) or ['']:
            d.text((36, y), parte, fill=(0, 0, 0), font=fonte)
            y += 62
        y += 8
    try:
        munck = Image.open('munck.png').convert('RGBA')
        munck.thumbnail((480, 380))
        card.paste(munck, (W - munck.width - 20, H - munck.height - 20), munck)
        munck.close()
    except Exception as e:
        log.info('Sem munck.png: %s', e)
    arq = io.BytesIO()
    card.save(arq, format='PNG')
    arq.seek(0)
    arq.name = f'obra_{numero}.png'
    return arq


# XML parseado apenas quando muda o arquivo, inclusive para mapa e card.
@lru_cache(maxsize=128)
def _xml_resumo_cache(caminho, sig):
    raiz = ET.parse(caminho).getroot()
    postes = contar_postes_projetados(raiz)
    qtd_xml = contar_xml(raiz)
    eq, mun = equipe_mun_xml(raiz)
    primeiro = raiz.find('.//Postes/Poste/Ponto')
    coords = None
    if primeiro is not None:
        try:
            coords = (float(primeiro.findtext('Lat')), float(primeiro.findtext('Long')))
        except (TypeError, ValueError):
            pass
    return postes, qtd_xml, eq, mun, coords


def resumo_xml(caminho):
    return _xml_resumo_cache(caminho, assinatura(caminho))


def mostrar_nota(chat_id, numero):
    numero = str(numero).strip()
    todas = [d for d in ler_programacao() if chave_nota(d['nota']) == chave_nota(numero)]
    dados = todas[0].copy() if todas else dados_prog(numero)
    if not dados['municipio']:
        dados['municipio'] = municipio_rapido(dados)
    clientes = buscar_clientes(numero)
    if clientes and clientes[0][2] and not dados['municipio']:
        dados['municipio'] = clientes[0][2]
    postes = '—'
    qtd_xml = '—'
    caminho = buscar_xml(numero)
    if caminho:
        try:
            postes, qtd_xml, eq, mun, _ = resumo_xml(caminho)
            if mun:
                dados['municipio'] = mun
        except Exception:
            log.exception('Falha ao ler XML da obra %s', numero)
    foto = gerar_card(numero, dados, postes, len(clientes), qtd_xml)
    b = types.InlineKeyboardMarkup()
    b.row(types.InlineKeyboardButton('📍 Ver no Mapa', callback_data=f'mapa_{numero}'))
    b.row(types.InlineKeyboardButton('📄 Baixar XML', callback_data=f'xmlproj_{numero}'), types.InlineKeyboardButton('📐 Baixar DWG', callback_data=f'cad_{numero}'))
    b.row(types.InlineKeyboardButton('📥 Baixar Relação de Clientes', callback_data=f'relacao_{numero}'))
    b.row(types.InlineKeyboardButton('⬅️ Voltar', callback_data='voltar'))
    bot.send_photo(chat_id, foto, reply_markup=b)


@bot.callback_query_handler(func=lambda call: True)
def botoes(call):
    dados = call.data
    bot.answer_callback_query(call.id)
    chat_id = call.message.chat.id
    if dados == 'voltar':
        menu(chat_id)
        return
    if dados == 'hoje':
        hoje = date.today()
        enviar_lista(chat_id, f"📋 Programação de {hoje.strftime('%d/%m/%y')}", [d for d in ler_programacao() if d['inicio'] and d['fim'] and d['inicio'] <= hoje <= d['fim']])
        return
    if dados == 'buscar_nota':
        bot.register_next_step_handler(bot.send_message(chat_id, 'Informe a nota / obra:'), receber_nota)
        return
    if dados == 'por_municipio':
        mostrar_municipios(chat_id)
        return
    if dados.startswith('mun_'):
        try:
            with _lock_mun:
                mun = _lista_mun[int(dados.split('_')[1])]
                grupo = list(_grupos_mun.get(mun, []))
        except (IndexError, ValueError):
            bot.send_message(chat_id, 'Lista expirou, clica em Por Município de novo.')
            return
        enviar_lista(chat_id, f'🏙️ Município: {mun}', grupo)
        return
    numero = dados.split('_')[-1]
    if dados.startswith('nota_'):
        mostrar_nota(chat_id, numero)
    elif dados.startswith('mapa_'):
        caminho = buscar_xml(numero)
        if not caminho:
            bot.send_message(chat_id, '❌ Sem XML ainda, sem mapa.')
            return
        try:
            coords = resumo_xml(caminho)[4]
            if coords is None:
                raise ValueError('Coordenadas nao encontradas')
            bot.send_location(chat_id, *coords)
        except Exception as e:
            bot.send_message(chat_id, f'Não consegui abrir o mapa: {e}')
    elif dados.startswith('xmlproj_'):
        caminho = buscar_xml(numero)
        if caminho:
            with open(caminho, 'rb') as f:
                bot.send_document(chat_id, f, caption=f'📄 XML PROJ - Obra {numero}')
        else:
            bot.send_message(chat_id, '❌ XML ainda não enviado.')
    elif dados.startswith('cad_'):
        caminho = buscar_dwg(numero)
        if caminho:
            with open(caminho, 'rb') as f:
                bot.send_document(chat_id, f, caption=f'CAD - Obra {numero}')
        else:
            bot.send_message(chat_id, '❌ CAD não encontrado.')
    elif dados.startswith('relacao_'):
        clientes = buscar_clientes(numero)
        if not clientes:
            bot.send_message(chat_id, f'❌ Nenhum cliente na coluna AZ para a nota {numero}.')
        else:
            bot.send_document(chat_id, gerar_excel(numero, clientes), caption=f'📥 Relação de Clientes - Obra {numero}\nTotal: {len(clientes)} clientes')


if __name__ == '__main__':
    threading.Thread(target=lambda: app.run(host='0.0.0.0', port=int(os.environ.get('PORT', 10000))), daemon=True).start()
    bot.infinity_polling()
