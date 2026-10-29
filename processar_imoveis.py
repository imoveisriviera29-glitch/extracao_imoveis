# -*- coding: utf-8 -*-
"""
Versão GitHub Actions do notebook "processar_e_subir_imoveis_filebird".
Lógica igual à do notebook (fotos do anúncio -> LaMa -> WordPress -> FileBird);
muda só a entrada/saída:
  entrada: Google Sheets (via conta de serviço) ou arquivo em entrada/ (Codigo, URL)
  saída  : saida/resultado_upload.xlsx com Codigo, URL e Arquivos
"""
import io, json, os, re, sys, time, tempfile
from collections import defaultdict
from pathlib import Path
from urllib.parse import urlparse, unquote

import cv2
import numpy as np
import pandas as pd
import requests

sys.stdout.reconfigure(encoding="utf-8")

# ===================== CONFIGURAÇÃO =====================
PASTA_MASCARAS = os.environ.get('PASTA_MASCARAS', 'Mascaras')          # geral_mascara_B.png e geral_logo_B.png
RAIZ_IMOVEIS = Path(os.environ.get('RUNNER_TEMP', tempfile.gettempdir())) / 'fotos_imoveis'   # temporária no runner
SUBPASTA_SAIDA = 'Imagens processadas'
TIPO = os.environ.get('TIPO', 'B')                  # máscara/logo usadas em todas as fotos
FORMATO_SAIDA = os.environ.get('FORMATO_SAIDA', 'png')   # 'jpg' ou 'png'

# Entrada: Planilha do Google (se o secret GOOGLE_SA_JSON existir) ou arquivo do repositório
PLANILHA_NOME = os.environ.get('PLANILHA_NOME', 'Imoveis_a_processar')
ABA_LISTA = os.environ.get('ABA_LISTA') or None     # None = primeira aba
COL_CODIGO, COL_URL = 'Codigo', 'URL'
ENTRADA = os.environ.get('ENTRADA', 'entrada/Imoveis_a_processar.xlsx')   # aceita .xlsx ou .csv
SAIDA = os.environ.get('SAIDA', 'saida/resultado_upload.xlsx')

WP_URL = os.environ.get('WP_URL', 'https://rivierasummer.com.br').rstrip('/')   # sem barra no final
FB_PASTA_PAI = int(os.environ.get('FB_PASTA_PAI') or 0)   # 0 = raiz do FileBird

_lim = (os.environ.get('LIMITE_IMOVEIS') or '').strip()
LIMITE_IMOVEIS = int(_lim) if _lim.isdigit() else None    # vazio = todos
TEMPO_MAX_MIN = float(os.environ.get('TEMPO_MAX_MIN', '300'))   # não inicia imóvel novo depois disso
# ========================================================

# Cabeçalho de navegador: o servidor (Mod_Security) bloqueia o User-Agent padrão do Python com erro 406
UA = {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36',
      'Accept': 'application/json'}

WP_USER = os.environ.get('WP_USER', '')
WP_APP_PASSWORD = os.environ.get('WP_APP_PASSWORD', '')
FB_TOKEN = os.environ.get('FB_TOKEN') or None

ESTADO_DIR = Path(os.environ.get('ESTADO_DIR', 'estado'))
ESTADO_DIR.mkdir(parents=True, exist_ok=True)
ARQ_ESTADO = ESTADO_DIR / 'estado.json'
ARQ_PASTAS = ESTADO_DIR / 'pastas_filebird.json'
ARQ_PAGINAS = ESTADO_DIR / 'paginas.json'

def _ler(arq): return json.loads(arq.read_text(encoding='utf-8')) if arq.exists() else {}
ENVIADOS = _ler(ARQ_ESTADO)    # 'COD/arquivo' -> {id, url, pasta_ok}
PASTAS_FB = _ler(ARQ_PASTAS)   # 'COD' -> id da pasta no FileBird
PAGINAS = _ler(ARQ_PAGINAS)    # 'COD' -> fotos achadas na página (evita reabrir o anúncio)

def salvar_estado():
    ARQ_ESTADO.write_text(json.dumps(ENVIADOS, ensure_ascii=False, indent=1), encoding='utf-8')
    ARQ_PASTAS.write_text(json.dumps(PASTAS_FB, ensure_ascii=False, indent=1), encoding='utf-8')
    ARQ_PAGINAS.write_text(json.dumps(PAGINAS, ensure_ascii=False, indent=1), encoding='utf-8')


# =====================================================
# FOTOS, LAMA E LOGO (do notebook)
# =====================================================

QUALIDADE_JPG = 95
OPACIDADE_LOGO = 0.60
LAMA_MULTIPLO = 8
PAUSA = 0.5

PREFERENCIA = ["picture_full", "picture_large", "picture_big", "picture_medium"]
CONTADOR = re.compile(r"(\d+)\s*Fotos", re.I)
INICIO = re.compile(r'\[\s*\{\s*"picture_full"')
DEC = json.JSONDecoder()
OG_IMAGE = [
    re.compile(r'<meta[^>]+property=["\']og:image["\'][^>]*content=["\']([^"\']+)', re.I),
    re.compile(r'<meta[^>]+content=["\']([^"\']+)["\'][^>]*property=["\']og:image["\']', re.I),
]

sessao = requests.Session()
sessao.headers.update({"User-Agent": "Mozilla/5.0"})


# ---------- fotos da página do anúncio ----------
def achar_galerias(texto):
    galerias = []
    for m in INICIO.finditer(texto):
        try:
            arr, _ = DEC.raw_decode(texto, m.start())
        except Exception:
            continue
        if isinstance(arr, list) and arr and all(isinstance(x, dict) for x in arr):
            galerias.append(arr)
    return galerias


def melhor_url(d):
    for k in PREFERENCIA:
        if d.get(k):
            return d[k].split("?")[0]
    urls = [v for v in d.values() if isinstance(v, str) and "img.kenlo.io" in v]
    return urls[0].split("?")[0] if urls else None


def nome_do_arquivo(url):
    return url.split("?")[0].rstrip("/").rsplit("/", 1)[-1]


def obter_fotos(link):
    r = sessao.get(link, timeout=25)
    r.raise_for_status()
    html = r.text

    c = CONTADOR.search(html)
    esperado = int(c.group(1)) if c else None

    galerias = achar_galerias(html)
    if not galerias:
        galerias = achar_galerias(html.replace('\\"', '"').replace('\\/', '/'))

    urls = []
    if galerias:
        escolhida = next((g for g in galerias if len(g) == esperado), galerias[0])
        urls = [u for u in (melhor_url(d) for d in escolhida) if u]
        print(f"   contador da página: {esperado} | fotos na galeria: {len(urls)}")

    og_url = None
    for padrao in OG_IMAGE:
        m = padrao.search(html)
        if m:
            og_url = m.group(1).strip()
            break

    if not urls:
        if og_url:
            print("   galeria não encontrada; só a imagem og:image será baixada")
            return og_url, []
        return None, []

    principal_pos = 1
    if og_url:
        og_nome = nome_do_arquivo(og_url)
        achou = next((i for i, u in enumerate(urls, start=1)
                      if nome_do_arquivo(u) == og_nome), None)
        if achou:
            principal_pos = achou
        else:
            print("   og:image não está na galeria; usando a 1ª foto como principal")
    else:
        print("   sem og:image; usando a 1ª foto da galeria como principal")

    principal = urls[principal_pos - 1]
    galeria = [(i, u) for i, u in enumerate(urls, start=1) if i != principal_pos]
    return principal, galeria


# ---------- máscara e logo ----------
_cache_patch = {}


def _achar_arquivo(prefixo, tipo):
    nomes = (f"geral_{prefixo}_{tipo}.png",
             f"{prefixo}_geral_{tipo}.png",
             f"{prefixo}_{tipo}.png")
    if not os.path.isdir(PASTA_MASCARAS):
        return nomes[0], None
    existentes = {n.lower(): n for n in os.listdir(PASTA_MASCARAS)}
    for nome in nomes:
        real = existentes.get(nome.lower())
        if real:
            return real, os.path.join(PASTA_MASCARAS, real)
    return nomes[0], None


def carregar_patch(tipo):
    if tipo in _cache_patch:
        return _cache_patch[tipo]

    nome_m, caminho_m = _achar_arquivo("mascara", tipo)
    nome_l, caminho_l = _achar_arquivo("logo", tipo)

    if caminho_m is None or caminho_l is None:
        falta = nome_m if caminho_m is None else nome_l
        resultado = (None, None, f"arquivo não encontrado em '{PASTA_MASCARAS}': {falta}")
    else:
        mascara = cv2.imread(caminho_m, cv2.IMREAD_GRAYSCALE)
        logo = cv2.imread(caminho_l, cv2.IMREAD_UNCHANGED)

        if mascara is None or logo is None:
            resultado = (None, None, "não foi possível ler máscara/logo")
        elif mascara.shape[:2] != logo.shape[:2]:
            resultado = (None, None, f"{nome_m} e {nome_l} precisam ter o mesmo tamanho")
        elif logo.ndim != 3 or logo.shape[2] not in (3, 4):
            resultado = (None, None, f"logo precisa ter 3 ou 4 canais: {nome_l}")
        else:
            _, mascara = cv2.threshold(mascara, 127, 255, cv2.THRESH_BINARY)
            if logo.shape[2] == 3:
                logo = cv2.cvtColor(logo, cv2.COLOR_BGR2BGRA)
            ph, pw = mascara.shape
            falta_h = (-ph) % LAMA_MULTIPLO
            falta_w = (-pw) % LAMA_MULTIPLO
            if falta_h or falta_w:
                mascara = cv2.copyMakeBorder(mascara, falta_h, 0, falta_w, 0,
                                             cv2.BORDER_CONSTANT, value=0)
                logo = cv2.copyMakeBorder(logo, falta_h, 0, falta_w, 0,
                                          cv2.BORDER_CONSTANT, value=(0, 0, 0, 0))
            resultado = (mascara, logo, None)

    _cache_patch[tipo] = resultado
    return resultado


_lama = None


def obter_lama():
    global _lama
    if _lama is None:
        import torch
        from simple_lama_inpainting import SimpleLama
        device = "cuda" if torch.cuda.is_available() else "cpu"
        print(f"Carregando LaMa ({device})...")
        if device == "cpu":
            print("   em CPU pode ser lento.")
        _lama = SimpleLama(device=device)
    return _lama


def aplicar_logo_nova(img, logo, opacidade=OPACIDADE_LOGO):
    b, g, r, a = cv2.split(logo)
    logo_bgr = cv2.merge([b, g, r]).astype(float)
    alfa = (a.astype(float) / 255.0 * opacidade)[:, :, None]
    resultado = img.astype(float) * (1 - alfa) + logo_bgr * alfa
    return np.clip(resultado, 0, 255).astype(np.uint8)


def trocar_logo(img, tipo):
    from PIL import Image

    mascara_p, logo_p, motivo = carregar_patch(tipo)
    if motivo:
        return None, motivo

    altura, largura = img.shape[:2]
    ph, pw = mascara_p.shape
    m = LAMA_MULTIPLO
    h = min(ph, altura) // m * m
    w = min(pw, largura) // m * m
    if h == 0 or w == 0:
        return None, f"foto {largura}x{altura} pequena demais"

    regiao = img[altura - h:, largura - w:]
    masc = mascara_p[ph - h:, pw - w:]
    logo = logo_p[ph - h:, pw - w:]
    area = masc > 0

    limpa = regiao.copy()
    if area.any():
        resultado_pil = obter_lama()(
            Image.fromarray(cv2.cvtColor(regiao, cv2.COLOR_BGR2RGB)).convert("RGB"),
            Image.fromarray(masc).convert("L"),
        )
        sub_res = cv2.cvtColor(np.array(resultado_pil), cv2.COLOR_RGB2BGR)
        if sub_res.shape[:2] != regiao.shape[:2]:
            return None, "o LaMa devolveu um tamanho inesperado"
        limpa[area] = sub_res[area]

    final = img.copy()
    final[altura - h:, largura - w:] = aplicar_logo_nova(limpa, logo)
    return final, None


def gerar_foto(url, destino):
    """Baixa a foto, troca a logo e grava em 'destino' (Path). Levanta erro se falhar."""
    r = sessao.get(url, timeout=30)
    r.raise_for_status()
    img = cv2.imdecode(np.frombuffer(r.content, np.uint8), cv2.IMREAD_COLOR)
    if img is None:
        raise ValueError("não foi possível decodificar a imagem")
    final, erro = trocar_logo(img, TIPO)
    if erro:
        raise ValueError(erro)
    if destino.suffix.lower() in (".jpg", ".jpeg"):
        ok, buf = cv2.imencode(".jpg", final, [cv2.IMWRITE_JPEG_QUALITY, QUALIDADE_JPG])
    else:
        ok, buf = cv2.imencode(".png", final, [cv2.IMWRITE_PNG_COMPRESSION, 1])
    if not ok:
        raise ValueError("falha ao codificar")
    destino.write_bytes(buf.tobytes())


print("Funções de fotos carregadas.")

# =====================================================
# WORDPRESS E FILEBIRD (do notebook)
# =====================================================

def wp_upload(caminho, nome_arquivo, mime):
    ultimo_erro = None
    for tentativa in range(3):
        try:
            with open(caminho, 'rb') as f:
                r = requests.post(
                    f'{WP_URL}/wp-json/wp/v2/media', data=f,
                    headers={**UA, 'Content-Disposition': f'attachment; filename="{nome_arquivo}"',
                             'Content-Type': mime},
                    auth=(WP_USER, WP_APP_PASSWORD), timeout=180)
            r.raise_for_status()
            j = r.json()
            return j['id'], j['source_url']
        except Exception as e:
            ultimo_erro = e
            time.sleep(3 * (tentativa + 1))
    raise RuntimeError(f'upload falhou: {ultimo_erro}')

def fb_req(metodo, caminho, **kw):
    headers, auth = dict(UA), None
    if FB_TOKEN: headers['Authorization'] = f'Bearer {FB_TOKEN}'
    else: auth = (WP_USER, WP_APP_PASSWORD)
    return requests.request(metodo, f'{WP_URL}/wp-json/filebird/public/v1/{caminho}',
                            headers=headers, auth=auth, timeout=60, **kw)

def achar_id(obj):
    if isinstance(obj, dict):
        if 'id' in obj: return int(obj['id'])
        for v in obj.values():
            r = achar_id(v)
            if r is not None: return r
    elif isinstance(obj, list):
        for v in obj:
            r = achar_id(v)
            if r is not None: return r
    return None

_primeira_resposta = [True]
def fb_pasta(nome):
    if nome in PASTAS_FB: return PASTAS_FB[nome]
    r = fb_req('POST', 'folders', json={'name': nome, 'parent': FB_PASTA_PAI})
    if _primeira_resposta[0]:
        print('Resposta FileBird (criar pasta):', r.status_code, r.text[:300]); _primeira_resposta[0] = False
    r.raise_for_status()
    fid = achar_id(r.json())
    if fid is None: raise RuntimeError(f'não achei o ID da pasta na resposta: {r.text[:200]}')
    PASTAS_FB[nome] = fid
    return fid

def fb_mover(fid, ids):
    r = fb_req('POST', 'folder/set-attachment', json={'folder': fid, 'ids': ids})
    r.raise_for_status()

# =====================================================
# ENTRADA (Codigo, URL) e SAÍDA (Codigo, URL, Arquivos)
# =====================================================

def ler_planilha():
    """Lê a planilha de entrada e devolve um DataFrame com Codigo e URL."""
    sa = os.environ.get('GOOGLE_SA_JSON', '').strip()
    if sa:
        import gspread
        gc = gspread.service_account_from_dict(json.loads(sa))
        sh = gc.open(PLANILHA_NOME)
        ws = sh.sheet1 if ABA_LISTA is None else sh.worksheet(ABA_LISTA)
        valores = ws.get_all_values()
        df = pd.DataFrame(valores[1:], columns=[c.strip() for c in valores[0]])
        print(f"Entrada: Google Sheets '{PLANILHA_NOME}'")
    else:
        caminho = Path(ENTRADA)
        if not caminho.exists():
            alt = caminho.with_suffix('.csv' if caminho.suffix.lower() != '.csv' else '.xlsx')
            if not alt.exists():
                sys.exit(f"Planilha de entrada não encontrada: {ENTRADA}")
            caminho = alt
        if caminho.suffix.lower() == '.csv':
            df = pd.read_csv(caminho, dtype=str, sep=None, engine='python', encoding='utf-8-sig')
        else:
            df = pd.read_excel(caminho, dtype=str)
        df.columns = [str(c).strip() for c in df.columns]
        print(f"Entrada: arquivo {caminho}")
    if COL_CODIGO not in df.columns or COL_URL not in df.columns:
        sys.exit(f"A planilha precisa ter as colunas '{COL_CODIGO}' e '{COL_URL}' (achei: {list(df.columns)})")
    return df


PROIBIDOS = set('/:*?"<>|') | {chr(92)}

def limpar_codigo(cod_bruto):
    return ''.join('-' if c in PROIBIDOS else c for c in cod_bruto)


def ler_lista(df):
    """Igual ao notebook: devolve {codigo_limpo: link} e as linhas válidas da planilha."""
    mapa, linhas = {}, []
    for _, r in df.iterrows():
        cod_bruto, link = str(r[COL_CODIGO]).strip(), str(r[COL_URL]).strip()
        if not cod_bruto or not link.startswith('http'): continue
        cod = limpar_codigo(cod_bruto)
        linhas.append({'Codigo': cod_bruto, 'URL': link})
        if cod in mapa and mapa[cod] != link:
            print(f'   aviso: {cod} aparece com mais de um link; usando o primeiro')
            continue
        mapa.setdefault(cod, link)
    return mapa, pd.DataFrame(linhas, columns=['Codigo', 'URL'])


USAR_NOME_DO_WP = True   # True = nome final na biblioteca do WordPress; False = nome local do arquivo

def _ordem(nome):
    base = os.path.splitext(nome)[0]          # '00_principal', '02', '03', ...
    if base.endswith('_principal'):
        return (0, 0)                         # principal sempre primeiro
    m = re.match(r'(\d+)$', base)
    return (1, int(m.group(1))) if m else (2, 0)


def arquivos_por_codigo():
    grupos = defaultdict(list)
    for chave, v in ENVIADOS.items():
        cod, arq = chave.split('/', 1)
        nome = os.path.basename(unquote(urlparse(v['url']).path)) if (USAR_NOME_DO_WP and v.get('url')) else arq
        grupos[cod].append((arq, nome or arq))
    return {cod: ','.join(n for _, n in sorted(itens, key=lambda x: _ordem(x[0])))
            for cod, itens in grupos.items()}


def gravar_saida(linhas):
    """Planilha de saída: Codigo e URL da entrada + coluna Arquivos."""
    mapa = arquivos_por_codigo()
    saida = linhas.copy()
    saida['Arquivos'] = saida['Codigo'].map(lambda c: mapa.get(limpar_codigo(c), ''))
    Path(SAIDA).parent.mkdir(parents=True, exist_ok=True)
    saida.to_excel(SAIDA, index=False)
    print(f'Planilha de saída: {SAIDA} ({len(saida)} linhas)')
    return saida


# =====================================================
# EXECUÇÃO (mesma lógica do notebook)
# =====================================================

def main():
    if not WP_USER or not WP_APP_PASSWORD:
        sys.exit('Faltam os secrets WP_USER e WP_APP_PASSWORD.')

    # teste de conexão com o WordPress
    r = requests.get(f'{WP_URL}/wp-json/wp/v2/users/me', auth=(WP_USER, WP_APP_PASSWORD), headers=UA, timeout=30)
    print('WordPress:', r.status_code, r.json().get('name') if r.ok else r.text[:300])
    if not r.ok:
        sys.exit('Não foi possível autenticar no WordPress.')

    _, _, motivo = carregar_patch(TIPO)
    if motivo:
        raise RuntimeError(f'Máscara/logo {TIPO}: {motivo}')

    LISTA, linhas = ler_lista(ler_planilha())
    print(len(LISTA), 'imóveis na lista')

    codigos = list(LISTA)
    if LIMITE_IMOVEIS: codigos = codigos[:LIMITE_IMOVEIS]

    ext = '.' + FORMATO_SAIDA.lower().lstrip('.')
    mime = 'image/png' if ext == '.png' else 'image/jpeg'
    inicio = time.time()
    erros = 0

    for n, cod in enumerate(codigos, 1):
        if (time.time() - inicio) / 60 > TEMPO_MAX_MIN:
            print('Tempo máximo atingido; o restante fica para a próxima execução.')
            break
        print('=' * 50)
        print(f'[{n}/{len(codigos)}] {cod} | {LISTA[cod]}')

        # 1) fotos do anúncio (guardado em paginas.json para não reabrir a página)
        if cod not in PAGINAS:
            try:
                principal, galeria = obter_fotos(LISTA[cod])
            except Exception as e:
                print(f'   ERRO ao abrir a página: {e}')
                erros += 1
                continue
            if not principal:
                print('   nenhuma foto encontrada na página')
                erros += 1
                continue
            PAGINAS[cod] = {'principal': principal, 'galeria': [[p, u] for p, u in galeria]}
            salvar_estado()
        pag = PAGINAS[cod]
        itens = [('00_principal', pag['principal'])] + [(f'{p:02d}', u) for p, u in pag['galeria']]

        # 2) processa e envia cada foto
        saida = RAIZ_IMOVEIS / cod / SUBPASTA_SAIDA
        saida.mkdir(parents=True, exist_ok=True)
        for stem, url in itens:
            destino = saida / (stem + ext)
            chave = f'{cod}/{destino.name}'
            if chave in ENVIADOS: continue
            try:
                if not destino.exists():
                    gerar_foto(url, destino)
                    time.sleep(PAUSA)
                nome_wp = f'{cod}-principal{ext}' if stem == '00_principal' else f'{cod}-{stem}{ext}'
                att_id, url_wp = wp_upload(destino, nome_wp, mime)
                ENVIADOS[chave] = {'id': att_id, 'url': url_wp, 'pasta_ok': False}
                print(f'   {nome_wp}')
                salvar_estado()
            except Exception as e:
                print(f'   ERRO em {stem}: {e}')
                erros += 1

        # 3) move para a pasta do FileBird tudo que subiu e ainda não foi movido
        pendentes = [v['id'] for k, v in ENVIADOS.items() if k.startswith(cod + '/') and not v['pasta_ok']]
        if pendentes:
            try:
                fb_mover(fb_pasta(cod), pendentes)
                for k, v in ENVIADOS.items():
                    if k.startswith(cod + '/'): v['pasta_ok'] = True
                print(f'   {len(pendentes)} fotos na pasta {cod} do FileBird')
            except Exception as e:
                print(f'   ERRO FileBird em {cod}: {e} (as fotos subiram; rode de novo para tentar mover)')
                erros += 1
        salvar_estado()

    gravar_saida(linhas)
    print('Concluído.')
    if erros:
        print(f'{erros} erro(s) nesta execução.')
        sys.exit(1)


if __name__ == '__main__':
    main()
