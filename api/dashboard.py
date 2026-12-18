"""
Acompanhamento de Meta (Olympus/MGM e Sniper) — regras da CRN
Backend serverless (Vercel) — busca Pipedrive + Google Sheets e calcula
tudo que a planilha "Acompanhamento_Meta_Julho2026_V1.xlsx" fazia via fórmula.

Fontes:
- Pipedrive API v1 (deals ganhos) e v2 (forecast aberto, activities)
- Google Sheets publicados em CSV: COLAB, METAS, FERIADOS

Sem cache: cada chamada refaz tudo (decisão do time, ver /areas/acompanhamento-meta-dashboard.md).
"""

import os
import csv
import requests
import io
import json
import unicodedata
import calendar
import math
import functools
import socket
import re
import datetime as dt
from http.server import BaseHTTPRequestHandler
from urllib.request import Request, urlopen
from urllib.parse import urlencode

# ===========================================================================
# CRN — Centralização de Regras de Negócio (bloco de modelos/vercel_carregar_crn.py)
# ===========================================================================
# ── CRN: baixada do GitHub quando o painel liga ───────────────
# A Vercel não repassa o token para o instalador do build, então a CRN não entra pelo
# requirements.txt. O painel baixa a versão atual da main (com o token, que em tempo de
# execução funciona) e carrega. Cada vez que o painel liga, pega as regras mais recentes.
# No computador, se a crn já estiver instalada (instalar.bat), usa a instalada.
def _carregar_crn():
    import importlib.util
    import shutil
    import sys
    import tarfile
    import tempfile
    if importlib.util.find_spec("crn") is not None:
        return None
    import requests
    token = (os.environ.get("CRN_GITHUB_TOKEN") or os.environ.get("GITHUB_TOKEN") or "").strip()
    if not token:
        raise RuntimeError("CRN_GITHUB_TOKEN não está nas Environment Variables da Vercel.")
    r = requests.get("https://api.github.com/repos/negocios87-sketch/CRN/tarball/main",
                     headers={"Authorization": f"Bearer {token}", "Accept": "application/vnd.github+json"},
                     timeout=30)
    if r.status_code != 200:
        raise RuntimeError(f"Não consegui baixar a CRN do GitHub (HTTP {r.status_code}). Confira o CRN_GITHUB_TOKEN.")
    base = tempfile.mkdtemp(prefix="crn_")
    with tarfile.open(fileobj=io.BytesIO(r.content), mode="r:gz") as tar:
        tar.extractall(base, filter="data")
    raiz = os.path.join(base, os.listdir(base)[0])          # negocios87-sketch-CRN-<commit>
    destino = os.path.join(base, "pacote", "crn")
    shutil.copytree(os.path.join(raiz, "lib"), destino)     # mesmo mapa do pyproject da CRN
    shutil.copytree(os.path.join(raiz, "config"), os.path.join(destino, "config"))
    sys.path.insert(0, os.path.join(base, "pacote"))
    return os.path.basename(raiz).rsplit("-", 1)[-1][:7]   # commit que entrou

_ERRO_CRN = None   # se a CRN não carregar, o painel responde o motivo em JSON em vez de cair
try:
    _COMMIT_CRN = _carregar_crn()

    import crn
    from crn.base import fuso as _fuso, fontes as _fontes, pipedrive as _pd
    from crn.base.config import campo as _campo
    from crn.regras import (m1_ganho_closer as _m1, m2_faturamento_closer as _m2, m3_atingimento_closer as _m3,
                            m4_ganho_sdr as _m4, m6_reunioes_sdr as _m6, m7_pct_final_sdr as _m7,
                            t1_mtd_closer as _t1,
                            f1_forecast_faixas as _f1, fr1_reunioes_previstas as _fr1,
                            h1_hierarquia as _h1, f2_forecast_media as _f2,
                            f3_forecast_perda as _f3, f4_conversao_forecast as _f4,
                            ws1_workshop as _ws1, cv2_conversao_reuniao as _cv2, ld1_universo_leads as _ld1,
                            ld2_tipo_lead as _ld2, mq1_mql as _mq1, ln_l_lead_lean as _lnl, cs_l_lead_ces as _csl,
                            pf_l_lead_pfcc as _pfl, cx2_taxa_conexao as _cx2,
                            lc1_licenciado as _lc1)
    if _COMMIT_CRN:
        crn.versao = lambda: _COMMIT_CRN                    # carimbo mostra o commit carregado
except Exception as _e:   # noqa: BLE001
    _ERRO_CRN = f"{type(_e).__name__}: {_e}"

# Nomes de variável/URL que a CRN espera, mapeados a partir do que o painel já usa na Vercel
# (nada muda nas Environment Variables atuais).
os.environ.setdefault("PIPEDRIVE_TOKEN", os.environ.get("PIPEDRIVE_API_TOKEN", ""))

# ---------------------------------------------------------------------------
# CONFIG
# ---------------------------------------------------------------------------

PD_DOMAIN = "boardacademy.pipedrive.com"
PD_TOKEN = os.environ.get("PIPEDRIVE_API_TOKEN", "")

V1_BASE = f"https://{PD_DOMAIN}/api/v1"
V2_BASE = f"https://{PD_DOMAIN}/api/v2"

FILTER_FORECAST = 1490240     # pipeline aberto (forecast)
FILTER_REFERIDOS = 1562285    # indicações (não usado neste painel por ora)

CF_MULTIPLICADOR = "7e0e43c2734751f77be292a72527f638a850ad50"
CF_QUALIFICADOR = "a6f13cc27c8d041f3af4091283ce0d4fe0913875"
CF_UTM_CAMPAIGN = "ae03fa460a108b8cdfa87e97ebca24379d2779d6"
CF_PRODUTO = "8bdce76ba66f0fed0280918a4845190c92899ed5"
CF_NOME_PRODUTO = "09d57fd58b8cac693f5901417f758df746223273"
CF_DATA_ULTIMA_APLICACAO = "23de049432e523993f69ecd456a3f755c0f07f3d"
CF_UTM_SOURCE = "8fb3221ab3d91cddaf51e0a9e1bbcda34fc9d28e"
CF_CARGO_NEGOCIO = "718c8aba81211c883ffd9f4616f75ee22a10b2da"  # campo "Cargo" do negócio (diferente do Cargo da COLAB)
CF_PONTUACAO = "673fc401f8cb6d72a16ee7775464f80ec974e2b6"  # "Pontuação"/score — só roda pra LEAN e CES

# Lista MQL_BASE da skill "filtros-mqls-pipedrive" — usada pra achar o Cargo que qualifica um lead PFCC como MQL
PALAVRAS_MQL_EXATAS = [
    "socio", "sócio", "partner", "founder", "fundador", "proprietario", "proprietário", "owner",
    "empresario", "empresário", "entrepreneur", "presidente", "president",
    "ceo", "cmo", "cto", "coo", "cfo", "cpo", "ciso", "chro", "cro", "cio", "chief",
    "c-level", "c level", "vice-presidente", "vp",
    "director", "advisor", "board member",
]
PALAVRAS_MQL_PREFIXO = ["conselh", "diretor"]  # conselh* / diretor* — aceita continuação (conselheiro, diretoria...)
# mantido só pra compatibilidade de quem ainda importa PALAVRAS_MQL diretamente
PALAVRAS_MQL = PALAVRAS_MQL_EXATAS + PALAVRAS_MQL_PREFIXO

PRODUTOS = ["PFCC", "CES", "LEAN", "ABP", "COAUTORIA"]

# IDs de campanha do Google Ads que também identificam PFCC (além de conter "pfcc" na utm_campaign)
PFCC_IDS_GOOGLE = {
    "22822740395", "23869952762", "22675029313", "23874401647",
    "23397388987", "22508119133", "23963147748",
}

# Skill "filtros-mqls-pipedrive": pra ser PFCC, a utm_campaign NÃO pode conter nada disso
PFCC_EXCLUSOES_CAMPANHA = [
    "mexico", "chile", "lean", "ces",
    "hotseat", "summit", "ppc", "pesquisa", "masterclass", "coautoria", "workshop", "lic-bc",
]
# valores "vazios" que às vezes aparecem escritos por extenso no campo
VALORES_VAZIOS_TEXTO = {"", "null", "none", "undefined", "-", "n/a", "na"}

PONTUACAO_MINIMA_LEAN_CES = 6

SHEET_COLAB = "https://docs.google.com/spreadsheets/d/e/2PACX-1vSvwO3Ag2f2cbkVgR1pJZp6fANQcbualGKlAG50fmOljuEGKZ1gJBbSAjRdO3SomXUEVQOWnTvlfHRd/pub?gid=1782440078&single=true&output=csv"
SHEET_METAS = "https://docs.google.com/spreadsheets/d/e/2PACX-1vSvwO3Ag2f2cbkVgR1pJZp6fANQcbualGKlAG50fmOljuEGKZ1gJBbSAjRdO3SomXUEVQOWnTvlfHRd/pub?gid=0&single=true&output=csv"
SHEET_FERIADOS = "https://docs.google.com/spreadsheets/d/e/2PACX-1vSvwO3Ag2f2cbkVgR1pJZp6fANQcbualGKlAG50fmOljuEGKZ1gJBbSAjRdO3SomXUEVQOWnTvlfHRd/pub?gid=1010928978&single=true&output=csv"

os.environ.setdefault("URL_COLAB", SHEET_COLAB)
os.environ.setdefault("URL_METAS", SHEET_METAS)
os.environ.setdefault("URL_FERIADOS", SHEET_FERIADOS)

# Mapa interno -> exibição. Chave interna "mgm" (funis Olympus + Navigator) exibe como "Olympus".
SQUAD_DISPLAY = {"mgm": "Olympus", "sniper": "Sniper", "navigator": "Navigator"}
SQUADS_FINANCEIROS = ["mgm"]     # closers (valor em R$)
SQUAD_SDR = "sniper"                       # reuniões

# ⚠️ Parâmetros que NÃO vêm de nenhuma das 3 abas do Sheets (COLAB/METAS/FERIADOS):
# percentual do "gap intermediário" e a data-prazo (ex.: 40% até 16/07/2026).
# Por ora como constantes — mover pro Sheets se o time preferir editar sem deploy.
PCT_GAP_INTERMEDIARIO = 0.40



# ---------------------------------------------------------------------------
# UTILS
# ---------------------------------------------------------------------------

def norm(s):
    if s is None:
        return ""
    s = str(s).strip().lower()
    s = unicodedata.normalize("NFD", s).encode("ascii", "ignore").decode()
    return s


def parse_num_br(v):
    if v is None:
        return 0.0
    s = str(v).strip()
    if s == "":
        return 0.0
    s = s.replace("R$", "").strip()
    s = s.replace(".", "").replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return 0.0


def safe_div(a, b):
    try:
        if b == 0:
            return 0.0
        v = a / b
        if v != v or v in (float("inf"), float("-inf")):  # NaN/Inf
            return 0.0
        return round(v, 4)
    except Exception:
        return 0.0


def to_brt(iso_ts):
    """R0 (CRN): Pipedrive UTC -> Brasília (America/Sao_Paulo), via crn.base.fuso. Devolve datetime sem tzinfo."""
    d = _fuso.para_brasil(iso_ts)
    return d.replace(tzinfo=None) if d else None


def hoje_brt():
    """R0 (CRN): 'hoje' em Brasília, nunca o relógio do servidor."""
    return _fuso.hoje_brasil()


from urllib.error import HTTPError, URLError

# ---------------------------------------------------------------------------
# LOGIN / CONTROLE DE ACESSO POR PAPEL — mesma lógica de login.py e me.py.
# admin: vê tudo. elite/sniper/olympus: Métricas e Produtos iguais pra todos;
# na aba Perdidos, só o próprio funil. Sem login: Perdidos fica bloqueado.
# ---------------------------------------------------------------------------
import hmac
import base64
import time as _time
from collections import Counter
import hashlib

PAPEIS_VALIDOS = {"admin", "elite", "sniper", "olympus"}
AUTH_SECRET = (os.environ.get("AUTH_SECRET", "") or "troque-este-segredo").encode()
PAPEL_PARA_SQUAD_DISPLAY = {"elite": "Elite", "sniper": "Sniper", "olympus": "Olympus"}
PAPEL_PARA_SQUAD_INTERNO = {"elite": "elite", "sniper": "sniper", "olympus": "mgm"}


def _valida_token(token):
    if not token:
        return None
    try:
        bruto = base64.urlsafe_b64decode(token.encode()).decode()
        usuario, papel, exp, assinatura = bruto.rsplit("|", 3)
        corpo = f"{usuario}|{papel}|{exp}"
        esperado = hmac.new(AUTH_SECRET, corpo.encode(), hashlib.sha256).hexdigest()
        if not hmac.compare_digest(esperado, assinatura):
            return None
        if int(exp) < int(_time.time()):
            return None
        if papel not in PAPEIS_VALIDOS:
            return None
        return {"usuario": usuario, "papel": papel}
    except Exception:
        return None


def sessao_da_requisicao(headers):
    auth = headers.get("Authorization") or headers.get("authorization") or ""
    if auth.startswith("Bearer "):
        return _valida_token(auth[7:])
    return None


def _sha256_senha(txt):
    return hashlib.sha256(txt.encode("utf-8")).hexdigest()


_ACESSOS_CACHE = {"t": 0.0, "dados": None}
_ACESSOS_TTL = 120  # segundos: mudança na planilha vale em até 2 minutos, sem deploy


def _chave_coluna(txt):
    return "".join(c for c in unicodedata.normalize("NFD", str(txt or "").lower().strip())
                   if not unicodedata.combining(c))


def _usuarios_da_planilha(url):
    """Lê a planilha de acessos (CSV). Colunas: Usuario, Senha, Papel, Ativo (SIM/NAO).
    Linha com Ativo = NAO (ou vazio de usuário/senha) não entra. Devolve {usuario: {senha, papel}}."""
    r = requests.get(url, timeout=15)
    r.raise_for_status()
    linhas = list(csv.reader(io.StringIO(r.content.decode("utf-8-sig"))))
    if not linhas:
        return {}
    cab = [_chave_coluna(c) for c in linhas[0]]
    idx = {nome: cab.index(nome) for nome in ("usuario", "senha", "papel") if nome in cab}
    if len(idx) < 3:
        raise ValueError("Planilha de acessos precisa das colunas Usuario, Senha, Papel (e Ativo).")
    i_ativo = cab.index("ativo") if "ativo" in cab else None
    usuarios = {}
    for l in linhas[1:]:
        def cel(i):
            return l[i].strip() if i is not None and i < len(l) else ""
        u, senha, papel = cel(idx["usuario"]).lower(), cel(idx["senha"]), cel(idx["papel"]).lower()
        if not u or not senha or papel not in PAPEIS_VALIDOS:
            continue
        if i_ativo is not None and _chave_coluna(cel(i_ativo)) not in ("sim", "s", "1", "true", "x"):
            continue
        usuarios[u] = {"senha": senha, "papel": papel}
    return usuarios


def _usuarios_da_variavel():
    """Plano B (antigo): USUARIOS_PAINEL = usuario:hash_sha256:papel, separados por vírgula."""
    raw = (os.environ.get("USUARIOS_PAINEL", "") or "").strip().strip('"').strip("'").strip()
    usuarios = {}
    for par in raw.split(","):
        partes = par.strip().split(":")
        if len(partes) != 3:
            continue
        u, h, papel = partes
        papel = papel.strip().lower()
        if papel in PAPEIS_VALIDOS:
            usuarios[u.strip().lower()] = {"hash": h.strip().lower(), "papel": papel}
    return usuarios


def _carregar_usuarios_painel():
    """Planilha de acessos (URL_ACESSOS) com cache de 2 min. Se a planilha falhar, usa o último cache bom;
    sem planilha configurada, usa a variável USUARIOS_PAINEL."""
    url = (os.environ.get("URL_ACESSOS", "") or "").strip()
    if not url:
        return _usuarios_da_variavel()
    agora = _time.time()
    if _ACESSOS_CACHE["dados"] is not None and agora - _ACESSOS_CACHE["t"] < _ACESSOS_TTL:
        return _ACESSOS_CACHE["dados"]
    try:
        dados = _usuarios_da_planilha(url)
        _ACESSOS_CACHE.update(t=agora, dados=dados)
        return dados
    except Exception as e:
        print(f"[acessos] falha ao ler a planilha: {e}")
        if _ACESSOS_CACHE["dados"] is not None:
            return _ACESSOS_CACHE["dados"]
        return _usuarios_da_variavel()


def checa_login(usuario, senha):
    info = _carregar_usuarios_painel().get(str(usuario).strip().lower())
    if not info:
        return None
    if "senha" in info:
        ok = hmac.compare_digest(info["senha"].encode("utf-8"), str(senha).encode("utf-8"))
    else:
        ok = hmac.compare_digest(info["hash"], _sha256_senha(str(senha)))
    return info["papel"] if ok else None


def gera_token(usuario, papel):
    exp = int(_time.time()) + 12 * 3600
    corpo = f"{usuario}|{papel}|{exp}"
    assinatura = hmac.new(AUTH_SECRET, corpo.encode(), hashlib.sha256).hexdigest()
    bruto = f"{corpo}|{assinatura}"
    return base64.urlsafe_b64encode(bruto.encode()).decode()


def filtrar_perdidos_por_papel(perdidos_analise, papel):
    """admin (ou sem papel reconhecido de restrição) vê tudo; elite/sniper/olympus só o próprio funil."""
    if papel == "admin":
        return perdidos_analise
    squad_nome = PAPEL_PARA_SQUAD_DISPLAY.get(papel)
    if not squad_nome:
        return None  # sem login válido -> Perdidos fica bloqueado
    vazio = {"total_mes": 0, "total_hoje": 0, "motivos": [], "auditoria": []}
    dados_funil = (perdidos_analise.get("por_funil") or {}).get(squad_nome, vazio)
    return {
        "geral": dados_funil,
        "por_funil": {squad_nome: dados_funil},
        "responsaveis": perdidos_analise.get("responsaveis", []),
    }



def http_get_json(url, headers=None, tentativas=2):
    req = Request(url, headers=headers or {})
    ultimo_erro = None
    n429 = 0
    for tentativa in range(tentativas + 6):
        try:
            with urlopen(req, timeout=20) as resp:
                return json.loads(resp.read().decode("utf-8"))
        except HTTPError as e:
            if e.code == 429 and n429 < 6:           # limite de requisições do Pipedrive: espera e tenta de novo
                n429 += 1
                _time.sleep(1.5 * n429)
                continue
            detalhe = e.read().decode("utf-8", errors="ignore")
            raise RuntimeError(f"Erro HTTP {e.code} em {url}: {detalhe[:600]}") from e
        except (URLError, TimeoutError, socket.timeout) as e:
            ultimo_erro = e
            continue  # tenta de novo (timeout de leitura costuma ser passageiro)
    razao = getattr(ultimo_erro, "reason", ultimo_erro)
    raise RuntimeError(f"Falha de conexão (após {tentativas} tentativas) em {url}: {razao}") from ultimo_erro


def http_get_text(url, tentativas=3):
    req = Request(url, headers={"User-Agent": "Mozilla/5.0"})
    ultimo_erro = None
    for tentativa in range(tentativas):
        try:
            with urlopen(req, timeout=30) as resp:
                return resp.read().decode("utf-8")
        except HTTPError as e:
            detalhe = e.read().decode("utf-8", errors="ignore")
            raise RuntimeError(f"Erro HTTP {e.code} em {url}: {detalhe[:600]}") from e
        except (URLError, TimeoutError, socket.timeout) as e:
            ultimo_erro = e
            continue
    razao = getattr(ultimo_erro, "reason", ultimo_erro)
    raise RuntimeError(f"Falha de conexão (após {tentativas} tentativas) em {url}: {razao}") from ultimo_erro



def find_col(fieldnames, exact=None, contains=None, contains_all=None):
    norm_map = {norm(f): f for f in fieldnames}
    if exact:
        return norm_map.get(norm(exact))
    if contains:
        for nf, orig in norm_map.items():
            if contains in nf:
                return orig
    if contains_all:
        for nf, orig in norm_map.items():
            if all(c in nf for c in contains_all):
                return orig
    return None


# ---------------------------------------------------------------------------
# GOOGLE SHEETS
# ---------------------------------------------------------------------------

def read_csv(url):
    text = http_get_text(url)
    return list(csv.DictReader(io.StringIO(text)))


# Pedido do João (26/10/2026): estas pessoas ficam fora de todas as análises deste painel.
# É um recorte do painel, não muda regra da CRN.
EXCLUIDOS_PAINEL = {"mylena oliveira", "raphaela moutinho"}

SQUAD_CRN_PARA_INTERNO = {"olympus": "mgm", "sniper": "sniper", "elite": "elite", "navigator": "navigator"}


def carregar_feriados():
    """A2 (CRN): tabela de Feriados."""
    return _fontes.carregar_feriados()


def carregar_colaboradores(mes, ano):
    """Colab do mês pela CRN (R1/H1). Devolve o mesmo formato que o painel já usava
    (chave = nome normalizado), com a equipe em chave interna: Olympus -> 'mgm'."""
    colab = _fontes.carregar_colab(ano, mes)
    out = {}
    for p in colab:
        if p["nome_norm"] in EXCLUIDOS_PAINEL:
            continue
        equipe = _m1.squad_da_pessoa(p)  # H1/M1: gerente tem equipe fixa na config
        out[p["nome_norm"]] = {
            "nome_exibicao": p["nome"],
            "subarea": SQUAD_CRN_PARA_INTERNO.get(norm(equipe), norm(equipe)),
            "cargo": norm(p.get("cargo", "")),
            "head": p["head_norm"], "lider": p["lider_norm"],
            "_pessoa": p, "_colab": colab,
        }
    return out


def carregar_metas(mes, ano):
    """Metas do mês pela CRN (R2: meta de reunião > 0 = SDR)."""
    out = {}
    for m in _fontes.carregar_metas(ano, mes):
        if m["nome_norm"] in EXCLUIDOS_PAINEL:
            continue
        if not m["meta_reunioes"] and not m["meta_financeira"]:
            continue
        out[m["nome_norm"]] = {"meta_reu": m["meta_reunioes"], "meta_fin": m["meta_financeira"],
                               "papel": m["papel"]}
    return out


def carregar_mes_com_fallback(ano, mes, tentativas=3):
    """Colab + Metas do mês. Se o mês ainda não foi preenchido nas planilhas (ex.: virou o mês e a
    Colab/Metas novas não chegaram), mostra o último mês preenchido — o resultado do último dia dele.
    Devolve (ano, mes, colaboradores, metas, aviso). aviso = None quando é o mês pedido."""
    a, m = ano, mes
    ultimo_erro = None
    for _ in range(tentativas):
        try:
            colab = carregar_colaboradores(m, a)
            metas = carregar_metas(m, a)
            aviso = None if (a, m) == (ano, mes) else (
                f"Colab/Metas de {mes:02d}/{ano} ainda não preenchidas — mostrando o resultado de {m:02d}/{a}.")
            return a, m, colab, metas, aviso
        except _fontes.FonteInvalida as e:
            ultimo_erro = e
            a, m = (a - 1, 12) if m == 1 else (a, m - 1)
    raise ultimo_erro


# ---------------------------------------------------------------------------
# DIAS ÚTEIS (A2 — CRN)
# ---------------------------------------------------------------------------

def eh_dia_util(d, feriados):
    return d.weekday() < 5 and d not in feriados


def calcular_dias_uteis(ano, mes, feriados, hoje=None):
    """A2 (CRN): total do mês, passados (1º dia até D-1) e restantes (hoje até o fim).
    'fechados' = 'passados' (mesma coisa pela A2); mantido por compatibilidade do painel."""
    du = _fontes.dias_uteis_periodo(ano, mes, feriados, hoje or hoje_brt())
    return {"total": du["total"], "passados": du["passados"], "restantes": du["restantes"],
            "fechados": du["passados"]}


def proximo_dia_util(a_partir_de, feriados):
    d = a_partir_de + dt.timedelta(days=1)
    while not eh_dia_util(d, feriados):
        d += dt.timedelta(days=1)
    return d


def dia_util_anterior(a_partir_de, feriados):
    d = a_partir_de - dt.timedelta(days=1)
    while not eh_dia_util(d, feriados):
        d -= dt.timedelta(days=1)
    return d


# ---------------------------------------------------------------------------
# PIPEDRIVE
# ---------------------------------------------------------------------------





def pd_users():
    data = http_get_json(f"{V1_BASE}/users?{urlencode({'api_token': PD_TOKEN})}")
    return {u["id"]: u.get("name", "") for u in (data.get("data") or [])}


@functools.lru_cache(maxsize=32)
def buscar_pipeline_id_por_nome(nome_busca):
    """Acha o pipeline_id cujo nome contém nome_busca (case-insensitive)."""
    data = http_get_json(f"{V1_BASE}/pipelines?{urlencode({'api_token': PD_TOKEN})}")
    alvo = norm(nome_busca)
    for p in (data.get("data") or []):
        if alvo in norm(p.get("name", "")):
            return p.get("id")
    return None


@functools.lru_cache(maxsize=32)
def buscar_stages_pipeline(pipeline_id):
    """Mapa stage_id -> {'norm': nome normalizado, 'nome': nome original} das etapas de um pipeline."""
    data = http_get_json(f"{V1_BASE}/stages?{urlencode({'api_token': PD_TOKEN, 'pipeline_id': pipeline_id})}")
    mapa = {}
    for s in (data.get("data") or []):
        mapa[s.get("id")] = {"norm": norm(s.get("name", "")), "nome": s.get("name", "")}
    return mapa


@functools.lru_cache(maxsize=64)
def _buscar_deals_por_pipeline_cached(pipeline_id, status, desde_iso, ate_iso):
    itens, cursor = [], None
    while True:
        params = {"status": status, "pipeline_id": pipeline_id, "limit": 500}
        if cursor:
            params["cursor"] = cursor
        if desde_iso:
            params["updated_since"] = desde_iso
        if ate_iso:
            params["updated_until"] = ate_iso
        headers = {"x-api-token": PD_TOKEN}
        data = http_get_json(f"{V2_BASE}/deals?{urlencode(params)}", headers=headers)
        itens.extend(data.get("data") or [])
        cursor = (data.get("additional_data") or {}).get("next_cursor")
        if not cursor:
            break
    return tuple(itens)


def buscar_deals_por_pipeline(pipeline_id, status, desde_iso=None, ate_iso=None):
    """Negócios de um status específico (open/won/lost) de um pipeline — direto,
    sem passar por nenhum filter_id salvo. Usa API v2: a v1 ignora silenciosamente
    o parâmetro pipeline_id (por isso todos os funis vinham juntos antes).
    desde_iso/ate_iso limitam por update_time — reduz MUITO o volume pra won/lost
    (senão baixaria o histórico inteiro do funil e estourava o timeout).
    Cacheado por (pipeline_id, status, desde_iso, ate_iso): Produtos/Perdidos/MQL's
    buscam exatamente os mesmos negócios várias vezes na mesma execução — retorna
    sempre uma lista NOVA (cópia), então quem chama pode mexer nela à vontade."""
    return list(_buscar_deals_por_pipeline_cached(pipeline_id, status, desde_iso, ate_iso))






def cf_valor(deal, hash_):
    v = deal.get(hash_)
    if v is None:
        v = (deal.get("custom_fields") or {}).get(hash_)  # formato v2
    if isinstance(v, dict):
        return v.get("value")
    return v


def owner_nome(deal, users_map):
    owner = deal.get("user_id")
    if owner is None:
        owner = deal.get("owner_id")  # formato v2
    if isinstance(owner, dict):
        return owner.get("name", "")
    return users_map.get(owner, "")


def buscar_deals_ganhos(ano, mes, users_map, com_exclusoes=False):
    """M1 (CRN): ganhos do mês pelo won_time em Brasília, busca só pelo período (sem filtro salvo).
    Devolve só os válidos: saem cortesia (R4), outra moeda (R3) e ganho automático (G1).
    com_exclusoes=True devolve o dict completo {'validos','cortesias','outra_moeda','automaticos'}."""
    ini = dt.date(ano, mes, 1)
    fim = dt.date(ano, mes, calendar.monthrange(ano, mes)[1])
    deals = _pd.ganhos_do_periodo(ini, fim)
    sep = _m1.separar_ganhos(deals, ano, mes, users_map)
    return sep if com_exclusoes else sep["validos"]


@functools.lru_cache(maxsize=1)
def _funis_cached():
    return _pd.funis()


def _ganhos_por_squad(deals, colaboradores, users_map):
    """M1 (CRN): ganhos válidos agrupados pelo squad da venda (chave interna; 'mgm' = Olympus)."""
    colab_lista = next(iter(colaboradores.values()))["_colab"] if colaboradores else []
    por = _m1.ganhos_por_closer(deals, colab_lista, _funis_cached(), users_map)
    out = {}
    for r in por.values():
        for d in r["deals"]:
            sq = r["squad_por_deal"][d.get("id")]
            out.setdefault(SQUAD_CRN_PARA_INTERNO.get(norm(sq), norm(sq)), []).append(d)
    return out


def _meta_financeira_squad(squad_interno, colaboradores, metas):
    """A1: meta do squad = soma das metas financeiras de quem é Closer/IS (R2) naquele squad."""
    return sum(m["meta_fin"] for nome, m in metas.items()
               if m.get("papel") == "closer" and colaboradores.get(nome, {}).get("subarea") == squad_interno)




def squad_do_deal(deal, colaboradores, users_map):
    """M1/H1 (CRN): squad da venda pelo dono na Colab do mês (gerente = equipe fixa; head = squad do funil;
    licenciado fora). Devolve a chave interna do painel ('mgm' = Olympus) ou None."""
    c = colaboradores.get(norm(owner_nome(deal, users_map)))
    if not c:
        return None
    funis = _funis_cached()
    if _lc1.eh_licenciado(deal, funis):
        return None
    sq = _m1.squad_da_venda(deal, c["_pessoa"], c["_colab"], funis)
    return SQUAD_CRN_PARA_INTERNO.get(norm(sq), norm(sq))


























# ---------------------------------------------------------------------------
# MONTAGEM DO PAINEL
# ---------------------------------------------------------------------------

def buscar_forecast_deals():
    """F1 (CRN): deals abertos do filtro de forecast (1490240, de crn.base.config)."""
    return _pd.deals_do_filtro(crn.base.config.filtro("forecast"), "open")




def _deals_por_squad_forecast(pool, colaboradores, users_map):
    por_squad = {s: [] for s in SQUADS_FINANCEIROS}
    vistos = set()
    for d in pool:
        did = d.get("id")
        if did in vistos or d.get("status") != "open":
            continue
        vistos.add(did)
        sq = squad_do_deal(d, colaboradores, users_map)
        if sq in por_squad:
            por_squad[sq].append(d)
    return por_squad


def valor_previsto_por_squad(pool, colaboradores, users_map, data_alvo):
    """F1 + F2 (CRN): faixas 20/50/70 por squad na data prevista e média ponderada."""
    out = {}
    for sq, lista in _deals_por_squad_forecast(pool, colaboradores, users_map).items():
        f = _f1.faixas(lista, data_alvo, data_alvo)
        out[sq] = {"p20": f[20], "p50": f[50], "p70": f[70], "media": _f2.media_ponderada(f),
                   "em_aberto": f["em_aberto"]}
    return out


def valor_abertos_por_squad(pool, colaboradores, users_map, data_alvo):
    """F1 (CRN): em aberto = soma das três faixas na data prevista."""
    return {sq: v["em_aberto"] for sq, v in valor_previsto_por_squad(pool, colaboradores, users_map, data_alvo).items()}


def _match_produto_no_texto(texto):
    """Match simples por substring — usado só pro campo 'Produto'/'Nome produto' dos ganhos
    (não passa pelas exclusões/pontuação, que são regras específicas da utm_campaign)."""
    t = norm(texto or "")
    if "pfcc" in t or any(gid in t for gid in PFCC_IDS_GOOGLE):
        return "PFCC"
    if "lean" in t:
        return "LEAN"
    if "ces" in t:
        return "CES"
    return None


def _pfcc_valido(utm_raw):
    """Regras da skill 'filtros-mqls-pipedrive' pro PFCC: a utm_campaign precisa conter
    'pfcc' (ou um dos IDs do Google), não pode estar vazia/ser um placeholder tipo
    'null'/'n/a', e não pode conter nenhuma das palavras de exclusão."""
    if utm_raw is None:
        return False
    bruto = str(utm_raw).strip()
    t = norm(bruto)
    if t in VALORES_VAZIOS_TEXTO:
        return False
    if any(excl in t for excl in PFCC_EXCLUSOES_CAMPANHA):
        return False
    return "pfcc" in t or any(gid in t for gid in PFCC_IDS_GOOGLE)


def _match_abp_coautoria(deal):
    """ABP e COAUTORIA são identificados pelo campo 'Nome produto' (ou 'Produto'), não pela utm_campaign."""
    for campo in (CF_NOME_PRODUTO, CF_PRODUTO):
        valor = norm(cf_valor(deal, campo) or "")
        if "abp" in valor:
            return "ABP"
        if "coautoria" in valor:
            return "COAUTORIA"
    return None


def classificar_produto(deal):
    """PFCC: regras completas da skill (utm contém pfcc/ID do Google, sem exclusões, sem placeholder).
    LEAN/CES: utm contém a palavra E Pontuação >= 6 (score que só roda pra esses dois).
    ABP/COAUTORIA: pelo campo 'Nome produto'/'Produto'."""
    produto = _match_abp_coautoria(deal)
    if produto:
        return produto

    utm_raw = cf_valor(deal, CF_UTM_CAMPAIGN)
    if _pfcc_valido(utm_raw):
        return "PFCC"

    t = norm(utm_raw or "")
    try:
        pontuacao_raw = cf_valor(deal, CF_PONTUACAO)
        pontuacao_num = float(pontuacao_raw) if pontuacao_raw not in (None, "") else None
    except (TypeError, ValueError):
        pontuacao_num = None

    if pontuacao_num is not None and pontuacao_num >= PONTUACAO_MINIMA_LEAN_CES:
        if "lean" in t:
            return "LEAN"
        if "ces" in t:
            return "CES"
    return None


def classificar_produto_ganho(deal):
    """Só pra negócios GANHOS: prioriza o produto que o cliente efetivamente comprou
    ('Produto' / 'Nome produto'), já que pode ser diferente da campanha de origem
    (utm_campaign) — cliente entra por uma campanha mas fecha em outro produto.
    Cai pra utm_campaign só se os dois campos vierem vazios."""
    for campo in (CF_PRODUTO, CF_NOME_PRODUTO):
        produto = _match_produto_no_texto(cf_valor(deal, campo))
        if produto:
            return produto
    return classificar_produto(deal)


PRODUTOS_TODOS = PRODUTOS + ["Não classificado"]


SQUAD_NOME_PIPELINE = {"mgm": "olympus"}  # nome do funil no Pipedrive
PIPELINE_ID_SNIPER = 88  # ID direto, sem precisar buscar por nome
PIPELINE_ID_NAVIGATOR = 51  # ID direto — só aparece na aba Produtos, não em Perdidos
SQUADS_PRODUTOS = ["mgm", "sniper"]  # squads usados em Perdidos (Olympus/Sniper)
SQUADS_PRODUTOS_ABA = SQUADS_PRODUTOS + ["navigator"]  # squads que aparecem na aba Produtos - Detalhamento


def _pipeline_id_do_squad(squad_interno):
    if squad_interno == "sniper":
        return PIPELINE_ID_SNIPER
    if squad_interno == "navigator":
        return PIPELINE_ID_NAVIGATOR
    return buscar_pipeline_id_por_nome(SQUAD_NOME_PIPELINE[squad_interno])


def _cargo_eh_mql(cargo_raw):
    """Cargo contém um termo da lista MQL — com word-boundary nas siglas curtas,
    pra 'cio'/'cro'/'vp' etc não baterem dentro de palavras comuns tipo 'negócios'."""
    cargo_norm = norm(cargo_raw or "")
    if not cargo_norm:
        return False
    for termo in PALAVRAS_MQL_EXATAS:
        if re.search(r"\b" + re.escape(norm(termo)) + r"\b", cargo_norm):
            return True
    for termo in PALAVRAS_MQL_PREFIXO:
        if re.search(r"\b" + re.escape(norm(termo)), cargo_norm):
            return True
    return False


def analisar_mql_pfcc(ano, mes, hoje):
    """'NOVOS MQL's PFCC' — skill 'filtros-mqls-pipedrive': negócio precisa ser um PFCC
    válido (utm sem exclusões, sem placeholder) + utm_source != 'org' + Cargo contendo
    uma palavra da lista MQL + Data da última aplicação no dia (hoje) ou mês/ano (mês)."""
    inicio_mes = dt.date(ano, mes, 1)
    fim_mes = dt.date(ano + 1, 1, 1) - dt.timedelta(days=1) if mes == 12 else dt.date(ano, mes + 1, 1) - dt.timedelta(days=1)
    desde_iso = f"{inicio_mes.isoformat()}T00:00:00Z"
    ate_iso = f"{fim_mes.isoformat()}T23:59:59Z"

    pipelines = [PIPELINE_ID_SNIPER]
    for nome_pipeline in SQUAD_NOME_PIPELINE.values():  # olympus, elite
        pid = buscar_pipeline_id_por_nome(nome_pipeline)
        if pid is not None:
            pipelines.append(pid)

    variantes_dia = {hoje.isoformat(), hoje.strftime("%d/%m/%Y"), hoje.strftime("%d-%m-%Y")}
    variantes_mes = {f"{ano:04d}-{mes:02d}", f"{mes:02d}/{ano:04d}"}

    vistos = set()
    total_hoje = 0
    total_mes = 0
    total_mes_novos = 0
    total_mes_reaplicados = 0
    for pid in pipelines:
        deals = buscar_deals_por_pipeline(pid, "open")
        for status in ("won", "lost"):
            deals.extend(buscar_deals_por_pipeline(pid, status, desde_iso, ate_iso))
        for d in deals:
            did = d.get("id")
            if did in vistos:
                continue
            vistos.add(did)

            if not _pfcc_valido(cf_valor(d, CF_UTM_CAMPAIGN)):
                continue
            cargo = cf_valor(d, CF_CARGO_NEGOCIO)
            if not (cargo and str(cargo).strip()):
                continue
            if not _cargo_eh_mql(cargo):
                continue

            valor_data = str(cf_valor(d, CF_DATA_ULTIMA_APLICACAO) or "")
            if any(v in valor_data for v in variantes_dia):
                total_hoje += 1
            if any(v in valor_data for v in variantes_mes):
                total_mes += 1
                # Novo: criado no mesmo dia da aplicação. Reaplicação: datas diferentes
                # (ex: aplicação é desse mês, mas o negócio foi criado antes).
                data_aplicacao = _parse_data_campo(cf_valor(d, CF_DATA_ULTIMA_APLICACAO))
                add_brt = to_brt(d.get("add_time"))
                if data_aplicacao and add_brt and add_brt.date() == data_aplicacao:
                    total_mes_novos += 1
                else:
                    total_mes_reaplicados += 1

    return {
        "hoje": total_hoje,
        "mes": total_mes,
        "mes_novos": total_mes_novos,
        "mes_reaplicados": total_mes_reaplicados,
    }


# ---------------------------------------------------------------------------
# ABA "METAS BOARD ACADEMY" — spec-painel-metas-board-academy.md
# Sempre nos 4 pipelines: Sniper(88) + Elite(87) + Olympus(46) + Navigator(51).
# ---------------------------------------------------------------------------
PIPELINE_ID_OLYMPUS_BA = 46
PIPELINE_ID_ELITE_BA = 87
PIPELINES_METAS_BA = {"Sniper": PIPELINE_ID_SNIPER, "Elite": PIPELINE_ID_ELITE_BA,
                       "Olympus": PIPELINE_ID_OLYMPUS_BA, "Navigator": PIPELINE_ID_NAVIGATOR}




def _nome_base_titulo(titulo):
    """Remove o sufixo 'N / M' (aceita variações de espaço ao redor da barra) do título."""
    if not titulo:
        return ""
    m = re.search(r"\s*\d+\s*/\s*\d+\s*$", titulo)
    if m:
        return titulo[: m.start()].strip()
    return titulo.strip()


# ---------- Aba Taxas (só Sniper e Olympus; regras e metas da CRN) ----------
PIPELINES_TAXAS = {"Sniper": PIPELINE_ID_SNIPER, "Olympus": PIPELINE_ID_OLYMPUS_BA}


def _produto_do_lead(d):
    """Produto do lead pela campanha (LN-L, CS-L, PF-L da CRN)."""
    if _lnl.eh_lead_lean(d):
        return "LEAN"
    if _csl.eh_lead_ces(d):
        return "CES"
    if _pfl.eh_lead_pfcc(d):
        return "PFCC"
    return "Outros"


def _universo_leads_ld1(ano, mes):
    """Deals dos funis Sniper e Olympus que podem ser lead do mês: abertos + ganhos/perdidos no mês.
    (Busca leve por funil; o recorte por data da última aplicação vem da LD1 em _leads_do_mes.)"""
    ini = dt.date(ano, mes, 1)
    fim = dt.date(ano, mes, calendar.monthrange(ano, mes)[1])
    desde_iso, ate_iso = f"{ini.isoformat()}T00:00:00Z", f"{fim.isoformat()}T23:59:59Z"
    vistos, deals = set(), []
    for pid in PIPELINES_TAXAS.values():
        for d in (buscar_deals_por_pipeline(pid, "open") + buscar_deals_por_pipeline(pid, "won", desde_iso, ate_iso)
                  + buscar_deals_por_pipeline(pid, "lost", desde_iso, ate_iso)):
            if d.get("id") not in vistos:
                vistos.add(d.get("id"))
                deals.append(d)
    return deals


def _leads_do_mes(ano, mes, hoje, ontem):
    """Leads do mês (LD1, eixo = data da última aplicação) nos funis Sniper e Olympus, em duas visões:
    'todos' (qualquer data de criação do negócio) e 'criados' (negócio criado no próprio mês).
    Tipo = LD2 · MQL = MQ1 · conexão = CX2 (mesma lista de leads)."""
    etapas = _pd.etapas()
    por_id = {v: k for k, v in PIPELINES_TAXAS.items()}

    def zera():
        return {"leads": 0, "novos": 0, "reaplicados": 0, "mql": 0, "_lista": []}

    def visao():
        return {"total": {"mes": zera(), "hoje": zera(), "ontem": zera()}, "por_funil": {f: zera() for f in PIPELINES_TAXAS}}
    out = {"todos": visao(), "criados": visao(), "inconsistentes": 0}
    for d in _universo_leads_ld1(ano, mes):
        funil = por_id.get(d.get("pipeline_id"))
        if not funil:
            continue
        ap = _ld1.data_do_lead(d, "aplicacao")
        if ap is None or (ap.year, ap.month) != (ano, mes):
            continue
        cr = _ld1.data_do_lead(d, "criacao")
        criado_no_mes = cr is not None and (cr.year, cr.month) == (ano, mes)
        tipo = _ld2.tipo_lead(d)
        mql = _mq1.e_mql(d)
        for nome in (("todos", "criados") if criado_no_mes else ("todos",)):
            v = out[nome]
            alvos = [v["total"]["mes"], v["por_funil"][funil]]
            if ap == hoje:
                alvos.append(v["total"]["hoje"])
            if ap == ontem:
                alvos.append(v["total"]["ontem"])
            for a_ in alvos:
                a_["leads"] += 1
                a_["mql"] += 1 if mql else 0
                a_["_lista"].append(d)
                if tipo == "NOVO":
                    a_["novos"] += 1
                elif tipo == "REAPLICADO":
                    a_["reaplicados"] += 1
        if tipo == "INCONSISTENTE":
            out["inconsistentes"] += 1

    def fecha(a_):
        lista = a_.pop("_lista")
        a_["pct_mql"] = round(safe_div(a_["mql"], a_["leads"]) * 100, 1) if a_["leads"] else None
        tx = _cx2.taxa_conexao(lista, etapas)
        a_["conexao"] = round(tx, 1) if tx is not None else None
    for nome in ("todos", "criados"):
        for k in ("mes", "hoje", "ontem"):
            fecha(out[nome]["total"][k])
        for x in out[nome]["por_funil"].values():
            fecha(x)
    return out


def _ganhos_olympus(ano, mes, colaboradores, users_map):
    """Ganhos do Olympus no mês (M1 + squad da venda), com bruto (M2-B) e c/ multiplicador (M2-M), por produto."""
    validos = buscar_deals_ganhos(ano, mes, users_map)
    deals = _ganhos_por_squad(validos, colaboradores, users_map).get("mgm", [])
    por_prod = {}
    for d in deals:
        q = por_prod.setdefault(classificar_produto_ganho(d) or "Não classificado", {"ganhos": 0, "bruto": 0.0, "multi": 0.0})
        q["ganhos"] += 1
        q["bruto"] += _m2.bruto([d])
        q["multi"] += _m2.multiplicador([d])
    return {"qtd": len(deals), "bruto": _m2.bruto(deals), "multi": _m2.multiplicador(deals),
            "por_produto": {p: round_dict(v) for p, v in por_prod.items()}, "validos": validos}


def _sniper_taxas(ano, mes, hoje, ontem, colaboradores, metas, users_map, validos):
    """Sniper: reuniões validadas (M6) vs meta de reuniões da Metas; financeiro pelo Qualificador (M4/M5) e % final (M7-M)."""
    colab_lista = next(iter(colaboradores.values()))["_colab"] if colaboradores else []
    uid_por_nome = {norm(n): i for i, n in users_map.items()}
    nome_por_id = {i: norm(n) for i, n in users_map.items()}
    sdr_nomes = {n for n, m in metas.items() if m.get("papel") == "sdr"}
    sdr_ids = {uid_por_nome[n] for n in sdr_nomes if n in uid_por_nome}
    lideranca_ids = {uid_por_nome[p["nome_norm"]] for p in colab_lista
                     if p["nome_norm"] in uid_por_nome and _h1.nivel(p, colab_lista) in ("head", "team_leader", "gerente")}
    lider_agenda_ids = _m6.lideranca_que_agenda(colab_lista, uid_por_nome)
    sdr_sniper = {n for n in sdr_nomes if colaboradores.get(n, {}).get("subarea") == SQUAD_SDR}
    ids_excl = {uid_por_nome[n] for n in EXCLUIDOS_PAINEL if n in uid_por_nome}
    ids_sniper = ({uid_por_nome[n] for n in sdr_sniper if n in uid_por_nome} | set(lider_agenda_ids)) - ids_excl
    ini, fim = dt.date(ano, mes, 1), dt.date(ano, mes, calendar.monthrange(ano, mes)[1])
    m6 = _m6.carregar_periodo(ini, fim)
    por_resp = _m6.reunioes_validadas(m6["atividades"], ini, fim, deals_validados=m6["deals_validados"],
                                      dono_do_deal=m6["dono_do_deal"], sdr_ids=sdr_ids, lideranca_ids=lideranca_ids,
                                      lideranca_que_agenda_ids=lider_agenda_ids)
    val = {r: v for r, v in por_resp.items() if r in ids_sniper}
    total = sum(len(v) for v in val.values())
    dia = lambda alvo: sum(1 for v in val.values() for a in v if _fuso.atividade_dia(a) == alvo)
    meta_reu = sum(metas[n]["meta_reu"] for n in sdr_sniper)
    opcoes_q = _pd.opcoes_campo(_campo("qualificador"))
    ganhos_sdr = _m4.ganhos_por_sdr(validos, opcoes_q)
    nomes_fin = sdr_sniper | {nome_por_id[i] for i in ids_sniper if i in nome_por_id}
    realizado_fin = sum(_m2.multiplicador(l) for q, l in ganhos_sdr.items() if q in nomes_fin)
    meta_fin = sum(metas[n]["meta_fin"] for n in sdr_sniper)
    pct_reu = _m6.pct_reunioes(total, meta_reu)
    pct_fin = _m3.atingimento(realizado_fin, meta_fin)
    pct_final = _m7.pct_final(pct_reu, pct_fin, ini)
    return {"reunioes": {"realizado": total, "meta": meta_reu, "hoje": dia(hoje), "ontem": dia(ontem),
                         "pct": round(pct_reu, 1) if pct_reu is not None else None},
            "financeiro": {"realizado_multi": round(realizado_fin, 2), "meta": round(meta_fin, 2),
                           "pct": round(pct_fin, 1) if pct_fin is not None else None},
            "pct_final": round(pct_final, 1) if pct_final is not None else None}


def _cv2_por_closer(ano, mes, hoje, colaboradores, metas, users_map):
    """Por closer do Olympus, em duas visões ('todos' os negócios e só os 'criados' no mês):
    - Conversão (CV2): negócios com reunião feita do closer no mês que estão ganhos hoje; versões 'só validadas' e 'todas'.
    - Qualificação (conta do painel, não é regra da CRN): reuniões feitas validadas ÷ reuniões feitas;
      versão Sim+Vazio (M6: só o Não sai) e versão só Sim.
    - Ganhos do mês do closer (M1): quantidade, bruto (M2-B) e c/ multiplicador (M2-M)."""
    from crn.regras._atividades import do_tipo
    from crn.base.texto import responsavel_id
    ini = dt.date(ano, mes, 1)
    fim = min(hoje, dt.date(ano, mes, calendar.monthrange(ano, mes)[1]))
    uid_por_nome = {norm(n): i for i, n in users_map.items()}
    closers = {n: uid_por_nome[n] for n, m in metas.items()
               if m.get("papel") == "closer" and n in uid_por_nome and colaboradores.get(n, {}).get("subarea") == "mgm"}
    atividades = _pd.atividades_do_periodo(ini, fim, tipos=["meeting"], done=True)
    reunioes = do_tipo(atividades, ["reuniao"], ini, fim, so_feitas=True, responsaveis=set(closers.values()), sem_ia=True)
    deals = {d["id"]: d for d in _pd.deals_por_ids({a["deal_id"] for a in reunioes if a.get("deal_id")})}
    status = {i: d.get("status") for i, d in deals.items()}
    validacao = {i: _m6.status_validacao(d) for i, d in deals.items()}          # 'sim' | 'vazio' | 'nao'
    criado_mes = {i for i, d in deals.items()
                  if (lambda c: c is not None and (c.year, c.month) == (ano, mes))(_fuso.data_brasil(d.get("add_time")))}
    por_resp = {}
    for a in reunioes:
        por_resp.setdefault(responsavel_id(a), []).append(a)

    # ganhos do mês por closer (M1), só os do Olympus
    colab_lista = next(iter(colaboradores.values()))["_colab"] if colaboradores else []
    ganhos_closer = _m1.ganhos_por_closer(buscar_deals_ganhos(ano, mes, users_map), colab_lista, _funis_cached(), users_map)

    def ganhos_de(nome, so_criados):
        r = ganhos_closer.get(nome)
        if not r:
            return {"qtd": 0, "bruto": 0.0, "multi": 0.0}
        lista = [d for d in r["deals"] if norm(r["squad_por_deal"].get(d.get("id"), "")) in ("olympus", "mgm")]
        if so_criados:
            lista = [d for d in lista if (lambda c: c is not None and (c.year, c.month) == (ano, mes))(_fuso.data_brasil(d.get("add_time")))]
        return {"qtd": len(lista), "bruto": round(_m2.bruto(lista), 2), "multi": round(_m2.multiplicador(lista), 2)}

    def bloco(lista, ganhos):
        n = len(lista)
        sim = sum(1 for a in lista if validacao.get(a.get("deal_id")) == "sim")
        vazio = sum(1 for a in lista if validacao.get(a.get("deal_id")) == "vazio")
        nao = n - sim - vazio
        pct = lambda x: round(x / n * 100, 1) if n else None
        sem_nao = [a for a in lista if validacao.get(a.get("deal_id")) != "nao"]
        return {"reunioes": n, "sim": sim, "vazio": vazio, "nao": nao,
                "qual_sim_vazio": pct(sim + vazio), "qual_sim": pct(sim),
                "conv_validadas": _cv2.conversao(sem_nao, status), "conv_todas": _cv2.conversao(lista, status),
                "ganhos": ganhos}

    def duas_visoes(lista, nome=None, ganhos_total=None):
        crit = [a for a in lista if a.get("deal_id") in criado_mes]
        if nome is not None:
            return {"todos": bloco(lista, ganhos_de(nome, False)), "criados": bloco(crit, ganhos_de(nome, True))}
        return {"todos": bloco(lista, ganhos_total["todos"]), "criados": bloco(crit, ganhos_total["criados"])}
    linhas = []
    soma = {"todos": {"qtd": 0, "bruto": 0.0, "multi": 0.0}, "criados": {"qtd": 0, "bruto": 0.0, "multi": 0.0}}
    for n, uid in closers.items():
        lista = por_resp.get(uid, [])
        gt, gc = ganhos_de(n, False), ganhos_de(n, True)
        if not lista and not gt["qtd"]:
            continue
        for k, g in (("todos", gt), ("criados", gc)):
            for c in ("qtd", "bruto", "multi"):
                soma[k][c] += g[c]
        linhas.append({"nome": colaboradores[n]["nome_exibicao"], "squad": "Olympus", **duas_visoes(lista, nome=n)})
    linhas.sort(key=lambda x: -(x["todos"]["conv_validadas"]["pct"] or 0))
    return {"closers": linhas, "total": duas_visoes(reunioes, ganhos_total=soma),
            "periodo": f"{ini.strftime('%d/%m')} a {fim.strftime('%d/%m/%Y')}"}


def _taxas_base(ano_param, mes_param):
    hoje = hoje_brt()
    ano, mes = ano_param or hoje.year, mes_param or hoje.month
    ano, mes, colaboradores, metas, aviso = carregar_mes_com_fallback(ano, mes)
    feriados = carregar_feriados()
    e_mes_atual = (ano, mes) == (hoje.year, hoje.month)
    ontem = dia_util_anterior(hoje, feriados)
    return hoje, ano, mes, colaboradores, metas, aviso, feriados, e_mes_atual, ontem


def montar_taxas(ano_param, mes_param):
    """Parte 1 (rápida): metas (Colab × Metas), receita do Olympus, reuniões e % final do Sniper."""
    hoje, ano, mes, colaboradores, metas, aviso, feriados, e_mes_atual, ontem = _taxas_base(ano_param, mes_param)
    users_map = pd_users()
    du = calcular_dias_uteis(ano, mes, feriados, hoje if e_mes_atual else dt.date(ano, mes, calendar.monthrange(ano, mes)[1]))
    oly = _ganhos_olympus(ano, mes, colaboradores, users_map)
    meta_oly = _meta_financeira_squad("mgm", colaboradores, metas)           # A1/J2: Metas, só Closers/IS do Olympus (Colab)
    mtd = _t1.mtd(oly["multi"], meta_oly, du["total"], du["passados"])
    sniper = _sniper_taxas(ano, mes, hoje, ontem, colaboradores, metas, users_map, oly["validos"])
    mtd_reu = _t1.mtd(sniper["reunioes"]["realizado"], sniper["reunioes"]["meta"], du["total"], du["passados"])
    ritmo = round(safe_div(du["passados"], du["total"]) * 100, 1) if e_mes_atual and du.get("total") else None
    return {"taxas": {
        "mes": mes, "ano": ano, "aviso": aviso, "e_mes_atual": e_mes_atual, "ritmo_esperado_pct": ritmo,
        "olympus": {
            "meta": round(meta_oly, 2), "meta_mtd": round(mtd["meta_mtd"], 2),
            "multi": round(oly["multi"], 2), "bruto": round(oly["bruto"], 2),
            "pct_multi": round(safe_div(oly["multi"], meta_oly) * 100, 1) if meta_oly else None,
            "pct_bruto": round(safe_div(oly["bruto"], meta_oly) * 100, 1) if meta_oly else None,
            "pct_mtd": round(mtd["pct"], 1) if mtd["pct"] is not None else None,
            "ganhos": oly["qtd"], "por_produto": oly["por_produto"],
        },
        "sniper": {**sniper, "reunioes_pct_mtd": round(mtd_reu["pct"], 1) if mtd_reu["pct"] is not None else None},
        "ontem_data": ontem.strftime("%d/%m"),
        "carimbo": {"crn_versao": crn.versao(),
                    "recorte": "Squads Sniper e Olympus (Colab do mês) · leads dos funis Sniper e Olympus",
                    "metas": "planilha Metas × Colab do mês: Olympus = meta financeira dos closers (A1/J2); Sniper = meta de reuniões dos SDRs (R2)",
                    "leads": "eixo: data da última aplicação (LD1) · tipo LD2 · MQL MQ1 · conexão CX2 · produto LN-L/CS-L/PF-L",
                    "ganhos": "ganhos válidos do mês pela data de ganho (M1) · bruto M2-B · c/ multiplicador M2-M · reuniões validadas M6 · % final Sniper M7-M",
                    "atualizado": _fuso.agora_brasil().strftime("%d/%m/%Y %H:%M")},
    }}


def montar_taxas_leads(ano_param, mes_param):
    """Parte 2: leads, MQL, conexão, hoje/ontem (Sniper + Olympus), nas visões 'todos' e 'criados no mês'."""
    hoje, ano, mes, _c, _m, _a, _f, e_mes_atual, ontem = _taxas_base(ano_param, mes_param)
    leads = _leads_do_mes(ano, mes, hoje, ontem)
    return {"taxas_leads": {
        "visoes": {n: {"mes": leads[n]["total"]["mes"], "por_funil": leads[n]["por_funil"],
                       "hoje_ontem": {"hoje": leads[n]["total"]["hoje"], "ontem": leads[n]["total"]["ontem"]} if e_mes_atual else None}
                   for n in ("todos", "criados")},
        "inconsistentes": leads["inconsistentes"], "ontem_data": ontem.strftime("%d/%m"),
    }}


def montar_taxas_reabertura(ano_param, mes_param):
    """Reabertura (definição do João): negócios ABERTOS dos funis Sniper e Olympus cuja data da última
    aplicação NÃO está no mês analisado. Foto dos abertos de agora (não é fluxo do mês).
    Devolve a visão 'total' (os dois funis juntos) e uma por funil. Base do %: todos os abertos do funil;
    'pct_com_data' tira os sem data de aplicação. Inclui o detalhamento (lista de negócios) e o diagnóstico dos sem data."""
    hoje, ano, mes, _c, _m, _a, _f, _e, _o = _taxas_base(ano_param, mes_param)
    users_map = pd_users()
    etapas = _pd.etapas()
    fmt = lambda d: d.strftime("%d/%m/%Y") if d else ""
    cont = lambda lista, k: dict(sorted(Counter(i[k] or "(vazio)" for i in lista).items(), key=lambda x: -x[1]))
    por_funil = {f: {"total": 0, "do_mes": 0, "reab": [], "sem": []} for f in PIPELINES_TAXAS}
    for funil, pid in PIPELINES_TAXAS.items():
        for d in buscar_deals_por_pipeline(pid, "open"):
            ap = _ld1.data_do_lead(d, "aplicacao")
            cr = _ld1.data_do_lead(d, "criacao")
            item = {"id": d.get("id"), "funil": funil, "titulo": d.get("title") or "",
                    "etapa": etapas.get(d.get("stage_id"), str(d.get("stage_id"))),
                    "dono": owner_nome(d, users_map) or str(d.get("owner_id") or ""), "aplicacao": fmt(ap), "criado": fmt(cr),
                    "mes_aplicacao": ap.strftime("%m/%Y") if ap else "", "ano_criacao": cr.year if cr else None,
                    "origem": d.get("origin") or "", "criador": users_map.get(d.get("creator_user_id"), str(d.get("creator_user_id") or "")),
                    "url": f"https://boardacademy.pipedrive.com/deal/{d.get('id')}"}
            g = por_funil[funil]
            g["total"] += 1
            if ap is None:
                g["sem"].append(item)
            elif (ap.year, ap.month) == (ano, mes):
                g["do_mes"] += 1
            else:
                g["reab"].append(item)

    def resumo(total, do_mes, reab, sem):
        reab = sorted(reab, key=lambda i: (i["mes_aplicacao"][3:] + i["mes_aplicacao"][:2], i["id"]), reverse=True)
        com_data = total - len(sem)
        return {
            "total_abertos": total, "aplicacao_no_mes": do_mes, "reabertura": len(reab), "sem_data": len(sem),
            "pct": round(len(reab) / total * 100, 1) if total else None,
            "pct_com_data": round(len(reab) / com_data * 100, 1) if com_data else None,
            "por_etapa": cont(reab, "etapa"), "por_dono": cont(reab, "dono"), "por_mes_aplicacao": cont(reab, "mes_aplicacao"),
            "negocios": reab,
            "sem_data_diag": {"por_origem": cont(sem, "origem"), "por_criador": cont(sem, "criador"),
                              "por_ano_criacao": cont(sem, "ano_criacao"), "por_etapa": cont(sem, "etapa"), "negocios": sem},
        }
    visoes = {f: resumo(g["total"], g["do_mes"], g["reab"], g["sem"]) for f, g in por_funil.items()}
    visoes["Total"] = resumo(sum(g["total"] for g in por_funil.values()), sum(g["do_mes"] for g in por_funil.values()),
                             [i for g in por_funil.values() for i in g["reab"]], [i for g in por_funil.values() for i in g["sem"]])
    return {"taxas_reabertura": {"visoes": visoes, "foto_de": _fuso.agora_brasil().strftime("%d/%m/%Y %H:%M")}}


def montar_taxas_cv2(ano_param, mes_param):
    """Parte 3: conversão reunião → ganho por closer do Olympus (CV2)."""
    hoje, ano, mes, colaboradores, metas, _a, _f, _e, _o = _taxas_base(ano_param, mes_param)
    return {"taxas_cv2": _cv2_por_closer(ano, mes, hoje, colaboradores, metas, pd_users())}


def round_dict(d):
    return {k: (round(v, 2) if isinstance(v, float) else v) for k, v in d.items()}



def montar_closers(ano_param, mes_param):
    """Aba Closers: por closer do Olympus, vendido no mês (M2-B bruto e M2-M c/ multiplicador, via M1)
    e quanto falta para a meta financeira (M3). Eixo: data de ganho (Brasília)."""
    hoje = hoje_brt()
    ano, mes = ano_param or hoje.year, mes_param or hoje.month
    ano, mes, colaboradores, metas, aviso = carregar_mes_com_fallback(ano, mes)
    users_map = pd_users()
    validos = buscar_deals_ganhos(ano, mes, users_map)
    colab_lista = next(iter(colaboradores.values()))["_colab"] if colaboradores else []
    por = _m1.ganhos_por_closer(validos, colab_lista, _funis_cached(), users_map)
    linhas, sem_meta = [], {"qtd": 0, "bruto": 0.0, "multi": 0.0}
    for nome, c in colaboradores.items():
        if c["subarea"] != "mgm":
            continue
        deals = por.get(nome, {}).get("deals", [])
        m = metas.get(nome)
        meta = m["meta_fin"] if m and m.get("papel") == "closer" else 0
        bruto, multi = _m2.bruto(deals), _m2.multiplicador(deals)
        if not meta:
            sem_meta["qtd"] += len(deals); sem_meta["bruto"] += bruto; sem_meta["multi"] += multi
            continue
        linhas.append({
            "nome": c["nome_exibicao"], "vendas": len(deals), "meta": meta,
            "bruto": round(bruto, 2), "multi": round(multi, 2),
            "falta_bruto": round(max(0, meta - bruto), 2), "falta_multi": round(max(0, meta - multi), 2),
            "pct_bruto": _m3.atingimento(bruto, meta), "pct_multi": _m3.atingimento(multi, meta),
        })
    # Detalhamento das vendas do dia (hoje, em Brasília), por closer do Olympus que vendeu — só no mês atual.
    vendas_dia = {"data": None, "closers": []}
    if (ano, mes) == (hoje.year, hoje.month):
        vendas_dia["data"] = hoje.isoformat()
        for nome, c in colaboradores.items():
            if c["subarea"] != "mgm":
                continue
            do_dia = [d for d in por.get(nome, {}).get("deals", []) if _fuso.data_brasil(d.get("won_time")) == hoje]
            if not do_dia:
                continue
            do_dia.sort(key=lambda d: str(d.get("won_time")))
            itens = [{"id": d.get("id"), "url": f"https://{PD_DOMAIN}/deal/{d.get('id')}",
                      "titulo": d.get("title") or f"Negócio {d.get('id')}",
                      "hora": _fuso.para_brasil(d.get("won_time")).strftime("%H:%M"),
                      "bruto": round(_m2.bruto([d]), 2), "multi": round(_m2.multiplicador([d]), 2)} for d in do_dia]
            vendas_dia["closers"].append({"nome": c["nome_exibicao"], "qtd": len(itens),
                                          "bruto": round(sum(i["bruto"] for i in itens), 2),
                                          "multi": round(sum(i["multi"] for i in itens), 2), "vendas": itens})
        vendas_dia["closers"].sort(key=lambda r: -r["multi"])
        vendas_dia["total"] = {"qtd": sum(r["qtd"] for r in vendas_dia["closers"]),
                               "bruto": round(sum(r["bruto"] for r in vendas_dia["closers"]), 2),
                               "multi": round(sum(r["multi"] for r in vendas_dia["closers"]), 2)}
    linhas.sort(key=lambda r: -r["multi"])
    tot = {k: round(sum(r[k] for r in linhas), 2) for k in ("meta", "bruto", "multi", "falta_bruto", "falta_multi")}
    tot["vendas"] = sum(r["vendas"] for r in linhas)
    return {"closers": {"mes": mes, "ano": ano, "aviso": aviso, "linhas": linhas, "total": tot,
                        "sem_meta": {k: round(v, 2) for k, v in sem_meta.items()}, "vendas_dia": vendas_dia,
                        "carimbo": {"crn_versao": crn.versao(), "eixo": "data de ganho", "valor": "bruto e c/ multiplicador",
                                    "recorte": "closers do Olympus com meta", "atualizado": _fuso.agora_brasil().strftime("%d/%m/%Y %H:%M")}}}


# ---------- Aba Ganhos (Olympus, detalhado por closer + validação da turma) ----------
CAMPO_TURMA_GENERA = "df386d1fe30c2d50e50cdac0f98cd58dd29674da"   # "Turma Genera" (campo do negócio)


@functools.lru_cache(maxsize=1)
def _opcoes_turma():
    try:
        return _pd.opcoes_campo(CAMPO_TURMA_GENERA)
    except Exception:
        return {}


def _turma_do_deal(d):
    """Texto da(s) turma(s) do campo Turma Genera (seleção múltipla). '' quando vazio.
    Aceita v1 (na raiz, ids separados por vírgula) e v2 (em custom_fields: lista, dict com values, label ou id)."""
    v = d.get(CAMPO_TURMA_GENERA)
    if v in (None, "", [], {}) and isinstance(d.get("custom_fields"), dict):
        v = d["custom_fields"].get(CAMPO_TURMA_GENERA)
    if v in (None, "", [], {}):
        return ""
    ops = _opcoes_turma()

    def texto(x):
        if isinstance(x, dict):
            if x.get("label"):
                return str(x["label"])
            x = x.get("id", x.get("value"))
        if x in (None, ""):
            return ""
        return ops.get(str(x).strip(), str(x).strip())

    if isinstance(v, dict) and isinstance(v.get("values"), list):
        v = v["values"]
    if isinstance(v, dict):
        itens = [v]
    elif isinstance(v, list):
        itens = v
    else:
        itens = [x for x in str(v).split(",")]
    return " ; ".join(t for t in (texto(x) for x in itens) if t)


@functools.lru_cache(maxsize=8)
def _opcoes_do_campo(chave):
    try:
        return _pd.opcoes_campo(chave)
    except Exception:
        return {}


def _nome_produto_do_deal(d):
    """Campo 'Nome produto' (cai no 'Produto' se vazio). Se o campo for de lista, mostra o nome da opção."""
    for chave in (CF_NOME_PRODUTO, CF_PRODUTO):
        v = cf_valor(d, chave)
        if isinstance(v, dict):
            v = v.get("label") or v.get("value")
        if v in (None, "", [], {}):
            continue
        if isinstance(v, list):
            v = ", ".join(str(x.get("label") if isinstance(x, dict) else x) for x in v)
        ops = _opcoes_do_campo(chave)
        partes = [ops.get(x.strip(), x.strip()) for x in str(v).split(",") if x.strip()]
        if partes:
            return " ; ".join(partes)
    return ""


def _erro_turma(turma):
    """None = turma ok. Erro se vazia ou se o nome da turma tem ASSÍNCRONA."""
    if not turma.strip():
        return "Sem turma"
    if "assincron" in norm(turma):
        return "Turma assíncrona"
    return None


def montar_ganhos(ano_param, mes_param, so_erros=False):
    """Aba Ganhos: todos os ganhos válidos do mês (data de ganho, Brasília) dos closers do Olympus,
    por closer (M1/M2 da CRN), com a validação do campo Turma Genera."""
    hoje = hoje_brt()
    ano, mes = ano_param or hoje.year, mes_param or hoje.month
    ano, mes, colaboradores, metas, aviso = carregar_mes_com_fallback(ano, mes)
    users_map = pd_users()
    validos = buscar_deals_ganhos(ano, mes, users_map)
    colab_lista = next(iter(colaboradores.values()))["_colab"] if colaboradores else []
    por = _m1.ganhos_por_closer(validos, colab_lista, _funis_cached(), users_map)
    ids_workshop = _ws1.ganhos_workshop(validos)   # WS1 (CRN): utm_campaign com workshop / sala / WPC (+ parcela irmã)
    closers, linhas_plano = [], []
    for nome, c in colaboradores.items():
        if c["subarea"] != "mgm":
            continue
        deals = sorted(por.get(nome, {}).get("deals", []), key=lambda d: str(d.get("won_time")))
        itens = []
        for d in deals:
            turma = _turma_do_deal(d)
            erro = _erro_turma(turma)
            if so_erros and not erro:
                continue
            ganho = _fuso.para_brasil(d.get("won_time"))
            itens.append({"id": d.get("id"), "url": f"https://{PD_DOMAIN}/deal/{d.get('id')}",
                          "titulo": d.get("title") or f"Negócio {d.get('id')}",
                          "data": ganho.strftime("%d/%m/%Y %H:%M") if ganho else "",
                          "turma": turma, "erro_turma": erro,
                          "produto": _nome_produto_do_deal(d), "workshop": d.get("id") in ids_workshop,
                          "bruto": round(_m2.bruto([d]), 2), "multi": round(_m2.multiplicador([d]), 2)})
        if not itens:
            continue
        closers.append({"nome": c["nome_exibicao"], "qtd": len(itens), "erros": sum(1 for i in itens if i["erro_turma"]), "workshop": sum(1 for i in itens if i["workshop"]),
                        "bruto": round(sum(i["bruto"] for i in itens), 2), "multi": round(sum(i["multi"] for i in itens), 2),
                        "vendas": itens})
    closers.sort(key=lambda r: -r["multi"])
    for c in closers:
        for i in c["vendas"]:
            linhas_plano.append([c["nome"], i["id"], i["titulo"], i["data"], i["produto"], "SIM" if i["workshop"] else "NÃO", i["turma"], i["erro_turma"] or "OK", i["bruto"], i["multi"]])
    tot = {"qtd": sum(c["qtd"] for c in closers), "erros": sum(c["erros"] for c in closers),
           "workshop": sum(1 for c in closers for i in c["vendas"] if i["workshop"]),
           "bruto": round(sum(c["bruto"] for c in closers), 2), "multi": round(sum(c["multi"] for c in closers), 2)}
    return {"ganhos": {"mes": mes, "ano": ano, "aviso": aviso, "closers": closers, "total": tot, "so_erros": so_erros,
                       "carimbo": {"crn_versao": crn.versao(), "eixo": "data de ganho", "valor": "bruto e c/ multiplicador",
                                   "recorte": "closers do Olympus", "atualizado": _fuso.agora_brasil().strftime("%d/%m/%Y %H:%M")}},
            "_linhas": linhas_plano}


def _col_letra(i):
    s = ""
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def gerar_xlsx(abas):
    """xlsx mínimo, sem dependências. abas = [(nome, cabecalho, linhas, larguras)]. Número = célula numérica."""
    import zipfile
    from xml.sax.saxutils import escape

    def celula(ref, v, estilo):
        if isinstance(v, (int, float)) and not isinstance(v, bool):
            return f'<c r="{ref}" s="{estilo}"><v>{v}</v></c>'
        return f'<c r="{ref}" s="{estilo}" t="inlineStr"><is><t xml:space="preserve">{escape(str(v if v is not None else ""))}</t></is></c>'

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml",
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                   '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
                   '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
                   '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
                   + "".join(f'<Override PartName="/xl/worksheets/sheet{n+1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' for n in range(len(abas)))
                   + '</Types>')
        z.writestr("_rels/.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        z.writestr("xl/workbook.xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
                   'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'
                   + "".join(f'<sheet name="{escape(a[0])}" sheetId="{n+1}" r:id="rId{n+1}"/>' for n, a in enumerate(abas)) + '</sheets></workbook>')
        z.writestr("xl/_rels/workbook.xml.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   + "".join(f'<Relationship Id="rId{n+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{n+1}.xml"/>' for n in range(len(abas)))
                   + f'<Relationship Id="rId{len(abas)+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>')
        z.writestr("xl/styles.xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                   '<numFmts count="1"><numFmt numFmtId="164" formatCode="&quot;R$&quot; #,##0.00"/></numFmts>'
                   '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts>'
                   '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>'
                   '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
                   '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
                   '<cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
                   '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>'
                   '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>')
        for n, (nome, cab, linhas, larg) in enumerate(abas):
            rows = ['<row r="1">' + "".join(celula(f"{_col_letra(j)}1", h, 1) for j, h in enumerate(cab)) + "</row>"]
            for k, lin in enumerate(linhas, start=2):
                cels = []
                for j, v in enumerate(lin):
                    moeda = isinstance(v, float) or (cab[j].lower().startswith(("bruto", "c/ mult")) and isinstance(v, (int, float)))
                    cels.append(celula(f"{_col_letra(j)}{k}", v, 2 if moeda else 0))
                rows.append(f'<row r="{k}">' + "".join(cels) + "</row>")
            cols = "<cols>" + "".join(f'<col min="{j+1}" max="{j+1}" width="{w}" customWidth="1"/>' for j, w in enumerate(larg)) + "</cols>"
            z.writestr(f"xl/worksheets/sheet{n+1}.xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                       '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>'
                       + cols + "<sheetData>" + "".join(rows) + "</sheetData></worksheet>")
    return buf.getvalue()


def xlsx_ganhos(ano_param, mes_param, so_erros=False):
    r = montar_ganhos(ano_param, mes_param, so_erros)
    g = r["ganhos"]
    resumo = [[c["nome"], c["qtd"], c["erros"], c["bruto"], c["multi"]] for c in g["closers"]]
    resumo.append(["TOTAL OLYMPUS", g["total"]["qtd"], g["total"]["erros"], g["total"]["bruto"], g["total"]["multi"]])
    abas = [("Ganhos", ["Closer", "ID", "Negócio", "Data do ganho", "Nome do produto", "Workshop", "Turma Genera", "Situação da turma", "Bruto", "C/ multiplicador"],
             r["_linhas"], [24, 10, 48, 18, 34, 11, 34, 18, 16, 18]),
            ("Resumo por closer", ["Closer", "Vendas", "Erros de turma", "Bruto", "C/ multiplicador"], resumo, [26, 10, 16, 16, 18])]
    return gerar_xlsx(abas), f"ganhos_olympus_{g['ano']}-{g['mes']:02d}{'_erros_turma' if so_erros else ''}.xlsx"



# ---------- Forecast por dia e por closer (Olympus): F1 + F2 + F3 + F4 da CRN ----------
_PERDAS_FC_CACHE = {"t": 0.0, "dados": None}


def _perdidos_do_forecast():
    """F3: deals perdidos do filtro de forecast. Busca pesada (filtro inteiro): guarda 10 min em memória."""
    agora = _time.time()
    if _PERDAS_FC_CACHE["dados"] is not None and agora - _PERDAS_FC_CACHE["t"] < 600:
        return _PERDAS_FC_CACHE["dados"]
    dados = _pd.deals_do_filtro(crn.base.config.filtro("forecast"), "lost")
    _PERDAS_FC_CACHE.update(t=agora, dados=dados)
    return dados


def montar_forecast_detalhe():
    hoje = hoje_brt()
    ano, mes = hoje.year, hoje.month
    ano, mes, colaboradores, metas, aviso = carregar_mes_com_fallback(ano, mes)
    users_map = pd_users()
    ini_mes = dt.date(ano, mes, 1)
    abertos = [d for d in buscar_forecast_deals() if squad_do_deal(d, colaboradores, users_map) == "mgm"]
    perdidos = [d for d in _perdidos_do_forecast() if d.get("status") == "lost" and squad_do_deal(d, colaboradores, users_map) == "mgm"]
    ganhos = _ganhos_por_squad(buscar_deals_ganhos(ano, mes, users_map), colaboradores, users_map).get("mgm", [])
    por = {}
    for chave, lista in (("abertos", abertos), ("perdidos", perdidos), ("ganhos", ganhos)):
        for d in lista:
            por.setdefault(owner_nome(d, users_map), {"abertos": [], "perdidos": [], "ganhos": []})[chave].append(d)

    def dia_prev(d):
        return _fuso.data_local(d.get("expected_close_date")) if d.get("expected_close_date") else None

    ANTES = dt.date.min
    def chave_dia(dia):
        return ANTES if dia < ini_mes else dia

    def calcula(g, ini, fim):
        f = _f1.faixas(g["abertos"], ini, fim)
        perda = _f3.perda(g["perdidos"], ini, fim)
        real = _m2.bruto([d for d in g["ganhos"] if ini <= (_fuso.data_brasil(d.get("won_time")) or dt.date.max) <= fim])
        qtd = sum(1 for d in g["abertos"] if (dp := dia_prev(d)) and ini <= dp <= fim and d.get("probability") in (20, 50, 70))
        total = real + f["em_aberto"] + perda
        return {"p20": f[20], "p50": f[50], "p70": f[70], "media": _f2.media_ponderada(f), "em_aberto": f["em_aberto"],
                "realizado": real, "perda": perda, "total_prev": total, "conv": _f4.conversao(real, f["em_aberto"], perda), "qtd": qtd}

    def vazia(r):
        return not (r["em_aberto"] or r["realizado"] or r["perda"])

    def item(d, dia):
        return {"id": d.get("id"), "url": f"https://{PD_DOMAIN}/deal/{d.get('id')}", "titulo": d.get("title") or f"Negócio {d.get('id')}",
                "valor": round(float(_m2.bruto([d])), 2), "dia": dia.isoformat() if dia else ""}

    def negocios(g, ini, fim):
        """Negócios que formam a linha: pipe por faixa (20/50/70), perdidos e ganhos do dia."""
        out = {"p20": [], "p50": [], "p70": [], "perdidos": [], "ganhos": []}
        for d in g["abertos"]:
            dp = dia_prev(d)
            if dp and ini <= dp <= fim and d.get("probability") in (20, 50, 70):
                out["p%d" % d["probability"]].append(item(d, dp))
        for d in g["perdidos"]:
            dp = dia_prev(d)
            if dp and ini <= dp <= fim:
                out["perdidos"].append(item(d, dp))
        for d in g["ganhos"]:
            dg = _fuso.data_brasil(d.get("won_time"))
            if dg and ini <= dg <= fim:
                out["ganhos"].append(item(d, dg))
        for lista in out.values():
            lista.sort(key=lambda x: -x["valor"])
        return out

    def arred(r):
        return {k: (round(v, 2) if isinstance(v, float) else v) for k, v in r.items()}

    dias = set()
    for g in por.values():
        for d in g["abertos"] + g["perdidos"]:
            dp = dia_prev(d)
            if dp:
                dias.add(chave_dia(dp))
        for d in g["ganhos"]:
            dg = _fuso.data_brasil(d.get("won_time"))
            if dg:
                dias.add(chave_dia(dg))
    dias = sorted(dias)

    def janela(k):
        return (dt.date.min, ini_mes - dt.timedelta(days=1)) if k == ANTES else (k, k)

    def nome_exib(n):
        c = colaboradores.get(norm(n))
        return c["nome_exibicao"] if c else (n or "Sem dono")

    todos = {"abertos": [d for g in por.values() for d in g["abertos"]], "perdidos": [d for g in por.values() for d in g["perdidos"]],
             "ganhos": [d for g in por.values() for d in g["ganhos"]]}
    lin_dias = []
    for k in dias:
        ini, fim = janela(k)
        r = calcula(todos, ini, fim)
        if vazia(r):
            continue
        filhos = []
        for n, g in por.items():
            rc = calcula(g, ini, fim)
            if not vazia(rc):
                filhos.append({"nome": nome_exib(n), **arred(rc), "negocios": negocios(g, ini, fim)})
        filhos.sort(key=lambda x: -x["total_prev"])
        lin_dias.append({"dia": "antes" if k == ANTES else k.isoformat(), "hoje": k == hoje, **arred(r), "closers": filhos})
    lin_closers = []
    for n, g in por.items():
        r = calcula(g, dt.date.min, dt.date.max)
        if vazia(r):
            continue
        filhos = []
        for k in dias:
            ini, fim = janela(k)
            rc = calcula(g, ini, fim)
            if not vazia(rc):
                filhos.append({"dia": "antes" if k == ANTES else k.isoformat(), "hoje": k == hoje, **arred(rc), "negocios": negocios(g, ini, fim)})
        lin_closers.append({"nome": nome_exib(n), **arred(r), "dias": filhos})
    lin_closers.sort(key=lambda x: -x["total_prev"])
    return {"forecast_detalhe": {
        "hoje": hoje.isoformat(), "inicio_mes": ini_mes.isoformat(), "dias": lin_dias, "closers": lin_closers,
        "total": arred(calcula(todos, dt.date.min, dt.date.max)),
        "carimbo": {"crn_versao": crn.versao(), "regra": "F1 + F2 + F3 + F4 (CRN)", "valor": "bruto",
                    "atualizado": _fuso.agora_brasil().strftime("%d/%m/%Y %H:%M")}}}



def montar_atingimento_historico(ano, mes, dia_inicio, dia_fim):
    """Só cálculo (não vai pro painel) — reconstrói o Atingimento (%) de cada dia,
    olhando só os negócios que já estavam ganhos até aquela data (won_time <= dia).
    Meta do mês é fixa (não muda dia a dia), só o Realizado acumulado muda."""
    colaboradores = carregar_colaboradores(mes, ano)
    users_map = pd_users()
    ganhos_mes = buscar_deals_ganhos(ano, mes, users_map)

    metas = carregar_metas(mes, ano)

    metas_mes = {s: _meta_financeira_squad(s, colaboradores, metas) for s in SQUADS_FINANCEIROS}
    metas_mes["total"] = sum(metas_mes.values())

    por_dia = []
    for dia in range(dia_inicio, dia_fim + 1):
        data_corte = dt.date(ano, mes, dia)
        realizado = {s: 0.0 for s in SQUADS_FINANCEIROS}
        for d in ganhos_mes:
            won_brt = to_brt(d.get("won_time"))
            if not won_brt or won_brt.date() > data_corte:
                continue
            squad = squad_do_deal(d, colaboradores, users_map)
            if squad in realizado:
                realizado[squad] += float(cf_valor(d, CF_MULTIPLICADOR) or 0)
        total_realizado = sum(realizado.values())
        linha = {"dia": dia}
        for s in SQUADS_FINANCEIROS:
            linha[SQUAD_DISPLAY[s]] = {
                "realizado": round(realizado[s], 2),
                "meta_mes": round(metas_mes[s], 2),
                "atingimento_pct": round(safe_div(realizado[s], metas_mes[s]) * 100, 2) if metas_mes[s] else None,
            }
        linha["Total"] = {
            "realizado": round(total_realizado, 2),
            "meta_mes": round(metas_mes["total"], 2),
            "atingimento_pct": round(safe_div(total_realizado, metas_mes["total"]) * 100, 2) if metas_mes["total"] else None,
        }
        por_dia.append(linha)

    return {"ano": ano, "mes": mes, "por_dia": por_dia}


def _papel_colaborador(nome_dono, colaboradores):
    """Classifica o dono do negócio como SDR/Closer/Outro, via cargo cadastrado na COLAB."""
    colab = colaboradores.get(norm(nome_dono), {})
    cargo = colab.get("cargo", "")
    if "closer" in cargo:
        return "Closer"
    if "sdr" in cargo:
        return "SDR"
    return "Outro"


MAX_NEGOCIOS_POR_COLABORADOR = 25  # evita payload gigante quando tem muito perdido no mês


def _colaboradores_do_motivo(deals, colaboradores, users_map):
    """Agrupa os negócios de um motivo por colaborador (dono), separado por papel (SDR/Closer/Outro)."""
    grupos = {"Closer": {}, "SDR": {}, "Outro": {}}
    for d in deals:
        nome_dono = owner_nome(d, users_map) or "Sem dono"
        papel = _papel_colaborador(nome_dono, colaboradores)
        grupos[papel].setdefault(nome_dono, []).append({
            "id": d.get("id"),
            "url": f"https://{PD_DOMAIN}/deal/{d.get('id')}",
        })
    resultado = {}
    for papel, pessoas in grupos.items():
        lista = [{"nome": nome, "quantidade": len(negocios), "negocios": negocios[:MAX_NEGOCIOS_POR_COLABORADOR]}
                 for nome, negocios in pessoas.items()]
        lista.sort(key=lambda x: x["quantidade"], reverse=True)
        resultado[papel] = lista
    return resultado


def _motivos_com_percentual(motivos_deals, total, colaboradores, users_map):
    """motivos_deals: {motivo: [negócio, ...]} -> lista com quantidade/% + quebra por colaborador."""
    itens = [
        {
            "motivo": motivo,
            "quantidade": len(deals),
            "percentual": round(safe_div(len(deals), total) * 100, 1),
            "colaboradores": _colaboradores_do_motivo(deals, colaboradores, users_map),
        }
        for motivo, deals in motivos_deals.items()
    ]
    itens.sort(key=lambda x: x["quantidade"], reverse=True)
    return itens


# ---- Auditoria de Perdas: quais motivos fazem sentido em cada etapa ----
# "Black List" é aceito em qualquer etapa (regra geral, não precisa repetir abaixo).
MOTIVOS_A_PARTIR_CONTATADO = {
    norm(m) for m in [
        "Sem interesse", "Parou de Responder", "Futuro 30", "Futuro 60", "Futuro 90",
        "Sem agenda / Próximo ano", "Sem condições financeiras", "Sem perfil",
        "Contato Inexistente", "Optou pela concorrência", "Oportunidade de emprego",
        "Cliente não reconheceu valor ou timing para avançar",
    ]
}
ETAPAS_A_PARTIR_CONTATADO = {
    norm(e) for e in [
        "Contatado", "Oportunidade", "Agendados", "No Show",
        "Validação de Reunião", "Validação da Reunião", "Negociação", "Inscrição em andamento",
    ]
}
REGRA_MOTIVOS_POR_ETAPA = {
    norm("Aplicação"): set(),                                    # não é pra ter perdido
    norm("Reabertura"): set(),                                    # suposição: mesma regra da Aplicação — confirmar
    norm("Etapa 1"): {norm("Duplicidade"), norm("Sem perfil")},
    norm("Etapa 2"): set(),                                       # não é pra ter perdido
    norm("Etapa 3"): {norm("Sem retorno")},
}
MOTIVO_BLACK_LIST = norm("Black List")


def _motivos_permitidos_na_etapa(etapa_norm):
    """None = etapa não mapeada (não auditamos); set() = nenhum motivo aceito nessa etapa."""
    if etapa_norm in ETAPAS_A_PARTIR_CONTATADO:
        return MOTIVOS_A_PARTIR_CONTATADO
    if etapa_norm in REGRA_MOTIVOS_POR_ETAPA:
        return REGRA_MOTIVOS_POR_ETAPA[etapa_norm]
    return None


def analisar_perdidos_reunioes_closer(ini, fim, colaboradores, metas, users_map):
    """Perdidos — Reuniões validadas. Universo = o MESMO das Métricas do Sniper (M6, CRN): reuniões feitas
    do SDR, no período, com deal validado (Sim ou vazio). Dessas, os negócios hoje perdidos e o motivo.
    Visão closer: o negócio é do closer que é dono dele hoje."""
    from collections import Counter
    colab_lista = next(iter(colaboradores.values()))["_colab"] if colaboradores else []
    uid_por_nome = {norm(n): i for i, n in users_map.items()}
    sdr_ids = {uid_por_nome[n] for n, m in metas.items() if m.get("papel") == "sdr" and n in uid_por_nome}
    lideranca_ids = {uid_por_nome[p["nome_norm"]] for p in colab_lista
                     if p["nome_norm"] in uid_por_nome and _h1.nivel(p, colab_lista) in ("head", "team_leader", "gerente")}
    lider_agenda_ids = _m6.lideranca_que_agenda(colab_lista, uid_por_nome)
    sdr_sniper_nomes = {n for n, m in metas.items() if m.get("papel") == "sdr" and colaboradores.get(n, {}).get("subarea") == SQUAD_SDR}
    ids_excluidos = {uid_por_nome[n] for n in EXCLUIDOS_PAINEL if n in uid_por_nome}
    ids_sniper = ({uid_por_nome[n] for n in sdr_sniper_nomes if n in uid_por_nome} | set(lider_agenda_ids)) - ids_excluidos
    dados = _m6.carregar_periodo(ini, fim)
    kw = dict(dono_do_deal=dados["dono_do_deal"], sdr_ids=sdr_ids, lideranca_ids=lideranca_ids,
              lideranca_que_agenda_ids=lider_agenda_ids)
    universo = [it for it in _m6.reunioes_com_status(dados["atividades"], ini, fim, status_do_deal=dados["status_do_deal"], **kw)
                if it["responsavel"] in ids_sniper]
    contagem = Counter(it["status"] for it in universo)
    validadas = [it for it in universo if it["validada"]]      # = as validadas das Métricas do Sniper
    deals = {d["id"]: d for d in dados["deals"]}
    closer_do_deal = {}          # deal → closer (quem fez a reunião na reabertura, senão o dono atual do deal)
    reunioes_por_closer = Counter()
    for it in validadas:
        i = it["deal_id"]
        cid = it["closer_reabertura"] or dados["dono_do_deal"].get(i)
        closer_do_deal.setdefault(i, cid)
        reunioes_por_closer[closer_do_deal[i]] += 1
    deals_val = list(closer_do_deal)
    perdidos = [i for i in deals_val if deals[i].get("status") == "lost"]

    def motivos_de(ids):
        por_motivo = {}
        for i in ids:
            por_motivo.setdefault((deals[i].get("lost_reason") or "").strip() or "Sem motivo", []).append(i)
        itens = []
        for motivo, lista in por_motivo.items():
            por_closer = {}
            for i in lista:
                por_closer.setdefault(users_map.get(closer_do_deal[i], "—"), []).append(
                    {"id": i, "url": f"https://{PD_DOMAIN}/deal/{i}"})
            itens.append({
                "motivo": motivo, "quantidade": len(lista),
                "percentual": round(safe_div(len(lista), len(ids)) * 100, 1),
                "colaboradores": {"Closer": sorted(
                    [{"nome": n, "quantidade": len(v), "negocios": v[:MAX_NEGOCIOS_POR_COLABORADOR]} for n, v in por_closer.items()],
                    key=lambda x: -x["quantidade"]), "SDR": [], "Outro": []},
            })
        return sorted(itens, key=lambda x: -x["quantidade"])

    por_closer = []
    for cid, qtd in reunioes_por_closer.most_common():
        meus = [i for i in deals_val if closer_do_deal[i] == cid]
        perd = [i for i in meus if i in set(perdidos)]
        por_closer.append({"nome": users_map.get(cid, str(cid)), "reunioes": qtd, "negocios": len(meus),
                           "perdidos": len(perd), "pct_perdidos": round(safe_div(len(perd), len(meus)) * 100, 1),
                           "motivos": motivos_de(perd)})
    return {
        "periodo_inicio": ini.isoformat(), "periodo_fim": fim.isoformat(),
        "reunioes_feitas": sum(contagem.values()), "status_campo": {"sim": contagem.get("sim", 0), "vazio": contagem.get("vazio", 0),
                                                           "nao": contagem.get("nao", 0)},
        "reunioes_validadas": len(validadas), "negocios": len(deals_val), "perdidos": len(perdidos),
        "pct_perdidos": round(safe_div(len(perdidos), len(deals_val)) * 100, 1),
        "motivos": motivos_de(perdidos), "por_closer": por_closer,
    }


def analisar_perdidos_periodo(data_inicio, data_fim, colaboradores, users_map, responsavel_norm=None, squad_unico=None):
    """Versão da análise 'Perdidos — Geral' com período customizado (não o mês inteiro)
    e filtro opcional por responsável (dono do negócio). squad_unico restringe a busca
    a só um funil (usado pra papéis não-admin, que só podem ver o próprio funil)."""
    desde_iso = f"{data_inicio.isoformat()}T00:00:00Z"
    ate_iso = f"{data_fim.isoformat()}T23:59:59Z"

    motivos_geral = {}
    total = 0
    squads_para_buscar = [squad_unico] if squad_unico else SQUADS_PRODUTOS
    for squad_interno in squads_para_buscar:
        pipeline_id = _pipeline_id_do_squad(squad_interno)
        if pipeline_id is None:
            continue
        perdidos = buscar_deals_por_pipeline(pipeline_id, "lost", desde_iso, ate_iso)
        for d in perdidos:
            lost_brt = to_brt(d.get("lost_time"))
            if not lost_brt:
                continue
            data_perda = lost_brt.date()
            if not (data_inicio <= data_perda <= data_fim):
                continue
            if responsavel_norm and norm(owner_nome(d, users_map)) != responsavel_norm:
                continue
            total += 1
            motivo = (d.get("lost_reason") or "").strip() or "Sem motivo"
            motivos_geral.setdefault(motivo, []).append(d)

    return {
        "total": total,
        "motivos": _motivos_com_percentual(motivos_geral, total, colaboradores, users_map),
        "periodo_inicio": data_inicio.isoformat(),
        "periodo_fim": data_fim.isoformat(),
    }


def analisar_perdidos(ano, mes, hoje, colaboradores, users_map):
    """Perdidos do dia/mês + motivo de perda (quantidade, % e quebra por colaborador SDR/Closer),
    geral e por funil (Olympus/Elite/Sniper), + Auditoria de Perdas (motivos fora da regra por etapa)."""
    inicio_mes = dt.date(ano, mes, 1)
    fim_mes = dt.date(ano + 1, 1, 1) - dt.timedelta(days=1) if mes == 12 else dt.date(ano, mes + 1, 1) - dt.timedelta(days=1)
    desde_iso = f"{inicio_mes.isoformat()}T00:00:00Z"
    ate_iso = f"{fim_mes.isoformat()}T23:59:59Z"

    por_funil = {}
    motivos_geral = {}  # motivo -> [negócio, ...]
    total_mes_geral = 0
    total_hoje_geral = 0
    auditoria_geral = {}  # etapa -> {motivo: [negócio, ...]}
    responsaveis_vistos = set()

    for squad_interno in SQUADS_PRODUTOS:
        pipeline_id = _pipeline_id_do_squad(squad_interno)
        motivos_funil = {}
        total_mes = 0
        total_hoje = 0
        auditoria_funil = {}
        if pipeline_id is not None:
            perdidos = buscar_deals_por_pipeline(pipeline_id, "lost", desde_iso, ate_iso)
            stages_map = buscar_stages_pipeline(pipeline_id)
            for d in perdidos:
                lost_brt = to_brt(d.get("lost_time"))
                if not lost_brt or (lost_brt.year, lost_brt.month) != (ano, mes):
                    continue
                total_mes += 1
                if lost_brt.date() == hoje:
                    total_hoje += 1
                responsaveis_vistos.add(owner_nome(d, users_map) or "Sem dono")
                motivo = (d.get("lost_reason") or "").strip() or "Sem motivo"
                motivos_funil.setdefault(motivo, []).append(d)
                motivos_geral.setdefault(motivo, []).append(d)

                # Auditoria: o motivo faz sentido pra etapa em que o negócio estava?
                motivo_norm = norm(motivo)
                if motivo_norm == MOTIVO_BLACK_LIST:
                    continue  # aceito em qualquer etapa
                etapa_info = stages_map.get(d.get("stage_id"))
                if not etapa_info:
                    continue
                permitidos = _motivos_permitidos_na_etapa(etapa_info["norm"])
                if permitidos is None:
                    continue  # etapa não mapeada, não auditamos
                if motivo_norm not in permitidos:
                    etapa_nome = etapa_info["nome"]
                    auditoria_funil.setdefault(etapa_nome, {}).setdefault(motivo, []).append(d)
                    auditoria_geral.setdefault(etapa_nome, {}).setdefault(motivo, []).append(d)

        por_funil[squad_interno] = {
            "total_mes": total_mes,
            "total_hoje": total_hoje,
            "motivos": _motivos_com_percentual(motivos_funil, total_mes, colaboradores, users_map),
            "auditoria": [
                {
                    "etapa": etapa,
                    "total": sum(len(v) for v in m.values()),
                    "motivos": _motivos_com_percentual(m, sum(len(v) for v in m.values()), colaboradores, users_map),
                }
                for etapa, m in sorted(auditoria_funil.items(), key=lambda kv: sum(len(v) for v in kv[1].values()), reverse=True)
            ],
        }
        total_mes_geral += total_mes
        total_hoje_geral += total_hoje

    return {
        "geral": {
            "total_mes": total_mes_geral,
            "total_hoje": total_hoje_geral,
            "motivos": _motivos_com_percentual(motivos_geral, total_mes_geral, colaboradores, users_map),
            "auditoria": [
                {
                    "etapa": etapa,
                    "total": sum(len(v) for v in m.values()),
                    "motivos": _motivos_com_percentual(m, sum(len(v) for v in m.values()), colaboradores, users_map),
                }
                for etapa, m in sorted(auditoria_geral.items(), key=lambda kv: sum(len(v) for v in kv[1].values()), reverse=True)
            ],
        },
        "por_funil": {SQUAD_DISPLAY[s]: por_funil[s] for s in SQUADS_PRODUTOS},
        "responsaveis": sorted(responsaveis_vistos),
    }


def _item_deal(d):
    return {
        "id": d.get("id"),
        "titulo": d.get("title") or f"Negócio {d.get('id')}",
        "valor": float(d.get("value") or 0),
        "url": f"https://{PD_DOMAIN}/deal/{d.get('id')}",
    }


CATEGORIAS_PRODUTO = ["abertos", "perdidos_mes", "perdidos_hoje", "ganhos_mes", "ganhos_hoje", "novos_hoje", "novos_ontem", "novos_mes", "reaplicacoes_hoje", "reaplicacoes_mes"]


def _parse_data_campo(valor):
    """Converte o valor bruto de um campo de data (ISO ou BR) num date. None se não der pra ler."""
    if not valor:
        return None
    texto = str(valor)[:10]
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y"):
        try:
            return dt.datetime.strptime(texto, fmt).date()
        except ValueError:
            continue
    return None


def produtos_em_aberto_por_squad(ano, mes, hoje, ontem, retornar_detalhes=False):
    """Por produto e squad (Olympus/Elite/Sniper/Navigator), buscando direto por pipeline (funil):
    contagens de Abertos, Perdidos (mês/hoje) e Ganhos (mês/hoje) — Sniper e Navigator não têm Ganhos.
    Tudo classificado pela utm_campaign, sem depender da COLAB/cargo.
    Se retornar_detalhes=True, mantém a lista completa (com link) em vez de só o número."""
    detalhes = {s: {p: {c: [] for c in CATEGORIAS_PRODUTO} for p in PRODUTOS_TODOS}
                for s in SQUADS_PRODUTOS_ABA}

    inicio_mes = dt.date(ano, mes, 1)
    fim_mes = dt.date(ano + 1, 1, 1) - dt.timedelta(days=1) if mes == 12 else dt.date(ano, mes + 1, 1) - dt.timedelta(days=1)
    desde_iso = f"{inicio_mes.isoformat()}T00:00:00Z"
    ate_iso = f"{fim_mes.isoformat()}T23:59:59Z"

    for squad_interno in SQUADS_PRODUTOS_ABA:
        pipeline_id = _pipeline_id_do_squad(squad_interno)
        tem_ganhos = squad_interno != "sniper"
        if pipeline_id is None:
            continue

        abertos = buscar_deals_por_pipeline(pipeline_id, "open")
        for d in abertos:
            produto = classificar_produto(d) or "Não classificado"
            detalhes[squad_interno][produto]["abertos"].append(_item_deal(d))

        # limitado ao mês selecionado (update_time) — senão baixaria o histórico inteiro do funil
        ganhos = []
        if tem_ganhos:
            ganhos = buscar_deals_por_pipeline(pipeline_id, "won", desde_iso, ate_iso)
            for d in ganhos:
                won_brt = to_brt(d.get("won_time"))
                if not won_brt or (won_brt.year, won_brt.month) != (ano, mes):
                    continue
                produto = classificar_produto_ganho(d) or "Não classificado"
                item = _item_deal(d)
                detalhes[squad_interno][produto]["ganhos_mes"].append(item)
                if won_brt.date() == hoje:
                    detalhes[squad_interno][produto]["ganhos_hoje"].append(item)

        perdidos = buscar_deals_por_pipeline(pipeline_id, "lost", desde_iso, ate_iso)
        for d in perdidos:
            lost_brt = to_brt(d.get("lost_time"))
            if not lost_brt or (lost_brt.year, lost_brt.month) != (ano, mes):
                continue
            produto = classificar_produto(d) or "Não classificado"
            item = _item_deal(d)
            detalhes[squad_interno][produto]["perdidos_mes"].append(item)
            if lost_brt.date() == hoje:
                detalhes[squad_interno][produto]["perdidos_hoje"].append(item)

        # Novos Leads (hoje/ontem/mês) — só faz sentido pra Sniper e Navigator (pedido do usuário).
        # Pela data de criação do negócio ("Negócio criado em" / add_time).
        if squad_interno in ("sniper", "navigator"):
            vistos_novos = set()
            for d in abertos + ganhos + perdidos:
                did = d.get("id")
                if did in vistos_novos:
                    continue
                vistos_novos.add(did)
                produto = classificar_produto(d) or "Não classificado"
                add_brt = to_brt(d.get("add_time"))
                if add_brt and add_brt.date() == hoje:
                    detalhes[squad_interno][produto]["novos_hoje"].append(_item_deal(d))
                if add_brt and add_brt.date() == ontem:
                    detalhes[squad_interno][produto]["novos_ontem"].append(_item_deal(d))
                if add_brt and (add_brt.year, add_brt.month) == (ano, mes):
                    detalhes[squad_interno][produto]["novos_mes"].append(_item_deal(d))

                # Reaplicação: "Data da última aplicação" != "Negócio criado em" (datas diferentes)
                data_aplicacao = _parse_data_campo(cf_valor(d, CF_DATA_ULTIMA_APLICACAO))
                if data_aplicacao and add_brt and data_aplicacao != add_brt.date():
                    if data_aplicacao == hoje:
                        detalhes[squad_interno][produto]["reaplicacoes_hoje"].append(_item_deal(d))
                    if (data_aplicacao.year, data_aplicacao.month) == (ano, mes):
                        detalhes[squad_interno][produto]["reaplicacoes_mes"].append(_item_deal(d))

    if retornar_detalhes:
        return detalhes

    # números pra todo mundo, mas a lista (id + link) fica pros GANHOS e NOVOS LEADS
    resultado = {}
    for s in SQUADS_PRODUTOS_ABA:
        resultado[s] = {}
        for p in PRODUTOS_TODOS:
            resultado[s][p] = {c: len(detalhes[s][p][c]) for c in CATEGORIAS_PRODUTO}
            for chave in ("ganhos_mes", "ganhos_hoje", "novos_hoje", "novos_ontem", "novos_mes", "reaplicacoes_hoje", "reaplicacoes_mes"):
                resultado[s][p][f"{chave}_lista"] = [
                    {"id": item["id"], "url": item["url"]} for item in detalhes[s][p][chave]
                ]
    return resultado


def montar_resposta_perdidos_periodo(mes_param, ano_param, perdidos_inicio, perdidos_fim, perdidos_responsavel, papel):
    """Resposta leve — só pro filtro de período/responsável da seção 'Perdidos — Geral'.
    Não refaz o painel inteiro (evita timeout): busca só colaboradores + usuários.
    Exige login (papel != None); papéis não-admin ficam restritos ao próprio funil."""
    if papel is None:
        return {"erro": "Login necessário pra ver a aba Perdidos."}
    hoje = hoje_brt()
    ano, mes = ano_param or hoje.year, mes_param or hoje.month
    ano, mes, colaboradores, _metas, _aviso = carregar_mes_com_fallback(ano, mes)
    users_map = pd_users()
    data_ini = dt.date.fromisoformat(perdidos_inicio)
    data_fim_p = dt.date.fromisoformat(perdidos_fim)
    resp_norm = norm(perdidos_responsavel) if perdidos_responsavel else None
    squad_unico = None if papel == "admin" else PAPEL_PARA_SQUAD_INTERNO.get(papel)
    if papel != "admin" and squad_unico is None:
        return {"erro": "Papel de acesso inválido."}
    return {
        "perdidos_periodo": analisar_perdidos_periodo(data_ini, data_fim_p, colaboradores, users_map, resp_norm, squad_unico)
    }




def filtrar_painel_por_papel(res, papel):
    """Segmentação por equipe (servidor): admin vê tudo; olympus só Olympus; sniper só Sniper (+ Navigator nos Produtos,
    que compõem os Novos Leads do Sniper). O dado das outras equipes nem sai do servidor."""
    if papel == "admin":
        return res
    zero_mql = {"hoje": 0, "mes": 0, "mes_novos": 0, "mes_reaplicados": 0}
    zero_reapl = {"hoje": 0, "mes": 0, "taxa_mes_pct": 0}
    if papel == "olympus":
        manter = {"Olympus", "Total"}
        res["squads"] = {k: v for k, v in res["squads"].items() if k in manter}
        res["produtos_em_aberto_detalhes"] = {k: v for k, v in res["produtos_em_aberto_detalhes"].items() if k == "Olympus"}
        res["previsto_hoje_detalhes"] = {k: v for k, v in res["previsto_hoje_detalhes"].items() if k in manter}
        if isinstance(res.get("forecast_mes"), dict):
            res["forecast_mes"]["squads"] = {k: v for k, v in res["forecast_mes"]["squads"].items() if k == "Olympus"}
        res["debug_previsto_hoje_deals"] = {k: v for k, v in res["debug_previsto_hoje_deals"].items() if k == "Olympus"}
        res["debug_closers"] = {k: v for k, v in res["debug_closers"].items() if k == "Olympus"}
        res["mql_pfcc"], res["reaplicacoes"] = zero_mql, zero_reapl
        for k in ("debug_sniper", "debug_sniper_financeiro"):
            res.pop(k, None)
        if isinstance(res.get("carimbo"), dict):
            res["carimbo"]["squads"] = "Olympus"
    elif papel == "sniper":
        res["squads"] = {k: v for k, v in res["squads"].items() if k == "Sniper"}
        res["produtos_em_aberto_detalhes"] = {k: v for k, v in res["produtos_em_aberto_detalhes"].items() if k in ("Sniper", "Navigator")}
        res["previsto_hoje_detalhes"] = {}
        res["forecast_mes"] = {"squads": {}}
        res["debug_previsto_hoje_deals"] = {}
        res["debug_closers"] = {}
        if isinstance(res.get("carimbo"), dict):
            res["carimbo"]["squads"] = "Sniper"
    else:
        raise PermissionError("Papel sem acesso ao painel.")
    return res


def montar_painel(ano_param=None, mes_param=None, papel=None):
    hoje = hoje_brt()
    ano, mes = ano_param or hoje.year, mes_param or hoje.month
    e_mes_atual = (ano, mes) == (hoje.year, hoje.month)

    feriados = carregar_feriados()
    ano, mes, colaboradores, metas, aviso_periodo = carregar_mes_com_fallback(ano, mes)
    e_mes_atual = (ano, mes) == (hoje.year, hoje.month)
    # Mês fechado (fallback): compara com o mês anterior até o último dia do mês mostrado.
    comparar_mes_passado = e_mes_atual or bool(aviso_periodo)
    data_ref = hoje if e_mes_atual else dt.date(ano, mes, calendar.monthrange(ano, mes)[1])
    du = calcular_dias_uteis(ano, mes, feriados)
    # Se não sobra nenhum dia útil DEPOIS de hoje, mas hoje ainda é dia útil,
    # considera hoje como "1 dia" pra não zerar o Meta/Dia 100% no último dia do mês.
    if e_mes_atual:
        # dia atual conta como "1 dia" quando não sobra nenhum depois dele (último dia útil do mês)
        dias_restantes_p100 = du["restantes"] if du["restantes"] > 0 else (1 if eh_dia_util(hoje, feriados) else 0)
    else:
        # mês já fechado: não existe "dias restantes", então usa o total de dias úteis do mês
        dias_restantes_p100 = du["total"]

    users_map = pd_users()
    deals_ganhos = buscar_deals_ganhos(ano, mes, users_map)

    ontem = dia_util_anterior(hoje, feriados)
    prox_dia_util = proximo_dia_util(hoje, feriados)

    # ---- Financeiro: Olympus (mgm) — M1/M2 (CRN) ----
    squads_fin = {s: {"bruto": 0.0, "multi": 0.0, "ontem": 0.0, "hoje": 0.0, "ontem_bruto": 0.0, "hoje_bruto": 0.0} for s in SQUADS_FINANCEIROS}
    ganhos_por_sq = _ganhos_por_squad(deals_ganhos, colaboradores, users_map)
    for squad, lista in ganhos_por_sq.items():
        if squad not in squads_fin:
            continue
        squads_fin[squad]["bruto"] = _m2.bruto(lista)
        squads_fin[squad]["multi"] = _m2.multiplicador(lista)
        for chave, dia in (("ontem", ontem), ("hoje", hoje)):
            do_dia = [d for d in lista if _fuso.data_brasil(d.get("won_time")) == dia]
            squads_fin[squad][chave] = _m2.multiplicador(do_dia)
            squads_fin[squad][chave + "_bruto"] = _m2.bruto(do_dia)

    # ---- Previsto (forecast) hoje/ontem — F1/F2 (CRN), só faz sentido no mês atual ----
    if e_mes_atual:
        forecast_abertos = buscar_forecast_deals()
        pool_previsto = forecast_abertos
        previsto_hoje = valor_previsto_por_squad(pool_previsto, colaboradores, users_map, hoje)
        previsto_ontem = valor_previsto_por_squad(pool_previsto, colaboradores, users_map, ontem)
        em_aberto_hoje = valor_abertos_por_squad(pool_previsto, colaboradores, users_map, hoje)
    else:
        pool_previsto = []
        forecast_abertos = []
        previsto_hoje = {s: {"p20": 0.0, "p50": 0.0, "p70": 0.0, "media": 0.0} for s in SQUADS_FINANCEIROS}
        previsto_ontem = {s: {"p20": 0.0, "p50": 0.0, "p70": 0.0, "media": 0.0} for s in SQUADS_FINANCEIROS}
        em_aberto_hoje = {s: 0.0 for s in SQUADS_FINANCEIROS}

    def meta_squad(squad_interno):
        return _meta_financeira_squad(squad_interno, colaboradores, metas)

    # ---- Comparativo "mesmo dia do mês passado" — só no mês atual ----
    squads_mes_passado = {s: 0.0 for s in SQUADS_FINANCEIROS}
    squads_mes_passado_bruto = {s: 0.0 for s in SQUADS_FINANCEIROS}
    squads_mes_passado_atingimento = {s: 0.0 for s in SQUADS_FINANCEIROS}
    mes_passado_rotulo = None
    colaboradores_mp, metas_mp, ano_passado, mes_passado, dia_alvo_mes_passado = None, None, None, None, None
    if comparar_mes_passado:
        ano_passado = ano - 1 if mes == 1 else ano
        mes_passado = 12 if mes == 1 else mes - 1
        ultimo_dia_mes_passado = calendar.monthrange(ano_passado, mes_passado)[1]
        dia_alvo_mes_passado = min(data_ref.day, ultimo_dia_mes_passado)
        data_corte_mes_passado = dt.date(ano_passado, mes_passado, dia_alvo_mes_passado)
        mes_passado_rotulo = data_corte_mes_passado.strftime("%d/%m")

        # Time e meta de QUEM ESTAVA no squad naquele mês (Colab/Metas do mês, R1/R2)
        colaboradores_mp = carregar_colaboradores(mes_passado, ano_passado)
        metas_mp = carregar_metas(mes_passado, ano_passado)

        def meta_squad_mp(squad_interno):
            return _meta_financeira_squad(squad_interno, colaboradores_mp, metas_mp)

        deals_ganhos_mes_passado = [
            d for d in buscar_deals_ganhos(ano_passado, mes_passado, users_map)
            if (_fuso.data_brasil(d.get("won_time")) or data_corte_mes_passado) <= data_corte_mes_passado
        ]
        for squad, lista in _ganhos_por_squad(deals_ganhos_mes_passado, colaboradores_mp, users_map).items():
            if squad in squads_mes_passado:
                squads_mes_passado[squad] = _m2.multiplicador(lista)
                squads_mes_passado_bruto[squad] = _m2.bruto(lista)
        for s in SQUADS_FINANCEIROS:
            meta_mp_s = meta_squad_mp(s)
            squads_mes_passado_atingimento[s] = round(safe_div(squads_mes_passado[s], meta_mp_s) * 100, 2) if meta_mp_s else 0.0

    # MTD (T1): meta até D-1 (dias úteis passados = A2), realizado até agora.
    ritmo_100 = safe_div(du["passados"], du["total"])

    # Prazo do gap intermediário (40%) — parâmetro do painel (não é regra da CRN)
    dias_no_mes_calendario = calendar.monthrange(ano, mes)[1]
    dia_metade = math.ceil(dias_no_mes_calendario / 2)
    prazo_gap_intermediario = dt.date(ano, mes, dia_metade)

    dias_uteis_primeira_metade = 0
    d = dt.date(ano, mes, 1)
    while d <= prazo_gap_intermediario:
        if eh_dia_util(d, feriados):
            dias_uteis_primeira_metade += 1
        d += dt.timedelta(days=1)

    if e_mes_atual:
        restantes_prazo = 0
        d = hoje + dt.timedelta(days=1)
        while d <= prazo_gap_intermediario:
            if eh_dia_util(d, feriados):
                restantes_prazo += 1
            d += dt.timedelta(days=1)
        dias_restantes_p40 = restantes_prazo if restantes_prazo > 0 else (1 if eh_dia_util(hoje, feriados) else 0)
    else:
        restantes_prazo = 0
        dias_restantes_p40 = dias_uteis_primeira_metade

    hoje_dentro_prazo = 1 if (e_mes_atual and hoje <= prazo_gap_intermediario and eh_dia_util(hoje, feriados)) else 0
    ritmo_prazo = safe_div(du["passados"], du["passados"] + hoje_dentro_prazo + restantes_prazo)

    resultado = {
        "squads": {}, "geradoEm": dt.datetime.now(dt.timezone.utc).isoformat(),
        "mes": mes, "ano": ano, "e_mes_atual": e_mes_atual,
        "crn_versao": crn.versao(),
        "aviso_periodo": aviso_periodo,
    }

    rotulo_financeiro = dict(SQUAD_DISPLAY)

    for squad_interno in SQUADS_FINANCEIROS:
        meta_mes = meta_squad(squad_interno)
        meta_dia = safe_div(meta_mes, du["total"])
        bruto = squads_fin[squad_interno]["bruto"]
        multi = squads_fin[squad_interno]["multi"]
        onde_100 = _t1.mtd(multi, meta_mes, du["total"], du["passados"])["meta_mtd"]
        onde_40 = (PCT_GAP_INTERMEDIARIO * meta_mes) * ritmo_prazo
        gap_100 = max(0.0, meta_mes - multi)
        gap_40 = max(0.0, (PCT_GAP_INTERMEDIARIO * meta_mes) - multi)
        meta_dia_40 = safe_div(gap_40, dias_restantes_p40)
        meta_dia_100 = safe_div(gap_100, dias_restantes_p100)
        gap_100_bruto = max(0.0, meta_mes - bruto)
        meta_dia_100_bruto = safe_div(gap_100_bruto, dias_restantes_p100)

        resultado["squads"][rotulo_financeiro[squad_interno]] = {
            "meta_mes": round(meta_mes, 2),
            "meta_dia": round(meta_dia, 2),
            "realizado_bruto": round(bruto, 2),
            "realizado_multiplicador": round(multi, 2),
            "onde_deveria_100": round(onde_100, 2),
            "onde_deveria_40": round(onde_40, 2),
            "atingimento": round(safe_div(multi, meta_mes) * 100, 2),
            "gap_100": round(gap_100, 2),
            "gap_40": round(gap_40, 2),
            "meta_dia_40": round(meta_dia_40, 2),
            "meta_dia_100": round(meta_dia_100, 2),
            "gap_100_bruto": round(gap_100_bruto, 2),
            "meta_dia_100_bruto": round(meta_dia_100_bruto, 2),
            "ontem": round(squads_fin[squad_interno]["ontem"], 2),
            "hoje": round(squads_fin[squad_interno]["hoje"], 2),
            "ontem_bruto": round(squads_fin[squad_interno]["ontem_bruto"], 2),
            "hoje_bruto": round(squads_fin[squad_interno]["hoje_bruto"], 2),
            "previsto_hoje_20": round(previsto_hoje.get(squad_interno, {}).get("p20", 0.0), 2),
            "previsto_hoje_50": round(previsto_hoje.get(squad_interno, {}).get("p50", 0.0), 2),
            "previsto_hoje_70": round(previsto_hoje.get(squad_interno, {}).get("p70", 0.0), 2),
            "previsto_hoje_media": round(previsto_hoje.get(squad_interno, {}).get("media", 0.0), 2),
            "previsto_ontem_20": round(previsto_ontem.get(squad_interno, {}).get("p20", 0.0), 2),
            "previsto_ontem_50": round(previsto_ontem.get(squad_interno, {}).get("p50", 0.0), 2),
            "previsto_ontem_70": round(previsto_ontem.get(squad_interno, {}).get("p70", 0.0), 2),
            "previsto_ontem_media": round(previsto_ontem.get(squad_interno, {}).get("media", 0.0), 2),
            "em_aberto_hoje": round(em_aberto_hoje.get(squad_interno, 0.0), 2),
            "mes_passado_mesmo_dia": round(squads_mes_passado.get(squad_interno, 0.0), 2),
            "mes_passado_bruto": round(squads_mes_passado_bruto.get(squad_interno, 0.0), 2),
            "mes_passado_atingimento": squads_mes_passado_atingimento.get(squad_interno, 0.0),
        }

    total_meta_mes = sum(resultado["squads"][rotulo_financeiro[s]]["meta_mes"] for s in SQUADS_FINANCEIROS)
    total_bruto = sum(resultado["squads"][rotulo_financeiro[s]]["realizado_bruto"] for s in SQUADS_FINANCEIROS)
    total_multi = sum(resultado["squads"][rotulo_financeiro[s]]["realizado_multiplicador"] for s in SQUADS_FINANCEIROS)
    total_ontem = sum(resultado["squads"][rotulo_financeiro[s]]["ontem"] for s in SQUADS_FINANCEIROS)
    total_hoje = sum(resultado["squads"][rotulo_financeiro[s]]["hoje"] for s in SQUADS_FINANCEIROS)
    total_ontem_bruto = sum(resultado["squads"][rotulo_financeiro[s]]["ontem_bruto"] for s in SQUADS_FINANCEIROS)
    total_hoje_bruto = sum(resultado["squads"][rotulo_financeiro[s]]["hoje_bruto"] for s in SQUADS_FINANCEIROS)
    campos_previsto = ["previsto_hoje_20", "previsto_hoje_50", "previsto_hoje_70", "previsto_hoje_media",
                        "previsto_ontem_20", "previsto_ontem_50", "previsto_ontem_70", "previsto_ontem_media",
                        "em_aberto_hoje", "mes_passado_mesmo_dia", "mes_passado_bruto"]
    totais_previsto = {
        campo: sum(resultado["squads"][rotulo_financeiro[s]][campo] for s in SQUADS_FINANCEIROS)
        for campo in campos_previsto
    }
    total_gap_40 = max(0.0, (PCT_GAP_INTERMEDIARIO * total_meta_mes) - total_multi)
    resultado["squads"]["Total"] = {
        "meta_mes": round(total_meta_mes, 2),
        "meta_dia": round(safe_div(total_meta_mes, du["total"]), 2),
        "realizado_bruto": round(total_bruto, 2),
        "realizado_multiplicador": round(total_multi, 2),
        "onde_deveria_100": round(_t1.mtd(total_multi, total_meta_mes, du["total"], du["passados"])["meta_mtd"], 2),
        "onde_deveria_40": round((PCT_GAP_INTERMEDIARIO * total_meta_mes) * ritmo_prazo, 2),
        "atingimento": round(safe_div(total_multi, total_meta_mes) * 100, 2),
        "gap_100": round(max(0.0, total_meta_mes - total_multi), 2),
        "gap_40": round(total_gap_40, 2),
        "meta_dia_40": round(safe_div(total_gap_40, dias_restantes_p40), 2),
        "meta_dia_100": round(safe_div(max(0.0, total_meta_mes - total_multi), dias_restantes_p100), 2),
        "gap_100_bruto": round(max(0.0, total_meta_mes - total_bruto), 2),
        "meta_dia_100_bruto": round(safe_div(max(0.0, total_meta_mes - total_bruto), dias_restantes_p100), 2),
        "ontem": round(total_ontem, 2),
        "hoje": round(total_hoje, 2),
        "ontem_bruto": round(total_ontem_bruto, 2),
        "hoje_bruto": round(total_hoje_bruto, 2),
        **{k: round(v, 2) for k, v in totais_previsto.items()},
        "mes_passado_atingimento": round(
            safe_div(sum(squads_mes_passado.values()), sum(meta_squad_mp(s) for s in SQUADS_FINANCEIROS)) * 100, 2
        ) if comparar_mes_passado else 0.0,
    }
    resultado["mes_passado_rotulo"] = mes_passado_rotulo

    # ---- Forecast do mês (F1 + F2, CRN): realizado + previsto de hoje até o fim do mês, contra a meta ----
    forecast_mes = {}
    if e_mes_atual:
        fim_do_mes = dt.date(ano, mes, calendar.monthrange(ano, mes)[1])
        por_squad_fc = _deals_por_squad_forecast(pool_previsto, colaboradores, users_map)
        soma = {"p20": 0.0, "p50": 0.0, "p70": 0.0, "media": 0.0, "em_aberto": 0.0, "realizado_bruto": 0.0, "meta_mes": 0.0}
        for s_int in SQUADS_FINANCEIROS:
            rot = rotulo_financeiro[s_int]
            linha_sq = resultado["squads"].get(rot)
            if not linha_sq:
                continue
            f = _f1.faixas(por_squad_fc.get(s_int, []), hoje, fim_do_mes)
            item = {"p20": f[20], "p50": f[50], "p70": f[70], "media": _f2.media_ponderada(f), "em_aberto": f["em_aberto"],
                    "realizado_bruto": linha_sq["realizado_bruto"], "meta_mes": linha_sq["meta_mes"]}
            for k in ("p20", "p50", "p70"):   # valor ponderado = valor do pipe × probabilidade
                item[k + "_pond"] = item[k] * int(k[1:]) / 100
            for k in list(soma) + ["p20_pond", "p50_pond", "p70_pond"]:
                soma[k] = soma.get(k, 0.0) + item[k]
            forecast_mes[rot] = item
        if len(forecast_mes) > 1:
            forecast_mes["Total"] = dict(soma)
        for item in forecast_mes.values():
            item["projecao_bruto"] = item["realizado_bruto"] + item["media"]
            item["teto_bruto"] = item["realizado_bruto"] + item["em_aberto"]
            item["pct_atual"] = safe_div(item["realizado_bruto"], item["meta_mes"]) * 100
            item["pct_projecao"] = safe_div(item["projecao_bruto"], item["meta_mes"]) * 100
            item["falta_apos_forecast"] = max(0.0, item["meta_mes"] - item["projecao_bruto"])
            for k in list(item):
                item[k] = round(item[k], 2)
    resultado["forecast_mes"] = {"hoje": hoje.isoformat(), "fim": dt.date(ano, mes, calendar.monthrange(ano, mes)[1]).isoformat(),
                                 "squads": forecast_mes}

    # ---- Sniper: reuniões — M6 (CRN) ----
    colab_lista = next(iter(colaboradores.values()))["_colab"] if colaboradores else []
    uid_por_nome = {norm(n): i for i, n in users_map.items()}
    sdr_nomes = {n for n, m in metas.items() if m.get("papel") == "sdr"}
    sdr_ids = {uid_por_nome[n] for n in sdr_nomes if n in uid_por_nome}
    lideranca_ids = {uid_por_nome[p["nome_norm"]] for p in colab_lista
                     if p["nome_norm"] in uid_por_nome and _h1.nivel(p, colab_lista) in ("head", "team_leader", "gerente")}
    lider_agenda_ids = _m6.lideranca_que_agenda(colab_lista, uid_por_nome)
    sdr_sniper_nomes = {n for n in sdr_nomes if colaboradores.get(n, {}).get("subarea") == SQUAD_SDR}
    ids_excluidos = {uid_por_nome[n] for n in EXCLUIDOS_PAINEL if n in uid_por_nome}
    ids_sniper = (({uid_por_nome[n] for n in sdr_sniper_nomes if n in uid_por_nome}) | set(lider_agenda_ids)) - ids_excluidos
    nome_por_id = {i: norm(n) for i, n in users_map.items()}

    ini_mes = dt.date(ano, mes, 1)
    fim_mes = dt.date(ano, mes, calendar.monthrange(ano, mes)[1])
    dados_m6 = _m6.carregar_periodo(ini_mes, fim_mes)
    kw_m6 = dict(dono_do_deal=dados_m6["dono_do_deal"], sdr_ids=sdr_ids, lideranca_ids=lideranca_ids,
                 lideranca_que_agenda_ids=lider_agenda_ids)
    por_resp = _m6.reunioes_validadas(dados_m6["atividades"], ini_mes, fim_mes,
                                      deals_validados=dados_m6["deals_validados"], **kw_m6)
    validadas_sniper = {r: v for r, v in por_resp.items() if r in ids_sniper}
    validadas_total = sum(len(v) for v in validadas_sniper.values())
    d_ontem_util = ontem
    validadas_hoje = sum(1 for v in validadas_sniper.values() for a in v if _fuso.atividade_dia(a) == hoje)
    validadas_dia_anterior_util = sum(1 for v in validadas_sniper.values() for a in v if _fuso.atividade_dia(a) == d_ontem_util)

    # Previsto (FR1): agendadas para o dia, feitas ou não, do SDR
    previsto_hoje_reu = previsto_ontem_reu = 0
    if e_mes_atual:
        ativ_prev = _pd.atividades_do_periodo(min(d_ontem_util, hoje), hoje, tipos=[crn.base.config.tipo_atividade("reuniao")])
        previsto_hoje_reu = sum(len(v) for r, v in _fr1.previstas(ativ_prev, hoje, ids_sniper).items())
        previsto_ontem_reu = sum(len(v) for r, v in _fr1.previstas(ativ_prev, d_ontem_util, ids_sniper).items())

    # Conferência por SDR (universo da M6 antes da validação)
    universo = _m6.reunioes_com_status(dados_m6["atividades"], ini_mes, fim_mes,
                                       status_do_deal=dados_m6["status_do_deal"], **kw_m6)
    nao_validadas_por_resp = {}
    for item in universo:
        if not item["validada"]:
            nao_validadas_por_resp[item["responsavel"]] = nao_validadas_por_resp.get(item["responsavel"], 0) + 1

    meta_reunioes = sum(metas[n]["meta_reu"] for n in sdr_sniper_nomes)
    meta_dia_reu = safe_div(meta_reunioes, du["total"])
    onde_100_reu = _t1.mtd(validadas_total, meta_reunioes, du["total"], du["passados"])["meta_mtd"]
    onde_40_reu = (PCT_GAP_INTERMEDIARIO * meta_reunioes) * ritmo_prazo
    gap_100_reu = max(0.0, meta_reunioes - validadas_total)

    # ---- Sniper: mesmo comparativo do mês passado (M6 com Colab/Metas daquele mês) ----
    validadas_mes_passado = 0
    meta_reunioes_mes_passado = 0.0
    if comparar_mes_passado and colaboradores_mp is not None:
        colab_mp = next(iter(colaboradores_mp.values()))["_colab"] if colaboradores_mp else []
        ini_mp = dt.date(ano_passado, mes_passado, 1)
        corte_mp = dt.date(ano_passado, mes_passado, dia_alvo_mes_passado)
        sdr_nomes_mp = {n for n, m in metas_mp.items() if m.get("papel") == "sdr"}
        sdr_ids_mp = {uid_por_nome[n] for n in sdr_nomes_mp if n in uid_por_nome}
        lid_ids_mp = {uid_por_nome[p["nome_norm"]] for p in colab_mp
                      if p["nome_norm"] in uid_por_nome and _h1.nivel(p, colab_mp) in ("head", "team_leader", "gerente")}
        lid_ag_mp = _m6.lideranca_que_agenda(colab_mp, uid_por_nome)
        sdr_sniper_mp = {n for n in sdr_nomes_mp if colaboradores_mp.get(n, {}).get("subarea") == SQUAD_SDR}
        ids_sniper_mp = ({uid_por_nome[n] for n in sdr_sniper_mp if n in uid_por_nome} | set(lid_ag_mp)) - ids_excluidos
        dados_mp = _m6.carregar_periodo(ini_mp, corte_mp)
        por_resp_mp = _m6.reunioes_validadas(dados_mp["atividades"], ini_mp, corte_mp,
                                             deals_validados=dados_mp["deals_validados"],
                                             dono_do_deal=dados_mp["dono_do_deal"], sdr_ids=sdr_ids_mp,
                                             lideranca_ids=lid_ids_mp, lideranca_que_agenda_ids=lid_ag_mp)
        validadas_mes_passado = sum(len(v) for r, v in por_resp_mp.items() if r in ids_sniper_mp)
        meta_reunioes_mes_passado = sum(metas_mp[n]["meta_reu"] for n in sdr_sniper_mp)
    atingimento_sniper_mes_passado = round(safe_div(validadas_mes_passado, meta_reunioes_mes_passado) * 100, 2) if meta_reunioes_mes_passado else 0.0

    gap_40_reu = max(0.0, (PCT_GAP_INTERMEDIARIO * meta_reunioes) - validadas_total)
    meta_dia_40_reu = safe_div(gap_40_reu, dias_restantes_p40)
    meta_dia_100_reu = safe_div(gap_100_reu, dias_restantes_p100)

    # ---- Sniper: financeiro — M4/M5 (CRN): ganhos do campo Qualificador (G7), meta só dos SDRs (R2) ----
    opcoes_q = _pd.opcoes_campo(_campo("qualificador"))
    ganhos_sdr = _m4.ganhos_por_sdr(deals_ganhos, opcoes_q)
    meta_fin_por_pessoa = {n: metas[n]["meta_fin"] for n in sdr_sniper_nomes}
    meta_fin_sniper = sum(meta_fin_por_pessoa.values())
    # A1: no Sniper o resultado é do time todo — a venda qualificada por líder/head do Sniper também entra
    # no realizado (a meta financeira continua sendo só a dos SDRs).
    nomes_fin_sniper = sdr_sniper_nomes | {nome_por_id[i] for i in ids_sniper if i in nome_por_id}
    realizado_fin_por_qualificador = {q: _m2.multiplicador(lista) for q, lista in ganhos_sdr.items() if q in nomes_fin_sniper}
    realizado_fin_sniper = sum(realizado_fin_por_qualificador.values())
    resultado["debug_sniper_financeiro"] = {
        "meta_por_pessoa": meta_fin_por_pessoa,
        "realizado_multi_por_qualificador": {k: round(v, 2) for k, v in realizado_fin_por_qualificador.items()},
    }
    pct_reu = _m6.pct_reunioes(validadas_total, meta_reunioes)
    pct_fin = _m3.atingimento(realizado_fin_sniper, meta_fin_sniper)
    atingimento_financeiro = pct_fin or 0.0
    atingimento_final = _m7.pct_final(pct_reu, pct_fin, ini_mes) or 0.0

    resultado["squads"]["Sniper"] = {
        "meta_financeira": round(meta_fin_sniper, 2),
        "realizado_financeiro": round(realizado_fin_sniper, 2),
        "atingimento_financeiro": round(atingimento_financeiro, 2),
        "atingimento_final": round(atingimento_final, 2),
        "meta_mes_reunioes": meta_reunioes,
        "meta_dia_reunioes": round(meta_dia_reu, 2),
        "realizado_reunioes": validadas_total,
        # Conferência por SDR (M6): contadas e reuniões fora por "Reunião Validada? = Não"
        "reunioes_por_sdr": sorted(
            [{
                "nome": (colaboradores.get(nome_por_id.get(r, ""), {}).get("nome_exibicao") or nome_por_id.get(r, str(r)).title()),
                "meta": (metas.get(nome_por_id.get(r, "")) or {}).get("meta_reu", 0),
                "contadas": len(validadas_sniper.get(r, [])),
                "deal_fora_da_lista": nao_validadas_por_resp.get(r, 0),
                "dono_igual": 0,
                "nao_concluida": 0,
            } for r in ids_sniper],
            key=lambda x: -x["contadas"]),
        "realizado_reunioes_ate_ontem": validadas_total - validadas_hoje,
        "mes_passado_reunioes": validadas_mes_passado,
        "mes_passado_atingimento": atingimento_sniper_mes_passado,
        "onde_deveria_100": round(onde_100_reu, 2),
        "onde_deveria_40": round(onde_40_reu, 2),
        "atingimento": round(safe_div(validadas_total, meta_reunioes) * 100, 2),
        "gap_100": round(gap_100_reu, 2),
        "gap_40": round(gap_40_reu, 2),
        "meta_dia_40": round(meta_dia_40_reu, 2),
        "meta_dia_100": round(meta_dia_100_reu, 2),
        "reunioes_hoje": validadas_hoje,
        "dia_anterior_reunioes": validadas_dia_anterior_util,
        "previsto_hoje": previsto_hoje_reu,
        "previsto_ontem": previsto_ontem_reu,
        "gap_hoje": max(0, previsto_hoje_reu - validadas_hoje),
        "gap_ontem": max(0, previsto_ontem_reu - validadas_dia_anterior_util),
        "novos_leads_hoje": 0,   # preenchido mais abaixo, reaproveitando o cálculo de Produtos
        "novos_leads_ontem": 0,
    }

    resultado["premissas"] = {
        "dias_uteis_total": du["total"],
        "dias_uteis_passados": du["passados"],
        "dias_uteis_restantes": du["restantes"],
        "dias_restantes_p100": dias_restantes_p100,
        "prazo_gap_intermediario": prazo_gap_intermediario.isoformat(),
        "percentual_gap_intermediario": PCT_GAP_INTERMEDIARIO,
        "proximo_dia_util": prox_dia_util.isoformat(),
        "ritmo_100_pct": round(ritmo_100 * 100, 1),
        "ritmo_40_pct": round(ritmo_prazo * 100, 1),
    }
    if e_mes_atual:
        produtos_detalhes = produtos_em_aberto_por_squad(ano, mes, hoje, ontem)
    else:
        produtos_detalhes = {
            s: {p: {**{c: 0 for c in CATEGORIAS_PRODUTO}, "ganhos_mes_lista": [], "ganhos_hoje_lista": [],
                     "novos_hoje_lista": [], "novos_ontem_lista": [], "novos_mes_lista": [],
                     "reaplicacoes_hoje_lista": [], "reaplicacoes_mes_lista": []}
                for p in PRODUTOS_TODOS}
            for s in SQUADS_PRODUTOS_ABA
        }
    resultado["produtos_em_aberto_detalhes"] = {
        SQUAD_DISPLAY[s]: produtos_detalhes[s] for s in SQUADS_PRODUTOS_ABA
    }
    # Novos Leads (hoje/ontem) do Sniper na aba Métricas = soma dos funis Sniper+Navigator
    # (únicos onde Novos Leads faz sentido) — assim os dois nunca divergem.
    novos_leads_hoje = sum(
        produtos_detalhes[s][p]["novos_hoje"] for s in ("sniper", "navigator") for p in PRODUTOS_TODOS
    )
    novos_leads_ontem = sum(
        produtos_detalhes[s][p]["novos_ontem"] for s in ("sniper", "navigator") for p in PRODUTOS_TODOS
    )
    resultado["squads"]["Sniper"]["novos_leads_hoje"] = novos_leads_hoje
    resultado["squads"]["Sniper"]["novos_leads_ontem"] = novos_leads_ontem

    total_reaplicacoes_mes = sum(
        produtos_detalhes[s][p]["reaplicacoes_mes"] for s in ("sniper", "navigator") for p in PRODUTOS_TODOS
    )
    total_reaplicacoes_hoje = sum(
        produtos_detalhes[s][p]["reaplicacoes_hoje"] for s in ("sniper", "navigator") for p in PRODUTOS_TODOS
    )
    total_aplicacoes_mes = sum(
        produtos_detalhes[s][p]["novos_mes"] for s in ("sniper", "navigator") for p in PRODUTOS_TODOS
    ) + total_reaplicacoes_mes
    resultado["reaplicacoes"] = {
        "hoje": total_reaplicacoes_hoje,
        "mes": total_reaplicacoes_mes,
        "taxa_mes_pct": round(safe_div(total_reaplicacoes_mes, total_aplicacoes_mes) * 100, 1),
    }

    if e_mes_atual:
        resultado["mql_pfcc"] = analisar_mql_pfcc(ano, mes, hoje)
    else:
        resultado["mql_pfcc"] = {"hoje": 0, "mes": 0, "mes_novos": 0, "mes_reaplicados": 0}

    if e_mes_atual:
        resultado["perdidos_analise"] = analisar_perdidos(ano, mes, hoje, colaboradores, users_map)
    else:
        resultado["perdidos_analise"] = {
            "geral": {"total_mes": 0, "total_hoje": 0, "motivos": [], "auditoria": []},
            "por_funil": {SQUAD_DISPLAY[s]: {"total_mes": 0, "total_hoje": 0, "motivos": [], "auditoria": []} for s in SQUADS_PRODUTOS},
        }
    resultado["perdidos_analise"] = filtrar_perdidos_por_papel(resultado["perdidos_analise"], papel)
    resultado["papel_usuario"] = papel

    debug_previsto_hoje_deals = {s: [] for s in SQUADS_FINANCEIROS}
    previsto_hoje_por_bucket = {s: {"20": [], "50": [], "70": []} for s in SQUADS_FINANCEIROS}
    if e_mes_atual:
        alvo_iso = hoje.isoformat()
        vistos_dbg = set()
        for d in pool_previsto:
            did = d.get("id")
            if did in vistos_dbg:
                continue
            vistos_dbg.add(did)
            if (d.get("expected_close_date") or "")[:10] != alvo_iso:
                continue
            squad = squad_do_deal(d, colaboradores, users_map)
            try:
                prob = int(float(d.get("probability")))
            except (TypeError, ValueError):
                prob = None
            debug_previsto_hoje_deals.setdefault(squad, []).append({
                "id": did,
                "titulo": d.get("title"),
                "dono": owner_nome(d, users_map),
                "status": d.get("status"),
                "probability": prob,
                "valor": float(d.get("value") or 0),
            })
            if squad in previsto_hoje_por_bucket and prob in (20, 50, 70):
                previsto_hoje_por_bucket[squad][str(prob)].append({
                    "id": did,
                    "titulo": d.get("title") or f"Negócio {did}",
                    "url": f"https://{PD_DOMAIN}/deal/{did}",
                    "valor": float(d.get("value") or 0),
                })
    resultado["debug_previsto_hoje_deals"] = {
        SQUAD_DISPLAY.get(s, s): v[:30] for s, v in debug_previsto_hoje_deals.items() if s in SQUADS_FINANCEIROS
    }

    def _monta_bucket(lista):
        return {
            "quantidade": len(lista),
            "valor_total": round(sum(n["valor"] for n in lista), 2),
            "negocios": sorted(lista, key=lambda n: n["valor"], reverse=True)[:MAX_NEGOCIOS_POR_COLABORADOR],
        }

    resultado["previsto_hoje_detalhes"] = {
        SQUAD_DISPLAY[s]: {
            "20": _monta_bucket(previsto_hoje_por_bucket[s]["20"]),
            "50": _monta_bucket(previsto_hoje_por_bucket[s]["50"]),
            "70": _monta_bucket(previsto_hoje_por_bucket[s]["70"]),
        }
        for s in SQUADS_FINANCEIROS
    }
    resultado["previsto_hoje_detalhes"]["Total"] = {
        bucket: _monta_bucket([n for s in SQUADS_FINANCEIROS for n in previsto_hoje_por_bucket[s][bucket]])
        for bucket in ("20", "50", "70")
    }


    resultado["debug_closers"] = {
        SQUAD_DISPLAY[s]: sorted([
            {
                "nome": colaboradores[nome]["nome_exibicao"],
                "cargo": colaboradores[nome]["cargo"],
                "meta_financeira": metas.get(nome, {}).get("meta_fin", 0),
            }
            for nome in colaboradores
            if colaboradores[nome]["subarea"] == s
            and (metas.get(nome) or {}).get("papel") == "closer"
        ], key=lambda x: x["nome"])
        for s in SQUADS_FINANCEIROS
    }

    resultado["debug_forecast"] = {
        "total_pool_previsto": len(pool_previsto),
        "total_forecast_abertos_todos_status": len(forecast_abertos),
    }
    resultado["debug_sniper"] = {
        "atividades_m6_no_periodo": len(dados_m6["atividades"]),
        "deals_das_reunioes": len(dados_m6["deals"]),
        "responsaveis_sniper_contados": {nome_por_id.get(r, str(r)): len(v) for r, v in sorted(validadas_sniper.items(), key=lambda kv: -len(kv[1]))},
        "reunioes_fora_por_validada_nao": {nome_por_id.get(r, str(r)): n for r, n in nao_validadas_por_resp.items() if r in ids_sniper},
    }
    # Carimbo de parâmetros (CLAUDE.md da CRN, seção 5)
    resultado["carimbo"] = {
        "crn_versao": crn.versao(),
        "eixo": "ganho: data de ganho (BRT) · reuniões: data da reunião (BRT)",
        "valor": "c/ multiplicador (principal) e bruto",
        "recorte": "com meta (Metas do mês)",
        "squads": "Olympus e Sniper",
        "atualizado": dt.datetime.now(_fuso.TZ_BR).strftime("%d/%m/%Y %H:%M") if hasattr(_fuso, "TZ_BR") else _fuso.agora_brasil().strftime("%d/%m/%Y %H:%M"),
    }
    return filtrar_painel_por_papel(resultado, papel)


# ---------------------------------------------------------------------------
# HANDLER (Vercel Python runtime)
# ---------------------------------------------------------------------------

class handler(BaseHTTPRequestHandler):
    def do_GET(self):
        if _ERRO_CRN:
            self._responder_erro_crn()
            return
        try:
            from urllib.parse import urlparse, parse_qs
            query = parse_qs(urlparse(self.path).query)
            rota = query.get("route", [None])[0]

            if rota == "me":
                self._responder_me()
                return

            if rota == "crn_versao":
                # CRN: GET /crn-versao, público, só a versão das regras (nenhum dado)
                body = json.dumps({"versao": crn.versao()}).encode("utf-8")
                self.send_response(200)
                self.send_header("Content-Type", "application/json; charset=utf-8")
                self.send_header("Access-Control-Allow-Origin", "*")
                self.end_headers()
                self.wfile.write(body)
                return

            mes_param = int(query["mes"][0]) if "mes" in query else None
            ano_param = int(query["ano"][0]) if "ano" in query else None

            # Segmentação por equipe: tudo exige login. taxas/históricos = só admin; closers = admin e olympus.
            sessao = sessao_da_requisicao(self.headers)
            papel_sessao = sessao["papel"] if sessao else None
            negado = None
            if papel_sessao is None:
                negado = (401, "Login necessário.")
            elif rota in ("taxas", "taxas_leads", "taxas_cv2", "taxas_reabertura", "atingimento_historico") and papel_sessao != "admin":
                negado = (403, "Sem acesso a esta aba.")
            elif rota in ("closers", "perdidos_reunioes", "ganhos", "ganhos_xlsx", "forecast_detalhe") and papel_sessao not in ("admin", "olympus"):
                negado = (403, "Sem acesso a esta aba.")
            if negado:
                body = json.dumps({"erro": negado[1], "login_necessario": negado[0] == 401}, ensure_ascii=False).encode("utf-8")
                self.send_response(negado[0])
                self.send_header("Content-Type", "application/json; charset=utf-8")
                self.send_header("Access-Control-Allow-Origin", "*")
                self.end_headers()
                self.wfile.write(body)
                return

            if rota in ("taxas", "taxas_leads", "taxas_cv2", "taxas_reabertura"):
                payload = {"taxas": montar_taxas, "taxas_leads": montar_taxas_leads, "taxas_cv2": montar_taxas_cv2,
                           "taxas_reabertura": montar_taxas_reabertura}[rota](ano_param, mes_param)
                body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
                self.send_response(200)
                self.send_header("Content-Type", "application/json; charset=utf-8")
                self.send_header("Access-Control-Allow-Origin", "*")
                self.end_headers()
                self.wfile.write(body)
                return

            if rota == "perdidos_reunioes":
                hoje_r = hoje_brt()
                a_, m_ = ano_param or hoje_r.year, mes_param or hoje_r.month
                ini_r = dt.date(a_, m_, 1)
                fim_r = min(dt.date(a_, m_, calendar.monthrange(a_, m_)[1]), hoje_r) if (a_, m_) == (hoje_r.year, hoje_r.month) \
                    else dt.date(a_, m_, calendar.monthrange(a_, m_)[1])
                di, df = query.get("perdidos_inicio", [None])[0], query.get("perdidos_fim", [None])[0]
                if di and df:
                    ini_r, fim_r = dt.date.fromisoformat(di), dt.date.fromisoformat(df)
                _, _, colab_r, metas_r, _ = carregar_mes_com_fallback(a_, m_)
                payload = {"perdidos_reunioes": analisar_perdidos_reunioes_closer(ini_r, fim_r, colab_r, metas_r, pd_users())}
                payload["perdidos_reunioes"]["carimbo"] = {"crn_versao": crn.versao(), "regra": "M6 (mesmas reuniões validadas das Métricas: Sim ou vazio)",
                                                           "atualizado": _fuso.agora_brasil().strftime("%d/%m/%Y %H:%M")}
                body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
                self.send_response(200)
                self.send_header("Content-Type", "application/json; charset=utf-8")
                self.send_header("Access-Control-Allow-Origin", "*")
                self.end_headers()
                self.wfile.write(body)
                return

            if rota == "ganhos":
                so_erros = query.get("so_erros", ["0"])[0] == "1"
                payload = montar_ganhos(ano_param, mes_param, so_erros)
                payload.pop("_linhas", None)
                body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
                self.send_response(200)
                self.send_header("Content-Type", "application/json; charset=utf-8")
                self.send_header("Access-Control-Allow-Origin", "*")
                self.end_headers()
                self.wfile.write(body)
                return

            if rota == "ganhos_xlsx":
                dados, nome_arq = xlsx_ganhos(ano_param, mes_param, query.get("so_erros", ["0"])[0] == "1")
                self.send_response(200)
                self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                self.send_header("Content-Disposition", f'attachment; filename="{nome_arq}"')
                self.send_header("Access-Control-Allow-Origin", "*")
                self.end_headers()
                self.wfile.write(dados)
                return

            if rota == "forecast_detalhe":
                body = json.dumps(montar_forecast_detalhe(), ensure_ascii=False).encode("utf-8")
                self.send_response(200)
                self.send_header("Content-Type", "application/json; charset=utf-8")
                self.send_header("Access-Control-Allow-Origin", "*")
                self.end_headers()
                self.wfile.write(body)
                return

            if rota == "closers":
                payload = montar_closers(ano_param, mes_param)
                body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
                self.send_response(200)
                self.send_header("Content-Type", "application/json; charset=utf-8")
                self.send_header("Access-Control-Allow-Origin", "*")
                self.end_headers()
                self.wfile.write(body)
                return

            if rota == "atingimento_historico":
                dia_inicio = int(query.get("dia_inicio", [1])[0])
                dia_fim = int(query.get("dia_fim", [8])[0])
                payload = montar_atingimento_historico(ano_param or 2026, mes_param or 8, dia_inicio, dia_fim)
                body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
                self.send_response(200)
                self.send_header("Content-Type", "application/json; charset=utf-8")
                self.send_header("Access-Control-Allow-Origin", "*")
                self.end_headers()
                self.wfile.write(body)
                return
            perdidos_inicio = query.get("perdidos_inicio", [None])[0]
            perdidos_fim = query.get("perdidos_fim", [None])[0]
            perdidos_responsavel = query.get("perdidos_responsavel", [None])[0]

            sessao = sessao_da_requisicao(self.headers)
            papel = sessao["papel"] if sessao else None

            if perdidos_inicio and perdidos_fim:
                # caminho leve: só o filtro de período/responsável, sem refazer o painel inteiro
                payload = montar_resposta_perdidos_periodo(
                    mes_param, ano_param, perdidos_inicio, perdidos_fim, perdidos_responsavel, papel
                )
            else:
                payload = montar_painel(ano_param=ano_param, mes_param=mes_param, papel=papel)

            body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
            self.send_response(200)
        except Exception as e:
            body = json.dumps({"erro": str(e)}, ensure_ascii=False).encode("utf-8")
            self.send_response(500)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Access-Control-Allow-Origin", "*")
        self.end_headers()
        self.wfile.write(body)

    def do_OPTIONS(self):
        self.send_response(204)
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Headers", "Content-Type, Authorization")
        self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
        self.end_headers()

    def do_POST(self):
        if _ERRO_CRN:
            self._responder_erro_crn()
            return
        from urllib.parse import urlparse, parse_qs
        query = parse_qs(urlparse(self.path).query)
        rota = query.get("route", [None])[0]
        if rota == "login":
            self._responder_login()
            return
        body = json.dumps({"erro": "rota não encontrada"}, ensure_ascii=False).encode("utf-8")
        self.send_response(404)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Access-Control-Allow-Origin", "*")
        self.end_headers()
        self.wfile.write(body)

    def _responder_erro_crn(self):
        body = json.dumps({"erro": "CRN não carregou: " + str(_ERRO_CRN)}, ensure_ascii=False).encode("utf-8")
        self.send_response(500)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Access-Control-Allow-Origin", "*")
        self.end_headers()
        self.wfile.write(body)

    def _responder_login(self):
        try:
            tamanho = int(self.headers.get("Content-Length", 0) or 0)
            corpo_bruto = self.rfile.read(tamanho) if tamanho else b"{}"
            dados = json.loads(corpo_bruto or b"{}")
            usuario = str(dados.get("usuario", "")).strip().lower()
            senha = str(dados.get("senha", ""))
            papel_encontrado = checa_login(usuario, senha)
            if papel_encontrado:
                resp = {"token": gera_token(usuario, papel_encontrado), "usuario": usuario, "papel": papel_encontrado}
                self.send_response(200)
            else:
                resp = {"error": "Usuário ou senha inválidos"}
                self.send_response(401)
        except Exception as e:
            resp = {"error": str(e)}
            self.send_response(500)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Access-Control-Allow-Origin", "*")
        self.end_headers()
        self.wfile.write(json.dumps(resp, ensure_ascii=False).encode("utf-8"))

    def _responder_me(self):
        sessao = sessao_da_requisicao(self.headers)
        if sessao:
            resp = {"logado": True, "usuario": sessao["usuario"], "papel": sessao["papel"]}
        else:
            resp = {"logado": False}
        self.send_response(200)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Access-Control-Allow-Origin", "*")
        self.end_headers()
        self.wfile.write(json.dumps(resp, ensure_ascii=False).encode("utf-8"))
