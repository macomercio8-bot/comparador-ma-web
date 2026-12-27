"""tiny_sync.py — atualização direta de estoque e custo no Tiny (API v3).

Fluxo: você envia só o CSV do estoque físico (Produto, Quant, Custo).
O app aplica as regras, consulta o Tiny, mostra uma prévia e só grava depois
de você confirmar.

SKU: a comparação usa apenas os NÚMEROS do código. DS101010 e MV101010 são o
mesmo produto (chave 101010). Primeiro tenta o SKU exato; se não achar, usa o
número. Havendo mais de um cadastro com o mesmo número no Tiny, o item é
bloqueado.

Regras (lidas dos MESMOS JSON do Comparador, na pasta DATA_DIR):
  • Estoque mínimo  → ERP recebe o maior valor entre o físico e o mínimo.
  • Ignorar no ERP  → o SKU não é enviado, mesmo presente no estoque físico.
  • Espelhado       → SKUs do grupo recebem o mesmo saldo (o maior do grupo).
  • Kits            → estoque do kit NÃO é enviado (vem dos componentes);
                      custo = soma (custo do componente × quantidade).

Custo: lançado como registro NOVO, com a data do dia (POST /produtos/{id}/custos).
O histórico anterior do Tiny é preservado — nada é sobrescrito.

Ativação — estas duas linhas devem estar no FINAL do app.py:
    from tiny_sync import router as tiny_sync_router
    app.include_router(tiny_sync_router)

A tela nova fica em: https://comparador-ma-web.onrender.com/tiny
"""

import hashlib
import hmac
import json
import os
import re
import threading
import time
import uuid
from datetime import datetime
from typing import Dict, List, Optional, Tuple

import requests
from fastapi import APIRouter, File, Form, HTTPException, Request, UploadFile
from fastapi.responses import HTMLResponse, Response

# --------------------------------------------------------------------------- #
# Configuração
# --------------------------------------------------------------------------- #
TINY_BASE = "https://api.tiny.com.br/public-api/v3"
TOKEN_URL = "https://accounts.tiny.com.br/realms/tiny/protocol/openid-connect/token"

DATA_DIR = os.getenv("DATA_DIR", ".")
APP_USER = os.getenv("APP_USER", "admin").strip()
APP_PASSWORD = os.getenv("APP_PASSWORD", "").strip()
SESSION_SECRET = os.getenv("SESSION_SECRET", APP_PASSWORD or "ma-comercio-secret-key").strip()
API_DELAY = float(os.getenv("TINY_SYNC_DELAY", "0.15"))  # pausa entre chamadas ao Tiny

SKU_RE = re.compile(r"^[A-Za-z]{1,4}\s*[-_]?\s*\d+$")
CAMPOS_POR_REGISTRO = 11

# Posições no registro do relatório do sistema físico:
# 0 Produto | 1 Descrição | 2 Grupo | 3 Quant | 4 U.Estoque | 5 Custo
# 6 TotCusto | 7 Vl Contab | 8 Tot Contab | 9 Empresa | 10 CNPJ
POS_PROD, POS_DESC, POS_QTY, POS_COST, POS_TOT = 0, 1, 3, 5, 6

EXTRAS_FILE = os.path.join(DATA_DIR, "itens_extras_erp.json")
IGNORED_FILE = os.path.join(DATA_DIR, "itens_ignorados_erp.json")
SHARED_FILE = os.path.join(DATA_DIR, "itens_espelhados_erp.json")
KITS_FILE = os.path.join(DATA_DIR, "kits_composicao_erp.json")

router = APIRouter()

_JOBS: Dict[str, dict] = {}
_JOBS_LOCK = threading.Lock()

# --------------------------------------------------------------------------- #
# Regras versionadas no GitHub
# --------------------------------------------------------------------------- #
import base64

GITHUB_TOKEN = os.getenv("GITHUB_TOKEN", "").strip()
GITHUB_REPO = os.getenv("GITHUB_REPO", "macomercio8-bot/comparador-ma-web").strip()
GITHUB_BRANCH = os.getenv("GITHUB_BRANCH", "main").strip()
GITHUB_RULES_DIR = os.getenv("GITHUB_RULES_DIR", "").strip().strip("/")
GITHUB_API = "https://api.github.com"

ARQUIVOS_REGRAS = {
    "itens_extras_erp.json",
    "itens_ignorados_erp.json",
    "itens_espelhados_erp.json",
    "kits_composicao_erp.json",
}

_GH_CACHE: Dict[str, tuple] = {}
_GH_TTL = 20.0


def _gh_ativo() -> bool:
    return bool(GITHUB_TOKEN and GITHUB_REPO)


def _gh_headers() -> dict:
    return {
        "Authorization": f"Bearer {GITHUB_TOKEN}",
        "Accept": "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28",
    }


def _gh_caminho(nome: str) -> str:
    return f"{GITHUB_RULES_DIR}/{nome}" if GITHUB_RULES_DIR else nome


def _gh_ler(nome: str):
    """Le do repositorio. Devolve (dados, sha) ou (None, None) se nao existir."""
    r = requests.get(
        f"{GITHUB_API}/repos/{GITHUB_REPO}/contents/{_gh_caminho(nome)}",
        headers=_gh_headers(),
        params={"ref": GITHUB_BRANCH},
        timeout=20,
    )
    if r.status_code == 404:
        return None, None
    if not r.ok:
        raise RuntimeError(f"GitHub GET {nome}: HTTP {r.status_code}")
    d = r.json()
    conteudo = base64.b64decode(d.get("content", "") or "").decode("utf-8")
    return (json.loads(conteudo) if conteudo.strip() else None), d.get("sha")


def _gh_gravar(nome: str, data, sha: Optional[str], mensagem: str) -> Optional[str]:
    """Cria/atualiza o arquivo no repositorio. Devolve o novo sha."""
    corpo = json.dumps(data, ensure_ascii=False, indent=2)
    payload = {
        "message": mensagem,
        "content": base64.b64encode(corpo.encode("utf-8")).decode("ascii"),
        "branch": GITHUB_BRANCH,
    }
    if sha:
        payload["sha"] = sha
    r = requests.put(
        f"{GITHUB_API}/repos/{GITHUB_REPO}/contents/{_gh_caminho(nome)}",
        headers=_gh_headers(),
        json=payload,
        timeout=30,
    )
    if r.status_code in (409, 422):
        _, novo_sha = _gh_ler(nome)
        payload.pop("sha", None)
        if novo_sha:
            payload["sha"] = novo_sha
        r = requests.put(
            f"{GITHUB_API}/repos/{GITHUB_REPO}/contents/{_gh_caminho(nome)}",
            headers=_gh_headers(),
            json=payload,
            timeout=30,
        )
    if not r.ok:
        raise RuntimeError(f"GitHub PUT {nome}: HTTP {r.status_code}")
    return (r.json().get("content") or {}).get("sha")

# --------------------------------------------------------------------------- #
# Regras versionadas no GitHub
# --------------------------------------------------------------------------- #
import base64

GITHUB_TOKEN = os.getenv("GITHUB_TOKEN", "").strip()
GITHUB_REPO = os.getenv("GITHUB_REPO", "macomercio8-bot/comparador-ma-web").strip()
GITHUB_BRANCH = os.getenv("GITHUB_BRANCH", "main").strip()
GITHUB_RULES_DIR = os.getenv("GITHUB_RULES_DIR", "").strip().strip("/")
GITHUB_API = "https://api.github.com"

ARQUIVOS_REGRAS = {
    "itens_extras_erp.json",
    "itens_ignorados_erp.json",
    "itens_espelhados_erp.json",
    "kits_composicao_erp.json",
}

_GH_CACHE: Dict[str, tuple] = {}
_GH_TTL = 20.0


def _gh_ativo() -> bool:
    return bool(GITHUB_TOKEN and GITHUB_REPO)


def _gh_headers() -> dict:
    return {
        "Authorization": f"Bearer {GITHUB_TOKEN}",
        "Accept": "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28",
    }


def _gh_caminho(nome: str) -> str:
    return f"{GITHUB_RULES_DIR}/{nome}" if GITHUB_RULES_DIR else nome


def _gh_ler(nome: str):
    """Le do repositorio. Devolve (dados, sha) ou (None, None) se nao existir."""
    r = requests.get(
        f"{GITHUB_API}/repos/{GITHUB_REPO}/contents/{_gh_caminho(nome)}",
        headers=_gh_headers(),
        params={"ref": GITHUB_BRANCH},
        timeout=20,
    )
    if r.status_code == 404:
        return None, None
    if not r.ok:
        raise RuntimeError(f"GitHub GET {nome}: HTTP {r.status_code}")
    d = r.json()
    conteudo = base64.b64decode(d.get("content", "") or "").decode("utf-8")
    return (json.loads(conteudo) if conteudo.strip() else None), d.get("sha")


def _gh_gravar(nome: str, data, sha: Optional[str], mensagem: str) -> Optional[str]:
    """Cria/atualiza o arquivo no repositorio. Devolve o novo sha."""
    corpo = json.dumps(data, ensure_ascii=False, indent=2)
    payload = {
        "message": mensagem,
        "content": base64.b64encode(corpo.encode("utf-8")).decode("ascii"),
        "branch": GITHUB_BRANCH,
    }
    if sha:
        payload["sha"] = sha
    r = requests.put(
        f"{GITHUB_API}/repos/{GITHUB_REPO}/contents/{_gh_caminho(nome)}",
        headers=_gh_headers(),
        json=payload,
        timeout=30,
    )
    if r.status_code in (409, 422):
        _, novo_sha = _gh_ler(nome)
        payload.pop("sha", None)
        if novo_sha:
            payload["sha"] = novo_sha
        r = requests.put(
            f"{GITHUB_API}/repos/{GITHUB_REPO}/contents/{_gh_caminho(nome)}",
            headers=_gh_headers(),
            json=payload,
            timeout=30,
        )
    if not r.ok:
        raise RuntimeError(f"GitHub PUT {nome}: HTTP {r.status_code}")
    return (r.json().get("content") or {}).get("sha")

# --------------------------------------------------------------------------- #
# Autenticação (usa o mesmo cookie do app principal)
# --------------------------------------------------------------------------- #
def _make_token(user: str) -> str:
    msg = f"{user}:{APP_PASSWORD}".encode("utf-8")
    return hmac.new(SESSION_SECRET.encode("utf-8"), msg, hashlib.sha256).hexdigest()


def _autenticado(request: Request) -> bool:
    if not APP_PASSWORD:
        return True
    cookie = request.cookies.get("ma_session", "")
    return bool(cookie) and hmac.compare_digest(cookie, _make_token(APP_USER))


def _exigir_login(request: Request) -> None:
    if not _autenticado(request):
        raise HTTPException(status_code=401, detail="Não autenticado. Faça login novamente.")


# --------------------------------------------------------------------------- #
# Normalização de SKU
# --------------------------------------------------------------------------- #
def _s(valor) -> str:
    return str(valor or "").strip().upper()


def _f(valor) -> Optional[float]:
    s = str(valor).strip().replace(",", ".")
    if not s:
        return None
    try:
        return float(s)
    except ValueError:
        return None


def _nkey(valor: str) -> str:
    """Chave alfanumérica (mantém a letra do prefixo)."""
    return re.sub(r"[^A-Z0-9]", "", str(valor or "").upper())


def _numkey(valor: str) -> str:
    """Chave numérica: DS101010 e MV101010 valem a mesma coisa (101010)."""
    digitos = re.sub(r"\D", "", str(valor or ""))
    return digitos if digitos else _nkey(valor)

# -------------------------------------------------------------------------
# Regras (mesmos arquivos usados pelo Comparador)
# -------------------------------------------------------------------------
def _gravar_local(path: str, data) -> None:
    try:
        with open(path, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    except OSError:
        pass


def _load_json(path: str, default):
    nome = os.path.basename(path)
    if _gh_ativo() and nome in ARQUIVOS_REGRAS:
        try:
            agora = time.time()
            guardado = _GH_CACHE.get(nome)
            if guardado and agora - guardado[0] < _GH_TTL:
                dados, sha = guardado[1], guardado[2]
            else:
                dados, sha = _gh_ler(nome)
                _GH_CACHE[nome] = (agora, dados, sha)
            if dados is not None:
                _gravar_local(path, dados)
                return dados
        except Exception:  # noqa: BLE001
            pass
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:  # noqa: BLE001
            pass
    return default

def _save_json(path: str, data) -> None:
    _gravar_local(path, data)
    nome = os.path.basename(path)
    if _gh_ativo() and nome in ARQUIVOS_REGRAS:
        try:
            _, sha = _gh_ler(nome)
            novo = _gh_gravar(nome, data, sha, f"regras: atualizar {nome}")
            _GH_CACHE[nome] = (time.time(), data, novo)
        except Exception as exc:  # noqa: BLE001
            raise HTTPException(502, f"Nao foi possivel gravar no GitHub: {exc}")


def _regras():



def _regras():
    extras_raw = _load_json(EXTRAS_FILE, {}) or {}
    ignored_raw = _load_json(IGNORED_FILE, {}) or {}
    shared_raw = _load_json(SHARED_FILE, []) or []
    kits_raw = _load_json(KITS_FILE, {}) or {}

    # Estoque mínimo: a chave do JSON pode vir só com o número ("800500"),
    # então o SKU de verdade é o primeiro item do valor: ["DS800500", "70"].
    extras: Dict[str, Tuple[str, float]] = {}
    for k, v in extras_raw.items():
        if isinstance(v, (list, tuple)) and v:
            sku = _s(v[0]) or _s(k)
            q = _f(v[1]) if len(v) > 1 else None
        else:
            sku, q = _s(k), _f(v)
        if sku and q is not None and q > 0:
            extras[_numkey(sku)] = (sku, q)

    ignorados = set()
    for k, v in ignored_raw.items():
        sku = _s(v[0]) if isinstance(v, (list, tuple)) and v else _s(k)
        if sku:
            ignorados.add(_numkey(sku))

    grupos: List[List[str]] = []
    for g in shared_raw:
        if isinstance(g, list):
            membros = [_numkey(x) for x in g if str(x).strip()]
            if len(membros) >= 2:
                grupos.append(membros)

    # Kits: chave e componentes pelo número (ignora prefixo DS/MV e espaços),
    # o que também elimina os pares repetidos ("X-Y-40" e "X - Y - 40").
    kits: Dict[str, dict] = {}
    for k, comps in kits_raw.items():
        if not isinstance(comps, list) or not comps:
            continue
        limpos = []
        for c in comps:
            if isinstance(c, dict):
                cs = _numkey(c.get("sku", ""))
                cq = _f(c.get("qty", 1))
            else:
                partes = str(c).split(":")
                cs = _numkey(partes[0])
                cq = _f(partes[1]) if len(partes) > 1 else 1
            if cs:
                limpos.append({"sku": cs, "qty": cq if cq else 1.0})
        if limpos:
            chave = _numkey(k)
            if chave and chave not in kits:
                kits[chave] = {"sku": _s(k), "comps": limpos}

    return extras, ignorados, grupos, kits


# --------------------------------------------------------------------------- #
# Token OAuth do Tiny
# --------------------------------------------------------------------------- #
def _token_paths() -> List[str]:
    caminhos = []
    env = os.getenv("TINY_TOKEN_FILE", "").strip()
    if env:
        caminhos.append(env)
    caminhos.append(os.path.join(DATA_DIR, "tiny_oauth_tokens.json"))
    caminhos.append("/tmp/tiny_oauth_tokens.json")
    return caminhos


def _load_tokens() -> Tuple[dict, Optional[str]]:
    for caminho in _token_paths():
        try:
            with open(caminho, "r", encoding="utf-8") as f:
                dados = json.load(f)
            if isinstance(dados, dict) and dados.get("access_token"):
                return dados, caminho
        except (FileNotFoundError, ValueError, OSError):
            continue
    return {}, None


def _save_tokens(payload: dict, caminho: str) -> None:
    pasta = os.path.dirname(caminho)
    if pasta:
        os.makedirs(pasta, exist_ok=True)
    tmp = caminho + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(payload, f)
    os.chmod(tmp, 0o600)
    os.replace(tmp, caminho)


def _access_token() -> str:
    tokens, caminho = _load_tokens()
    atual = tokens.get("access_token", "")
    expira = int(tokens.get("expires_at", 0) or 0)
    if atual and expira > int(time.time()) + 120:
        return atual

    refresh = tokens.get("refresh_token", "")
    client_id = os.getenv("TINY_CLIENT_ID", "").strip()
    client_secret = os.getenv("TINY_CLIENT_SECRET", "").strip()
    if not client_id or not client_secret:
        raise HTTPException(500, "Configure TINY_CLIENT_ID e TINY_CLIENT_SECRET no Render.")
    if not refresh:
        raise HTTPException(401, "Autorize o Tiny novamente em /api/tiny/auth.")

    resp = requests.post(
        TOKEN_URL,
        data={
            "grant_type": "refresh_token",
            "client_id": client_id,
            "client_secret": client_secret,
            "refresh_token": refresh,
        },
        timeout=30,
    )
    if not resp.ok:
        raise HTTPException(401, "Não foi possível renovar o token. Autorize o Tiny em /api/tiny/auth.")
    novo = resp.json()
    if not novo.get("access_token"):
        raise HTTPException(502, "A resposta de renovação não trouxe token válido.")

    payload = {
        "access_token": novo["access_token"],
        "refresh_token": novo.get("refresh_token") or refresh,
        "expires_at": int(time.time()) + int(novo.get("expires_in", 14400)),
    }
    _save_tokens(payload, caminho or os.path.join(DATA_DIR, "tiny_oauth_tokens.json"))
    return payload["access_token"]


def _tiny(method: str, path: str, params: Optional[dict] = None, body=None):
    """Chamada à API v3, com renovação de token e nova tentativa em 401/429."""
    token = _access_token()
    url = f"{TINY_BASE}{path}"
    ultimo_erro = ""

    for tentativa in range(4):
        try:
            resp = requests.request(
                method,
                url,
                headers={
                    "Authorization": f"Bearer {token}",
                    "Content-Type": "application/json",
                },
                params=params,
                json=body,
                timeout=60,
            )
        except requests.RequestException as exc:
            ultimo_erro = str(exc)
            time.sleep(2)
            continue

        if resp.status_code == 429:
            time.sleep(3 + tentativa * 3)
            continue

        if resp.status_code == 401:
            tokens, caminho = _load_tokens()
            if tokens and caminho:
                tokens["expires_at"] = 0
                _save_tokens(tokens, caminho)
            token = _access_token()
            continue

        if not resp.ok:
            raise RuntimeError(f"Tiny respondeu HTTP {resp.status_code}: {resp.text[:300]}")

        try:
            return resp.json()
        except ValueError:
            return {}

    raise RuntimeError(ultimo_erro or "O Tiny não respondeu após várias tentativas.")


def _paginar(path: str):
    """Percorre todas as páginas de um endpoint com paginação."""
    offset = 0
    limite = 100
    while True:
        dados = _tiny("GET", path, params={"limit": limite, "offset": offset})
        itens = dados.get("itens") or []
        for item in itens:
            yield item
        total = int((dados.get("paginacao") or {}).get("total") or 0)
        offset += limite
        if not itens or offset >= total:
            break
        time.sleep(API_DELAY)


def _catalogo_por_sku():
    """Devolve (índice exato, índice por número, total de produtos no Tiny)."""
    exato: Dict[str, List[dict]] = {}
    numero: Dict[str, List[dict]] = {}
    total = 0
    for produto in _paginar("/produtos"):
        total += 1
        sku = str(produto.get("sku") or "").strip()
        if not sku:
            continue
        item = {
            "id": produto.get("id"),
            "nome": produto.get("descricao") or "",
            "sku": sku,
            "tipo": produto.get("tipo") or "",
        }
        exato.setdefault(sku.upper(), []).append(item)
        numero.setdefault(_numkey(sku), []).append(item)
    return exato, numero, total


def _buscar_sku(sku: str, exato: dict, numero: dict) -> List[dict]:
    """Tenta o SKU exato; se não houver, procura pelo número (DS = MV)."""
    achados = exato.get(sku.strip().upper())
    if achados:
        return achados
    return numero.get(_numkey(sku)) or []


def _saldo_por_produto() -> Dict[int, float]:
    mapa: Dict[int, float] = {}
    for item in _paginar("/estoque"):
        pid = item.get("idProduto")
        if pid is None:
            continue
        saldo = item.get("saldo")
        if saldo is not None:
            mapa[pid] = saldo
    return mapa


def _custo_atual(produto_id) -> Tuple[Optional[dict], str]:
    """Devolve o registro de custo mais recente, ou None + motivo do bloqueio."""
    dados = _tiny("GET", f"/produtos/{produto_id}/custos", params={"limit": 100, "offset": 0})
    itens = dados.get("itens") or []
    if not itens:
        return None, "Sem registro de custo no Tiny."
    itens.sort(key=lambda x: str(x.get("data") or ""), reverse=True)
    if len(itens) > 1 and str(itens[0].get("data") or "") == str(itens[1].get("data") or ""):
        return None, "Dois registros de custo com a mesma data mais recente — atualização bloqueada."
    return itens[0], ""


# --------------------------------------------------------------------------- #
# Leitura do CSV do estoque físico
# --------------------------------------------------------------------------- #
def _num(valor) -> Optional[float]:
    s = str(valor or "").strip().replace(" ", "")
    if not s:
        return None
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def _detectar_texto(conteudo: bytes) -> Tuple[str, str]:
    if conteudo.startswith(b"\xff\xfe") or conteudo.startswith(b"\xfe\xff"):
        return conteudo.decode("utf-16", errors="replace"), "utf-16"
    if conteudo.count(b"\x00") > max(16, len(conteudo) // 4):
        try:
            return conteudo.decode("utf-16-le"), "utf-16-le"
        except UnicodeDecodeError:
            pass
    for enc in ("utf-8-sig", "utf-8", "latin-1"):
        try:
            return conteudo.decode(enc), enc
        except UnicodeDecodeError:
            continue
    return conteudo.decode("latin-1", errors="replace"), "latin-1"


def _campos(texto: str) -> List[str]:
    """Extrai todos os campos entre aspas do arquivo inteiro, ignorando
    quebras de linha — o relatório pode vir com um campo por linha."""
    bruto = re.findall(r'"([^"]*)"', texto)
    return [c.strip() for c in bruto if c.strip()]


def ler_estoque_fisico(conteudo: bytes):
    """Lê o relatório e devolve (linhas válidas, ocorrências, diagnóstico)."""
    texto, encoding = _detectar_texto(conteudo)
    campos = _campos(texto)
    diag = {
        "encoding": encoding,
        "campos": len(campos),
        "registros": 0,
        "ignorados": 0,
        "ocorrencias": 0,
        "amostras": campos[:8],
    }

    linhas: List[dict] = []
    ocorrencias: List[dict] = []
    indice_por_numero: Dict[str, int] = {}
    i = 0

    while i < len(campos):
        sku = campos[i]
        if not SKU_RE.match(sku):
            diag["ignorados"] += 1
            i += 1
            continue

        bloco = campos[i : i + CAMPOS_POR_REGISTRO]
        if len(bloco) < CAMPOS_POR_REGISTRO:
            diag["ignorados"] += 1
            break

        qty = _num(bloco[POS_QTY])
        custo = _num(bloco[POS_COST])
        total_arquivo = _num(bloco[POS_TOT])

        if qty is None or custo is None:
            ocorrencias.append(
                {"linha": i + 1, "sku": sku, "motivo": "Quant ou Custo inválido."}
            )
            i += 1
            continue

        if total_arquivo is not None and abs(qty * custo - total_arquivo) > 0.05:
            ocorrencias.append(
                {
                    "linha": i + 1,
                    "sku": sku,
                    "motivo": "Quant x Custo não confere com TotCusto.",
                }
            )
            i += 1
            continue

        chave = _numkey(sku)
        if chave in indice_por_numero:
            # Mesmo número com outro prefixo (DS/MV): soma as quantidades.
            anterior = linhas[indice_por_numero[chave]]
            anterior["qty"] += qty
            ocorrencias.append(
                {
                    "linha": i + 1,
                    "sku": sku,
                    "motivo": f"Mesmo número de {anterior['sku']} — quantidades somadas.",
                }
            )
            i += CAMPOS_POR_REGISTRO
            continue

        indice_por_numero[chave] = len(linhas)
        linhas.append(
            {
                "linha": i + 1,
                "sku": sku,
                "name": bloco[POS_DESC],
                "qty": qty,
                "cost": custo,
            }
        )
        i += CAMPOS_POR_REGISTRO

    diag["registros"] = len(linhas)
    diag["ocorrencias"] = len(ocorrencias)
    return linhas, ocorrencias[:200], diag


# --------------------------------------------------------------------------- #
# Aplicação das regras
# --------------------------------------------------------------------------- #
def _preparar_linhas(linhas_arquivo, extras, ignorados, grupos, kits):
    """Monta as linhas finais aplicando mínimo, ignorar, espelhado e kits."""
    ocorrencias: List[dict] = []
    custos_arquivo = {_numkey(l["sku"]): float(l["cost"]) for l in linhas_arquivo}

    mapa: Dict[str, dict] = {}
    for l in linhas_arquivo:
        chave = _numkey(l["sku"])
        mapa[chave] = {
            "sku": l["sku"],
            "name": l["name"],
            "qty": float(l["qty"]),
            "cost": float(l["cost"]),
            "origem": "Arquivo",
            "kind": "produto",
        }

    # 1) Ignorar no ERP
    for chave in list(mapa.keys()):
        if chave in ignorados:
            ocorrencias.append(
                {"linha": 0, "sku": mapa[chave]["sku"], "motivo": "Ignorado no ERP (regra)."}
            )
            mapa.pop(chave)

    # 2) Estoque mínimo: ERP recebe o maior valor entre físico e mínimo
    for chave, (sku_regra, minimo) in extras.items():
        if chave in ignorados:
            continue
        atual = mapa.get(chave)
        if atual is None:
            mapa[chave] = {
                "sku": sku_regra,
                "name": "",
                "qty": float(minimo),
                "cost": custos_arquivo.get(chave),
                "origem": "Mínimo",
                "kind": "produto",
            }
        elif atual["qty"] < minimo:
            atual["qty"] = float(minimo)
            atual["origem"] = "Mínimo"

    # 3) Espelhado: todos do grupo recebem o maior saldo do grupo
    for grupo in grupos:
        presentes = [c for c in grupo if c in mapa]
        if not presentes:
            continue
        maior = max(mapa[c]["qty"] for c in presentes)
        for c in presentes:
            if mapa[c]["qty"] != maior:
                mapa[c]["qty"] = maior
                if mapa[c]["origem"] == "Arquivo":
                    mapa[c]["origem"] = "Espelhado"

    # 4) Kits: custo = soma (custo do componente x quantidade); estoque não é enviado
    rows = [r for r in mapa.values() if _numkey(r["sku"]) not in kits]

    for kit_chave, info in kits.items():
        if kit_chave in ignorados:
            continue
        total = 0.0
        faltando: List[str] = []
        for comp in info["comps"]:
            cs = comp["sku"]
            cq = float(comp["qty"])
            custo_comp = custos_arquivo.get(cs)
            if custo_comp is None:
                faltando.append(cs)
            else:
                total += custo_comp * cq

        rows.append(
            {
                "sku": info["sku"],
                "name": "",
                "qty": None,
                "cost": None if faltando else round(total, 4),
                "origem": "Kit",
                "kind": "kit",
                "kit_error": (
                    "Componente(s) sem custo no arquivo: " + ", ".join(faltando)
                    if faltando
                    else ""
                ),
            }
        )

    return rows, ocorrencias


# --------------------------------------------------------------------------- #
# Jobs em memória
# --------------------------------------------------------------------------- #
def _novo_job(nome_arquivo: str, linhas: List[dict], ocorrencias: List[dict]) -> str:
    job_id = uuid.uuid4().hex[:12]
    job = {
        "id": job_id,
        "filename": nome_arquivo,
        "created": datetime.now().strftime("%d/%m/%Y %H:%M"),
        "state": "previewing",
        "message": "",
        "catalog": 0,
        "progress": {"done": 0, "total": len(linhas)},
        "counts": {"total": len(linhas), "ok": 0, "blocked": 0, "error": 0, "applied": 0},
        "ocorrencias": ocorrencias,
        "rows": linhas,
    }
    with _JOBS_LOCK:
        if len(_JOBS) >= 5:
            mais_antigo = sorted(_JOBS.values(), key=lambda j: j.get("created", ""))[0]
            _JOBS.pop(mais_antigo["id"], None)
        _JOBS[job_id] = job
    return job_id


def _recontar(job: dict) -> None:
    linhas = job["rows"]
    job["counts"] = {
        "total": len(linhas),
        "ok": sum(1 for r in linhas if r.get("status") == "ok"),
        "blocked": sum(1 for r in linhas if r.get("status") == "blocked"),
        "error": sum(1 for r in linhas if r.get("status") == "error"),
        "applied": sum(1 for r in linhas if r.get("applied")),
    }


def _montar_previa(job_id: str) -> None:
    job = _JOBS.get(job_id)
    if not job:
        return
    try:
        exato, numero, total_catalogo = _catalogo_por_sku()
        saldos = _saldo_por_produto()
    except Exception as exc:  # noqa: BLE001
        job["state"] = "error"
        job["message"] = f"Falha ao consultar o Tiny: {exc}"
        return

    job["catalog"] = total_catalogo

    for indice, row in enumerate(job["rows"]):
        row["status"] = "ok"
        row["reason"] = ""

        if row.get("kind") == "kit" and row.get("kit_error"):
            row["status"] = "blocked"
            row["reason"] = row["kit_error"]
            job["progress"]["done"] = indice + 1
            continue

        achados = _buscar_sku(row["sku"], exato, numero)

        if not achados:
            row["status"] = "blocked"
            row["reason"] = "SKU não encontrado no Tiny."
        elif len(achados) > 1:
            row["status"] = "blocked"
            row["reason"] = f"{len(achados)} cadastros com este número no Tiny — bloqueado."
        else:
            produto_id = achados[0]["id"]
            row["product_id"] = produto_id
            row["tiny_name"] = achados[0]["nome"]
            row["tiny_stock"] = saldos.get(produto_id)
            try:
                registro, motivo = _custo_atual(produto_id)
            except Exception as exc:  # noqa: BLE001
                registro, motivo = None, f"Erro ao consultar custo: {exc}"
            if registro is None:
                row["status"] = "blocked"
                row["reason"] = motivo
            else:
                row["cost_id"] = registro.get("id")
                row["tiny_cost"] = registro.get("precoCusto")
                sku_tiny = _s(achados[0]["sku"])
                if sku_tiny and sku_tiny != _s(row["sku"]):
                    row["reason"] = f"Casado pelo número com {sku_tiny} no Tiny."
                elif row.get("cost") is None:
                    row["reason"] = "Sem custo no arquivo — só o estoque será enviado."
            time.sleep(API_DELAY)

        job["progress"]["done"] = indice + 1

    _recontar(job)
    job["state"] = "preview_ready"
    job["message"] = "Prévia pronta. Confira os valores e confirme para gravar no Tiny."


def _aplicar(job_id: str) -> None:
    job = _JOBS.get(job_id)
    if not job:
        return
    job["state"] = "applying"
    job["message"] = "Gravando no Tiny..."
    job["progress"]["done"] = 0
    hoje = datetime.now().strftime("%Y-%m-%d")

    for indice, row in enumerate(job["rows"]):
        if row.get("applied") or row.get("status") != "ok":
            job["progress"]["done"] = indice + 1
            continue
        try:
            eh_kit = row.get("kind") == "kit"
            custo_arq = row.get("cost")
            custo = float(custo_arq) if custo_arq is not None else None
            saldo_atual = row.get("tiny_stock")
            custo_atual = row.get("tiny_cost")

            if eh_kit:
                qty = None
                igual_estoque = True
            else:
                qty = float(row["qty"])
                igual_estoque = (
                    saldo_atual is not None and abs(qty - float(saldo_atual)) < 0.005
                )

            atualizar_custo = custo is not None
            igual_custo = (not atualizar_custo) or (
                custo_atual is not None and abs(custo - float(custo_atual)) < 0.005
            )

            if igual_estoque and igual_custo:
                row["applied"] = True
                row["apply_message"] = "Já estava igual no Tiny — nada enviado."
                job["progress"]["done"] = indice + 1
                continue

            if not eh_kit and not igual_estoque:
                preco_mov = custo
                if preco_mov is None:
                    preco_mov = float(custo_atual) if custo_atual is not None else 0.0
                _tiny(
                    "POST",
                    f"/estoque/{row['product_id']}",
                    body={
                        "tipo": "B",
                        "quantidade": qty,
                        "precoUnitario": preco_mov,
                        "observacoes": f"Estoque fisico {job['filename']} ({job['created']})",
                    },
                )
                row["stock_done"] = True

            if atualizar_custo and not igual_custo:
                # Custo: lança um registro NOVO com a data de hoje (preserva o histórico).
                _tiny(
                    "POST",
                    f"/produtos/{row['product_id']}/custos",
                    body=[
                        {
                            "precoCusto": custo,
                            "custoMedio": custo,
                            "data": hoje,
                        }
                    ],
                )
                row["cost_done"] = True

            row["applied"] = True
            if eh_kit:
                row["apply_message"] = "Custo do kit atualizado."
            elif not atualizar_custo:
                row["apply_message"] = "Estoque atualizado (sem custo no arquivo)."
            else:
                row["apply_message"] = "Estoque e custo atualizados."
        except Exception as exc:  # noqa: BLE001
            row["status"] = "error"
            row["apply_message"] = str(exc)[:200]
            row["reason"] = "Falha ao gravar no Tiny."

        job["progress"]["done"] = indice + 1
        time.sleep(API_DELAY)

    _recontar(job)
    job["state"] = "done"
    job["message"] = "Atualização concluída."


# --------------------------------------------------------------------------- #
# Rotas
# --------------------------------------------------------------------------- #
@router.get("/tiny", response_class=HTMLResponse)
def tiny_page(request: Request):
    if not _autenticado(request):
        return HTMLResponse(
            '<meta http-equiv="refresh" content="0; url=/">'
            "<p>Faça login no <a href='/'>Comparador</a> e abra /tiny novamente.</p>",
            status_code=401,
        )
    return HTMLResponse(PAGINA_TINY)


@router.post("/api/tiny/sync/preview")
async def tiny_sync_preview(request: Request, fisico_csv: UploadFile = File(...)):
    _exigir_login(request)
    conteudo = await fisico_csv.read()
    if not conteudo:
        raise HTTPException(400, "O arquivo enviado está vazio.")

    linhas, ocorrencias, diag = ler_estoque_fisico(conteudo)
    if not linhas:
        raise HTTPException(
            400,
            (
                "Não encontrei nenhum produto no arquivo. "
                f"Encoding: {diag.get('encoding')} | "
                f"campos lidos: {diag.get('campos')} | "
                f"registros válidos: {diag.get('registros')} | "
                f"ocorrências: {diag.get('ocorrencias')} | "
                f"amostra: {' // '.join(diag.get('amostras') or [])}"
            ),
        )

    extras, ignorados, grupos, kits = _regras()
    rows, ocorrencias_regras = _preparar_linhas(linhas, extras, ignorados, grupos, kits)

    job_id = _novo_job(
        fisico_csv.filename or "estoque.csv", rows, ocorrencias + ocorrencias_regras
    )
    threading.Thread(target=_montar_previa, args=(job_id,), daemon=True).start()
    return {
        "ok": True,
        "job_id": job_id,
        "total": len(rows),
        "ocorrencias": len(ocorrencias) + len(ocorrencias_regras),
    }


@router.get("/api/tiny/sync/status/{job_id}")
def tiny_sync_status(job_id: str, request: Request):
    _exigir_login(request)
    job = _JOBS.get(job_id)
    if not job:
        raise HTTPException(404, "Análise não encontrada. Envie o arquivo novamente.")
    return {
        "state": job["state"],
        "message": job["message"],
        "catalog": job.get("catalog", 0),
        "progress": job["progress"],
        "counts": job["counts"],
        "created": job["created"],
    }


@router.get("/api/tiny/sync/rows/{job_id}")
def tiny_sync_rows(job_id: str, request: Request, offset: int = 0, limit: int = 500):
    _exigir_login(request)
    job = _JOBS.get(job_id)
    if not job:
        raise HTTPException(404, "Análise não encontrada.")
    linhas = job["rows"]
    return {
        "total": len(linhas),
        "rows": linhas[offset : offset + limit],
        "ocorrencias": job.get("ocorrencias", [])[:50],
    }


@router.post("/api/tiny/sync/confirm/{job_id}")
def tiny_sync_confirm(job_id: str, request: Request):
    _exigir_login(request)
    job = _JOBS.get(job_id)
    if not job:
        raise HTTPException(404, "Análise não encontrada.")
    if job["state"] != "preview_ready":
        raise HTTPException(400, "Esta análise não está pronta para confirmação.")
    if job["counts"]["ok"] == 0:
        raise HTTPException(400, "Nenhum item está pronto para atualizar.")
    threading.Thread(target=_aplicar, args=(job_id,), daemon=True).start()
    return {"ok": True}


# ---- Regras ---------------------------------------------------------------- #
@router.get("/api/tiny/rules")
def tiny_rules(request: Request):
    _exigir_login(request)
    return {
        "extras": _load_json(EXTRAS_FILE, {}),
        "ignored": _load_json(IGNORED_FILE, {}),
        "shared": _load_json(SHARED_FILE, []),
        "kits": _load_json(KITS_FILE, {}),
    }


@router.get("/api/tiny/rules/export/{tipo}")
def tiny_export_rules(tipo: str, request: Request):
    """Devolve o JSON de uma regra, para baixar uma cópia atualizada."""
    _exigir_login(request)
    mapa = {
        "extras": (EXTRAS_FILE, {}, "itens_extras_erp.json"),
        "ignored": (IGNORED_FILE, {}, "itens_ignorados_erp.json"),
        "shared": (SHARED_FILE, [], "itens_espelhados_erp.json"),
        "kits": (KITS_FILE, {}, "kits_composicao_erp.json"),
    }
    chave = tipo.strip().lower()
    if chave not in mapa:
        raise HTTPException(400, "Tipo de regra desconhecido.")
    caminho, padrao, nome = mapa[chave]
    dados = _load_json(caminho, padrao)
    corpo = json.dumps(dados, ensure_ascii=False, indent=2)
    return Response(
        content=corpo,
        media_type="application/json; charset=utf-8",
        headers={"Content-Disposition": f'attachment; filename="{nome}"'},
    )


@router.post("/api/tiny/rules/extras")
def tiny_add_extra(request: Request, payload: dict):
    _exigir_login(request)
    sku = _s(payload.get("sku"))
    qty = _f(payload.get("qty"))
    if not sku or qty is None or qty <= 0:
        raise HTTPException(400, "Informe SKU e mínimo maior que zero.")
    d = _load_json(EXTRAS_FILE, {}) or {}
    d[sku] = [sku, str(qty)]
    _save_json(EXTRAS_FILE, d)
    return {"ok": True}


@router.delete("/api/tiny/rules/extras/{key}")
def tiny_del_extra(key: str, request: Request):
    _exigir_login(request)
    d = _load_json(EXTRAS_FILE, {}) or {}
    d.pop(_s(key), None)
    _save_json(EXTRAS_FILE, d)
    return {"ok": True}


@router.post("/api/tiny/rules/ignored")
def tiny_add_ignored(request: Request, payload: dict):
    _exigir_login(request)
    sku = _s(payload.get("sku"))
    obs = str(payload.get("obs", "")).strip()
    if not sku:
        raise HTTPException(400, "Informe o SKU.")
    d = _load_json(IGNORED_FILE, {}) or {}
    d[sku] = [sku, obs]
    _save_json(IGNORED_FILE, d)
    return {"ok": True}


@router.delete("/api/tiny/rules/ignored/{key}")
def tiny_del_ignored(key: str, request: Request):
    _exigir_login(request)
    d = _load_json(IGNORED_FILE, {}) or {}
    d.pop(_s(key), None)
    _save_json(IGNORED_FILE, d)
    return {"ok": True}


@router.post("/api/tiny/rules/shared")
def tiny_add_shared(request: Request, payload: dict):
    _exigir_login(request)
    skus = [_s(s) for s in (payload.get("skus") or []) if str(s).strip()]
    if len(skus) < 2:
        raise HTTPException(400, "Informe pelo menos 2 SKUs.")
    d = _load_json(SHARED_FILE, []) or []
    d.append(skus)
    _save_json(SHARED_FILE, d)
    return {"ok": True}


@router.delete("/api/tiny/rules/shared/{idx}")
def tiny_del_shared(idx: int, request: Request):
    _exigir_login(request)
    d = _load_json(SHARED_FILE, []) or []
    if 0 <= idx < len(d):
        d.pop(idx)
    _save_json(SHARED_FILE, d)
    return {"ok": True}


@router.post("/api/tiny/rules/kits")
def tiny_add_kit(request: Request, payload: dict):
    _exigir_login(request)
    sku = _s(payload.get("sku"))
    comps = payload.get("components") or []
    if not sku or not comps:
        raise HTTPException(400, "Informe o SKU do kit e os componentes.")
    limpos = []
    for c in comps:
        cs = _s(c.get("sku", ""))
        if not cs:
            continue
        cq = _f(c.get("qty", 1))
        limpos.append({"sku": cs, "qty": cq if cq else 1.0})
    if not limpos:
        raise HTTPException(400, "Nenhum componente válido informado.")
    d = _load_json(KITS_FILE, {}) or {}
    d[sku] = limpos
    _save_json(KITS_FILE, d)
    return {"ok": True}


@router.delete("/api/tiny/rules/kits/{sku}")
def tiny_del_kit(sku: str, request: Request):
    _exigir_login(request)
    d = _load_json(KITS_FILE, {}) or {}
    d.pop(_s(sku), None)
    _save_json(KITS_FILE, d)
    return {"ok": True}


@router.post("/api/tiny/rules/import")
async def tiny_import_rules(
    request: Request,
    tipo: str = Form(...),
    substituir: str = Form("0"),
    arquivo: UploadFile = File(...),
):
    """Importa um JSON de regras do computador (extras/ignored/shared/kits)."""
    _exigir_login(request)
    bruto = await arquivo.read()
    if not bruto:
        raise HTTPException(400, "Arquivo vazio.")

    try:
        dados = json.loads(bruto.decode("utf-8-sig"))
    except (ValueError, UnicodeDecodeError):
        raise HTTPException(400, "O arquivo não é um JSON válido.")

    tipo = tipo.strip().lower()
    limpar = str(substituir) in ("1", "true", "sim", "on")
    mensagem = ""

    if tipo == "extras":
        novos: Dict[str, list] = {}
        if isinstance(dados, dict):
            for k, v in dados.items():
                linha = list(v) if isinstance(v, (list, tuple)) else [k, v]
                sku = _s(linha[0]) if linha else _s(k)
                q = _f(linha[1]) if len(linha) > 1 else None
                if sku and q is not None and q > 0:
                    # chave = SKU completo (o arquivo antigo usava só o número)
                    novos[sku] = [sku, str(q)]
        atual = {} if limpar else (_load_json(EXTRAS_FILE, {}) or {})
        atual.update(novos)
        _save_json(EXTRAS_FILE, atual)
        mensagem = f"Estoque mínimo: {len(novos)} importados ({len(atual)} no total)."

    elif tipo == "ignored":
        novos = {}
        if isinstance(dados, dict):
            for k, v in dados.items():
                if isinstance(v, (list, tuple)):
                    sku = _s(v[0]) if v else _s(k)
                    obs = str(v[1]) if len(v) > 1 else ""
                else:
                    sku, obs = _s(k), str(v or "")
                if sku:
                    novos[sku] = [sku, obs]
        elif isinstance(dados, list):
            for item in dados:
                sku = _s(item)
                if sku:
                    novos[sku] = [sku, ""]
        atual = {} if limpar else (_load_json(IGNORED_FILE, {}) or {})
        atual.update(novos)
        _save_json(IGNORED_FILE, atual)
        mensagem = f"Ignorar no ERP: {len(novos)} importados ({len(atual)} no total)."

    elif tipo == "shared":
        grupos = dados if isinstance(dados, list) else []
        novos_grupos: List[List[str]] = []
        for g in grupos:
            if isinstance(g, str):
                membros = [_s(x) for x in re.split(r"[,;=\s]+", g) if x.strip()]
            elif isinstance(g, (list, tuple)):
                membros = [_s(x) for x in g if str(x).strip()]
            else:
                continue
            if len(membros) >= 2:
                novos_grupos.append(membros)
        atual = [] if limpar else (_load_json(SHARED_FILE, []) or [])
        existentes = {frozenset(_numkey(x) for x in g) for g in atual if isinstance(g, list)}
        adicionados = 0
        for g in novos_grupos:
            chave = frozenset(_numkey(x) for x in g)
            if chave not in existentes:
                atual.append(g)
                existentes.add(chave)
                adicionados += 1
        _save_json(SHARED_FILE, atual)
        mensagem = f"Espelhado: {adicionados} grupos importados ({len(atual)} no total)."

    elif tipo == "kits":
        novos_kits: Dict[str, list] = {}
        if isinstance(dados, dict):
            for k, comps in dados.items():
                if not isinstance(comps, (list, tuple)):
                    continue
                limpos = []
                if comps and isinstance(comps[0], dict):
                    for c in comps:
                        cs = _s(c.get("sku", ""))
                        if not cs:
                            continue
                        cq = _f(c.get("qty", 1))
                        limpos.append({"sku": cs, "qty": cq if cq else 1.0})
                else:
                    for c in comps:
                        partes = str(c).split(":")
                        cs = _s(partes[0])
                        if not cs:
                            continue
                        cq = _f(partes[1]) if len(partes) > 1 else 1
                        limpos.append({"sku": cs, "qty": cq if cq else 1.0})
                if limpos:
                    novos_kits[_s(k)] = limpos
        atual = {} if limpar else (_load_json(KITS_FILE, {}) or {})
        atual.update(novos_kits)
        _save_json(KITS_FILE, atual)
        mensagem = f"Kits: {len(novos_kits)} importados ({len(atual)} no total)."

    else:
        raise HTTPException(400, "Tipo de regra desconhecido.")

    return {"ok": True, "message": mensagem, "tipo": tipo}


@router.get("/api/tiny/check")
def tiny_check(request: Request, sku: str = ""):
    """Consulta um SKU direto no Tiny (para diagnóstico)."""
    _exigir_login(request)
    if not sku.strip():
        raise HTTPException(400, "Informe o SKU.")
    dados = _tiny("GET", "/produtos", params={"codigo": sku.strip(), "limit": 10})
    itens = dados.get("itens") or []
    return {
        "consulta": sku.strip(),
        "encontrados": len(itens),
        "itens": [
            {
                "id": i.get("id"),
                "sku": i.get("sku"),
                "descricao": i.get("descricao"),
                "situacao": i.get("situacao"),
                "tipo": i.get("tipo"),
            }
            for i in itens
        ],
    }


# --------------------------------------------------------------------------- #
# Página
# --------------------------------------------------------------------------- #
PAGINA_TINY = r"""<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Atualizar Tiny — Estoque e Custo</title>
<style>
* { box-sizing: border-box; }
body { font-family: 'Segoe UI', Arial, sans-serif; background: #f3f4f6; margin: 0; color: #1f2937; }
.wrap { max-width: 1160px; margin: 0 auto; padding: 20px; }
.topbar { display: flex; align-items: center; justify-content: space-between; background: #fff;
  padding: 14px 20px; border-radius: 10px; box-shadow: 0 1px 3px rgba(0,0,0,.06); margin-bottom: 16px; }
.topbar h1 { margin: 0; font-size: 18px; color: #17325c; }
.btn { background: #17325c; color: #fff; border: none; padding: 10px 16px; border-radius: 6px;
  cursor: pointer; font-weight: 600; font-size: 13px; text-decoration: none; display: inline-block; }
.btn:disabled { opacity: .45; cursor: not-allowed; }
.btn-green { background: #155e35; }
.btn-sm { padding: 5px 10px; font-size: 12px; }
.card { background: #fff; padding: 18px 20px; border-radius: 10px; margin-bottom: 14px;
  box-shadow: 0 1px 3px rgba(0,0,0,.06); }
.card h2 { margin: 0 0 12px; color: #17325c; font-size: 15px; }
.card h3 { margin: 16px 0 8px; color: #17325c; font-size: 14px; }
.hint { font-size: 13px; color: #4b5563; }
.status { font-size: 13px; font-weight: 600; color: #155e35; }
.row { display: flex; gap: 8px; align-items: center; margin-bottom: 8px; flex-wrap: wrap; }
.row input, .row select { padding: 7px 10px; border: 1px solid #cbd5e1; border-radius: 6px; font-size: 13px; }
table { width: 100%; border-collapse: collapse; font-size: 13px; margin-top: 8px; }
th, td { border-bottom: 1px solid #e5e7eb; padding: 6px 8px; text-align: left; }
th { background: #f8fafc; font-weight: 600; }
td.num, th.num { text-align: right; }
.tag { padding: 2px 8px; border-radius: 10px; font-size: 11px; font-weight: 700; }
.t-ok { background: #dcfce7; color: #166534; }
.t-blocked { background: #fef3c7; color: #92400e; }
.t-error { background: #fee2e2; color: #991b1b; }
.t-min { background: #e0e7ff; color: #3730a3; }
.cards { display: grid; grid-template-columns: repeat(4, 1fr); gap: 12px; margin: 12px 0; }
.mini { background: #f8fafc; border-radius: 8px; padding: 12px; font-size: 12px; color: #4b5563; }
.mini b { display: block; font-size: 20px; color: #17325c; }
.tabs { display: flex; gap: 8px; margin-bottom: 14px; }
.tab { background: #e5e7eb; color: #374151; border: none; padding: 10px 18px; border-radius: 8px;
  cursor: pointer; font-weight: 600; font-size: 13px; }
.tab.active { background: #17325c; color: #fff; }
.panel { display: none; }
.panel.active { display: block; }
</style>
</head>
<body>
<div class="wrap">
  <div class="topbar">
    <h1>Atualizar Tiny — Estoque e Custo</h1>
    <a class="btn" href="/">Comparador</a>
  </div>

  <div class="tabs">
    <button class="tab active" onclick="showTab('envio', this)">Enviar e Atualizar</button>
    <button class="tab" onclick="showTab('regras', this)">Regras (Mínimo / Ignorar / Espelhado / Kits)</button>
    <button class="tab" onclick="showTab('diag', this)">Conferir SKU</button>
  </div>

  <div class="panel active" id="tab-envio">
    <div class="card">
      <h2>1. Enviar o estoque físico</h2>
      <p class="hint">Envie apenas o arquivo do estoque físico. O app aplica as regras cadastradas,
      consulta o Tiny e mostra uma prévia. Nada é gravado no Tiny antes de você confirmar.
      A comparação usa apenas os números do código (DS101010 e MV101010 são o mesmo produto).</p>
      <input type="file" id="file" accept=".csv,.txt">
      <button class="btn" id="btnSend" onclick="enviar()">Analisar arquivo</button>
      <div class="status" id="status" style="margin-top:10px"></div>
      <div class="hint" id="catalogo" style="margin-top:6px"></div>
    </div>

    <div class="card" id="previewCard" style="display:none">
      <h2>2. Prévia antes de gravar</h2>
      <div class="cards" id="cards"></div>
      <button class="btn btn-green" id="btnApply" onclick="confirmar()" disabled>Confirmar atualização no Tiny</button>
      <div class="hint" id="ocorrencias" style="margin-top:10px"></div>
      <table>
        <thead><tr>
          <th>SKU</th><th>Produto</th><th>Origem</th><th class="num">Qtd a enviar</th>
          <th class="num">Saldo Tiny</th><th class="num">Custo a enviar</th><th class="num">Custo Tiny</th>
          <th>Situação</th><th>Observação</th>
        </tr></thead>
        <tbody id="rows"></tbody>
      </table>
      <div class="hint" id="more" style="margin-top:8px"></div>
    </div>
  </div>

  <div class="panel" id="tab-regras">
    <div class="card">
      <h3>Importar regras do computador</h3>
      <p class="hint">Importe os .json que você já usava no Comparador local. Escolha o tipo,
      selecione o arquivo e clique em Importar. Marque "Substituir tudo" só se quiser apagar
      as regras atuais.</p>
      <div class="row">
        <select id="imp-tipo">
          <option value="extras">Estoque mínimo</option>
          <option value="ignored">Ignorar no ERP</option>
          <option value="shared">Espelhado</option>
          <option value="kits">Kits</option>
        </select>
        <input type="file" id="imp-file" accept=".json">
        <label class="hint"><input type="checkbox" id="imp-subst"> Substituir tudo</label>
        <button class="btn btn-sm" onclick="importar()">Importar</button>
      </div>
      <div class="hint" id="imp-out"></div>
    </div>

    <div class="card">
      <h3>Baixar cópia atualizada (para a sua máquina)</h3>
      <p class="hint">Depois de qualquer alteração (incluir ou remover), clique no botão da regra
      que mudou. O arquivo .json é salvo no seu computador com o nome original — guarde essa
      cópia como backup; ela é a sua versão oficial.</p>
      <div class="row">
        <button class="btn btn-sm" onclick="baixar('extras')">Baixar Estoque mínimo</button>
        <button class="btn btn-sm" onclick="baixar('ignored')">Baixar Ignorar no ERP</button>
        <button class="btn btn-sm" onclick="baixar('shared')">Baixar Espelhado</button>
        <button class="btn btn-sm" onclick="baixar('kits')">Baixar Kits</button>
      </div>
    </div>

    <div class="card">
      <h3>Estoque mínimo fixo (ERP)</h3>
      <p class="hint">O ERP recebe o maior valor entre o físico e o mínimo. Sem estoque físico → mínimo.</p>
      <div class="row">
        <input id="min-sku" placeholder="SKU" style="width:180px">
        <input id="min-qty" placeholder="Mínimo" style="width:110px">
        <button class="btn btn-sm" onclick="addExtra()">+ Adicionar</button>
      </div>
      <table><thead><tr><th>SKU</th><th class="num">Mínimo</th><th></th></tr></thead>
      <tbody id="tb-extras"></tbody></table>

      <h3>Ignorar no ERP</h3>
      <p class="hint">Esses SKUs não são enviados ao Tiny, mesmo presentes no estoque físico.</p>
      <div class="row">
        <input id="ign-sku" placeholder="SKU" style="width:180px">
        <input id="ign-obs" placeholder="Obs (opcional)" style="width:220px">
        <button class="btn btn-sm" onclick="addIgnored()">+ Adicionar</button>
      </div>
      <table><thead><tr><th>SKU</th><th>Obs</th><th></th></tr></thead>
      <tbody id="tb-ignored"></tbody></table>

      <h3>Estoque espelhado (mesmo saldo)</h3>
      <p class="hint">Todos os SKUs do grupo recebem o maior saldo do grupo. Separe por vírgula.</p>
      <div class="row">
        <input id="esp-skus" placeholder="DS101010, DS101011, DS101012" style="width:360px">
        <button class="btn btn-sm" onclick="addShared()">+ Adicionar</button>
      </div>
      <table><thead><tr><th>Grupo</th><th></th></tr></thead>
      <tbody id="tb-shared"></tbody></table>

      <h3>Kits / Custos personalizados</h3>
      <p class="hint">Custo do kit = soma (custo do componente × quantidade). O estoque do kit não é enviado.</p>
      <div class="row">
        <input id="kit-sku" placeholder="SKU do Kit (ex: DS510004 - DS800067 - 40)" style="width:330px">
        <input id="kit-comps" placeholder="Componentes (ex: DS510004:1, DS800067:40)" style="width:330px">
        <button class="btn btn-sm" onclick="addKit()">+ Salvar Kit</button>
      </div>
      <table><thead><tr><th>SKU do Kit</th><th>Composição</th><th></th></tr></thead>
      <tbody id="tb-kits"></tbody></table>
    </div>
  </div>

  <div class="panel" id="tab-diag">
    <div class="card">
      <h2>Conferir SKU no Tiny</h2>
      <p class="hint">Consulta o código direto na API do Tiny e mostra o que encontrou.</p>
      <div class="row">
        <input id="chk-sku" placeholder="Ex: DS000001" style="width:220px">
        <button class="btn btn-sm" onclick="conferir()">Conferir</button>
      </div>
      <div id="chk-out" class="hint"></div>
    </div>
  </div>
</div>

<script>
let jobId = null;

function esc(v) {
  return String(v === null || v === undefined ? '' : v)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

function fmt(v) {
  if (v === null || v === undefined || v === '') return '—';
  return String(v).replace('.', ',');
}

function showTab(id, btn) {
  document.querySelectorAll('.panel').forEach(function (p) { p.classList.remove('active'); });
  document.querySelectorAll('.tab').forEach(function (t) { t.classList.remove('active'); });
  document.getElementById('tab-' + id).classList.add('active');
  btn.classList.add('active');
  if (id === 'regras') loadRules();
}

function baixar(tipo) {
  window.location = '/api/tiny/rules/export/' + tipo;
}

async function enviar() {
  const f = document.getElementById('file').files[0];
  if (!f) { alert('Selecione o arquivo do estoque físico.'); return; }
  document.getElementById('status').textContent = 'Lendo o arquivo...';
  document.getElementById('btnSend').disabled = true;
  const fd = new FormData();
  fd.append('fisico_csv', f);
  const r = await fetch('/api/tiny/sync/preview', { method: 'POST', body: fd });
  document.getElementById('btnSend').disabled = false;
  if (!r.ok) {
    const d = await r.json().catch(function () { return {}; });
    document.getElementById('status').textContent = 'Erro: ' + (d.detail || 'falha ao ler o arquivo.');
    return;
  }
  const d = await r.json();
  jobId = d.job_id;
  document.getElementById('previewCard').style.display = 'block';
  document.getElementById('btnApply').disabled = true;
  document.getElementById('rows').innerHTML = '';
  poll();
}

async function poll() {
  const r = await fetch('/api/tiny/sync/status/' + jobId);
  if (!r.ok) return;
  const j = await r.json();
  const st = document.getElementById('status');

  if (j.catalog) {
    document.getElementById('catalogo').textContent =
      'Produtos lidos do Tiny: ' + j.catalog;
  }

  if (j.state === 'previewing') {
    st.textContent = 'Consultando o Tiny: ' + j.progress.done + ' de ' + j.progress.total + ' itens...';
    setTimeout(poll, 1200);
    return;
  }
  if (j.state === 'applying') {
    st.textContent = 'Gravando no Tiny: ' + j.progress.done + ' de ' + j.progress.total + '...';
    setTimeout(poll, 1500);
    return;
  }

  st.textContent = j.message || '';
  exibirResumo(j.counts);

  if (j.state === 'preview_ready') {
    document.getElementById('btnApply').disabled = (j.counts.ok === 0);
  }
  if (j.state === 'preview_ready' || j.state === 'done') {
    await carregarLinhas();
  }
}

function exibirResumo(c) {
  document.getElementById('cards').innerHTML =
    '<div class="mini"><b>' + c.total + '</b>itens na análise</div>' +
    '<div class="mini"><b>' + c.ok + '</b>prontos para atualizar</div>' +
    '<div class="mini"><b>' + c.blocked + '</b>bloqueados</div>' +
    '<div class="mini"><b>' + (c.applied || 0) + '</b>gravados no Tiny</div>';
}

async function carregarLinhas() {
  const r = await fetch('/api/tiny/sync/rows/' + jobId + '?offset=0&limit=500');
  if (!r.ok) return;
  const d = await r.json();
  const tb = document.getElementById('rows');
  tb.innerHTML = d.rows.map(function (x) {
    const cls = x.status === 'ok' ? 't-ok' : (x.status === 'blocked' ? 't-blocked' : 't-error');
    const rot = x.status === 'ok' ? (x.applied ? 'Gravado' : 'Pronto')
              : (x.status === 'blocked' ? 'Bloqueado' : 'Erro');
    const origem = x.origem || 'Arquivo';
    const obs = x.apply_message || x.reason || '';
    return '<tr>' +
      '<td>' + esc(x.sku) + '</td>' +
      '<td>' + esc(x.tiny_name || x.name || '') + '</td>' +
      '<td><span class="tag t-min">' + esc(origem) + '</span></td>' +
      '<td class="num">' + (x.kind === 'kit' ? '—' : fmt(x.qty)) + '</td>' +
      '<td class="num">' + fmt(x.tiny_stock) + '</td>' +
      '<td class="num">' + fmt(x.cost) + '</td>' +
      '<td class="num">' + fmt(x.tiny_cost) + '</td>' +
      '<td><span class="tag ' + cls + '">' + rot + '</span></td>' +
      '<td>' + esc(obs) + '</td>' +
      '</tr>';
  }).join('');

  document.getElementById('more').textContent = d.total > d.rows.length
    ? 'Mostrando as primeiras ' + d.rows.length + ' linhas de ' + d.total + '.'
    : '';

  const oc = (d.ocorrencias || []);
  document.getElementById('ocorrencias').textContent = oc.length
    ? 'Linhas ignoradas na leitura: ' + oc.map(function (o) {
        return (o.linha ? o.linha + ' ' : '') + '(' + o.sku + ': ' + o.motivo + ')';
      }).join(' | ')
    : '';
}

async function confirmar() {
  if (!confirm('Confirma gravar as alterações no Tiny? O estoque será substituído pelo saldo calculado (balanço) e um novo registro de custo com a data de hoje será lançado.')) return;
  document.getElementById('btnApply').disabled = true;
  const r = await fetch('/api/tiny/sync/confirm/' + jobId, { method: 'POST' });
  if (!r.ok) {
    const d = await r.json().catch(function () { return {}; });
    document.getElementById('status').textContent = 'Erro: ' + (d.detail || 'falha ao confirmar.');
    document.getElementById('btnApply').disabled = false;
    return;
  }
  poll();
}

async function loadRules() {
  const r = await fetch('/api/tiny/rules');
  if (!r.ok) return;
  const d = await r.json();
  document.getElementById('tb-extras').innerHTML =
    Object.entries(d.extras || {}).map(function (kv) {
      const k = kv[0], v = kv[1];
      return '<tr><td>' + esc(v[0]) + '</td><td class="num">' + esc(v[1]) + '</td>' +
        '<td><button class="btn btn-sm" onclick="delRule(\'extras\',\'' + esc(k) + '\')">X</button></td></tr>';
    }).join('');
  document.getElementById('tb-ignored').innerHTML =
    Object.entries(d.ignored || {}).map(function (kv) {
      const k = kv[0], v = kv[1];
      return '<tr><td>' + esc(v[0]) + '</td><td>' + esc(v[1] || '') + '</td>' +
        '<td><button class="btn btn-sm" onclick="delRule(\'ignored\',\'' + esc(k) + '\')">X</button></td></tr>';
    }).join('');
  document.getElementById('tb-shared').innerHTML =
    (d.shared || []).map(function (g, i) {
      return '<tr><td>' + esc(g.join(' = ')) + '</td>' +
        '<td><button class="btn btn-sm" onclick="delRule(\'shared\',' + i + ')">X</button></td></tr>';
    }).join('');
  document.getElementById('tb-kits').innerHTML =
    Object.entries(d.kits || {}).map(function (kv) {
      const k = kv[0], comps = kv[1];
      const txt = comps.map(function (c) { return c.qty + 'x ' + c.sku; }).join(' + ');
      return '<tr><td>' + esc(k) + '</td><td>' + esc(txt) + '</td>' +
        '<td><button class="btn btn-sm" onclick="delRule(\'kits\',\'' + encodeURIComponent(k) + '\')">X</button></td></tr>';
    }).join('');
}

async function importar() {
  const tipo = document.getElementById('imp-tipo').value;
  const f = document.getElementById('imp-file').files[0];
  const out = document.getElementById('imp-out');
  if (!f) { alert('Selecione o arquivo .json.'); return; }
  const fd = new FormData();
  fd.append('tipo', tipo);
  fd.append('substituir', document.getElementById('imp-subst').checked ? '1' : '0');
  fd.append('arquivo', f);
  out.textContent = 'Importando...';
  const r = await fetch('/api/tiny/rules/import', { method: 'POST', body: fd });
  if (!r.ok) {
    const d = await r.json().catch(function () { return {}; });
    out.textContent = 'Erro: ' + (d.detail || 'falha ao importar.');
    return;
  }
  const d = await r.json();
  out.textContent = d.message || 'Importado.';
  loadRules();
}

async function addExtra() {
  const sku = document.getElementById('min-sku').value.trim();
  const qty = document.getElementById('min-qty').value.trim();
  if (!sku || !qty) return;
  const r = await fetch('/api/tiny/rules/extras', {
    method: 'POST', headers: {'Content-Type':'application/json'},
    body: JSON.stringify({sku: sku, qty: qty})
  });
  if (r.ok) {
    document.getElementById('min-sku').value = '';
    document.getElementById('min-qty').value = '';
    loadRules();
  } else {
    const d = await r.json().catch(function () { return {}; });
    alert('Erro: ' + (d.detail || 'não foi possível salvar.'));
  }
}

async function addIgnored() {
  const sku = document.getElementById('ign-sku').value.trim();
  const obs = document.getElementById('ign-obs').value.trim();
  if (!sku) return;
  const r = await fetch('/api/tiny/rules/ignored', {
    method: 'POST', headers: {'Content-Type':'application/json'},
    body: JSON.stringify({sku: sku, obs: obs})
  });
  if (r.ok) {
    document.getElementById('ign-sku').value = '';
    document.getElementById('ign-obs').value = '';
    loadRules();
  }
}

async function addShared() {
  const raw = document.getElementById('esp-skus').value.trim();
  const skus = raw.split(',').map(function (s) { return s.trim(); }).filter(Boolean);
  if (skus.length < 2) { return alert('Informe pelo menos 2 SKUs separados por vírgula.'); }
  const r = await fetch('/api/tiny/rules/shared', {
    method: 'POST', headers: {'Content-Type':'application/json'},
    body: JSON.stringify({skus: skus})
  });
  if (r.ok) {
    document.getElementById('esp-skus').value = '';
    loadRules();
  } else {
    alert('Erro ao salvar grupo espelhado.');
  }
}

async function addKit() {
  const sku = document.getElementById('kit-sku').value.trim().toUpperCase();
  const raw = document.getElementById('kit-comps').value.trim();
  const components = raw.split(',').map(function (p) {
    const parts = p.split(':');
    const s = (parts[0] || '').trim();
    const q = (parts[1] || '1').trim().replace(',', '.');
    return s ? { sku: s.toUpperCase(), qty: parseFloat(q || '1') } : null;
  }).filter(Boolean);
  if (!sku || !components.length) {
    return alert('Preencha SKU e componentes no formato SKU:QTD.');
  }
  const r = await fetch('/api/tiny/rules/kits', {
    method: 'POST', headers: {'Content-Type':'application/json'},
    body: JSON.stringify({sku: sku, components: components})
  });
  if (r.ok) {
    document.getElementById('kit-sku').value = '';
    document.getElementById('kit-comps').value = '';
    loadRules();
  } else {
    const d = await r.json().catch(function () { return {}; });
    alert('Erro: ' + (d.detail || 'não foi possível salvar o kit.'));
  }
}

async function delRule(tipo, chave) {
  await fetch('/api/tiny/rules/' + tipo + '/' + chave, { method: 'DELETE' });
  loadRules();
}

async function conferir() {
  const sku = document.getElementById('chk-sku').value.trim();
  if (!sku) return;
  const out = document.getElementById('chk-out');
  out.textContent = 'Consultando...';
  const r = await fetch('/api/tiny/check?sku=' + encodeURIComponent(sku));
  if (!r.ok) {
    const d = await r.json().catch(function () { return {}; });
    out.textContent = 'Erro: ' + (d.detail || 'falha na consulta.');
    return;
  }
  const d = await r.json();
  if (!d.itens.length) {
    out.textContent = 'Nenhum produto encontrado no Tiny com o código "' + d.consulta + '".';
    return;
  }
  out.innerHTML = d.itens.map(function (i) {
    return 'ID ' + i.id + ' · SKU "' + esc(i.sku) + '" · ' + esc(i.descricao) +
      ' · situação ' + esc(i.situacao) + ' · tipo ' + esc(i.tipo);
  }).join('<br>');
}
</script>
</body>
</html>
"""
