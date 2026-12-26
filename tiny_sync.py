"""tiny_sync.py — atualização direta de estoque e custo no Tiny (API v3).

Fluxo: você envia só o CSV do estoque físico (Produto, Quant, Custo).
O app consulta o Tiny, mostra uma prévia e só grava depois de você confirmar.

Ativação — estas duas linhas devem estar no FINAL do app.py:
    from tiny_sync import router as tiny_sync_router
    app.include_router(tiny_sync_router)

A tela nova fica em: https://comparador-ma-web.onrender.com/tiny
"""

import csv
import hashlib
import hmac
import io
import json
import os
import re
import threading
import time
import unicodedata
import uuid
from datetime import datetime
from typing import Dict, List, Optional, Tuple

import requests
from fastapi import APIRouter, File, HTTPException, Request, UploadFile
from fastapi.responses import HTMLResponse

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

SKU_RE = re.compile(r"^[A-Za-z]{1,4}\s*[-_]?\s*\d+")

# Índices padrão do relatório do sistema físico (linha dividida por aspas,
# ignorando pedaços vazios): Produto, Descrição, Grupo, Quant, U.Estoque, Custo, TotCusto
LAYOUT_PADRAO = {"prod": 0, "desc": 1, "qty": 3, "cost": 5, "tot": 6}

router = APIRouter()

_JOBS: Dict[str, dict] = {}
_JOBS_LOCK = threading.Lock()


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


def _catalogo_por_sku() -> Dict[str, List[dict]]:
    mapa: Dict[str, List[dict]] = {}
    for produto in _paginar("/produtos"):
        sku = str(produto.get("sku") or "").strip().upper()
        if not sku:
            continue
        mapa.setdefault(sku, []).append(
            {"id": produto.get("id"), "nome": produto.get("descricao") or ""}
        )
    return mapa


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
def _norm(texto: str) -> str:
    base = unicodedata.normalize("NFKD", str(texto or "").strip().lower())
    return "".join(c for c in base if not unicodedata.combining(c))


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


def _dividir(linha: str) -> List[str]:
    return [parte.strip() for parte in linha.split('"') if parte.strip()]


def _registros(texto: str) -> List[str]:
    """Junta linhas quebradas: um registro do relatório termina com aspas."""
    registros: List[str] = []
    atual = ""
    for linha in texto.splitlines():
        if not linha.strip():
            continue
        atual = f"{atual} {linha.strip()}" if atual else linha.strip()
        if atual.endswith('"'):
            registros.append(atual)
            atual = ""
    if atual.strip():
        registros.append(atual)
    return registros


def _csv_rows(texto: str, delim: str) -> List[List[str]]:
    rows: List[List[str]] = []
    try:
        for row in csv.reader(io.StringIO(texto), delimiter=delim):
            if row:
                rows.append([str(c).strip() for c in row])
    except Exception:  # noqa: BLE001
        return []
    return rows


def ler_estoque_fisico(conteudo: bytes):
    """Lê o relatório e devolve (linhas válidas, ocorrências, diagnóstico)."""
    texto, encoding = _detectar_texto(conteudo)
    registros = _registros(texto)
    diag = {
        "encoding": encoding,
        "linhas_texto": len(texto.splitlines()),
        "registros": len(registros),
        "ignorados": 0,
        "amostras": [],
        "fallback": "",
    }

    def processar(lista: List[List[str]]):
        layout = dict(LAYOUT_PADRAO)
        linhas: List[dict] = []
        ocorrencias: List[dict] = []
        vistos = set()
        ignorados = 0

        for numero, tokens in enumerate(lista, 1):
            if len(tokens) < 4:
                ignorados += 1
                continue

            nomes = [_norm(t) for t in tokens]
            if "produto" in nomes and "quant" in nomes:
                try:
                    layout["prod"] = nomes.index("produto")
                    layout["qty"] = nomes.index("quant")
                    if "descricao" in nomes:
                        layout["desc"] = nomes.index("descricao")
                    if "custo" in nomes:
                        layout["cost"] = nomes.index("custo")
                    if "totcusto" in nomes:
                        layout["tot"] = nomes.index("totcusto")
                except ValueError:
                    pass
                continue

            def pegar(indice: int) -> str:
                return tokens[indice] if 0 <= indice < len(tokens) else ""

            sku = pegar(layout["prod"]).strip()
            if not sku or not SKU_RE.match(sku):
                ignorados += 1
                continue

            qty = _num(pegar(layout["qty"]))
            custo = _num(pegar(layout["cost"]))
            total_arquivo = _num(pegar(layout["tot"]))

            if qty is None or custo is None:
                ocorrencias.append(
                    {"linha": numero, "sku": sku, "motivo": "Quant ou Custo inválido."}
                )
                continue
            if total_arquivo is not None and abs(qty * custo - total_arquivo) > 0.05:
                ocorrencias.append(
                    {
                        "linha": numero,
                        "sku": sku,
                        "motivo": "Quant x Custo não confere com TotCusto.",
                    }
                )
                continue

            chave = sku.upper()
            if chave in vistos:
                ocorrencias.append(
                    {"linha": numero, "sku": sku, "motivo": "SKU repetido no arquivo."}
                )
                continue
            vistos.add(chave)

            linhas.append(
                {
                    "linha": numero,
                    "sku": sku,
                    "name": pegar(layout["desc"]),
                    "qty": qty,
                    "cost": custo,
                }
            )

        return linhas, ocorrencias, ignorados

    linhas, ocorrencias, ignorados = processar([_dividir(r) for r in registros])

    if not linhas:
        for delim in (";", ",", "\t"):
            alternativo = _csv_rows(texto, delim)
            if not alternativo:
                continue
            linhas, ocorrencias, ignorados = processar(alternativo)
            if linhas:
                diag["fallback"] = f"csv('{delim}')"
                break

    diag["ignorados"] = ignorados
    diag["amostras"] = [r[:200] for r in registros[:3]]
    return linhas, ocorrencias, diag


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
        catalogo = _catalogo_por_sku()
        saldos = _saldo_por_produto()
    except Exception as exc:  # noqa: BLE001
        job["state"] = "error"
        job["message"] = f"Falha ao consultar o Tiny: {exc}"
        return

    for indice, row in enumerate(job["rows"]):
        row["status"] = "ok"
        row["reason"] = ""
        chave = row["sku"].strip().upper()
        encontrados = catalogo.get(chave) or []

        if not encontrados:
            row["status"] = "blocked"
            row["reason"] = "SKU não encontrado no Tiny."
        elif len(encontrados) > 1:
            row["status"] = "blocked"
            row["reason"] = f"{len(encontrados)} cadastros com este SKU no Tiny — bloqueado."
        else:
            produto_id = encontrados[0]["id"]
            row["product_id"] = produto_id
            row["tiny_name"] = encontrados[0]["nome"]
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

    for indice, row in enumerate(job["rows"]):
        if row.get("applied") or row.get("status") != "ok":
            job["progress"]["done"] = indice + 1
            continue
        try:
            qty = float(row["qty"])
            custo = float(row["cost"])
            saldo_atual = row.get("tiny_stock")
            custo_atual = row.get("tiny_cost")

            iguais = (
                saldo_atual is not None
                and custo_atual is not None
                and abs(qty - float(saldo_atual)) < 0.005
                and abs(custo - float(custo_atual)) < 0.005
            )
            if iguais:
                row["applied"] = True
                row["apply_message"] = "Já estava igual no Tiny — nada enviado."
                job["progress"]["done"] = indice + 1
                continue

            _tiny(
                "POST",
                f"/estoque/{row['product_id']}",
                body={
                    "tipo": "B",
                    "quantidade": qty,
                    "precoUnitario": custo,
                    "observacoes": f"Estoque fisico {job['filename']} ({job['created']})",
                },
            )
            row["stock_done"] = True

            if row.get("cost_id") is not None:
                _tiny(
                    "PUT",
                    f"/produtos/{row['product_id']}/custos",
                    body=[
                        {
                            "id": row["cost_id"],
                            "precoCusto": custo,
                            "custoMedio": custo,
                        }
                    ],
                )
                row["cost_done"] = True

            row["applied"] = True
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
                f"linhas lidas: {diag.get('linhas_texto')} | "
                f"registros: {diag.get('registros')} | "
                f"ignorados: {diag.get('ignorados')} | "
                f"formato alternativo: {diag.get('fallback') or 'não usado'} | "
                f"amostra: {' // '.join(diag.get('amostras') or [])}"
            ),
        )

    job_id = _novo_job(fisico_csv.filename or "estoque.csv", linhas, ocorrencias)
    threading.Thread(target=_montar_previa, args=(job_id,), daemon=True).start()
    return {"ok": True, "job_id": job_id, "total": len(linhas), "ocorrencias": len(ocorrencias)}


@router.get("/api/tiny/sync/status/{job_id}")
def tiny_sync_status(job_id: str, request: Request):
    _exigir_login(request)
    job = _JOBS.get(job_id)
    if not job:
        raise HTTPException(404, "Análise não encontrada. Envie o arquivo novamente.")
    return {
        "state": job["state"],
        "message": job["message"],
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
.card { background: #fff; padding: 18px 20px; border-radius: 10px; margin-bottom: 14px;
  box-shadow: 0 1px 3px rgba(0,0,0,.06); }
.card h2 { margin: 0 0 12px; color: #17325c; font-size: 15px; }
.hint { font-size: 13px; color: #4b5563; }
.status { font-size: 13px; font-weight: 600; color: #155e35; }
table { width: 100%; border-collapse: collapse; font-size: 13px; margin-top: 8px; }
th, td { border-bottom: 1px solid #e5e7eb; padding: 6px 8px; text-align: left; }
th { background: #f8fafc; font-weight: 600; }
td.num, th.num { text-align: right; }
.tag { padding: 2px 8px; border-radius: 10px; font-size: 11px; font-weight: 700; }
.t-ok { background: #dcfce7; color: #166534; }
.t-blocked { background: #fef3c7; color: #92400e; }
.t-error { background: #fee2e2; color: #991b1b; }
.cards { display: grid; grid-template-columns: repeat(4, 1fr); gap: 12px; margin: 12px 0; }
.mini { background: #f8fafc; border-radius: 8px; padding: 12px; font-size: 12px; color: #4b5563; }
.mini b { display: block; font-size: 20px; color: #17325c; }
</style>
</head>
<body>
<div class="wrap">
  <div class="topbar">
    <h1>Atualizar Tiny — Estoque e Custo</h1>
    <a class="btn" href="/">Comparador</a>
  </div>

  <div class="card">
    <h2>1. Enviar o estoque físico</h2>
    <p class="hint">Envie apenas o arquivo do estoque físico. O app lê Produto (SKU), Quant e Custo,
    consulta o Tiny e mostra uma prévia. Nada é gravado no Tiny antes de você confirmar.</p>
    <input type="file" id="file" accept=".csv,.txt">
    <button class="btn" id="btnSend" onclick="enviar()">Analisar arquivo</button>
    <div class="status" id="status" style="margin-top:10px"></div>
  </div>

  <div class="card" id="previewCard" style="display:none">
    <h2>2. Prévia antes de gravar</h2>
    <div class="cards" id="cards"></div>
    <button class="btn btn-green" id="btnApply" onclick="confirmar()" disabled>Confirmar atualização no Tiny</button>
    <div class="hint" id="ocorrencias" style="margin-top:10px"></div>
    <table>
      <thead><tr>
        <th>SKU</th><th>Produto</th><th class="num">Qtd arquivo</th><th class="num">Saldo Tiny</th>
        <th class="num">Custo arquivo</th><th class="num">Custo Tiny</th><th>Situação</th><th>Observação</th>
      </tr></thead>
      <tbody id="rows"></tbody>
    </table>
    <div class="hint" id="more" style="margin-top:8px"></div>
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

  if (j.state === 'previewing') {
    st.textContent = 'Consultando o Tiny: ' + j.progress.done + ' de ' + j.progress.total + ' SKUs...';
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
    '<div class="mini"><b>' + c.total + '</b>linhas no arquivo</div>' +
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
    const obs = x.apply_message || x.reason || '';
    return '<tr>' +
      '<td>' + esc(x.sku) + '</td>' +
      '<td>' + esc(x.tiny_name || x.name || '') + '</td>' +
      '<td class="num">' + fmt(x.qty) + '</td>' +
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
        return o.linha + ' (' + o.sku + ': ' + o.motivo + ')';
      }).join(' | ')
    : '';
}

async function confirmar() {
  if (!confirm('Confirma gravar as alterações no Tiny? O estoque será substituído pelo saldo do arquivo (balanço) e o custo será atualizado.')) return;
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
</script>
</body>
</html>
"""
