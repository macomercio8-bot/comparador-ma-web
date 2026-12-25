import io
import os
import re
import shutil
import tempfile
from decimal import Decimal
from typing import Optional

import openpyxl
import requests
from fastapi import FastAPI, File, Form, Header, HTTPException, UploadFile
from fastapi.responses import HTMLResponse, JSONResponse, StreamingResponse
from openpyxl.cell.cell import MergedCell

app = FastAPI(title="Comparador MA Comércio - Web")
APP_PASSWORD = os.getenv("APP_PASSWORD", "").strip()
TINY_TOKEN = os.getenv("TINY_API_TOKEN", "").strip()


def check_auth(pwd: Optional[str]):
    if APP_PASSWORD and (pwd or "").strip() != APP_PASSWORD:
        raise HTTPException(status_code=401, detail="Senha inválida.")


@app.get("/health")
def health():
    return {"status": "ok", "tiny_token_configured": bool(TINY_TOKEN)}


@app.get("/api/tiny/ping")
def tiny_ping(x_app_password: Optional[str] = Header(default=None)):
    check_auth(x_app_password)
    if not TINY_TOKEN:
        return JSONResponse(
            status_code=400,
            content={"status": "Erro", "total_produtos": 0, "detalhe": "TINY_API_TOKEN não configurado."},
        )

    try:
        resp = requests.post(
            "https://api.tiny.com.br/api2/produtos.pesquisa.php",
            data={"token": TINY_TOKEN, "formato": "json", "pesquisa": ""},
            timeout=20,
        )
        resp.raise_for_status()
        payload = resp.json()
        retorno = payload.get("retorno", {})
        status = retorno.get("status", "Erro")
        produtos = retorno.get("produtos") or []

        if str(status).upper() != "OK":
            erros = retorno.get("erros") or []
            detalhe = "; ".join(e.get("erro", str(e)) for e in erros) if erros else str(payload)
            return JSONResponse(
                content={
                    "status": "Erro",
                    "total_produtos": 0,
                    "codigo_erro": retorno.get("codigo_erro"),
                    "detalhe": detalhe,
                }
            )

        return {"status": "OK", "total_produtos": len(produtos)}
    except Exception as exc:
        return JSONResponse(
            content={"status": "Erro", "total_produtos": 0, "detalhe": str(exc)},
        )


def _norm_sku(val) -> str:
    if val is None:
        return ""
    s = str(val).strip().upper()
    return re.sub(r"\s+", "", s)


def _to_decimal(val) -> Optional[Decimal]:
    if val is None or val == "":
        return None
    if isinstance(val, (int, float, Decimal)):
        return Decimal(str(val))
    txt = str(val).strip().replace("R$", "").replace(" ", "")
    if "," in txt and "." in txt:
        txt = txt.replace(".", "").replace(",", ".")
    elif "," in txt:
        txt = txt.replace(",", ".")
    try:
        return Decimal(txt)
    except Exception:
        return None


def _carregar_mapa_promocao(file_bytes: bytes) -> dict:
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=False)
    ws = wb.active
    headers = {}
    for col in range(1, ws.max_column + 1):
        h = str(ws.cell(1, col).value or "").strip().lower()
        if h:
            headers[h] = col

    sku_col = next(
        (idx for k, idx in headers.items() if any(t in k for t in ("sku", "mlb", "código", "codigo", "item_id", "anúncio", "anuncio"))),
        1,
    )
    preco_col = next(
        (idx for k, idx in headers.items() if any(t in k for t in ("preço", "preco", "promoc", "oferta", "deal", "valor"))),
        None,
    )

    mapa = {}
    for row in range(2, ws.max_row + 1):
        sku = _norm_sku(ws.cell(row, sku_col).value)
        if not sku:
            continue
        valores = {}
        if preco_col:
            valores["preco"] = ws.cell(row, preco_col).value
        mapa[sku] = valores
    return mapa


@app.post("/api/promocao/sincronizar")
async def sincronizar_promocao(
    promocao_antiga: UploadFile = File(...),
    nova_promocao: UploadFile = File(...),
    x_app_password: Optional[str] = Header(default=None),
):
    check_auth(x_app_password)

    antiga_bytes = await promocao_antiga.read()
    nova_bytes = await nova_promocao.read()

    mapa_antigo = _carregar_mapa_promocao(antiga_bytes)

    with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp:
        tmp.write(nova_bytes)
        tmp_path = tmp.name

    try:
        wb = openpyxl.load_workbook(tmp_path, data_only=False)
        ws = wb.active
        headers = {}
        for col in range(1, ws.max_column + 1):
            h = str(ws.cell(1, col).value or "").strip().lower()
            if h:
                headers[h] = col

        sku_col = next(
            (idx for k, idx in headers.items() if any(t in k for t in ("sku", "mlb", "código", "codigo", "item_id", "anúncio", "anuncio"))),
            1,
        )
        preco_col = next(
            (idx for k, idx in headers.items() if any(t in k for t in ("preço", "preco", "promoc", "oferta", "deal", "valor"))),
            None,
        )

        if preco_col:
            for row in range(2, ws.max_row + 1):
                cell = ws.cell(row, preco_col)
                if isinstance(cell, MergedCell):
                    continue
                sku = _norm_sku(ws.cell(row, sku_col).value)
                if sku in mapa_antigo and mapa_antigo[sku].get("preco") is not None:
                    dec = _to_decimal(mapa_antigo[sku]["preco"])
                    cell.value = float(dec) if dec is not None else mapa_antigo[sku]["preco"]

        out = io.BytesIO()
        wb.save(out)
        out.seek(0)
        nome_saida = f"promocao_sincronizada_{nova_promocao.filename or 'nova.xlsx'}"
        return StreamingResponse(
            out,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": f'attachment; filename="{nome_saida}"'},
        )
    finally:
        if os.path.exists(tmp_path):
            shutil.rmtree(os.path.dirname(tmp_path), ignore_errors=True) if False else os.remove(tmp_path)


@app.get("/", response_class=HTMLResponse)
def home():
    return """<!doctype html>
<html lang="pt-BR"><head><meta charset="utf-8"><title>Comparador MA Comércio</title>
<style>
body{font-family:Segoe UI,Arial,sans-serif;max-width:780px;margin:32px auto;padding:0 16px;background:#f4f6f9;color:#1f2937}
.box{background:#fff;padding:20px;border-radius:10px;box-shadow:0 1px 4px rgba(0,0,0,.08);margin-bottom:18px}
input,button{padding:9px 12px;border-radius:6px;border:1px solid #cbd5e1;font-size:14px}
button{background:#14532d;color:#fff;border:none;font-weight:600;cursor:pointer}
button:hover{background:#166534}
.row{display:flex;gap:10px;align-items:center;flex-wrap:wrap;margin-bottom:12px}
#statusTiny{font-weight:600;margin-left:8px}
</style></head>
<body>
<h1>Comparador MA Comércio (Online)</h1>
<div class="box">
  <div class="row">
    <label for="pwd">Senha do app:</label>
    <input type="password" id="pwd" autocomplete="current-password">
  </div>
  <div class="row">
    <button type="button" onclick="testarTiny()">Testar Conexão Tiny API</button>
    <span id="statusTiny"></span>
  </div>
</div>
<div class="box">
  <h2>Atualizar Promoção Mercado Livre</h2>
  <form id="formPromo" onsubmit="enviarPromo(event)">
    <div class="row">
      <label>Promoção antiga (.xlsx):</label>
      <input type="file" name="promocao_antiga" accept=".xlsx" required>
    </div>
    <div class="row">
      <label>Nova promoção (.xlsx):</label>
      <input type="file" name="nova_promocao" accept=".xlsx" required>
    </div>
    <button type="submit">Gerar Nova Promoção Idêntica</button>
  </form>
</div>
<script>
async function testarTiny(){
  const pwd = document.getElementById("pwd").value;
  const el = document.getElementById("statusTiny");
  el.textContent = "Testando...";
  const r = await fetch("/api/tiny/ping", {headers: {"x-app-password": pwd}});
  const data = await r.json();
  el.textContent = data.status + (data.detalhe ? " - " + data.detalhe : " (Produtos: " + data.total_produtos + ")");
}
async function enviarPromo(ev){
  ev.preventDefault();
  const pwd = document.getElementById("pwd").value;
  const fd = new FormData(ev.target);
  const r = await fetch("/api/promocao/sincronizar", {
    method: "POST",
    headers: {"x-app-password": pwd},
    body: fd
  });
  if(!r.ok){
    alert("Erro ao processar: " + r.status);
    return;
  }
  const blob = await r.blob();
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = "promocao_sincronizada.xlsx";
  a.click();
  URL.revokeObjectURL(url);
}
</script>
</body></html>"""
