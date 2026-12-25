import io
import os
import tempfile
from decimal import Decimal
from typing import Optional

import openpyxl
import requests
from fastapi import FastAPI, File, Header, HTTPException, UploadFile
from fastapi.responses import HTMLResponse, JSONResponse, StreamingResponse
from openpyxl.cell.cell import MergedCell

app = FastAPI(title="Comparador MA Comércio - Web")

APP_PASSWORD = os.getenv("APP_PASSWORD", "").strip()
TINY_TOKEN = os.getenv("TINY_API_TOKEN", "").strip()


def check_auth(x_app_password: Optional[str]):
    if APP_PASSWORD and (x_app_password or "").strip() != APP_PASSWORD:
        raise HTTPException(status_code=401, detail="Senha inválida.")


@app.get("/health")
def health():
    return {"status": "ok"}


@app.get("/api/tiny/ping")
def tiny_ping(x_app_password: Optional[str] = Header(default=None)):
    check_auth(x_app_password)
    if not TINY_TOKEN:
        return JSONResponse({"ok": False, "error": "TINY_API_TOKEN não configurado."})
    try:
        resp = requests.post(
            "https://api.tiny.com.br/api2/produtos.pesquisa.php",
            data={"token": TINY_TOKEN, "formato": "json", "pesquisa": ""},
            timeout=20,
        )
        data = resp.json()
        retorno = data.get("retorno", {})
        if retorno.get("status") == "OK":
            produtos = retorno.get("produtos", [])
            return {"ok": True, "message": f"OK (Produtos: {len(produtos)})"}
        return {"ok": False, "error": retorno.get("erros") or str(data)}
    except Exception as exc:
        return {"ok": False, "error": str(exc)}


def _find_promo_header(ws):
    for r in range(1, min(12, ws.max_row + 1)):
        vals = {
            str(ws.cell(r, c).value or "").strip().lower(): c
            for c in range(1, ws.max_column + 1)
        }
        if any("mero do an" in k for k in vals) or "sku" in vals:
            return r, vals
    return 2, {}


def _set_merged_safe(ws, r: int, c: int, val):
    cell = ws.cell(r, c)
    if isinstance(cell, MergedCell):
        for rng in ws.merged_cells.ranges:
            if rng.min_row <= r <= rng.max_row and rng.min_col <= c <= rng.max_col:
                ws.cell(rng.min_row, rng.min_col).value = val
                return
        return
    cell.value = val


@app.post("/api/promocao/sincronizar")
async def sincronizar_promocao(
    promocao_antiga: UploadFile = File(...),
    nova_promocao: UploadFile = File(...),
    x_app_password: Optional[str] = Header(default=None),
):
    check_auth(x_app_password)

    antiga_bytes = await promocao_antiga.read()
    nova_bytes = await nova_promocao.read()
    active_set = {"ativo", "aplicado"}

    with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=
