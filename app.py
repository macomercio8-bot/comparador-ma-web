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

    with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp_old:
        tmp_old.write(antiga_bytes)
        old_path = tmp_old.name

    with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp_new:
        tmp_new.write(nova_bytes)
        new_path = tmp_new.name

    try:
        wb_old = openpyxl.load_workbook(old_path, data_only=True)
        ws_old = wb_old["Promoções"] if "Promoções" in wb_old.sheetnames else wb_old.active
        r_old, h_old = _find_promo_header(ws_old)

        c_mlb_o = next((v for k, v in h_old.items() if "mero do an" in k), 2)
        c_sku_o = next((v for k, v in h_old.items() if k == "sku" or "(sku)" in k), 3)
        c_pct_o = next((v for k, v in h_old.items() if "porcentagem" in k), 7)
        c_fin_o = next((v for k, v in h_old.items() if "preço final" in k), 8)
        c_st_o = next((v for k, v in h_old.items() if "status da promo" in k), 14)

        by_mlb, by_sku = {}, {}
        for r in range(r_old + 1, ws_old.max_row + 1):
            st = str(ws_old.cell(r, c_st_o).value or "").strip().lower()
            if st not in active_set:
                continue
            mlb = str(ws_old.cell(r, c_mlb_o).value or "").strip().upper()
            sku = str(ws_old.cell(r, c_sku_o).value or "").strip().upper()
            rec = (ws_old.cell(r, c_pct_o).value, ws_old.cell(r, c_fin_o).value)
            if mlb:
                by_mlb[mlb] = rec
            if sku:
                by_sku[sku] = rec

        wb_new = openpyxl.load_workbook(new_path)
        ws_new = wb_new["Promoções"] if "Promoções" in wb_new.sheetnames else wb_new.active
        r_new, h_new = _find_promo_header(ws_new)

        c_mlb_n = next((v for k, v in h_new.items() if "mero do an" in k), 2)
        c_sku_n = next((v for k, v in h_new.items() if k == "sku" or "(sku)" in k), 3)
        c_orig_n = next((v for k, v in h_new.items() if "preço original" in k), 6)
        c_pct_n = next((v for k, v in h_new.items() if "porcentagem" in k), 7)
        c_fin_n = next((v for k, v in h_new.items() if "preço final" in k), 8)
        c_act_n = next((v for k, v in h_new.items() if "fazer com este an" in k), 16)

        for r in range(r_new + 1, ws_new.max_row + 1):
            mlb = str(ws_new.cell(r, c_mlb_n).value or "").strip().upper()
            sku = str(ws_new.cell(r, c_sku_n).value or "").strip().upper()
            rec = by_mlb.get(mlb) or by_sku.get(sku)
            if rec:
                pct, fin = rec
                if pct is not None and pct != "":
                    _set_merged_safe(ws_new, r, c_pct_n, pct)
                    try:
                        orig = Decimal(str(ws_new.cell(r, c_orig_n).value).replace(",", "."))
                        pdec = Decimal(str(pct).replace(",", "."))
                        calc = (orig * (Decimal("100") - pdec) / Decimal("100")).quantize(Decimal("0.01"))
                        _set_merged_safe(ws_new, r, c_fin_n, float(calc))
                    except Exception:
                        if fin is not None:
                            _set_merged_safe(ws_new, r, c_fin_n, fin)
                _set_merged_safe(ws_new, r, c_act_n, "Participar")
            else:
                _set_merged_safe(ws_new, r, c_act_n, "Não participar")

        out = io.BytesIO()
        wb_new.save(out)
        out.seek(0)
        nome_saida = f"promocao_sincronizada_{nova_promocao.filename or 'nova.xlsx'}"
        return StreamingResponse(
            out,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": f'attachment; filename="{nome_saida}"'},
        )
    finally:
        for p in (old_path, new_path):
            if os.path.exists(p):
                os.remove(p)


@app.get("/", response_class=HTMLResponse)
def home():
    return """<!DOCTYPE html>
<html lang="pt-BR">
<head>
  <meta charset="utf-8">
  <title>Comparador MA Comércio (Online)</title>
  <style>
    body { font-family: Arial, sans-serif; background: #f3f4f6; margin: 32px; color: #111827; }
    .card { background: #fff; padding: 20px; border-radius: 8px; max-width: 720px; margin-bottom: 16px; box-shadow: 0 1px 3px rgba(0,0,0,.08); }
    button { background: #14532d; color: #fff; border: none; padding: 10px 16px; border-radius: 6px; cursor: pointer; font-weight: bold; }
    .row { margin: 12px 0; }
  </style>
</head>
<body>
  <h1>Comparador MA Comércio (Online)</h1>
  <div class="card">
    <div class="row">
      Senha do app: <input id="pwd" type="password">
      <button type="button" onclick="pingTiny()">Testar Conexão Tiny API</button>
      <span id="tiny-status"></span>
    </div>
  </div>
  <div class="card">
    <h2>Atualizar Promoção Mercado Livre</h2>
    <div class="row">Promoção antiga (.xlsx): <input id="oldFile" type="file" accept=".xlsx"></div>
    <div class="row">Nova promoção (.xlsx): <input id="newFile" type="file" accept=".xlsx"></div>
    <button type="button" onclick="syncPromo()">Gerar Nova Promoção Idêntica</button>
  </div>
  <script>
    async function pingTiny() {
      const pwd = document.getElementById('pwd').value;
      const el = document.getElementById('tiny-status');
      el.textContent = 'A testar...';
      const r = await fetch('/api/tiny/ping', { headers: { 'x-app-password': pwd } });
      const d = await r.json();
      el.textContent = d.ok ? d.message : ('Erro: ' + d.error);
    }
    async function syncPromo() {
      const pwd = document.getElementById('pwd').value;
      const oldF = document.getElementById('oldFile').files[0];
      const newF = document.getElementById('newFile').files[0];
      if (!oldF || !newF) return alert('Selecione os dois ficheiros .xlsx');
      const fd = new FormData();
      fd.append('promocao_antiga', oldF);
      fd.append('nova_promocao', newF);
      const r = await fetch('/api/promocao/sincronizar', { method: 'POST', headers: { 'x-app-password': pwd }, body: fd });
      if (!r.ok) return alert('Erro: ' + r.status);
      const blob = await r.blob();
      const a = document.createElement('a');
      a.href = URL.createObjectURL(blob);
      a.download = 'promocao_sincronizada_' + newF.name;
      a.click();
    }
  </script>
</body>
</html>"""
