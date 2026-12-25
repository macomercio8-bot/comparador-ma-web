import io, os, re, shutil, tempfile
from decimal import Decimal
from typing import Optional
from fastapi import FastAPI, File, Form, Header, HTTPException, UploadFile
from fastapi.responses import HTMLResponse, JSONResponse, StreamingResponse
from openpyxl.cell.cell import MergedCell
import openpyxl
import requests

app = FastAPI(title="Comparador MA Comércio - Web")
APP_PASSWORD = os.getenv("APP_PASSWORD", "")
TINY_TOKEN = os.getenv("TINY_API_TOKEN", "")

def check_auth(pwd: Optional[str]):
    if APP_PASSWORD and pwd != APP_PASSWORD:
        raise HTTPException(status_code=401, detail="Senha inválida.")

@app.get("/health")
def health():
    return {"status": "ok", "tiny_token_configured": bool(TINY_TOKEN)}

@app.get("/", response_class=HTMLResponse)
def home():
    return """
<!doctype html><html lang="pt-BR"><head><meta charset="utf-8"><title>Comparador MA Comércio</title>
<style>
body{font-family:Segoe UI,Arial,sans-serif;max-width:780px;margin:32px auto;padding:0 16px;background:#f4f6f9;color:#1f2937}
.box{background:#fff;padding:20px;border-radius:10px;box-shadow:0 1px 4px rgba(0,0,0,.08);margin-bottom:18px}
input,button{padding:9px 12px;border-radius:6px;border:1px solid #cbd5e1;font-size:14px}
button{background:#155e35;color:#fff;border:none;font-weight:700;cursor:pointer}
.row{margin:10px 0;display:flex;gap:10px;align-items:center;flex-wrap:wrap}
</style></head><body>
<h2>Comparador MA Comércio (Online)</h2>
<div class="box">
  <div class="row"><label>Senha do app:</label><input id="pwd" type="password" placeholder="APP_PASSWORD (se configurada)"></div>
  <div class="row"><button type="button" onclick="testTiny()">Testar Conexão Tiny API</button><span id="tinyStatus"></span></div>
</div>
<div class="box">
  <h3>Atualizar Promoção Mercado Livre</h3>
  <form id="promoForm" action="/api/promo/sync" method="post" enctype="multipart/form-data">
    <input type="hidden" name="pwd" id="pwdHidden">
    <div class="row"><label>Promoção antiga (.xlsx):</label><input type="file" name="old_file" accept=".xlsx" required></div>
    <div class="row"><label>Nova promoção (.xlsx):</label><input type="file" name="new_file" accept=".xlsx" required></div>
    <div class="row"><button type="submit">Gerar Nova Promoção Idêntica</button></div>
  </form>
</div>
<script>
document.getElementById('promoForm').addEventListener('submit', () => {
  document.getElementById('pwdHidden').value = document.getElementById('pwd').value;
});
async function testTiny(){
  const pwd = document.getElementById('pwd').value;
  const r = await fetch('/api/tiny/ping', {headers: {'x-app-password': pwd}});
  const j = await r.json();
  document.getElementById('tinyStatus').innerText = r.ok ? ('OK - ' + (j.status || 'conectado')) : ('Erro: ' + (j.detail || r.status));
}
</script></body></html>
"""

@app.get("/api/tiny/ping")
def tiny_ping(x_app_password: Optional[str] = Header(default=None)):
    check_auth(x_app_password)
    if not TINY_TOKEN:
        raise HTTPException(status_code=400, detail="TINY_API_TOKEN não configurado no Render.")
    resp = requests.post(
        "https://api.tiny.com.br/api2/produtos.pesquisa.php",
        data={"token": TINY_TOKEN, "formato": "json", "pesquisa": "DS"},
        timeout=20,
    )
    data = resp.json()
    retorno = data.get("retorno", {})
    return JSONResponse({"status": retorno.get("status"), "total_produtos": len(retorno.get("produtos", []))})

def set_merged_safe(ws, r: int, c: int, val):
    cell = ws.cell(r, c)
    if isinstance(cell, MergedCell):
        for rng in ws.merged_cells.ranges:
            if rng.min_row <= r <= rng.max_row and rng.min_col <= c <= rng.max_col:
                ws.cell(rng.min_row, rng.min_col).value = val
                return
        return
    cell.value = val

@app.post("/api/promo/sync")
def sync_promo(
    old_file: UploadFile = File(...),
    new_file: UploadFile = File(...),
    pwd: Optional[str] = Form(default=None),
):
    check_auth(pwd)
    with tempfile.TemporaryDirectory() as td:
        old_path = os.path.join(td, "old.xlsx")
        new_path = os.path.join(td, "new.xlsx")
        with open(old_path, "wb") as f: shutil.copyfileobj(old_file.file, f)
        with open(new_path, "wb") as f: shutil.copyfileobj(new_file.file, f)

        wb_old = openpyxl.load_workbook(old_path, data_only=True, read_only=True)
        ws_old = wb_old["Promoções"] if "Promoções" in wb_old.sheetnames else wb_old.active

        def find_hdr(rows):
            for idx, row in enumerate(rows[:12], 1):
                vals = {str(v or "").strip().lower(): i + 1 for i, v in enumerate(row)}
                if any("mero do an" in k for k in vals) or "sku" in vals:
                    return idx, vals
            return 2, {}

        old_rows = list(ws_old.iter_rows(values_only=True))
        wb_old.close()
        r_old, h_old = find_hdr(old_rows)
        c_mlb_o = next((v for k, v in h_old.items() if "mero do an" in k), 2)
        c_sku_o = next((v for k, v in h_old.items() if k == "sku" or "(sku)" in k), 3)
        c_pct_o = next((v for k, v in h_old.items() if "porcentagem" in k), 7)
        c_fin_o = next((v for k, v in h_old.items() if "preço final" in k), 8)
        c_st_o = next((v for k, v in h_old.items() if "status da promo" in k), 14)

        active_set = {"ativo", "aplicado"}
        by_mlb, by_sku = {}, {}
        for row in old_rows[r_old:]:
            if not row: continue
            st = str(row[c_st_o - 1] if c_st_o - 1 < len(row) else "" or "").strip().lower()
            if st not in active_set: continue
            mlb = str(row[c_mlb_o - 1] if c_mlb_o - 1 < len(row) else "" or "").strip().upper()
            sku = str(row[c_sku_o - 1] if c_sku_o - 1 < len(row) else "" or "").strip().upper()
            pct = row[c_pct_o - 1] if c_pct_o - 1 < len(row) else None
            fin = row[c_fin_o - 1] if c_fin_o - 1 < len(row) else None
            if mlb: by_mlb[mlb] = (pct, fin)
            if sku: by_sku[sku] = (pct, fin)

        wb_new = openpyxl.load_workbook(new_path)
        ws_new = wb_new["Promoções"] if "Promoções" in wb_new.sheetnames else wb_new.active
        new_rows = [[ws_new.cell(r, c).value for c in range(1, ws_new.max_column + 1)] for r in range(1, min(13, ws_new.max_row + 1))]
        r_new, h_new = find_hdr(new_rows)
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
                if pct not in (None, ""):
                    set_merged_safe(ws_new, r, c_pct_n, pct)
                    try:
                        orig = Decimal(str(ws_new.cell(r, c_orig_n).value).replace(",", "."))
                        pdec = Decimal(str(pct).replace(",", "."))
                        set_merged_safe(ws_new, r, c_fin_n, float((orig * (Decimal("100") - pdec) / Decimal("100")).quantize(Decimal("0.01"))))
                    except Exception:
                        if fin is not None: set_merged_safe(ws_new, r, c_fin_n, fin)
                set_merged_safe(ws_new, r, c_act_n, "Participar")
            else:
                set_merged_safe(ws_new, r, c_act_n, "Não participar")

        out_buf = io.BytesIO()
        wb_new.save(out_buf)
        out_buf.seek(0)
        return StreamingResponse(
            out_buf,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": 'attachment; filename="promocao_atualizada.xlsx"'},
        )
