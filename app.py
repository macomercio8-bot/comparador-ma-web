import io
import os
import re
import html
import json
import hmac
import hashlib
import tempfile
import secrets
import time
from urllib.parse import urlencode
from datetime import datetime
from decimal import Decimal, InvalidOperation
from typing import Dict, List, Optional, Tuple
from dataclasses import dataclass, field

import openpyxl
import requests
import xlrd
import xlwt
from fastapi import FastAPI, File, Form, Header, HTTPException, Request, UploadFile
from fastapi.responses import HTMLResponse, JSONResponse, RedirectResponse, StreamingResponse
from openpyxl.cell.cell import MergedCell
from pydantic import BaseModel

app = FastAPI(title="Comparador MA Comércio - Web")

APP_USER = os.getenv("APP_USER", "admin").strip()
APP_PASSWORD = os.getenv("APP_PASSWORD", "").strip()
TINY_TOKEN = os.getenv("TINY_API_TOKEN", "").strip()
SESSION_SECRET = os.getenv(
    "SESSION_SECRET",
    APP_PASSWORD or "ma-comercio-secret-key",
).strip()

DATA_DIR = os.getenv("DATA_DIR", ".")
EXTRAS_FILE = os.path.join(DATA_DIR, "itens_extras_erp.json")
IGNORED_FILE = os.path.join(DATA_DIR, "itens_ignorados_erp.json")
SHARED_FILE = os.path.join(DATA_DIR, "itens_espelhados_erp.json")
KITS_FILE = os.path.join(DATA_DIR, "kits_composicao_erp.json")


def _make_token(user: str) -> str:
    msg = f"{user}:{APP_PASSWORD}".encode("utf-8")
    return hmac.new(
        SESSION_SECRET.encode("utf-8"),
        msg,
        hashlib.sha256,
    ).hexdigest()


def _verify_credentials(user: str, password: str) -> bool:
    if not APP_PASSWORD:
        return True

    u_ok = hmac.compare_digest(
        (user or "").strip().lower(),
        APP_USER.lower(),
    )
    p_ok = hmac.compare_digest(
        (password or "").strip(),
        APP_PASSWORD,
    )
    return u_ok and p_ok


def check_auth(
    request: Request,
    x_app_password: Optional[str] = None,
    x_app_user: Optional[str] = None,
):
    if not APP_PASSWORD:
        return

    cookie_token = request.cookies.get("ma_session", "")
    expected_token = _make_token(APP_USER)

    if cookie_token and hmac.compare_digest(cookie_token, expected_token):
        return

    if x_app_password and hmac.compare_digest(
        x_app_password.strip(),
        APP_PASSWORD,
    ):
        return

    raise HTTPException(
        status_code=401,
        detail="Não autenticado. Faça login novamente.",
    )


# Persistência JSON das regras do ERP

_ARQUIVOS_REGRAS = {
    "itens_extras_erp.json",
    "itens_ignorados_erp.json",
    "itens_espelhados_erp.json",
    "kits_composicao_erp.json",
}


def _gh_pronto() -> bool:
    try:
        import tiny_sync

        return bool(tiny_sync._gh_ativo())
    except Exception:  # noqa: BLE001
        return False


def _load_json_local(path: str, default=None):
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:  # noqa: BLE001
        return default


def _load_json(path: str, default):
    nome = os.path.basename(path)

    if nome in _ARQUIVOS_REGRAS and _gh_pronto():
        try:
            import tiny_sync

            dados, _ = tiny_sync._gh_ler(nome)
            if dados is not None:
                try:
                    with open(path, "w", encoding="utf-8") as f:
                        json.dump(dados, f, ensure_ascii=False, indent=2)
                except OSError:
                    pass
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

def _save_json(path: str, data):
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

    nome = os.path.basename(path)

    if nome in _ARQUIVOS_REGRAS and _gh_pronto():
        try:
            import tiny_sync

            _, sha = tiny_sync._gh_ler(nome)
            tiny_sync._gh_gravar(nome, data, sha, f"regras: atualizar {nome}")
        except Exception as exc:  # noqa: BLE001
            raise HTTPException(
                502,
                f"Não foi possível gravar {nome} no GitHub: {exc}",
            )


def load_rules():
    extras_raw = _load_json(EXTRAS_FILE, {})
    ignored_raw = _load_json(IGNORED_FILE, {})
    shared_raw = _load_json(SHARED_FILE, [])
    kits_raw = _load_json(KITS_FILE, {})

    extras = {}
    for k, v in extras_raw.items():
        try:
            extras[k] = (v[0], Decimal(str(v[1])))
        except Exception:
            pass

    ignored = {}
    for k, v in ignored_raw.items():
        ignored[k] = (v[0], v[1]) if isinstance(v, list) else (str(v), "")

    shared = shared_raw if isinstance(shared_raw, list) else []
    kits = (
        {
            str(k).strip().upper(): v
            for k, v in kits_raw.items()
            if isinstance(v, list)
        }
        if isinstance(kits_raw, dict)
        else {}
    )

    return extras, ignored, shared, kits


# Lógica Core do Comparador

@dataclass
class Stock:
    sku: str
    key: Optional[str]
    name: str
    qty: Optional[Decimal]
    line: int
    issue: Optional[str] = None
    cost: Optional[Decimal] = None


@dataclass
class DiffRow:
    status: str
    key: str
    name: str
    phys_skus: str
    online_sku: str
    phys_qty: Decimal
    online_qty: Decimal
    diff: Decimal


@dataclass
class Result:
    diffs: List[DiffRow] = field(default_factory=list)
    issues: List[Tuple[str, Stock]] = field(default_factory=list)
    duplicate_skus: List[str] = field(default_factory=list)
    phys_count: int = 0
    phys_grouped_count: int = 0
    online_count: int = 0
    kit_count: int = 0
    unchanged_count: int = 0


class Core:
    @classmethod
    def key(cls, raw_sku: str) -> str:
        s = str(raw_sku or "").strip().upper()
        s = re.sub(r"\s*-\s*\d+$", "", s).strip()
        s = re.sub(r"\s+", "", s)

        if not s or not re.match(r"^[A-Z]{1,4}\d+$", s):
            raise ValueError(f"SKU inválido: '{raw_sku}'")

        return s

    @classmethod
    def is_kit(cls, raw_sku: str) -> bool:
        s = str(raw_sku or "").strip().upper()
        return bool(re.search(r"-\s*\d+$", s)) or (s.count("-") >= 2)

    @classmethod
    def number(cls, raw_val: str) -> Decimal:
        s = str(raw_val or "").strip()

        if not s:
            raise ValueError("Número vazio")

        if "." in s and "," in s:
            s = s.replace(".", "").replace(",", ".")
        elif "," in s:
            s = s.replace(",", ".")

        try:
            return Decimal(s)
        except InvalidOperation:
            raise ValueError(f"Quantidade inválida: '{raw_val}'")

    @classmethod
    def fmt_qty(cls, val: Decimal) -> str:
        return (
            str(int(val))
            if val == val.to_integral_value()
            else f"{val:.2f}".replace(".", ",")
        )

    @classmethod
    def read_physical(cls, path: str) -> List[Stock]:
        items: List[Stock] = []
        col_prod, col_desc, col_qty, col_cost = 1, 4, 7, 10

        with open(path, "r", encoding="latin-1", errors="replace") as f:
            for line_num, line in enumerate(f, 1):
                clean_line = re.sub(
                    r'(\d)"(?=[A-Za-z0-9\s\)/-])',
                    r"\1 pol",
                    line,
                )
                tokens = re.findall(r'"([^"]*)"', clean_line)

                if len(tokens) < 8:
                    continue

                if "Produto" in tokens and "Quant" in tokens:
                    col_prod = tokens.index("Produto")
                    col_desc = (
                        tokens.index("Descrição")
                        if "Descrição" in tokens
                        else 4
                    )
                    col_qty = tokens.index("Quant")
                    col_cost = 10
                    continue

                sku_raw = (
                    tokens[col_prod].strip()
                    if col_prod < len(tokens)
                    else ""
                )

                if not sku_raw or not re.match(
                    r"^[A-Za-z]{1,4}\s*\d+",
                    sku_raw,
                ):
                    continue

                desc = (
                    tokens[col_desc].strip()
                    if col_desc < len(tokens)
                    else ""
                )
                qty_raw = (
                    tokens[col_qty].strip()
                    if col_qty < len(tokens)
                    else ""
                )
                cost_raw = (
                    tokens[col_cost].strip()
                    if 0 <= col_cost < len(tokens)
                    else ""
                )

                cost_val = None
                if cost_raw:
                    try:
                        cost_val = cls.number(cost_raw)
                    except ValueError:
                        pass

                try:
                    k = cls.key(sku_raw)
                    q = Decimal("0") if qty_raw == "" else cls.number(qty_raw)
                    items.append(
                        Stock(
                            sku=sku_raw,
                            key=k,
                            name=desc,
                            qty=q,
                            line=line_num,
                            cost=cost_val,
                        )
                    )
                except ValueError as e:
                    items.append(
                        Stock(
                            sku=sku_raw,
                            key=None,
                            name=desc,
                            qty=None,
                            line=line_num,
                            issue=str(e),
                            cost=cost_val,
                        )
                    )

        return items

    @classmethod
    def _read_excel_rows(cls, path: str) -> List[list]:
        ext = os.path.splitext(path)[1].lower()

        if ext == ".xls":
            try:
                wb = xlrd.open_workbook(path)
                sh = wb.sheet_by_index(0)
                return [
                    [sh.cell_value(r, c) for c in range(sh.ncols)]
                    for r in range(sh.nrows)
                ]
            except Exception:
                try:
                    wb = xlrd.open_workbook(
                        path,
                        ignore_workbook_corruption=True,
                    )
                    sh = wb.sheet_by_index(0)
                    return [
                        [sh.cell_value(r, c) for c in range(sh.ncols)]
                        for r in range(sh.nrows)
                    ]
                except Exception:
                    with open(path, "rb") as fb:
                        raw_bytes = fb.read()

                    txt = raw_bytes.decode("utf-8", errors="ignore")
                    if "<tr" not in txt.lower():
                        txt = raw_bytes.decode("latin-1", errors="ignore")

                    rows_out = []
                    for tr_m in re.findall(
                        r"<tr[^>]*>(.*?)</tr>",
                        txt,
                        flags=re.I | re.S,
                    ):
                        cells = re.findall(
                            r"<t[dh][^>]*>(.*?)</t[dh]>",
                            tr_m,
                            flags=re.I | re.S,
                        )
                        if cells:
                            clean_row = [
                                html.unescape(
                                    re.sub(r"<[^>]+>", "", c)
                                ).strip()
                                for c in cells
                            ]
                            rows_out.append(clean_row)

                    if rows_out:
                        return rows_out
                    raise

        wb = openpyxl.load_workbook(path, data_only=True)
        return [
            list(row)
            for row in wb.active.iter_rows(values_only=True)
        ]

    @classmethod
    def _save_sheet_bytes(
        cls,
        ext: str,
        rows: List[list],
        sheet_name: str = "Dados",
    ) -> bytes:
        buf = io.BytesIO()

        if ext == ".xls":
            wb = xlwt.Workbook()
            ws = wb.add_sheet(sheet_name)

            for r_i, row in enumerate(rows):
                for c_i, val in enumerate(row):
                    ws.write(
                        r_i,
                        c_i,
                        "" if val is None else (
                            float(val) if isinstance(val, Decimal) else val
                        ),
                    )

            wb.save(buf)
        else:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = sheet_name

            for row in rows:
                ws.append(
                    [
                        float(v) if isinstance(v, Decimal) else v
                        for v in row
                    ]
                )

            wb.save(buf)

        buf.seek(0)
        return buf.read()

    @classmethod
    def read_online(cls, path: str) -> List[Stock]:
        raw_rows = cls._read_excel_rows(path)

        if not raw_rows:
            return []

        header = [
            str(x or "").strip().lower()
            for x in raw_rows[0]
        ]
        c_sku, c_name, c_qty = -1, -1, -1

        for i, h in enumerate(header):
            if "(sku)" in h or h == "sku":
                c_sku = i
            elif "descri" in h or "produto" in h:
                c_name = i
            elif "saldo" in h or "estoque" in h or "quant" in h:
                c_qty = i

        if c_sku < 0 or c_qty < 0:
            raise ValueError("Colunas de SKU ou Estoque não encontradas.")

        items: List[Stock] = []

        for r_idx in range(1, len(raw_rows)):
            row = raw_rows[r_idx]

            if not row or all(str(x or "").strip() == "" for x in row):
                continue

            sku_val = (
                str(row[c_sku]).strip()
                if c_sku < len(row) and row[c_sku] is not None
                else ""
            )

            if not sku_val:
                continue

            name_val = (
                str(row[c_name]).strip()
                if 0 <= c_name < len(row) and row[c_name] is not None
                else ""
            )
            qty_raw = row[c_qty] if c_qty < len(row) else None

            if cls.is_kit(sku_val):
                items.append(
                    Stock(
                        sku=sku_val,
                        key=None,
                        name=name_val,
                        qty=None,
                        line=r_idx + 1,
                        issue="KIT",
                    )
                )
                continue

            try:
                q = (
                    Decimal("0")
                    if qty_raw in (None, "")
                    else (
                        Decimal(str(qty_raw))
                        if isinstance(qty_raw, (int, float))
                        else cls.number(str(qty_raw))
                    )
                )
                items.append(
                    Stock(
                        sku=sku_val,
                        key=cls.key(sku_val),
                        name=name_val,
                        qty=q,
                        line=r_idx + 1,
                    )
                )
            except ValueError as e:
                items.append(
                    Stock(
                        sku=sku_val,
                        key=None,
                        name=name_val,
                        qty=None,
                        line=r_idx + 1,
                        issue=str(e),
                    )
                )

        return items

    @classmethod
    def compare_multi(
        cls,
        physical_path: str,
        online_paths: List[str],
    ) -> Result:
        res = Result()
        phys_items = cls.read_physical(physical_path)
        res.phys_count = len(phys_items)

        phys_grouped: Dict[str, Tuple[Decimal, List[str], str]] = {}

        for it in phys_items:
            if it.issue or not it.key or it.qty is None:
                res.issues.append(("Estoque físico", it))
                continue

            if it.key not in phys_grouped:
                phys_grouped[it.key] = (it.qty, [it.sku], it.name)
            else:
                qo, so, no = phys_grouped[it.key]
                if it.sku not in so:
                    so.append(it.sku)
                phys_grouped[it.key] = (qo + it.qty, so, no or it.name)

        res.phys_grouped_count = len(phys_grouped)
        seen_on: Dict[str, int] = {}

        for o_path in online_paths:
            if not o_path or not os.path.exists(o_path):
                continue

            on_items = cls.read_online(o_path)
            res.online_count += len(on_items)

            for it in on_items:
                if it.issue == "KIT":
                    res.kit_count += 1
                    continue

                if it.issue or not it.key or it.qty is None:
                    res.issues.append(("Estoque online", it))
                    continue

                sup = it.sku.strip().upper()
                seen_on[sup] = seen_on.get(sup, 0) + 1

                if seen_on[sup] == 2:
                    res.duplicate_skus.append(sup)

                if it.key not in phys_grouped:
                    continue

                pq, ps, pn = phys_grouped[it.key]
                diff = pq - it.qty

                if diff == 0:
                    res.unchanged_count += 1
                    continue

                st = (
                    "Zerar online"
                    if (pq == 0 and it.qty > 0)
                    else (
                        "Disponibilizar online"
                        if (pq > 0 and it.qty == 0)
                        else "Ajustar quantidade"
                    )
                )

                res.diffs.append(
                    DiffRow(
                        st,
                        it.key,
                        it.name or pn,
                        ", ".join(ps),
                        it.sku,
                        pq,
                        it.qty,
                        diff,
                    )
                )

        return res

    @classmethod
    def report_html(
        cls,
        res: Result,
        phys_name: str,
        online_name: str,
    ) -> str:
        order_map = {
            "Zerar online": 0,
            "Disponibilizar online": 1,
            "Ajustar quantidade": 2,
        }
        sorted_diffs = sorted(
            res.diffs,
            key=lambda d: (order_map.get(d.status, 9), d.key),
        )
        zerar = sum(1 for d in sorted_diffs if d.status == "Zerar online")
        disp = sum(
            1
            for d in sorted_diffs
            if d.status == "Disponibilizar online"
        )
        ajust = sum(
            1
            for d in sorted_diffs
            if d.status == "Ajustar quantidade"
        )

        rows_html = []
        for d in sorted_diffs:
            cls_row = (
                "zerar"
                if d.status == "Zerar online"
                else ("disp" if d.status == "Disponibilizar online" else "ajust")
            )
            diff_str = (
                f"+{cls.fmt_qty(d.diff)}"
                if d.diff > 0
                else cls.fmt_qty(d.diff)
            )
            rows_html.append(
                f"<tr class='{cls_row}' data-st='{html.escape(d.status)}'>"
                f"<td><span class='badge {cls_row}'>{html.escape(d.status)}</span></td>"
                f"<td><b>{html.escape(d.key)}</b></td>"
                f"<td>{html.escape(d.name)}</td>"
                f"<td class='num'>{cls.fmt_qty(d.phys_qty)}</td>"
                f"<td class='num'>{cls.fmt_qty(d.online_qty)}</td>"
                f"<td class='num'><b>{diff_str}</b></td>"
                f"</tr>"
            )

        iss_html = [
            f"<tr><td>{html.escape(orig)}</td><td>{it.line}</td>"
            f"<td><b>{html.escape(it.sku)}</b></td>"
            f"<td>{html.escape(it.name)}</td>"
            f"<td>{html.escape(it.issue or '')}</td></tr>"
            for orig, it in res.issues
        ]

        return f"""<!DOCTYPE html><html lang='pt-BR'><head><meta charset='utf-8'>
<title>Relatório de Diferenças - MA Comércio</title>
<style>
body{{font-family:'Segoe UI',Arial,sans-serif;background:#f4f6f9;color:#1f2937;margin:24px}}
h2{{margin-bottom:4px;color:#17325c}}
.sub{{color:#4b5563;font-size:13px;margin-top:0}}
.cards{{display:grid;grid-template-columns:repeat(4,1fr);gap:12px;margin:16px 0}}
.card{{padding:14px 16px;border-radius:8px;background:#fff;box-shadow:0 1px 3px rgba(0,0,0,.08);border-left:5px solid #1e3a5f}}
.card b{{font-size:22px;display:block;margin-bottom:2px}}
.c-red{{background:#fef2f2;border-left-color:#dc2626;color:#991b1b}}
.c-green{{background:#f0fdf4;border-left-color:#16a34a;color:#166534}}
.c-yel{{background:#fffbeb;border-left-color:#d97706;color:#92400e}}
.toolbar{{display:flex;gap:10px;align-items:center;margin:16px 0 10px 0;flex-wrap:wrap}}
input,select,button{{padding:8px 12px;border:1px solid #cbd5e1;border-radius:6px;font-size:13px}}
button{{background:#17325c;color:#fff;border:none;cursor:pointer;font-weight:600}}
table{{width:100%;border-collapse:collapse;background:#fff;box-shadow:0 1px 3px rgba(0,0,0,.06);font-size:13px}}
th{{background:#17325c;color:#fff;text-align:left;padding:10px 12px;position:sticky;top:0}}
th.num,td.num{{text-align:right}}
td{{padding:8px 12px;border-bottom:1px solid #e5e7eb}}
tr.zerar{{background:#fef2f2}}
tr.disp{{background:#f0fdf4}}
tr.ajust{{background:#fffbeb}}
.badge{{padding:3px 8px;border-radius:12px;font-size:11px;font-weight:700}}
.badge.zerar{{background:#fee2e2;color:#991b1b}}
.badge.disp{{background:#dcfce7;color:#166534}}
.badge.ajust{{background:#fef3c7;color:#92400e}}
@media print{{.toolbar{{display:none}}body{{margin:0;background:#fff}}}}
</style></head><body>
<h2>Relatório de Diferenças de Estoque</h2>
<p class='sub'>Gerado em {datetime.now().strftime('%d/%m/%Y %H:%M')} · Físico: <b>{html.escape(phys_name)}</b> · Online: <b>{html.escape(online_name)}</b></p>
<div class='cards'>
<div class='card'><b>{len(sorted_diffs)}</b>Total de Diferenças</div>
<div class='card c-red'><b>{zerar}</b>Zerar online</div>
<div class='card c-green'><b>{disp}</b>Disponibilizar online</div>
<div class='card c-yel'><b>{ajust}</b>Ajustar quantidade</div>
</div>
<p class='sub'>{res.phys_count} registros físicos · {res.phys_grouped_count} produtos agrupados · {res.online_count} linhas online · {res.kit_count} kits ignorados · {res.unchanged_count} sem diferença.</p>
<div class='toolbar'>
<input id='q' placeholder='Buscar por código ou nome do produto...' onkeyup='flt()' style='width:340px'>
<select id='st' onchange='flt()'>
<option value=''>Todas as situações ({len(sorted_diffs)})</option>
<option value='Zerar online'>Zerar online ({zerar})</option>
<option value='Disponibilizar online'>Disponibilizar online ({disp})</option>
<option value='Ajustar quantidade'>Ajustar quantidade ({ajust})</option>
</select>
<button onclick='window.print()'>Imprimir / Salvar PDF</button>
</div>
<table id='tb'><thead><tr><th style='width:165px'>Situação</th><th style='width:110px'>Código</th><th>Produto</th><th class='num' style='width:90px'>Físico</th><th class='num' style='width:90px'>Online</th><th class='num' style='width:100px'>Diferença</th></tr></thead>
<tbody>{''.join(rows_html)}</tbody></table>
<h3 style='margin-top:28px;color:#374151'>Ocorrências e itens ignorados ({len(res.issues)})</h3>
<table><thead><tr><th>Origem</th><th>Linha</th><th>SKU</th><th>Produto</th><th>Motivo</th></tr></thead>
<tbody>{''.join(iss_html)}</tbody></table>
<script>
function flt(){{
 let q=document.getElementById('q').value.toLowerCase(), s=document.getElementById('st').value;
 document.querySelectorAll('#tb tbody tr').forEach(r=>{{
  let okT=r.innerText.toLowerCase().includes(q), okS=!s||r.dataset.st===s;
  r.style.display=(okT&&okS)?'':'none';
 }});
}}
</script></body></html>"""

    @classmethod
    def load_catalog_meta(cls, paths):
        meta = {}

        for fp in (paths or []):
            if not fp or not os.path.exists(fp):
                continue

            rows = cls._read_excel_rows(fp)
            if not rows:
                continue

            h = [str(x or "").strip().lower() for x in rows[0]]
            c_id = next((i for i, x in enumerate(h) if x == "id"), -1)
            c_sku = next(
                (i for i, x in enumerate(h) if "(sku)" in x or x == "sku"),
                -1,
            )
            c_gtin = next(
                (i for i, x in enumerate(h) if "gtin" in x or "ean" in x),
                -1,
            )
            c_desc = next(
                (i for i, x in enumerate(h) if "descri" in x or "produto" in x),
                -1,
            )
            c_loc = next(
                (i for i, x in enumerate(h) if "localiza" in x),
                -1,
            )

            for r in rows[1:]:
                if c_sku < 0 or c_sku >= len(r) or not r[c_sku]:
                    continue

                sku = str(r[c_sku]).strip().upper()

                try:
                    k = cls.key(sku)
                except ValueError:
                    k = sku

                cur = meta.get(
                    k,
                    {"id": "", "gtin": "", "desc": "", "loc": ""},
                )

                if c_id >= 0 and c_id < len(r) and r[c_id] not in (None, ""):
                    cur["id"] = str(r[c_id]).strip()

                if (
                    c_gtin >= 0
                    and c_gtin < len(r)
                    and r[c_gtin] not in (None, "")
                ):
                    cur["gtin"] = str(r[c_gtin]).strip()

                if (
                    c_desc >= 0
                    and c_desc < len(r)
                    and r[c_desc] not in (None, "")
                ):
                    cur["desc"] = cur["desc"] or str(r[c_desc]).strip()

                if (
                    c_loc >= 0
                    and c_loc < len(r)
                    and r[c_loc] not in (None, "")
                ):
                    cur["loc"] = str(r[c_loc]).strip()

                meta[k] = cur
                meta[sku] = cur

        return meta

    @classmethod
    def export_updated_online_bytes(
        cls,
        physical_path: str,
        online_paths: List[str],
        ext: str,
        min_extras=None,
        ignored_keys=None,
        shared_groups=None,
    ) -> Tuple[bytes, int]:
        phys_map: Dict[str, Decimal] = {}

        for it in cls.read_physical(physical_path):
            if it.key and it.qty is not None:
                phys_map[it.key] = phys_map.get(
                    it.key,
                    Decimal("0"),
                ) + it.qty

        if min_extras:
            for k, q in min_extras.items():
                if phys_map.get(k, Decimal("0")) < q:
                    phys_map[k] = q

        if shared_groups:
            for grp in shared_groups:
                vk = [g.strip().upper() for g in grp if g.strip()]

                if len(vk) >= 2:
                    mq = max(
                        phys_map.get(k, Decimal("0"))
                        for k in vk
                    )
                    for k in vk:
                        if k in phys_map:
                            phys_map[k] = mq

        meta = cls.load_catalog_meta(list(online_paths))
        header_row = [
            "ID*",
            "Produto",
            "Código (SKU)*",
            "GTIN/EAN",
            "Localização",
            "Saldo em estoque",
        ]
        out_rows = []

        for o_path in online_paths:
            if not o_path or not os.path.exists(o_path):
                continue

            raw_rows = cls._read_excel_rows(o_path)
            if not raw_rows:
                continue

            c_sku = -1
            for i, h in enumerate(raw_rows[0]):
                v = str(h or "").strip().lower()
                if "(sku)" in v or v == "sku":
                    c_sku = i

            for r_idx in range(1, len(raw_rows)):
                row = list(raw_rows[r_idx])

                if not row or c_sku < 0 or c_sku >= len(row):
                    continue

                sku_val = str(row[c_sku] or "").strip()

                if not sku_val or cls.is_kit(sku_val):
                    continue

                try:
                    k = cls.key(sku_val)
                except ValueError:
                    continue

                if ignored_keys and (
                    sku_val.upper() in ignored_keys or k in ignored_keys
                ):
                    continue

                if k not in phys_map:
                    continue

                q_out = (
                    int(phys_map[k])
                    if phys_map[k] == phys_map[k].to_integral_value()
                    else float(phys_map[k])
                )
                m = meta.get(k) or meta.get(sku_val.upper()) or {}
                prod_name = (
                    m.get("desc")
                    or (str(row[1]).strip() if len(row) > 1 and row[1] else sku_val)
                )
                loc_val = (
                    m.get("loc")
                    or (str(row[4]).strip() if len(row) > 4 and row[4] else "")
                )
                out_rows.append(
                    [
                        m.get("id", ""),
                        prod_name,
                        sku_val,
                        m.get("gtin", ""),
                        loc_val,
                        q_out,
                    ]
                )

        data = cls._save_sheet_bytes(
            ext,
            [header_row] + out_rows,
            "Inventário de Estoque",
        )
        return data, len(out_rows)

    @classmethod
    def export_updated_cost_bytes(
        cls,
        physical_path: str,
        online_paths: List[str],
        ext: str,
        ignored_keys=None,
        kits_map=None,
    ) -> Tuple[bytes, int]:
        phys_costs = {
            it.key: it.cost
            for it in cls.read_physical(physical_path)
            if it.key and it.cost is not None
        }
        kits_map = kits_map or {}
        header_row, data_rows, updated_count = None, [], 0

        for o_path in online_paths:
            if not o_path or not os.path.exists(o_path):
                continue

            raw_rows = cls._read_excel_rows(o_path)
            if not raw_rows:
                continue

            c_sku, c_cost = -1, -1

            for i, h in enumerate(raw_rows[0]):
                v = str(h or "").strip().lower()
                if "(sku)" in v or v == "sku":
                    c_sku = i
                elif "custo" in v:
                    c_cost = i

            if header_row is None:
                header_row = list(raw_rows[0])

            for r_idx in range(1, len(raw_rows)):
                row = list(raw_rows[r_idx])

                if (
                    not row
                    or c_sku < 0
                    or c_sku >= len(row)
                    or not row[c_sku]
                ):
                    continue

                sku_val = str(row[c_sku]).strip()
                sup = sku_val.upper()

                if ignored_keys and sup in ignored_keys:
                    continue

                if c_cost >= 0 and c_cost < len(row):
                    if sup in kits_map and kits_map[sup]:
                        tot, ok = Decimal("0"), False

                        for comp in kits_map[sup]:
                            try:
                                ck = cls.key(str(comp.get("sku", "")))
                                if ck in phys_costs:
                                    tot += phys_costs[ck] * Decimal(
                                        str(comp.get("qty", "1"))
                                    )
                                    ok = True
                            except ValueError:
                                pass

                        if ok:
                            row[c_cost] = round(float(tot), 4)
                            updated_count += 1

                    elif not cls.is_kit(sku_val):
                        try:
                            k = cls.key(sku_val)
                            if k in phys_costs:
                                row[c_cost] = round(
                                    float(phys_costs[k]),
                                    4,
                                )
                                updated_count += 1
                        except ValueError:
                            pass

                data_rows.append(row)

        if header_row is None:
            return b"", 0

        data = cls._save_sheet_bytes(
            ext,
            [header_row] + data_rows,
            "Produtos",
        )
        return data, updated_count


# Autenticação

class LoginBody(BaseModel):
    usuario: str
    senha: str


@app.post("/api/login")
def login(body: LoginBody):
    if not _verify_credentials(body.usuario, body.senha):
        raise HTTPException(
            status_code=401,
            detail="Usuário ou senha incorretos.",
        )

    resp = JSONResponse({"ok": True, "user": APP_USER})
    resp.set_cookie(
        key="ma_session",
        value=_make_token(APP_USER),
        httponly=True,
        samesite="lax",
        max_age=60 * 60 * 24 * 7,
    )
    return resp


@app.post("/api/logout")
def logout():
    resp = JSONResponse({"ok": True})
    resp.delete_cookie("ma_session")
    return resp


@app.get("/api/me")
def me(request: Request):
    if not APP_PASSWORD:
        return {"authenticated": True, "user": APP_USER}

    cookie_token = request.cookies.get("ma_session", "")
    ok = bool(
        cookie_token
        and hmac.compare_digest(cookie_token, _make_token(APP_USER))
    )
    return {
        "authenticated": ok,
        "user": APP_USER if ok else None,
    }


@app.get("/health")
def health():
    return {"status": "ok"}


# APIs de Regras (Mínimo, Ignorados, Espelhados, Kits)

@app.get("/api/rules")
def get_rules(
    request: Request,
    x_app_password: Optional[str] = Header(default=None),
):
    check_auth(request, x_app_password)
    return {
        "extras": _load_json(EXTRAS_FILE, {}),
        "ignored": _load_json(IGNORED_FILE, {}),
        "shared": _load_json(SHARED_FILE, []),
        "kits": _load_json(KITS_FILE, {}),
    }

@app.post("/api/rules/salvar")
def salvar_regras_github(
    request: Request,
    x_app_password: Optional[str] = Header(default=None),
):
    check_auth(request, x_app_password)

    if not _gh_pronto():
        return JSONResponse(
            {
                "ok": False,
                "erro": "GitHub não configurado no Render (GITHUB_TOKEN / GITHUB_REPO).",
            },
            status_code=400,
        )

    arquivos = {
        "itens_extras_erp.json": EXTRAS_FILE,
        "itens_ignorados_erp.json": IGNORED_FILE,
        "itens_espelhados_erp.json": SHARED_FILE,
        "kits_composicao_erp.json": KITS_FILE,
    }
    salvos = []

    try:
        import tiny_sync

        for nome, caminho in arquivos.items():
            dados = _load_json_local(caminho, {})
            _, sha = tiny_sync._gh_ler(nome)
            tiny_sync._gh_gravar(nome, dados, sha, f"regras: atualizar {nome}")
            salvos.append(nome)
    except Exception as exc:  # noqa: BLE001
        return JSONResponse(
            {"ok": False, "erro": str(exc), "salvos": salvos},
            status_code=502,
        )

    return {"ok": True, "salvos": salvos}
    
@app.post("/api/rules/extras")
def add_extra(request: Request, payload: dict):
    check_auth(request)
    raw_sku = str(payload.get("sku", "")).strip().upper()
    qty = str(Core.number(str(payload.get("qty", "0"))))
    k = Core.key(raw_sku)
    d = _load_json(EXTRAS_FILE, {})
    d[k] = [raw_sku, qty]
    _save_json(EXTRAS_FILE, d)
    return {"ok": True, "extras": d}


@app.delete("/api/rules/extras/{key}")
def del_extra(request: Request, key: str):
    check_auth(request)
    d = _load_json(EXTRAS_FILE, {})
    d.pop(key, None)
    _save_json(EXTRAS_FILE, d)
    return {"ok": True, "extras": d}


@app.post("/api/rules/ignored")
def add_ignored(request: Request, payload: dict):
    check_auth(request)
    raw_sku = str(payload.get("sku", "")).strip().upper()
    obs = str(payload.get("obs", "")).strip()

    try:
        k = Core.key(raw_sku)
    except ValueError:
        k = raw_sku

    d = _load_json(IGNORED_FILE, {})
    d[k] = [raw_sku, obs]
    _save_json(IGNORED_FILE, d)
    return {"ok": True, "ignored": d}


@app.delete("/api/rules/ignored/{key}")
def del_ignored(request: Request, key: str):
    check_auth(request)
    d = _load_json(IGNORED_FILE, {})
    d.pop(key, None)
    _save_json(IGNORED_FILE, d)
    return {"ok": True, "ignored": d}


@app.post("/api/rules/shared")
def add_shared(request: Request, payload: dict):
    check_auth(request)
    skus = [
        Core.key(s)
        for s in payload.get("skus", [])
        if str(s).strip()
    ]

    if len(skus) < 2:
        raise HTTPException(
            status_code=400,
            detail="Informe pelo menos 2 SKUs.",
        )

    d = _load_json(SHARED_FILE, [])
    d.append(skus)
    _save_json(SHARED_FILE, d)
    return {"ok": True, "shared": d}


@app.delete("/api/rules/shared/{idx}")
def del_shared(request: Request, idx: int):
    check_auth(request)
    d = _load_json(SHARED_FILE, [])

    if 0 <= idx < len(d):
        d.pop(idx)

    _save_json(SHARED_FILE, d)
    return {"ok": True, "shared": d}


@app.post("/api/rules/kits")
def add_kit(request: Request, payload: dict):
    check_auth(request)
    sku = str(payload.get("sku", "")).strip().upper()
    comps = payload.get("components", [])

    if not sku or not comps:
        raise HTTPException(
            status_code=400,
            detail="Informe o SKU do kit e seus componentes.",
        )

    d = _load_json(KITS_FILE, {})
    d[sku] = comps
    _save_json(KITS_FILE, d)
    return {"ok": True, "kits": d}


@app.delete("/api/rules/kits/{sku}")
def del_kit(request: Request, sku: str):
    check_auth(request)
    d = _load_json(KITS_FILE, {})
    d.pop(sku.strip().upper(), None)
    _save_json(KITS_FILE, d)
    return {"ok": True, "kits": d}


# Teste da API v3 do Tiny com token OAuth

@app.get("/api/tiny/ping")
def tiny_ping(
    request: Request,
    x_app_password: Optional[str] = Header(default=None),
):
    check_auth(request, x_app_password)

    try:
        access_token = _get_tiny_access_token()
        resp = requests.get(
            "https://api.tiny.com.br/public-api/v3/produtos",
            headers={"Authorization": f"Bearer {access_token}"},
            params={"limit": 1},
            timeout=20,
        )

        if not resp.ok:
            return {
                "ok": False,
                "error": f"A API v3 respondeu com HTTP {resp.status_code}.",
            }

        data = resp.json()
        itens = data.get("itens", []) if isinstance(data, dict) else []

        return {
            "ok": True,
            "message": (
                "Conexão com a API v3 OK. "
                f"Produtos nesta página: {len(itens)}"
            ),
        }

    except HTTPException as exc:
        return {"ok": False, "error": exc.detail}
    except requests.RequestException as exc:
        return {"ok": False, "error": str(exc)}
    except ValueError:
        return {
            "ok": False,
            "error": "A API respondeu, mas o retorno não veio em JSON.",
        }


# APIs do Comparador / ERP

async def _save_temp_upload(up: UploadFile) -> str:
    ext = os.path.splitext(up.filename or "")[1].lower() or ".tmp"
    content = await up.read()

    with tempfile.NamedTemporaryFile(
        suffix=ext,
        delete=False,
    ) as tf:
        tf.write(content)
        return tf.name


@app.post("/api/comparar/relatorio")
async def comparar_relatorio(
    request: Request,
    fisico_csv: UploadFile = File(...),
    online_excel: UploadFile = File(...),
):
    check_auth(request)
    p_path = await _save_temp_upload(fisico_csv)
    o_path = await _save_temp_upload(online_excel)

    try:
        res = Core.compare_multi(p_path, [o_path])
        html_doc = Core.report_html(
            res,
            fisico_csv.filename or "fisico.csv",
            online_excel.filename or "online.xlsx",
        )
        return HTMLResponse(content=html_doc)
    except Exception as e:
        raise HTTPException(status_code=400, detail=str(e))
    finally:
        for p in (p_path, o_path):
            if os.path.exists(p):
                os.remove(p)


@app.post("/api/comparar/exportar-estoque")
async def exportar_estoque(
    request: Request,
    fisico_csv: UploadFile = File(...),
    online_excel: UploadFile = File(...),
):
    check_auth(request)
    p_path = await _save_temp_upload(fisico_csv)
    o_path = await _save_temp_upload(online_excel)
    ext = (
        ".xls"
        if (online_excel.filename or "").lower().endswith(".xls")
        else ".xlsx"
    )

    try:
        extras, ignored, shared, _ = load_rules()
        data, cnt = Core.export_updated_online_bytes(
            p_path,
            [o_path],
            ext,
            min_extras={k: v[1] for k, v in extras.items()},
            ignored_keys=set(ignored.keys()),
            shared_groups=shared,
        )

        fname = (
            f"inventario_atualizado_"
            f"{datetime.now().strftime('%Y%m%d_%H%M')}{ext}"
        )
        mtype = (
            "application/vnd.ms-excel"
            if ext == ".xls"
            else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

        return StreamingResponse(
            io.BytesIO(data),
            media_type=mtype,
            headers={
                "Content-Disposition": f'attachment; filename="{fname}"',
                "X-Item-Count": str(cnt),
            },
        )
    except Exception as e:
        raise HTTPException(status_code=400, detail=str(e))
    finally:
        for p in (p_path, o_path):
            if os.path.exists(p):
                os.remove(p)


@app.post("/api/comparar/exportar-custo")
async def exportar_custo(
    request: Request,
    fisico_csv: UploadFile = File(...),
    custo_1: UploadFile = File(...),
    custo_2: Optional[UploadFile] = File(default=None),
    custo_3: Optional[UploadFile] = File(default=None),
):
    check_auth(request)
    p_path = await _save_temp_upload(fisico_csv)
    c_paths = []

    for cf in (custo_1, custo_2, custo_3):
        if cf and cf.filename:
            c_paths.append(await _save_temp_upload(cf))

    ext = (
        ".xls"
        if (custo_1.filename or "").lower().endswith(".xls")
        else ".xlsx"
    )

    try:
        _, ignored, _, kits = load_rules()
        data, cnt = Core.export_updated_cost_bytes(
            p_path,
            c_paths,
            ext,
            ignored_keys=set(ignored.keys()),
            kits_map=kits,
        )

        fname = (
            f"produtos_custo_"
            f"{datetime.now().strftime('%Y%m%d_%H%M')}{ext}"
        )
        mtype = (
            "application/vnd.ms-excel"
            if ext == ".xls"
            else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

        return StreamingResponse(
            io.BytesIO(data),
            media_type=mtype,
            headers={
                "Content-Disposition": f'attachment; filename="{fname}"',
                "X-Item-Count": str(cnt),
            },
        )
    except Exception as e:
        raise HTTPException(status_code=400, detail=str(e))
    finally:
        for p in [p_path] + c_paths:
            if os.path.exists(p):
                os.remove(p)


# Promoções Mercado Livre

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
            if (
                rng.min_row <= r <= rng.max_row
                and rng.min_col <= c <= rng.max_col
            ):
                ws.cell(rng.min_row, rng.min_col).value = val
                return
        return

    cell.value = val

_MESES_PT = {
    "janeiro": 1, "jan": 1, "fevereiro": 2, "fev": 2,
    "março": 3, "marco": 3, "mar": 3, "abril": 4, "abr": 4,
    "maio": 5, "mai": 5, "junho": 6, "jun": 6, "julho": 7, "jul": 7,
    "agosto": 8, "ago": 8, "setembro": 9, "set": 9,
    "outubro": 10, "out": 10, "novembro": 11, "nov": 11,
    "dezembro": 12, "dez": 12,
}

def _data_fim_vigencia(valor):
    """Extrai a data final do texto de vigencia da planilha do Mercado Livre."""
    if valor is None:
        return None
    if isinstance(valor, datetime):
        return valor.date()
    if hasattr(valor, "year") and hasattr(valor, "month") and hasattr(valor, "day"):
        try:
            return datetime(valor.year, valor.month, valor.day).date()
        except Exception:  # noqa: BLE001
            return None

    txt = str(valor).strip().lower()
    if not txt:
        return None

    # Só aceita texto que pareça período de promoção
    tem_mes = any(nome in txt for nome in _MESES_PT)
    tem_faixa = (" a " in txt) or (" até " in txt) or (" ate " in txt) or ("-" in txt)
    if not tem_mes and not tem_faixa:
        return None

    anos = [int(a) for a in re.findall(r"\b(20\d{2})\b", txt)]
    ano_padrao = max(anos) if anos else None
    hoje = datetime.now().date()

    datas = []

    for m in re.finditer(
        r"(\d{1,2})\s*(?:de\s+)?([a-zç]{3,})(?:\s*(?:de\s+)?(\d{4}))?",
        txt,
    ):
        dia = int(m.group(1))
        mes = _MESES_PT.get(m.group(2))
        if not mes:
            continue
        ano = int(m.group(3)) if m.group(3) else ano_padrao
        if not ano:
            ano = hoje.year if mes >= hoje.month else hoje.year + 1
        try:
            datas.append(datetime(ano, mes, dia).date())
        except ValueError:
            continue

    for m in re.finditer(r"(\d{1,2})/(\d{1,2})(?:/(\d{2,4}))?", txt):
        dia, mes = int(m.group(1)), int(m.group(2))
        if not 1 <= mes <= 12:
            continue
        if m.group(3):
            ano = int(m.group(3))
            if ano < 100:
                ano += 2000
        else:
            ano = ano_padrao or (hoje.year if mes >= hoje.month else hoje.year + 1)
        try:
            datas.append(datetime(ano, mes, dia).date())
        except ValueError:
            continue

    if not datas:
        return None
    return max(datas)
    
_ERRO_VIGENCIA = ""


def _salvar_vigencia(dia) -> bool:
    """Grava a data de encerramento no GitHub. Devolve True/False."""
    global _ERRO_VIGENCIA
    try:
        import tiny_sync

        if not tiny_sync._gh_ativo():
            _ERRO_VIGENCIA = "GitHub nao configurado no Render (GITHUB_TOKEN / GITHUB_REPO)."
            return False
        _, sha = tiny_sync._gh_ler("promo_vigencia.json")
        tiny_sync._gh_gravar(
            "promo_vigencia.json",
            {
                "fim": dia.isoformat(),
                "gravado_em": datetime.now().isoformat(timespec="seconds"),
            },
            sha,
            "promo: data de encerramento",
        )
        _ERRO_VIGENCIA = ""
        return True
    except Exception as exc:  # noqa: BLE001
        _ERRO_VIGENCIA = str(exc)
        return False


def _ler_vigencia():
    """Le do GitHub a ultima data gravada. Devolve (fim_iso, erro)."""
    try:
        import tiny_sync

        if not tiny_sync._gh_ativo():
            return None, "GitHub nao configurado no Render (GITHUB_TOKEN / GITHUB_REPO)."
        dados, _ = tiny_sync._gh_ler("promo_vigencia.json")
        if isinstance(dados, dict):
            return dados.get("fim") or None, ""
        return None, ""
    except Exception as exc:  # noqa: BLE001
        return None, str(exc)


@app.get("/api/promo/aviso")
def promo_aviso(request: Request, x_app_password: Optional[str] = Header(default=None)):
    check_auth(request, x_app_password)
    fim_txt, erro = _ler_vigencia()
    if erro:
        return {"tem_data": False, "erro": erro}
    if not fim_txt:
        return {"tem_data": False, "erro": _ERRO_VIGENCIA}
    try:
        fim = datetime.strptime(str(fim_txt), "%Y-%m-%d").date()
    except ValueError:
        return {"tem_data": False, "erro": "Data gravada invalida: " + str(fim_txt)}
    hoje = datetime.now().date()
    return {
        "tem_data": True,
        "fim": fim.strftime("%d/%m/%Y"),
        "dias": (fim - hoje).days,
    }


@app.post("/api/promocao/sincronizar")
async def sincronizar_promocao(
    request: Request,
    promocao_antiga: UploadFile = File(...),
    nova_promocao: UploadFile = File(...),
    x_app_password: Optional[str] = Header(default=None),
):
    check_auth(request, x_app_password)
    antiga_bytes = await promocao_antiga.read()
    nova_bytes = await nova_promocao.read()

    with tempfile.NamedTemporaryFile(
        suffix=".xlsx",
        delete=False,
    ) as tmp_old:
        tmp_old.write(antiga_bytes)
        old_path = tmp_old.name
    with tempfile.NamedTemporaryFile(
        suffix=".xlsx",
        delete=False,
    ) as tmp_new:
        tmp_new.write(nova_bytes)
        new_path = tmp_new.name

    def _chave(v) -> str:
        return str(v or "").strip().upper()

    try:
        wb_old = openpyxl.load_workbook(old_path, data_only=True)
        ws_old = (
            wb_old["Promoções"]
            if "Promoções" in wb_old.sheetnames
            else wb_old.active
        )
        r_old, h_old = _find_promo_header(ws_old)

        c_mlb_o = next((v for k, v in h_old.items() if "mero do an" in k), 2)
        c_sku_o = next((v for k, v in h_old.items() if k == "sku" or "(sku)" in k), 3)
        c_pct_o = next((v for k, v in h_old.items() if "porcentagem" in k), 7)
        c_fin_o = next((v for k, v in h_old.items() if "preço final" in k), 8)
        c_st_o = next((v for k, v in h_old.items() if "status da promo" in k), 14)

        total_ativo_antiga = 0
        por_mlb = {}
        sku_recs = {}
        for r in range(r_old + 1, ws_old.max_row + 1):
            status = str(ws_old.cell(r, c_st_o).value or "").strip().lower()
            if not status:
                continue
            rec = {
                "ativo": status == "ativo",
                "pct": ws_old.cell(r, c_pct_o).value,
                "fin": ws_old.cell(r, c_fin_o).value,
            }
            if rec["ativo"]:
                total_ativo_antiga += 1
            mlb = _chave(ws_old.cell(r, c_mlb_o).value)
            sku = _chave(ws_old.cell(r, c_sku_o).value)
            if mlb:
                por_mlb[mlb] = rec
            if sku:
                sku_recs.setdefault(sku, []).append(rec)

        por_sku = {}
        for sku, recs in sku_recs.items():
            primeiro = recs[0]
            if all(
                x["ativo"] == primeiro["ativo"]
                and x["pct"] == primeiro["pct"]
                and x["fin"] == primeiro["fin"]
                for x in recs
            ):
                por_sku[sku] = primeiro

        wb_new = openpyxl.load_workbook(new_path)
        ws_new = (
            wb_new["Promoções"]
            if "Promoções" in wb_new.sheetnames
            else wb_new.active
        )
        r_new, h_new = _find_promo_header(ws_new)

        c_mlb_n = next((v for k, v in h_new.items() if "mero do an" in k), 2)
        c_sku_n = next((v for k, v in h_new.items() if k == "sku" or "(sku)" in k), 3)
        c_pct_n = next((v for k, v in h_new.items() if "porcentagem" in k), 7)
        c_fin_n = next((v for k, v in h_new.items() if "preço final" in k), 8)
        c_act_n = next((v for k, v in h_new.items() if "fazer com este an" in k), 16)
        c_vig_n = -1
        for rr in range(1, min(12, ws_new.max_row + 1)):
            for cc in range(1, ws_new.max_column + 1):
                v = str(ws_new.cell(rr, cc).value or "").strip().lower()
                if "vig" in v or "periodo" in v or "período" in v:
                    c_vig_n = cc
                    break
            if c_vig_n > 0:
                break

        maior_fim = None
        if c_vig_n > 0:
            for r in range(r_new + 1, ws_new.max_row + 1):
                d = _data_fim_vigencia(ws_new.cell(r, c_vig_n).value)
                if d and (maior_fim is None or d > maior_fim):
                    maior_fim = d
        if maior_fim is None:
            for linha in ws_new.iter_rows(min_row=r_new + 1, values_only=True):
                for val in linha:
                    d = _data_fim_vigencia(val)
                    if d and (maior_fim is None or d > maior_fim):
                        maior_fim = d

        total_participar_nova = 0
        for r in range(r_new + 1, ws_new.max_row + 1):

            mlb = _chave(ws_new.cell(r, c_mlb_n).value)
            sku = _chave(ws_new.cell(r, c_sku_n).value)
            rec = por_mlb.get(mlb) or por_sku.get(sku)

            if rec and rec["ativo"]:
                if rec["pct"] not in (None, ""):
                    _set_merged_safe(ws_new, r, c_pct_n, rec["pct"])
                if rec["fin"] not in (None, ""):
                    _set_merged_safe(ws_new, r, c_fin_n, rec["fin"])
                _set_merged_safe(ws_new, r, c_act_n, "Participar")
                total_participar_nova += 1
            else:
                _set_merged_safe(ws_new, r, c_act_n, "Não participar")

        fim_iso = ""
        salvo = "0"
        if maior_fim:
            fim_iso = maior_fim.isoformat()
            salvo = "1" if _salvar_vigencia(maior_fim) else "0"

        out = io.BytesIO()
        wb_new.save(out)
        out.seek(0)
        nome_saida = (
            f"promocao_sincronizada_"
            f"{nova_promocao.filename or 'nova.xlsx'}"
        )

        return StreamingResponse(
            out,
            media_type=(
                "application/vnd.openxmlformats-officedocument."
                "spreadsheetml.sheet"
            ),
            headers={
                "Content-Disposition": f'attachment; filename="{nome_saida}"',
                "X-Participar-Antiga": str(total_ativo_antiga),
                "X-Participar-Nova": str(total_participar_nova),
                "X-Promo-Fim": fim_iso,
                "X-Promo-Salvo": salvo,
            },
        )
    finally:
        for p in (old_path, new_path):
            if os.path.exists(p):
                os.remove(p)

# OAuth Olist Tiny (API v3)

TINY_TOKEN_FILE = os.getenv(
    "TINY_TOKEN_FILE",
    "/tmp/tiny_oauth_tokens.json",
)
TINY_REDIRECT_URI = (
    "https://comparador-ma-web.onrender.com/api/tiny/callback"
)


def _load_tiny_tokens() -> dict:
    try:
        with open(TINY_TOKEN_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
            return data if isinstance(data, dict) else {}
    except (FileNotFoundError, json.JSONDecodeError, OSError):
        return {}


def _save_tiny_tokens(
    data: dict,
    old_refresh_token: str = "",
) -> None:
    access_token = data.get("access_token")

    if not access_token:
        raise ValueError("A resposta OAuth não trouxe access_token.")

    refresh_token = data.get("refresh_token") or old_refresh_token
    expires_in = int(data.get("expires_in", 14400))

    payload = {
        "access_token": access_token,
        "refresh_token": refresh_token,
        "expires_at": int(time.time()) + expires_in,
    }

    folder = os.path.dirname(TINY_TOKEN_FILE)
    if folder:
        os.makedirs(folder, exist_ok=True)

    fd, temp_path = tempfile.mkstemp(
        prefix="tiny-token-",
        dir=folder or ".",
    )

    try:
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            json.dump(payload, f)

        os.chmod(temp_path, 0o600)
        os.replace(temp_path, TINY_TOKEN_FILE)
    finally:
        if os.path.exists(temp_path):
            os.remove(temp_path)


def _get_tiny_access_token() -> str:
    tokens = _load_tiny_tokens()
    access_token = tokens.get("access_token", "")
    expires_at = int(tokens.get("expires_at", 0))

    if access_token and expires_at > int(time.time()) + 60:
        return access_token

    refresh_token = tokens.get("refresh_token", "")
    client_id = os.getenv("TINY_CLIENT_ID", "").strip()
    client_secret = os.getenv("TINY_CLIENT_SECRET", "").strip()

    if not client_id or not client_secret:
        raise HTTPException(
            status_code=500,
            detail=(
                "Configure TINY_CLIENT_ID e TINY_CLIENT_SECRET no Render."
            ),
        )

    if not refresh_token:
        raise HTTPException(
            status_code=401,
            detail="Autorize o Tiny novamente em /api/tiny/auth.",
        )

    token_url = (
        "https://accounts.tiny.com.br/realms/tiny/"
        "protocol/openid-connect/token"
    )

    try:
        resp = requests.post(
            token_url,
            data={
                "grant_type": "refresh_token",
                "client_id": client_id,
                "client_secret": client_secret,
                "refresh_token": refresh_token,
            },
            timeout=20,
        )
    except requests.RequestException:
        raise HTTPException(
            status_code=502,
            detail=(
                "Não foi possível conectar ao serviço de autenticação do Tiny."
            ),
        )

    if not resp.ok:
        raise HTTPException(
            status_code=401,
            detail=(
                "Não foi possível renovar o token. "
                "Autorize o Tiny novamente em /api/tiny/auth."
            ),
        )

    try:
        new_tokens = resp.json()
        _save_tiny_tokens(
            new_tokens,
            old_refresh_token=refresh_token,
        )
    except (ValueError, TypeError, json.JSONDecodeError):
        raise HTTPException(
            status_code=502,
            detail=(
                "A resposta de renovação do Tiny não trouxe tokens válidos."
            ),
        )

    return new_tokens["access_token"]


@app.get("/api/tiny/auth")
def tiny_auth_start(request: Request):
    check_auth(request)

    client_id = os.getenv("TINY_CLIENT_ID", "").strip()

    if not client_id:
        return JSONResponse(
            {
                "ok": False,
                "error": "TINY_CLIENT_ID não configurado.",
            },
            status_code=500,
        )

    state = secrets.token_urlsafe(32)

    auth_url = (
        "https://accounts.tiny.com.br/realms/tiny/"
        "protocol/openid-connect/auth?"
        + urlencode(
            {
                "client_id": client_id,
                "redirect_uri": TINY_REDIRECT_URI,
                "response_type": "code",
                "scope": "openid",
                "state": state,
            }
        )
    )

    response = RedirectResponse(url=auth_url)
    response.set_cookie(
        key="tiny_oauth_state",
        value=state,
        httponly=True,
        secure=True,
        samesite="lax",
        max_age=600,
    )
    return response


@app.get("/api/tiny/callback")
def tiny_oauth_callback(
    request: Request,
    code: str = "",
    state: str = "",
    error: str = "",
):
    check_auth(request)

    if error:
        return JSONResponse(
            {
                "ok": False,
                "error": "O Tiny não autorizou o acesso.",
            },
            status_code=400,
        )

    state_cookie = request.cookies.get("tiny_oauth_state", "")

    if (
        not state
        or not state_cookie
        or not hmac.compare_digest(state, state_cookie)
    ):
        return JSONResponse(
            {
                "ok": False,
                "error": (
                    "Validação de segurança OAuth falhou. Tente novamente."
                ),
            },
            status_code=400,
        )

    if not code:
        return JSONResponse(
            {
                "ok": False,
                "error": (
                    "O Tiny não retornou o código de autorização."
                ),
            },
            status_code=400,
        )

    client_id = os.getenv("TINY_CLIENT_ID", "").strip()
    client_secret = os.getenv("TINY_CLIENT_SECRET", "").strip()

    if not client_id or not client_secret:
        return JSONResponse(
            {
                "ok": False,
                "error": (
                    "TINY_CLIENT_ID ou TINY_CLIENT_SECRET "
                    "não configurado."
                ),
            },
            status_code=500,
        )

    token_url = (
        "https://accounts.tiny.com.br/realms/tiny/"
        "protocol/openid-connect/token"
    )

    try:
        resp = requests.post(
            token_url,
            data={
                "grant_type": "authorization_code",
                "client_id": client_id,
                "client_secret": client_secret,
                "code": code,
                "redirect_uri": TINY_REDIRECT_URI,
            },
            timeout=20,
        )
    except requests.RequestException:
        return JSONResponse(
            {
                "ok": False,
                "error": (
                    "Não foi possível conectar ao Tiny "
                    "para trocar o código."
                ),
            },
            status_code=502,
        )

    if not resp.ok:
        return JSONResponse(
            {
                "ok": False,
                "error": (
                    "O Tiny recusou a troca do código por tokens."
                ),
                "status": resp.status_code,
            },
            status_code=400,
        )

    try:
        _save_tiny_tokens(resp.json())
    except (ValueError, TypeError, json.JSONDecodeError):
        return JSONResponse(
            {
                "ok": False,
                "error": (
                    "A resposta do Tiny não trouxe tokens válidos."
                ),
            },
            status_code=502,
        )

    response = RedirectResponse(url="/?tiny_oauth=ok")
    response.delete_cookie("tiny_oauth_state", path="/")
    return response


# Página principal

@app.get("/", response_class=HTMLResponse)
def home():
    return """<!DOCTYPE html>
<html lang="pt-BR">
<head>
  <meta charset="utf-8">
  <title>Comparador MA Comércio (Online)</title>
  <style>
    * { box-sizing: border-box; }
    body { font-family: 'Segoe UI', Arial, sans-serif; background: #f3f4f6; margin: 0; color: #1f2937; }
    #login-screen { display: flex; align-items: center; justify-content: center; min-height: 100vh; padding: 20px; }
    .login-box { background: #fff; padding: 32px; border-radius: 12px; width: 100%; max-width: 380px; box-shadow: 0 10px 25px rgba(0,0,0,.08); }
    .login-box h1 { margin: 0 0 6px; font-size: 20px; color: #17325c; text-align: center; }
    .login-box p { margin: 0 0 20px; font-size: 13px; color: #6b7280; text-align: center; }
    .field { margin-bottom: 14px; }
    .field label { display: block; font-size: 13px; font-weight: 600; margin-bottom: 5px; }
    .field input { width: 100%; padding: 10px 12px; border: 1px solid #cbd5e1; border-radius: 6px; font-size: 14px; }
    .btn { background: #17325c; color: #fff; border: none; padding: 10px 16px; border-radius: 6px; cursor: pointer; font-weight: 600; font-size: 13px; }
    .btn:hover { background: #1e40af; }
    .btn-green { background: #155e35; }
    .btn-green:hover { background: #166534; }
    .btn-amber { background: #8a4b08; }
    .btn-amber:hover { background: #92400e; }
    .btn-red { background: #991b1b; }
    .btn-sm { padding: 5px 10px; font-size: 12px; }
    .w-full { width: 100%; }
    .err { color: #b91c1c; font-size: 13px; margin-top: 10px; text-align: center; min-height: 18px; }
    #app-screen { display: none; padding: 20px; max-width: 1120px; margin: 0 auto; }
    .topbar { display: flex; align-items: center; justify-content: space-between; background: #fff; padding: 14px 20px; border-radius: 10px; box-shadow: 0 1px 3px rgba(0,0,0,.06); margin-bottom: 16px; }
    .topbar h1 { margin: 0; font-size: 18px; color: #17325c; }
    .tabs { display: flex; gap: 8px; margin-bottom: 14px; }
    .tab { background: #e5e7eb; color: #374151; border: none; padding: 10px 18px; border-radius: 8px; cursor: pointer; font-weight: 600; }
    .tab.active { background: #17325c; color: #fff; }
    .panel { display: none; }
    .panel.active { display: block; }
    .card { background: #fff; padding: 18px 20px; border-radius: 10px; margin-bottom: 14px; box-shadow: 0 1px 3px rgba(0,0,0,.06); }
    .card h2, .card h3 { margin: 0 0 12px; color: #17325c; font-size: 15px; }
    .grid-3 { display: grid; grid-template-columns: repeat(auto-fit, minmax(300px, 1fr)); gap: 14px; }
    .row { display: flex; gap: 8px; align-items: center; margin-bottom: 10px; flex-wrap: wrap; }
    .row input[type="text"], .row input[type="number"] { padding: 7px 10px; border: 1px solid #cbd5e1; border-radius: 6px; font-size: 13px; }
    table { width: 100%; border-collapse: collapse; font-size: 13px; margin-top: 8px; }
    th, td { border-bottom: 1px solid #e5e7eb; padding: 6px 8px; text-align: left; }
    th { background: #f8fafc; font-weight: 600; }
    .status { font-size: 13px; font-weight: 600; color: #155e35; }
    .aviso { padding: 14px 18px; border-radius: 10px; margin-bottom: 14px; font-size: 14px; font-weight: 700; border-left: 6px solid #17325c; background: #eef2f7; color: #17325c; }
    .aviso.urgente { background: #fee2e2; border-left-color: #dc2626; color: #991b1b; }
    .aviso.vencido { background: #f3f4f6; border-left-color: #6b7280; color: #374151; }
  </style>
</head>
<body>
  <!-- TELA DE LOGIN -->
  <div id="login-screen">
    <div class="login-box">
      <h1>MA Comércio</h1>
      <p>Acesse o Comparador de Estoque e Promoções</p>
      <div class="field">
        <label for="login-user">Login</label>
        <input id="login-user" type="text" placeholder="Seu usuário" autocomplete="username">
      </div>
      <div class="field">
        <label for="login-pass">Senha</label>
        <input id="login-pass" type="password" placeholder="Sua senha" autocomplete="current-password" onkeydown="if(event.key==='Enter') doLogin()">
      </div>
      <button class="btn w-full" onclick="doLogin()">Entrar</button>
      <div class="err" id="login-err"></div>
    </div>
  </div>

  <!-- SISTEMA -->
  <div id="app-screen">
    <div class="topbar">
      <h1>Comparador MA Comércio (Online)</h1>
            <div style="display:flex; gap:10px; align-items:center;">
        <button class="btn btn-sm" onclick="location.href='/api/tiny/auth'">Autenticar Tiny</button>
        <button class="btn btn-sm" onclick="location.href='/tiny'">Enviar estoque físico</button>
        <button class="btn btn-sm" onclick="pingTiny()">Testar Tiny API</button>
        <span id="tiny-status" class="status"></span>
        <button class="btn btn-red btn-sm" onclick="doLogout()">Sair</button>
      </div>

    </div>
    <div id="promo-aviso" class="aviso" style="display:none;"></div>

    <div class="tabs">
      <button class="tab active" onclick="showTab('cmp', this)">Comparador / ERP</button>
      <button class="tab" onclick="showTab('rules', this)">Regras (Mínimo / Ignorar / Kits)</button>
      <button class="tab" onclick="showTab('promo', this)">Atualizar Promoção</button>
    </div>

     <!-- ABA 1: COMPARADOR / ERP -->
    <div id="tab-cmp" class="panel active">
      <div class="card">
        <h2>Atualização de estoque e custo</h2>
        <p style="font-size:13px;color:#4b5563;">
          Use os botões no topo da página: <b>Autenticar Tiny</b> para autorizar o acesso
          e <b>Enviar estoque físico</b> para abrir a tela de análise e gravação.
        </p>
      </div>
    </div>

    <!-- ABA 2: REGRAS -->
    <div id="tab-rules" class="panel">
      <div class="grid-3">
        <div class="card">
          <h3>Estoque Mínimo Fixo (ERP)</h3>
          <div class="row">
            <input id="min-sku" type="text" placeholder="SKU (ex: DS123)" style="width:120px;">
            <input id="min-qty" type="number" placeholder="Qtd" style="width:70px;">
            <button class="btn btn-sm" onclick="addExtra()">+</button>
          </div>
          <table><thead><tr><th>SKU</th><th>Mínimo</th><th></th></tr></thead><tbody id="tb-extras"></tbody></table>
                    <div class="row" style="margin-top:10px;">
            <button class="btn btn-green btn-sm" onclick="salvarRegras(this)">Salvar no GitHub</button>
          </div>
        </div>

        <div class="card">
          <h3>Ignorar no ERP</h3>
          <div class="row">
            <input id="ign-sku" type="text" placeholder="SKU" style="width:100px;">
            <input id="ign-obs" type="text" placeholder="Obs" style="width:110px;">
            <button class="btn btn-red btn-sm" onclick="addIgnored()">+</button>
          </div>
          <table><thead><tr><th>SKU</th><th>Obs</th><th></th></tr></thead><tbody id="tb-ignored"></tbody></table>
                    <div class="row" style="margin-top:10px;">
            <button class="btn btn-green btn-sm" onclick="salvarRegras(this)">Salvar no GitHub</button>
          </div>
        </div>

        <div class="card">
          <h3>Estoque Espelhado (Maior Saldo)</h3>
          <div class="row">
            <input id="esp-skus" type="text" placeholder="Ex: DS100, DS101" style="width:190px;">
            <button class="btn btn-green btn-sm" onclick="addShared()">Salvar</button>
          </div>
          <table><thead><tr><th>Grupos</th><th></th></tr></thead><tbody id="tb-shared"></tbody></table>
                    <div class="row" style="margin-top:10px;">
            <button class="btn btn-green btn-sm" onclick="salvarRegras(this)">Salvar no GitHub</button>
          </div>
        </div>
      </div>

      <div class="card">
        <h3>Kits / Custos Personalizados</h3>
        <div class="row">
          <input id="kit-sku" type="text" placeholder="SKU do Kit (ex: DS100-2)" style="width:200px;">
          <input id="kit-comps" type="text" placeholder="Componentes (ex: DS100:2, DS105:1)" style="width:280px;">
          <button class="btn btn-sm" onclick="addKit()">Salvar Kit</button>
        </div>
        <table><thead><tr><th>SKU do Kit</th><th>Composição</th><th></th></tr></thead><tbody id="tb-kits"></tbody></table>
                <div class="row" style="margin-top:10px;">
          <button class="btn btn-green btn-sm" onclick="salvarRegras(this)">Salvar no GitHub</button>
        </div>
      </div>
    </div>

    <!-- ABA 3: PROMOÇÃO -->
    <div id="tab-promo" class="panel">
      <div class="card">
        <h2>Sincronizar Promoção Mercado Livre</h2>
        <div class="row"><label style="min-width:190px;font-weight:600;">Promoção antiga (.xlsx):</label><input id="oldFile" type="file" accept=".xlsx"></div>
        <div class="row"><label style="min-width:190px;font-weight:600;">Nova promoção (.xlsx):</label><input id="newFile" type="file" accept=".xlsx"></div>
        <div class="row" style="margin-top:14px;">
          <button class="btn btn-green" onclick="syncPromo()">Gerar Nova Promoção Idêntica</button>
          <span id="promo-status" class="status"></span>
        </div>
      </div>
    </div>
  </div>

  <script>
    async function checkSession() {
      const r = await fetch('/api/me');
      const d = await r.json();

      if (d.authenticated) {
        document.getElementById('login-screen').style.display = 'none';
        document.getElementById('app-screen').style.display = 'block';
        loadRules();
        carregarAvisoPromo();
      } else {
        document.getElementById('login-screen').style.display = 'flex';
        document.getElementById('app-screen').style.display = 'none';
      }
    }

    async function doLogin() {
      const usuario = document.getElementById('login-user').value.trim();
      const senha = document.getElementById('login-pass').value;
      const err = document.getElementById('login-err');
      err.textContent = '';

      const r = await fetch('/api/login', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ usuario, senha })
      });

      if (!r.ok) {
        const d = await r.json().catch(() => ({}));
        err.textContent = d.detail || 'Login ou senha inválidos.';
        return;
      }

      await checkSession();
    }

    async function doLogout() {
      await fetch('/api/logout', { method: 'POST' });
      document.getElementById('login-pass').value = '';
      await checkSession();
    }

    async function carregarAvisoPromo() {
      const el = document.getElementById('promo-aviso');
      try {
        const r = await fetch('/api/promo/aviso');
        if (!r.ok) return;
        const d = await r.json();
           if (!d.tem_data) {
                el.className = 'aviso';
                el.textContent = 'Promoção Mercado Livre: ainda não tenho a data de encerramento. Rode a sincronização na aba "Atualizar Promoção" e a data aparece aqui.'
                    + (d.erro ? ' (' + d.erro + ')' : '');
            } else if (d.dias > 1) {
          el.className = 'aviso';
          el.textContent = 'Promoção Mercado Livre encerra em ' + d.fim + ' (faltam ' + d.dias + ' dias).';
        } else if (d.dias === 1) {
          el.className = 'aviso urgente';
          el.textContent = 'ATENÇÃO: a promoção encerra AMANHÃ (' + d.fim + '). Baixe hoje a planilha da promoção antiga no Mercado Livre — depois de encerrar ela some.';
        } else if (d.dias === 0) {
          el.className = 'aviso urgente';
          el.textContent = 'ATENÇÃO: a promoção encerra HOJE (' + d.fim + '). Baixe agora a planilha da promoção antiga no Mercado Livre.';
        } else {
          el.className = 'aviso vencido';
          el.textContent = 'A promoção que encerrava em ' + d.fim + ' já acabou. Baixe a planilha antiga e gere a nova promoção.';
        }
        el.style.display = 'block';
      } catch (e) {}
    }

    function showTab(id, btn) {
      document.querySelectorAll('.panel').forEach(p => p.classList.remove('active'));
      document.querySelectorAll('.tab').forEach(t => t.classList.remove('active'));
      document.getElementById('tab-' + id).classList.add('active');
      btn.classList.add('active');
    }

    async function pingTiny() {
      const el = document.getElementById('tiny-status');
      el.textContent = 'Testando...';

      const r = await fetch('/api/tiny/ping');
      const d = await r.json();

      el.textContent = d.ok
        ? d.message
        : ('Erro: ' + (d.error || 'Falha ao testar a API do Tiny.'));
    }

    async function salvarRegras(btn) {
      const txt = btn.textContent;
      btn.disabled = true;
      btn.textContent = 'Salvando...';
      try {
        const r = await fetch('/api/rules/salvar', { method: 'POST' });
        const d = await r.json().catch(() => ({}));
        if (!r.ok || !d.ok) {
          alert('Não consegui salvar no GitHub: ' + (d.erro || ('HTTP ' + r.status)));
          btn.textContent = txt;
        } else {
          btn.textContent = 'Salvo no GitHub ✓';
          setTimeout(() => { btn.textContent = txt; }, 2500);
        }
      } catch (e) {
        alert('Falha de conexão ao salvar: ' + e);
        btn.textContent = txt;
      }
      btn.disabled = false;
    }

    async function loadRules() {
      const r = await fetch('/api/rules');
      if (!r.ok) return;

      const d = await r.json();

      document.getElementById('tb-extras').innerHTML =
        Object.entries(d.extras || {}).map(([k, v]) =>
          `<tr><td>${v[0]}</td><td>${v[1]}</td><td><button class="btn btn-red btn-sm" onclick="delRule('extras','${k}')">X</button></td></tr>`
        ).join('');

      document.getElementById('tb-ignored').innerHTML =
        Object.entries(d.ignored || {}).map(([k, v]) =>
          `<tr><td>${v[0]}</td><td>${v[1] || ''}</td><td><button class="btn btn-red btn-sm" onclick="delRule('ignored','${k}')">X</button></td></tr>`
        ).join('');

      document.getElementById('tb-shared').innerHTML =
        (d.shared || []).map((g, i) =>
          `<tr><td>${g.join(' = ')}</td><td><button class="btn btn-red btn-sm" onclick="delRule('shared','${i}')">X</button></td></tr>`
        ).join('');

      document.getElementById('tb-kits').innerHTML =
        Object.entries(d.kits || {}).map(([k, comps]) =>
          `<tr><td><b>${k}</b></td><td>${comps.map(c => c.qty + 'x ' + c.sku).join(' + ')}</td><td><button class="btn btn-red btn-sm" onclick="delRule('kits','${encodeURIComponent(k)}')">X</button></td></tr>`
        ).join('');
    }

    async function addExtra() {
      const sku = document.getElementById('min-sku').value.trim();
      const qty = document.getElementById('min-qty').value.trim();

      if (!sku || !qty) return;

      const r = await fetch('/api/rules/extras', {
        method: 'POST',
        headers: {'Content-Type':'application/json'},
        body: JSON.stringify({sku, qty})
      });

      if (r.ok) {
        document.getElementById('min-sku').value = '';
        document.getElementById('min-qty').value = '';
        loadRules();
      } else {
        alert('Erro ao salvar SKU mínimo.');
      }
    }

    async function addIgnored() {
      const sku = document.getElementById('ign-sku').value.trim();
      const obs = document.getElementById('ign-obs').value.trim();

      if (!sku) return;

      const r = await fetch('/api/rules/ignored', {
        method: 'POST',
        headers: {'Content-Type':'application/json'},
        body: JSON.stringify({sku, obs})
      });

      if (r.ok) {
        document.getElementById('ign-sku').value = '';
        document.getElementById('ign-obs').value = '';
        loadRules();
      }
    }

    async function addShared() {
      const raw = document.getElementById('esp-skus').value.trim();
      const skus = raw.split(',').map(s => s.trim()).filter(Boolean);

      if (skus.length < 2) {
        return alert('Informe pelo menos 2 SKUs separados por vírgula.');
      }

      const r = await fetch('/api/rules/shared', {
        method: 'POST',
        headers: {'Content-Type':'application/json'},
        body: JSON.stringify({skus})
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

      const components = raw.split(',').map(p => {
        const [s, q] = p.split(':').map(x => x.trim());
        return s
          ? { sku: s.toUpperCase(), qty: parseFloat((q || '1').replace(',', '.')) }
          : null;
      }).filter(Boolean);

      if (!sku || !components.length) {
        return alert('Preencha SKU e componentes no formato SKU:QTD.');
      }

      const r = await fetch('/api/rules/kits', {
        method: 'POST',
        headers: {'Content-Type':'application/json'},
        body: JSON.stringify({sku, components})
      });

      if (r.ok) {
        document.getElementById('kit-sku').value = '';
        document.getElementById('kit-comps').value = '';
        loadRules();
      }
    }

    async function delRule(type, key) {
      await fetch(`/api/rules/${type}/${key}`, { method: 'DELETE' });
      loadRules();
    }

    async function gerarRelatorio() {
      const f = document.getElementById('phys-csv').files[0];
      const o = document.getElementById('online-xls').files[0];

      if (!f || !o) {
        return alert('Selecione o CSV físico e o Excel online.');
      }

      const st = document.getElementById('cmp-status');
      st.textContent = 'Processando...';

      const fd = new FormData();
      fd.append('fisico_csv', f);
      fd.append('online_excel', o);

      const r = await fetch('/api/comparar/relatorio', {
        method: 'POST',
        body: fd
      });

      if (!r.ok) {
        st.textContent = 'Erro';
        return alert('Erro ao gerar relatório: ' + await r.text());
      }

      const htmlText = await r.text();
      const w = window.open('', '_blank');
      w.document.write(htmlText);
      w.document.close();
      st.textContent = 'Relatório aberto!';
    }

    async function exportarEstoque() {
      const f = document.getElementById('phys-csv').files[0];
      const o = document.getElementById('online-xls').files[0];

      if (!f || !o) {
        return alert('Selecione o CSV físico e o Excel online.');
      }

      const st = document.getElementById('cmp-status');
      st.textContent = 'Exportando...';

      const fd = new FormData();
      fd.append('fisico_csv', f);
      fd.append('online_excel', o);

      const r = await fetch('/api/comparar/exportar-estoque', {
        method: 'POST',
        body: fd
      });

      if (!r.ok) {
        st.textContent = 'Erro';
        return alert('Erro ao exportar estoque: ' + await r.text());
      }

      const blob = await r.blob();
      const ext = o.name.toLowerCase().endsWith('.xls') ? '.xls' : '.xlsx';
      const a = document.createElement('a');
      a.href = URL.createObjectURL(blob);
      a.download = 'inventario_atualizado' + ext;
      a.click();
      st.textContent = 'Estoque baixado!';
    }

    async function exportarCusto() {
      const f = document.getElementById('phys-csv').files[0];
      const c1 = document.getElementById('cost-1').files[0];
      const c2 = document.getElementById('cost-2').files[0];
      const c3 = document.getElementById('cost-3').files[0];

      if (!f || !c1) {
        return alert('Selecione o CSV físico e pelo menos Custo Parte 1.');
      }

      const st = document.getElementById('cost-status');
      st.textContent = 'Exportando...';

      const fd = new FormData();
      fd.append('fisico_csv', f);
      fd.append('custo_1', c1);

      if (c2) fd.append('custo_2', c2);
      if (c3) fd.append('custo_3', c3);

      const r = await fetch('/api/comparar/exportar-custo', {
        method: 'POST',
        body: fd
      });

      if (!r.ok) {
        st.textContent = 'Erro';
        return alert('Erro ao exportar custo: ' + await r.text());
      }

      const blob = await r.blob();
      const ext = c1.name.toLowerCase().endsWith('.xls') ? '.xls' : '.xlsx';
      const a = document.createElement('a');
      a.href = URL.createObjectURL(blob);
      a.download = 'produtos_custo' + ext;
      a.click();
      st.textContent = 'Custo baixado!';
    }

    async function syncPromo() {
      const oldF = document.getElementById('oldFile').files[0];
      const newF = document.getElementById('newFile').files[0];

      if (!oldF || !newF) {
        return alert('Selecione os dois arquivos .xlsx.');
      }

      const st = document.getElementById('promo-status');
      st.textContent = 'Sincronizando...';

      const fd = new FormData();
      fd.append('promocao_antiga', oldF);
      fd.append('nova_promocao', newF);

      const r = await fetch('/api/promocao/sincronizar', {
        method: 'POST',
        body: fd
      });

      if (!r.ok) {
        st.textContent = 'Erro';
        return alert('Erro: ' + r.status);
      }

      const blob = await r.blob();
      const a = document.createElement('a');
      a.href = URL.createObjectURL(blob);
      a.download = 'promocao_sincronizada_' + newF.name;
      a.click();
    const antiga = parseInt(r.headers.get('X-Participar-Antiga') || '0', 10);
    const nova = parseInt(r.headers.get('X-Participar-Nova') || '0', 10);
    st.textContent = 'Promoção antiga: ' + antiga + ' participando · Nova promoção: ' + nova + ' participando'
         + (antiga === nova ? ' - iguais' : ' - diferença de ' + Math.abs(antiga - nova));
    const fimPromo = r.headers.get('X-Promo-Fim') || '';
    const salvoPromo = r.headers.get('X-Promo-Salvo') || '0';
    if (!fimPromo) {
      alert('Não consegui ler a data de encerramento na coluna "Vigência" da planilha nova.');
    } else if (salvoPromo !== '1') {
      alert('Li a data ' + fimPromo + ', mas não consegui gravar no GitHub. Motivo: ' + (document.getElementById('promo-aviso').textContent || 'permissão do token'));
    }
  }

    checkSession();
  </script>
</body>
</html>"""
from tiny_sync import router as tiny_sync_router
app.include_router(tiny_sync_router)
