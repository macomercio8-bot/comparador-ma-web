import json
import os
import time
import requests
from fastapi import Request
from fastapi.responses import JSONResponse, RedirectResponse

TINY_TOKEN_FILE = "/tmp/tiny_oauth_tokens.json"
TINY_REDIRECT_URI = "https://comparador-ma-web.onrender.com/api/tiny/callback"

def _save_tiny_tokens(data: dict) -> None:
    payload = {
        "access_token": data.get("access_token", ""),
        "refresh_token": data.get("refresh_token", ""),
        "expires_at": int(time.time()) + int(data.get("expires_in", 3600)),
    }
    with open(TINY_TOKEN_FILE, "w", encoding="utf-8") as f:
        json.dump(payload, f)

@app.get("/api/tiny/auth")
def tiny_auth_start():
    client_id = os.getenv("TINY_CLIENT_ID", "").strip()
    if not client_id:
        return JSONResponse({"error": "TINY_CLIENT_ID não configurado"}, status_code=400)
    auth_url = (
        "https://accounts.tiny.com.br/realms/tiny/protocol/openid-connect/auth"
        f"?client_id={client_id}"
        f"&redirect_uri={TINY_REDIRECT_URI}"
        "&response_type=code"
        "&scope=openid"
    )
    return RedirectResponse(url=auth_url)

@app.get("/api/tiny/callback")
def tiny_oauth_callback(request: Request, code: str = "", error: str = ""):
    if error:
        return JSONResponse({"ok": False, "error": error}, status_code=400)
    if not code:
        return JSONResponse({"ok": False, "error": "Código OAuth ausente"}, status_code=400)

    client_id = os.getenv("TINY_CLIENT_ID", "").strip()
    client_secret = os.getenv("TINY_CLIENT_SECRET", "").strip()
    token_url = "https://accounts.tiny.com.br/realms/tiny/protocol/openid-connect/token"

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
    if resp.status_code != 200:
        return JSONResponse(
            {"ok": False, "status": resp.status_code, "detail": resp.text},
            status_code=400,
        )

    _save_tiny_tokens(resp.json())
    return RedirectResponse(url="/?tiny_oauth=ok")
