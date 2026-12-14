# M04: AAM License Server - API
import time
from collections import defaultdict, deque
from contextlib import asynccontextmanager
from datetime import date

from fastapi import FastAPI, HTTPException, Request
from fastapi.responses import PlainTextResponse

import crypto
import database
from config import FRAG_MAX_FAILS


@asynccontextmanager
async def lifespan(app: FastAPI):
    database.init_db()
    yield


app = FastAPI(lifespan=lifespan, docs_url=None, redoc_url=None, openapi_url=None)

_fails: dict = defaultdict(deque)
_WINDOW = 900  # seconds


# M04-F001: _client_ip
def _client_ip(request: Request) -> str:
    return request.headers.get("X-Real-IP") or (request.client.host if request.client else "?")


# M04-F002: _blocked
def _blocked(ip: str) -> bool:
    q = _fails[ip]
    now = time.time()
    while q and now - q[0] > _WINDOW:
        q.popleft()
    return len(q) >= FRAG_MAX_FAILS


# M04-F003: _is_expired
def _is_expired(expires: str) -> bool:
    try:
        return date.fromisoformat(expires) < date.today()
    except ValueError:
        return True


# M04-F004: health
@app.get("/health")
def health():
    return {"status": "ok"}


# M04-F005: validate - signed license payload (not secret; client HMAC-verifies)
@app.get("/validate", response_class=PlainTextResponse)
def validate(client: str, ts: str = ""):
    row = database.get_client(client)
    if row is None:
        raise HTTPException(status_code=404, detail="Not found")
    if not row["is_active"]:
        raise HTTPException(status_code=403, detail="Revoked")
    database.touch_client(row["client_id"])
    return crypto.mint_payload(row["tier"], row["expires"], row["client_id"])


# M04-F006: fragment - Seal B fragment, requires client id + activation token
@app.post("/fragment", response_class=PlainTextResponse)
def fragment(request: Request):
    ip = _client_ip(request)
    if _blocked(ip):
        raise HTTPException(status_code=429, detail="Too many attempts")

    client_id = request.headers.get("X-Client-Id", "").strip()
    token = request.headers.get("X-Activation-Token", "").strip()
    row = database.get_client(client_id) if client_id else None

    if row is None or not crypto.token_matches(token, row["token_hash"] or ""):
        _fails[ip].append(time.time())
        raise HTTPException(status_code=401, detail="Unauthorized")
    if not row["is_active"]:
        raise HTTPException(status_code=403, detail="Revoked")
    if _is_expired(row["expires"]):
        raise HTTPException(status_code=403, detail="Expired")

    database.touch_client(row["client_id"])
    return crypto.make_fragment(row["client_id"])
