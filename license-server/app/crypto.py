# M02: AAM License Server - crypto
import base64
import hashlib
import hmac
import secrets

from config import LICENSE_PEPPER, MASTER_SECRET


# M02-F001: mint_payload - identical to AAM_LicenseGen_Make (VBA)
def mint_payload(tier: int, expires: str, client: str) -> str:
    if not 1 <= int(tier) <= 4:
        raise ValueError("Tier must be 1-4")
    if "|" in client or "|" in expires:
        raise ValueError("Fields must not contain '|'")
    unsigned = f"TIER={int(tier)}|EXPIRES={expires}|CLIENT={client}"
    tag = hmac.new(LICENSE_PEPPER.encode("utf-8"), unsigned.encode("utf-8"), hashlib.sha256).digest()
    return f"{unsigned}|SIG={base64.b64encode(tag).decode('ascii')}"


# M02-F002: make_fragment - Seal B fragment = HMAC-SHA256(master_secret, client_id), base64
def make_fragment(client_id: str) -> str:
    tag = hmac.new(MASTER_SECRET.encode("utf-8"), client_id.encode("utf-8"), hashlib.sha256).digest()
    return base64.b64encode(tag).decode("ascii")


# M02-F003: new_activation_token - shown once, only its hash is stored
def new_activation_token() -> str:
    return secrets.token_urlsafe(32)


# M02-F004: hash_token
def hash_token(token: str) -> str:
    return hashlib.sha256(token.encode("utf-8")).hexdigest()


# M02-F005: token_matches - constant-time
def token_matches(token: str, stored_hash: str) -> bool:
    if not token or not stored_hash:
        return False
    return hmac.compare_digest(hash_token(token), stored_hash)
