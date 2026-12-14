# M01: AAM License Server - config
import os


def _need(name: str) -> str:
    v = os.getenv(name, "")
    if not v:
        raise RuntimeError(f"Missing required env var: {name}")
    return v


# MUST match VAULT_LICENSE_PEPPER in AAM_Vault.bas and AAM_LicenseGen.bas
LICENSE_PEPPER = _need("LICENSE_PEPPER")

# Server-only secret for Seal B fragments. Never leaves this server.
MASTER_SECRET = _need("MASTER_SECRET")

DB_PATH = os.getenv("DB_PATH", "/data/clients.db")

# Failed /fragment attempts allowed per IP per 15 minutes
FRAG_MAX_FAILS = int(os.getenv("FRAG_MAX_FAILS", "10"))
