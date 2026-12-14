"""AAM License Server - admin CLI (run inside the container)
  python admin.py add <CLIENT_ID> <TIER> <YYYY-MM-DD> [note]
  python admin.py list
  python admin.py set <CLIENT_ID> <TIER> <YYYY-MM-DD>
  python admin.py revoke <CLIENT_ID>
  python admin.py reinstate <CLIENT_ID>
  python admin.py token <CLIENT_ID>     (issue a new activation token)
  python admin.py selftest
"""
# M05: AAM License Server - admin CLI
import sys
from datetime import date

import crypto
import database


# M05-F001: _check
def _check(tier: str, expires: str) -> int:
    t = int(tier)
    if not 1 <= t <= 4:
        sys.exit("Tier must be 1-4")
    date.fromisoformat(expires)
    return t


# M05-S001: main
def main(a):
    database.init_db()
    if not a:
        sys.exit(__doc__)
    cmd = a[0]
    with database.get_conn() as c:
        if cmd == "add":
            cid, t, exp = a[1], _check(a[2], a[3]), a[3]
            if "|" in cid:
                sys.exit("CLIENT_ID must not contain '|'")
            if database.get_client(cid):
                sys.exit(f"{cid} already exists")
            tok = crypto.new_activation_token()
            c.execute("INSERT INTO clients (client_id, tier, expires, is_active, note, token_hash) "
                      "VALUES (?,?,?,1,?,?)", (cid, t, exp, " ".join(a[4:]), crypto.hash_token(tok)))
            print(f"Added {cid}  tier={t}  expires={exp}")
            print(f"ACTIVATION TOKEN (shown once): {tok}")
        elif cmd == "list":
            for r in c.execute("SELECT client_id, tier, expires, is_active, "
                               "token_hash IS NOT NULL AS has_token, last_seen, note "
                               "FROM clients ORDER BY client_id"):
                print(dict(r))
        elif cmd == "set":
            t = _check(a[2], a[3])
            n = c.execute("UPDATE clients SET tier=?, expires=? WHERE client_id=?", (t, a[3], a[1])).rowcount
            print("Updated" if n else "Not found")
        elif cmd in ("revoke", "reinstate"):
            n = c.execute("UPDATE clients SET is_active=? WHERE client_id=?",
                          (0 if cmd == "revoke" else 1, a[1])).rowcount
            print(f"{cmd}: done" if n else "Not found")
        elif cmd == "token":
            tok = crypto.new_activation_token()
            n = c.execute("UPDATE clients SET token_hash=? WHERE client_id=?",
                          (crypto.hash_token(tok), a[1])).rowcount
            print(f"NEW ACTIVATION TOKEN (shown once): {tok}" if n else "Not found")
        elif cmd == "selftest":
            got = crypto.mint_payload(2, "2099-12-31", "ACME_CORP")
            want = "TIER=2|EXPIRES=2099-12-31|CLIENT=ACME_CORP|SIG=Wol/+MsfetFonPMVJpE/g1C5anVQXp0fYxjixPQXvWs="
            print("PASS  payload matches VBA vector" if got == want else f"FAIL  got={got}")
        else:
            sys.exit(f"Unknown command: {cmd}")
        c.commit()


if __name__ == "__main__":
    main(sys.argv[1:])
