# AccessAdvancedMods (AAM) — Private Backup

Vendor-confidential. Keep this repo **private**.

| Folder | What is in it |
|---|---|
| `modules/` | All AAM VBA modules (`.bas`) |
| `docs/` | Architecture Guide, Product Master, License Server Setup Guide, schema summary |
| `license-server/` | FastAPI license server (on VPS at `/opt/stacks/aam-license`) |
| `license-server-backup/` | Nightly `clients.db` backup container (on VPS at `/opt/stacks/aam-license-backup`) |
| `client-data/` | `clients.sql` snapshot of the license client list |

## Not in this repo (keep in a password manager)
- `license-server/.env` — `LICENSE_PEPPER` and `MASTER_SECRET`
- rclone Google Drive token

## Rebuild the license server after a wipe
1. Copy `license-server/` to `/opt/stacks/aam-license/` on the VPS.
2. Create `.env` from `.env.example` with the **same** pepper and secret as before.
3. Restore clients: `mkdir data && sqlite3 data/clients.db < ../client-data/clients.sql`
   (or use the newest copy from Google Drive `AAM-Backups/license-server`). Then `chown -R 10001:10001 data`.
4. `docker compose up -d --build` (needs the external `proxy` network).
5. Copy `license-server-backup/` to `/opt/stacks/aam-license-backup/`, then `docker compose up -d`.
6. Nginx + SSL: see `docs/AAM_LicenseServer_Setup_Guide.docx`, section 05.

## Known gap
`AAM_ExportMaster.bas` (Mod #20) is not in this repo yet — add it from your PC.
