#!/bin/sh
# AAM license server - nightly clients.db backup
# Local copy: /backups (keep 14 days)  |  Off-server: Google Drive (keep 90 days)
set -eu

TS=$(date +%Y%m%d_%H%M)
OUT="/backups/clients_${TS}.db"
CONF=/config/rclone/rclone.conf
REMOTE="gdrive:AAM-Backups/license-server"

# 1. Safe copy (works while the server is running)
sqlite3 /data/clients.db ".backup '${OUT}'"

# 2. Check the copy is good
if ! sqlite3 "${OUT}" "PRAGMA integrity_check;" | grep -q '^ok$'; then
  echo "$(date) FAIL integrity check ${OUT}"
  rm -f "${OUT}"
  exit 1
fi

# 3. Keep last 14 days locally
find /backups -name 'clients_*.db' -mtime +14 -delete

# 4. Upload to Google Drive
if [ -f "${CONF}" ]; then
  rclone copy "${OUT}" "${REMOTE}" --config "${CONF}"
  rclone delete "${REMOTE}" --min-age 90d --config "${CONF}"
  echo "$(date) OK local+drive ${OUT}"
else
  echo "$(date) WARN local only - Google Drive not set up yet (${CONF} missing)"
fi
