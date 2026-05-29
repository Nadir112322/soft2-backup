#!/usr/bin/env bash
set -euo pipefail

APP_DIR="/opt/soft2"
DB_PATH="${APP_DIR}/instance/crm.db"
SUPER_PASS="${1:-SuperAdmin@2026}"
ADMIN_PASS="${2:-Admin@2026}"

if [[ ! -f "$DB_PATH" ]]; then
  echo "DB not found: $DB_PATH"
  exit 1
fi

"${APP_DIR}/.venv/bin/python" - <<PY
import sqlite3
from werkzeug.security import generate_password_hash

db = "${DB_PATH}"
con = sqlite3.connect(db)
cur = con.cursor()
cur.execute("UPDATE user SET password_hash=? WHERE username='superadmin'", (generate_password_hash("${SUPER_PASS}"),))
cur.execute("UPDATE user SET password_hash=? WHERE username='admin'", (generate_password_hash("${ADMIN_PASS}"),))
con.commit()
con.close()
print("Passwords updated successfully")
PY

systemctl restart soft2
echo "Restarted soft2."
