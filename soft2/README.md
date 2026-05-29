# O‘quv Markazi CRM (Flask)

Bu loyiha ikki panelni beradi:
- Oddiy admin panel
- Boshqaruvchi admin panel

## 1) Lokal ishga tushirish

```bash
cd soft2_crm
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
export SECRET_KEY='super-secret-key'
export BOOTSTRAP_TOKEN='first-init-token'
python app.py
```

Brauzer: `http://localhost:8000`

Birinchi sozlash:
```bash
curl "http://localhost:8000/bootstrap?token=first-init-token"
```

Default loginlar:
- `superadmin / admin123`
- `admin / admin123`

> Productionda parollarni `SUPERADMIN_PASSWORD` va `ADMIN_PASSWORD` env bilan almashtiring.

## 2) VPS (Ubuntu) deploy

```bash
ssh root@72.62.117.99
apt update && apt install -y python3 python3-venv python3-pip nginx
mkdir -p /opt/soft2
cd /opt/soft2
# bu papkaga soft2_crm fayllarini upload qiling
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt gunicorn
export SECRET_KEY='change-this'
export BOOTSTRAP_TOKEN='change-init-token'
export SUPERADMIN_PASSWORD='change-superadmin-pass'
export ADMIN_PASSWORD='change-admin-pass'
curl "http://127.0.0.1:8000/bootstrap?token=change-init-token" || true
```

Systemd: `/etc/systemd/system/soft2.service`

```ini
[Unit]
Description=Soft2 CRM
After=network.target

[Service]
User=root
WorkingDirectory=/opt/soft2
Environment="PATH=/opt/soft2/.venv/bin"
Environment="SECRET_KEY=change-this"
Environment="BOOTSTRAP_TOKEN=change-init-token"
Environment="SUPERADMIN_PASSWORD=change-superadmin-pass"
Environment="ADMIN_PASSWORD=change-admin-pass"
ExecStart=/opt/soft2/.venv/bin/gunicorn -w 3 -b 127.0.0.1:8000 app:app
Restart=always

[Install]
WantedBy=multi-user.target
```

```bash
systemctl daemon-reload
systemctl enable --now soft2
```

Nginx: `/etc/nginx/sites-available/soft2`

```nginx
server {
    listen 80;
    server_name _;

    location / {
        proxy_pass http://127.0.0.1:8000;
        proxy_set_header Host $host;
        proxy_set_header X-Real-IP $remote_addr;
        proxy_set_header X-Forwarded-For $proxy_add_x_forwarded_for;
        proxy_set_header X-Forwarded-Proto $scheme;
    }
}
```

```bash
ln -s /etc/nginx/sites-available/soft2 /etc/nginx/sites-enabled/soft2
nginx -t && systemctl restart nginx
```

## 3) Tezkor copy/paste deploy (root)

Agar fayllarni serverga yuklagan bo‘lsangiz (`/opt/soft2` ichida `app.py` bor bo‘lsa), bitta buyruq bilan ishga tushiring:

```bash
cd /opt/soft2 && bash deploy_vps.sh
```

Ishga tushganini tekshirish:

```bash
curl http://127.0.0.1/health
systemctl status soft2 --no-pager
```

## 4) Windows dan yuborish (xato bo‘lmasligi uchun)

Agar `No such file or directory` chiqsa, avval papka borligini tekshiring:

```powershell
Get-ChildItem D:\SOFT2
Get-ChildItem D:\SOFT2\soft2_crm
```

Keyin to‘g‘ri SCP:

```powershell
scp -r "D:\SOFT2\soft2_crm\*" root@72.62.117.99:/opt/soft2/
```

Agar sizda loyiha papkasi bo‘lmasa, shu repoda `make_zip.sh` ishlatib zip yarating va serverga yuboring:

```bash
cd soft2_crm
bash make_zip.sh
```

## 5) Agar `curl http://127.0.0.1/health` da 404 chiqsa

Bu odatda nginx’da bir nechta `server` block konflikt bo‘lgani uchun chiqadi.

```bash
# Flask ishlayaptimi?
curl http://127.0.0.1:8000/health

# Nginx configlarni tozalab soft2 ni default qiling
rm -f /etc/nginx/sites-enabled/*
ln -sf /etc/nginx/sites-available/soft2 /etc/nginx/sites-enabled/soft2
nginx -t
systemctl restart nginx

# Endi qayta tekshiring
curl http://127.0.0.1/health
```

## 6) Parolni tez reset qilish (DB ni o‘chirmasdan)

```bash
cd /opt/soft2
bash reset_passwords.sh "SuperAdmin@2026" "Admin@2026"
```

So‘ng login:
- `superadmin / SuperAdmin@2026`
- `admin / Admin@2026`

## 7) V2 yangilash (bitta blok)

VPSda `/opt/soft2` ichiga yangi fayllarni ko‘chirib bo‘lgach:

```bash
cd /opt/soft2
bash upgrade_v2.sh
curl http://127.0.0.1/health
```

Agar `reset_passwords.sh` yo‘q bo‘lsa, yangi paketdan qayta ko‘chiring yoki quyidagini ishga tushiring:

```bash
cd /opt/soft2
cat > reset_passwords.sh <<'SH'
#!/usr/bin/env bash
set -euo pipefail
APP_DIR="/opt/soft2"
DB_PATH="${APP_DIR}/instance/crm.db"
SUPER_PASS="${1:-SuperAdmin@2026}"
ADMIN_PASS="${2:-Admin@2026}"
"${APP_DIR}/.venv/bin/python" - <<PY
import sqlite3
from werkzeug.security import generate_password_hash
con = sqlite3.connect("${DB_PATH}")
cur = con.cursor()
cur.execute("UPDATE user SET password_hash=? WHERE username='superadmin'", (generate_password_hash("${SUPER_PASS}"),))
cur.execute("UPDATE user SET password_hash=? WHERE username='admin'", (generate_password_hash("${ADMIN_PASS}"),))
con.commit(); con.close(); print("Passwords updated")
PY
systemctl restart soft2
SH
chmod +x reset_passwords.sh
```

## 8) V2.1 (Excel export + debt reminder job)

Yangi endpointlar:
- `/reports/export/students.xlsx`
- `/reports/export/payments.xlsx`
- `/reports/export/debtors.xlsx`
- `/jobs/debt-reminder?token=...`

Cron token uchun `soft2.service` ga qo‘shing:

```ini
Environment="CRON_TOKEN=my-cron-token-2026"
```

So‘ng:

```bash
systemctl daemon-reload
systemctl restart soft2
```
