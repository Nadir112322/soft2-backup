#!/usr/bin/env bash
set -euo pipefail

APP_DIR="/opt/soft2"
SERVICE="soft2"

if [[ $(id -u) -ne 0 ]]; then
  echo "Run as root: sudo bash deploy_vps.sh"
  exit 1
fi

apt update
apt install -y python3 python3-venv python3-pip nginx

mkdir -p "$APP_DIR"
cd "$APP_DIR"

if [[ ! -f app.py ]]; then
  echo "ERROR: app.py not found in $APP_DIR"
  echo "Copy project files to $APP_DIR first (app.py, templates/, static/, requirements.txt)"
  exit 1
fi

python3 -m venv .venv
source .venv/bin/activate
pip install --upgrade pip
pip install -r requirements.txt gunicorn

cat > /etc/systemd/system/${SERVICE}.service <<'UNIT'
[Unit]
Description=Soft2 CRM
After=network.target

[Service]
User=root
WorkingDirectory=/opt/soft2
Environment="PATH=/opt/soft2/.venv/bin"
Environment="SECRET_KEY=change-this-now"
Environment="BOOTSTRAP_TOKEN=change-bootstrap-token"
Environment="SUPERADMIN_PASSWORD=change-super-pass"
Environment="ADMIN_PASSWORD=change-admin-pass"
ExecStart=/opt/soft2/.venv/bin/gunicorn -w 3 -b 127.0.0.1:8000 app:app
Restart=always

[Install]
WantedBy=multi-user.target
UNIT

cat > /etc/nginx/sites-available/soft2 <<'NGINX'
server {
    listen 80 default_server;
    listen [::]:80 default_server;
    server_name _;

    location / {
        proxy_pass http://127.0.0.1:8000;
        proxy_set_header Host $host;
        proxy_set_header X-Real-IP $remote_addr;
        proxy_set_header X-Forwarded-For $proxy_add_x_forwarded_for;
        proxy_set_header X-Forwarded-Proto $scheme;
    }
}
NGINX

rm -f /etc/nginx/sites-enabled/*
ln -sf /etc/nginx/sites-available/soft2 /etc/nginx/sites-enabled/soft2

systemctl daemon-reload
systemctl enable --now "$SERVICE"
nginx -t
systemctl restart nginx

echo "Deploy done."
echo "1) Edit /etc/systemd/system/${SERVICE}.service and set real secrets/passwords"
echo "2) systemctl daemon-reload && systemctl restart ${SERVICE}"
echo "3) Run bootstrap: curl \"http://127.0.0.1:8000/bootstrap?token=change-bootstrap-token\""
echo "4) Health check: curl http://127.0.0.1/health"
