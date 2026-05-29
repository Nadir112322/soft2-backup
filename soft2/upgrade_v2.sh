#!/usr/bin/env bash
set -euo pipefail

cd /opt/soft2

source .venv/bin/activate
pip install -r requirements.txt

systemctl daemon-reload
systemctl restart soft2
systemctl restart nginx

echo "V2 upgrade done"
echo "Check: curl http://127.0.0.1/health"
