#!/usr/bin/env bash
set -euo pipefail

TOKEN=$(grep -oP 'Environment="CRON_TOKEN=\K[^"]+' /etc/systemd/system/soft2.service)
URL="http://127.0.0.1:8000/jobs/debt-reminder?token=${TOKEN}"

echo "[$(date '+%F %T')] calling debt job..." >> /var/log/soft2-cron.log
curl -s "$URL" >> /var/log/soft2-cron.log
echo "" >> /var/log/soft2-cron.log
