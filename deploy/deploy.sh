#!/usr/bin/env bash
# Pull the latest code and restart the app. Run as the app user:
#   sudo -u potracker bash /srv/po_tracker/deploy/deploy.sh
set -euo pipefail

APP_DIR=/srv/po_tracker
cd "$APP_DIR"

echo "== fetching =="
git pull --ff-only

echo "== dependencies =="
.venv/bin/pip install --quiet --upgrade pip
.venv/bin/pip install --quiet -r requirements.txt

echo "== database =="
.venv/bin/python manage.py migrate --noinput

echo "== static files =="
.venv/bin/python manage.py collectstatic --noinput --clear

echo "== restart =="
sudo systemctl restart po-tracker.service
sudo systemctl --no-pager --lines=0 status po-tracker.service | head -n 5
curl -fsS --max-time 10 http://127.0.0.1:8001/healthz/ && echo " <- healthz ok" || echo "healthz FAILED"
