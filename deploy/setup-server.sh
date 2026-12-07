#!/usr/bin/env bash
# One-time provisioning for a fresh Ubuntu 24.04 server.
# Run from the cloned repository, as root:
#
#   sudo bash deploy/setup-server.sh po.example.com
#
# Installs Postgres, Caddy, the systemd units and the firewall rules.
# It does NOT start the app: finish the steps in deploy/README.md first.
set -euo pipefail

SCRIPT_DIR=$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)
DOMAIN="${1:-}"
if [ -z "$DOMAIN" ]; then
    echo "usage: sudo bash deploy/setup-server.sh <domain>" >&2
    exit 1
fi

APP_DIR=/srv/po_tracker
STATE_DIR=/var/lib/po-tracker
BACKUP_DIR=/var/backups/po-tracker
DB_NAME=po_tracker
DB_USER=po_tracker
ENV_FILE=/etc/po-tracker.env
PASSWORD_FILE=/root/po-tracker-db-password

export DEBIAN_FRONTEND=noninteractive
echo "iptables-persistent iptables-persistent/autosave_v4 boolean true" | debconf-set-selections
echo "iptables-persistent iptables-persistent/autosave_v6 boolean true" | debconf-set-selections

echo "== packages =="
apt-get update
apt-get install -y python3-venv python3-pip postgresql postgresql-contrib caddy git ufw iptables-persistent

echo "== service user and directories =="
if ! id potracker >/dev/null 2>&1; then
    useradd --system --create-home --home-dir "$APP_DIR" --shell /bin/bash potracker
fi
mkdir -p "$APP_DIR" "$STATE_DIR" "$BACKUP_DIR" /var/log/caddy
chown -R potracker:potracker "$APP_DIR" "$STATE_DIR" "$BACKUP_DIR"
chmod 750 "$STATE_DIR"

echo "== database =="
if [ -f "$PASSWORD_FILE" ]; then
    DB_PASSWORD=$(cat "$PASSWORD_FILE")
else
    DB_PASSWORD=$(openssl rand -hex 24)
    printf '%s' "$DB_PASSWORD" > "$PASSWORD_FILE"
    chmod 600 "$PASSWORD_FILE"
fi
if sudo -u postgres psql -tAc "SELECT 1 FROM pg_roles WHERE rolname='$DB_USER'" | grep -q 1; then
    sudo -u postgres psql -c "ALTER ROLE $DB_USER WITH LOGIN PASSWORD '$DB_PASSWORD'" >/dev/null
else
    sudo -u postgres psql -c "CREATE ROLE $DB_USER LOGIN PASSWORD '$DB_PASSWORD'" >/dev/null
fi
if ! sudo -u postgres psql -tAc "SELECT 1 FROM pg_database WHERE datname='$DB_NAME'" | grep -q 1; then
    sudo -u postgres createdb -O "$DB_USER" "$DB_NAME"
fi

echo "== application environment =="
if [ ! -f "$ENV_FILE" ]; then
    SECRET=$(python3 -c 'import secrets; print(secrets.token_urlsafe(50))')
    cat > "$ENV_FILE" <<EOF
SECRET_KEY=$SECRET
DEBUG=0
ALLOWED_HOSTS=$DOMAIN
CSRF_TRUSTED_ORIGINS=https://$DOMAIN
LOG_LEVEL=INFO

DB_NAME=$DB_NAME
DB_USER=$DB_USER
DB_PASSWORD=$DB_PASSWORD
DB_HOST=127.0.0.1

APPROVER_EMAILS=
MS_TENANT_ID=
MS_CLIENT_ID=
OUTLOOK_FOLDER=PO Decisions
TOKEN_CACHE_PATH=$STATE_DIR/msal_cache.json
EOF
    chmod 600 "$ENV_FILE"
    echo "wrote $ENV_FILE (fill in APPROVER_EMAILS, MS_TENANT_ID, MS_CLIENT_ID)"
else
    echo "$ENV_FILE already exists, leaving it untouched"
fi

echo "== caddy =="
sed "s/po\.example\.com/$DOMAIN/g" "$SCRIPT_DIR/Caddyfile" > /etc/caddy/Caddyfile
caddy validate --config /etc/caddy/Caddyfile --adapter caddyfile >/dev/null
systemctl enable caddy
systemctl restart caddy

echo "== systemd units =="
install -m 0644 "$SCRIPT_DIR/po-tracker.service" /etc/systemd/system/po-tracker.service
install -m 0644 "$SCRIPT_DIR/po-tracker-sync.service" /etc/systemd/system/po-tracker-sync.service
install -m 0644 "$SCRIPT_DIR/po-tracker-sync.timer" /etc/systemd/system/po-tracker-sync.timer
systemctl daemon-reload
systemctl enable po-tracker.service

echo "== firewall =="
ufw allow OpenSSH
ufw allow 80/tcp
ufw allow 443/tcp
ufw --force enable
# Oracle Cloud images ship an iptables ruleset that drops everything except SSH.
for port in 80 443; do
    iptables -C INPUT -p tcp --dport "$port" -j ACCEPT 2>/dev/null \
        || iptables -I INPUT 1 -m state --state NEW -p tcp --dport "$port" -j ACCEPT
done
netfilter-persistent save >/dev/null 2>&1 || true

echo
echo "Server prepared for https://$DOMAIN"
echo "Database password is in $PASSWORD_FILE"
echo "Next: sudo -u potracker bash -lc 'cd $APP_DIR && python3 -m venv .venv && .venv/bin/pip install -r requirements.txt'"
