#!/usr/bin/env bash
# Nightly PostgreSQL backup, the app's only real data.
# Install as /usr/local/bin/po-tracker-backup and run from root's crontab:
#   17 2 * * * /usr/local/bin/po-tracker-backup >> /var/log/po-tracker-backup.log 2>&1
set -euo pipefail

DB_NAME=po_tracker
DEST=/var/backups/po-tracker
KEEP_DAYS=14

mkdir -p "$DEST"
STAMP=$(date +%F-%H%M)
FILE="$DEST/po_tracker-$STAMP.dump"

sudo -u postgres pg_dump -Fc "$DB_NAME" > "$FILE"
chmod 640 "$FILE"
find "$DEST" -name 'po_tracker-*.dump' -mtime +"$KEEP_DAYS" -delete

echo "backup written: $FILE ($(du -h "$FILE" | cut -f1))"
