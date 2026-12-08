# Deploying PO Tracker

Target: one small Ubuntu 24.04 server, PostgreSQL on the same box, gunicorn behind Caddy
(automatic HTTPS), WhiteNoise serving static files, a systemd timer syncing Outlook every 5 minutes.

```
Internet ──443──> Caddy (TLS, Let's Encrypt)
                     │ reverse_proxy 127.0.0.1:8001
                     ▼
                 gunicorn (3 workers) ──> Django ──> PostgreSQL (local, port 5432)
                                             └──> /var/lib/po-tracker/msal_cache.json
systemd timer (5 min) ──> manage.py sync_outlook ──> Microsoft Graph
```

Everything below is free apart from the domain name you already own.

---

## 0. Where to host, for free

| Option | Free? | Works for this app? |
|---|---|---|
| **Oracle Cloud Always Free** (ARM Ampere A1) | Free forever | **Yes** — real VM, public IP, custom domain, local Postgres, cron, persistent disk |
| Render / Railway / Fly free tiers | Free-ish | No — no persistent disk for the Outlook token, databases expire, cron costs extra, services sleep |
| PythonAnywhere free | Free | No — no custom domain, no arbitrary cron, MySQL only |
| This PC + Cloudflare Tunnel | Free | Works, but the PC must stay powered on and online |

**Recommendation: Oracle Cloud Always Free.** Two caveats to know up front:

- Oracle asks for a credit/debit card at sign-up for identity verification (Always Free resources are not charged).
- ARM capacity is sometimes unavailable in busy regions; if so, retry another availability domain or region.

The rest of this guide assumes that VM.

---

## 1. Create the VM

1. Sign in to <https://cloud.oracle.com> → **Compute → Instances → Create instance**.
2. Image: **Ubuntu 24.04** (aarch64). Shape: **VM.Standard.A1.Flex**, 2 OCPU / 12 GB is plenty
   (Always Free allows up to 4 OCPU / 24 GB).
3. Boot volume: 50 GB (Always Free includes 200 GB total).
4. Download the SSH key pair when prompted, then note the **public IP address**.

## 2. Open ports — two layers

**a) Oracle Security List** (Networking → VCN → Security Lists → default):
add ingress rules for TCP **80** and **443** from `0.0.0.0/0`. Port 22 is already open.

**b) The instance's own iptables** — Oracle images drop everything except SSH. `setup-server.sh`
adds and persists these rules for you; if you skip that script:

```bash
sudo iptables -I INPUT 1 -m state --state NEW -p tcp --dport 80 -j ACCEPT
sudo iptables -I INPUT 1 -m state --state NEW -p tcp --dport 443 -j ACCEPT
sudo netfilter-persistent save
```

## 3. Point your domain at it

At your DNS provider add an **A record**: `po.yourcompany.com` → the VM's public IP.
Check from your PC before continuing (must print the IP, not nothing):

```powershell
Resolve-DnsName po.yourcompany.com
```

Caddy can only get a certificate once this resolves.

## 4. Get the code onto the server

The GitHub repo is private, so use a **deploy key** (read-only, per-repository):

```bash
ssh ubuntu@<server-ip>
sudo -u potracker ssh-keygen -t ed25519 -N '' -f /srv/po_tracker/.ssh/id_ed25519
sudo cat /srv/po_tracker/.ssh/id_ed25519.pub
```

Paste that public key into GitHub → repo → **Settings → Deploy keys → Add deploy key**
(leave "Allow write access" unchecked). Then:

```bash
sudo -u potracker git clone git@github.com:peotechinitiative/kaid-po-tracker.git /srv/po_tracker
```

> Alternative without SSH keys: clone over HTTPS with a personal access token, then immediately
> `git remote set-url origin https://github.com/peotechinitiative/kaid-po-tracker.git` so the token
> isn't left in `.git/config`.

## 5. Provision the server

```bash
cd /srv/po_tracker
sudo bash deploy/setup-server.sh po.yourcompany.com
```

This installs Postgres, Caddy, git, ufw; creates the `potracker` user, the database and a random
password (saved in `/root/po-tracker-db-password`); writes `/etc/po-tracker.env` with a generated
`SECRET_KEY`; installs the systemd units; configures Caddy for your domain and opens the firewall.

## 6. Install dependencies and finish the settings

```bash
sudo -u potracker bash -lc 'cd /srv/po_tracker && python3 -m venv .venv && .venv/bin/pip install -r requirements.txt'
sudo nano /etc/po-tracker.env      # fill in APPROVER_EMAILS, MS_TENANT_ID, MS_CLIENT_ID
```

`requirements.txt` pulls in `pymupdf`, `pillow` and `rapidocr-onnxruntime` for document capture. The
OCR models ship inside the wheel, so nothing else needs installing — but note two server-side effects:

- **Memory**: each gunicorn worker loads the OCR models (about 250 MB) the first time someone captures
  a scan. On a 1 GB box, reduce the unit to `--workers 2` or let the captures happen on a single worker.
- **Time**: a scanned page takes roughly 5–12 seconds of CPU. The service unit already uses
  `--timeout 180` for that reason; do not lower it below 120 if you want scans to work.

Leave `DEBUG=0`. With `DEBUG=0` the session/CSRF cookies are `Secure` — the site **must** be opened
over `https://`, otherwise login silently fails.

## 7. Database, static files, start

```bash
sudo -u potracker bash -lc 'cd /srv/po_tracker && .venv/bin/python manage.py migrate --noinput'
sudo -u potracker bash -lc 'cd /srv/po_tracker && .venv/bin/python manage.py collectstatic --noinput'
sudo systemctl start po-tracker
curl -sS https://po.yourcompany.com/healthz/     # -> ok
```

Open `https://po.yourcompany.com/login/`. The certificate is issued on that first request
(watch `journalctl -u caddy -f` if it doesn't appear within a minute).

## 8. Move your existing data out of SQLite

On your Windows PC, from the project folder (this dumps users, POs, invoices, decisions, emails —
not sessions or permissions):

```powershell
.\.venv\Scripts\python.exe manage.py dumpdata --exclude contenttypes --exclude auth.permission --exclude sessions --indent 2 > po_data.json
scp po_data.json ubuntu@<server-ip>:/tmp/po_data.json
```

On the server:

```bash
sudo -u potracker bash -lc 'cd /srv/po_tracker && .venv/bin/python manage.py loaddata /tmp/po_data.json'
rm /tmp/po_data.json
```

`loaddata` refuses rows that already exist, so do this **before** anyone starts entering data on the
new site. Existing logins keep working (password hashes are included).

## 9. Connect Outlook on the server

The delegated token belongs to the server, so sign in once there:

```bash
sudo -u potracker bash -lc 'cd /srv/po_tracker && .venv/bin/python manage.py outlook_login'
```

It prints a Microsoft device-code URL and code — open it, sign in with the mailbox account, approve.
The token is cached in `/var/lib/po-tracker/msal_cache.json` (mode 600).

Then enable the 5-minute sync:

```bash
sudo systemctl enable --now po-tracker-sync.timer
sudo systemctl list-timers po-tracker-sync.timer
journalctl -u po-tracker-sync.service -n 20   # after the first run
```

## 10. Backups

```bash
sudo install -m 0755 /srv/po_tracker/deploy/backup.sh /usr/local/bin/po-tracker-backup
sudo crontab -e
# add:
17 2 * * * /usr/local/bin/po-tracker-backup >> /var/log/po-tracker-backup.log 2>&1
```

Dumps land in `/var/backups/po-tracker` (kept 14 days). Copy them off the server periodically
(the database is the only thing that isn't reproducible from Git).

Restore:

```bash
sudo systemctl stop po-tracker
sudo -u postgres dropdb po_tracker && sudo -u postgres createdb -O po_tracker po_tracker
sudo -u postgres pg_restore -d po_tracker /var/backups/po-tracker/po_tracker-YYYY-MM-DD-HHMM.dump
sudo systemctl start po-tracker
```

## 11. Shipping updates

```powershell
git add -A; git commit -m "message"; git push
```

```bash
sudo -u potracker bash /srv/po_tracker/deploy/deploy.sh
```

`deploy.sh` pulls, installs requirements, migrates, rebuilds static files, restarts, then calls
`/healthz/`.

---

## Troubleshooting

| Symptom | Cause / fix |
|---|---|
| 502 Bad Gateway | gunicorn down: `journalctl -u po-tracker -n 50`. Usually a settings/env typo. |
| `DisallowedHost` / 400 | `ALLOWED_HOSTS` in `/etc/po-tracker.env` doesn't match the domain; restart the service. |
| Login bounces back to /login/ | Site opened over `http://` while cookies are `Secure`, or `CSRF_TRUSTED_ORIGINS` missing the `https://` origin. |
| Caddy can't get a certificate | DNS not pointing at the VM, or port 80 still blocked by the Oracle Security List. |
| Login page loads unstyled | `collectstatic` not run, or `STATIC_ROOT` empty. |
| Sync exits non-zero | Not signed in: run `outlook_login`. Check `journalctl -u po-tracker-sync`. |
| Everything dies after a reboot | `systemctl is-enabled po-tracker` should say `enabled`. |

## Security notes

- Postgres listens on localhost only; the app connects with a dedicated role.
- `SECRET_KEY`, database password and the MSAL token cache never enter Git.
- `DEBUG=0` + HSTS + secure cookies + `X-Frame-Options: DENY` are on by default in production.
- Give each person their own login in `/admin/`; staff users can over-invoice and delete invoices.
- Oracle may reclaim Always Free instances that stay idle for a week — point a free uptime monitor
  (e.g. UptimeRobot) at `https://po.yourcompany.com/healthz/` to keep it clearly in use.
