# PO Tracker (standalone)

Tracks purchase orders, their invoices and approve/decline decisions. Reads approval emails from
Outlook (Microsoft 365) through Microsoft Graph. No AI service, no third-party platform.

Used amount = the invoices captured in the app only (net + VAT as calculated by IHS). The old
tracker sheet's amount used and balance are kept for reference but are not used in the calculation,
so uploading all the invoices gives the actual used and balance. Balance = PO value - used. Both are
always calculated, never typed. Each invoice reduces the balance until the PO is exhausted.

> Status: running locally. The web app, Excel export/import, Add PO page and invoice tracking are in use;
> the email reader and sheet importer have passing tests (`python -m unittest tracker.tests_mailparse`,
> plus `python manage.py test tracker` for the views).

## 1. Install
```
python3 -m venv .venv && . .venv/bin/activate
pip install -r requirements.txt
cp .env.example .env     # fill in, then: set -a; . ./.env; set +a
python manage.py makemigrations tracker
python manage.py migrate
python manage.py createsuperuser
python manage.py import_xlsx "/path/to/RFI-GEM-RMS_PO_tracker.xlsx"   # optional: or use the Import page
python manage.py runserver
```
Add team members in /admin/ (Users). Staff users may add invoices that go over a PO's value, delete
invoices and permanently delete an archived PO; other users are blocked from over-invoicing and from
permanent deletion. Any signed-in user can archive or restore a PO.

## 1b. Using the tracker
- **Add PO** (`/po/add/`, also linked from the toolbar): create a purchase order without opening the
  admin screen. Opening used is the amount already spent before invoices were tracked here; used and
  balance are always calculated.
- **Export to Excel**: the button on the purchase-order list downloads the currently filtered list as an
  `.xlsx` workbook (PO details, amounts, status, date, note and a live-PO totals row).
- **Import** (staff only, `/import/`): upload an existing tracker workbook — `.xlsx`, `.xlsm`, legacy
  `.xls`, or a `.csv` export — preview the parsed rows, then confirm. PO numbers already in the tracker
  are skipped; parsing problems are listed before you commit. The `import_xlsx` management command still
  works as a CLI fallback.
- **Capture** (`/capture/`): drop in an invoice or purchase order — PDF, a scan/photo (JPG/PNG), or an
  Excel/CSV file. The app reads it and previews what it found: if the PO is already in the tracker the
  invoice is attached to it; if the PO is unknown it is created first. Nothing is saved until you press
  Confirm, because OCR can misread a digit. Fields are matched by their printed label (invoice number,
  date, PO number, net/subtotal, VAT/tax, total), in any order, so a layout from another supplier still
  imports; any field that cannot be found is left blank and marked "not found in this document" in the
  preview. Site rows are attached only when a site table is actually detected (site id column plus an
  amount); otherwise the invoice is saved with totals only and sites can be added on the invoice page.
  Scanned PDFs are read with OCR built into the app (ONNX models inside the `rapidocr-onnxruntime` wheel —
  no Tesseract or system install), roughly 5–12 s per page.
  Each invoice records the file name and a SHA-256 of the document, so the same file is flagged if it is
  uploaded twice. A second invoice is also skipped when its number is already on the PO, or when it covers
  exactly the same set of sites as an invoice already on that PO — the preview says so before you confirm.
  Duplicate checks include archived POs, so an invoice already recorded before a PO was archived is still
  caught.
- **Invoice sites and expenses**: an IHS invoice lists one row per site. Capture rebuilds that sideways
  table from the scan and saves each row (IHS site id, customer, confirmation id, tech, allocation and RFI
  dates, audit/class, PO number, entity, PO qty, invoice number, currency, net amount, access ref, TQM
  feedback). Click a PO, then an invoice, to see its sites and what has been spent on each. Click a site to
  edit its amount, dates and narration, and to add any number of expense lines (labour, transport, access,
  materials). The invoice page shows allocated vs invoice net, total expenses and margin; a missing site
  stands out as "left to allocate" rather than being silently lost. Add a site manually from the invoice
  page if a scan row was unreadable.
- **Archive instead of delete**: the Archive button on a PO soft-deletes it — invoices, sites and expenses
  are kept, but it disappears from the dashboard, search, export and totals. The **Archive** page
  (`/archive/`) lists archived POs with who archived them and when; **Restore** brings one back exactly as
  it was. **Delete for good** is available there to staff only and needs the PO number typed to confirm;
  it removes the PO and cascades to its invoices, sites and expenses.
- **Install as an app (PWA)**: open the site in Chrome/Edge and click the install icon in the address bar,
  or on Android/iOS use the browser menu → "Add to Home screen". It launches full-screen with the KAID
  icon, and static files are cached so the shell opens instantly. PO data is never cached — it always
  comes from the server, so a shared device can't show one user's data to another. Offline shows a
  branded "You're offline" page instead of a browser error.

  The service worker is served from `/sw.js` (root scope) and its cache name comes from
  `APP_VERSION` in `config/settings.py` — **bump that value when you deploy** so clients drop stale
  assets. Install prompts only appear over HTTPS (or localhost).

## 1c. Phone access, one click (Windows)
Double-click **`start-phone.bat`** in the project folder. It:

1. stops any server or tunnel left over from the previous run,
2. applies migrations and rebuilds static files,
3. starts Django on `127.0.0.1:8000` and a Cloudflare **quick tunnel**,
4. waits until both answer, then prints the phone URL, copies it to the clipboard,
   saves it in `.run\phone-url.txt` and opens it in your browser.

Keep the window open while you use the phone, then press **Q** to stop both. If the
window is closed by mistake, run **`stop-phone.bat`** to clear the leftover processes.

Two things to know:

- A quick tunnel is account-less, so **the URL changes every time you start**. The
  printed link is the current one; an older link stops working. The tunnel is also
  **public** — anyone holding the link sees the login page, so treat it like a password.
- Add `-DebugMode` (`start-phone.bat -DebugMode`) if you need Django's detailed error
  pages while debugging. Leave it off for everyday use.

For a link that never changes and is not public, use Tailscale instead: install the app
on the PC and phone, sign in to the same tailnet, then open
`http://<tailscale-ip-of-pc>:8000`. `tailscale serve --bg 8000` gives the HTTPS form
(`https://<machine>.<tailnet>.ts.net`) once Serve is enabled for the tailnet in the
admin console; HTTPS is also what allows "Add to Home screen" to install as an app.

`cloudflared` must be installed once: `winget install --id Cloudflare.cloudflared`.

## 2. Connect Outlook (company mailbox)
Ask your IT admin (or do it yourself if you have rights) to create an app registration in Microsoft Entra:
1. App registrations > New. Name "PO Tracker". Single tenant.
2. Authentication > Advanced settings > **Allow public client flows = Yes**.
3. API permissions > Microsoft Graph > Delegated > **Mail.Read** (read only). Grant admin consent if required.
4. Copy the Application (client) ID and Directory (tenant) ID into `.env` as MS_CLIENT_ID, MS_TENANT_ID.

Suggested wording for IT: "Please register an internal app that reads mail from one mailbox, delegated
Mail.Read only, so purchase-order approval emails can be logged. It cannot send, change or delete mail."

Then, in Outlook, make a rule that moves PO approval/decline emails into a folder named like OUTLOOK_FOLDER.
Sign in once on the server: `python manage.py outlook_login` (follow the printed code instructions).
Test: `python manage.py sync_outlook --days 7`. Then schedule it:
`*/3 * * * * cd /srv/po_tracker && .venv/bin/python manage.py sync_outlook >> sync.log 2>&1`

## 3. How decisions are applied
- Email stored only if it mentions a PO number. Quoted older messages in a thread are ignored.
- "Please approve", "pending approval", "awaiting approval" are never treated as decisions.
- Applied automatically ONLY when: sender is in APPROVER_EMAILS, the decision word is in the same sentence as
  the PO number, the PO is currently Pending, and the email does not contradict itself.
- Everything else goes to **Email review**, where a person clicks Apply or Ignore.
- Each decision is kept as history with the evidence sentence and a link back to the email.

## 4. Deployment
See **[deploy/README.md](deploy/README.md)** for the full runbook: free Ubuntu VM (Oracle Cloud
Always Free), PostgreSQL, gunicorn under systemd, Caddy for automatic HTTPS, WhiteNoise for static
files, a 5-minute Outlook sync timer, nightly `pg_dump` backups, and how to move existing data from
`db.sqlite3`.

```bash
sudo bash deploy/setup-server.sh po.example.com        # one-time provisioning
sudo -u potracker bash /srv/po_tracker/deploy/deploy.sh  # each release
```
