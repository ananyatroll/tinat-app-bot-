# Run Tinat Bot FREE forever - PythonAnywhere Beginner (no credit card)

Chosen host: **PythonAnywhere free Beginner account**, webhook mode.
Why: the bot already has a Flask webhook (`/telegram-webhook`), a redeem
API and JSON state in `data/`. PythonAnywhere free gives 1 always-loaded
web app at `https://<username>.pythonanywhere.com`, 512 MB persistent
disk (state survives restarts), no card, no expiry of the account.
`api.telegram.org` is on the free-account internet allowlist.

Rejected: Render free (sleeps after 15 min, disk wiped on restart -
vouchers/users would be lost), Hugging Face Spaces (Docker Spaces now
need paid PRO, disk not persistent), Cloudflare Workers (full rewrite,
no filesystem), GitHub Actions (cannot receive webhooks), Oracle/Google
free VMs (card verification).

Limits to know:
- Web app stops after **1 month unless you click renew** (free, 1 click).
  Set a monthly phone reminder: "Renew PythonAnywhere bot".
- 1 web worker: requests queue, fine at this bot's scale.
- Outbound internet only to allowlisted sites (Telegram is allowed;
  CBE/Telebirr receipt links are only stored, not fetched, so fine).
- No scheduled tasks on new free accounts - not needed, webhook mode.

## Steps only you can do (about 15 minutes)

1. Create a free account at https://www.pythonanywhere.com (Beginner,
   $0, no card). Pick a username - it becomes your bot URL.
2. Open a Bash console (Consoles tab) and run:
   ```
   git clone https://github.com/ananyatroll/tinat-app-bot-.git
   cd tinat-app-bot-
   pip3.11 install --user -r requirements.txt
   cp .env.example .env
   nano .env
   ```
   In `.env` set: `BOT_TOKEN` (from BotFather), `ADMIN_CHAT_ID`,
   `SUPPORT_CHAT_ID`, `PA_USERNAME=<your username>`. Leave
   `DATA_DIR=./data`. Save with Ctrl+O, Enter, Ctrl+X.
3. Web tab -> Add a new web app -> Manual configuration -> Python 3.11.
4. In the Web tab, click the WSGI configuration file link and replace
   its whole contents with the contents of `wsgi.py` from this repo.
5. Still in Web tab: set Virtualenv to none needed (user packages),
   then click the green **Reload** button.
6. Check health: open `https://<username>.pythonanywhere.com/health`
   in a browser - should show `{"ok": true, ...}`.
7. The webhook registers itself on first load (wsgi.py calls
   `register_webhook()`). Verify: message your bot `/start` on Telegram.
   If no reply, check Web tab -> Error log.
8. Point the Android app redeem API base URL to
   `https://<username>.pythonanywhere.com`.

## Monthly renewal (important)

Every month PythonAnywhere emails you and the Web tab shows a
"Run until 1 month from today" / renew button. Click it, then Reload.
If you miss it, the bot stops until you click - no data is lost.

## Backup of data/ (do weekly)

State lives in `~/tinat-app-bot-/data/` (users, vouchers, entitlements,
purchases, packages, tokens). In a Bash console:
```
cd ~/tinat-app-bot- && zip -r ~/tinat-backup-$(date +%F).zip data
```
Then Files tab -> download the zip to your phone/computer. To restore,
unzip it back into the repo folder and Reload the web app.

## Updating the bot

```
cd ~/tinat-app-bot- && git pull
```
Then Web tab -> Reload. `data/` and `.env` are gitignored, never lost.

## If Telegram calls fail with 403 "not in whitelist" (seen Dec 2026)

`api.telegram.org` IS on the PythonAnywhere free allowlist
(pythonanywhere.com/whitelist, checked 26 Dec 2026), and so is
`*.workers.dev`. A 403 usually means the web worker is not using the
free-account proxy: consoles get `http_proxy` from the environment,
web workers often do not. `wsgi.py` in this repo now sets
`http://proxy.server:3128` before importing the app. Fix order:

1. `git pull` in a Bash console, re-copy `wsgi.py` into the Web tab
   WSGI file, Reload, message the bot `/start`. This alone may fix it.
2. Still 403: deploy the free Cloudflare Worker relay
   (`cloudflare-relay/worker.js`, instructions in that file, no card,
   100k requests/day). Set `TELEGRAM_API_BASE` and
   `TELEGRAM_RELAY_SECRET` in `.env`, Reload. The bot then calls
   `*.workers.dev` (allowlisted) and the Worker forwards to Telegram.
   The secret header stops anyone else using your relay.
3. Still stuck: ask PythonAnywhere to check the allowlist via
   help.pythonanywhere.com "403 Forbidden errors" page / forum.
   Note staff said Nov 2026 Telegram on free accounts is not
   guaranteed, so the relay is the reliable free path.

Other free no-card hosts checked Dec 2026, all worse for this bot:
alwaysdata free (1 GB, persistent, but terms ban for-profit use -
this bot sells packages), serv00 (FreeBSD shared, 3 GB, account
deleted after 90 days no login), Koyeb (new accounts must buy Pro
$29 since Feb 2026), Render free (sleeps, disk wiped - would need
state moved to an external DB), Railway free ($5/month usage, disk
not persistent without volume).
