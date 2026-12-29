# Tinat Telegram Bot

This bot collects a user's selected package, verified phone number, name, and payment details, sends the purchase to an admin for payment verification, and then lets a support operator assign exactly one unused voucher from the correct package.

## What it does

- Shows an intro and package chooser from `/start`
- Only members of the channel can use it. Others see a join button first; the package chosen in the app is kept until they have joined
- Never requires a Telegram username — the Telegram numeric user ID is the primary identity
- Collects the phone number via Telegram's official contact-sharing button (a typed number or someone else's contact is refused)
- Asks only for the name of the person who paid and the payment SMS (or the receipt link). The app shows where to pay, the bot does not. The transaction ID is read from the SMS or link when it is there and is never asked for
- Shows the admin the sender, amount and receipt link read from the SMS (the whole SMS when one of them is missing) and asks whether the payment arrived, with "Yes, I got it" / "No, I did not" buttons
- Approving a payment immediately creates a voucher and sends it to the buyer
- Warns the admin when a payment was already used or the SMS holds a strange link, and refuses to approve the same payment twice
- University: department, then semester, then up to seven courses (`courses.json`, 150 ETB each and cheaper together; courses in `empty_courses.json` have no lessons in the downloadable app yet and are not sold; clear the file when the signed 4.7 app, which has lessons for all of them, is the download), as in the app. Exit exam: department, then the list of its courses (`exit_courses.json`); the order names the department
- The Android app opens the bot with the chosen package and language in the link: `t.me/<bot>?start=<productId>-<language>` (`university_` is written `u_`, because Telegram allows 64 characters). Nothing is stored for it
- Rejected payments are marked rejected and never issue a voucher
- `/myaccess` shows every unused code, but only to members of the channel
- The buyer's phone number and code arrive hidden. One tap on a button shows the value, a second tap on the same button copies it
- Support can still assign a voucher to already-approved purchases that missed one (`/pending` or the Assign buttons)
- Exports purchases to `.xlsx` files (one per package and one with the totals) with phone number, voucher code, voucher status, assigned time, and redeemed time
- Serves the redemption and activation API for the app (see [docs/voucher-redemption-contract.md](docs/voucher-redemption-contract.md))

## Flow

1. User sends `/start` and picks a package.
2. Bot asks the user to share their phone number via Telegram's contact-sharing button.
3. Bot asks for the full name of the person who paid, then for the payment SMS or the receipt link.
4. The purchase (Telegram user ID, phone, username if present, package, payment details) is sent to the admin.
5. Admin verifies the payment and presses "Yes, I got it" or "No, I did not".
6. Rejected → the payment is marked rejected, no voucher is issued.
7. Approved → the bot creates a random one-time code, records who owns it, and sends it to the buyer. Someone who left the channel has to join again first. The bot must be an administrator of that channel to check membership.
8. The user opens the study app (a Telegram Mini App), which sends `initData` + the voucher code to this bot's API.
9. The server verifies the Telegram identity, ownership, payment approval, and voucher state, atomically marks the voucher `REDEEMED`, stores the entitlement, and unlocks the package.

## Setup (run locally)

The bot can run on your own machine in **long-polling mode** (no public URL
or webhook needed).

1. Install Python 3.11+ and run `pip install -r requirements.txt`.
2. Copy `.env.example` to `.env` and fill in the values
   (`TELEGRAM_BOT_TOKEN` or `BOT_TOKEN`, `ADMIN_CHAT_ID`, `SUPPORT_CHAT_ID`).
3. Start the bot (Flask redeem API + long polling together):
   `python run_local.py`
4. Open the bot in Telegram and send `/start`.

Stop it anytime with `Ctrl+C`. The bot state (users, vouchers, entitlements)
lives in `data/`.

## Hosting on Railway

Railway deploys the repo with Nixpacks (it reads the `Procfile`). The app
binds to `0.0.0.0:$PORT`, which is what Railway expects.

1. Create a new Railway project and pick **Deploy from GitHub** (the
   `ananyatroll/tinat-app-bot-` repo).
2. Set these service environment variables:
   - `TELEGRAM_BOT_TOKEN` (or `BOT_TOKEN`)
   - `ADMIN_CHAT_ID`
   - `SUPPORT_CHAT_ID`
3. **Persist the data (important):** Railway's filesystem is wiped on every
   redeploy, so the bot's state in `data/` would be lost. Add a **Volume**
   to the service (mount path `/data`) and set `DATA_DIR=/data`. That keeps
   `users.json`, `vouchers.json` and `entitlements.json` across restarts.
   Without the volume, every redeploy starts the bot fresh.
4. Deploy. Long polling starts automatically; no webhook or public URL is
   needed. You can check it with the `/health` endpoint on the generated
   Railway URL.

Notes:

- The previous PythonAnywhere webhook was removed via `deleteWebhook`, so
  polling won't hit a 409 conflict.
- `wsgi.py` still exists for PythonAnywhere reference but no longer registers
  the webhook.

## Environment variables

- `COC_ON_SALE`: on by default, selling COC (Medicine, Dental Medicine, Pharmacy, Anaesthesia and Law, 300 ETB each, the fields with lessons in the app 4.7 content, where `COC_ON_SALE` in `ProductCatalog.kt` is also `true`). Set it to `false` to stop. Do not deploy this to buyers until the signed 4.7 app is the download: students still get the signed 4.6 app, which has no COC
- `BOT_TOKEN`: your Telegram bot token from BotFather
- `ADMIN_CHAT_ID`: your Telegram numeric user ID or group chat ID that should receive approval requests
- `SUPPORT_CHAT_ID`: Telegram numeric user ID of the support operator who assigns vouchers. Leave empty to let the admin act as support too. The support account must press `/start` on the bot first.
- `PACKAGES_JSON`: optional starting package list. Once a price or package is changed in Telegram, the saved list is used instead
- `VOUCHERS_FILE`: optional JSON file for voucher assignments, defaults to `data/vouchers.json`
- `USERS_FILE`: optional JSON file for purchases and user identity, defaults to `data/users.json`
- `ENTITLEMENTS_FILE`: optional JSON file for entitlements created on redemption, defaults to `data/entitlements.json`
- `REDEEM_API_PORT`: port for the local redemption API, defaults to `8787`
- `REDEEM_RATE_LIMIT_MAX` / `REDEEM_RATE_LIMIT_WINDOW_MS`: anti-guessing limits on the redeem endpoint

Example `PACKAGES_JSON`:

```json
[
	{"key":"euee-prep","label":"ESSLCE Prep (EUEE)","priceCents":30000,"currency":"ETB","phrasePool":"euee-prep"},
	{"key":"freshman","label":"Freshman","priceCents":30000,"currency":"ETB","phrasePool":"freshman"},
	{"key":"uat","label":"UAT","priceCents":30000,"currency":"ETB","phrasePool":"uat"},
	{"key":"university-department","label":"University Department","priceCents":30000,"currency":"ETB","phrasePool":"university-department"},
	{"key":"exit-exam","label":"Exit Exam","priceCents":30000,"currency":"ETB","phrasePool":"exit-exam"}
]
```

## Roles

- **Admin** (from `ADMIN_CHAT_ID`): verifies payments and approves/rejects purchases.
- **Support** (from `SUPPORT_CHAT_ID`): sees approved purchases waiting for vouchers (`/pending`) and assigns one unused code from the correct package.
- **Users**: buyers. They are identified by their Telegram numeric user ID, never by username.

## Notes

- Voucher codes are created at random when a payment is approved. To hand out
  your own codes instead, send `/addvouchers <package> CODE1 CODE2 ...` to the
  bot; those are used first.
- Up to 8 people are served at the same time. The data files are kept in memory
  between changes, so only one copy of the bot may use a data folder.
- The lists in `phrases/` are no longer used, because anyone who has seen this
  repository knows them. Never put codes in the repository.
- Run the tests with `python -m unittest test_architecture test_fixes`.
- See [docs/voucher-redemption-contract.md](docs/voucher-redemption-contract.md) for the redemption API contract and voucher lifecycle.
- To test redemption locally, POST to `http://127.0.0.1:5000/api/v1/vouchers/redeem` with a valid Telegram Mini App `initData` and a voucher code.
