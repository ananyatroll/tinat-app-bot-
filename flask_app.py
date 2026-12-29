"""
Tinat Telegram bot - Python/Flask migration for PythonAnywhere Free Tier.

The bot runs entirely inside the request/response cycle of a Flask web worker.
Telegram is configured in webhook mode and POSTs every update to
https://<username>.pythonanywhere.com/telegram-webhook

Feature parity with the current Node.js bot:
   - /start package chooser (ESSLCE Prep, Remedial, Freshman, UAT, University Department, Exit Exam)
  - state machine: package -> phone (verified via Telegram contact share) ->
    payment method (CBE/Telebirr) -> name -> transaction link -> transaction ID
  - admin approval with Approve / Reject inline buttons
  - Approve immediately reserves one unused voucher from the correct package
    pool and sends the phrase to the buyer; Reject marks the payment rejected
  - support role (/pending or the Assign buttons) for assigning vouchers to
    already-approved purchases that are missing one
  - voucher assignment tracked in data/vouchers.json with owner / phone /
    transaction / assigned-by audit fields
  - Excel export of approved requests (one sheet per package) sent to the admin
  - redemption API that verifies Telegram Mini App initData, voucher ownership,
    payment approval and voucher state, then atomically marks the voucher
    REDEEMED and writes the entitlement to data/entitlements.json
"""

import base64
import copy
import hashlib
import hmac
import json
import logging
import os
import re
import secrets
import shutil
import threading
import time
import zlib
from contextlib import contextmanager
from datetime import datetime, timedelta, timezone
from urllib.parse import parse_qsl

import requests
from flask import Flask, jsonify, request
from openpyxl import Workbook
from openpyxl.styles import Font

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# ---------------------------------------------------------------------------
# Configuration / environment
# ---------------------------------------------------------------------------


def _load_dotenv(path=None):
    """Tiny .env loader (no extra dependency) so local testing works with
    the existing .env file. Real env vars always win."""
    path = path or os.path.join(BASE_DIR, '.env')
    try:
        with open(path, 'r', encoding='utf-8') as fh:
            for line in fh:
                line = line.strip()
                if not line or line.startswith('#') or '=' not in line:
                    continue
                key, _, value = line.partition('=')
                key = key.strip()
                value = value.strip().strip('"').strip("'")
                if key and key not in os.environ:
                    os.environ[key] = value
    except OSError:
        pass


def _abs_path(value, default):
    """Resolve a possibly-relative configured path against BASE_DIR so the
    app works regardless of the process working directory (important on
    PythonAnywhere, where the WSGI working directory is configurable)."""
    value = (value or '').strip() or default
    if not os.path.isabs(value):
        value = os.path.join(BASE_DIR, value)
    return os.path.normpath(value)


_load_dotenv()

TELEGRAM_BOT_TOKEN = os.environ.get('TELEGRAM_BOT_TOKEN') or os.environ.get('BOT_TOKEN', '')
# Base for Bot API calls. Default is Telegram directly. On hosts whose
# outbound allowlist blocks api.telegram.org (PythonAnywhere free proxy
# returning 403), point this at the Cloudflare Worker relay in
# cloudflare-relay/worker.js, e.g.
# TELEGRAM_API_BASE=https://tinat-relay.<account>.workers.dev
# (.workers.dev is on the PythonAnywhere free allowlist.) The relay
# requires the shared secret header below, so it is not an open proxy.
TELEGRAM_API_BASE = (os.environ.get('TELEGRAM_API_BASE')
                     or 'https://api.telegram.org').rstrip('/')
TELEGRAM_RELAY_SECRET = os.environ.get('TELEGRAM_RELAY_SECRET', '')
ADMIN_CHAT_ID = os.environ.get('ADMIN_CHAT_ID', '')
SUPPORT_CHAT_ID = os.environ.get('SUPPORT_CHAT_ID') or ADMIN_CHAT_ID or ''
DATA_DIR = _abs_path(os.environ.get('DATA_DIR'), os.path.join(BASE_DIR, 'data'))
EXPORTS_DIR = _abs_path(os.environ.get('EXPORTS_DIR'), os.path.join(BASE_DIR, 'exports'))
USERS_FILE = _abs_path(os.environ.get('USERS_FILE'), os.path.join(DATA_DIR, 'users.json'))
VOUCHERS_FILE = _abs_path(os.environ.get('VOUCHERS_FILE'), os.path.join(DATA_DIR, 'vouchers.json'))
ENTITLEMENTS_FILE = _abs_path(os.environ.get('ENTITLEMENTS_FILE'), os.path.join(DATA_DIR, 'entitlements.json'))
PROCESSED_UPDATES_FILE = _abs_path(os.environ.get('PROCESSED_UPDATES_FILE'), os.path.join(DATA_DIR, 'processed_updates.json'))
MAX_RECENT_UPDATES = 500
UPDATE_DEDUPE_TTL_SECONDS = 60 * 60 * 24

REDEEM_RATE_LIMIT_MAX = int(os.environ.get('REDEEM_RATE_LIMIT_MAX', '5'))
REDEEM_RATE_LIMIT_WINDOW_MS = int(os.environ.get('REDEEM_RATE_LIMIT_WINDOW_MS', str(10 * 60 * 1000)))
INIT_DATA_MAX_AGE_SECONDS = int(os.environ.get('INIT_DATA_MAX_AGE_SECONDS', str(24 * 60 * 60)))
AUTH_TOKEN_TTL_SECONDS = int(os.environ.get('AUTH_TOKEN_TTL_SECONDS', str(24 * 60 * 60)))
AUTH_TOKENS_FILE = _abs_path(os.environ.get('AUTH_TOKENS_FILE'), os.path.join(DATA_DIR, 'auth_tokens.json'))

ACCESS_TOKENS_FILE = _abs_path(os.environ.get('ACCESS_TOKENS_FILE'), os.path.join(DATA_DIR, 'access_tokens.json'))
ACCESS_TOKEN_TTL_SECONDS = int(os.environ.get('ACCESS_TOKEN_TTL_SECONDS', str(365 * 24 * 60 * 60)))
ANDROID_RATE_LIMIT_MAX = int(os.environ.get('ANDROID_RATE_LIMIT_MAX', str(REDEEM_RATE_LIMIT_MAX)))
# Many students share one mobile-network IP, so this limit is much looser than the per-phone one.
ANDROID_IP_RATE_LIMIT_MAX = int(os.environ.get('ANDROID_IP_RATE_LIMIT_MAX', '60'))
# COC has no lessons in the app yet. Set COC_ON_SALE=true once it does.
COC_ON_SALE = os.environ.get('COC_ON_SALE', '').strip().lower() == 'true'
ANDROID_RATE_LIMIT_WINDOW_MS = int(os.environ.get('ANDROID_RATE_LIMIT_WINDOW_MS', str(REDEEM_RATE_LIMIT_WINDOW_MS)))

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s %(levelname)s %(name)s: %(message)s',
)
logger = logging.getLogger('tinat-bot')

if not TELEGRAM_BOT_TOKEN:
    logger.warning('TELEGRAM_BOT_TOKEN is not set. The bot will not process messages.')
if not ADMIN_CHAT_ID:
    logger.warning('ADMIN_CHAT_ID is not set. The approval flow will not work.')


def _prepare_data_dir():
    """Validate the persistent data directory at startup.

    Logs the resolved DATA_DIR and its writability, and refuses to start
    when an explicitly-configured directory outside the project (for example
    Railway's volume at /data) is missing or not writable. It never
    auto-creates a mount point: doing so would silently persist to ephemeral
    storage and lose data on the next redeploy. The project-local default
    (BASE_DIR/data) is created lazily for development and tests.

    This is intentionally strict when DATA_DIR comes from the environment:
    a missing /data means the volume is not actually mounted, and the app
    must surface that instead of quietly running on throwaway storage.
    """
    inside_project = os.path.normpath(DATA_DIR).startswith(
        os.path.normpath(BASE_DIR) + os.sep)

    if os.path.isdir(DATA_DIR):
        probe = os.path.join(DATA_DIR, '.write-test')
        try:
            with open(probe, 'w', encoding='utf-8') as fh:
                fh.write('ok')
            try:
                os.remove(probe)
            except OSError:
                pass
        except OSError as exc:
            raise RuntimeError(
                'DATA_DIR %r is configured but not writable: %s' % (DATA_DIR, exc))
        logger.info('DATA_DIR: %s (writable)', DATA_DIR)
        return

    if not inside_project:
        raise RuntimeError(
            'DATA_DIR %r is configured but the directory does not exist. '
            'On Railway this means the persistent volume is not mounted at '
            'that path. The app will NOT fall back to ephemeral storage; '
            'mount the volume (or fix DATA_DIR) and restart.' % DATA_DIR)

    try:
        os.makedirs(DATA_DIR, exist_ok=True)
    except OSError as exc:
        raise RuntimeError('Cannot create DATA_DIR %r: %s' % (DATA_DIR, exc))
    logger.info('DATA_DIR: %s (created)', DATA_DIR)


_prepare_data_dir()

for _storage_label, _storage_path in (
        ('users', USERS_FILE),
        ('vouchers', VOUCHERS_FILE),
        ('entitlements', ENTITLEMENTS_FILE),
        ('processed_updates', PROCESSED_UPDATES_FILE),
        ('auth_tokens', AUTH_TOKENS_FILE),
        ('access_tokens', ACCESS_TOKENS_FILE)):
    logger.info('Storage file %s: %s', _storage_label, _storage_path)


# ---------------------------------------------------------------------------
# Proof of payment
# ---------------------------------------------------------------------------
# The app shows where to pay. Here the buyer only sends the payment SMS (or the receipt link).

PAYMENT_LABELS = {'cbe': 'Commercial Bank of Ethiopia (CBE)', 'telebirr': 'Telebirr'}

PAYMENT_LINK_PATTERNS = {
    # The bank sends two kinds of links; only the second one contains the transaction ID.
    'cbe': re.compile(r'^https://(mbreciept\.cbe\.com\.et/\S+|apps\.cbe\.com\.et(:\d+)?/\S*[?&]id=FT\S+)', re.IGNORECASE),
    'telebirr': re.compile(r'^https://transactioninfo\.ethiotelecom\.et/receipt/\S+', re.IGNORECASE),
}

LINK_IN_TEXT = re.compile(r'https?://\S+', re.IGNORECASE)
CBE_ID = re.compile(r'(?<![A-Z0-9])FT\d{4}[A-Z0-9]{6}', re.IGNORECASE)  # in links the end of the account number follows
TELEBIRR_ID = re.compile(r'(?<![A-Z0-9])(?!ETB|FT\d)(?=[A-Z]*\d)[A-Z]{2}[A-Z0-9]{8}(?![A-Z0-9])')
MAX_PROOF_LENGTH = 2000


def _receipt_link(text):
    """(method, link) of the first CBE or Telebirr receipt link in the text."""
    for word in LINK_IN_TEXT.findall(text):
        link = re.sub(r'^http:', 'https:', word.rstrip('.,;)'), flags=re.IGNORECASE)
        for method, pattern in PAYMENT_LINK_PATTERNS.items():
            if pattern.match(link):
                return method, link
    return None, None


def _only_id(pattern, text):
    """An ID that is not certain must not block another buyer, so two different ones count as none."""
    found = {match.upper() for match in pattern.findall(text)}
    return found.pop() if len(found) == 1 else None


def read_payment_proof(text):
    """What a payment SMS or a receipt link says, or None when the text is neither.

    The buyer is never asked for the transaction ID. It is read here, when it is
    there, so that one payment cannot buy two codes.
    """
    text = str(text or '').strip()[:MAX_PROOF_LENGTH]
    method, link = _receipt_link(text)
    words = LINK_IN_TEXT.sub(' ', text).strip()
    is_message = len(words) >= 30 and sum(ch.isdigit() for ch in words) >= 3
    if not link and not is_message:
        return None
    if method == 'telebirr':
        tail = re.split(r'[/?#]', link.split('/receipt/', 1)[-1])[0].upper()
        txid = tail if TELEBIRR_ID.fullmatch(tail) else _only_id(TELEBIRR_ID, words)
    else:
        txid = _only_id(CBE_ID, link or '') or _only_id(CBE_ID, words)
        if not link:
            method = 'cbe' if txid else None
            if not txid:
                txid = _only_id(TELEBIRR_ID, words)
                method = 'telebirr' if txid else None
    return {'method': method, 'link': link, 'txid': txid, 'sms': text if is_message else None}


SMS_SENDER = re.compile(r'\bDear\s+([^\n,]{2,60}?)\s*(?=\byour?\b|,|\n|$)', re.IGNORECASE)
SMS_AMOUNT = re.compile(r'\b(?:transferred|debited|paid|sent)\b[^\d\n]{0,30}?(?:ETB|Birr)\s*(\d[\d,]*(?:\.\d+)?)', re.IGNORECASE)
SMS_RECEIVER = re.compile(r'\bto\s+(?:account\s+)?([^()\n]{1,60}?\s*\([^()\n]{1,60}\))', re.IGNORECASE)


def read_sms_details(sms):
    """Sender, amount and receiver as the bank or Telebirr wrote them; None for what is not found."""
    text = LINK_IN_TEXT.sub(' ', str(sms or ''))
    found = {key: pattern.search(text) for key, pattern in
             (('sender', SMS_SENDER), ('amount', SMS_AMOUNT), ('receiver', SMS_RECEIVER))}
    return {key: ' '.join(match.group(1).split()) if match else None for key, match in found.items()}


def is_plausible_name(value):
    text = str(value or '').strip()
    return (3 <= len(text) <= 80 and sum(ch.isalpha() for ch in text) >= 3
            and not any(ch.isdigit() for ch in text) and '/' not in text)


def build_name_step(user_id, draft):
    return get_msg(user_id, 'ask_name', format_money(draft.get('priceCents') or get_product_price(draft.get('package'))))


# ---------------------------------------------------------------------------
# Utilities
# ---------------------------------------------------------------------------


def utcnow(offset_seconds=0):
    return (datetime.now(timezone.utc) + timedelta(seconds=offset_seconds)).isoformat().replace('+00:00', 'Z')


def random_id(length):
    raw = base64.urlsafe_b64encode(secrets.token_bytes(length)).decode('ascii').rstrip('=')
    return raw[:length]


def is_plausible_phone(value):
    digits = re.sub(r'\D', '', str(value or ''))
    return 9 <= len(digits) <= 15


def normalize_phone(value):
    """Canonical phone form: digits only, Ethiopian numbers as 251XXXXXXXXX.

    09..., 9..., +2519... and 002519... all become 2519..."""
    digits = re.sub(r'\D', '', str(value or ''))
    if digits.startswith('00'):
        digits = digits[2:]
    if len(digits) == 13 and digits.startswith('2510'):
        return '251' + digits[4:]
    if len(digits) == 10 and digits[:2] in ('09', '07'):
        return '251' + digits[1:]
    if len(digits) == 9 and digits[0] in '97':
        return '251' + digits
    return digits


def mask_phone(value):
    """Mask a phone for logs, keeping only the last 4 digits."""
    digits = normalize_phone(value)
    if len(digits) <= 4:
        return '***'
    return '*' * (len(digits) - 4) + digits[-4:]


def _acquire_lock(fh, timeout=30):
    if os.name == 'nt':
        try:
            import msvcrt
            deadline = time.time() + timeout
            while True:
                try:
                    fh.seek(0)
                    if not fh.read(1):
                        fh.write(b'\0')
                        fh.flush()
                    fh.seek(0)
                    msvcrt.locking(fh.fileno(), msvcrt.LK_LOCK, 1)
                    break
                except OSError:
                    # msvcrt.locking is non-blocking on Windows: both locking
                    # AND reading the locked byte from another handle raise
                    # PermissionError while another thread holds the lock.
                    # Poll until the region is free so concurrent writers
                    # serialize the same as flock on Linux.
                    if time.time() > deadline:
                        raise
                    time.sleep(0.05)
        except ImportError:
            pass
    else:
        try:
            import fcntl
            fcntl.flock(fh.fileno(), fcntl.LOCK_EX)
        except ImportError:
            pass


def _release_lock(fh):
    if os.name == 'nt':
        try:
            import msvcrt
            fh.seek(0)
            msvcrt.locking(fh.fileno(), msvcrt.LK_UNLCK, 1)
        except Exception:
            pass
    else:
        try:
            import fcntl
            fcntl.flock(fh.fileno(), fcntl.LOCK_UN)
        except Exception:
            pass


@contextmanager
def file_locked(path):
    """Cross-platform advisory file lock (fcntl on Linux/PythonAnywhere,
    msvcrt fallback on Windows for local testing)."""
    lock_path = path + '.lock'
    os.makedirs(os.path.dirname(lock_path) or '.', exist_ok=True)
    fh = open(lock_path, 'a+b')
    try:
        _acquire_lock(fh)
        yield
    finally:
        _release_lock(fh)
        fh.close()


def default_users():
    return {'users': {}, 'requests': {}, 'drafts': {}}


def default_vouchers():
    return {'packages': {}, 'issued': {}}


def default_entitlements():
    return {'entitlements': {}}


class CorruptStoreError(RuntimeError):
    """A data file is damaged and no usable backup exists."""


def _load_store(path, default):
    """Load a JSON store. Call with the file lock held.

    Only a file that does not exist starts empty. A damaged file is set aside
    and replaced by the last good copy (.bak); without one the bot refuses to
    continue, because writing an empty store would erase every sale."""
    try:
        with open(path, 'r', encoding='utf-8') as fh:
            data = json.load(fh)
        if isinstance(data, dict):
            return data
        reason = 'not a JSON object'
    except FileNotFoundError:
        return copy.deepcopy(default)
    except ValueError as exc:
        reason = str(exc)

    try:
        with open(path + '.bak', 'r', encoding='utf-8') as fh:
            data = json.load(fh)
    except (OSError, ValueError):
        data = None
    if not isinstance(data, dict):
        logger.critical('%s is damaged (%s) and has no usable backup', path, reason)
        raise CorruptStoreError('%s is damaged and has no usable backup' % path)

    damaged = '%s.damaged-%d' % (path, int(time.time()))
    os.replace(path, damaged)
    shutil.copyfile(path + '.bak', path)
    logger.critical('%s was damaged (%s). Restored the last good copy; damaged file kept as %s',
                    path, reason, damaged)
    return data


_STORE_CACHE = {}  # path -> (file signature, data)


def _file_signature(path):
    try:
        info = os.stat(path)
    except OSError:
        return None
    return info.st_mtime_ns, info.st_size, info.st_ino


def read_json(path, default):
    """The last saved state of a store. The result is shared: copy it before changing it.

    The file is parsed again only after it was replaced. Every write replaces it
    in one step, so reading needs no lock while nothing has changed."""
    signature = _file_signature(path)
    cached = _STORE_CACHE.get(path)
    if cached and signature and cached[0] == signature:
        return cached[1]
    with file_locked(path):
        data = _load_store(path, default)
        _STORE_CACHE[path] = (_file_signature(path), data)
    return data


def _replace_file(source, target):
    # os.replace can transiently fail on Windows when the destination is
    # still open (AV or OneDrive sync); retry briefly instead of crashing.
    deadline = time.time() + 10
    while True:
        try:
            os.replace(source, target)
            return
        except OSError:
            if time.time() > deadline:
                raise
            time.sleep(0.05)


def mutate_json(path, default, fn, durable=True):
    """Atomically read -> mutate -> write a JSON file under a file lock.

    durable=False skips the backup and the wait for the disk, for data that may be lost.

    fn(data) may return anything; it is returned unchanged. Lock order when
    nesting: USERS_FILE first, then any other store, never the reverse."""
    with file_locked(path):
        data = _load_store(path, default)
        result = fn(data)
        os.makedirs(os.path.dirname(path) or '.', exist_ok=True)
        tmp_path = path + '.tmp'
        with open(tmp_path, 'w', encoding='utf-8') as fh:
            fh.write(json.dumps(data, ensure_ascii=False))  # indenting would take several times longer
            fh.flush()
            if durable:
                os.fsync(fh.fileno())
        _replace_file(tmp_path, path)
        if not durable:
            return result
        shutil.copyfile(path, path + '.bak.tmp')
        _replace_file(path + '.bak.tmp', path + '.bak')
        return result


def record_update(update_id):
    """Webhook delivery is at-least-once: Telegram retries a POST until it gets
    a 2xx, which would otherwise process the same update twice (advancing a
    draft two steps or double-submitting a request). Each update carries a
    monotonic update_id, so remember recent ones and skip repeats."""
    if update_id is None:
        return False

    def _record(store):
        key = str(update_id)
        if key in store:
            return True

        now = utcnow()
        store[key] = now

        cutoff = datetime.now(timezone.utc).timestamp() - UPDATE_DEDUPE_TTL_SECONDS
        for seen_key, seen_at in list(store.items()):
            try:
                ts = datetime.fromisoformat(str(seen_at).replace('Z', '+00:00')).timestamp()
            except ValueError:
                ts = 0
            if ts < cutoff:
                store.pop(seen_key, None)

        while len(store) > MAX_RECENT_UPDATES:
            store.pop(min(store, key=lambda k: store[k]), None)

        return False

    try:
        return mutate_json(PROCESSED_UPDATES_FILE, {}, _record, durable=False)
    except CorruptStoreError:
        # Only a list of seen update ids, so starting it again loses nothing.
        os.remove(PROCESSED_UPDATES_FILE)
        return mutate_json(PROCESSED_UPDATES_FILE, {}, _record, durable=False)


# ---------------------------------------------------------------------------
# Telegram API calls
# ---------------------------------------------------------------------------


_http = threading.local()


def _http_session():
    """One open connection per thread: a new one for every message costs an extra round trip or two."""
    if not hasattr(_http, 'session'):
        _http.session = requests.Session()
    return _http.session


def tg_call(method, timeout=30, **kwargs):
    if not TELEGRAM_BOT_TOKEN:
        return None
    url = '%s/bot%s/%s' % (TELEGRAM_API_BASE, TELEGRAM_BOT_TOKEN, method)
    if TELEGRAM_RELAY_SECRET:
        headers = dict(kwargs.pop('headers', None) or {})
        headers['X-Relay-Secret'] = TELEGRAM_RELAY_SECRET
        kwargs['headers'] = headers
    can_retry = 'files' not in kwargs
    while True:
        try:
            payload = _http_session().post(url, timeout=(10, timeout), **kwargs).json()
        except requests.RequestException as exc:
            # Telegram closes idle connections, which shows only when the next message is sent.
            if can_retry and isinstance(exc, requests.ConnectionError) and not isinstance(exc, requests.Timeout):
                can_retry = False
                continue
            # The exception text contains the request URL, which includes the token.
            logger.warning('Telegram %s network error: %s', method,
                           str(exc).replace(TELEGRAM_BOT_TOKEN, '<token>'))
            return None
        except ValueError:
            logger.warning('Telegram %s returned an unreadable response', method)
            return None
        if payload.get('ok'):
            return payload
        wait = (payload.get('parameters') or {}).get('retry_after')
        if can_retry and wait and wait <= 30:
            can_retry = False
            time.sleep(wait)
            continue
        logger.warning('Telegram %s error: %s', method, payload)
        return payload


def _tg_text_call(method, params):
    """Send text; if Telegram rejects its formatting, resend it as plain text."""
    result = tg_call(method, json=params)
    description = str((result or {}).get('description') or '')
    if params.get('parse_mode') and "can't parse entities" in description:
        result = tg_call(method, json={k: v for k, v in params.items() if k != 'parse_mode'})
    return result


MAX_MESSAGE_LENGTH = 4000  # Telegram refuses more than 4096


def _split_text(text):
    parts = ['']
    for line in str(text).split('\n'):
        while len(line) > MAX_MESSAGE_LENGTH:
            parts.append(line[:MAX_MESSAGE_LENGTH])
            line = line[MAX_MESSAGE_LENGTH:]
        if len(parts[-1]) + len(line) + 1 > MAX_MESSAGE_LENGTH:
            parts.append(line)
        else:
            parts[-1] = parts[-1] + '\n' + line if parts[-1] else line
    return [part for part in parts if part.strip()]


def send_message(chat_id, text, reply_markup=None, parse_mode=None):
    *first, text = _split_text(text) or ['']
    for part in first:
        _tg_text_call('sendMessage', dict(chat_id=chat_id, text=part, **({'parse_mode': parse_mode} if parse_mode else {})))
    params = {'chat_id': chat_id, 'text': text}
    if reply_markup is not None:
        params['reply_markup'] = reply_markup
    if parse_mode:
        params['parse_mode'] = parse_mode
    return _tg_text_call('sendMessage', params)


def answer_callback_query(callback_query_id, text=None, show_alert=False):
    params = {'callback_query_id': callback_query_id, 'show_alert': show_alert}
    if text:
        params['text'] = text
    return tg_call('answerCallbackQuery', json=params)


def get_chat_member(chat_id, user_id):
    params = {'chat_id': chat_id, 'user_id': user_id}
    return tg_call('getChatMember', json=params)


def is_channel_member(user_id):
    """True or False, or None when Telegram does not say: it only tells an administrator of the channel."""
    channel = os.environ.get('TELEGRAM_CHANNEL', '@temhiroapp_official')
    reply = get_chat_member(channel, user_id)
    if not reply or not reply.get('ok'):
        logger.error('Cannot check membership of %s: %s', channel, (reply or {}).get('description'))
        return None
    member = reply.get('result') or {}
    status = str(member.get('status') or '').lower()
    return status in ('creator', 'administrator', 'member') or (status == 'restricted' and bool(member.get('is_member')))


MEMBER_SEEN = {}  # user -> when Telegram last said they are a member, so not every message has to ask
MEMBER_CACHE_SECONDS = 300
_last_member_warning = 0


def may_use_bot(user_id):
    """Only members of the channel may use the bot.

    When Telegram cannot say (the bot is not an administrator of the channel) people may
    order, or every sale would stop, and the admin is told. Codes still wait for a real yes.
    """
    global _last_member_warning
    if can_assign_vouchers(user_id) or time.time() - MEMBER_SEEN.get(str(user_id), 0) < MEMBER_CACHE_SECONDS:
        return True
    is_member = is_channel_member(user_id)
    if is_member:
        MEMBER_SEEN[str(user_id)] = time.time()
    elif is_member is None and ADMIN_CHAT_ID and time.time() - _last_member_warning > 3600:
        _last_member_warning = time.time()
        send_message(ADMIN_CHAT_ID, '⚠️ I cannot check who is in %s, so people who did not join can use me. '
                                    'Make me an administrator of the channel.' % os.environ.get('TELEGRAM_CHANNEL', '@temhiroapp_official'))
    return is_member is not False


def edit_message_reply_markup(chat_id, message_id, reply_markup=None):
    params = {
        'chat_id': chat_id,
        'message_id': message_id,
        'reply_markup': reply_markup or {'inline_keyboard': []},
    }
    return tg_call('editMessageReplyMarkup', json=params)


def edit_message_text(chat_id, message_id, text, reply_markup=None, parse_mode=None):
    params = {
        'chat_id': chat_id,
        'message_id': message_id,
        'text': text,
    }
    if reply_markup is not None:
        params['reply_markup'] = reply_markup
    if parse_mode:
        params['parse_mode'] = parse_mode
    return _tg_text_call('editMessageText', params)


def send_document(chat_id, file_path, caption=None):
    data = {'chat_id': chat_id}
    if caption:
        data['caption'] = caption
    with open(file_path, 'rb') as fh:
        files = {
            'document': (os.path.basename(file_path), fh,
                         'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
        }
        return tg_call('sendDocument', data=data, files=files)


# ---------------------------------------------------------------------------
# Roles
# ---------------------------------------------------------------------------


def is_admin(user_id):
    return str(user_id) == str(ADMIN_CHAT_ID)


def is_support(user_id):
    return bool(SUPPORT_CHAT_ID) and str(user_id) == str(SUPPORT_CHAT_ID)


def can_assign_vouchers(user_id):
    return is_admin(user_id) or is_support(user_id)


# ---------------------------------------------------------------------------
# Canonical Product Catalog & Entitlement Mappings
# Architecture: Freshman, University, and COC Exam
# ---------------------------------------------------------------------------

CANONICAL_PRODUCTS = {
    # Freshman Natural Science
    'freshman_natural_science_y1_sem1': {
        'id': 'freshman_natural_science_y1_sem1',
        'category': 'freshman',
        'label': 'Freshman Natural Science - Year 1 Semester 1',
        'priceCents': 30000,
        'currency': 'ETB',
        'entitlements': ['freshman_natural_science_y1_sem1'],
        'phrasePool': 'freshman',
    },
    'freshman_natural_science_y1_sem2': {
        'id': 'freshman_natural_science_y1_sem2',
        'category': 'freshman',
        'label': 'Freshman Natural Science - Year 1 Semester 2',
        'priceCents': 30000,
        'currency': 'ETB',
        'entitlements': ['freshman_natural_science_y1_sem2'],
        'phrasePool': 'freshman',
    },
    'freshman_natural_science_y1_full_year': {
        'id': 'freshman_natural_science_y1_full_year',
        'category': 'freshman',
        'label': 'Freshman Natural Science - Year 1 Full Academic Year',
        'priceCents': 50000,
        'currency': 'ETB',
        'entitlements': ['freshman_natural_science_y1_sem1', 'freshman_natural_science_y1_sem2'],
        'phrasePool': 'freshman',
    },

    # Freshman Social Science
    'freshman_social_science_y1_sem1': {
        'id': 'freshman_social_science_y1_sem1',
        'category': 'freshman',
        'label': 'Freshman Social Science - Year 1 Semester 1',
        'priceCents': 30000,
        'currency': 'ETB',
        'entitlements': ['freshman_social_science_y1_sem1'],
        'phrasePool': 'freshman',
    },
    'freshman_social_science_y1_sem2': {
        'id': 'freshman_social_science_y1_sem2',
        'category': 'freshman',
        'label': 'Freshman Social Science - Year 1 Semester 2',
        'priceCents': 30000,
        'currency': 'ETB',
        'entitlements': ['freshman_social_science_y1_sem2'],
        'phrasePool': 'freshman',
    },
    'freshman_social_science_y1_full_year': {
        'id': 'freshman_social_science_y1_full_year',
        'category': 'freshman',
        'label': 'Freshman Social Science - Year 1 Full Academic Year',
        'priceCents': 50000,
        'currency': 'ETB',
        'entitlements': ['freshman_social_science_y1_sem1', 'freshman_social_science_y1_sem2'],
        'phrasePool': 'freshman',
    },

    # University Computer Science (Year 2 example)
    'university_computer_science_y2_sem1': {
        'id': 'university_computer_science_y2_sem1',
        'category': 'university',
        'label': 'University Computer Science - Year 2 Semester 1',
        'priceCents': 30000,
        'currency': 'ETB',
        'entitlements': ['university_computer_science_y2_sem1'],
        'phrasePool': 'university-department',
    },
    'university_computer_science_y2_sem2': {
        'id': 'university_computer_science_y2_sem2',
        'category': 'university',
        'label': 'University Computer Science - Year 2 Semester 2',
        'priceCents': 30000,
        'currency': 'ETB',
        'entitlements': ['university_computer_science_y2_sem2'],
        'phrasePool': 'university-department',
    },
    'university_computer_science_y2_full_year': {
        'id': 'university_computer_science_y2_full_year',
        'category': 'university',
        'label': 'University Computer Science - Year 2 Full Academic Year',
        'priceCents': 50000,
        'currency': 'ETB',
        'entitlements': ['university_computer_science_y2_sem1', 'university_computer_science_y2_sem2'],
        'phrasePool': 'university-department',
    },

    # Generic University Department
    'university-department': {
        'id': 'university-department',
        'category': 'university',
        'label': 'University Department',
        'priceCents': 30000,
        'currency': 'ETB',
        'entitlements': ['university-department'],
        'phrasePool': 'university-department',
    },
    'euee-prep': {
        'id': 'euee-prep',
        'category': 'freshman',
        'label': 'ESSLCE Prep (EUEE)',
        'priceCents': 30000,
        'currency': 'ETB',
        'entitlements': ['euee-prep'],
        'phrasePool': 'euee-prep',
    },
    'freshman': {
        'id': 'freshman',
        'category': 'freshman',
        'label': 'Freshman',
        'priceCents': 30000,
        'currency': 'ETB',
        'entitlements': ['freshman'],
        'phrasePool': 'freshman',
    },
    'uat': {
        'id': 'uat',
        'category': 'freshman',
        'label': 'UAT',
        'priceCents': 30000,
        'currency': 'ETB',
        'entitlements': ['uat'],
        'phrasePool': 'uat',
    },
    'euee_natural': {
        'id': 'euee_natural',
        'category': 'euee',
        'label': 'ESSLCE Prep (EUEE) - Natural Science',
        'priceCents': 30000,
        'currency': 'ETB',
        'entitlements': ['euee_natural'],
        'phrasePool': 'euee-prep',
    },
    'euee_social': {
        'id': 'euee_social',
        'category': 'euee',
        'label': 'ESSLCE Prep (EUEE) - Social Science',
        'priceCents': 30000,
        'currency': 'ETB',
        'entitlements': ['euee_social'],
        'phrasePool': 'euee-prep',
    },
    'remedial_natural': {
        'id': 'remedial_natural',
        'category': 'remedial',
        'label': 'Remedial - Natural Science',
        'priceCents': 30000,
        'currency': 'ETB',
        'entitlements': ['remedial_natural'],
        'phrasePool': 'euee-prep',
    },
    'remedial_social': {
        'id': 'remedial_social',
        'category': 'remedial',
        'label': 'Remedial - Social Science',
        'priceCents': 30000,
        'currency': 'ETB',
        'entitlements': ['remedial_social'],
        'phrasePool': 'euee-prep',
    },
    'aau_uat': {
        'id': 'aau_uat',
        'category': 'uat',
        'label': 'AAU UAT',
        'priceCents': 30000,
        'currency': 'ETB',
        'entitlements': ['aau_uat'],
        'phrasePool': 'uat',
    },
    'uat_aastu_astu': {
        'id': 'uat_aastu_astu',
        'category': 'uat',
        'label': 'AASTU & ASTU UAT',
        'priceCents': 30000,
        'currency': 'ETB',
        'entitlements': ['uat_aastu_astu'],
        'phrasePool': 'uat',
    },
    'uat_all': {
        'id': 'uat_all',
        'category': 'uat',
        'label': 'All UAT (AAU + AASTU & ASTU)',
        'priceCents': 40000,
        'currency': 'ETB',
        'entitlements': ['aau_uat', 'uat_aastu_astu'],
        'phrasePool': 'uat',
    },
    'exit-exam': {
        'id': 'exit-exam',
        'category': 'university',
        'label': 'Exit Exam',
        'priceCents': 30000,
        'currency': 'ETB',
        'entitlements': ['exit-exam'],
        'phrasePool': 'exit-exam',
    },

    # COC Exam Category
    'coc_medicine': {
        'id': 'coc_medicine',
        'category': 'coc',
        'label': 'Medicine COC Exam Preparation',
        'priceCents': 30000,
        'currency': 'ETB',
        'entitlements': ['coc_medicine'],
        'phrasePool': 'coc/Medicine',
    },
    'coc_dentistry': {
        'id': 'coc_dentistry',
        'category': 'coc',
        'label': 'Dental Medicine COC Exam Preparation',
        'priceCents': 30000,
        'currency': 'ETB',
        'entitlements': ['coc_dentistry'],
        'phrasePool': 'coc/Dental Medicine',
    },
    'coc_pharmacy': {
        'id': 'coc_pharmacy',
        'category': 'coc',
        'label': 'Pharmacy COC Exam Preparation',
        'priceCents': 30000,
        'currency': 'ETB',
        'entitlements': ['coc_pharmacy'],
        'phrasePool': 'coc/Pharmacy',
    },
    'coc_anaesthesia': {
        'id': 'coc_anaesthesia',
        'category': 'coc',
        'label': 'Anaesthesia COC Exam Preparation',
        'priceCents': 30000,
        'currency': 'ETB',
        'entitlements': ['coc_anaesthesia'],
        'phrasePool': 'coc/Anaesthesia',
    },
    # Kept so codes already sold still activate; the app has no lessons for
    # these fields, so is_on_sale refuses new sales of them.
    'coc_engineering': {
        'id': 'coc_engineering',
        'category': 'coc',
        'label': 'Engineering COC Exam Preparation',
        'priceCents': 30000,
        'currency': 'ETB',
        'entitlements': ['coc_engineering'],
        'phrasePool': 'coc/Engineering',
    },
    'coc_architecture': {
        'id': 'coc_architecture',
        'category': 'coc',
        'label': 'Architecture COC Exam Preparation',
        'priceCents': 30000,
        'currency': 'ETB',
        'entitlements': ['coc_architecture'],
        'phrasePool': 'coc/Architecture',
    },
    'coc_cs_is': {
        'id': 'coc_cs_is',
        'category': 'coc',
        'label': 'Computer Science & Information Science COC Preparation',
        'priceCents': 30000,
        'currency': 'ETB',
        'entitlements': ['coc_cs_is'],
        'phrasePool': 'coc/Computer Science and Information Science',
    },
    'coc_law': {
        'id': 'coc_law',
        'category': 'coc',
        'label': 'Law COC Exam Preparation',
        'priceCents': 30000,
        'currency': 'ETB',
        'entitlements': ['coc_law'],
        'phrasePool': 'coc/Law',
    },
    'coc_medical': {
        'id': 'coc_medical',
        'category': 'coc',
        'label': 'Medical COC Exam Preparation',
        'priceCents': 30000,
        'currency': 'ETB',
        'entitlements': ['coc_medical'],
        'phrasePool': 'coc/Medicine',
    },
}

PACKAGES_FILE = _abs_path(os.environ.get('PACKAGES_FILE'), os.path.join(DATA_DIR, 'packages.json'))

# Product ids the Android app uses for packages that have another key here.
PRODUCT_ALIASES = {
    'euee': 'euee-prep',
    'euee_prep': 'euee-prep',
    'euee_full': 'euee-prep',
    'aau_uat_full': 'aau_uat',
    'uat_aastu_astu_full': 'uat_aastu_astu',
    'uat_all_full': 'uat_all',
    'exit_exam': 'exit-exam',
    'exit_exam_full': 'exit-exam',
    'department': 'university-department',
    'department_full': 'university-department',
}

UNIVERSITY_DEPARTMENTS = [
    ('📊 Accounting & Finance', 'accounting_finance'),
    ('📈 Economics', 'economics'),
    ('👔 Management', 'management'),
    ('📢 Marketing Management', 'marketing_management'),
    ('📦 LSCM (Logistics & Supply Chain)', 'lscm'),
    ('💼 BAIS (Business Admin & Info Sys)', 'bais'),
    ('🏛 PADM (Public Admin & Dev Mgt)', 'padm'),
    ('💻 Computer Science', 'computer_science'),
    ('💻 Software Engineering', 'software_engineering'),
    ('ℹ️ Information Sciences', 'information_sciences'),
    ('⚡ Electrical Engineering', 'electrical_engineering'),
    ('⚙️ Mechanical Engineering', 'mechanical_engineering'),
    ('🧠 Psychology', 'psychology'),
    ('🌐 PSIR (Political Sci & Int Rel)', 'psir'),
    ('⚖️ Ethiopian Law', 'ethiopian_law'),
    ('🌱 Agriculture and Plant Science', 'agriculture_plant_science'),
    ('🧬 Biology', 'biology'),
    ('🧪 Chemistry', 'chemistry'),
    ('🏗️ Civil Engineering', 'civil_engineering'),
    ('🌍 Development Studies', 'development_studies'),
    ('🎓 Education (Educational Planning and Management)', 'education'),
    ('📚 English Language and Literature', 'english_language_literature'),
    ('🗺️ Geography and Environmental Studies', 'geography_environmental'),
    ('🏺 History and Heritage Management', 'history_heritage'),
    ('🏨 Hotel Management (Hospitality)', 'hotel_management'),
    ('📰 Journalism and Communication', 'journalism_communication'),
    ('➗ Mathematics', 'mathematics'),
    ('🩺 Nursing (BSc Comprehensive Nursing)', 'nursing'),
    ('💊 Pharmacy (BPharm)', 'pharmacy'),
    ('🤔 Philosophy', 'philosophy'),
    ('🏥 Public Health', 'public_health'),
    ('🤝 Social Work', 'social_work'),
    ('👥 Sociology', 'sociology'),
    ('📊 Statistics', 'statistics'),
    ('✈️ Tourism Management', 'tourism_management'),
]
UNIVERSITY_PRODUCT_RE = re.compile(
    r'^university_(%s)_y([1-5])_(sem1|sem2|full_year)$'
    % '|'.join(key for _, key in UNIVERSITY_DEPARTMENTS))


COURSE_PRODUCT_RE = re.compile(
    r'^university_(%s)_course_([a-z0-9_]+)$' % '|'.join(key for _, key in UNIVERSITY_DEPARTMENTS))
COURSE_PRICE_CENTS = 15000

# Several courses in one order: university_<department>_set_<three signs for each course>, made by the app.
COURSE_SET_RE = re.compile(
    r'^university_(%s)_set_((?:[0-9a-z]{3})+)$' % '|'.join(key for _, key in UNIVERSITY_DEPARTMENTS))
MAX_COURSES = 7
# How many percent an order gets cheaper, by the number of courses, e.g. {3: 10}. A number that is missing takes the one
# before it. The app shows COURSE_DISCOUNT_PERCENT of its ProductCatalog.kt; change both.
COURSE_DISCOUNT_PERCENT = {2: 5, 3: 10, 4: 15, 5: 20, 6: 25, 7: 30}

# {department: {course id: name}}, the same list as in the app
with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'courses.json'), encoding='utf-8') as _courses_file:
    UNIVERSITY_COURSES = json.load(_courses_file)

# Courses the app has no lessons for yet. They are not sold until then; take a course out of the file when its lessons are in the app.
with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'empty_courses.json'), encoding='utf-8') as _empty_file:
    EMPTY_COURSES = frozenset(json.load(_empty_file))

# {department: [course name]}: what the exit exam of the department asks, the same list as in the app
with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'exit_courses.json'), encoding='utf-8') as _exit_file:
    EXIT_COURSES = json.load(_exit_file)


def course_sign(course_id):
    """Three signs that stand for a course, the same as in the app."""
    number = zlib.crc32(course_id.encode('utf-8')) % 36 ** 3
    digits = '0123456789abcdefghijklmnopqrstuvwxyz'
    return digits[number // 1296] + digits[number // 36 % 36] + digits[number % 36]


def courses_price(count):
    percent = COURSE_DISCOUNT_PERCENT.get(max((n for n in COURSE_DISCOUNT_PERCENT if n <= count), default=None), 0)
    # Whole birr, as the app shows it
    return count * (COURSE_PRICE_CENTS // 100) * (100 - percent) // 100 * 100


def _course_set_config(product_id):
    match = COURSE_SET_RE.match(product_id)
    if not match:
        return None
    dept, joined = match.groups()
    signs = [joined[i:i + 3] for i in range(0, len(joined), 3)]
    by_sign = {course_sign(course): course for course in UNIVERSITY_COURSES[dept]}
    # One course has its own id, and the same courses always make the same order
    if not 2 <= len(signs) <= MAX_COURSES or signs != sorted(set(signs)) or any(sign not in by_sign for sign in signs):
        return None
    courses = [by_sign[sign] for sign in signs]
    return {
        'id': product_id,
        'category': 'university',
        'label': '%d courses of %s: %s' % (len(courses), dept.replace('_', ' ').title(), ', '.join(UNIVERSITY_COURSES[dept][c] for c in courses)),
        'priceCents': courses_price(len(courses)),
        'currency': 'ETB',
        'entitlements': ['university_%s_course_%s' % (dept, course) for course in courses],
        'phrasePool': 'university-department',
    }


def _base_product_config(product_id):
    if product_id in CANONICAL_PRODUCTS:
        return copy.deepcopy(CANONICAL_PRODUCTS[product_id])

    match = UNIVERSITY_PRODUCT_RE.match(product_id)
    if match:
        dept, year, plan = match.groups()
        # Only semesters the app has courses for, as in its ProductCatalog:
        # no Psychology year 4, no year 5 outside the five-year programmes.
        semesters = {re.search(r'_y(\d)_s(\d)_', course).groups()
                     for course in UNIVERSITY_COURSES.get(dept, {})}
        wanted = {(year, '1'), (year, '2')} if plan == 'full_year' else {(year, plan[-1])}
        if not wanted <= semesters:
            return None
        base = 'university_%s_y%s' % (dept, year)
        plan_label = {'sem1': 'Semester 1', 'sem2': 'Semester 2', 'full_year': 'Full Academic Year'}[plan]
        is_full = plan == 'full_year'
        return {
            'id': product_id,
            'category': 'university',
            'label': 'University %s - Year %s %s' % (dept.replace('_', ' ').title(), year, plan_label),
            'priceCents': 50000 if is_full else 30000,
            'currency': 'ETB',
            'entitlements': [base + '_sem1', base + '_sem2'] if is_full else [product_id],
            'phrasePool': 'university-department',
        }

    match = COURSE_PRODUCT_RE.match(product_id)
    name = UNIVERSITY_COURSES.get(match.group(1), {}).get(match.group(2)) if match else None
    if name:
        return {
            'id': product_id,
            'category': 'university',
            'label': '%s (%s)' % (name, match.group(1).replace('_', ' ').title()),
            'priceCents': COURSE_PRICE_CENTS,
            'currency': 'ETB',
            'entitlements': [product_id],
            'phrasePool': 'university-department',
        }
    return _course_set_config(product_id)


def get_product_config(product_id):
    """Resolve a product, package or app id to its current label, price and content."""
    product_id = str(product_id or '').strip()
    if not product_id:
        return None
    product_id = PRODUCT_ALIASES.get(product_id, product_id)

    store = _load_package_store()
    listed = next((pkg for pkg in store['packages'] if pkg['key'] == product_id), None)
    cfg = _base_product_config(product_id)
    if cfg is None:
        if listed is None:
            return None
        cfg = {
            'id': listed['key'],
            'category': 'general',
            'entitlements': [listed['key']],
        }
    if listed is not None:
        cfg.update({k: listed[k] for k in ('label', 'priceCents', 'currency', 'phrasePool')})
    if product_id in store['prices']:
        cfg['priceCents'] = store['prices'][product_id]
    return cfg


# The COC fields the app has lessons for, as in its ProductCatalog.
COC_FIELDS = ('coc_medicine', 'coc_dentistry', 'coc_pharmacy', 'coc_anaesthesia', 'coc_law')
# Menu headings, not products: selling one would open every stream or
# department behind it for the price of one package.
MENU_ONLY = ('freshman', 'uat', 'university-department')


def is_on_sale(product_id):
    """False for products that must not be sold yet. Codes already sold still work."""
    key = PRODUCT_ALIASES.get(str(product_id or ''), str(product_id or ''))
    if key in MENU_ONLY:
        return False
    if key == 'coc':
        return COC_ON_SALE
    if key.startswith('university_'):
        bought = (_base_product_config(key) or {}).get('entitlements', [])
        return bool(bought) and not any(
            entitlement.partition('_course_')[2] in EMPTY_COURSES for entitlement in bought)
    if key.startswith('coc_'):
        return COC_ON_SALE and key in COC_FIELDS
    return True


def get_product_price(product_id):
    cfg = get_product_config(product_id)
    return cfg['priceCents'] if cfg else None


def get_product_entitlements(product_id):
    cfg = get_product_config(product_id)
    return cfg['entitlements'] if cfg else [product_id]


def app_package_id(product_id):
    """The package id the Android app uses to open what was bought.

    Released app versions compare this id literally, so it must match the
    app's own package names rather than the bot's."""
    key = str(product_id or '')
    if key == 'euee-prep':
        return 'euee_natural'
    if key in ('uat', 'uat_all'):
        return 'aau_uat'
    if key == 'exit-exam':
        return 'exit_exam'
    if key.startswith('university'):
        return 'department'
    return key

# ---------------------------------------------------------------------------
# Packages & Dynamic Management
# ---------------------------------------------------------------------------

DEFAULT_PACKAGES = [
    {'key': 'euee-prep', 'label': 'ESSLCE Prep (EUEE)', 'priceCents': 30000, 'currency': 'ETB', 'phrasePool': 'euee-prep'},
    {'key': 'freshman', 'label': 'Freshman', 'priceCents': 30000, 'currency': 'ETB', 'phrasePool': 'freshman'},
    {'key': 'uat', 'label': 'UAT', 'priceCents': 30000, 'currency': 'ETB', 'phrasePool': 'uat'},
    {'key': 'university-department', 'label': 'University Department', 'priceCents': 30000, 'currency': 'ETB', 'phrasePool': 'university-department'},
    {'key': 'exit-exam', 'label': 'Exit Exam', 'priceCents': 30000, 'currency': 'ETB', 'phrasePool': 'exit-exam'},
]

def _packages_from_env():
    raw = os.environ.get('PACKAGES_JSON')
    if not raw:
        return None
    try:
        parsed = json.loads(raw)
    except ValueError:
        logger.error('PACKAGES_JSON is not valid JSON; using the default packages')
        return None
    return _clean_packages(parsed) or None


# The list saved on the server still has the old name
RENAMED_LABELS = {'EUEE Prep': 'ESSLCE Prep (EUEE)'}


def _clean_packages(items):
    packages = []
    for item in items if isinstance(items, list) else []:
        if not isinstance(item, dict):
            continue
        key = str(item.get('key') or item.get('id') or '').strip()
        try:
            price = int(float(item.get('priceCents', item.get('price_cents', 0))))
        except (TypeError, ValueError):
            price = 0
        label = str(item.get('label') or item.get('name') or key).strip()
        if key and price > 0:
            packages.append({
                'key': key,
                'label': RENAMED_LABELS.get(label, label),
                'priceCents': price,
                'currency': str(item.get('currency') or 'ETB').upper(),
                'phrasePool': str(item.get('phrasePool') or item.get('pool') or key).strip(),
            })
    return packages


def default_packages_store():
    """PACKAGES_JSON is the starting list; admin edits are saved over it."""
    return {'packages': _packages_from_env() or copy.deepcopy(DEFAULT_PACKAGES), 'prices': {}}


def _load_package_store():
    store = read_json(PACKAGES_FILE, default_packages_store())
    return {
        'packages': _clean_packages(store.get('packages')) or default_packages_store()['packages'],
        'prices': store.get('prices') or {},
    }


def load_packages():
    return _load_package_store()['packages']


def save_packages(packages_list):
    def _mutate(data):
        data['packages'] = packages_list

    mutate_json(PACKAGES_FILE, default_packages_store(), _mutate)


def set_product_price(product_id, price_cents):
    """Change what buyers are charged. Returns False for an unknown product."""
    cfg = get_product_config(product_id)
    if not cfg:
        return False

    def _mutate(data):
        data.setdefault('prices', {})[cfg['id']] = price_cents
        for pkg in data.get('packages') or []:
            if pkg.get('key') == cfg['id']:
                pkg['priceCents'] = price_cents

    mutate_json(PACKAGES_FILE, default_packages_store(), _mutate)
    return True


def get_package_by_key(package_key):
    cfg = get_product_config(package_key)
    if not cfg:
        return None
    return {
        'key': cfg['id'],
        'label': cfg['label'],
        'priceCents': cfg['priceCents'],
        'currency': cfg['currency'],
        'phrasePool': cfg['phrasePool'],
    }

def format_money(cents, currency='ETB'):
    amount = '%.2f' % (cents / 100)
    return '%s %s' % (amount[:-3] if amount.endswith('.00') else amount, currency)

# ---------------------------------------------------------------------------
# Multilingual Support (5 Languages)
# Languages: English, Amharic, Oromiffa, Somali, Tigrinya
# ---------------------------------------------------------------------------

LANGUAGES = {
    'en': 'English 🇬🇧',
    'am': 'አማርኛ 🇪🇹',
    'om': 'Afaan Oromoo 🇪🇹',
    'so': 'Af-Soomaali 🇸🇴',
    'ti': 'ትግርኛ 🇪🇹',
}

MESSAGES = {
    'en': {
        'ask_name': 'Step 1 of 2\n\nSend me the full name of the person who paid.\n\nYou have not paid yet? Pay %s first. The app shows where to pay, on the payment page of your package.',
        'invalid_name': 'Please send only the full name of the person who paid, for example: Abebe Kebede.',
        'send_text': 'I can only read text here, not pictures or files.',
        'status_pending': 'We are checking your payment for %s (Request ID: %s). Your code will be sent to you here. You do not need to pay again.',
        'help': 'How to buy a package:\n1. Send /start and choose your package\n2. Share your phone number\n3. Pay with CBE or Telebirr. The app shows where\n4. Send me the name of the person who paid, then the payment SMS\n5. We check it and send you a code for the app\n\n/start - buy a package\n/myaccess - see your code or payment status\n/language - change language\n/cancel - stop and start again',
        'channel_lock': '🎉 *Your payment for %s is approved!*\n\nOne last step to get your code:\n1. Join our channel @temhiroapp\\_official\n2. Come back and tap the second button',
        'join_first': '👋 Welcome! This bot is only for members of our channel.\n\n1. Join @temhiroapp_official\n2. Come back and tap the second button',
        'btn_joined': '✅ 2. I have joined',
        'btn_join': '📢 1. Join the channel',
        'btn_claim': '✅ 2. Get my code',
        'btn_language': '🌐 Change language',
        'btn_back': '🔙 Back',
        'choose_stream': '🎓 Freshman: choose your stream',
        'choose_plan': 'Choose your semester:',
        'choose_dept': 'Choose your department:',
        'choose_semester': 'Choose the semester:',
        'pick_courses': 'Tap the courses you want, up to %s. Each course is %s.',
        'picked': 'Your courses:',
        'order_courses': 'Order %s: %s',
        'other_semester': 'Other semester',
        'courses_full': 'You can order up to %s courses at a time.',
        'exit_courses': 'Courses in this exit exam:',
        'choose_uni': '📚 UAT: choose your university',
        'natural': 'Natural Science',
        'social': 'Social Science',
        'sem1': 'Semester 1',
        'sem2': 'Semester 2',
        'full_year': 'Full year',
        'year': 'Year %s',
        'not_on_sale': '%s is not ready yet, so it is not on sale. Please do not pay for it. You can choose another package:',
        'order_summary': 'Your order from the app:\n\nPackage: %s\nPrice: %s\n\nIs this correct?',
        'btn_confirm_order': '✅ Yes, continue',
        'btn_cancel_order': '❌ Cancel',
        'not_your_phone': 'That is not the phone number of this Telegram account. Please tap the "Share Phone Number" button to share your own number.',
        'duplicate_payment': 'This payment was already used for another purchase. Please check it and send the correct SMS or receipt link. If you think this is a mistake, contact support.',
        'phone_saved': 'Thank you, your phone number is confirmed. Use this number with your code in the app. Send /myaccess to see your code.',
        'channel_first': 'Please join @temhiroapp_official first, then tap the button again.',
        'try_later': 'We could not check your channel membership right now. Please try again in a few minutes.',
        'lang_select': 'Please select your preferred language:',
        'start': 'Welcome to Temhiro Study App! Please choose a package to continue:',
        'package_chosen': 'Package: %s\nPrice: %s\nPlease share your phone number using the button below:',
        'share_phone_btn': '📱 Share Phone Number',
        'invalid_phone': 'Please use the official "Share Phone Number" button below.',
        'ask_proof': 'Step 2 of 2\n\nSend me the SMS you got from CBE (the bank) or Telebirr after you paid:\n1. Open the SMS\n2. Copy the whole message\n3. Paste it here and send it\n\nNo SMS? Then send the receipt link.',
        'invalid_proof': 'That does not look like a payment message. Please copy the whole SMS from CBE or Telebirr and paste it here, or send the full receipt link.',
        'submitted_pending': 'Thank you! We are checking if your payment arrived (Request ID: %s). When it is confirmed, you get your code here.',
        'already_approved': 'You already have an approved purchase (Request ID: %s). Send /myaccess to view your voucher code.',
        'myaccess_redeemed': 'Your voucher was redeemed on %s.',
        'myaccess_voucher': 'Your voucher for %s:\nPhrase: %s',
        'no_voucher': 'No active voucher found. Use /start to select a package and subscribe.',
        'cancelled': 'Operation cancelled. Send /start to begin again.',
        'approved_msg': '🎉 *Your payment for %s has been approved!*\n\n📱 *Phone Number:*\n%s\n\n🔑 *Redeem Code:*\n%s\n\n*What to do:*\n1. Your number and code are hidden. Tap a button below to *show* it.\n2. Tap the same button again to *copy* it.\n3. In the Temhiro app, open the payment page of your package. Paste your phone number and your code, then tap unlock.\n\nThe code works only once, so do not share it.',
        'btn_show_phone': '👁 Show my phone number',
        'btn_show_code': '👁 Show my code',
        'copy_phone': '📱 %s',
        'copy_code': '🔑 %s',
        'btn_copy_phone': '📋 Copy Phone Number',
        'btn_copy_code': '🔑 Copy Redeem Code',
        'rejected_msg': '❌ Your payment request for %s was rejected by the admin (Request ID: %s). If you believe this is an error, please contact support.',
        'approved_pending_pool': 'Your payment for %s was approved! Our support team is assigning your voucher phrase shortly (Request ID: %s).',
    },
    'am': {
        'ask_name': 'ደረጃ 1 ከ 2\n\nየከፈለውን ሰው ሙሉ ስም ይላኩልኝ።\n\nገና አልከፈሉም? መጀመሪያ %s ይክፈሉ። የት እንደሚከፍሉ በመተግበሪያው የጥቅልዎ የክፍያ ገጽ ላይ ይታያል።',
        'invalid_name': 'እባክዎ የከፈለውን ሰው ሙሉ ስም ብቻ ይላኩ። ምሳሌ: Abebe Kebede',
        'send_text': 'እዚህ ማንበብ የምችለው ጽሑፍ ብቻ ነው፣ ፎቶ ወይም ፋይል አይደለም።',
        'status_pending': 'ለ%s የከፈሉትን እያረጋገጥን ነው (ጥያቄ መለያ: %s)። ኮድዎ እዚሁ ይላክልዎታል። እንደገና መክፈል አያስፈልግም።',
        'help': 'ፓኬጅ እንዴት ይገዛል:\n1. /start ይላኩና ፓኬጅ ይምረጡ\n2. ስልክ ቁጥርዎን ያጋሩ\n3. በCBE ወይም በቴሌብር ይክፈሉ። የት እንደሚከፍሉ መተግበሪያው ያሳያል\n4. የከፈለውን ሰው ስም፣ ከዚያ የክፍያውን SMS ይላኩልኝ\n5. አረጋግጠን የመተግበሪያውን ኮድ እንልክልዎታለን\n\n/start - ፓኬጅ ለመግዛት\n/myaccess - ኮድዎን ወይም የክፍያዎን ሁኔታ ለማየት\n/language - ቋንቋ ለመቀየር\n/cancel - አቋርጦ እንደገና ለመጀመር',
        'channel_lock': '🎉 *ለ%s የከፈሉት ክፍያ ጸድቋል!*\n\nኮድዎን ለማግኘት አንድ ነገር ብቻ ቀርቷል:\n1. ቻናላችንን @temhiroapp\\_official ይቀላቀሉ\n2. ተመልሰው ሁለተኛውን ቁልፍ ይጫኑ',
        'join_first': '👋 እንኳን ደህና መጡ! ይህ ቦት ለቻናላችን አባላት ብቻ ነው።\n\n1. @temhiroapp_official ይቀላቀሉ\n2. ተመልሰው ሁለተኛውን ቁልፍ ይጫኑ',
        'btn_joined': '✅ 2. ተቀላቅያለሁ',
        'btn_join': '📢 1. ቻናሉን ይቀላቀሉ',
        'btn_claim': '✅ 2. ኮዴን አምጣ',
        'btn_language': '🌐 ቋንቋ ቀይር',
        'btn_back': '🔙 ተመለስ',
        'choose_stream': '🎓 ፍሬሽማን: ዘርፍዎን ይምረጡ',
        'choose_plan': 'ሴሚስተርዎን ይምረጡ:',
        'choose_dept': 'ዲፓርትመንትዎን ይምረጡ:',
        'choose_semester': 'ሴሚስተሩን ይምረጡ:',
        'pick_courses': 'የሚፈልጓቸውን ኮርሶች ይንኩ፣ እስከ %s ድረስ። አንድ ኮርስ %s ነው።',
        'picked': 'የመረጧቸው ኮርሶች:',
        'order_courses': '%s ይዘዙ: %s',
        'other_semester': 'ሌላ ሴሚስተር',
        'courses_full': 'በአንድ ጊዜ እስከ %s ኮርሶች ማዘዝ ይችላሉ።',
        'exit_courses': 'በዚህ መውጫ ፈተና ውስጥ ያሉ ኮርሶች:',
        'choose_uni': '📚 UAT: ዩኒቨርሲቲዎን ይምረጡ',
        'natural': 'የተፈጥሮ ሳይንስ',
        'social': 'የማኅበራዊ ሳይንስ',
        'sem1': 'ሴሚስተር 1',
        'sem2': 'ሴሚስተር 2',
        'full_year': 'ሙሉ ዓመት',
        'year': '%s ዓመት',
        'not_on_sale': '%s ገና ስላልተዘጋጀ ለሽያጭ አልቀረበም። እባክዎ ለዚህ ክፍያ አይፈጽሙ። ሌላ ፓኬጅ መምረጥ ይችላሉ:',
        'phone_saved': 'እናመሰግናለን፣ ስልክ ቁጥርዎ ተረጋግጧል። በመተግበሪያው ውስጥ ይህን ቁጥር ከኮድዎ ጋር ይጠቀሙ። ኮድዎን ለማየት /myaccess ይላኩ።',
        'channel_first': 'እባክዎ መጀመሪያ @temhiroapp_official ይቀላቀሉ፣ ከዚያ ቁልፉን እንደገና ይጫኑ።',
        'try_later': 'የቻናል አባልነትዎን አሁን ማረጋገጥ አልቻልንም። እባክዎ ከጥቂት ደቂቃዎች በኋላ እንደገና ይሞክሩ።',
        'order_summary': 'ከመተግበሪያው ያዘዙት:\n\nፓኬጅ: %s\nዋጋ: %s\n\nትክክል ነው?',
        'btn_confirm_order': '✅ አዎ፣ ቀጥል',
        'btn_cancel_order': '❌ ሰርዝ',
        'not_your_phone': 'ይህ የዚህ ቴሌግራም መለያ ስልክ ቁጥር አይደለም። እባክዎ የራስዎን ቁጥር ለማጋራት "ስልክ ቁጥር ያጋሩ" የሚለውን ቁልፍ ይጫኑ።',
        'duplicate_payment': 'ይህ ክፍያ ለሌላ ግዢ ጥቅም ላይ ውሏል። እባክዎ አረጋግጠው ትክክለኛውን SMS ወይም የደረሰኝ ሊንክ ይላኩ። ስህተት ነው ብለው ካመኑ ድጋፍ ሰጪውን ያነጋግሩ።',
        'lang_select': 'እባክዎ የሚመርጡትን ቋንቋ ይምረጡ:',
        'start': 'እንኳን ወደ ተምህሮ የጥናት መተግበሪያ በደህና መጡ! ለመቀጠል እባክዎ ፓኬጅ ይምረጡ:',
        'package_chosen': 'ፓኬጅ: %s\nዋጋ: %s\nእባክዎ ከታች ያለውን ቁልፍ ተጠቅመው ስልክ ቁጥርዎን ያጋሩ:',
        'share_phone_btn': '📱 ስልክ ቁጥር ያጋሩ',
        'invalid_phone': 'እባክዎ ከታች ያለውን ይፋዊ "ስልክ ቁጥር ያጋሩ" ቁልፍ ይጠቀሙ።',
        'ask_proof': 'ደረጃ 2 ከ 2\n\nከከፈሉ በኋላ ከCBE (ባንኩ) ወይም ከቴሌብር የደረሰዎትን SMS ይላኩልኝ:\n1. SMSውን ይክፈቱ\n2. ሙሉውን መልእክት ኮፒ ያድርጉ\n3. እዚህ ለጥፈው ይላኩ\n\nSMS የለዎትም? የደረሰኙን ሊንክ ይላኩ።',
        'invalid_proof': 'ይህ የክፍያ መልእክት አይመስልም። እባክዎ ከCBE ወይም ከቴሌብር የመጣውን ሙሉ SMS ኮፒ አድርገው እዚህ ይለጥፉ፣ ወይም የደረሰኙን ሙሉ ሊንክ ይላኩ።',
        'submitted_pending': 'እናመሰግናለን! ክፍያዎ መድረሱን እያረጋገጥን ነው (ጥያቄ መለያ: %s)። ሲረጋገጥ ኮድዎ እዚሁ ይደርስዎታል።',
        'already_approved': 'ቀደም ሲል የጸደቀ ግዢ አለዎት (ጥያቄ መለያ: %s)። የመቤዠያ ኮድዎን ለማየት /myaccess ይላኩ።',
        'myaccess_redeemed': 'የመቤዠያ ኮድዎ በ %s ተወስዷል።',
        'myaccess_voucher': 'ለ %s የመቤዠያ ኮድዎ:\nኮድ: %s',
        'no_voucher': 'ምንም ንቁ የመቤዠያ ኮድ አልተገኘም። ፓኬጅ ለመምረጥ እና ለመመዝገብ /start ይላኩ።',
        'cancelled': 'ሂደቱ ተሰርዟል። እንደገና ለመጀመር /start ይላኩ።',
        'approved_msg': '🎉 *ለ %s ያደረጉት ክፍያ ጸድቋል!*\n\n📱 *ስልክ ቁጥር:*\n%s\n\n🔑 *የመቤዠያ ኮድ:*\n%s\n\n*ምን ማድረግ አለብዎት:*\n1. ቁጥርዎ እና ኮድዎ ተደብቀዋል። *ለማየት* ከታች ያለውን ቁልፍ ይንኩ።\n2. *ኮፒ ለማድረግ* ያንኑ ቁልፍ እንደገና ይንኩ።\n3. በተምህሮ መተግበሪያ የጥቅልዎን የክፍያ ገጽ ይክፈቱ። ስልክ ቁጥርዎን እና ኮድዎን ለጥፈው ይክፈቱ።\n\nኮዱ የሚሰራው አንድ ጊዜ ብቻ ስለሆነ ለማንም አያጋሩ።',
        'btn_show_phone': '👁 ስልክ ቁጥሬን አሳይ',
        'btn_show_code': '👁 ኮዴን አሳይ',
        'copy_phone': '📱 %s',
        'copy_code': '🔑 %s',
        'btn_copy_phone': '📋 ስልክ ቁጥር ኮፒ ያድርጉ',
        'btn_copy_code': '🔑 የመቤዠያ ኮድ ኮፒ ያድርጉ',
        'rejected_msg': '❌ ለ %s ያቀረቡት የክፍያ ጥያቄ በአስተዳዳሪው ውድቅ ተደርጓል (ጥያቄ መለያ: %s)። ስህተት ነው ብለው ካመኑ እባክዎ ድጋፍ ሰጪውን ያነጋግሩ።',
        'approved_pending_pool': 'ለ %s ያደረጉት ክፍያ ጸድቋል! የድጋፍ ቡድናችን የመቤዠያ ኮድዎን በቅርቡ ይልካል (ጥያቄ መለያ: %s)።',
    },
    'om': {
        'ask_name': 'Tarkaanfii 1 / 2\n\nMaqaa guutuu nama kaffalee naaf ergaa.\n\nAmma iyyuu hin kaffalle? Dura %s kaffalaa. Bakki itti kaffaltan fuula kaffaltii paakeejii keessanii irratti appii keessatti ni mul\'ata.',
        'invalid_name': 'Maaloo maqaa guutuu nama kaffalee qofa ergaa. Fakkeenya: Abebe Kebede',
        'send_text': "Asitti barreeffama qofa dubbisuu danda'a, suuraa ykn faayilii miti.",
        'status_pending': 'Kaffaltii keessan kan %s mirkaneessaa jirra (ID Gaaffii: %s). Koodiin keessan asitti isiniif ergama. Irra deebitanii kaffaluun hin barbaachisu.',
        'help': "Akkaataa paakeejii itti bitan:\n1. /start ergaatii paakeejii filadhaa\n2. Lakkoofsa bilbilaa keessan qoodaa\n3. CBE ykn Telebirr'n kaffalaa. Bakka itti kaffaltan appiin ni agarsiisa\n4. Maqaa nama kaffalee, sana booda SMS kaffaltii naaf ergaa\n5. Mirkaneessinee koodii appii isiniif ergina\n\n/start - paakeejii bitachuuf\n/myaccess - koodii ykn haala kaffaltii ilaaluuf\n/language - afaan jijjiiruuf\n/cancel - dhiisanii irra deebi'uuf",
        'channel_lock': "🎉 *Kaffaltiin keessan kan %s mirkanaa'eera!*\n\nKoodii argachuuf tarkaanfii tokko qofatu hafe:\n1. Chaanaalii keenya @temhiroapp\\_official ti makamaa\n2. Deebi'aatii furtuu lammaffaa tuqaa",
        'join_first': '👋 Baga nagaan dhuftan! Bootiin kun miseensota chaanaalii keenyaa qofaaf.\n\n1. @temhiroapp_official ti makamaa\n2. Deebi\'aatii furtuu lammaffaa tuqaa',
        'btn_joined': '✅ 2. Makameera',
        'btn_join': '📢 1. Chaanaalii makami',
        'btn_claim': '✅ 2. Koodii koo argachuu',
        'btn_language': '🌐 Afaan jijjiiri',
        'btn_back': '🔙 Duubatti',
        'choose_stream': '🎓 Freshman: damee keessan filadhaa',
        'choose_plan': 'Semisteera keessan filadhaa:',
        'choose_dept': 'Muummee keessan filadhaa:',
        'choose_semester': 'Semisteera filadhaa:',
        'pick_courses': 'Koorsiiwwan barbaaddan tuqaa, hanga %s. Koorsiin tokko %s dha.',
        'picked': 'Koorsiiwwan filattan:',
        'order_courses': '%s ajajaa: %s',
        'other_semester': 'Semisteera biraa',
        'courses_full': 'Yeroo tokkotti koorsiiwwan hanga %s ajajuu dandeessu.',
        'exit_courses': "Koorsiiwwan qormaata ba'umsaa kana keessa jiran:",
        'choose_uni': '📚 UAT: yuunivarsiitii keessan filadhaa',
        'natural': 'Saayinsii Uumamaa',
        'social': 'Saayinsii Hawaasaa',
        'sem1': 'Semisteera 1',
        'sem2': 'Semisteera 2',
        'full_year': 'Waggaa guutuu',
        'year': 'Waggaa %s',
        'not_on_sale': '%s ammatti hin qophoofne, kanaaf hin gurguramu. Maaloo kanaaf hin kafalinaa. Paakeejii biraa filachuu dandeessu:',
        'order_summary': 'Ajaja keessan kan appii irraa:\n\nPaakeejii: %s\nGatii: %s\n\nKun sirriidhaa?',
        'not_your_phone': 'Kun lakkoofsa bilbilaa herrega Telegram kanaa miti. Maaloo lakkoofsa keessan qooduuf mallattoo "Lakkoofsa Bilbilaa Qoodaa" jedhu tuqaa.',
        'duplicate_payment': 'Kaffaltiin kun bittaa biraaf itti fayyadamameera. Maaloo mirkaneessaatii SMS ykn linkii risiitii sirrii ergaa. Dogoggora yoo ta\'e deeggarsa qunnamaa.',
        'phone_saved': "Galatoomaa, lakkoofsi bilbila keessanii mirkanaa'eera. Appii keessatti lakkoofsa kana koodii keessan wajjin fayyadamaa. Koodii keessan ilaaluuf /myaccess ergaa.",
        'channel_first': "Maaloo dura @temhiroapp_official seenaa, sana booda mallattoo sana irra deebi'aa tuqaa.",
        'try_later': "Amma miseensummaa chaanaalii keessan mirkaneessuu hin dandeenye. Maaloo daqiiqaa muraasa booda irra deebi'aa yaalaa.",
        'btn_confirm_order': '✅ Eeyyee, itti fufi',
        'btn_cancel_order': '❌ Haqi',
        'lang_select': 'Maaloo afaan filattan filadhaa:',
        'start': 'Baga gara Application Barnoota Temhiro nagaan dhuftan! Maaloo itti fufuuf paakeejii filadhaa:',
        'package_chosen': 'Paakeejii: %s\nGatiisaa: %s\nMallaattoo gadii fayyadamuun lakkoofsa bilbila keessani qoodaa:',
        'share_phone_btn': '📱 Lakkoofsa Bilbilaa Qoodaa',
        'invalid_phone': 'Maaloo mallaattoo seeraa "Lakkoofsa Bilbilaa Qoodaa" jedhu gadii fayyadamaa.',
        'ask_proof': 'Tarkaanfii 2 / 2\n\nSMS erga kaffaltanii booda CBE (baankii) ykn Telebirr irraa isin qaqqabe naaf ergaa:\n1. SMS sana banaa\n2. Ergaa guutuu waraabaa\n3. Asitti maxxansaatii ergaa\n\nSMS hin qabdanii? Linkii risiitii ergaa.',
        'invalid_proof': 'Kun ergaa kaffaltii hin fakkaatu. Maaloo SMS guutuu CBE ykn Telebirr irraa dhufe waraabaatii asitti maxxansaa, ykn linkii risiitii guutuu ergaa.',
        'submitted_pending': 'Galatoomaa! Kaffaltiin keessan ga\'uu isaa mirkaneessaa jirra (ID Gaaffii: %s). Yeroo mirkanaa\'u koodiin keessan asitti isiniif ergama.',
        'already_approved': 'Kafaltii mirkanaa\'e qabdu (ID Gaaffii: %s). Koodii keessan ilaaluuf /myaccess ergaa.',
        'myaccess_redeemed': 'Koodiin keessani Guyyaa %s irratti fudhatameera.',
        'myaccess_voucher': 'Koodii kaffaltii %s keessan:\nJecha Koodii: %s',
        'no_voucher': 'Koodiin hojii irratti jiru hin argamne. Paakeejii filachuufi galmaa\'uuf /start ergaa.',
        'cancelled': 'Adeemsi dhiikfameera. Irra deebitanii jalqabuuf /start ergaa.',
        'approved_msg': '🎉 *Kafaltiin keessan %s mirkanaa\'eera!*\n\n📱 *Lakkoofsa Bilbilaa:*\n%s\n\n🔑 *Koodii Fayyadamaa:*\n%s\n\n*Maal gochuu qabdu:*\n1. Lakkoofsi fi koodiin keessan dhokfamaniiru. *Arguuf* qabduu armaan gadii tuqaa.\n2. *Waraabuuf* qabduu sanuma irra deebi\'aa tuqaa.\n3. Appii Temhiro keessatti fuula kaffaltii paakeejii keessanii banaa. Lakkoofsa bilbilaa fi koodii keessan maxxansaatii banaa.\n\nKoodiin yeroo tokko qofa hojjeta, nama biraaf hin qoodinaa.',
        'btn_show_phone': '👁 Lakkoofsa bilbilaa koo agarsiisi',
        'btn_show_code': '👁 Koodii koo agarsiisi',
        'copy_phone': '📱 %s',
        'copy_code': '🔑 %s',
        'btn_copy_phone': '📋 Lakkoofsa Bilbilaa Waraabi',
        'btn_copy_code': '🔑 Koodii Fayyadamaa Waraabi',
        'rejected_msg': '❌ Kaffaltiin %s irraatti dhihaate gulaalaan kufaa ta\'eera (ID Gaaffii: %s). Dogoggora jadhanii yoo yaaddu deeggarsa qunnamaa.',
        'approved_pending_pool': 'Kafaltiin keessan %s faana mirkanaa\'eera! Gareen deeggarsaa keenya dhiyootti koodii ergaa (ID Gaaffii: %s).',
    },
    'so': {
        'ask_name': 'Tallaabo 1 / 2\n\nIi soo dir magaca buuxa ee qofka lacagta bixiyay.\n\nWeli ma bixin? Marka hore bixi %s. App-ku wuxuu ku tusayaa meesha laga bixiyo, bogga lacag bixinta ee xirmadaada.',
        'invalid_name': 'Fadlan soo dir oo keliya magaca buuxa ee qofka lacagta bixiyay. Tusaale: Abebe Kebede',
        'send_text': 'Halkan qoraal oo keliya ayaan akhrin karaa, ma akhrin karo sawir ama fayl.',
        'status_pending': 'Waxaan hubinaynaa lacagtii aad ku bixisay %s (ID Codsi: %s). Koodkaaga halkan ayaa laguugu soo diri doonaa. Uma baahnid inaad mar kale bixiso.',
        'help': 'Sida loo iibsado xirmo:\n1. Soo dir /start oo dooro xirmada\n2. La wadaag lambarka taleefankaaga\n3. Ku bixi CBE ama Telebirr. App-ka ayaa ku tusaya meesha\n4. Ii soo dir magaca qofka bixiyay, ka dibna SMS-ka lacag bixinta\n5. Waan hubinaynaa, ka dibna koodka app-ka ayaan kuu soo diraynaa\n\n/start - iibso xirmo\n/myaccess - arag koodkaaga ama xaaladda lacagta\n/language - beddel luqadda\n/cancel - jooji oo dib u bilow',
        'channel_lock': '🎉 *Lacagtii aad ku bixisay %s waa la ansixiyay!*\n\nHal tallaabo ayaa ka hadhay si aad koodka u hesho:\n1. Ku biir kanaalkeena @temhiroapp\\_official\n2. Soo noqo oo taabo badhanka labaad',
        'join_first': '👋 Soo dhowow! Bot-kan waxaa loogu talagalay oo keliya xubnaha kanaalkeena.\n\n1. Ku biir @temhiroapp_official\n2. Soo noqo oo taabo badhanka labaad',
        'btn_joined': '✅ 2. Waan ku biiray',
        'btn_join': '📢 1. Ku biir kanaalka',
        'btn_claim': '✅ 2. Hel koodkayga',
        'btn_language': '🌐 Beddel luqadda',
        'btn_back': '🔙 Dib u noqo',
        'choose_stream': '🎓 Freshman: dooro qaybtaada',
        'choose_plan': 'Dooro simistarkaaga:',
        'choose_dept': 'Dooro waaxdaada:',
        'choose_semester': 'Dooro simistarka:',
        'pick_courses': 'Taabo koorsooyinka aad rabto, ilaa %s. Koorso kasta waa %s.',
        'picked': 'Koorsooyinkaaga:',
        'order_courses': 'Dalbo %s: %s',
        'other_semester': 'Simistar kale',
        'courses_full': 'Hal mar waxaad dalban kartaa ilaa %s koorso.',
        'exit_courses': 'Koorsooyinka imtixaankan bixitaanka:',
        'choose_uni': '📚 UAT: dooro jaamacaddaada',
        'natural': 'Sayniska Dabiiciga',
        'social': 'Sayniska Bulshada',
        'sem1': 'Simistar 1',
        'sem2': 'Simistar 2',
        'full_year': 'Sannad buuxa',
        'year': 'Sannadka %s',
        'not_on_sale': '%s weli diyaar ma aha, sidaas darteed lama iibiyo. Fadlan ha bixin lacagteeda. Waxaad dooran kartaa xirmo kale:',
        'order_summary': 'Dalabkaaga app-ka:\n\nXirmo: %s\nQiimaha: %s\n\nMa sax baa?',
        'not_your_phone': 'Kani ma aha nambarka telefonka ee akoonkan Telegram. Fadlan taabo batoonka "La Wadaag Nambarka Telefonka" si aad u wadaagto nambarkaaga.',
        'duplicate_payment': 'Lacag bixintan hore ayaa loogu isticmaalay iibsi kale. Fadlan hubi oo soo dir SMS-ka ama link-ga rasiidka ee saxda ah. Haddii ay qalad tahay, la xiriir taageerada.',
        'phone_saved': 'Mahadsanid, nambarkaaga telefonka waa la xaqiijiyay. App-ka gudihiisa ku isticmaal nambarkan iyo koodkaaga. Soo dir /myaccess si aad u aragto koodkaaga.',
        'channel_first': 'Fadlan marka hore ku biir @temhiroapp_official, dabadeed mar kale taabo batoonka.',
        'try_later': 'Hadda ma xaqiijin karno xubinnimadaada kanaalka. Fadlan isku day mar kale dhowr daqiiqo kadib.',
        'btn_confirm_order': '✅ Haa, sii wad',
        'btn_cancel_order': '❌ Jooji',
        'lang_select': 'Fadlan dooro luqadda aad doorbideyso:',
        'start': 'Ku soo dhowaw App-ka Waxbarashada ee Temhiro! Fadlan dooro xirmo (package) si aad u jarayso:',
        'package_chosen': 'Xirmo: %s\nQiimaha: %s\nFadlan la wadaag nambarkaaga telefonka adigoo kullanaya batoonka hoose:',
        'share_phone_btn': '📱 La Wadaag Nambarka Telefonka',
        'invalid_phone': 'Fadlan isticmaal batoonka rasmiga ah ee "La Wadaag Nambarka Telefonka" ee hoose.',
        'ask_proof': 'Tallaabo 2 / 2\n\nIi soo dir SMS-ka aad ka heshay CBE (bangiga) ama Telebirr markaad bixisay ka dib:\n1. Fur SMS-ka\n2. Koobiyee fariinta oo dhan\n3. Halkan ku dheji oo soo dir\n\nSMS ma haysatid? Soo dir link-ga rasiidka.',
        'invalid_proof': 'Taasi uma eka fariin lacag bixin. Fadlan koobiyee SMS-ka oo dhan ee ka yimid CBE ama Telebirr oo halkan ku dheji, ama soo dir link-ga rasiidka oo buuxa.',
        'submitted_pending': 'Mahadsanid! Waxaan hubinaynaa in lacagtaadu soo gaartay (ID Codsi: %s). Marka la xaqiijiyo, koodkaaga halkan ayaad ka heli doontaa.',
        'already_approved': 'Waxaad horay u leedahay rasiidh la ansixiyay (ID Request: %s). Soo dir /myaccess si aad u eegto koodka voucher-kaaga.',
        'myaccess_redeemed': 'Voucher-kaaga waxaa la furay %s.',
        'myaccess_voucher': 'Voucher-kaaga %s:\nErayga: %s',
        'no_voucher': 'Laguma helin voucher firfircoon. Isticmaal /start si aad u doorato xirmo una isdhaafiso.',
        'cancelled': 'Hawshii waa la baabi\'iyay. Soo dir /start si aad dib ugu start gareyso.',
        'approved_msg': '🎉 *Lacag bixintaada ee %s waa la ansixiyay!*\n\n📱 *Nambarka Telefonka:*\n%s\n\n🔑 *Koodka Voucher-ka:*\n%s\n\n*Waxa la sameeyo:*\n1. Nambarkaaga iyo koodkaagu way qarsoon yihiin. Taabo badhanka hoose si aad u *aragto*.\n2. Isla badhanka mar kale taabo si aad u *koobiyeyso*.\n3. App-ka Temhiro ka fur bogga lacag bixinta ee xirmadaada. Ku dheji nambarkaaga iyo koodkaaga, kadibna fur.\n\nKoodku hal mar oo keliya ayuu shaqeeyaa, ha la wadaagin cid kale.',
        'btn_show_phone': '👁 Tus nambarkayga',
        'btn_show_code': '👁 Tus koodkayga',
        'copy_phone': '📱 %s',
        'copy_code': '🔑 %s',
        'btn_copy_phone': '📋 Koobi Garayso Nambarka Telefonka',
        'btn_copy_code': '🔑 Koobi Garayso Koodka Voucher-ka',
        'rejected_msg': '❌ Codsigaaga lacag bixinta ee %s waxaa soo diiday maamulaha (ID Request: %s). Haddii aad u meel dhagaxdo in tani tahay qalad, fadlan la xiriir taageerada.',
        'approved_pending_pool': 'Lacag bixintaada ee %s waa la ansixiyay! Kooxda taageerada waxay kuu soo diri doonaan koodka voucher-ka dhowaan (ID Request: %s).',
    },
    'ti': {
        'ask_name': 'ስጉምቲ 1 ካብ 2\n\nምሉእ ስም ናይቲ ዝኸፈለ ሰብ ስደዱለይ።\n\nክሳብ ሕጂ ኣይከፈልኩምን? መጀመርታ %s ክፈሉ። ኣበይ ከም እትኸፍሉ ኣብቲ መተግበሪ፣ ኣብ ገጽ ክፍሊት ናይ ጥቕልኹም ይርአ።',
        'invalid_name': 'በጃኹም ምሉእ ስም ናይቲ ዝኸፈለ ሰብ ጥራይ ስደዱ። ኣብነት: Abebe Kebede',
        'send_text': 'ኣብዚ ጽሑፍ ጥራይ እየ ከንብብ ዝኽእል፣ ስእሊ ወይ ፋይል ኣይኮነን።',
        'status_pending': 'ን%s ዝኸፈልክምዎ ነረጋግጽ ኣለና (መለለዪ ሕቶ: %s)። ኮድኩም ኣብዚ ክለኣኸልኩም እዩ። ዳግማይ ምኽፋል ኣየድልን።',
        'help': 'ፓኬጅ ብኸመይ ይግዛእ:\n1. /start ስደዱ እሞ ፓኬጅ ምረጹ\n2. ቁጽሪ ስልክኹም ኣካፍሉ\n3. ብCBE ወይ ብቴሌብር ክፈሉ። ኣበይ ከም እትኸፍሉ እቲ መተግበሪ የርኢ\n4. ስም ናይቲ ዝኸፈለ ሰብ፣ ድሕሪኡ SMS ናይ ክፍሊት ስደዱለይ\n5. ኣረጋጊጽና ኮድ ናይ መተግበሪ ክንሰደልኩም ኢና\n\n/start - ፓኬጅ ንምግዛእ\n/myaccess - ኮድኩም ወይ ኩነታት ክፍሊት ንምርኣይ\n/language - ቋንቋ ንምቕያር\n/cancel - ኣቋሪጽኩም ዳግማይ ንምጅማር',
        'channel_lock': '🎉 *ን%s ዝኸፈልክምዎ ክፍሊት ጸዲቑ!*\n\nኮድኩም ንምርካብ ሓደ ስጉምቲ ጥራይ ተሪፉ:\n1. ናብ ቻናልና @temhiroapp\\_official ተጸንበሩ\n2. ተመሊስኩም ነቲ ካልኣይ መልጎም ጠውቑ',
        'join_first': '👋 እንቋዕ ብደሓን መጻእኩም! እዚ ቦት ንኣባላት ቻናልና ጥራይ እዩ።\n\n1. ናብ @temhiroapp_official ተጸንበሩ\n2. ተመሊስኩም ነቲ ካልኣይ መልጎም ጠውቑ',
        'btn_joined': '✅ 2. ተጸንቢረ ኣለኹ',
        'btn_join': '📢 1. ናብ ቻናል ተጸንበሩ',
        'btn_claim': '✅ 2. ኮደይ ኣምጽእ',
        'btn_language': '🌐 ቋንቋ ቀይር',
        'btn_back': '🔙 ተመለስ',
        'choose_stream': '🎓 ፍሬሽማን: ዘርፍኹም ምረጹ',
        'choose_plan': 'ሴሚስተርኩም ምረጹ:',
        'choose_dept': 'ዲፓርትመንትኩም ምረጹ:',
        'choose_semester': 'ሴሚስተር ምረጹ:',
        'pick_courses': 'እትደልይዎም ኮርሳት ጠውቑ፣ ክሳብ %s። ሓደ ኮርስ %s እዩ።',
        'picked': 'ዝመረጽክምዎም ኮርሳት:',
        'order_courses': '%s ኣዝዙ: %s',
        'other_semester': 'ካልእ ሴሚስተር',
        'courses_full': 'ብሓደ ግዜ ክሳብ %s ኮርሳት ክትእዝዙ ትኽእሉ።',
        'exit_courses': 'ኣብዚ መውጽኢ ፈተና ዘለዉ ኮርሳት:',
        'choose_uni': '📚 UAT: ዩኒቨርሲቲኹም ምረጹ',
        'natural': 'ተፈጥሮ ሳይንስ',
        'social': 'ማሕበራዊ ሳይንስ',
        'sem1': 'ሴሚስተር 1',
        'sem2': 'ሴሚስተር 2',
        'full_year': 'ምሉእ ዓመት',
        'year': '%s ዓመት',
        'not_on_sale': '%s ገና ስለዘይተዳለወ ንመሸጣ ኣይቀረበን። በጃኹም ንዕኡ ኣይትኽፈሉ። ካልእ ፓኬጅ ክትመርጹ ትኽእሉ ኢኹም:',
        'order_summary': 'ካብ መተግበሪ ዝኣዘዝክምዎ:\n\nፓኬጅ: %s\nዋጋ: %s\n\nትኽክል ድዩ?',
        'not_your_phone': 'እዚ ናይዚ ቴሌግራም ኣካውንት ቁጽሪ ስልኪ ኣይኮነን። በጃኹም ናይ ገዛእ ርእስኹም ቁጽሪ ንምክፋል "ቁጽሪ ስልኺ ኣካፍል" ዝብል መላገቢ ጠውቑ።',
        'duplicate_payment': 'እዚ ክፍሊት ንካልእ ዕድጊ ተጠቒምሉ እዩ። በጃኹም ኣረጋጊጽኩም ትኽክለኛ SMS ወይ ሊንክ ደረሰኝ ስደዱ። ጌጋ እንተኾይኑ ንደጋፊ ኣገልግሎት ኣዘራርቡ።',
        'phone_saved': 'የቐንየልና፣ ቁጽሪ ስልክኹም ተረጋጊጹ ኣሎ። ኣብቲ መተግበሪ እዚ ቁጽሪ ምስ ኮድኩም ተጠቐሙ። ኮድኩም ንምርኣይ /myaccess ልኣኹ።',
        'channel_first': 'በጃኹም መጀመርታ ናብ @temhiroapp_official ተጸንበሩ፣ ድሕሪኡ ነቲ መላገቢ እንደገና ጠውቑ።',
        'try_later': 'ሕጂ ኣባልነትኩም ኣብቲ ቻነል ከነረጋግጽ ኣይከኣልናን። በጃኹም ድሕሪ ቁሩብ ደቓይቕ እንደገና ፈትኑ።',
        'btn_confirm_order': '✅ እወ፣ ቀጽል',
        'btn_cancel_order': '❌ ሰርዝ',
        'lang_select': 'በጃኹም ዝመርጽዎ ቋንቋ ይረዩ:',
        'start': 'እንካዕ ናብ ናይ ተምህሮ መጽናዕቲ መተግበሪ ብደሓን መጻእኹም! ንምቕጻል በጃኹም ፓኬጅ ይረዩ:',
        'package_chosen': 'ፓኬጅ: %s\nዋጋ: %s\nበጃኹም ኣብ ታሕቲ ዘሎ መላገቢ ብምጥቃም ቁጽሪ ስልኽኩም ኣካፍሉ:',
        'share_phone_btn': '📱 ቁጽሪ ስልኺ ኣካፍል',
        'invalid_phone': 'በጃኹም ኣብ ታሕቲ ዘሎ ወግዓዊ "ቁጽሪ ስልኺ ኣካፍል" መላገቢ ይጠቀሙ።',
        'ask_proof': 'ስጉምቲ 2 ካብ 2\n\nድሕሪ ምኽፋልኩም ካብ CBE (ባንክ) ወይ ካብ ቴሌብር ዝመጸኩም SMS ስደዱለይ:\n1. ነቲ SMS ክፈትዎ\n2. ንምሉእ መልእኽቲ ኮፒ ግበሩ\n3. ኣብዚ ለጢፍኩም ስደዱ\n\nSMS የብልኩምን? ሊንክ ናይቲ ደረሰኝ ስደዱ።',
        'invalid_proof': 'እዚ መልእኽቲ ክፍሊት ኣይመስልን። በጃኹም ካብ CBE ወይ ቴሌብር ዝመጸ ምሉእ SMS ኮፒ ጌርኩም ኣብዚ ለጥፉ፣ ወይ ምሉእ ሊንክ ናይቲ ደረሰኝ ስደዱ።',
        'submitted_pending': 'የቐንየልና! ክፍሊትኩም ከም ዝበጽሐ ነረጋግጽ ኣለና (መለለዪ ሕቶ: %s)። ምስ ተረጋገጸ ኮድኩም ኣብዚ ክበጽሓኩም እዩ።',
        'already_approved': 'ኣቐዲሙ ዝጸደቐ ዓደግቲ ኣለኩም (ጥያቄ መለያ: %s)። ናይ መቤዠያ ኮድኩም ንምርኣይ /myaccess ይላኹ።',
        'myaccess_redeemed': 'ናይ መቤዠያ ኮድኩም ኣብ %s ተወሲዱ እዩ።',
        'myaccess_voucher': 'ናይ %s መቤዠያ ኮድኩም:\nኮድ: %s',
        'no_voucher': 'ዝኾነ ንጡፍ ናይ መቤዠያ ኮድ ኣይተረኸበን። ፓኬጅ ንምምራፅን ንምምዝጋብን /start ይላኹ።',
        'cancelled': 'እቲ መስርሕ ተሰሪዙ እዩ። እንደገና ንምጅማር /start ይላኹ።',
        'approved_msg': '🎉 *ናይ %s ክፍሊትኩም ጸዲቑ ኣሎ!*\n\n📱 *ቁጽሪ ስልኪ:*\n%s\n\n🔑 *ናይ መቤዠያ ኮድ:*\n%s\n\n*እንታይ ክትገብሩ ኣለኩም:*\n1. ቁጽርኹምን ኮድኩምን ተሓቢኦም ኣለዉ። *ንምርኣይ* ኣብ ታሕቲ ዘሎ መልጎም ጠውቑ።\n2. *ኮፒ ንምግባር* ነቲ ባዕሉ መልጎም ደጊምኩም ጠውቑ።\n3. ኣብ ተምህሮ መተግበሪ ናይ ጥቕልኹም ገጽ ክፍሊት ክፈቱ። ቁጽሪ ስልክኹምን ኮድኩምን ለጢፍኩም ክፈቱ።\n\nእቲ ኮድ ሓደ ግዜ ጥራይ ስለ ዝሰርሕ ንኻልእ ሰብ ኣይትሃቡ።',
        'btn_show_phone': '👁 ቁጽሪ ስልከይ ኣርኢ',
        'btn_show_code': '👁 ኮደይ ኣርኢ',
        'copy_phone': '📱 %s',
        'copy_code': '🔑 %s',
        'btn_copy_phone': '📋 ቁጽሪ ስልኺ ኮፒ ግበሩ',
        'btn_copy_code': '🔑 ናይ መቤዠያ ኮድ ኮፒ ግበሩ',
        'rejected_msg': '❌ ን %s ዝኣቐረብክምዎ ናይ ክፍሊት ሕቶ ብኣካየዲ ውድቂ ኾይኑ ኣሎ (ጥያቄ መለያ: %s)። ጌጋ እዩ ኢልኩም እንተኣሚንኩም በጃኹም ናይ ደጋፊ ኣገልግሎት ኣነጋግሩ።',
        'approved_pending_pool': 'ናይ %s ክፍሊትኩም ጸድቑ ኣሎ! ናይ ደጋፊ ቡድና ኣብ ቐረባ እዋን ናይ መቤዠያ ኮድኩም ክልእኽ እዩ (ጥያቄ መለያ: %s)።',
    },
}

def get_user_lang(user_id):
    data = read_json(USERS_FILE, default_users())
    user_info = (data.get('users') or {}).get(str(user_id)) or {}
    return user_info.get('language') or 'en'

def set_user_lang(user_id, lang_code):
    def _mutate(data):
        users = data.setdefault('users', {})
        user_entry = users.setdefault(str(user_id), {'id': user_id})
        user_entry['language'] = lang_code
        return True
    mutate_json(USERS_FILE, default_users(), _mutate)

def get_msg(user_id, key, *args):
    lang = get_user_lang(user_id) if user_id else 'en'
    text = MESSAGES.get(lang, MESSAGES['en']).get(key) or MESSAGES['en'].get(key, '')
    if args:
        try:
            return text % args
        except Exception:
            return text
    return text

def build_language_keyboard():
    rows = []
    keys = list(LANGUAGES.keys())
    for i in range(0, len(keys), 2):
        row = [{'text': LANGUAGES[k], 'callback_data': 'lang:%s' % k} for k in keys[i:i+2]]
        rows.append(row)
    return {'inline_keyboard': rows}

def _back_button(user_id, target):
    return [{'text': get_msg(user_id, 'btn_back'), 'callback_data': target}]

def build_freshman_stream_keyboard(user_id=None):
    return {'inline_keyboard': [
        [{'text': '🧪 ' + get_msg(user_id, 'natural'), 'callback_data': 'freshman:nat'}],
        [{'text': '📐 ' + get_msg(user_id, 'social'), 'callback_data': 'freshman:soc'}],
        _back_button(user_id, 'cat:main'),
    ]}

def _price_button(label, product_id):
    return [{'text': '%s: %s' % (label, format_money(get_product_price(product_id))),
             'callback_data': 'package:%s' % product_id}]

def build_plan_keyboard(prefix, back='cat:main', user_id=None):
    return {'inline_keyboard': [
        _price_button(get_msg(user_id, 'sem1'), prefix + '_sem1'),
        _price_button(get_msg(user_id, 'sem2'), prefix + '_sem2'),
        _price_button(get_msg(user_id, 'full_year'), prefix + '_full_year'),
        _back_button(user_id, back),
    ]}

def build_uat_keyboard(user_id=None):
    rows = [_price_button(CANONICAL_PRODUCTS[key]['label'], key)
            for key in ('aau_uat', 'uat_aastu_astu', 'uat_all')]
    return {'inline_keyboard': rows + [_back_button(user_id, 'cat:main')]}

def build_remedial_keyboard(user_id=None):
    return {'inline_keyboard': [
        _price_button('🧪 ' + get_msg(user_id, 'natural'), 'remedial_natural'),
        _price_button('📐 ' + get_msg(user_id, 'social'), 'remedial_social'),
        _back_button(user_id, 'cat:main'),
    ]}

def department_label(dept):
    return dict((key, label) for label, key in UNIVERSITY_DEPARTMENTS)[dept]

def build_department_keyboard(prefix, user_id=None):
    return {'inline_keyboard': [[{'text': label, 'callback_data': '%s:%s' % (prefix, key)}] for label, key in UNIVERSITY_DEPARTMENTS]
            + [_back_button(user_id, 'cat:main')]}

# The courses a buyer picks are kept in the buttons themselves, as three signs for each course, so nothing has to be stored.
def _courses_by_sign(dept):
    return {course_sign(course): course for course in UNIVERSITY_COURSES[dept] if course not in EMPTY_COURSES}

def _semesters(dept):
    """[(year, semester)] that have courses. A course id names both, as in bais_y2_s1_mgmt."""
    return sorted({re.search(r'_y(\d)_s(\d)_', course).groups() for course in UNIVERSITY_COURSES[dept] if course not in EMPTY_COURSES})

def _picked_courses(dept, joined):
    """The signs of real courses only, in the order the order id needs."""
    known = _courses_by_sign(dept)
    return sorted({joined[i:i + 3] for i in range(0, len(joined), 3)} & set(known))[:MAX_COURSES]

def picked_product_id(dept, signs):
    if len(signs) == 1:
        return 'university_%s_course_%s' % (dept, _courses_by_sign(dept)[signs[0]])
    return 'university_%s_set_%s' % (dept, ''.join(signs))

def _picked_text(dept, signs, user_id):
    known = _courses_by_sign(dept)
    return ['', get_msg(user_id, 'picked')] + ['✅ ' + UNIVERSITY_COURSES[dept][known[sign]] for sign in signs] if signs else []

def _order_courses_button(dept, signs, user_id):
    if not signs:
        return []
    price = format_money(get_product_price(picked_product_id(dept, signs)))
    return [[{'text': '🛒 ' + get_msg(user_id, 'order_courses', len(signs), price), 'callback_data': 'cbuy:%s:%s' % (dept, ''.join(signs))}]]

def build_semesters_page(dept, signs=(), user_id=None):
    rows = [[{'text': '%s, %s' % (get_msg(user_id, 'year', year), get_msg(user_id, 'sem' + semester)),
              'callback_data': 'cs:%s:%s%s:%s' % (dept, year, semester, ''.join(signs))}] for year, semester in _semesters(dept)]
    text = '\n'.join([department_label(dept), get_msg(user_id, 'choose_semester')] + _picked_text(dept, signs, user_id))
    return text, {'inline_keyboard': rows + _order_courses_button(dept, signs, user_id) + [_back_button(user_id, 'cat:university')]}

def build_courses_page(dept, year, semester, signs=(), user_id=None):
    rows = []
    for sign, course in ((course_sign(course), course) for course in UNIVERSITY_COURSES[dept]
                         if '_y%s_s%s_' % (year, semester) in course and course not in EMPTY_COURSES):
        after = [s for s in signs if s != sign] if sign in signs else sorted([*signs, sign])
        rows.append([{'text': ('✅ ' if sign in signs else '⬜ ') + UNIVERSITY_COURSES[dept][course],
                      'callback_data': 'cs:%s:%s%s:%s' % (dept, year, semester, ''.join(after))}])
    text = '\n'.join([
        '%s: %s, %s' % (department_label(dept), get_msg(user_id, 'year', year), get_msg(user_id, 'sem' + semester)),
        get_msg(user_id, 'pick_courses', MAX_COURSES, format_money(COURSE_PRICE_CENTS)),
        # More courses together are cheaper, which only the prices side by side make clear
        ', '.join('%d = %s' % (count, format_money(courses_price(count))) for count in range(1, MAX_COURSES + 1)),
    ] + _picked_text(dept, signs, user_id))
    return text, {'inline_keyboard': rows + _order_courses_button(dept, signs, user_id) + [
        [{'text': get_msg(user_id, 'other_semester'), 'callback_data': 'cy:%s:%s' % (dept, ''.join(signs))}],
        _back_button(user_id, 'cat:university')]}

def build_exit_page(dept, user_id=None):
    text = '\n'.join([department_label(dept), get_msg(user_id, 'exit_courses')] + ['• ' + name for name in EXIT_COURSES[dept]])
    return text, {'inline_keyboard': [
        [{'text': '%s: %s' % (CANONICAL_PRODUCTS['exit-exam']['label'], format_money(get_product_price('exit-exam'))), 'callback_data': 'ebuy:%s' % dept}],
        _back_button(user_id, 'cat:exit')]}

def build_coc_keyboard():
    departments = [
        ('🩺 Medicine COC Exam', 'coc_medicine'),
        ('🦷 Dental Medicine COC Exam', 'coc_dentistry'),
        ('💊 Pharmacy COC Exam', 'coc_pharmacy'),
        ('💉 Anaesthesia COC Exam', 'coc_anaesthesia'),
        ('⚖️ Law COC Exam', 'coc_law'),
    ]
    rows = [_price_button(label, key) for label, key in departments]
    rows.append([{'text': '🔙 Back to Categories', 'callback_data': 'cat:main'}])
    return {'inline_keyboard': rows}

def build_package_keyboard(user_id=None):
    rows = [[
        {'text': '%s: %s' % (pkg['label'], format_money(pkg['priceCents'], pkg['currency'])),
         'callback_data': 'cat:exit' if pkg['key'] == 'exit-exam' else 'package:%s' % pkg['key']}
    ] for pkg in load_packages() if is_on_sale(pkg['key']) or pkg['key'] in MENU_ONLY]
    # Not in the package list, because the list saved on the server is older than this package
    rows.insert(1, [{'text': 'Remedial: %s' % format_money(get_product_price('remedial_natural')), 'callback_data': 'package:remedial'}])
    if COC_ON_SALE:
        rows.append([{'text': 'COC Exam Preparation', 'callback_data': 'package:coc'}])
    if user_id:
        rows.append([{'text': get_msg(user_id, 'btn_language'), 'callback_data': 'change_lang'}])
    return {'inline_keyboard': rows}

def build_phone_share_keyboard(user_id=None):
    btn_text = get_msg(user_id, 'share_phone_btn') if user_id else '📱 Share Phone Number'
    return {
        'keyboard': [[{'text': btn_text, 'request_contact': True}]],
        'resize_keyboard': True,
        'one_time_keyboard': True,
    }

def get_start_message(user_id=None):
    return get_msg(user_id, 'start') if user_id else MESSAGES['en']['start']

# ---------------------------------------------------------------------------
# Message Builders
# ---------------------------------------------------------------------------

def escape_md(value):
    """Escape text for Telegram's Markdown so a name like some_user cannot break the message."""
    return re.sub(r'([_*`\[])', r'\\\1', str(value if value is not None else ''))

def build_request_message(request, warnings=()):
    user = request.get('user') or {}
    phone = request.get('phone') or {}
    phone_text = phone.get('number') or 'n/a'
    phone_verified = ' (verified)' if phone.get('verified') else ' (unverified)'
    full_name = ('%s %s' % (user.get('firstName') or '', user.get('lastName') or '')).strip()
    link, sms = request.get('transactionLink'), request.get('paymentSms')
    details = read_sms_details(sms)
    # Bold labels, plain values: Telegram allows no escaped sign inside bold text
    proof = ['*%s:* %s' % (label, escape_md(value)) for label, value in (
        ('Sender in the SMS', details['sender']),
        ('Amount sent', details['amount'] and details['amount'] + ' ETB'),
        ('Sent to', details['receiver'] and re.sub(r'\*+', '…', details['receiver']))) if value]
    if link:
        proof.append('*Receipt:* %s' % escape_md(link))
    # The whole SMS only when something could not be read from it
    if sms and not (details['sender'] and details['amount'] and link):
        proof += ['', '*Payment SMS:*', escape_md(sms)]
    return '\n'.join([
        '📌 *Did you get this payment?*',
        '',
        '*Package:* %s, %s' % (escape_md(request.get('packageLabel')), format_money(request.get('priceCents'), request.get('currency'))),
        '*Name they typed:* %s' % (escape_md(request.get('name') or full_name)),
        '*Paid with:* %s' % escape_md(request.get('paymentMethodLabel') or 'not known, see the message'),
        *(['*Department:* %s' % escape_md(department_label(request['examDepartment']))] if request.get('examDepartment') in EXIT_COURSES else []),
        *(['Transaction ID: `%s`' % request['transactionId']] if request.get('transactionId') else []),
        '',
        *proof,
        '',
        'Telegram User: %s (`%s`)' % (escape_md('@' + user['username']) if user.get('username') else 'no username', user.get('id')),
        'Phone: `%s`%s' % (phone_text, phone_verified),
        'Request ID: `%s`' % request.get('requestId'),
        *(['', *map(escape_md, warnings)] if warnings else []),
        '',
        'Look in your own CBE or Telebirr account first. An SMS can be edited.',
    ])

def build_pending_message(request):
    user_id = request.get('userId')
    return get_msg(user_id, 'submitted_pending', request.get('requestId'))

def build_status_pending_message(request):
    return get_msg(request.get('userId'), 'status_pending', request.get('packageLabel'), request.get('requestId'))

def build_approved_pending_voucher_message(request):
    user_id = request.get('userId')
    return get_msg(user_id, 'approved_pending_pool', request.get('packageLabel'), request.get('requestId'))

def build_rejected_message(request):
    user_id = request.get('userId')
    return get_msg(user_id, 'rejected_msg', request.get('packageLabel'), request.get('requestId'))

def build_approved_channel_lock_message(package_label, request_id, user_id=None):
    text = get_msg(user_id, 'channel_lock', escape_md(package_label))
    return text, {'inline_keyboard': [
        [{'text': get_msg(user_id, 'btn_join'), 'url': 'https://t.me/temhiroapp_official'}],
        [{'text': get_msg(user_id, 'btn_claim'), 'callback_data': 'claim_voucher:%s' % request_id}],
    ]}

def build_join_first_message(user_id):
    return get_msg(user_id, 'join_first'), {'inline_keyboard': [
        [{'text': get_msg(user_id, 'btn_join'), 'url': 'https://t.me/temhiroapp_official'}],
        [{'text': get_msg(user_id, 'btn_joined'), 'callback_data': 'joined'}],
        [{'text': get_msg(user_id, 'btn_language'), 'callback_data': 'change_lang'}],
    ]}


HIDDEN = '••••••••'


def build_approved_message(package_label, voucher_phrase, user_id=None, phone_number=None, request_id=None, shown='pc'):
    """The buyer's phone number and code. What is not in `shown` ('p' phone, 'c' code) stays hidden.

    Each has one button: it shows the value first, and once shown it copies it.
    Without a request there is nothing to look the values up by, so both are shown.
    """
    if not request_id:
        shown = 'pc'
    rows, lines = [], []
    for part, name, value in (('p', 'phone', phone_number), ('c', 'code', voucher_phrase)):
        is_shown = part in shown
        lines.append(('`%s`' % value if is_shown else HIDDEN) if value else 'N/A')
        if value and is_shown:
            rows.append([{'text': get_msg(user_id, 'btn_copy_' + name), 'copy_text': {'text': value}}])
        elif value:
            both = ''.join(p for p in 'pc' if p in shown or p == part)
            rows.append([{'text': get_msg(user_id, 'btn_show_' + name), 'callback_data': 'show_%s:%s' % (both, request_id)}])
    return get_msg(user_id, 'approved_msg', escape_md(package_label), *lines), {'inline_keyboard': rows}


def build_pending_assignment_message(pending):
    lines = ['Approved purchases waiting for voucher assignment:']
    if not pending:
        lines.append('(none)')
    for index, req in enumerate(pending, start=1):
        user = req.get('user') or {}
        phone = (req.get('phone') or {}).get('number') or 'n/a'
        verified = ' (verified)' if (req.get('phone') or {}).get('verified') else ' (unverified)'
        full_name = ('%s %s' % (user.get('firstName') or '', user.get('lastName') or '')).strip()
        lines.append('%d. %s | %s | %s | @%s | %s%s'
                     % (index, req.get('requestId'), req.get('packageLabel'), full_name,
                        user.get('username') or 'no_username', phone, verified))
    return '\n'.join(lines)

def notify_admin(request):
    if not ADMIN_CHAT_ID:
        raise RuntimeError('Missing ADMIN_CHAT_ID in environment')
    warnings = []
    others = requests_with_same_payment(request, request.get('requestId'))
    if others:
        warnings.append('⚠️ WARNING: this payment is also used in request %s. Check who really paid.' % (
            ', '.join(req.get('requestId') for req in others)))
    # Real messages of the bank also end with a feedback link, so only a message without a receipt link is suspicious.
    amount = read_sms_details(request.get('paymentSms')).get('amount')
    if amount:
        try:
            paid_cents = round(float(amount.replace(',', '')) * 100)
        except ValueError:
            paid_cents = None
        if paid_cents is not None and paid_cents != request.get('priceCents'):
            warnings.append('⚠️ WARNING: the SMS amount (%s ETB) is not the package price (%s).' % (
                amount, format_money(request.get('priceCents'), request.get('currency'))))
    if not request.get('transactionLink') and LINK_IN_TEXT.search(request.get('paymentSms') or ''):
        warnings.append('⚠️ WARNING: there is a link in this message that is not from CBE or Telebirr. Do not open it.')
    send_message(ADMIN_CHAT_ID, build_request_message(request, warnings), parse_mode='Markdown', reply_markup={
        'inline_keyboard': [[
            {'text': '✅ Yes, I got it', 'callback_data': 'approve:%s' % request['requestId']},
            {'text': '❌ No, I did not', 'callback_data': 'reject:%s' % request['requestId']},
        ]]
    })


# ---------------------------------------------------------------------------
# Voucher pools
# ---------------------------------------------------------------------------


VOUCHER_ALPHABET = '23456789ABCDEFGHJKLMNPQRSTUVWXYZ'


def _new_voucher_code():
    return ''.join(secrets.choice(VOUCHER_ALPHABET) for _ in range(12))


def issue_voucher(pool_key, details):
    """Create the voucher for a request and record its owner in one step.

    Codes an admin added with /addvouchers are used first; otherwise a new
    random code is made. The lists in phrases/ are not used: they are in the
    repository, so anyone who has seen it knows them."""
    def _issue(data):
        issued = data.setdefault('issued', {})
        for entry in issued.values():
            if entry.get('requestId') == details['requestId']:
                return dict(entry)

        pool = data.setdefault('packages', {}).setdefault(pool_key, {})
        for old_list in ('unused', 'available'):
            pool.pop(old_list, None)
        code = None
        added = pool.get('phrases') or []
        while added and code is None:
            candidate = str(added.pop(0))
            code = candidate if candidate not in issued else None
        while code is None or code in issued:
            code = _new_voucher_code()
        issued[code] = dict(details, phrase=code, extra='')
        return dict(issued[code])

    return mutate_json(VOUCHERS_FILE, default_vouchers(), _issue)


def add_vouchers(pool_key, codes):
    """Queue admin-supplied codes. Returns how many were new."""
    def _add(data):
        issued = data.setdefault('issued', {})
        queued = data.setdefault('packages', {}).setdefault(pool_key, {}).setdefault('phrases', [])
        fresh = [c for c in dict.fromkeys(codes) if c not in queued and c not in issued]
        queued.extend(fresh)
        return len(fresh)

    return mutate_json(VOUCHERS_FILE, default_vouchers(), _add)


def get_vouchers_for_user(user_id):
    """The user's vouchers: unused ones first, then the newest first."""
    issued = read_json(VOUCHERS_FILE, default_vouchers()).get('issued') or {}
    entries = [entry for entry in issued.values()
               if str(entry.get('ownerId')) == str(user_id)
               and normalize_voucher_status(entry) in ('assigned', 'issued', 'redeemed')]
    entries.sort(key=lambda item: (not item.get('redeemed'), str(item.get('assignedAt') or '')), reverse=True)
    return entries


def normalize_voucher_status(entry):
    if entry.get('redeemed'):
        return 'redeemed'
    if entry.get('disbursed') or entry.get('sent'):
        return 'disbursed'
    if entry.get('assigned'):
        return 'assigned'
    return 'issued'


# ---------------------------------------------------------------------------
# Redemption API helpers
# ---------------------------------------------------------------------------


def verify_init_data(init_data):
    """Validate a Telegram Mini App initData string.

    Returns the parsed user object (dict) when the data is authentic and
    within INIT_DATA_MAX_AGE_SECONDS, otherwise returns None.

    initData format (urlencoded pairs, sorted, joined with '\\n'):
        auth_date=<unix>\\nquery_id=<..>\\nuser=<urlencoded-json>...&hash=<sha256>
    The hash is the HMAC-SHA256 of that signature string using a secret key
    derived from the bot token.
    """
    if not init_data or not TELEGRAM_BOT_TOKEN:
        return None

    try:
        parsed = dict(parse_qsl(str(init_data), keep_blank_values=True, strict_parsing=True))
    except ValueError:
        return None

    received_hash = parsed.pop('hash', None)
    if not received_hash:
        return None

    auth_date = parsed.get('auth_date')
    try:
        if abs(int(auth_date) - time.time()) > INIT_DATA_MAX_AGE_SECONDS:
            return None
    except (TypeError, ValueError):
        return None

    signature = '\n'.join('%s=%s' % (k, parsed[k]) for k in sorted(parsed))
    secret_key = hmac.new(b'WebAppData', TELEGRAM_BOT_TOKEN.encode('utf-8'), hashlib.sha256).digest()
    expected_hash = hmac.new(secret_key, signature.encode('utf-8'), hashlib.sha256).hexdigest()
    if not hmac.compare_digest(expected_hash, received_hash):
        return None

    try:
        user = json.loads(parsed.get('user', '{}'))
    except ValueError:
        user = None
    return user if isinstance(user, dict) else None


def default_auth_tokens():
    return {'tokens': {}}


def verify_login_widget(data):
    """Validate a Telegram Login Widget / native-login payload.

    The native Android "Login with Telegram" SDK (telegram-login-android)
    returns a signed set of fields: id, first_name, last_name, username,
    photo_url, auth_date and hash. The hash is an HMAC-SHA256 of the
    sorted key=value pairs using the SHA-256 of the bot token as the key
    (the same scheme as the web Login Widget). Returns the user dict or
    None when the data is not authentic or is stale.
    """
    if not data or not TELEGRAM_BOT_TOKEN:
        return None

    try:
        payload = dict(data)
    except (TypeError, ValueError):
        return None

    received_hash = payload.pop('hash', None)
    if not received_hash:
        return None

    auth_date = payload.get('auth_date')
    try:
        if abs(int(auth_date) - time.time()) > INIT_DATA_MAX_AGE_SECONDS:
            return None
    except (TypeError, ValueError):
        return None

    data_check_string = '\n'.join(
        '%s=%s' % (k, payload[k]) for k in sorted(payload)
    )
    secret_key = hashlib.sha256(TELEGRAM_BOT_TOKEN.encode('utf-8')).digest()
    expected_hash = hmac.new(secret_key, data_check_string.encode('utf-8'), hashlib.sha256).hexdigest()
    if not hmac.compare_digest(expected_hash, received_hash):
        return None

    user_id = payload.get('id')
    if user_id is None:
        return None

    return {
        'id': str(user_id),
        'username': str(payload.get('username') or ''),
        'firstName': str(payload.get('first_name') or ''),
        'lastName': str(payload.get('last_name') or ''),
    }


def issue_auth_token(user_id):
    """Create a short-lived token bound to a Telegram user id."""
    token = secrets.token_urlsafe(32)

    def _store(data):
        data.setdefault('tokens', {})[token] = {
            'userId': str(user_id),
            'expiresAt': utcnow(offset_seconds=AUTH_TOKEN_TTL_SECONDS),
        }
        return token

    mutate_json(AUTH_TOKENS_FILE, default_auth_tokens(), _store)
    return token


def resolve_auth_token(token):
    """Map an auth token back to its Telegram user id, or None if unknown
    or expired."""
    if not token:
        return None
    token = str(token)

    def _read(data):
        entry = (data.get('tokens') or {}).get(token)
        if not entry:
            return None
        try:
            expires_at = datetime.fromisoformat(str(entry.get('expiresAt')).replace('Z', '+00:00'))
        except ValueError:
            return None
        if expires_at < datetime.now(timezone.utc):
            return None
        return str(entry.get('userId'))

    return _read(read_json(AUTH_TOKENS_FILE, default_auth_tokens()))


def default_access_tokens():
    return {'tokens': {}}


def issue_access_token(entitlement):
    """Issue a long-lived app access token bound to an entitlement."""
    token = secrets.token_urlsafe(32)
    now = utcnow()

    def _store(data):
        data.setdefault('tokens', {})[token] = {
            'entitlementId': entitlement.get('entitlementId'),
            'phone': normalize_phone(entitlement.get('phone')),
            'userId': str(entitlement.get('ownerId') or ''),
            'packageKey': entitlement.get('packageKey'),
            'packageLabel': entitlement.get('packageLabel'),
            'issuedAt': now,
            'expiresAt': utcnow(offset_seconds=ACCESS_TOKEN_TTL_SECONDS),
            'revoked': False,
        }
        return token

    mutate_json(ACCESS_TOKENS_FILE, default_access_tokens(), _store)
    return token


def resolve_access_token(token):
    """Return (status, entry) for an access token.

    status is 'valid' | 'unknown' | 'revoked' | 'expired'."""
    token = str(token or '').strip()
    if not token:
        return 'unknown', None

    def _read(data):
        entry = (data.get('tokens') or {}).get(token)
        if not entry:
            return 'unknown', None
        if entry.get('revoked'):
            return 'revoked', entry
        try:
            expires_at = datetime.fromisoformat(str(entry.get('expiresAt')).replace('Z', '+00:00'))
        except ValueError:
            return 'expired', entry
        if expires_at < datetime.now(timezone.utc):
            return 'expired', entry
        return 'valid', entry

    return _read(read_json(ACCESS_TOKENS_FILE, default_access_tokens()))


def revoke_access_token(token):
    token = str(token or '').strip()
    if not token:
        return False

    def _revoke(data):
        entry = (data.get('tokens') or {}).get(token)
        if not entry:
            return False
        entry['revoked'] = True
        entry['revokedAt'] = utcnow()
        return True

    return mutate_json(ACCESS_TOKENS_FILE, default_access_tokens(), _revoke)


def revoke_entitlement(entitlement_id):
    entitlement_id = str(entitlement_id or '').strip()
    if not entitlement_id:
        return False

    def _revoke(data):
        entry = (data.get('entitlements') or {}).get(entitlement_id)
        if not entry:
            return False
        entry['revoked'] = True
        entry['revokedAt'] = utcnow()
        return True

    return mutate_json(ENTITLEMENTS_FILE, default_entitlements(), _revoke)


RATE_LIMIT = {}
RATE_LIMIT_LOCK = threading.Lock()


def rate_limit_redeem(user_key, max_hits=REDEEM_RATE_LIMIT_MAX, window_ms=REDEEM_RATE_LIMIT_WINDOW_MS):
    now_ms = int(time.time() * 1000)
    with RATE_LIMIT_LOCK:
        if len(RATE_LIMIT) > 10000:
            for key in [k for k, hits in RATE_LIMIT.items() if not hits or now_ms - hits[-1] > window_ms]:
                del RATE_LIMIT[key]
        hits = [ts for ts in RATE_LIMIT.get(user_key, []) if now_ms - ts < window_ms]
        allowed = len(hits) < max_hits
        if allowed:
            hits.append(now_ms)
        RATE_LIMIT[user_key] = hits
        return allowed


def find_voucher(owner_id, phrase):
    data = read_json(VOUCHERS_FILE, default_vouchers())
    issued = data.get('issued') or {}
    for entry in issued.values():
        if str(entry.get('ownerId')) != str(owner_id):
            continue
        if str(entry.get('phrase')) == str(phrase):
            return entry
    return None


def redeem_code(owner_id, phrase, device_id=''):
    """Atomically mark an owned voucher as redeemed and write the entitlement.
    Returns the entitlement record or a dict error."""
    def _redeem(data):
        issued = data.setdefault('issued', {})
        for key, entry in issued.items():
            if str(entry.get('ownerId')) != str(owner_id):
                continue
            if str(entry.get('phrase')) != str(phrase):
                continue
            status = normalize_voucher_status(entry)
            if status == 'redeemed':
                return {'error': 'Voucher already redeemed'}
            if entry.get('revoked'):
                return {'error': 'Voucher was revoked'}
            if status != 'assigned':
                return {'error': 'Voucher is not assigned to you yet'}

            entry['redeemed'] = True
            entry['redeemedAt'] = utcnow()
            entry['status'] = 'redeemed'
            entry['redeemedByUserId'] = str(owner_id)
            entry['redeemedByDeviceId'] = str(device_id or '')

            entitlement = {
                'entitlementId': random_id(16),
                'ownerId': str(owner_id),
                'phrase': entry.get('phrase'),
                'packageKey': entry.get('packageKey'),
                'packageLabel': entry.get('packageLabel'),
                'assignedAt': entry.get('assignedAt'),
                'redeemedAt': entry['redeemedAt'],
                'phone': entry.get('phone'),
                'ownerName': entry.get('ownerName'),
                'deviceId': str(device_id or ''),
            }
            return entitlement

        return {'error': 'No matching voucher found'}

    result = mutate_json(VOUCHERS_FILE, default_vouchers(), _redeem)
    if isinstance(result, dict) and 'error' in result:
        return result

    entitlement = result

    def _record(data):
        data.setdefault('entitlements', {})[entitlement['entitlementId']] = entitlement
        return True

    mutate_json(ENTITLEMENTS_FILE, default_entitlements(), _record)
    return entitlement


# If the reply to the app is lost on the way (bad gateway, dropped connection),
# the student's next tap must work instead of saying the code is already used.
ACTIVATION_RETRY_SECONDS = 10 * 60
ACTIVATION_MAX_RETRIES = 3


def _is_activation_retry(entry, phone_digits):
    """True when the same phone repeats an app activation that just succeeded."""
    if entry.get('revoked') or entry.get('activatedBy') != 'android' or not entry.get('entitlementId'):
        return False
    if entry.get('redeemedByPhone') != phone_digits:
        return False
    if int(entry.get('activationRetries') or 0) >= ACTIVATION_MAX_RETRIES:
        return False
    try:
        redeemed_at = datetime.fromisoformat(str(entry.get('redeemedAt')).replace('Z', '+00:00'))
    except ValueError:
        return False
    return datetime.now(timezone.utc) - redeemed_at < timedelta(seconds=ACTIVATION_RETRY_SECONDS)


def activate_voucher(phone, phrase):
    """Atomically activate a voucher by verified phone + redeem code.

    This is the Android-app activation path: identity is the phone number
    captured by Telegram's Share Contact (phoneVerified), not a Telegram ID.
    Every validation (voucher exists, assigned, not redeemed, not revoked,
    owner phone matches, phone was Telegram-verified, payment approved,
    package valid) runs inside the single serialized write lock on
    VOUCHERS_FILE, so two simultaneous activations of the same code can never
    both succeed.

    Returns the entitlement record, or a dict error."""
    phone_digits = normalize_phone(phone)
    phrase = str(phrase or '').strip()
    if not phone_digits or not is_plausible_phone(phone_digits):
        return {'error': 'Invalid phone number'}
    if not phrase:
        return {'error': 'Missing redeem code'}

    # Read the purchase before locking the vouchers. Approving locks users and
    # then vouchers, so locking them here in the other order would deadlock.
    issued_now = read_json(VOUCHERS_FILE, default_vouchers()).get('issued') or {}
    if phrase not in issued_now and phrase.upper() in issued_now:
        phrase = phrase.upper()
    request = get_request_by_id((issued_now.get(phrase) or {}).get('requestId'))

    def _entitlement(entry):
        return {
            'entitlementId': entry['entitlementId'],
            'ownerId': str(entry.get('ownerId') or (request or {}).get('userId') or ''),
            'phone': phone_digits,
            'phrase': entry.get('phrase'),
            'packageKey': entry.get('packageKey'),
            'packageLabel': entry.get('packageLabel'),
            'entitlements': get_product_entitlements(entry.get('packageKey')),
            'assignedAt': entry.get('assignedAt'),
            'redeemedAt': entry['redeemedAt'],
            'activatedBy': 'android',
            'requestId': entry.get('requestId'),
        }

    def _activate(data):
        issued = data.setdefault('issued', {})
        entry = issued.get(phrase)
        if entry is None:
            return {'error': 'No matching voucher found'}

        status = normalize_voucher_status(entry)
        if status == 'redeemed':
            if not _is_activation_retry(entry, phone_digits):
                return {'error': 'Voucher already redeemed'}
            entry['activationRetries'] = int(entry.get('activationRetries') or 0) + 1
            return _entitlement(entry)
        if entry.get('revoked'):
            return {'error': 'Voucher was revoked'}
        if status != 'assigned':
            return {'error': 'Voucher is not assigned to you yet'}

        stored_phone = normalize_phone(entry.get('phone'))
        if not stored_phone or stored_phone != phone_digits:
            return {'error': 'Phone does not match the voucher owner'}

        request_phone = (request or {}).get('phone') or {}
        phone_verified = bool(request_phone.get('verified'))
        if not phone_verified:
            phone_verified = bool(entry.get('phoneVerified'))
        if not phone_verified:
            return {'error': 'Phone number was not verified through Telegram'}

        if request is None or request.get('status') not in ('approved', 'delivered'):
            return {'error': 'Payment was not approved'}

        # Not checked against the current menu: a buyer keeps what they paid
        # for even if the admin has since deleted the package.
        if not entry.get('packageKey'):
            return {'error': 'Package is invalid'}

        entry['redeemed'] = True
        entry['redeemedAt'] = utcnow()
        entry['status'] = 'redeemed'
        entry['redeemedByPhone'] = phone_digits
        entry['activatedBy'] = 'android'
        entry['entitlementId'] = random_id(16)
        return _entitlement(entry)

    result = mutate_json(VOUCHERS_FILE, default_vouchers(), _activate)
    if isinstance(result, dict) and 'error' in result:
        return result

    def _record(data):
        data.setdefault('entitlements', {})[result['entitlementId']] = result
        return True

    mutate_json(ENTITLEMENTS_FILE, default_entitlements(), _record)
    return result


# ---------------------------------------------------------------------------
# Excel export
# ---------------------------------------------------------------------------


EXPORT_HEADERS = [
    'Request ID', 'Package', 'User', 'Telegram Username', 'User ID', 'Phone',
    'Payment Method', 'Transaction ID', 'Transaction Link', 'Payment SMS', 'Voucher Phrase',
    'Status', 'Approved At', 'Voucher Assigned At', 'Voucher Owner ID',
    'Owner Phone', 'Owner Name', 'Price (ETB)',
]


def _price_etb(package_key):
    """Unit price in ETB for a package key, or None when unknown."""
    pkg = get_package_by_key(package_key) if package_key else None
    if pkg is None:
        return None
    try:
        return int(pkg.get('priceCents') or 0) / 100.0
    except (TypeError, ValueError):
        return None


PAID_STATUSES = ('approved', 'pending_assignment', 'delivered')


def _paid_requests(requests):
    return [req for req in requests if req.get('status') in PAID_STATUSES]


def _sales_total_etb(requests):
    """What buyers were actually charged, so later price changes do not alter it."""
    return round(sum(int(req.get('priceCents') or 0) for req in _paid_requests(requests)) / 100.0, 2)


def write_exports(requests_by_package):
    """Write one Excel file per package plus a totals file.

    requests_by_package: {package_key: [request, ...]}
    Voucher/assignment columns are filled from vouchers.json 'issued' entries.
    Returns a list of written file paths.
    """
    os.makedirs(EXPORTS_DIR, exist_ok=True)
    voucher_data = read_json(VOUCHERS_FILE, default_vouchers())
    approved_map = {}
    for entry in (voucher_data.get('issued') or {}).values():
        if entry.get('requestId'):
            approved_map[entry['requestId']] = entry

    written = []
    for package_key, requests in requests_by_package.items():
        pkg = get_package_by_key(package_key)
        label = re.sub(r'[^\w-]+', '_', pkg['label'] if pkg else str(package_key))
        filename = '%s_%s.xlsx' % (datetime.now().strftime('%Y%m%d_%H%M%S'), label)
        file_path = os.path.join(EXPORTS_DIR, filename)
        write_excel_requests(file_path, requests, approved_map=approved_map)
        written.append(file_path)

    totals_path = os.path.join(EXPORTS_DIR,
                               '%s_all_packages.xlsx' % datetime.now().strftime('%Y%m%d_%H%M%S'))
    write_excel_totals(totals_path, requests_by_package)
    written.append(totals_path)
    return written


def write_excel_requests(file_path, requests, approved_map=None):
    """Rows: one per request. Voucher/assignment columns filled from the
    approved entries only when the request belongs to that package."""
    approved_map = approved_map or {}
    wb = Workbook()
    ws = wb.active
    ws.title = 'Requests'
    _write_excel_headers(ws, EXPORT_HEADERS)

    for req in requests:
        voucher = approved_map.get(req.get('requestId'))
        ws.append([
            req.get('requestId'),
            req.get('packageLabel'),
            ('%s %s' % ((req.get('user') or {}).get('firstName') or '',
                        (req.get('user') or {}).get('lastName') or '')).strip(),
            (req.get('user') or {}).get('username') or '',
            (req.get('user') or {}).get('id') or '',
            (req.get('phone') or {}).get('number') or '',
            req.get('paymentMethodLabel') or '',
            req.get('transactionId') or '',
            req.get('transactionLink') or '',
            req.get('paymentSms') or '',
            (voucher or {}).get('phrase') if voucher else '',
            normalize_voucher_status(voucher) if voucher else req.get('status') or '',
            req.get('approvedAt') or '',
            (voucher or {}).get('assignedAt') if voucher else '',
            (voucher or {}).get('ownerId') if voucher else '',
            (voucher or {}).get('phone') if voucher else '',
            (voucher or {}).get('ownerName') if voucher else '',
            int(req.get('priceCents') or 0) / 100.0,
        ])

    _autofit_excel(ws)
    _write_total_sales_sheet(wb, requests)
    wb.save(file_path)


def _write_total_sales_sheet(wb, requests):
    """Add a 'Total Sales' tab that sums the price of each paid row."""
    package_key = next((r.get('packageKey') for r in requests if r.get('packageKey')), None)
    pkg = get_package_by_key(package_key) if package_key else None
    label = (pkg['label'] if pkg else package_key or '') or ''
    price = _price_etb(package_key)

    ws = wb.create_sheet('Total Sales')
    _write_excel_headers(ws, ['Metric', 'Value'])
    ws.append(['Package', label])
    ws.append(['Current price (ETB)', price if price is not None else ''])
    ws.append(['Sales count', len(_paid_requests(requests))])
    ws.append(['Total sales (ETB)', _sales_total_etb(requests)])
    _autofit_excel(ws)


def write_excel_totals(file_path, requests_by_package):
    wb = Workbook()
    ws = wb.active
    ws.title = 'Summary'
    _write_excel_headers(ws, ['Package', 'Total Requests', 'Approved', 'Pending', 'Rejected'])

    for package_key, requests in requests_by_package.items():
        pkg = get_package_by_key(package_key)
        label = pkg['label'] if pkg else package_key
        approved = len(_paid_requests(requests))
        pending = sum(1 for req in requests if req.get('status') in ('pending', 'processing'))
        rejected = sum(1 for req in requests if req.get('status') == 'rejected')
        ws.append([label, len(requests), approved, pending, rejected])

    _autofit_excel(ws)

    ts = wb.create_sheet('Total Sales')
    _write_excel_headers(ts, ['Package', 'Current Price (ETB)', 'Sales Count', 'Total Sales (ETB)'])
    grand_total = 0.0
    for package_key, requests in requests_by_package.items():
        pkg = get_package_by_key(package_key)
        label = pkg['label'] if pkg else package_key
        price = _price_etb(package_key)
        sales = len(_paid_requests(requests))
        row_total = _sales_total_etb(requests)
        grand_total += row_total
        ts.append([label, price if price is not None else '', sales, row_total])
    ts.append(['GRAND TOTAL', '', '', round(grand_total, 2)])
    _autofit_excel(ts)

    wb.save(file_path)


def _write_excel_headers(ws, headers):
    ws.append(headers)
    for cell in ws[1]:
        cell.font = Font(bold=True)


def _autofit_excel(ws):
    widths = {}
    for row in ws.iter_rows():
        for cell in row:
            if cell.value is None:
                continue
            value_len = len(str(cell.value))
            if value_len > widths.get(cell.column_letter, 0):
                widths[cell.column_letter] = value_len
    for letter, width in widths.items():
        ws.column_dimensions[letter].width = min(max(width + 2, 10), 60)


# ---------------------------------------------------------------------------
# Store / user / draft helpers
# ---------------------------------------------------------------------------


def remember_user(user):
    """Save the buyer's Telegram name, but only when it is new or changed: every write is slow."""
    uid = str(user.get('id'))
    profile = {
        'firstName': user.get('first_name') or user.get('firstName') or '',
        'lastName': user.get('last_name') or user.get('lastName') or '',
        'username': user.get('username') or '',
        'languageCode': user.get('language_code') or '',
    }
    today = utcnow()[:10]
    known = _get_user_profile(read_json(USERS_FILE, default_users()), uid)
    if str(known.get('lastSeen') or '')[:10] == today and all(known.get(k) == v for k, v in profile.items()):
        return
    mutate_json(USERS_FILE, default_users(),
                lambda data: data.setdefault('users', {}).setdefault(uid, {}).update(profile, lastSeen=utcnow()))


def _get_user_profile(data, user_id):
    return (data.get('users') or {}).get(str(user_id)) or {}


def _new_request(user_id, profile, package, phone):
    now = utcnow()
    return {
        'requestId': random_id(12),
        'userId': str(user_id),
        'user': {
            'id': str(user_id),
            'firstName': profile.get('firstName') or '',
            'lastName': profile.get('lastName') or '',
            'username': profile.get('username') or '',
            'languageCode': profile.get('languageCode') or '',
        },
        'packageKey': package['key'],
        'packageLabel': package['label'],
        'priceCents': package['priceCents'],
        'currency': package['currency'],
        'phrasePool': package['phrasePool'],
        'phone': {
            'number': (phone or {}).get('number'),
            'verified': bool((phone or {}).get('verified')),
        },
        'status': 'draft',
        'paymentMethod': None,
        'paymentMethodLabel': None,
        'transactionLink': None,
        'transactionId': None,
        'paymentSms': None,
        'createdAt': now,
        'updatedAt': now,
        'messageId': None,
        'approvedAt': None,
        'rejectedAt': None,
        'voucher': None,
    }


def _new_draft(user_id):
    return {
        'userId': str(user_id),
        'step': 'package',
        'package': None,
        'phone': None,
        'method': None,
        'name': None,
        'link': None,
        'txid': None,
        'sms': None,
        'updatedAt': utcnow(),
    }


def _get_draft(user_id):
    draft = copy.deepcopy((read_json(USERS_FILE, default_users()).get('drafts') or {}).get(str(user_id)))
    if draft:
        # Buyers who were in the middle of the older, longer steps continue at the matching new one.
        draft['step'] = {'method': 'name', 'link': 'proof', 'txid': 'proof'}.get(draft.get('step'), draft.get('step'))
    return draft


def _save_draft(user_id, draft):
    def _write(data):
        data.setdefault('drafts', {})[str(user_id)] = draft
        return True

    return mutate_json(USERS_FILE, default_users(), _write)


def _latest_request_for_user(requests, user_id):
    """Return the most recently created request of a user, or None."""
    matches = [req for req in requests.values() if str(req.get('userId')) == str(user_id)]
    if not matches:
        return None
    matches.sort(key=lambda req: str(req.get('createdAt') or ''), reverse=True)
    return matches[0]


def _submit(data, user_id, draft):
    """Create a new purchase request for a user from their finished draft."""
    requests = data.setdefault('requests', {})

    profile = _get_user_profile(data, user_id)
    package = get_package_by_key(draft.get('package'))
    if not package:
        raise ValueError('Unknown package %r in draft of user %s' % (draft.get('package'), user_id))
    phone = draft.get('phone') or {}
    request = _new_request(user_id, profile, package, phone)
    request.update({
        # What the buyer was told to pay, even if the price changed while they were paying
        'priceCents': draft.get('priceCents') or package['priceCents'],
        'paymentMethod': draft.get('method'),
        'paymentMethodLabel': PAYMENT_LABELS.get(draft.get('method')),
        'name': draft.get('name'),
        'transactionLink': draft.get('link'),
        'transactionId': draft.get('txid'),
        'paymentSms': draft.get('sms'),
        **({'examDepartment': draft['examDepartment']} if draft.get('examDepartment') else {}),
        'status': 'pending',
        'updatedAt': utcnow(),
    })
    requests[str(request['requestId'])] = request
    return request


# ---------------------------------------------------------------------------
# Flow: state machine steps
# ---------------------------------------------------------------------------


def _payment_marks(request):
    """Everything that tells one payment from another; two requests sharing any of it are the same payment."""
    sms = ' '.join(str(request.get('paymentSms') or '').split()).casefold()
    return {mark for mark in (('id', str(request.get('transactionId') or '').strip().upper()),
                              ('link', str(request.get('transactionLink') or '').strip()),
                              ('sms', sms)) if mark[1]}


def requests_with_same_payment(request, exclude_request_id=None):
    """Requests, other than rejected ones, that already use this payment."""
    marks = _payment_marks(request)
    data = read_json(USERS_FILE, default_users())
    return [req for req in (data.get('requests') or {}).values()
            if req.get('status') != 'rejected' and req.get('requestId') != exclude_request_id
            and marks & _payment_marks(req)]


def read_app_order(payload):
    """(package, language) from the link of the app, t.me/<bot>?start=<product id>-<language>; None when it is not one.

    Telegram allows 64 characters, so the app writes university_ as u_."""
    product_id, _, language = str(payload or '').strip().rpartition('-')
    product_id = re.sub(r'^u_', 'university_', product_id)
    package = get_package_by_key(product_id) if language in LANGUAGES else None
    return (package, language) if package else None


def _start_from_app(user_id, package):
    """Ask the buyer to confirm what they chose in the app. Returns (message, keyboard), or None when they have an answer already."""
    if not is_on_sale(package['key']):
        _save_draft(user_id, _new_draft(user_id))
        return get_msg(user_id, 'not_on_sale', package['label']), build_package_keyboard()

    # Opening the bot again after paying must not ask for the money again.
    requests = read_json(USERS_FILE, default_users()).get('requests') or {}
    waiting = next((req for req in requests.values() if req.get('status') == 'pending'
                    and req.get('packageKey') == package['key'] and str(req.get('userId')) == str(user_id)), None)
    if waiting:
        return build_status_pending_message(waiting), None
    if any(voucher.get('packageKey') == package['key'] and not voucher.get('redeemed') for voucher in get_vouchers_for_user(user_id)):
        return None

    _save_draft(user_id, dict(_new_draft(user_id), package=package['key'], step='confirm'))
    return (get_msg(user_id, 'order_summary', package['label'], format_money(package['priceCents'], package['currency'])),
            {'inline_keyboard': [[
                {'text': get_msg(user_id, 'btn_confirm_order'), 'callback_data': 'confirm_order'},
                {'text': get_msg(user_id, 'btn_cancel_order'), 'callback_data': 'cancel_order'},
            ]]})


def _accept_payment_proof(user_id, draft, text):
    proof = read_payment_proof(text)
    if not proof:
        return draft, get_msg(user_id, 'invalid_proof'), None
    payment = {'transactionId': proof['txid'], 'transactionLink': proof['link'], 'paymentSms': proof['sms']}
    if any(req.get('status') in PAID_STATUSES or str(req.get('userId')) == str(user_id)
           for req in requests_with_same_payment(payment)):
        return draft, get_msg(user_id, 'duplicate_payment'), None
    draft.update(proof, step='done', updatedAt=utcnow())
    _save_draft(user_id, draft)
    return draft, None, None


def send_code(request_id):
    """Send the buyer their code, hidden. Who left the channel has to join again first."""
    req = get_request_by_id(request_id)
    buyer = req.get('userId')
    if is_channel_member(buyer):
        text, keyboard = build_approved_message(req.get('packageLabel'), (req.get('voucher') or {}).get('phrase'), user_id=buyer,
                                                phone_number=(req.get('phone') or {}).get('number'), request_id=request_id, shown='')
    else:
        text, keyboard = build_approved_channel_lock_message(req.get('packageLabel'), request_id, user_id=buyer)
    return send_message(buyer, text, parse_mode='Markdown', reply_markup=keyboard)


def send_access_status(chat_id):
    """Tell a buyer where they stand: their code, a payment being checked, or nothing yet."""
    requests = read_json(USERS_FILE, default_users()).get('requests') or {}
    latest = _latest_request_for_user(requests, chat_id) or {}
    vouchers = get_vouchers_for_user(chat_id)
    if latest.get('status') == 'pending':
        send_message(chat_id, build_status_pending_message(latest))
    elif latest.get('status') in ('approved', 'pending_assignment'):
        send_message(chat_id, build_approved_pending_voucher_message(latest))
    elif latest.get('status') == 'rejected':
        send_message(chat_id, build_rejected_message(latest))
    elif not vouchers:
        send_message(chat_id, get_msg(chat_id, 'no_voucher'))
    unused = [entry for entry in vouchers if not entry.get('redeemed')]
    if vouchers and not unused:
        if latest.get('status') != 'pending':
            send_message(chat_id, get_msg(chat_id, 'myaccess_redeemed', str(vouchers[0].get('redeemedAt') or '')[:10]))
        return
    if not unused:
        return
    joined = is_admin(chat_id) or is_channel_member(chat_id)
    for voucher in unused:
        if joined or not voucher.get('requestId'):
            txt, kb = build_approved_message(voucher.get('packageLabel') or '', voucher.get('phrase'),
                                             user_id=chat_id, phone_number=voucher.get('phone'),
                                             request_id=voucher.get('requestId'), shown='')
        else:
            txt, kb = build_approved_channel_lock_message(voucher.get('packageLabel'), voucher['requestId'], user_id=chat_id)
        send_message(chat_id, txt, parse_mode='Markdown', reply_markup=kb)
    if not all(voucher.get('phoneVerified') for voucher in unused):
        send_message(chat_id, get_msg(chat_id, 'invalid_phone'), reply_markup=build_phone_share_keyboard(chat_id))


def handle_draft_step(user, text):
    """Advance a buyer's draft by one step. Returns (draft, message, reply_markup)."""
    user_id = user.get('id')
    draft = _get_draft(user_id) or _new_draft(user_id)
    step = draft.get('step')
    message = None
    clean_text = str(text or '').strip()

    if step in ('package', 'confirm'):
        return draft, get_start_message(user_id), build_package_keyboard()

    if step == 'phone':
        # A typed number is not proof of ownership, and the app only accepts a verified one.
        return draft, get_msg(user_id, 'invalid_phone'), build_phone_share_keyboard(user_id)
    elif step == 'name':
        if not is_plausible_name(text):
            return draft, get_msg(user_id, 'invalid_name'), None
        draft.update({'name': text.strip(), 'step': 'proof', 'updatedAt': utcnow()})
        _save_draft(user_id, draft)
        message = get_msg(user_id, 'ask_proof')

    elif step == 'proof':
        return _accept_payment_proof(user_id, draft, clean_text)

    return draft, message, None


def build_already_approved_message(request):
    user_id = request.get('userId')
    return get_msg(user_id, 'already_approved', request.get('requestId'))


def submit_request(user_id, draft):
    """Submit a finished draft. Messages the buyer appropriately whether the
    request is new, already pending, already approved, or a re-submit after
    a rejection. Never goes silent."""
    def _do(data):
        request = _submit(data, user_id, draft)
        return request

    request = mutate_json(USERS_FILE, default_users(), _do)
    status = request.get('status')

    if status == 'pending':
        logger.info('New request %s (user %s) persisted; notifying admin', request.get('requestId'), user_id)
        send_message(user_id, build_pending_message(request))
        notify_admin(request)
    elif status in ('approved', 'pending_assignment', 'delivered'):
        send_message(user_id, build_already_approved_message(request))
    return request


def finalize_request(request_id, decision, admin_user):
    """decision: 'approved' or 'rejected'. Only a pending request can change.

    Returns (outcome, request): 'ok' | 'missing' | 'handled' | 'duplicate'."""
    def _do(data):
        requests = data.get('requests') or {}
        req = next((r for r in requests.values() if r.get('requestId') == request_id), None)
        if req is None:
            return 'missing', None
        if req.get('status') != 'pending':
            return 'handled', req
        if decision == 'approved':
            marks = _payment_marks(req)
            if any(other is not req and other.get('status') in PAID_STATUSES and marks & _payment_marks(other)
                    for other in requests.values()):
                return 'duplicate', req
        req['status'] = decision
        req[decision + 'At'] = utcnow()
        req[decision + 'By'] = str(admin_user.get('id'))
        req['updatedAt'] = utcnow()
        return 'ok', req

    return mutate_json(USERS_FILE, default_users(), _do)


def assign_voucher(request_id, support_user):
    """Give an approved request its voucher and mark it delivered.
    Returns 'ok' | 'missing' | 'already' | 'not_approved'."""
    def _do(data):
        requests = data.get('requests') or {}
        req = None
        for candidate in requests.values():
            if candidate.get('requestId') == request_id:
                req = candidate
                break
        if req is None:
            return 'missing'

        if req.get('voucher'):
            return 'already'

        if req.get('status') not in ('approved', 'pending_assignment'):
            return 'not_approved'

        owner_profile = _get_user_profile(data, str(req.get('userId')))
        entry = issue_voucher(req.get('phrasePool') or req.get('packageKey'), {
            'ownerId': str(req.get('userId')),
            'ownerName': ('%s %s' % (owner_profile.get('firstName') or '',
                                     owner_profile.get('lastName') or '')).strip(),
            'phone': (req.get('phone') or {}).get('number'),
            'phoneVerified': bool((req.get('phone') or {}).get('verified')),
            'packageKey': req.get('packageKey'),
            'packageLabel': req.get('packageLabel'),
            'assigned': True,
            'status': 'assigned',
            'assignedAt': utcnow(),
            'assignedBy': str(support_user.get('id')),
            'requestId': req.get('requestId'),
        })
        req['voucher'] = {
            'phrase': entry.get('phrase'),
            'extra': entry.get('extra', ''),
            'assignedAt': entry.get('assignedAt'),
            'assignedBy': entry.get('assignedBy'),
            'ownerId': entry.get('ownerId'),
        }
        req['status'] = 'delivered'
        req['updatedAt'] = utcnow()
        return 'ok'

    return mutate_json(USERS_FILE, default_users(), _do)


def resend_unreviewed(admin_id, limit=10):
    """Show requests nobody has approved or rejected yet, in case an alert was missed."""
    requests = read_json(USERS_FILE, default_users()).get('requests') or {}
    waiting = [req for req in requests.values() if req.get('status') == 'pending']
    waiting.sort(key=lambda req: str(req.get('createdAt') or ''))
    send_message(admin_id, 'Requests waiting for your review: %d' % len(waiting))
    for req in waiting[:limit]:
        notify_admin(req)


def send_pending_summary(support_user):
    """Send the list of approved purchases that still need a voucher."""
    def _collect(data):
        pending = []
        for req in (data.get('requests') or {}).values():
            if req.get('status') in ('pending_assignment', 'approved'):
                pending.append(req)
        return pending

    pending = _collect(read_json(USERS_FILE, default_users()))
    keyboard = {'inline_keyboard': []}
    for req in pending[:50]:  # Telegram refuses a keyboard with too many buttons
        keyboard['inline_keyboard'].append([{
            'text': 'Assign: %s (%s)' % (req.get('requestId'), req.get('packageLabel')),
            'callback_data': 'assign:%s' % req.get('requestId'),
        }])
    if not keyboard['inline_keyboard']:
        keyboard = None
    send_message(support_user.get('id'), build_pending_assignment_message(pending), reply_markup=keyboard)


# ---------------------------------------------------------------------------
# Update handlers
# ---------------------------------------------------------------------------


def _price_cents(text):
    try:
        cents = round(float(text) * 100)
    except OverflowError:
        raise ValueError('price must be a real number')
    if cents <= 0:
        raise ValueError('price must be above zero')
    return cents


def _package_key_problem(key):
    """Why [key] cannot be used for a package, or None. Telegram refuses the whole menu when one button is too long."""
    if not re.match(r'^[A-Za-z0-9_-]{1,50}$', key):
        return 'The key may only have letters, digits, - and _, and at most 50 of them.'
    return None


def _package_key_note(key):
    if _base_product_config(PRODUCT_ALIASES.get(key, key)):
        return ''
    return ('\n\n⚠️ The app does not know the key %s, so a buyer would pay and nothing would open. '
            'Use a key the app knows, or delete it with /deletepackage %s' % (escape_md(key), escape_md(key)))


def _verify_owner_phone(user_id, number):
    """Attach a now-verified phone to purchases that were made with an unverified one.

    Returns True when something was updated."""
    def _requests(data):
        fixed = []
        for req in (data.get('requests') or {}).values():
            if (str(req.get('userId')) == str(user_id) and req.get('status') != 'rejected'
                    and not (req.get('phone') or {}).get('verified')):
                req['phone'] = {'number': number, 'verified': True}
                fixed.append(req.get('requestId'))
        return fixed

    fixed = mutate_json(USERS_FILE, default_users(), _requests)
    if not fixed:
        return False

    def _vouchers(data):
        for entry in (data.get('issued') or {}).values():
            if entry.get('requestId') in fixed and not entry.get('redeemed'):
                entry.update({'phone': number, 'phoneVerified': True})

    mutate_json(VOUCHERS_FILE, default_vouchers(), _vouchers)
    return True


def handle_message(update):
    message = update.get('message') or {}
    chat = message.get('chat') or {}
    user = message.get('from') or {}
    chat_id = chat.get('id')
    text = message.get('text') or ''

    if not chat_id:
        return False

    remember_user(user)

    if text == '/export' and is_admin(chat_id):
        write_exports_and_send(chat_id)
        return True

    if text == '/pending' and can_assign_vouchers(chat_id):
        if is_admin(chat_id):
            resend_unreviewed(chat_id)
        send_pending_summary(user or {'id': chat_id})
        return True

    if is_admin(chat_id):
        if text == '/admin' or text == '/packages':
            pkgs = load_packages()
            lines = ['🛠 *Admin Package Management*', '']
            lines.append('Active Packages:')
            for idx, p in enumerate(pkgs, 1):
                lines.append('%d. *%s* (`%s`) - %s ETB' % (idx, p['label'], p['key'], p['priceCents']/100.0))
            lines.append('')
            lines.append('*Commands:*')
            lines.append('• `/addpackage <key> | <label> | <price_etb>`')
            lines.append('• `/editprice <key> <price_etb>`')
            lines.append('• `/deletepackage <key>`')
            lines.append('• `/addvouchers <pool_key> <code1> <code2> ...`')
            send_message(chat_id, '\n'.join(lines), parse_mode='Markdown')
            return True

        if text == '/addpackage' or text == '/addpackage ':
            _save_draft(chat_id, {'admin_step': 'addpkg_name', 'updatedAt': utcnow()})
            send_message(chat_id, '✏️ Please send the package *Name / Label* (e.g. `Freshman Natural Science - Semester 1`):', parse_mode='Markdown')
            return True

        if text.startswith('/addpackage '):
            raw = text.split(' ', 1)[1].strip()
            parts = [p.strip() for p in raw.split('|')]
            if len(parts) < 3:
                send_message(chat_id, 'Usage: `/addpackage <key> | <label> | <price_etb>` or simply send `/addpackage` for guided setup.', parse_mode='Markdown')
                return True
            key, label, price_str = parts[0], parts[1], parts[2]
            if _package_key_problem(key):
                send_message(chat_id, _package_key_problem(key))
                return True
            try:
                price_cents = _price_cents(price_str)
            except ValueError:
                send_message(chat_id, 'Invalid price amount.')
                return True
            pkgs = load_packages()
            pkgs = [p for p in pkgs if p['key'] != key]
            pkgs.append({
                'key': key,
                'label': label,
                'priceCents': price_cents,
                'currency': 'ETB',
                'phrasePool': key,
            })
            save_packages(pkgs)
            send_message(chat_id, '✅ Package *%s* added/updated successfully.%s' % (escape_md(label), _package_key_note(key)), parse_mode='Markdown')
            return True

        if text.startswith('/editprice '):
            parts = text.split(' ')
            if len(parts) < 3:
                send_message(chat_id, 'Usage: `/editprice <key> <price_etb>`', parse_mode='Markdown')
                return True
            key, price_str = parts[1].strip(), parts[2].strip()
            try:
                price_cents = _price_cents(price_str)
            except ValueError:
                send_message(chat_id, 'Invalid price amount.')
                return True
            if set_product_price(key, price_cents):
                send_message(chat_id, '✅ Price for *%s* updated to %s ETB.' % (escape_md(key), price_str), parse_mode='Markdown')
            else:
                send_message(chat_id, 'Package key not found.')
            return True

        if text.startswith('/deletepackage '):
            key = text.split(' ', 1)[1].strip()
            pkgs = load_packages()
            new_pkgs = [p for p in pkgs if p['key'] != key]
            if len(new_pkgs) < len(pkgs):
                save_packages(new_pkgs)
                send_message(chat_id, '✅ Package *%s* deleted.' % key, parse_mode='Markdown')
            else:
                send_message(chat_id, 'Package key not found.')
            return True

        if text.startswith('/addvouchers '):
            parts = text.split(' ')
            if len(parts) < 3:
                send_message(chat_id, 'Usage: `/addvouchers <pool_key> <code1> <code2> ...`', parse_mode='Markdown')
                return True
            pool_key = parts[1].strip()
            codes = [c.strip() for c in parts[2:] if c.strip()]
            cfg = get_product_config(pool_key)
            if cfg:
                pool_key = cfg['phrasePool']
            count = add_vouchers(pool_key, codes)
            send_message(chat_id, '✅ Added %d voucher(s) to pool *%s*.' % (count, escape_md(pool_key)), parse_mode='Markdown')
            return True

    if text.startswith('/revokeaccess ') and is_admin(chat_id):
        token = text.split(' ', 1)[1].strip()
        if revoke_access_token(token):
            send_message(chat_id, 'Access token revoked. The app will no longer open the package.')
        else:
            send_message(chat_id, 'Token not found or already revoked.')
        return True

    if text.startswith('/revokeentitlement ') and is_admin(chat_id):
        entitlement_id = text.split(' ', 1)[1].strip()
        if revoke_entitlement(entitlement_id):
            send_message(chat_id, 'Entitlement revoked. Associated access tokens are no longer valid.')
        else:
            send_message(chat_id, 'Entitlement not found.')
        return True

    command, _, argument = text.strip().partition(' ')
    if chat.get('type', 'private') == 'private' and command.split('@')[0] != '/language' and not may_use_bot(chat_id):
        order = read_app_order(argument)
        if order:
            _use_language_of_app(chat_id, order[1])
            _save_draft(chat_id, dict(_new_draft(chat_id), waitingOrder=argument.strip()))
        ask_to_join(chat_id)
        return True

    if command.split('@')[0] in ('/start', '/buy'):
        if read_app_order(argument):
            return start_app_order(chat_id, argument)
        _save_draft(chat_id, _new_draft(chat_id))
        if _has_language(chat_id):
            send_message(chat_id, get_start_message(chat_id), reply_markup=build_package_keyboard(chat_id))
        else:
            send_message(chat_id, get_msg(chat_id, 'lang_select'), reply_markup=build_language_keyboard())
        return True

    command = command.split('@')[0]
    if command == '/myaccess':
        send_access_status(chat_id)
        return True
    if command == '/language':
        send_message(chat_id, get_msg(chat_id, 'lang_select'), reply_markup=build_language_keyboard())
        return True
    if command == '/cancel':
        _save_draft(chat_id, _new_draft(chat_id))
        send_message(chat_id, get_msg(chat_id, 'cancelled'), reply_markup={'remove_keyboard': True})
        return True

    if text == '/diag' and is_admin(chat_id):
        def _collect(data):
            requests = data.get('requests') or {}
            statuses = [req.get('status') for req in requests.values()]
            latest = [req for req in requests.values()][-3:]
            drafts = [
                (uid, d.get('step'), d.get('package'), d.get('method'),
                 bool(d.get('link')), bool(d.get('txid')), d.get('name'))
                for uid, d in list((data.get('drafts') or {}).items())[-20:]
            ]
            return len(requests), statuses, latest, drafts

        total, statuses, latest, drafts = _collect(read_json(USERS_FILE, default_users()))
        lines = [
            'Diag',
            'your chat id: %s' % chat_id,
            'ADMIN_CHAT_ID=%s' % (ADMIN_CHAT_ID or '(not set)'),
            'SUPPORT_CHAT_ID=%s' % (SUPPORT_CHAT_ID or '(not set)'),
            'is_admin=%s' % is_admin(chat_id),
            'DATA_DIR=%s' % DATA_DIR,
            'requests_total=%d' % total,
            'request_statuses=%s' % (', '.join(statuses) or '(none)'),
        ]
        for req in latest:
            lines.append('  %s | %s | %s' % (
                req.get('requestId'), req.get('status'),
                req.get('packageLabel') or req.get('package', '')))
        lines.append('drafts:')
        for uid, step, pkg, method, has_link, has_txid, name in drafts:
            lines.append('  %s | step=%s | pkg=%s | method=%s | link=%s | txid=%s | name=%s' % (
                uid, step, pkg, method, has_link, has_txid, name or ''))
        if not drafts:
            lines.append('  (none)')
        send_message(chat_id, '\n'.join(lines))
        return True

    if is_admin(chat_id):
        admin_draft = _get_draft(chat_id) or {}
        admin_step = admin_draft.get('admin_step')
        if admin_step == 'addpkg_name':
            label = text.strip()
            admin_draft['addpkg_label'] = label
            admin_draft['admin_step'] = 'addpkg_key'
            _save_draft(chat_id, admin_draft)
            send_message(chat_id, '🔑 Got it! Now send the package *Tag / Key* (e.g. `freshman_natural_science_y1_sem1`):', parse_mode='Markdown')
            return True
        elif admin_step == 'addpkg_key':
            key = text.strip().lower().replace(' ', '_')
            if _package_key_problem(key):
                send_message(chat_id, _package_key_problem(key))
                return True
            admin_draft['addpkg_key'] = key
            admin_draft['admin_step'] = 'addpkg_price'
            _save_draft(chat_id, admin_draft)
            send_message(chat_id, '💰 Great! Finally, send the *Price Tag in ETB* (e.g. `300`):', parse_mode='Markdown')
            return True
        elif admin_step == 'addpkg_price':
            price_str = text.strip()
            try:
                price_cents = _price_cents(price_str)
            except ValueError:
                send_message(chat_id, '⚠️ Invalid price amount. Please enter a valid number (e.g. `300`):', parse_mode='Markdown')
                return True
            label = admin_draft.get('addpkg_label') or 'New Package'
            key = admin_draft.get('addpkg_key') or 'new_package'
            pkgs = load_packages()
            pkgs = [p for p in pkgs if p['key'] != key]
            pkgs.append({
                'key': key,
                'label': label,
                'priceCents': price_cents,
                'currency': 'ETB',
                'phrasePool': key,
            })
            save_packages(pkgs)
            _save_draft(chat_id, {})
            send_message(chat_id, '✅ Package successfully added!\n\n📌 *Name:* %s\n🏷 *Tag:* `%s`\n💰 *Price:* %s ETB%s' % (escape_md(label), key, price_str, _package_key_note(key)), parse_mode='Markdown')
            return True

    if message.get('contact') or chat.get('type', 'private') != 'private':
        return False
    if not text:
        if not any(message.get(kind) for kind in ('photo', 'document', 'video', 'voice', 'audio', 'sticker')):
            return False
        # Most often a screenshot of the receipt: say what is needed instead of staying silent.
        draft = _get_draft(chat_id) or {}
        reply = get_msg(chat_id, 'send_text')
        if draft.get('step') == 'proof':
            reply += '\n\n' + get_msg(chat_id, 'ask_proof')
        send_message(chat_id, reply)
        return True
    if text.startswith('/'):
        reply = get_msg(chat_id, 'help')
        if is_admin(chat_id):
            reply += '\n\nAdmin:\n/pending - payments to review\n/packages - packages and prices\n/export - sales files\n/diag - bot status'
        send_message(chat_id, reply)
        return True

    draft, message, reply_markup = handle_draft_step(user, text)
    logger.info('Flow user=%s step=%s', user.get('id'), draft.get('step'))
    if message:
        send_message(chat_id, message, reply_markup=reply_markup)
    elif draft and draft.get('step') == 'done':
        draft['step'] = 'submitted'
        _save_draft(chat_id, draft)
        submit_request(chat_id, draft)
    elif draft and draft.get('step') == 'submitted':
        send_access_status(chat_id)
    return True


def _has_language(user_id):
    return bool(((read_json(USERS_FILE, default_users()).get('users') or {}).get(str(user_id)) or {}).get('language'))


def _use_language_of_app(user_id, language):
    if not _has_language(user_id):
        set_user_lang(user_id, language)


def ask_to_join(chat_id):
    """The language comes first, so the buyer can read why they have to join."""
    if _has_language(chat_id):
        message, keyboard = build_join_first_message(chat_id)
    else:
        message, keyboard = get_msg(chat_id, 'lang_select'), build_language_keyboard()
    send_message(chat_id, message, reply_markup=keyboard)


def continue_order(user_id, chat_id):
    """Go on where the buyer was, or show the packages when there is no order under way."""
    step = (_get_draft(user_id) or {}).get('step')
    if step in (None, 'package', 'submitted'):
        _save_draft(user_id, _new_draft(user_id))
        send_message(chat_id, get_start_message(user_id), reply_markup=build_package_keyboard(user_id))
    else:
        resume_draft(user_id, chat_id)


def start_app_order(chat_id, payload):
    """Open what the buyer chose in the app."""
    package, language = read_app_order(payload)
    _use_language_of_app(chat_id, language)
    answer = _start_from_app(chat_id, package)
    if answer is None:
        send_access_status(chat_id)
    else:
        send_message(chat_id, answer[0], reply_markup=answer[1])
    return True


def handle_contact(update):
    message = update.get('message') or {}
    contact = message.get('contact') or {}
    chat_id = (message.get('chat') or {}).get('id')
    user = message.get('from') or {}

    if not chat_id or not contact:
        return False

    number = contact.get('phone_number') or ''
    if not is_plausible_phone(number):
        send_message(chat_id, get_msg(chat_id, 'invalid_phone'), reply_markup=build_phone_share_keyboard(chat_id))
        return False

    if str(contact.get('user_id') or '') != str(user.get('id')):
        send_message(chat_id, get_msg(chat_id, 'not_your_phone'), reply_markup=build_phone_share_keyboard(chat_id))
        return True

    number = normalize_phone(number)
    updated = _verify_owner_phone(chat_id, number)
    draft = _get_draft(chat_id) or _new_draft(chat_id)
    if draft.get('step') != 'phone':
        if updated:
            send_message(chat_id, get_msg(chat_id, 'phone_saved'))
        return updated

    draft.update({
        'phone': {'number': number, 'verified': True},
        'step': 'name',
        'priceCents': get_product_price(draft.get('package')),
        'updatedAt': utcnow(),
    })
    _save_draft(chat_id, draft)
    send_message(chat_id, build_name_step(chat_id, draft), reply_markup={'remove_keyboard': True})
    return True


def resume_draft(user_id, chat_id):
    """Repeat the question the buyer still has to answer."""
    draft = _get_draft(user_id) or {}
    step = draft.get('step')
    keyboard = None
    if step == 'phone':
        package = get_package_by_key(draft.get('package')) or {}
        message = get_msg(user_id, 'package_chosen', package.get('label'), format_money(get_product_price(draft.get('package'))))
        keyboard = build_phone_share_keyboard(user_id)
    elif step == 'confirm':
        return start_app_order(chat_id, '%s-%s' % (draft.get('package'), get_user_lang(user_id)))
    elif step == 'name':
        message = build_name_step(user_id, draft)
    elif step == 'proof':
        message = get_msg(user_id, 'ask_proof')
    else:
        _save_draft(user_id, _new_draft(user_id))
        message, keyboard = get_start_message(user_id), build_package_keyboard(user_id)
    send_message(chat_id, message, reply_markup=keyboard)


def handle_callback(update):
    callback = update.get('callback_query') or {}
    data = callback.get('data') or ''
    user = callback.get('from') or {}
    message = callback.get('message') or {}
    chat_id = (message.get('chat') or {}).get('id')
    message_id = message.get('message_id')
    callback_id = callback.get('id')

    if not data or not callback_id:
        return False

    remember_user(user)

    if data.startswith('lang:'):
        lang_code = data.split(':', 1)[1]
        if lang_code not in LANGUAGES:
            lang_code = 'en'
        set_user_lang(user.get('id'), lang_code)
        answer_callback_query(callback_id)
        if message_id:
            edit_message_reply_markup(chat_id, message_id)
        if not may_use_bot(user.get('id')):
            ask_to_join(chat_id)
            return True
        # Changing the language in the middle of a purchase must not lose the purchase.
        continue_order(user.get('id'), chat_id)
        return True

    if data == 'change_lang':
        answer_callback_query(callback_id)
        send_message(chat_id, get_msg(chat_id, 'lang_select'), reply_markup=build_language_keyboard())
        return True

    if data == 'joined':
        MEMBER_SEEN.pop(str(user.get('id')), None)
        if not may_use_bot(user.get('id')):
            answer_callback_query(callback_id, get_msg(user.get('id'), 'channel_first'), show_alert=True)
            return True
        answer_callback_query(callback_id)
        if message_id:
            edit_message_reply_markup(chat_id, message_id)
        waiting = (_get_draft(user.get('id')) or {}).get('waitingOrder')
        if read_app_order(waiting):
            return start_app_order(chat_id, waiting)
        continue_order(user.get('id'), chat_id)
        return True

    # Collecting and showing a code make their own, stricter check below.
    if not data.startswith(('claim_voucher:', 'show_')) and not may_use_bot(user.get('id')):
        answer_callback_query(callback_id)
        ask_to_join(chat_id)
        return True

    if data.startswith('copy_phone:'):
        phone_num = data.split(':', 1)[1]
        answer_callback_query(callback_id, 'Copy Phone Number')
        send_message(chat_id, get_msg(chat_id, 'copy_phone', phone_num), parse_mode='Markdown')
        return True

    if data.startswith('copy_code:'):
        code_str = data.split(':', 1)[1]
        answer_callback_query(callback_id, 'Copy Redeem Code')
        send_message(chat_id, get_msg(chat_id, 'copy_code', code_str), parse_mode='Markdown')
        return True

    if data == 'confirm_order':
        answer_callback_query(callback_id)
        if message_id:
            edit_message_reply_markup(chat_id, message_id)
        draft = _get_draft(user.get('id')) or {}
        if draft.get('step') == 'confirm':
            _save_draft(user.get('id'), dict(draft, step='phone', updatedAt=utcnow()))
        continue_order(user.get('id'), chat_id)
        return True

    if data == 'cancel_order':
        answer_callback_query(callback_id)
        if message_id:
            edit_message_reply_markup(chat_id, message_id)
        draft = _new_draft(user.get('id'))
        _save_draft(user.get('id'), draft)
        send_message(chat_id, get_msg(user.get('id'), 'cancelled'))
        return True

    if data in ('cat:freshman', 'cat:university', 'cat:coc'):
        data = {'cat:freshman': 'package:freshman', 'cat:university': 'package:university-department',
                'cat:coc': 'package:coc'}[data]

    if data in ('cat:main', 'cat:other'):
        answer_callback_query(callback_id)
        if message_id:
            edit_message_text(chat_id, message_id, get_start_message(user.get('id')), reply_markup=build_package_keyboard(user.get('id')))
        return True

    if data.startswith('freshman:'):
        stream = data.split(':', 1)[1]
        prefix = 'freshman_natural_science_y1' if stream == 'nat' else 'freshman_social_science_y1'
        stream_name = get_msg(user.get('id'), 'natural' if stream == 'nat' else 'social')
        answer_callback_query(callback_id, stream_name)
        if message_id:
            edit_message_text(chat_id, message_id, '🎓 Freshman, %s\n%s' % (stream_name, get_msg(user.get('id'), 'choose_plan')), reply_markup=build_plan_keyboard(prefix, 'cat:freshman', user.get('id')))
        return True

    exam_department = None
    kind, _, rest = data.partition(':')
    if kind in ('cat', 'univ_yr') and (kind == 'univ_yr' or rest == 'exit'):
        # univ_yr is a button under an older message, when the year came before the department
        answer_callback_query(callback_id)
        if message_id:
            edit_message_text(chat_id, message_id, get_msg(user.get('id'), 'choose_dept'),
                              reply_markup=build_department_keyboard('ex' if rest == 'exit' else 'ud', user.get('id')))
        return True

    if kind in ('ud', 'univ_dept', 'cy', 'cs', 'cbuy', 'ex', 'ebuy'):
        dept, _, rest = rest.partition(':')
        if dept not in UNIVERSITY_COURSES:
            answer_callback_query(callback_id, 'Unknown package')
            return True
        page = None
        if kind in ('ud', 'univ_dept'):
            page = build_semesters_page(dept, user_id=user.get('id'))
        elif kind == 'cy':
            page = build_semesters_page(dept, _picked_courses(dept, rest), user.get('id'))
        elif kind == 'cs':
            semester, _, joined = rest.partition(':')
            if tuple(semester) not in _semesters(dept):
                answer_callback_query(callback_id, 'Unknown package')
                return True
            if len(joined) > MAX_COURSES * 3:
                answer_callback_query(callback_id, get_msg(user.get('id'), 'courses_full', MAX_COURSES), show_alert=True)
                return True
            page = build_courses_page(dept, semester[0], semester[1], _picked_courses(dept, joined), user.get('id'))
        elif kind == 'ex':
            page = build_exit_page(dept, user.get('id'))
        if page:
            answer_callback_query(callback_id)
            if message_id:
                edit_message_text(chat_id, message_id, page[0], reply_markup=page[1])
            return True
        if kind == 'ebuy':
            data, exam_department = 'package:exit-exam', dept
        else:
            signs = _picked_courses(dept, rest)
            if not signs:
                answer_callback_query(callback_id, 'Unknown package')
                return True
            data = 'package:' + picked_product_id(dept, signs)

    if data.startswith('package:'):
        package_key = data.split(':', 1)[1]
        if package_key == 'freshman':
            answer_callback_query(callback_id, 'Freshman')
            if message_id:
                edit_message_text(chat_id, message_id, get_msg(user.get('id'), 'choose_stream'), reply_markup=build_freshman_stream_keyboard(user.get('id')))
            return True
        if package_key == 'university-department':
            answer_callback_query(callback_id, 'University Department')
            if message_id:
                edit_message_text(chat_id, message_id, get_msg(user.get('id'), 'choose_dept'), reply_markup=build_department_keyboard('ud', user.get('id')))
            return True
        if package_key == 'remedial':
            answer_callback_query(callback_id, 'Remedial')
            if message_id:
                edit_message_text(chat_id, message_id, get_msg(user.get('id'), 'choose_stream'), reply_markup=build_remedial_keyboard(user.get('id')))
            return True
        if package_key == 'uat':
            answer_callback_query(callback_id, 'UAT')
            if message_id:
                edit_message_text(chat_id, message_id, get_msg(user.get('id'), 'choose_uni'), reply_markup=build_uat_keyboard(user.get('id')))
            return True
        if not is_on_sale(package_key):
            answer_callback_query(callback_id)
            if message_id:
                edit_message_reply_markup(chat_id, message_id)
            label = (get_package_by_key(package_key) or {}).get('label', 'COC Exam Preparation')
            send_message(chat_id, get_msg(user.get('id'), 'not_on_sale', label), reply_markup=build_package_keyboard())
            return True
        if package_key == 'coc':
            answer_callback_query(callback_id, 'COC Exam Preparation')
            if message_id:
                edit_message_text(chat_id, message_id, '📋 *COC Exam Preparation*\nSelect your exam field:', parse_mode='Markdown', reply_markup=build_coc_keyboard())
            return True

        package = get_package_by_key(package_key)
        if not package:
            answer_callback_query(callback_id, 'Unknown package')
            return True
        answer_callback_query(callback_id, package['label'])
        draft = _new_draft(user.get('id'))
        draft.update({'package': package['key'], 'step': 'phone'})
        if exam_department:
            draft['examDepartment'] = exam_department
        _save_draft(user.get('id'), draft)
        if message_id:
            edit_message_reply_markup(chat_id, message_id)
        send_message(chat_id,
                     get_msg(user.get('id'), 'package_chosen', package['label'], format_money(package['priceCents'], package['currency'])),
                     reply_markup=build_phone_share_keyboard(user.get('id')))
        return True

    if data == 'change_method' or data.startswith('method:'):
        # Buttons under older messages; the bot does not ask for the payment method any more.
        answer_callback_query(callback_id)
        if message_id:
            edit_message_reply_markup(chat_id, message_id)
        resume_draft(user.get('id'), chat_id)
        return True

    if data.startswith('approve:') and is_admin(user.get('id')):
        request_id = data.split(':', 1)[1]
        outcome, req = finalize_request(request_id, 'approved', user)
        if outcome == 'missing':
            answer_callback_query(callback_id, 'Request not found')
            return True
        if outcome == 'duplicate':
            answer_callback_query(callback_id, 'Not approved: this payment was already used for another approved request.', show_alert=True)
            return True
        # 'approved' without a voucher means an earlier attempt stopped halfway; finish it.
        if outcome == 'handled' and req.get('status') != 'approved':
            answer_callback_query(callback_id, 'Already handled (%s)' % req.get('status'), show_alert=True)
            return True

        if message_id:
            edit_message_reply_markup(chat_id, message_id)
            send_message(chat_id, '✅ Approved request `%s`' % request_id, parse_mode='Markdown')

        result = assign_voucher(request_id, user)
        if result in ('ok', 'already'):
            reached = send_code(request_id)
            answer_callback_query(callback_id, 'Approved! The code was sent to the buyer.')
            if not (reached or {}).get('ok'):
                send_message(chat_id, '⚠️ I could not send a message to the buyer of request %s. They can get their code '
                                      'with /myaccess. Their phone: %s' % (request_id, (req.get('phone') or {}).get('number')))
        else:
            answer_callback_query(callback_id, 'Could not assign a voucher (%s). Send /pending to retry.' % result, show_alert=True)
        return True

    # The same checks again for showing: leaving the channel must not open a way around them.
    if data.startswith(('claim_voucher:', 'show_p:', 'show_c:', 'show_pc:')):
        action, request_id = data.split(':', 1)
        shown = action[5:] if action.startswith('show_') else ''
        req = get_request_by_id(request_id)
        if not req:
            answer_callback_query(callback_id, 'Request not found')
            return True

        target_user_id = str(req.get('userId'))
        current_user_id = str(user.get('id'))
        if target_user_id != current_user_id and not is_admin(user.get('id')):
            answer_callback_query(callback_id, 'Unauthorized')
            return True

        is_member = is_channel_member(current_user_id)
        if is_member is None and not is_admin(user.get('id')):
            answer_callback_query(callback_id, get_msg(user.get('id'), 'try_later'), show_alert=True)
            if ADMIN_CHAT_ID:
                send_message(ADMIN_CHAT_ID, '⚠️ A buyer could not claim their voucher because I cannot check who is in %s. '
                                            'Make sure this bot is an administrator of the channel.'
                             % os.environ.get('TELEGRAM_CHANNEL', '@temhiroapp_official'))
            return True

        if is_member or is_admin(user.get('id')):
            user_phone = (req.get('phone') or {}).get('number') or ''
            voucher_phrase = (req.get('voucher') or {}).get('phrase') or ''
            if not voucher_phrase:
                send_message(chat_id, build_approved_pending_voucher_message(req))
                answer_callback_query(callback_id)
                return True
            txt, kb = build_approved_message(req.get('packageLabel'), voucher_phrase, user_id=current_user_id, phone_number=user_phone,
                                             request_id=request_id, shown=shown)
            if message_id:
                edit_message_text(chat_id, message_id, txt, reply_markup=kb, parse_mode='Markdown')
            else:
                send_message(chat_id, txt, reply_markup=kb, parse_mode='Markdown')
            answer_callback_query(callback_id)
        else:
            answer_callback_query(callback_id, get_msg(user.get('id'), 'channel_first'), show_alert=True)
        return True

    if data.startswith('reject:') and is_admin(user.get('id')):
        request_id = data.split(':', 1)[1]
        outcome, req = finalize_request(request_id, 'rejected', user)
        if outcome != 'ok':
            answer_callback_query(callback_id, 'Request not found' if outcome == 'missing'
                                  else 'Already handled (%s)' % req.get('status'), show_alert=True)
            return True
        if message_id:
            edit_message_reply_markup(chat_id, message_id)
            send_message(chat_id, '❌ Rejected request `%s`' % request_id, parse_mode='Markdown')
        send_message(req.get('userId'), build_rejected_message(req))
        answer_callback_query(callback_id, 'Rejected')
        return True

    if data.startswith('assign:') and can_assign_vouchers(user.get('id')):
        request_id = data.split(':', 1)[1]
        result = assign_voucher(request_id, user)
        if result == 'ok':
            send_code(request_id)
            answer_callback_query(callback_id, 'Voucher assigned and sent')
            send_pending_summary(user)
        elif result == 'not_approved':
            answer_callback_query(callback_id, 'This request is not approved')
        elif result == 'already':
            answer_callback_query(callback_id, 'Already assigned')
        else:
            answer_callback_query(callback_id, 'Request not found')
        return True

    return False


def get_request_by_id(request_id):
    data = read_json(USERS_FILE, default_users())
    for req in (data.get('requests') or {}).values():
        if req.get('requestId') == request_id:
            return req
    return None


def write_exports_and_send(chat_id):
    def _collect(data):
        requests = (data.get('requests') or {}).values()
        by_package = {}
        for req in requests:
            by_package.setdefault(req.get('packageKey'), []).append(req)
        return by_package

    by_package = _collect(read_json(USERS_FILE, default_users()))
    written = write_exports(by_package)
    for file_path in written:
        send_document(chat_id, file_path)


# ---------------------------------------------------------------------------
# Flask app
# ---------------------------------------------------------------------------

app = Flask(__name__)

# PythonAnywhere WSGI entry point imports `application` (see wsgi.py).
application = app


@app.route('/')
def index():
    return jsonify({
        'service': 'tinat-bot',
        'status': 'ok',
        'time': utcnow(),
        'webhook_path': '/telegram-webhook',
        'redeem_path': '/api/v1/vouchers/redeem',
    })


@app.errorhandler(404)
@app.errorhandler(405)
@app.errorhandler(500)
def json_error(exc):
    """The app can only read JSON, so never answer it with an HTML error page."""
    code = getattr(exc, 'code', None) or 500
    names = {404: 'NOT_FOUND', 405: 'METHOD_NOT_ALLOWED'}
    return jsonify({'success': False, 'error': names.get(code, 'SERVER_ERROR')}), code


@app.route('/health')
def health():
    return jsonify({'ok': True, 'status': 'ok', 'time': utcnow()})


def webhook_secret():
    return hmac.new(TELEGRAM_BOT_TOKEN.encode(), b'telegram-webhook', hashlib.sha256).hexdigest()


@app.route('/telegram-webhook', methods=['POST'])
def telegram_webhook():
    # Only Telegram knows this secret. Without the check anyone could post an
    # update that claims to come from the admin.
    sent = request.headers.get('X-Telegram-Bot-Api-Secret-Token', '')
    if not TELEGRAM_BOT_TOKEN or not hmac.compare_digest(sent.encode(), webhook_secret().encode()):
        return jsonify({'ok': False, 'error': 'forbidden'}), 403

    update = request.get_json(silent=True) or {}
    if not update:
        return '', 200

    update_id = update.get('update_id')
    try:
        if record_update(update_id):
            return jsonify({'ok': True, 'duplicate': True})
        if handle_callback(update) or handle_message(update) or handle_contact(update):
            pass
        return jsonify({'ok': True})
    except Exception:
        logger.exception('Unhandled error while processing update %s', update_id)
        return jsonify({'ok': False, 'error': 'internal error'}), 200


REDEEM_ERROR_HTTP = {
    'INVALID_CODE': 400,
    'NOT_ASSIGNED': 400,
    'ALREADY_REDEEMED': 400,
    'VOUCHER_REVOKED': 400,
    'NOT_OWNER': 400,
    'PAYMENT_NOT_APPROVED': 400,
    'UNAUTHORIZED': 401,
    'RATE_LIMITED': 429,
    'BAD_REQUEST': 400,
}


def _redeem_error(message):
    """Map an internal redeem_code error message to a contract error code."""
    mapping = {
        'No matching voucher found': 'INVALID_CODE',
        'Voucher is not assigned to you yet': 'NOT_ASSIGNED',
        'Voucher already redeemed': 'ALREADY_REDEEMED',
        'Voucher was revoked': 'VOUCHER_REVOKED',
    }
    return mapping.get(message, 'BAD_REQUEST')


@app.route('/api/v1/android/price', methods=['GET'])
def android_price_api():
    """What the bot will ask for a product now, so /editprice also changes the price in the app.

    Success: {success, amount}, amount in ETB
    """
    if not rate_limit_redeem('price-ip:' + _client_ip(), ANDROID_IP_RATE_LIMIT_MAX, ANDROID_RATE_LIMIT_WINDOW_MS):
        return jsonify({'success': False, 'error': 'RATE_LIMITED'}), 429
    price = get_product_price(request.args.get('productId'))
    # Not on sale (a course without lessons, COC while it is off) is refused
    # the same way, so the app shows no payment details for it.
    if price is None or not is_on_sale(request.args.get('productId')):
        return jsonify({'success': False, 'error': 'INVALID_PRODUCT_ID'}), 400
    return jsonify({'success': True, 'amount': price // 100}), 200


COURSE_REQUEST_FIELDS = (
    ('department', 'Department'), ('university', 'University'), ('year', 'Year'),
    ('semester', 'Semester'), ('courseName', 'Course'), ('courseCode', 'Course code'),
)


@app.route('/api/v1/android/course-request', methods=['POST'])
def android_course_request_api():
    """A student misses a course in the app. The request goes to the admin's chat, and is not stored here.

    Body: {department, university, year, semester, courseName, courseCode}; only courseCode may be empty
    """
    body = request.get_json(silent=True)
    if not isinstance(body, dict):
        return jsonify({'success': False, 'error': 'BAD_REQUEST'}), 400
    # One line each, so nobody can write a message that looks like it is from the bot itself
    values = {key: ' '.join(str(body.get(key) or '').split())[:120] for key, _ in COURSE_REQUEST_FIELDS}
    if not all(value for key, value in values.items() if key != 'courseCode'):
        return jsonify({'success': False, 'error': 'BAD_REQUEST'}), 400
    if not rate_limit_redeem('course-ip:' + _client_ip(), 10, ANDROID_RATE_LIMIT_WINDOW_MS):
        return jsonify({'success': False, 'error': 'RATE_LIMITED'}), 429
    if not rate_limit_redeem('course-all', 100, 60 * 60 * 1000):
        return jsonify({'success': False, 'error': 'RATE_LIMITED'}), 429
    lines = ['%s: %s' % (label, values[key] or 'not given') for key, label in COURSE_REQUEST_FIELDS]
    sent = send_message(ADMIN_CHAT_ID, '📚 A student asks for a course\n\n' + '\n'.join(lines)) if ADMIN_CHAT_ID else None
    if not (sent or {}).get('ok'):
        return jsonify({'success': False, 'error': 'NOT_SENT'}), 500
    return jsonify({'success': True}), 200


def _authenticate(body):
    """Resolve the authenticated Telegram user id from a request body.

    Accepts either a Mini App initData (verified against the bot token) or a
    previously-issued authToken (from /api/v1/auth/login). Returns the user id
    string, or None when unauthenticated.
    """
    auth_token = str(body.get('authToken') or '').strip()
    if auth_token:
        return resolve_auth_token(auth_token)

    user = verify_init_data(body.get('initData'))
    if user is None:
        return None
    return str(user.get('id'))


@app.route('/api/v1/auth/login', methods=['POST'])
def auth_login_api():
    """Log in a Telegram user from the native Android SDK payload.

    Body (the fields the telegram-login-android SDK hands back):
        {id, first_name, last_name, username, auth_date, hash}
    The hash is verified against the bot token, then a short-lived authToken
    is returned that the app passes to /redeem or /status.

    Success: {ok, userId, authToken, expiresAt}
    Errors:  {ok: false, error: UNAUTHORIZED|BAD_REQUEST}
    """
    if request.mimetype not in ('application/json', 'text/json'):
        return jsonify({'ok': False, 'error': 'BAD_REQUEST'}), 400

    body = request.get_json(silent=True) or {}
    user = verify_login_widget(body)
    if user is None:
        return jsonify({'ok': False, 'error': 'UNAUTHORIZED'}), 401

    token = issue_auth_token(user['id'])
    return jsonify({
        'ok': True,
        'userId': user['id'],
        'authToken': token,
        'expiresAt': utcnow(offset_seconds=AUTH_TOKEN_TTL_SECONDS),
    }), 200


@app.route('/api/v1/vouchers/redeem', methods=['POST'])
def redeem_voucher_api():
    """Redeem a voucher owned by the Telegram user in the Mini App.

    Body: { "initData": "...", "code": "G5LE37QI45M2", "deviceId": "..." }
    `phrase` and `voucherPhrase` are accepted as aliases of `code`. The
    initData hash is verified against the bot token before the voucher is
    atomically marked REDEEMED, and an entitlement is recorded.

    Success:  {ok, packageKey, packageLabel, redeemedAt, access}
    Errors:   {ok: false, error: INVALID_CODE|ALREADY_REDEEMED|...}
    """
    if request.mimetype not in ('application/json', 'text/json'):
        return jsonify({'ok': False, 'error': 'BAD_REQUEST'}), 400

    body = request.get_json(silent=True) or {}
    phrase = str(body.get('code') or body.get('phrase') or body.get('voucherPhrase') or '').strip()
    device_id = str(body.get('deviceId') or '')

    if not phrase:
        return jsonify({'ok': False, 'error': 'BAD_REQUEST'}), 400

    owner_id = _authenticate(body)
    if owner_id is None:
        return jsonify({'ok': False, 'error': 'UNAUTHORIZED'}), 401

    if not rate_limit_redeem(owner_id):
        return jsonify({'ok': False, 'error': 'RATE_LIMITED'}), 429

    result = redeem_code(owner_id, phrase, device_id)
    if isinstance(result, dict) and 'error' in result:
        error = _redeem_error(result['error'])
        return jsonify({'ok': False, 'error': error}), REDEEM_ERROR_HTTP[error]

    return jsonify({
        'ok': True,
        'packageKey': result.get('packageKey'),
        'packageLabel': result.get('packageLabel'),
        'redeemedAt': result.get('redeemedAt'),
        'access': {
            'packageKey': result.get('packageKey'),
            'enabled': True,
        },
    }), 200


@app.route('/api/v1/vouchers/status', methods=['POST'])
def voucher_status_api():
    """Check whether a voucher is valid for this user, without consuming it.

    Body: { "initData": "...", "code": "G5LE37QI45M2" }
    Success: {ok: true, status: ASSIGNED|REDEEMED|..., packageKey, packageLabel}
    Errors:  {ok: false, error: INVALID_CODE|NOT_OWNER|...}
    """
    if request.mimetype not in ('application/json', 'text/json'):
        return jsonify({'ok': False, 'error': 'BAD_REQUEST'}), 400

    body = request.get_json(silent=True) or {}
    phrase = str(body.get('code') or body.get('phrase') or body.get('voucherPhrase') or '').strip()

    if not phrase:
        return jsonify({'ok': False, 'error': 'BAD_REQUEST'}), 400

    owner_id = _authenticate(body)
    if owner_id is None:
        return jsonify({'ok': False, 'error': 'UNAUTHORIZED'}), 401

    data = read_json(VOUCHERS_FILE, default_vouchers())
    issued = data.get('issued') or {}
    entry = None
    for candidate in issued.values():
        if str(candidate.get('phrase')) == phrase:
            entry = candidate
            break

    if entry is None:
        return jsonify({'ok': False, 'error': 'INVALID_CODE'}), 400

    status = normalize_voucher_status(entry)
    if status == 'redeemed':
        return jsonify({'ok': False, 'error': 'ALREADY_REDEEMED'}), 400
    if str(entry.get('ownerId')) != str(owner_id):
        return jsonify({'ok': False, 'error': 'NOT_OWNER'}), 400
    if status != 'assigned':
        return jsonify({'ok': False, 'error': 'NOT_ASSIGNED'}), 400

    return jsonify({
        'ok': True,
        'status': 'ASSIGNED',
        'packageKey': entry.get('packageKey'),
        'packageLabel': entry.get('packageLabel'),
    }), 200


ANDROID_ACTIVATE_ERRORS = {
    'Invalid phone number': 'INVALID_PHONE',
    'Missing redeem code': 'BAD_REQUEST',
    'No matching voucher found': 'INVALID_CODE',
    'Voucher already redeemed': 'ALREADY_REDEEMED',
    'Voucher was revoked': 'VOUCHER_REVOKED',
    'Voucher is not assigned to you yet': 'NOT_ASSIGNED',
    'Phone does not match the voucher owner': 'PHONE_MISMATCH',
    'Phone number was not verified through Telegram': 'PHONE_NOT_VERIFIED',
    'Payment was not approved': 'PAYMENT_NOT_APPROVED',
    'Package is invalid': 'PACKAGE_INVALID',
}

ANDROID_ERROR_HTTP = {
    'BAD_REQUEST': 400,
    'INVALID_PHONE': 400,
    'INVALID_CODE': 400,
    'ALREADY_REDEEMED': 400,
    'VOUCHER_REVOKED': 400,
    'NOT_ASSIGNED': 400,
    'PHONE_MISMATCH': 400,
    'PHONE_NOT_VERIFIED': 400,
    'PAYMENT_NOT_APPROVED': 400,
    'PACKAGE_INVALID': 400,
    'RATE_LIMITED': 429,
    'UNAUTHORIZED': 401,
    'TOKEN_EXPIRED': 401,
    'TOKEN_REVOKED': 401,
    'ENTITLEMENT_NOT_FOUND': 404,
}


def _android_activate_error(message):
    return ANDROID_ACTIVATE_ERRORS.get(message, 'BAD_REQUEST')


def _client_ip():
    # Callers can put anything at the start of X-Forwarded-For. X-Real-IP and
    # the last forwarded entry are written by the hosting proxy itself.
    forwarded = request.headers.get('X-Forwarded-For', '').split(',')[-1].strip()
    return request.headers.get('X-Real-IP', '').strip() or forwarded or request.remote_addr or 'unknown'


@app.route('/api/v1/android/activate', methods=['POST'])
def android_activate_api():
    """Activate a purchased package from the standalone Android app.

    Body: { "phone": "+2519XXXXXXXX", "code": "BIO-82KF-91XP" }
    The backend verifies everything against its own records (voucher state,
    owner phone, Telegram phone verification, payment approval, package) and
    never trusts app-supplied identity. On success the voucher is marked
    REDEEMED atomically, an entitlement is created, and an app access token
    is returned.

    Success:  {success, accessToken, package: {id, productId, name}}
    `id` is the package name the app uses; `productId` is exactly what was bought.
    Errors:   {success: false, error: INVALID_CODE|PHONE_MISMATCH|...}
    """
    if request.mimetype not in ('application/json', 'text/json'):
        return jsonify({'success': False, 'error': 'BAD_REQUEST'}), 400

    body = request.get_json(silent=True) or {}
    phone = normalize_phone(body.get('phone'))
    phrase = str(body.get('code') or '').strip()
    ip = _client_ip()

    if not phone or not phrase:
        return jsonify({'success': False, 'error': 'BAD_REQUEST'}), 400
    if not is_plausible_phone(phone):
        return jsonify({'success': False, 'error': 'INVALID_PHONE'}), 400

    if not rate_limit_redeem('android-phone:' + phone, ANDROID_RATE_LIMIT_MAX, ANDROID_RATE_LIMIT_WINDOW_MS):
        return jsonify({'success': False, 'error': 'RATE_LIMITED'}), 429
    if not rate_limit_redeem('android-code:' + phrase, ANDROID_RATE_LIMIT_MAX, ANDROID_RATE_LIMIT_WINDOW_MS):
        return jsonify({'success': False, 'error': 'RATE_LIMITED'}), 429
    if not rate_limit_redeem('android-ip:' + ip, ANDROID_IP_RATE_LIMIT_MAX, ANDROID_RATE_LIMIT_WINDOW_MS):
        return jsonify({'success': False, 'error': 'RATE_LIMITED'}), 429

    logger.info('Android activation attempt phone=%s code_len=%d ip=%s', mask_phone(phone), len(phrase), ip)

    result = activate_voucher(phone, phrase)
    if isinstance(result, dict) and 'error' in result:
        error = _android_activate_error(result['error'])
        logger.info('Android activation failed: %s', error)
        return jsonify({'success': False, 'error': error}), ANDROID_ERROR_HTTP[error]

    token = issue_access_token(result)
    return jsonify({
        'success': True,
        'accessToken': token,
        'package': {
            'id': app_package_id(result.get('packageKey')),
            'productId': result.get('packageKey'),
            'name': result.get('packageLabel'),
        },
    }), 200


@app.route('/api/v1/android/entitlement', methods=['GET'])
def android_entitlement_api():
    """Look up the package authorized by an app access token.

    Authorization: Bearer <accessToken>
    Success: {success, package: {id, name}, entitlement: {...}}
    Errors:  {success: false, error: UNAUTHORIZED|TOKEN_EXPIRED|TOKEN_REVOKED|
              ENTITLEMENT_NOT_FOUND}
    """
    auth_header = request.headers.get('Authorization', '')
    scheme, _, token = auth_header.partition(' ')
    if scheme.lower() != 'bearer' or not token.strip():
        return jsonify({'success': False, 'error': 'UNAUTHORIZED'}), 401

    status, entry = resolve_access_token(token.strip())
    if status == 'unknown':
        return jsonify({'success': False, 'error': 'UNAUTHORIZED'}), 401
    if status == 'expired':
        return jsonify({'success': False, 'error': 'TOKEN_EXPIRED'}), 401
    if status == 'revoked':
        return jsonify({'success': False, 'error': 'TOKEN_REVOKED'}), 401

    data = read_json(ENTITLEMENTS_FILE, default_entitlements())
    entitlement = (data.get('entitlements') or {}).get(str(entry.get('entitlementId')))
    if entitlement is None or entitlement.get('revoked'):
        error = 'ENTITLEMENT_NOT_FOUND' if entitlement is None else 'TOKEN_REVOKED'
        return jsonify({'success': False, 'error': error}), ANDROID_ERROR_HTTP[error]

    return jsonify({
        'success': True,
        'package': {
            'id': app_package_id(entitlement.get('packageKey')),
            'productId': entitlement.get('packageKey'),
            'name': entitlement.get('packageLabel'),
        },
        'entitlement': {
            'entitlementId': entitlement.get('entitlementId'),
            'packageKey': entitlement.get('packageKey'),
            'packageLabel': entitlement.get('packageLabel'),
            'activatedAt': entitlement.get('redeemedAt'),
        },
    }), 200


def register_webhook():
    """Register the Telegram webhook for this PythonAnywhere host."""
    if not TELEGRAM_BOT_TOKEN:
        logger.error('Cannot register webhook: missing TELEGRAM_BOT_TOKEN')
        return None

    if 'PA_WEBSITE_URL' in os.environ:
        base_url = os.environ['PA_WEBSITE_URL'].rstrip('/')
    else:
        username = os.environ.get('PA_USERNAME', '').strip()
        base_url = ('https://%s.pythonanywhere.com' % username) if username else 'http://127.0.0.1:5000'

    webhook_url = base_url + '/telegram-webhook'
    allowed = json.dumps(['message', 'callback_query', 'channel_post'])
    payload = {
        'url': webhook_url,
        'allowed_updates': allowed,
        'secret_token': webhook_secret(),
        'drop_pending_updates': False,
    }
    result = tg_call('setWebhook', data=payload)
    if result and result.get('ok'):
        logger.info('Webhook registered at %s', webhook_url)
    else:
        logger.error('Failed to register webhook: %s', result)
    return result


if __name__ == '__main__':
    app.run(host='127.0.0.1', port=int(os.environ.get('PORT', '5000')))

