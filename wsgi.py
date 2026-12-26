# PythonAnywhere WSGI entry point - free forever hosting (webhook mode).
# Copy this file's contents into the WSGI file PythonAnywhere creates at
# /var/www/<username>_pythonanywhere_com_wsgi.py, adjusting PROJECT_HOME
# if you cloned the repo to a different folder.
import os
import sys

PROJECT_HOME = os.path.expanduser('~/tinat-app-bot-')
if PROJECT_HOME not in sys.path:
    sys.path.insert(0, PROJECT_HOME)

os.chdir(PROJECT_HOME)

from flask_app import application, register_webhook  # noqa: E402

# Register (or refresh) the Telegram webhook once per worker start.
# Safe to repeat: setWebhook with the same URL/secret is idempotent.
try:
    register_webhook()
except Exception:
    pass
