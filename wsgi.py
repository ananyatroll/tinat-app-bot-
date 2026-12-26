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

# PythonAnywhere free accounts reach the internet only through this proxy.
# Consoles get it from the environment, web workers often do not, which
# shows up as 403 "not in whitelist" even for allowlisted api.telegram.org.
# Setting it here (before flask_app imports requests) fixes direct calls;
# harmless on paid accounts, where the proxy also works.
for _var in ('http_proxy', 'https_proxy', 'HTTP_PROXY', 'HTTPS_PROXY'):
    os.environ.setdefault(_var, 'http://proxy.server:3128')

from flask_app import application, register_webhook  # noqa: E402

# Register (or refresh) the Telegram webhook once per worker start.
# Safe to repeat: setWebhook with the same URL/secret is idempotent.
try:
    register_webhook()
except Exception:
    pass
