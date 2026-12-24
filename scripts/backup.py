"""Back up the bot's data stores.

    python scripts/backup.py

Writes backups/tinat_<name>_<timestamp>.zip for the data and exports folders
and keeps the newest BACKUP_KEEP of each (default 14). Safe while the bot is
live: every store is replaced in one step, so a copy is never half-written.

Reads DATA_DIR and EXPORTS_DIR like the bot does. BACKUP_DIR sets where the
zips go; copy them off the server too, or losing it loses the backups.
"""

import glob
import os
import shutil
import sys
import time

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def folder(variable, default):
    path = os.environ.get(variable) or default
    return path if os.path.isabs(path) else os.path.join(BASE_DIR, path)


DATA_DIR = folder('DATA_DIR', 'data')
EXPORTS_DIR = folder('EXPORTS_DIR', 'exports')
BACKUP_DIR = folder('BACKUP_DIR', 'backups')
BACKUP_KEEP = max(1, int(os.environ.get('BACKUP_KEEP', '14')))


def backup_dir(name, source_dir):
    if not os.path.isdir(source_dir):
        print('skip %s: %s not found' % (name, source_dir))
        return
    os.makedirs(BACKUP_DIR, exist_ok=True)
    timestamp = time.strftime('%Y%m%d_%H%M%S')
    path = shutil.make_archive(os.path.join(BACKUP_DIR, 'tinat_%s_%s' % (name, timestamp)), 'zip', source_dir)
    print('backed up %s -> %s' % (name, path))
    for old in sorted(glob.glob(os.path.join(BACKUP_DIR, 'tinat_%s_*.zip' % name)))[:-BACKUP_KEEP]:
        os.remove(old)
        print('removed old backup %s' % old)


def main():
    if not os.path.isdir(DATA_DIR):
        sys.exit('Backup FAILED: %s not found' % DATA_DIR)
    backup_dir('data', DATA_DIR)
    backup_dir('exports', EXPORTS_DIR)
    print('Backup done.')


if __name__ == '__main__':
    main()
