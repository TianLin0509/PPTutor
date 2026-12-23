"""Read-only physical accounting; only short-lived _tmp is outside the limit."""
import os
import shutil
from pathlib import Path

from . import vault


def db_bytes(root: Path) -> int:
    total = 0
    for name in ('versions.db', 'versions.db-wal', 'versions.db-shm'):
        try:
            total += (root/name).stat().st_size
        except FileNotFoundError:
            pass
    return total


def disk_free() -> int | None:
    """版本库所在磁盘的剩余空间；问不到就返回 None（不能因为问不到而停止留版）。"""
    root = vault._vault_dir_no_create()
    for folder in (root, *root.parents):
        try:
            return shutil.disk_usage(folder).free
        except OSError:
            continue
    return None


def usage() -> dict:
    root = vault._vault_dir_no_create()
    total = temporary = database = relevant = 0
    stack = [(root, False, False)]
    try:
        root.stat()
    except FileNotFoundError:
        return {'saved_bytes': 0, 'temporary_bytes': 0, 'total_bytes': 0,
                'database_bytes': 0, 'budget_relevant_bytes': 0, 'directory': str(root)}
    while stack:
        directory, is_temporary, is_backup = stack.pop()
        # Permission and I/O failures must surface, not turn an unknown size into zero.
        with os.scandir(directory) as entries:
            for entry in entries:
                if entry.is_dir(follow_symlinks=False):
                    stack.append((Path(entry.path),
                                  is_temporary or (directory == root and entry.name == '_tmp'),
                                  is_backup or (directory == root and entry.name == 'backups')))
                elif entry.is_file(follow_symlinks=False):
                    size = os.stat(entry.path).st_size if entry.name.startswith('versions.db') else entry.stat().st_size
                    total += size
                    if is_temporary:
                        temporary += size
                    is_database = (directory == root and entry.name in
                                   ('versions.db', 'versions.db-wal', 'versions.db-shm'))
                    if is_database:
                        database += size
                    if not (is_temporary or is_backup or is_database):
                        relevant += size
    return {'saved_bytes': total-temporary, 'temporary_bytes': temporary, 'total_bytes': total,
            'database_bytes': database, 'budget_relevant_bytes': relevant, 'directory': str(root)}
