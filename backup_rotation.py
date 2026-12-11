"""Eastern daily destinations and conservative post-verification retention."""
from datetime import datetime
from zoneinfo import ZoneInfo
from pathlib import Path
import json
import os
import re
import shutil
import time

CONFIG_FILE = Path(__file__).with_name('indexer_config.json')
MARKER = '.opensearch-backup.json'
KEEP = 10


def enabled(base):
    try:
        config = json.loads(CONFIG_FILE.read_text(encoding='utf-8'))
        return config.get('nas_dated_backups', True) and os.path.normcase(os.path.normpath(base)) == os.path.normcase(os.path.normpath(config.get('network_backup_target', '')))
    except (OSError, ValueError):
        return False


def destination(base, now=None):
    now = now or datetime.now(ZoneInfo('America/Indiana/Indianapolis'))
    if now.tzinfo is None:
        raise ValueError('Backup date requires a timezone-aware time')
    day = now.astimezone(ZoneInfo('America/Indiana/Indianapolis')).strftime('%Y_%m_%d')
    return str(Path(base).with_name(Path(base).name + '_' + day))


def prepare(attempt):
    if not attempt.get('rotation_base'):
        return
    base = Path(attempt['rotation_base']).resolve()
    current = Path(attempt['target'])
    pattern = re.compile(re.escape(base.name) + r'_\d{4}_\d{2}_\d{2}')
    if not pattern.fullmatch(current.name) or current.is_symlink() or current.is_junction() or current.resolve().parent != base.parent:
        raise RuntimeError('Unsafe dated backup destination')
    current.mkdir(exist_ok=True)
    marker = current / MARKER
    if marker.exists():
        metadata = json.loads(marker.read_text(encoding='utf-8'))
        if metadata.get('owner') != 'OpenSearch daily backup' or metadata.get('base') != str(base):
            raise RuntimeError('Dated destination is not owned by this backup configuration')
    else:
        if any(current.iterdir()):
            raise RuntimeError('Refusing to overwrite an unmanaged dated folder')
        marker.write_text(json.dumps({'owner': 'OpenSearch daily backup', 'base': str(base),
                                      'verified_at': None}), encoding='utf-8')


def verified_jobs(attempt):
    jobs = attempt.get('jobs', [])
    return attempt.get('expected_jobs', 4) == 4 and len(jobs) == 4 and all(
        0 <= job.get('copy_exit_code', -1) <= 7 and job.get('verification_exit_code') in (0, 2) for job in jobs)


def retain_verified(attempt):
    """Never delete anything until the latest full backup is verified."""
    base = attempt.get('rotation_base')
    if not base or not verified_jobs(attempt):
        return
    base = Path(base).resolve()
    original = Path(attempt['target'])
    if original.is_symlink() or original.is_junction():
        raise RuntimeError('Unsafe dated backup destination')
    current = original.resolve()
    pattern = re.compile(re.escape(base.name) + r'_(\d{4}_\d{2}_\d{2})')
    if current.parent != base.parent or not pattern.fullmatch(current.name) or current.is_symlink() or current.is_junction():
        raise RuntimeError('Unsafe dated backup destination')
    marker = {'owner': 'OpenSearch daily backup', 'base': str(base), 'verified_at': time.time()}
    (current / MARKER).write_text(json.dumps(marker), encoding='utf-8')
    candidates = []
    for folder in base.parent.iterdir():
        match = pattern.fullmatch(folder.name)
        if not match or not folder.is_dir() or folder.is_symlink() or folder.is_junction():
            continue
        try:
            datetime.strptime(match[1], '%Y_%m_%d')
            metadata = json.loads((folder / MARKER).read_text(encoding='utf-8'))
            if metadata.get('owner') != marker['owner'] or metadata.get('base') != str(base):
                continue
        except (OSError, ValueError):
            continue
        candidates.append(folder)
    candidates.sort(key=lambda p: p.name)
    # Reserve a slot for this verified attempt, even if the PC date was moved back.
    others = [p for p in candidates if p != current]
    deleted = []
    for folder in others[:max(0, len(candidates) - KEEP)]:
        resolved = folder.resolve()
        if resolved.parent != base.parent or resolved != folder or folder.is_junction():
            raise RuntimeError('Unsafe retention deletion target')
        shutil.rmtree(resolved)
        deleted.append(folder.name)
    attempt['retention'] = {'keep': KEEP, 'retained': len(candidates) - len(deleted), 'deleted': deleted}
