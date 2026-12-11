"""Persist the latest backup attempt separately from indexing and probe NAS access."""
import json
import os
from pathlib import Path
import threading
import time
import uuid
import backup_rotation

STATE_FILE = Path(__file__).with_name('backup_state.json')
DEFAULT_TARGET = r'\\Synology_NAS\Data\Backups'
_lock = threading.Lock()
_access = {}
_leases = {}


def configured_target():
    try:
        return json.loads(Path(__file__).with_name('indexer_config.json').read_text(encoding='utf-8')).get('network_backup_target', '')
    except (OSError, ValueError):
        return ''


def load_state():
    try:
        return json.loads(STATE_FILE.read_text(encoding='utf-8'))
    except (OSError, ValueError):
        return {}


def save_state(state):
    with _lock:
        temporary = STATE_FILE.with_suffix(f'.{uuid.uuid4().hex}.tmp')
        try:
            temporary.write_text(json.dumps(state, indent=2), encoding='utf-8')
            os.replace(temporary, STATE_FILE)
        finally:
            if temporary.exists():
                temporary.unlink()


def begin_attempt(target, expected_jobs=4, scope='All backups'):
    rotation_base = target if backup_rotation.enabled(target) else None
    lease = None
    if rotation_base:
        target = backup_rotation.destination(target)
        import msvcrt
        lease = open(STATE_FILE.with_suffix('.lock'), 'a+b')
        if os.fstat(lease.fileno()).st_size == 0:
            lease.write(b'0')
            lease.flush()
        lease.seek(0)
        try:
            msvcrt.locking(lease.fileno(), msvcrt.LK_NBLCK, 1)
        except OSError:
            lease.close()
            raise RuntimeError('Another NAS backup is already running')
    old = load_state()
    state = {'attempt_id': uuid.uuid4().hex, 'target': target, 'status': 'running',
             'process_id': os.getpid(),
             'expected_jobs': expected_jobs, 'scope': scope,
             'started_at': time.time(), 'completed_at': None, 'jobs': [],
             'last_success': old.get('last_success')}
    if rotation_base:
        state['rotation_base'] = rotation_base
        _leases[state['attempt_id']] = lease
    try:
        save_state(state)
    except BaseException:
        _leases.pop(state['attempt_id'], None)
        if lease:
            lease.close()
        raise
    return state


def finish_attempt(state, error=None):
    state['completed_at'] = time.time()
    # A successful command alone is insufficient: all NAS jobs must verify.
    jobs = state.get('jobs', [])
    verified = len(jobs) == state.get('expected_jobs', 4) and all(0 <= job.get('copy_exit_code', -1) <= 7 and
                           job.get('verification_exit_code') in (0, 2) for job in jobs)
    if error or not verified:
        state['status'] = 'failed'
        state['error'] = str(error or 'Not all backup jobs were verified')
    else:
        state['status'] = 'succeeded'
        state.pop('error', None)
        state['last_success'] = {'completed_at': state['completed_at'], 'target': state['target'], 'scope': state.get('scope', 'All backups')}
    save_state(state)
    lease = _leases.pop(state['attempt_id'], None)
    if lease:
        lease.close()
    return state['status'] == 'succeeded'


def _probe(target):
    try:
        with os.scandir(target) as entries:
            next(entries, None)
        result = {'accessible': True, 'error': None}
    except OSError as error:
        result = {'accessible': False, 'error': str(error)}
    with _lock:
        _access[target] = dict(result, checked_at=time.time(), checking=False)


def destination_access(target, ttl=15):
    if not target:
        return {'accessible': False, 'error': 'No NAS destination configured', 'checking': False, 'checked_at': time.time()}
    with _lock:
        current = dict(_access.get(target, {'accessible': None, 'error': None, 'checked_at': None, 'checking': False}))
        if not current['checking'] and (current['checked_at'] is None or time.time() - current['checked_at'] >= ttl):
            current['checking'] = True
            _access[target] = current
            threading.Thread(target=_probe, args=(target,), daemon=True).start()
        return current


def ui_status():
    base = configured_target()
    state = load_state()
    matches = bool(state) and os.path.normcase(state.get('rotation_base', state.get('target', ''))) == os.path.normcase(base)
    target = state['target'] if matches else (backup_rotation.destination(base) if base and backup_rotation.enabled(base) else base)
    if state.get('status') == 'running' and state.get('process_id'):
        import psutil
        if not psutil.pid_exists(state['process_id']):
            state = dict(state, status='interrupted', error='Backup process ended without recording a verified result')
    return {'configured_target': target, 'destination': destination_access(target),
            'latest_attempt': state or None,
            'rotation_enabled': backup_rotation.enabled(base), 'retention_limit': backup_rotation.KEEP,
            'target_matches_latest_attempt': matches}
