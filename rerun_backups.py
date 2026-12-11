"""Refresh local document backups, copy all NAS jobs, and verify each destination."""
import json
import os
from pathlib import Path
from concurrent.futures import ThreadPoolExecutor
from collections import deque
from itertools import islice

import ingest_documents as indexer
import backup_state


def main():
    config = json.loads(Path(__file__).with_name('indexer_config.json').read_text(encoding='utf-8'))
    target = config['network_backup_target']
    if os.path.normcase(os.path.normpath(target)) != os.path.normcase(r'\\Synology_NAS\Data\Backups'):
        raise RuntimeError('This rerun is restricted to the requested NAS destination')
    backup_dir = config.get('backup_directory', r'D:\Backups\Documents')
    roots = []
    for directory in sorted(config['selected_directories'], key=len):
        normalized = os.path.normcase(os.path.abspath(directory))
        if not any(normalized == previous or normalized.startswith(previous.rstrip('\\') + '\\') for previous in roots):
            roots.append(normalized)
    exclusions = {'.' + value.lower().lstrip('.') for value in config.get('exclude_backup_extensions', [])}
    attempt = backup_state.begin_attempt(target)
    indexer.BACKUP_FAILURES.clear()
    indexer.prevent_sleep()
    copied = cloud_only = 0
    try:
        def eligible():
            for path in indexer.scan_directories(roots):
                name = os.path.basename(path)
                if name.startswith(('~', '.')) or os.path.splitext(name)[1].lower() not in indexer.STRICT_DOCUMENT_EXTENSIONS:
                    continue
                if os.path.splitext(name)[1].lower() in exclusions:
                    continue
                if os.path.normcase(os.path.abspath(path)).startswith(r'd:\active research'):
                    continue  # Backed up directly to NAS, including all file types.
                yield path

        def copy(path):
            if indexer.is_cloud_only_placeholder(path):
                return 'cloud-only'
            return indexer.copy_file_to_backup(path, backup_dir)

        indexer.write_progress(True, 0, 0, 0, 'Refreshing local document backups before NAS transfer...')
        with ThreadPoolExecutor(max_workers=8) as pool:
            paths = iter(eligible())
            pending = deque(pool.submit(copy, path) for path in islice(paths, 32))
            while pending:
                result = pending.popleft().result()
                try:
                    pending.append(pool.submit(copy, next(paths)))
                except StopIteration:
                    pass
                copied += result != 'cloud-only' and result is not None
                cloud_only += result == 'cloud-only'
                if (copied + cloud_only) % 250 == 0:
                    indexer.write_progress(True, copied + cloud_only, copied, cloud_only,
                        f'Local backup refresh: {copied:,} available files checked; {cloud_only:,} cloud-only placeholders excluded')
        if indexer.BACKUP_FAILURES:
            raise RuntimeError(f'{len(indexer.BACKUP_FAILURES)} local document backups failed: ' + '; '.join(indexer.BACKUP_FAILURES[:5]))
        print(f'Local refresh complete: {copied:,} files checked; {cloud_only:,} cloud-only placeholders excluded', flush=True)
        attempt['local_files_checked'] = copied
        attempt['cloud_only_excluded'] = cloud_only
        backup_state.save_state(attempt)
        for source in (r'C:\Users\Paul Dexter\OneDrive\Endnote',
                       r'C:\Users\Paul Dexter\OneDrive\Finances and family\Quicken'):
            indexer.backup_full_directory(source, backup_dir)
        indexer.sync_to_network_target(backup_dir, target, attempt=attempt)
        indexer.write_progress(False, copied, copied, cloud_only,
            '✅ Latest NAS backup attempt succeeded; all four destinations verified', status='completed')
    except BaseException as error:
        backup_state.finish_attempt(attempt, str(error))
        indexer.write_progress(False, copied, copied, cloud_only,
            '❌ Latest NAS backup attempt failed', status='failed', error_details=str(error))
        raise
    finally:
        indexer.allow_sleep()


if __name__ == '__main__':
    main()
