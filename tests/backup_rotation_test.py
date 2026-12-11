import json
from datetime import datetime, timezone
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch
import backup_rotation as rotation


class BackupRotationTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.base = Path(self.temp.name) / 'Backups'

    def attempt(self, day, verified=True):
        target = self.base.with_name('Backups_2026_12_' + str(day).zfill(2))
        target.mkdir(exist_ok=True)
        (target / 'document.txt').write_text(str(day))
        return {'rotation_base': str(self.base), 'target': str(target), 'expected_jobs': 4,
                'jobs': [{'copy_exit_code': 1, 'verification_exit_code': 0 if verified else 1} for _ in range(4)]}

    def test_same_eastern_day_reuses_folder_and_midnight_rolls_over(self):
        before = datetime(2026, 12, 12, 4, 59, tzinfo=timezone.utc)
        after = datetime(2026, 12, 12, 5, 0, tzinfo=timezone.utc)
        self.assertTrue(rotation.destination(str(self.base), before).endswith('Backups_2026_12_11'))
        self.assertTrue(rotation.destination(str(self.base), after).endswith('Backups_2026_12_12'))
        self.assertEqual(rotation.destination(str(self.base), before), rotation.destination(str(self.base), before.replace(hour=3)))

    def test_retains_ten_only_after_verified_and_ignores_unmanaged_folders(self):
        self.base.mkdir()
        (self.base / 'original.txt').write_text('keep')
        unmanaged = self.base.with_name('Backups_2026_11_01')
        unmanaged.mkdir()
        for day in range(1, 11):
            rotation.retain_verified(self.attempt(day))
        failed = self.attempt(11, verified=False)
        rotation.retain_verified(failed)
        self.assertTrue(self.base.with_name('Backups_2026_12_01').exists())
        failed['jobs'][0]['verification_exit_code'] = 0
        rotation.retain_verified(failed)
        self.assertTrue(self.base.with_name('Backups_2026_12_01').exists())
        latest = self.attempt(11)
        rotation.retain_verified(latest)
        self.assertFalse(self.base.with_name('Backups_2026_12_01').exists())
        self.assertEqual(latest['retention']['retained'], 10)
        rotation.retain_verified(latest)
        self.assertEqual(latest['retention']['deleted'], [])
        self.assertTrue(unmanaged.exists())
        self.assertTrue((self.base / 'original.txt').exists())

    def test_partial_category_retry_cannot_trigger_retention(self):
        attempt = self.attempt(1)
        attempt.update(expected_jobs=1, jobs=attempt['jobs'][:1])
        rotation.retain_verified(attempt)
        self.assertFalse((Path(attempt['target']) / rotation.MARKER).exists())

    def test_cleanup_failure_propagates(self):
        for day in range(1, 11):
            rotation.retain_verified(self.attempt(day))
        with patch.object(rotation.shutil, 'rmtree', side_effect=PermissionError('denied')):
            with self.assertRaises(PermissionError):
                rotation.retain_verified(self.attempt(11))
        self.assertTrue(self.base.with_name('Backups_2026_12_01').exists())

    def test_outside_destination_refused(self):
        attempt = self.attempt(1)
        attempt['target'] = str(self.base)
        with self.assertRaises(RuntimeError):
            rotation.retain_verified(attempt)

    def test_prepare_refuses_unmanaged_folder_and_reuses_owned_folder(self):
        attempt = self.attempt(1)
        with self.assertRaisesRegex(RuntimeError, 'unmanaged'):
            rotation.prepare(attempt)
        (Path(attempt['target']) / 'document.txt').unlink()
        rotation.prepare(attempt)
        (Path(attempt['target']) / 'document.txt').write_text('new content')
        rotation.prepare(attempt)
        self.assertTrue((Path(attempt['target']) / rotation.MARKER).exists())

    def test_concurrent_attempt_cannot_replace_active_state(self):
        import backup_state
        with patch.object(backup_state, 'STATE_FILE', Path(self.temp.name) / 'state.json'), \
             patch.object(rotation, 'enabled', return_value=True):
            first = backup_state.begin_attempt(str(self.base))
            try:
                with self.assertRaisesRegex(RuntimeError, 'already running'):
                    backup_state.begin_attempt(str(self.base))
                self.assertEqual(backup_state.load_state()['attempt_id'], first['attempt_id'])
            finally:
                backup_state.finish_attempt(first, 'Test finished')
