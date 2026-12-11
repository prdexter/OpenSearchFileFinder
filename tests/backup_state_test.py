import json
import os
from pathlib import Path
import sys
import tempfile
import time
import unittest
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import backup_state


class BackupStateTests(unittest.TestCase):
    def setUp(self):
        self.directory = tempfile.TemporaryDirectory()
        self.addCleanup(self.directory.cleanup)
        replacement = patch.object(backup_state, 'STATE_FILE', Path(self.directory.name) / 'state.json')
        replacement.start()
        self.addCleanup(replacement.stop)

    def test_most_recent_failure_never_reuses_success_status(self):
        state = backup_state.begin_attempt(r'\\NAS\Data\Backups', expected_jobs=1)
        state['jobs'] = [{'copy_exit_code': 1, 'verification_exit_code': 0}]
        self.assertTrue(backup_state.finish_attempt(state))
        previous = backup_state.load_state()['last_success']
        newer = backup_state.begin_attempt(r'\\NAS\Data\Backups')
        self.assertEqual(backup_state.load_state()['status'], 'running')
        self.assertFalse(backup_state.finish_attempt(newer, 'Access denied'))
        saved = backup_state.load_state()
        self.assertEqual(saved['status'], 'failed')
        self.assertEqual(saved['last_success'], previous)

    def test_unverified_or_mismatched_backup_cannot_succeed(self):
        for verification in (None, 1, 4, 8, 16, -1):
            with self.subTest(code=verification):
                state = backup_state.begin_attempt(r'\\NAS\Data\Backups', expected_jobs=1)
                state['jobs'] = [{'copy_exit_code': 0, 'verification_exit_code': verification}]
                self.assertFalse(backup_state.finish_attempt(state))

    def test_destination_availability_changes_are_reflected(self):
        present = self.directory.name
        missing = os.path.join(present, 'missing-folder')
        for target, expected in ((present, True), (missing, False)):
            first = backup_state.destination_access(target)
            deadline = time.monotonic() + 3
            while time.monotonic() < deadline:
                response = backup_state.destination_access(target)
                if not response['checking']:
                    break
                time.sleep(.01)
            self.assertEqual(response['accessible'], expected)
            self.assertIsNotNone(response['checked_at'])

    def test_changed_destination_is_not_presented_as_verified(self):
        state = backup_state.begin_attempt(r'\\NAS\Old\Backups', expected_jobs=1)
        state['jobs'] = [{'copy_exit_code': 0, 'verification_exit_code': 0}]
        backup_state.finish_attempt(state)
        with patch.object(backup_state, 'configured_target', return_value=r'\\NAS\Data\Backups'), \
             patch.object(backup_state, 'destination_access', return_value={'accessible': True}):
            self.assertFalse(backup_state.ui_status()['target_matches_latest_attempt'])


if __name__ == '__main__':
    unittest.main()
