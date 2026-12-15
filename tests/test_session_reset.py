import unittest
from session_reset import UPLOAD_KEY, reset_processing_state, sync_source


class SessionResetTests(unittest.TestCase):
    def setUp(self):
        self.upload = object()
        self.identity = ('Source.xlsx', 'hash')
        self.state = {
            UPLOAD_KEY: self.upload,
            'split_file': self.identity,
            'split_result': ('signature', [b'excel'], b'zip'),
            'processing_mode': 'Group with fixed sheets',
            'output_prefix': True,
            'fixed-hash': [0],
            'group-target-hash-1': False,
            'excel-name-hash-1': 'Custom',
            'download-hash-0': True,
        }

    def test_remove_upload(self):
        self.state[UPLOAD_KEY] = None
        sync_source(self.state, None)
        self.assertEqual(self.state, {UPLOAD_KEY: None})

    def test_replace_upload(self):
        new_identity = ('Other.xlsx', 'newhash')
        sync_source(self.state, new_identity)
        self.assertEqual(self.state, {UPLOAD_KEY: self.upload, 'split_file': new_identity})

    def test_same_file_rerun_preserves_state(self):
        before = self.state.copy()
        sync_source(self.state, self.identity)
        self.assertEqual(self.state, before)

    def test_reupload_same_file_after_reset(self):
        reset_processing_state(self.state)
        sync_source(self.state, self.identity)
        self.assertEqual(self.state, {UPLOAD_KEY: self.upload, 'split_file': self.identity})

    def test_same_content_different_filename(self):
        new_identity = ('Renamed.xlsx', 'hash')
        sync_source(self.state, new_identity)
        self.assertEqual(self.state, {UPLOAD_KEY: self.upload, 'split_file': new_identity})


if __name__ == '__main__':
    unittest.main()
