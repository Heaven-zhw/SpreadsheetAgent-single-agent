"""Regression tests for durable result logging."""
import json
import sys
import tempfile
import unittest
from datetime import datetime
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))
from core.run_store import append_result, save_results


class RunStoreTests(unittest.TestCase):
    def test_append_result_serializes_datetime_fields(self):
        with tempfile.TemporaryDirectory() as folder:
            result = dict(id=1, status='completed', created=datetime(2026, 12, 28, 18, 0),
                          messages=[], events=[])
            append_result(result, folder, 'realhit', save_images=False)
            saved = json.loads((Path(folder) / 'realhit.jsonl').read_text())
            self.assertEqual(saved['created'], '2026-12-28 18:00:00')

    def test_save_results_serializes_datetime_fields(self):
        with tempfile.TemporaryDirectory() as folder:
            result = dict(id=2, status='completed', created=datetime(2026, 12, 28, 19, 0),
                          messages=[], events=[])
            save_results([result], folder, 'realhit', save_images=False)
            saved = json.loads((Path(folder) / 'realhit.jsonl').read_text())
            self.assertEqual(saved['created'], '2026-12-28 19:00:00')


if __name__ == '__main__':
    unittest.main()
