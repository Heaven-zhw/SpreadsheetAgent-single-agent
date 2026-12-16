"""Atomic writes and legacy extractor cache validation (no experiment resuming)."""
import json
from pathlib import Path
import sys
import tempfile
import unittest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'src'))


class StorageUtilityTests(unittest.TestCase):
    def test_atomic_write_preserves_previous_file_on_failure(self):
        from core.utils import save_json_atomic
        with tempfile.TemporaryDirectory() as temporary:
            path = Path(temporary) / 'checkpoint.json'
            save_json_atomic({'id': 1}, path)
            with self.assertRaises(TypeError):
                save_json_atomic({'invalid': object()}, path)
            self.assertEqual(json.loads(path.read_text()), {'id': 1})
            self.assertEqual(list(Path(temporary).glob('*.tmp')), [])

    def test_structure_cache_validation(self):
        from openpyxl import Workbook
        from unittest.mock import patch
        from core.extractor.base import StructureExtractor

        class Extractor(StructureExtractor):
            calls = 0

            def get_structure_sheet(self, *args):
                self.calls += 1
                text = 'table_range: A1:A1'
                return [{'role': 'assistant', 'content': text}], text, None, {}

        with tempfile.TemporaryDirectory() as temporary, patch('core.extractor.base.ClientJupyterKernel'):
            directory = Path(temporary)
            book = Workbook()
            book.active['A1'] = 'header'
            book.save(directory / 'input.xlsx')
            data = dict(input_file='input.xlsx', real_dir=temporary, mount_dir={temporary: '/mnt/data'})
            extractor = Extractor(suffix='resume')
            extractor(data)
            extractor(data)
            self.assertEqual(extractor.calls, 1)
            cache = directory / 'input_Sheet_resume.json'
            cache.write_text('{')
            extractor(data)
            self.assertEqual(extractor.calls, 2)
            cache.write_text(json.dumps(dict(error=None, structure='AttributeError',
                                            messages=[{'role': 'tool', 'content': 'AttributeError'}])))
            extractor(data)
            self.assertEqual(extractor.calls, 3)
            valid = json.loads(cache.read_text())
            valid['error'] = 'request failed'
            cache.write_text(json.dumps(valid))
            extractor(data)
            self.assertEqual(extractor.calls, 4)


if __name__ == '__main__':
    unittest.main()
