"""Disk image deduplication must leave actual model inputs/pixels unchanged."""
import base64
import io
import json
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch

from PIL import Image, ImageChops

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))
from core import utils


class TraceImageTests(unittest.TestCase):
    def test_images_saved_once_losslessly_and_model_messages_unchanged(self):
        original = Image.new('RGB', (512, 512), 'white')
        original.putpixel((3, 4), (10, 20, 30))
        stream = io.BytesIO()
        original.save(stream, format='PNG', compress_level=0)
        url = 'data:image/png;base64,' + base64.b64encode(stream.getvalue()).decode()
        message = dict(role='user', content=[dict(type='image_url', image_url=dict(url=url))])
        data = dict(messages=[message, message], score=0)
        with tempfile.TemporaryDirectory() as folder, patch.dict('os.environ',
                SPREADSHEET_TRACE_IMAGE_STORE=str(Path(folder) / 'images')):
            root = Path(folder)
            utils.save_json_atomic(data, root / 'trace.json')
            utils.save_jsonl([data], str(root / 'results.jsonl'))
            saved = json.loads((root / 'trace.json').read_text())
            target = Path(saved['messages'][0]['content'][0]['image_url']['url'])
            self.assertEqual(len(list((root / 'images').glob('*.png'))), 1)
            self.assertEqual(saved['messages'][0], saved['messages'][1])
            self.assertEqual(saved, json.loads((root / 'results.jsonl').read_text()))
            self.assertEqual(data['messages'][0]['content'][0]['image_url']['url'], url)
            with Image.open(target) as stored:
                self.assertIsNone(ImageChops.difference(stored, original).getbbox())
            self.assertLess(target.stat().st_size, len(stream.getvalue()) // 10)
            self.assertEqual(saved['score'], 0)


if __name__ == '__main__':
    unittest.main()
