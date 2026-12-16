"""Compact logs preserve task semantics, final programs and live model messages."""
import base64
import copy
import importlib
import io
import json
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import Mock, patch
from argparse import Namespace

from PIL import Image

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))
from core.run_store import compact_record, user_prompt


class RunStoreTests(unittest.TestCase):
    def test_preview_preserves_question_and_requirements_after_the_table(self):
        for tail in ('Instruction type: Cell\nOutput workbook: FINAL.xlsx',
                     'Use tools to obtain evidence.\n[Final Answer]: Number'):
            prompt = ('Original question: KEEP THE QUESTION\n'
                      'Workbook overview (partial raw cells):\n' + 'x' * 12000 + '\n\n' + tail)
            saved = user_prompt(prompt, first=True)
            self.assertIn('KEEP THE QUESTION', saved)
            self.assertTrue(saved.endswith(tail))
            self.assertLess(len(saved), 2400)
            self.assertIn('日志预览', saved)

    def test_logs_deduplicate_runs_and_events_without_mutating_live_inputs(self):
        program = 'print(1)\n' * 1600
        arguments = json.dumps({'question': 'inspect', 'code': program})
        content = json.dumps({'observation': 'v' * 20000, 'status': 'ok'})
        messages = [dict(role='system', content='POLICY'), dict(role='user', content='TASK'),
                    dict(role='assistant', content=None, tool_calls=[dict(id='call1', type='function',
                         function=dict(name='execute_python', arguments=arguments))]),
                    dict(role='tool', tool_call_id='call1', content=content)]
        events = [dict(tool_call_id='call1', arguments=arguments, result=content,
                       raw_output='r' * 100000, status='ok')]
        source = dict(id=1, solution=program, error='KEEP ERROR', messages=messages, events=events,
                      runs=[dict(variant='original', messages=messages, events=events)])
        before = copy.deepcopy(source)
        with tempfile.TemporaryDirectory() as folder:
            saved = compact_record(source, folder)
        self.assertEqual(source, before)
        self.assertEqual(saved['solution'], program)
        self.assertEqual(saved['error'], 'KEEP ERROR')
        self.assertNotIn('messages', saved)
        self.assertNotIn('events', saved)
        run = saved['runs'][0]
        self.assertEqual(run['messages'][0]['content_ref'], 'config.json#system_prompt')
        self.assertIsInstance(json.loads(run['messages'][2]['tool_calls'][0]['function']['arguments']), dict)
        self.assertIsInstance(json.loads(run['messages'][3]['content']), dict)
        self.assertNotIn('raw_output', run['events'][0])
        self.assertEqual(run['events'][0]['result_ref'], 'call1')

    def test_image_option_writes_relative_deduplicated_images_or_no_image_files(self):
        pixels = Image.new('RGB', (32, 32), 'red')
        stream = io.BytesIO()
        pixels.save(stream, format='PNG')
        block = dict(type='image_url', image_url=dict(url='data:image/png;base64,'
                     + base64.b64encode(stream.getvalue()).decode()))
        source = dict(messages=[dict(role='user', content=[block, block])])
        with tempfile.TemporaryDirectory() as enabled, tempfile.TemporaryDirectory() as disabled:
            saved = compact_record(source, enabled, True)
            image_path = saved['messages'][0]['content'][0]['image_url']['url']
            self.assertEqual(len(list(Path(enabled).rglob('*.png'))), 1)
            with Image.open(Path(enabled) / image_path) as image:
                self.assertEqual(image.convert('RGB').tobytes(), pixels.tobytes())
            omitted = compact_record(source, disabled, False)
            self.assertFalse(list(Path(disabled).iterdir()))
            self.assertFalse(omitted['messages'][0]['content'][0]['image_url']['saved'])
            self.assertTrue(source['messages'][0]['content'][0]['image_url']['url'].startswith('data:'))

    def test_entrypoints_only_save_final_artifacts_and_never_resume(self):
        for name, kind in (('spreadsheet', {'instruction_type': 'Cell-Level Manipulation'}),
                           ('realhit', {'QuestionType': 'Fact Checking'})):
            module = importlib.import_module(name)
            with self.subTest(dataset=name), tempfile.TemporaryDirectory() as folder:
                tasks = [dict(id=1, instruction='Task', Question='Task', **kind)]
                answer = dict(tasks[0], solution='ANSWER', error=None, status='completed',
                              total_soft_restriction=0, total_hard_restriction=0,
                              eval={'F1': 0, 'EM': 0}, messages=[], events=[])
                solver = Mock(return_value=answer)
                cls = 'SpreadSheetSolver' if name == 'spreadsheet' else 'RealHiTSolver'
                with patch.object(module, 'repo_dir', folder), \
                        patch.object(module, 'args', Namespace(suffix='run', workers=1), create=True), \
                        patch.object(module, 'get_dataset', return_value=tasks), \
                        patch.object(module, cls, return_value=solver):
                    module.solution()
                    with self.assertRaises(FileExistsError):
                        module.solution()
                out = Path(folder) / 'outs/run'
                expected = {'config.json', f'{name}.jsonl', f'{name}_eval.json', f'{name}_score.json'}
                if name == 'spreadsheet':
                    expected.remove('spreadsheet_eval.json')
                    expected.remove('spreadsheet_score.json')
                    expected.update({'spreadsheet_eval_augment.json', 'spreadsheet_accuracy_augment.json', 'spreadsheet'})
                self.assertEqual({p.name for p in out.iterdir()}, expected)
                config = json.loads((out / 'config.json').read_text())
                self.assertNotIn('progress', config)
                self.assertNotIn('api_key', json.dumps(config).lower())
                self.assertEqual(config['status'], 'finished')
                self.assertEqual(solver.call_count, 1)


if __name__ == '__main__':
    unittest.main()
