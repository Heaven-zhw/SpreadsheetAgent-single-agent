"""Screenshot outages must stop evaluation, rather than remove image evidence."""
import argparse
import importlib
import json
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import Mock, patch

import requests

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))
from core import utils
from core.solver import single_agent


class ScreenshotServiceTests(unittest.TestCase):
    def test_sheet_apostrophe_is_escaped_in_export_range_without_changing_sheet(self):
        session = Mock()
        session.post.return_value = Mock(status_code=200, ok=True)
        session.post.return_value.json.return_value = dict(image_base64='test')
        with tempfile.NamedTemporaryFile() as workbook, patch.object(utils.requests, 'Session') as factory:
            factory.return_value.__enter__.return_value = session
            utils.get_excel_image(workbook.name, "Sub CO's", 'A1:H10')
            self.assertEqual(session.post.call_args.kwargs['data'],
                             dict(page="Sub CO's", _range="'Sub CO''s'!A1:H10"))
            utils.get_excel_image(workbook.name, 'Greek Ω', "'Greek Ω'!D3")
            self.assertEqual(session.post.call_args.kwargs['data']['_range'], "'Greek Ω'!D3")

    def test_connection_failure_retries_full_upload_and_then_raises(self):
        session = Mock()
        uploads = []

        def unavailable(*args, **kwargs):
            uploads.append(kwargs['files']['file'].read())
            raise requests.ConnectionError('Connection refused')

        session.post.side_effect = unavailable
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / 'input.xlsx'
            path.write_bytes(b'full-workbook-upload')
            with patch.object(utils.requests, 'Session') as factory, patch.object(utils.time, 'sleep'):
                factory.return_value.__enter__.return_value = session
                with self.assertRaisesRegex(utils.ScreenshotServiceUnavailable, 'after 3 attempts'):
                    utils.get_excel_image(path, 'Sheet', 'D3')
        self.assertEqual(uploads, [b'full-workbook-upload'] * 3)
        self.assertFalse(session.trust_env)

    def test_bad_range_is_action_error_and_is_not_retried_as_outage(self):
        session = Mock()
        session.post.return_value = Mock(status_code=500, ok=False, text='Invalid Excel range')
        with tempfile.NamedTemporaryFile() as workbook, patch.object(utils.requests, 'Session') as factory:
            factory.return_value.__enter__.return_value = session
            result = utils.get_excel_image(workbook.name, 'Sheet', 'INVALID')
        self.assertEqual(result['error_kind'], 'render_error')
        self.assertEqual(session.post.call_count, 1)

    def test_missing_image_is_service_protocol_failure(self):
        session = Mock()
        session.post.return_value = Mock(status_code=200, ok=True)
        session.post.return_value.json.return_value = {}
        with tempfile.NamedTemporaryFile() as workbook, patch.object(utils.requests, 'Session') as factory:
            factory.return_value.__enter__.return_value = session
            with self.assertRaisesRegex(utils.ScreenshotServiceUnavailable, 'no image_base64'):
                utils.get_excel_image(workbook.name, 'Sheet', 'A1')

    def test_agent_does_not_continue_to_answer_after_screenshot_outage(self):
        call = dict(id='image', type='function', function=dict(name='convert_excel_to_image',
                    arguments=json.dumps(dict(question='Inspect red cells', path='/mnt/data/input/a.xlsx',
                                              sheet_name='Sheet', range='D3'))))
        response = dict(finish_reason='tool_calls', message=dict(role='assistant', content=None, tool_calls=[call]))
        tool = Mock(side_effect=utils.ScreenshotServiceUnavailable('Tunnel disconnected'))
        with tempfile.TemporaryDirectory() as folder, patch.object(utils, 'model_resp', return_value=response) as model, \
                patch.dict(single_agent.FUNCTIONS, convert_excel_to_image=tool):
            path = Path(folder) / 'trace.json'
            events = []
            with self.assertRaises(utils.ScreenshotServiceUnavailable):
                single_agent.SingleAgent().run('task', {}, [], events, path)
            self.assertEqual(model.call_count, 1)
            self.assertEqual(json.loads(path.read_text())['status'], 'blocked_external_service')
            self.assertEqual(events[-1]['name'], 'convert_excel_to_image')

    def test_preflight_checks_real_render_before_model_requests(self):
        with patch.object(utils, 'convert_excel_to_image',
                          side_effect=utils.ScreenshotServiceUnavailable('No screenshot service')), \
                patch.object(single_agent.requests, 'get') as model_list:
            with self.assertRaises(utils.ScreenshotServiceUnavailable):
                single_agent.preflight(argparse.Namespace(excel2image_url='127.0.0.1:8007'))
        model_list.assert_not_called()

    def test_both_batches_record_outage_without_checkpoint_or_progress_files(self):
        for name in ('spreadsheet', 'realhit'):
            module = importlib.import_module(name)
            blocked = dict(id=1, error='Screenshot tunnel disconnected', status='blocked_external_service',
                           solution=None, eval={})
            solver = Mock(return_value=blocked)
            solver_class = 'SpreadSheetSolver' if name == 'spreadsheet' else 'RealHiTSolver'
            with self.subTest(dataset=name), tempfile.TemporaryDirectory() as folder, \
                    patch.object(module, 'repo_dir', folder), \
                    patch.object(module, 'args', argparse.Namespace(suffix='outage-test'), create=True), \
                    patch.object(module, 'get_dataset', return_value=[dict(id=1)]), \
                    patch.object(module, solver_class, return_value=solver):
                with self.assertRaises(SystemExit) as stopped:
                    module.solution()
                self.assertEqual(stopped.exception.code, 2)
                out = Path(folder) / 'outs/outage-test'
                self.assertEqual(json.loads((out / 'config.json').read_text())['status'],
                                 'blocked_external_service')
                self.assertEqual(json.loads((out / f'{name}.jsonl').read_text())['status'],
                                 'blocked_external_service')
                expected = {'config.json', f'{name}.jsonl', f'{name}_eval.json', f'{name}_score.json'}
                if name == 'spreadsheet':
                    expected.remove('spreadsheet_eval.json')
                    expected.remove('spreadsheet_score.json')
                    expected.update({'spreadsheet_eval_augment.json', 'spreadsheet_accuracy_augment.json', 'spreadsheet'})
                self.assertEqual({p.name for p in out.iterdir()}, expected)


if __name__ == '__main__':
    unittest.main()
