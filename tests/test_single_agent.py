"""Conversation protocol, failure boundaries and input isolation (no fake model scores)."""
import json
import base64
import io
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import Mock, patch

from openpyxl import Workbook
from PIL import Image, ImageChops

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))
from core.solver import single_agent as module
from core import utils


def call(name, arguments, identity):
    return dict(id=identity, type='function', function=dict(name=name, arguments=json.dumps(arguments)))


def response(reason, content=None, calls=None):
    return dict(finish_reason=reason, message=dict(role='assistant', content=content, tool_calls=calls or []))


class SingleAgentTests(unittest.TestCase):
    def test_error_feedback_keeps_user_frame_and_exception_not_only_library_stack(self):
        output = ('Traceback (most recent call last):\n\nCell In[1], line 12\n'
                  '---> ws.delete_rows(bad_tuple)\n\n' + 'internal library frame\n\n' * 100
                  + "TypeError: tuple is not an integer\n")
        compact = utils.concise_python_output(output, 600)
        self.assertIn('ws.delete_rows(bad_tuple)', compact)
        self.assertIn('TypeError: tuple is not an integer', compact)
        self.assertIn('omitted', compact)
        self.assertNotIn('\n\n', compact)

    def test_image_transport_fallback_preserves_original_trace_and_dimensions(self):
        image = Image.new('RGB', (544, 512), (20, 30, 40))
        stream = io.BytesIO(); image.save(stream, format='PNG')
        original = [dict(role='user', content=[dict(type='text', text='Actual image'),
                    dict(type='image_url', image_url=dict(url='data:image/png;base64,'
                         + base64.b64encode(stream.getvalue()).decode()))])]
        converted = utils.jpeg_image_messages(original)
        url = converted[0]['content'][1]['image_url']['url']
        self.assertTrue(url.startswith('data:image/jpeg;base64,'))
        self.assertEqual(Image.open(io.BytesIO(base64.b64decode(url.split(',')[1]))).size, image.size)
        self.assertTrue(original[0]['content'][1]['image_url']['url'].startswith('data:image/png;'))
        self.assertEqual(converted[0]['content'][0], original[0]['content'][0])
        self.assertIsNone(utils.jpeg_image_messages([dict(role='user', content='text only')]))

    def test_emergency_context_keeps_task_and_complete_recent_calls_with_notice(self):
        messages = [dict(role='system', content='Agent'), dict(role='user', content='ORIGINAL TASK')]
        for n in range(4):
            messages.extend([dict(role='assistant', content=None, tool_calls=[call('execute_python',
                dict(question='Read', code=f'print({n})'), str(n))]),
                dict(role='tool', tool_call_id=str(n), content=f'EVIDENCE {n}')])
        bounded = utils.recent_tool_history(messages)
        self.assertEqual(bounded[:2], messages[:2])
        self.assertIn('archived', bounded[2]['content'])
        self.assertEqual(bounded[3:], messages[-4:])
        self.assertEqual(len(messages), 10)

    def test_wide_screenshot_padding_uses_vision_grid_without_scaling(self):
        image = Image.new('RGB', (530, 85), (20, 30, 40))
        stream = io.BytesIO(); image.save(stream, format='PNG')
        args = dict(question='Inspect', path='/mnt/data/a.xlsx', sheet_name='Sheet', range='A1:G3')
        with tempfile.TemporaryDirectory() as folder, patch.object(utils, 'get_excel_image',
                return_value=dict(image_base64=base64.b64encode(stream.getvalue()).decode())):
            result = utils.convert_excel_to_image(args, mount_dir={folder: '/mnt/data'})
        encoded = result['image_message']['content'][1]['image_url']['url'].split(',', 1)[1]
        normalized = Image.open(io.BytesIO(base64.b64decode(encoded)))
        self.assertEqual(normalized.size, (544, 512))
        self.assertIsNone(ImageChops.difference(image, normalized.crop((0, 0, 530, 85))).getbbox())

    def test_context_folding_retains_task_exact_evidence_and_recent_protocol(self):
        old = call('execute_python', dict(question='Read', code='print(4)'), 'old')
        recent = call('read_excel_region', dict(path='/mnt/data/input/a.xlsx',
                     question='Read header', sheet_name='Sheet', range='A1'), 'recent')
        messages = [dict(role='system', content='Agent'), dict(role='user', content='UNCHANGED QUESTION'),
                    dict(role='assistant', content=None, tool_calls=[old]),
                    dict(role='tool', tool_call_id='old', content='EXACT EVIDENCE 4'),
                    dict(role='assistant', content=None, tool_calls=[recent]),
                    dict(role='tool', tool_call_id='recent', content='Header')]
        folded = utils.compact_tool_history(messages, keep_turns=1)
        self.assertEqual(folded[:2], messages[:2])
        self.assertIn('EXACT EVIDENCE 4', folded[2]['content'])
        self.assertNotIn('print(4)', folded[2]['content'])
        self.assertEqual(folded[-2:], messages[-2:])
        self.assertEqual(messages[2]['tool_calls'][0]['function']['arguments'], old['function']['arguments'])

    def test_failed_code_is_explained_and_identical_retry_is_not_executed(self):
        py = call('execute_python', dict(question='Calculate', code='print(missing)'), 'py1')
        repeated = call('execute_python', dict(question='Try again', code='print(missing)'), 'py2')
        repaired = call('execute_python', dict(question='Repair', code='missing=4; print(missing)'), 'py3')
        answers = [response('tool_calls', calls=[py]), response('tool_calls', calls=[repeated]),
                   response('tool_calls', calls=[repaired]), response('stop', '[Final Answer]: 4')]
        execute = Mock(side_effect=[dict(role='tool', content='NameError: missing', raw_output='NameError: missing'),
                                    dict(role='tool', content='4', raw_output='4')])
        with tempfile.TemporaryDirectory() as folder, patch.object(utils, 'model_resp', side_effect=answers), \
                patch.dict(module.FUNCTIONS, {'execute_python': execute}):
            messages, events = [], []
            self.assertEqual(module.SingleAgent().run('task', {}, messages, events,
                             Path(folder) / 'trace.json'), '[Final Answer]: 4')
            self.assertEqual(execute.call_count, 2)
            self.assertIn('already failed', next(m['content'] for m in messages if m.get('tool_call_id') == 'py2'))
            self.assertTrue(any('last Python call FAILED' in str(m.get('content'))
                                for m in messages if m['role'] == 'user'))

    def test_incomplete_actions_are_archived_but_not_sent_to_model(self):
        tokenizer = Mock(); tokenizer.json.return_value = dict(count=200, max_model_len=8192)
        generated = Mock(); generated.json.return_value = dict(choices=[response('stop', 'No')])
        messages = [dict(role='user', content='Original task'),
                    dict(role='assistant', content='unfinished code', _request_excluded=True),
                    dict(role='user', content='Recover with a complete action')]
        with patch.object(utils.requests, 'post', side_effect=[tokenizer, generated]) as post:
            utils.model_resp('http://example/v1', messages)
            sent = post.call_args.kwargs['json']['messages']
            self.assertEqual(sent, [messages[0], messages[2]])
            self.assertEqual(messages[1]['content'], 'unfinished code')

    def test_incomplete_generation_can_recover_without_executing_partial_code(self):
        read = call('read_excel_region', dict(question='Read evidence', path='/mnt/data/input/a.xlsx',
                                             sheet_name='Sheet', range='B2'), 'read')
        answers = [response('stop', calls=[read]), response('length', 'partial program'),
                   response('tool_calls', calls=[call('submit_result', dict(answer='[Final Answer]: 4'), 'done')])]
        with tempfile.TemporaryDirectory() as folder, \
                patch.object(utils, 'model_resp', side_effect=answers), \
                patch.dict(module.FUNCTIONS, {'read_excel_region': lambda *a, **k: dict(role='tool', content='B2=4')}):
            messages, events = [], []
            answer = module.SingleAgent().run('task', {}, messages, events, Path(folder) / 'trace.json')
            self.assertEqual(answer, '[Final Answer]: 4')
            self.assertTrue(any('No action from that incomplete response' in (m.get('content') or '')
                                for m in messages if m['role'] == 'user'))
            self.assertEqual([e['name'] for e in events if 'name' in e], ['read_excel_region', 'submit_result'])

    def test_failed_submission_execution_returns_error_to_same_agent(self):
        read = call('read_excel_region', dict(question='Read cells', path='/mnt/data/input/a.xlsx',
                                             sheet_name='Sheet', range='A1:B3'), 'read')
        bad = call('submit_result', dict(answer='bad program'), 'bad')
        good = call('submit_result', dict(answer='fixed full program'), 'good')
        answers = [response('stop', calls=[read]), response('tool_calls', calls=[bad]),
                   response('tool_calls', calls=[good])]
        with tempfile.TemporaryDirectory() as folder, \
                patch.object(utils, 'model_resp', side_effect=answers), \
                patch.dict(module.FUNCTIONS, {'read_excel_region': lambda *a, **k: dict(role='tool', content='A1=4')}):
            submit = Mock(side_effect=[RuntimeError('AttributeError: incorrect operation'), dict(workbook='out.xlsx')])
            messages, events = [], []
            answer = module.SingleAgent().run('task', {}, messages, events, Path(folder) / 'trace.json', submit=submit)
            self.assertEqual(answer, 'fixed full program')
            self.assertEqual(submit.call_count, 2)
            self.assertIn('AttributeError', next(m['content'] for m in messages if m.get('tool_call_id') == 'bad'))
            self.assertEqual(events[-1]['submission_execution']['workbook'], 'out.xlsx')

    def test_complete_qwen_calls_in_reasoning_are_actions_not_final_prose(self):
        markup = ('I need actual cells.\n<tool_call>\n<function=execute_python>\n'
                  '<parameter=question>\nCalculate from cells\n</parameter>\n'
                  '<parameter=code>\nfor n in [1, 2]:\n    print(n)\n</parameter>\n'
                  '</function>\n</tool_call>')
        original = dict(role='assistant', content=None, reasoning=markup, tool_calls=[])
        normalized, recovery = utils.recover_qwen_tool_calls(original, module.TOOLS)
        self.assertEqual(recovery['source_field'], 'reasoning')
        arguments = json.loads(normalized['tool_calls'][0]['function']['arguments'])
        self.assertEqual(arguments['code'], 'for n in [1, 2]:\n    print(n)')
        self.assertEqual(original['tool_calls'], [])
        partial, recovery = utils.recover_qwen_tool_calls(dict(original, reasoning=markup[:-20]), module.TOOLS)
        self.assertIsNone(recovery)
        self.assertEqual(partial['tool_calls'], [])
        prose, recovery = utils.recover_qwen_tool_calls(
            dict(role='assistant', content=None, reasoning='I think the answer is 4'), module.TOOLS)
        self.assertIsNone(recovery)
        self.assertNotIn('tool_calls', prose)

    def test_screenshot_reencoding_preserves_pixels_and_returns_image_to_same_agent(self):
        image = Image.new('RGB', (56, 28), 'white')
        image.putpixel((5, 4), (10, 20, 30))
        stream = io.BytesIO();image.save(stream, format='PNG')
        args = dict(question='Inspect the group', path='/mnt/data/input/a.xlsx',
                    sheet_name='Sheet', range='A1:C3')
        with tempfile.TemporaryDirectory() as folder, patch.object(utils, 'get_excel_image',
                return_value=dict(image_base64=base64.b64encode(stream.getvalue()).decode())):
            result = utils.convert_excel_to_image(args, mount_dir={folder: '/mnt/data/input'})
        encoded = result['image_message']['content'][1]['image_url']['url'].split(',', 1)[1]
        normalized = Image.open(io.BytesIO(base64.b64decode(encoded)))
        self.assertEqual(normalized.size, (512, 512))
        self.assertIsNone(ImageChops.difference(image, normalized.crop((0, 0, *image.size))).getbbox())
        self.assertEqual(normalized.getpixel((511, 511)), (255, 255, 255))
        self.assertEqual(json.loads(result['content'])['original_pixels'], [56, 28])
        self.assertEqual(result['image_message']['role'], 'user')

    def test_region_reader_returns_original_coordinates_types_and_merges(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            book = Workbook();sheet = book.active
            sheet['A1'] = 'Group';sheet.merge_cells('A1:B1')
            sheet['A2'] = '001';sheet['B2'] = 4;sheet['C2'] = '=B2*2'
            book.save(root / 'input.xlsx')
            mounts = {folder: '/mnt/data/input'}
            args = dict(question='Read the selected evidence', path='/mnt/data/input/input.xlsx',
                        sheet_name='Sheet', range='A1:C2')
            result = json.loads(utils.read_excel_region(args, mount_dir=mounts)['content'])
            self.assertEqual(result['columns'], ['Excel row', 'A', 'B', 'C'])
            self.assertEqual(result['rows'], [[1, 'Group', None, None], [2, '001', 4, '=B2*2']])
            self.assertEqual(result['merged_ranges'], ['A1:B1'])
            expanded = json.loads(utils.read_excel_region(dict(args, range='A1:C200'), mount_dir=mounts)['content'])
            self.assertEqual(expanded['rows'], result['rows'])
            sheet['Z100'] = 'A real far-away cell';book.save(root / 'input.xlsx')
            with self.assertRaisesRegex(ValueError, '400 cells'):
                utils.read_excel_region(dict(args, range='A1:Z100'), mount_dir=mounts)

    def test_constrained_final_action_finishes_only_after_successful_observation(self):
        read = call('read_excel_region', dict(question='Read evidence', path='/mnt/data/input/a.xlsx',
                                             sheet_name='Sheet', range='B2'), 'read')
        submit = call('submit_result', dict(answer='[Final Answer]: 4'), 'submit')
        # Named-tool vLLM responses legitimately report stop with tool_calls.
        answers = [response('stop', calls=[read]), response('tool_calls', calls=[submit])]
        with tempfile.TemporaryDirectory() as folder, \
                patch.object(utils, 'model_resp', side_effect=answers), \
                patch.dict(module.FUNCTIONS, {'read_excel_region': lambda *a, **k: dict(role='tool', content='B2=4')}):
            messages, events = [], []
            answer = module.SingleAgent().run('Original task', {}, messages, events, Path(folder) / 'trace.json')
            self.assertEqual(answer, '[Final Answer]: 4')
            self.assertEqual(messages[-1]['tool_call_id'], 'submit')
            self.assertEqual(events[-1]['status'], 'submitted')
        with tempfile.TemporaryDirectory() as folder, \
                patch.object(utils, 'model_resp', return_value=response('tool_calls', calls=[submit])):
            with self.assertRaisesRegex(RuntimeError, 'turn limit'):
                module.SingleAgent(max_turns=1).run('task', {}, [], [], Path(folder) / 'trace.json')

    def test_context_budget_respects_server_limit_without_dropping_history(self):
        tokenizer = Mock();tokenizer.json.return_value = dict(count=6000, max_model_len=8192)
        generated = Mock();generated.json.return_value = dict(choices=[response('stop', 'No')])
        messages = [dict(role='user', content='Original task and all observations')]
        with patch.object(utils.requests, 'post', side_effect=[tokenizer, generated]) as post, \
                patch.dict('os.environ', API_KEY='none', SPREADSHEET_API_KEY='none'):
            result = utils.model_resp('http://example/v1/', messages, model_params=dict(max_tokens=4096))
            request = post.call_args.kwargs
            self.assertEqual(request['json']['max_tokens'], 2160)
            self.assertEqual(request['json']['messages'], messages)
            self.assertEqual(request['headers'], {})
            self.assertEqual(result['request_budget']['requested_output_tokens'], 4096)
            self.assertEqual(result['request_budget']['effective_output_tokens'], 2160)
        tokenizer.json.return_value = dict(count=8200, max_model_len=8192)
        with patch.object(utils.requests, 'post', return_value=tokenizer) as post:
            with self.assertRaisesRegex(RuntimeError, 'Context exhausted'):
                utils.model_resp('http://example/v1', messages)
            self.assertEqual(post.call_count, 1)

    def test_reasoning_is_archived_but_not_replayed_as_tool_context(self):
        tokenizer = Mock();tokenizer.json.return_value = dict(count=200, max_model_len=8192)
        generated = Mock();generated.json.return_value = dict(choices=[response('stop', 'No')])
        messages = [dict(role='user', content='Original task'),
                    dict(role='assistant', content=None, reasoning='Internal draft '*1000,
                         tool_calls=[call('execute_python', dict(code='print(4)', question='Calculate'), 'py')]),
                    dict(role='tool', tool_call_id='py', content='4')]
        with patch.object(utils.requests, 'post', side_effect=[tokenizer, generated]) as post:
            utils.model_resp('http://example/v1', messages)
            sent = post.call_args.kwargs['json']['messages']
            self.assertNotIn('reasoning', sent[1])
            self.assertIn('reasoning', messages[1])
            self.assertEqual(sent[0], messages[0])
            self.assertEqual(sent[1]['tool_calls'], messages[1]['tool_calls'])
            self.assertEqual(sent[2], messages[2])

    def test_batched_tools_acknowledged_before_image_and_same_context_kept(self):
        calls = [call('convert_excel_to_image', dict(question='Locate group', path='/mnt/data/input/a.xlsx',
                                                     sheet_name='Sheet', range='A1:C4'), 'img'),
                 call('execute_python', dict(question='Count matching records', code='print(2)'), 'py')]
        image = dict(role='user', content=[dict(type='text', text='actual image observation')])
        answers = [response('tool_calls', calls=calls), response('stop', '[Final Answer]: 2')]
        contexts = []

        def model(url, messages, **kwargs):
            contexts.append(json.loads(json.dumps(messages)))
            return answers.pop(0)

        with tempfile.TemporaryDirectory() as folder, patch.object(utils, 'model_resp', side_effect=model), \
                patch.dict(module.FUNCTIONS, {
                    'convert_excel_to_image': lambda *a, **k: dict(role='tool', content='image follows', image_message=image),
                    'execute_python': lambda *a, **k: dict(role='tool', content='2')}):
            messages, events = [], []
            answer = module.SingleAgent(agent_policy='autonomous').run('Original question', {}, messages, events, Path(folder) / 'trace.json')
            self.assertEqual(answer, '[Final Answer]: 2')
            self.assertEqual([m['role'] for m in contexts[1]],
                             ['system', 'user', 'assistant', 'tool', 'tool', 'user'])
            self.assertEqual([m['tool_call_id'] for m in contexts[1] if m['role'] == 'tool'], ['img', 'py'])
            self.assertEqual(contexts[1][1]['content'], 'Original question')
            self.assertFalse(any('tool_call_id' in m for m in contexts[1] if m['role'] == 'user'))

    def test_truncation_and_tool_loop_exhaustion_never_submit_tool_output(self):
        for answers, pattern in [([response('length', 'partial')], 'finish_reason=length'),
                                 ([response('tool_calls', calls=[call('execute_python', dict(
                                     question='Read cell', code='print(2)'), 'py')])], 'turn limit')]:
            with self.subTest(pattern=pattern), tempfile.TemporaryDirectory() as folder, \
                    patch.object(utils, 'model_resp', side_effect=answers), \
                    patch.dict(module.FUNCTIONS, {'execute_python': lambda *a, **k: dict(role='tool', content='2')}):
                trace = Path(folder) / 'trace.json'
                with self.assertRaisesRegex(RuntimeError, pattern):
                    module.SingleAgent(max_turns=1).run('task', {}, [], [], trace)
                self.assertEqual(json.loads(trace.read_text())['status'], 'failed')

    def test_input_staging_preserves_workbook_and_excludes_reference_siblings(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            book = Workbook();book.active['A1'] = '001';book.save(root / 'input.xlsx')
            (root / 'answer.xlsx').write_text('secret')
            (root / 'structure.json').write_text('old model answer')
            staged = module.stage_workbook(root / 'input.xlsx', root / 'staged')
            self.assertEqual(staged.read_bytes(), (root / 'input.xlsx').read_bytes())
            self.assertEqual([p.name for p in staged.parent.iterdir()], ['input.xlsx'])
            self.assertIn('001', module.workbook_overview(staged))
            self.assertEqual(utils.resolve_tool_path('/mnt/data/input/input.xlsx',
                             {str(staged.parent): '/mnt/data/input'}), str(staged))
            with self.assertRaises(ValueError):
                utils.resolve_tool_path('/mnt/data/input/../answer.xlsx',
                                        {str(staged.parent): '/mnt/data/input'})

    def test_latex_converter_error_is_not_successful_observation(self):
        with tempfile.TemporaryDirectory() as folder, patch.object(utils, 'convert_excel_to_latex_func',
                return_value='Error converting Excel to LaTeX: missing sheet'):
            with self.assertRaisesRegex(RuntimeError, 'missing sheet'):
                utils.convert_excel_to_latex(dict(question='Inspect header', path='/mnt/data/a.xlsx',
                                                  sheet_name='bad', range='A1:C2'),
                                            mount_dir={folder: '/mnt/data'})

    def test_syntax_error_and_execution_timeout_are_not_successful_observations(self):
        for output in ['  Cell In[1], line 1\nSyntaxError: invalid syntax',
                       '[Execution timed out (60 seconds).]', 'ValueError: invalid row']:
            self.assertTrue(utils.python_execution_failed(output))
        self.assertFalse(utils.python_execution_failed('Found 2 matching records\n'))

    def test_swapped_tables_use_independent_conversations_without_reference_prompt(self):
        from core.solver.realhit import RealHiTSolver
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            for name in ('table', 'table_swap'):
                Workbook().save(root / f'{name}.xlsx')
            solver = RealHiTSolver();solver.out = root / 'run'
            prompts = []

            def run(prompt, mounts, messages, events, trace, **kwargs):
                self.assertEqual(messages, [])
                self.assertEqual(kwargs['question'], 'Count countries')
                self.assertNotIn('SECRET_REFERENCE', prompt)
                self.assertEqual(mounts, {str(root): '/mnt/data/input'})
                self.assertEqual(len(list(root.glob('*.xlsx'))), 2)
                prompts.append(prompt)
                messages.append(dict(role='assistant', content='[Final Answer]: 2'))
                return '[Final Answer]: 2'

            with patch.object(solver.agent, 'run', side_effect=run), patch('core.solver.realhit.QAMetric') as metric:
                metric.return_value.compute.return_value = dict(F1=100, EM=100)
                data = solver(dict(id=1, FileName='table', real_dir=folder, Question='Count countries',
                                   QuestionType='Structure Comprehending', ProcessedAnswer='SECRET_REFERENCE'))
            self.assertIsNone(data['error'])
            self.assertEqual(data['FileName'], 'table')
            self.assertEqual(len(data['runs']), 2)
            self.assertEqual(len(prompts), 2)
            self.assertIsNot(data['runs'][0]['messages'], data['runs'][1]['messages'])
            self.assertFalse((solver.out / 'agent_inputs').exists())


if __name__ == '__main__':
    unittest.main()
