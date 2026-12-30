"""Offline regression tests for the probe/grounding ablations."""
import io
import json
import sys
import tempfile
import unittest
from contextlib import redirect_stdout
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))
from core import utils
from core.region_probe import resolve_binding
from core.run_store import experiment_metrics
from core.ecv import binding_result_report, collect_binding_access
from core.sheet_ground import inject_grounding
from core.solver import single_agent as agent
from core.solver.spreadsheet import SpreadSheetSolver


class ProbeTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.path = Path(tmp.name) / 'input.xlsx'
        self.mounts = {tmp.name: '/mnt/data/input'}
        self.book = Workbook()
        self.ws = self.book.active
        self.ws.merge_cells('B1:C1')
        self.ws['B1'] = 'STAGE'
        self.ws.append(['Label', 'REF', 'Amount'])
        self.ws.append(['one', 'REAS', 3])
        self.ws.append(['two', 'RETER', 4])
        self.ws.append(['Total', None, 7])
        self.book.save(self.path)
        self.args = dict(question='Read amounts', path='/mnt/data/input/input.xlsx', sheet_name='Sheet')
        self.read = ('read_excel_region', dict(self.args, range='A1:C5'))
        self.probe = ('probe_region', dict(self.args, query='STAGE Amount'))
        self.resolve = ('resolve_binding', dict(self.args, header_path=['STAGE', 'Amount']))
        self.calc = ('execute_python', dict(question='sum', code='print(3 + 4)'))
        self.submit = ('submit_result', dict(answer='7'))

    def converse(self, actions, *, submit=None, question='Sum amounts', solver=None, **options):
        choices, events, messages = [], [], []
        actions = iter(actions)
        self.offered = []

        def model(*args, model_params, **kwargs):
            choice = model_params['tool_choice']
            choices.append(choice if isinstance(choice, str) else choice['function']['name'])
            self.offered.append({t['function']['name'] for t in kwargs['tools']})
            if isinstance(choice, dict):
                self.assertIn(choices[-1], self.offered[-1])
            name, params = next(actions)
            if name == 'stop':
                return dict(finish_reason='stop', message=dict(role='assistant', content=params))
            call = dict(id=str(len(choices)), type='function',
                        function=dict(name=name, arguments=json.dumps(params)))
            return dict(finish_reason='tool_calls', message=dict(role='assistant', tool_calls=[call]))

        def execute(code):
            with redirect_stdout(io.StringIO()) as stream:
                exec(code.replace('/mnt/data/input/input.xlsx', str(self.path)), {})
            return stream.getvalue()

        options.setdefault('agent_policy', 'autonomous')
        solver = solver or agent.SingleAgent(**options)
        self.messages = messages
        with patch.object(utils, 'model_resp', side_effect=model), patch.object(
                agent, 'ClientJupyterKernel') as kernel:
            kernel.return_value.execute.side_effect = execute
            if isinstance(solver, SpreadSheetSolver):
                return solver(dict(instruction=question, instruction_type='Cell', answer_position='C5',
                                   real_dir=str(self.path.parent), input_file='input.xlsx', output_file='output.xlsx'))
            result = solver.run('task', self.mounts, messages, events, None,
                                question=question, submit=submit)
        self.assertEqual(result, '7')
        return choices, events

    def test_flag_isolation(self):
        for policy in ('legacy', 'autonomous', 'agenda', 'adaptive'):
            for mode in ('off', 'header', 'hierarchical'):
                for probe in (False, True):
                    solver = agent.SingleAgent(agent_policy=policy, enable_region_probe=probe, grounding_mode=mode)
                    names = [tool['function']['name'] for tool in solver.tools]
                    self.assertEqual(len(names), len(set(names)))
                    self.assertEqual('probe_region' in names, probe or mode != 'off')
                    self.assertEqual('resolve_binding' in names, mode != 'off')
                    if mode == 'off':
                        self.assertNotIn('resolve_binding', agent.system_prompt_for(policy, probe, mode))
        self.assertEqual(agent.system_prompt_for('legacy'), agent.SYSTEM_PROMPT)
        self.assertEqual(inject_grounding('pass', 'off', [dict(binding_id='stale')]), 'pass')

    def test_probe_alone_can_compute_and_submit_both_ways(self):
        for final in (self.submit, ('stop', '7')):
            for callback in (None, lambda answer: dict(output=answer)):
                choices, events = self.converse([self.read, self.probe, self.calc, final],
                                                 enable_region_probe=True, submit=callback)
                self.assertEqual(choices, ['read_excel_region', 'probe_region', 'auto', 'auto'])
                self.assertFalse(any(e.get('status') == 'error' for e in events))
                probe = next(e for e in events if e.get('name') == 'probe_region')
                self.assertNotIn('requires_binding', json.loads(probe['result']))
                self.assertFalse(any('binding_access_report' in e for e in events))

    def test_disabled_binding_cannot_be_dispatched(self):
        with patch.dict(agent.FUNCTIONS, resolve_binding=lambda *a, **k: self.fail('binding called')):
            _, events = self.converse([self.read, self.probe, self.resolve, self.calc, self.submit],
                                      enable_region_probe=True)
        self.assertIn('Unknown tool', next(e['error'] for e in events if 'error' in e))

    def test_oversize_read_followed_by_probe(self):
        self.ws['C180'] = 10
        self.book.save(self.path)
        actions = [('read_excel_region', dict(self.args, range='A1:C180')), self.probe, self.calc, self.submit]
        choices, events = self.converse(actions, enable_region_probe=True)
        self.assertEqual(choices[1], 'probe_region')
        self.assertIn('400 cells', next(e['error'] for e in events if 'error' in e))
        self.assertIn('C180', next(e['result'] for e in events if e.get('name') == 'probe_region'))

    def test_failed_probe_or_binding_allows_manual_inspection(self):
        bad_probe = ('probe_region', dict(self.probe[1], sheet_name='Missing'))
        bad_bind = ('resolve_binding', dict(self.args, header_path=['REF', 'Amount']))
        for steps in ([bad_probe], [self.probe, bad_bind]):
            choices, events = self.converse([self.read, *steps, self.calc, self.submit],
                                             grounding_mode='hierarchical')
            self.assertEqual(choices[-2:], ['auto', 'auto'])
            self.assertEqual(sum(e.get('status') == 'error' for e in events), 1)
            self.assertTrue(any(e.get('name') == 'execute_python' and e['status'] == 'ok' for e in events))

    def test_unused_binding_is_not_an_execution_error(self):
        for verify in (True, False):
            choices, events = self.converse([self.read, self.probe, self.resolve, self.calc, self.submit],
                                             grounding_mode='hierarchical', enable_execution_verification=verify)
            self.assertEqual(choices[2], 'resolve_binding')
            calc = next(e for e in events if e.get('name') == 'execute_python')
            self.assertEqual('binding_access_report' in calc, verify)
            if verify:
                self.assertEqual(calc['binding_access_report']['warnings'], ['binding_not_used'])
                self.assertFalse(calc['binding_access_report']['errors'])

    def test_binding_reads_and_mismatch_is_a_soft_warning(self):
        code = """cells = context.read("Sheet!C2")
total = sum(c.value for c in cells)
context.report_result(total, 'sum', 'Sheet!C2')
print(total)"""
        wrong = ('execute_python', dict(question='check', code=code.replace('total,', '0,')))
        right = ('execute_python', dict(question='repair', code=code))
        _, events = self.converse([self.read, self.probe, self.resolve, wrong, right, self.submit],
                                  grounding_mode='hierarchical', enable_execution_verification=True)
        reports = [e['binding_result_report'] for e in events if 'binding_result_report' in e]
        self.assertEqual(reports[0]['warnings'][0]['type'], 'binding_result_mismatch')
        self.assertFalse(reports[0]['errors'])
        self.assertFalse(reports[1]['errors'])
        self.assertEqual(sum(e.get('kind') == 'binding_access' for e in events), 2)

    def test_exact_leaf_and_fresh_kernel_resolution(self):
        binding = resolve_binding(str(self.path), 'Sheet', ['STAGE', 'REF'])
        self.assertEqual(binding['coordinates'], ['B3', 'B4'])
        code = inject_grounding('cells = context.read("Sheet!B2")', 'hierarchical', [binding])
        self.ws.unmerge_cells('B1:C1')
        self.ws.insert_cols(1)
        self.ws.merge_cells('C1:D1')
        self.book.save(self.path)
        scope = {}
        with redirect_stdout(io.StringIO()):
            exec(code, scope)
        self.assertEqual([c.coordinate for c in scope['cells']], ['C3', 'C4'])

    def test_probe_does_not_inject_or_audit_spreadsheet_submission(self):
        solver = SpreadSheetSolver(enable_region_probe=True, agent_policy='autonomous')
        solver.out = self.path.parent / 'out'
        program = """import openpyxl
book = openpyxl.load_workbook('/mnt/data/input/input.xlsx')
book.active['C5'] = 7
book.save('/mnt/data/output/output.xlsx')"""
        actions = iter([self.read, self.probe, ('submit_result', dict(answer=program))])

        def model(*args, **kwargs):
            name, params = next(actions)
            call = dict(id=name, type='function', function=dict(name=name, arguments=json.dumps(params)))
            return dict(finish_reason='tool_calls', message=dict(role='assistant', tool_calls=[call]))

        def execute(kernel, code):
            self.assertEqual(code, program)
            for host, mount in kernel.mount_dir.items():
                code = code.replace(mount + '/', host + '/')
            exec(code, {})
            return 'ok'

        data = dict(instruction='Sum amounts', instruction_type='Cell', answer_position='C5',
                    real_dir=str(self.path.parent), input_file='input.xlsx', output_file='output.xlsx')
        with patch.object(utils, 'model_resp', side_effect=model), \
                patch('core.client.ClientJupyterKernel.execute', execute), \
                patch('core.client.ClientJupyterKernel.close'), \
                patch('core.solver.spreadsheet.audit_output') as audit, \
                patch('core.solver.spreadsheet.run_solution_one_data', side_effect=lambda d, *a, **kw: d):
            result = solver(data)
        self.assertEqual(result['status'], 'completed', result['error'])
        self.assertEqual(result['solution'], program)
        self.assertEqual(result['bindings'], [])
        audit.assert_not_called()

    def test_probe_keeps_legacy_view_rules(self):
        agent_instance = agent.SingleAgent(agent_policy='legacy', enable_region_probe=True)
        actions = iter([self.read, self.probe, self.submit,
                        ('convert_excel_to_latex', self.read[1]), self.submit])
        def model(*args, **kwargs):
            name, params = next(actions)
            call = dict(id=name, type='function', function=dict(name=name, arguments=json.dumps(params)))
            return dict(finish_reason='tool_calls', message=dict(role='assistant', tool_calls=[call]))

        events = []
        with patch.object(utils, 'model_resp', side_effect=model), patch.dict(
                agent.FUNCTIONS, convert_excel_to_latex=lambda *a, **kw: dict(role='tool', content='grid')):
            result = agent_instance.run('task', self.mounts, [], events, None, question='Sum')
        errors = [e['error'] for e in events if e.get('error')]
        self.assertEqual(len(errors), 1)
        self.assertIn('convert_excel_to_latex', errors[0])
        self.assertNotIn('resolve_binding', errors[0])
        self.assertEqual(result, '7')

    def test_truncated_probe_is_never_executed(self):
        incomplete = dict(finish_reason='length', message=dict(role='assistant', tool_calls=[
            dict(id='bad', type='function', function=dict(name='probe_region', arguments='{'))]))
        responses = [incomplete]
        for name, args in (self.read, self.calc, self.submit):
            call = dict(id=name, type='function', function=dict(name=name, arguments=json.dumps(args)))
            responses.append(dict(finish_reason='tool_calls', message=dict(role='assistant', tool_calls=[call])))
        events = []
        with patch.object(utils, 'model_resp', side_effect=responses), patch.object(
                agent, 'ClientJupyterKernel') as kernel:
            kernel.return_value.execute.return_value = '7'
            result = agent.SingleAgent(agent_policy='autonomous', enable_region_probe=True).run(
                'task', self.mounts, [], events, None)
        self.assertEqual(result, '7')
        self.assertFalse(any(e.get('tool_call_id') == 'bad' for e in events))

    def test_same_leaf_does_not_silently_select_first(self):
        self.ws['A2'] = 'Amount'
        self.book.save(self.path)
        with self.assertRaisesRegex(ValueError, 'Ambiguous binding'):
            resolve_binding(str(self.path), 'Sheet', ['Amount'])
        binding = resolve_binding(str(self.path), 'Sheet', ['Amount'], requested_range='C2:C2')
        self.assertEqual(binding['data_range'], 'C3:C4')
        scope = {}
        with redirect_stdout(io.StringIO()):
            exec(inject_grounding('ref = context.ref("Sheet!C2")', 'header', [binding]), scope)
        self.assertEqual(scope['ref'], 'C3:C4')

    def test_repeated_sibling_path_falls_back_to_python(self):
        bad = ('resolve_binding', dict(self.args, header_path=['REF', 'Amount']))
        repeat = ('resolve_binding', dict(bad[1], question='Retry same two metrics'))
        choices, events = self.converse([self.read, self.probe, bad, repeat, self.calc, ('stop', '7')],
                                        grounding_mode='hierarchical', enable_execution_verification=True)
        failed = [e for e in events if e.get('fallback')]
        self.assertEqual(len(failed), 2)
        self.assertIn('Candidates:', failed[0]['error'])
        self.assertIn('already ran', failed[1]['error'])
        self.assertEqual(choices[4], 'execute_python')
        self.assertFalse(self.offered[4] & {'probe_region', 'resolve_binding'})
        self.assertFalse(any(e.get('binding_access_report') for e in events))

    def test_submission_budget_takes_priority_over_pending_lookup(self):
        # Probe on turn 17 must leave 18-20 for submission and runtime repair.
        actions = [self.read] + [self.calc] * 15 + [self.probe] + [self.submit] * 3
        attempts = []

        def submit(answer):
            attempts.append(answer)
            if len(attempts) < 3:
                raise RuntimeError('Invalid program')
            return dict(output='ok')

        choices, _ = self.converse(actions, grounding_mode='hierarchical', submit=submit)
        self.assertEqual(choices[-3:], ['submit_result'] * 3)
        for offered in self.offered[-3:]:
            self.assertFalse(offered & {'probe_region', 'resolve_binding'})

    def test_simple_read_and_both_submission_paths_allow_manual_python(self):
        read = ('read_excel_region', dict(self.args, range='C3:C4'))
        for final in (self.submit, ('stop', '7')):
            choices, _ = self.converse([read, self.calc, final], question='Read C3',
                                        grounding_mode='hierarchical')
            self.assertEqual(choices, ['read_excel_region', 'auto', 'auto'])
            _, events = self.converse([self.read, self.probe, self.resolve, self.calc, final],
                                      grounding_mode='hierarchical', enable_execution_verification=True)
            self.assertFalse(any(e.get('status') == 'error' for e in events))

    def test_numeric_leaves_and_parallel_metrics(self):
        self.ws['B2'], self.ws['C2'] = 3, 6
        self.ws['B3'], self.ws['B4'] = 1, 2
        self.book.save(self.path)
        both = ('resolve_binding', dict(self.args, header_path=['STAGE', '3'],
                                        additional_paths=[['STAGE', '6']]))
        compute = ('execute_python', dict(question='Compare', code="""
x = context.values('Sheet!B3:B4')
y = context.values('Sheet!C2')
assert x == [1,2] and y == [3,4]
print(context.report_result(sum(y)-sum(x), 'difference', ['Sheet!C2','Sheet!B2']))
"""))
        choices, events = self.converse([self.read, self.probe, both, compute, self.submit],
                                        grounding_mode='hierarchical', enable_execution_verification=True)
        self.assertEqual(choices[2:4], ['resolve_binding', 'auto'])
        stats = experiment_metrics(events)
        self.assertEqual(stats['binding_usage']['resolved'], 2)
        self.assertEqual(stats['binding_usage']['exploration_accesses'], 2)
        self.assertEqual(stats['binding_usage']['reports_ok'], 1)
        self.assertFalse(stats['audit_anomalies'])

    def test_no_partial_registration_on_invalid_second_path(self):
        bad = ('resolve_binding', dict(self.resolve[1], additional_paths=[['Missing']]))
        _, events = self.converse([self.read, self.probe, bad, self.calc, self.submit],
                                  grounding_mode='hierarchical', enable_execution_verification=True)
        self.assertFalse(any(e.get('binding_ids') or e.get('binding_access_report') for e in events))
        self.assertIn('Missing', next(e['error'] for e in events if e.get('error')))

    def test_escaped_newline_and_import_alias_in_fresh_kernel(self):
        self.ws['C2'] = 'Percent of\npopulation'
        self.book.save(self.path)
        binding = resolve_binding(str(self.path), 'Sheet', ['STAGE', r'Percent of\npopulation'])
        program = inject_grounding("from context import context\nprint(context.values('Sheet!C3:C4'))",
                                   'hierarchical', [binding])
        self.ws.unmerge_cells('B1:C1')
        self.ws.insert_cols(1)
        self.ws.merge_cells('C1:D1')
        self.ws['D4'] = 9
        self.book.save(self.path)
        events = []
        with patch.dict(sys.modules), redirect_stdout(io.StringIO()) as stream:
            exec(program, {})
        output = collect_binding_access(stream.getvalue(), events, 'formal_2')
        self.assertEqual(output.strip(), '[3, 9]')
        self.assertEqual(events[0]['data_range'], 'D3:D4')

    def test_retry_same_python_after_new_binding(self):
        extra = ('resolve_binding', dict(self.args, header_path=['STAGE', 'REF']))
        code = ('execute_python', dict(question='Read labels', code="print(context.values('Sheet!B2'))"))
        _, events = self.converse([self.read, self.probe, self.resolve, code, extra, code, self.submit],
                                  grounding_mode='hierarchical')
        self.assertEqual([e['status'] for e in events if e.get('name') == 'execute_python'], ['error', 'ok'])
        self.assertEqual([e['binding_id'] for e in events if e.get('kind') == 'binding_access'], ['Sheet!B2'])

    def test_binding_excludes_summaries_and_does_not_hide_next_block(self):
        self.ws['C6'] = 30
        self.book.save(self.path)
        first = resolve_binding(str(self.path), 'Sheet', ['Amount'])
        self.assertEqual(first['data_range'], 'C3:C4')
        self.assertIn('boundary_note', first['evidence'])
        both = resolve_binding(str(self.path), 'Sheet', ['Amount'], exclude_labels=['Total'])
        self.assertEqual(both['coordinates'], ['C3', 'C4', 'C6'])
        with self.assertRaisesRegex(ValueError, 'Noncontiguous'):
            exec(inject_grounding('context.ref("Sheet!C2")', 'hierarchical', [both]), {})

    def test_legacy_final_slots_preserve_both_views_and_submission(self):
        self.ws.merge_cells('D1:E1')
        self.book.save(self.path)
        read = ('read_excel_region', dict(self.args, range='A1:E5'))
        actions = [read, self.probe, self.resolve, self.calc]
        actions += [('convert_excel_to_image', read[1]), ('convert_excel_to_latex', read[1]), self.submit]
        views = dict.fromkeys(('convert_excel_to_image', 'convert_excel_to_latex'),
                              lambda *a, **kw: dict(role='tool', content='observed'))
        with patch.dict(agent.FUNCTIONS, views):
            choices, _ = self.converse(actions, grounding_mode='hierarchical', max_turns=7,
                                        agent_policy='legacy')
        self.assertEqual(choices[-3:], ['convert_excel_to_image', 'convert_excel_to_latex', 'submit_result'])

    def test_adaptive_suggests_without_blocking_either_submission_path(self):
        self.ws.merge_cells('D1:E1')
        self.book.save(self.path)
        read = ('read_excel_region', dict(self.args, range='A1:E5'))
        for final in (self.submit, ('stop', '7')):
            for submit in (None, lambda answer: dict(output=answer)):
                choices, events = self.converse([read, final], agent_policy='adaptive', submit=submit)
                self.assertEqual(choices, ['read_excel_region', 'auto'])
                self.assertTrue({'convert_excel_to_latex', 'convert_excel_to_image'} <= self.offered[1])
                self.assertTrue(any('convert_excel_to_latex on Sheet!A1:E5' in m.get('content', '')
                                    for m in self.messages if m['role'] == 'user'))
                self.assertFalse(any('required_views_added' in e for e in events))
                self.assertEqual(experiment_metrics(events)['view_recommendations'],
                                 {'convert_excel_to_latex': {'recommended': 1, 'matched': 0}})

    def test_adaptive_view_followup_and_deduplication(self):
        image = ('convert_excel_to_image', dict(self.args, range='A2:C4'))
        with patch.dict(agent.FUNCTIONS, convert_excel_to_image=lambda *a, **kw: dict(role='tool', content='ok')):
            choices, events = self.converse([self.read, self.read, image, self.submit],
                                             question='Sum the yellow cells', agent_policy='adaptive')
        self.assertEqual(choices, ['read_excel_region', 'auto', 'auto', 'auto'])
        self.assertEqual(experiment_metrics(events)['view_recommendations'],
                         {'convert_excel_to_image': {'recommended': 1, 'matched': 1}})
        self.assertEqual(next(e['view_recommendations'][0]['matched_turn'] for e in events
                              if 'view_recommendations' in e), 3)

    def test_adaptive_final_turn_and_repair(self):
        choices, events = self.converse([self.read, self.calc, self.calc, self.submit],
                                        agent_policy='adaptive', max_turns=4, enable_region_probe=True)
        self.assertEqual(choices, ['read_excel_region', 'auto', 'auto', 'submit_result'])
        self.assertIn('probe_region', self.offered[1])
        self.assertTrue(any('3 turns left' in str(m.get('content')) for m in self.messages))
        self.assertTrue(any('2 turns left' in str(m.get('content')) for m in self.messages))

        def submit(answer):
            if answer == 'bad':
                raise agent.TrialMismatch('wrong_region')
            return dict(output=answer)

        choices, events = self.converse([self.read, ('submit_result', dict(answer='bad')), self.submit],
                                        agent_policy='adaptive', submit=submit)
        self.assertEqual(choices, ['read_excel_region', 'auto', 'submit_result'])
        self.assertEqual(experiment_metrics(events)['repair_results'], {'succeeded': 1})

    def test_adaptive_preserves_optional_binding_schedule(self):
        choices, _ = self.converse([self.read, self.probe, self.resolve, self.submit],
                                   agent_policy='adaptive', grounding_mode='hierarchical')
        self.assertEqual(choices, ['read_excel_region', 'probe_region', 'resolve_binding', 'auto'])

    def test_autonomous_and_agenda_have_no_view_recommendations(self):
        for policy in ('autonomous', 'agenda'):
            choices, events = self.converse([self.read, self.submit], question='Which cells are bold?',
                                             agent_policy=policy, max_turns=4)
            self.assertEqual(choices, ['read_excel_region', 'submit_result'])
            self.assertNotIn('view_recommendations', experiment_metrics(events))

    def test_ecv_retry_checks_only_latest_trial(self):
        solver = SpreadSheetSolver(grounding_mode='hierarchical', enable_execution_verification=True,
                                   agent_policy='autonomous', max_turns=7)
        solver.out = self.path.parent / 'out'
        program = """import openpyxl
wb = openpyxl.load_workbook('/mnt/data/input/input.xlsx')
values = context.values('Sheet!C2')
total = sum(values)
context.report_result(total, 'sum', 'Sheet!C2')
wb.active['C5'] = total
wb.save('/mnt/data/output/output.xlsx')"""
        wrong = program.replace('total = sum(values)', 'total = sum(values[:1])')
        steps = [self.read, self.probe, self.resolve, self.calc,
                 ('submit_result', dict(answer=wrong)), ('stop', program)]

        def execute(kernel, code):
            for host, mount in kernel.mount_dir.items():
                code = code.replace(mount + '/', host + '/')
            with redirect_stdout(io.StringIO()) as stream:
                exec(code, {})
            return stream.getvalue()

        with patch('core.client.ClientJupyterKernel.execute', execute), \
                patch('core.client.ClientJupyterKernel.close'), \
                patch('core.solver.spreadsheet.run_solution_one_data', side_effect=lambda d, *a, **kw: d):
            result = self.converse(steps, solver=solver)
        self.assertEqual(result['status'], 'completed', result['error'])
        metrics = experiment_metrics(result['events'])
        self.assertEqual(metrics['audit_anomalies']['binding_result_mismatch'], 1)
        self.assertEqual(metrics['repair_results'], {})
        self.assertEqual(metrics['binding_usage']['trial_accesses'], 1)

    def test_revised_result_supersedes_only_same_operation_and_ids(self):
        wrong = dict(kind='binding_result', stage='trial', binding_ids=['Sheet!C2'],
                     status='mismatch', operation='sum', claimed=3, expected=7)
        corrected = dict(wrong, status='ok', claimed=7)
        other = dict(wrong, binding_ids=['Sheet!D2'])
        report = binding_result_report([wrong, other, corrected], [], 'trial')
        self.assertEqual(report['status'], 'not_applicable')


if __name__ == '__main__':
    unittest.main()
