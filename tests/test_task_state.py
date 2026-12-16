"""State transitions, provenance, and tool-loop behavior for the agenda policy."""
import json
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import Mock, patch

from openpyxl import Workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))
from core.solver import single_agent as agent
from core.solver.task_state import TaskState
from core import utils
from test_single_agent import call, response


class TaskStateTests(unittest.TestCase):
    def test_bad_reference_is_atomic_and_new_evidence_can_reopen_goal(self):
        state = TaskState()
        with self.assertRaises(ValueError):
            state.update(dict(add=[dict(id='g1', requirement='Identify the correct subcolumn')],
                              done=[dict(id='g1', summary='Found H', evidence_ids=['unknown'])]))
        self.assertNotIn('g1', state.goals)
        state.observe('obs_1', 'read_excel_region', dict(sheet_name='Hours', range='H1:I3'))
        state.update(dict(add=[dict(id='g1', requirement='Identify the correct subcolumn')],
                          done=[dict(id='g1', summary='Hours!H1 is Total at work', evidence_ids=['obs_1'])]))
        self.assertEqual(state.goals['g1']['status'], 'done')
        state.update(dict(reopen=[dict(id='g1', reason='New header contradicts the selected column')], focus='g1'))
        self.assertEqual(state.goals['g1']['status'], 'pending')
        self.assertEqual(state.goals['g1']['evidence_ids'], [])

    def test_agenda_passes_observation_id_and_does_not_require_modalities(self):
        read = call('read_excel_region', dict(question='Find the value', path='/mnt/data/a.xlsx',
            sheet_name='Sheet', range='D3', task_update=dict(
                add=[dict(id='g1', requirement='Read Sheet!D3')], focus='g1')), 'read')
        submit = call('submit_result', dict(answer='4', task_update=dict(done=[
            dict(id='g1', summary='Sheet!D3=4', evidence_ids=['obs_1']),
            dict(id='g0', summary='Requested value returned', evidence_ids=['obs_1'])])), 'finish')
        model = Mock(side_effect=[response('tool_calls', calls=[read]), response('tool_calls', calls=[submit])])
        with tempfile.TemporaryDirectory() as folder, patch.object(utils, 'model_resp', model), \
                patch.dict(agent.FUNCTIONS, {'read_excel_region': Mock(return_value=dict(role='tool',
                    content=json.dumps(dict(rows=[[3, 4]], merged_ranges=['C1:D1', 'A1:A5']))))}):
            messages, events = [], []
            path = Path(folder) / 'trace.json'
            answer = agent.SingleAgent(agent_policy='agenda').run('Return D3; mark output red', {},
                messages, events, path, question='Return D3; mark output red')
            saved = json.loads(path.read_text())
        self.assertEqual(answer, '4')
        self.assertEqual(saved['task_state']['goals']['g1']['status'], 'done')
        self.assertEqual(saved['task_state']['evidence']['obs_1']['range'], 'D3')
        self.assertFalse(any(e.get('required_views_added') for e in events))
        self.assertTrue(any('obs_1' in m.get('content', '') for m in messages if m['role'] == 'tool'))

    def test_invalid_agenda_does_not_discard_valid_tool_execution(self):
        read = call('read_excel_region', dict(question='Find value', path='/mnt/data/a.xlsx',
            sheet_name='Sheet', range='D3', task_update=dict(done=[dict(
                id='g0', summary='Invented evidence', evidence_ids=['not-returned'])])), 'read')
        tool = Mock(return_value=dict(role='tool', content='D3=4'))
        with tempfile.TemporaryDirectory() as folder, patch.object(utils, 'model_resp', side_effect=[
                response('tool_calls', calls=[read]), response('stop', '4')]), \
                patch.dict(agent.FUNCTIONS, {'read_excel_region': tool}):
            events = []
            agent.SingleAgent().run('task', {}, [], events, Path(folder) / 'trace.json')
        self.assertEqual(tool.call_count, 1)
        self.assertTrue(any('task_update_error' in e for e in events))

    def test_range_error_suggests_bounded_chunks_and_keeps_external_anchor(self):
        with tempfile.TemporaryDirectory() as folder:
            book = Workbook(); sheet = book.active
            sheet['A1'] = 'Group'; sheet.merge_cells('A1:A4'); sheet['H100'] = 8
            sheet['D3'] = 'exact D3';book.save(Path(folder) / 'a.xlsx');book.close()
            args = dict(question='Read', path='/mnt/data/a.xlsx', sheet_name='Sheet', range='A1:H100')
            mounts = {folder: '/mnt/data'}
            with self.assertRaises(ValueError) as caught:
                utils.read_excel_region(args, mount_dir=mounts)
            feedback = json.loads(str(caught.exception))
            self.assertEqual(feedback['cells_within_used_bounds'], 800)
            self.assertEqual(feedback['suggested_first_range'], 'A1:H50')
            self.assertEqual(feedback['suggested_next_range'], 'A51:H100')
            result = json.loads(utils.read_excel_region(dict(args, range='A3:D3'), mount_dir=mounts)['content'])
            self.assertEqual(result['rows'], [[3, None, None, None, 'exact D3']])
            self.assertEqual(result['merge_anchors'][0]['anchor_coordinate'], 'A1')
            self.assertEqual(result['merge_anchors'][0]['anchor_value'], 'Group')
            self.assertFalse(result['merge_anchors'][0]['anchor_in_returned_range'])


if __name__ == '__main__':
    unittest.main()
