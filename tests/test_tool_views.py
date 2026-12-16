"""Task-related views must return successfully before final submission."""
import json
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import Mock, patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))
from core.solver import single_agent as agent
from core import utils
from test_single_agent import call, response


class ToolViewTests(unittest.TestCase):
    def test_rules_use_question_or_relevant_selected_merges(self):
        self.assertEqual(set(agent.required_views(question='Count bold red items')), {'convert_excel_to_image'})
        self.assertEqual(set(agent.required_views(question='统计高亮的数据')), {'convert_excel_to_image'})
        self.assertEqual(agent.required_views(question='Compute the average cost'), {})
        self.assertEqual(set(agent.required_views(observation={'merged_ranges': ['B2:D2']})),
                         {'convert_excel_to_latex'})
        for ranges in (['B2:D2', 'E2:G2'], ['C2:C4']):
            self.assertEqual(set(agent.required_views(observation={'merged_ranges': ranges})),
                             {'convert_excel_to_image', 'convert_excel_to_latex'})

    def test_both_submission_formats_are_blocked_until_both_views_return(self):
        read = call('read_excel_region', dict(question='Read headers', path='/mnt/data/a.xlsx',
                    sheet_name='Sheet', range='A1:C4'), 'read')
        latex = call('convert_excel_to_latex', dict(question='Map groups', path='/mnt/data/a.xlsx',
                     sheet_name='Sheet', range='A1:C4'), 'latex')
        image = call('convert_excel_to_image', dict(question='Inspect groups', path='/mnt/data/a.xlsx',
                     sheet_name='Sheet', range='A1:C4'), 'image')
        submit = call('submit_result', dict(answer='4'), 'submit')
        answers = [response('tool_calls', calls=[read]), response('stop', 'Premature answer'),
                   response('tool_calls', calls=[submit]), response('tool_calls', calls=[latex]),
                   response('tool_calls', calls=[image]), response('tool_calls', calls=[submit])]
        tools = {'read_excel_region': Mock(return_value=dict(role='tool', content=json.dumps(
                    dict(merged_ranges=['A1:A3'])))),
                 'convert_excel_to_latex': Mock(return_value=dict(role='tool', content='LaTeX view')),
                 'convert_excel_to_image': Mock(return_value=dict(role='tool', content='Image view',
                    image_message=dict(role='user', content='Actual image')))}
        with tempfile.TemporaryDirectory() as folder, patch.object(utils, 'model_resp', side_effect=answers), \
                patch.dict(agent.FUNCTIONS, tools):
            events = []
            answer = agent.SingleAgent(agent_policy='legacy', max_turns=10).run('task', {}, [], events, Path(folder) / 'trace.json')
        self.assertEqual(answer, '4')
        self.assertTrue(any(e.get('status') == 'evidence_required' for e in events))
        self.assertTrue(any(e.get('name') == 'submit_result' and e.get('status') == 'error' for e in events))
        self.assertEqual(tools['convert_excel_to_image'].call_count, 1)
        self.assertEqual(tools['convert_excel_to_latex'].call_count, 1)

    def test_failed_image_does_not_satisfy_visual_requirement(self):
        args = dict(question='Inspect color', path='/mnt/data/a.xlsx', sheet_name='Sheet', range='D3')
        read = call('read_excel_region', args, 'read')
        image = call('convert_excel_to_image', args, 'bad-image')
        corrected = call('convert_excel_to_image', dict(args, range='C2:E4'), 'fixed-image')
        submit = call('submit_result', dict(answer='blue'), 'submit')
        answers = [response('tool_calls', calls=[read]), response('tool_calls', calls=[image]),
                   response('tool_calls', calls=[submit]), response('tool_calls', calls=[corrected]),
                   response('tool_calls', calls=[submit])]
        image_tool = Mock(side_effect=[RuntimeError('Invalid range'),
                          dict(role='tool', content='Blue image', image_message=dict(role='user', content='image'))])
        with tempfile.TemporaryDirectory() as folder, patch.object(utils, 'model_resp', side_effect=answers), \
                patch.dict(agent.FUNCTIONS, {'read_excel_region': Mock(return_value=dict(role='tool', content='D3=1')),
                                             'convert_excel_to_image': image_tool}):
            events = []
            result = agent.SingleAgent(agent_policy='legacy', max_turns=8).run('original task', {}, [], events,
                         Path(folder) / 'trace.json', question='Find blue cells')
        self.assertEqual(result, 'blue')
        self.assertTrue(any(e.get('name') == 'submit_result' and e.get('status') == 'error' for e in events))
        self.assertEqual(image_tool.call_count, 2)

    def test_unrelated_preview_text_does_not_trigger_requirement(self):
        read = call('read_excel_region', dict(question='Read values', path='/mnt/data/a.xlsx',
                    sheet_name='Sheet', range='A1'), 'read')
        answers = [response('tool_calls', calls=[read]), response('stop', '4')]
        with tempfile.TemporaryDirectory() as folder, patch.object(utils, 'model_resp', side_effect=answers), \
                patch.dict(agent.FUNCTIONS, {'read_excel_region': Mock(return_value=dict(role='tool', content='4'))}):
            events = []
            result = agent.SingleAgent(agent_policy='legacy').run('Preview contains red and bold words', {}, [], events,
                         Path(folder) / 'trace.json', question='Compute the average cost')
        self.assertEqual(result, '4')
        self.assertFalse(any(e.get('kind') == 'evidence_policy' for e in events))


if __name__ == '__main__':
    unittest.main()
