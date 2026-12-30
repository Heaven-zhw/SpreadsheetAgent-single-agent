"""Offline checks for view selection and experiment configuration."""
import argparse
import json
import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))
from core.solver.adaptive_views import AdaptiveViews, IMAGE, LATEX
from core.solver.single_agent import add_agent_arguments, record_run, system_prompt_for


class AdaptiveViewTests(unittest.TestCase):
    args = dict(path='/mnt/data/input/test.xlsx', sheet_name='Data', range='A1:F20')

    def test_simple_read_title_footnotes_and_data(self):
        for merges, rows in [
                ([], [[1, 'Name', 'Value']]),
                (['A1:F1'], [[1, 'Report']]),
                (['A8:F8', 'A9:F9'], [[8, 'Note'], [9, 'Source']]),
                ([], [[1, 1, 1, 2, 2], [2, 0, 0, 1, 1]])]:
            result = AdaptiveViews('Calculate the total').recommend(
                dict(merged_ranges=merges, rows=rows), self.args)
            self.assertEqual(result, [])
        self.assertEqual(AdaptiveViews('Sum the red cells').recommend(dict(returned_range=None), self.args), [])

    def test_merged_headers_and_repeated_labels(self):
        groups = ['A1:C1', 'D1:F1']
        plain, = AdaptiveViews('Compare results').recommend(dict(merged_ranges=groups), self.args)
        self.assertEqual((plain['tool'], plain['level']), (LATEX, 1))
        read = dict(merged_ranges=groups, rows=[[1, 'Home', None, None, 'Total'],
                                                [2, 'Team', 'GF', 'GA', 'Team', 'gf', 'GA']])
        hint, = AdaptiveViews('Rank by total GF').recommend(read, self.args)
        self.assertEqual((hint['tool'], hint['level'], hint['range']), (LATEX, 2, 'A1:F6'))
        self.assertIn('B2, E2', hint['detail'])

    def test_clipped_row_span_includes_anchor(self):
        hint, = AdaptiveViews('Which group?').recommend(
            dict(merged_ranges=['B2:B5'], returned_range='B4:E8'), dict(self.args, range='B4:F24'))
        self.assertEqual((hint['tool'], hint['reason'], hint['range']), (LATEX, 'row_span', 'B2:E8'))

    def test_style_selection_vs_output_edit(self):
        for question in ('Sum the highlighted cells', 'Which rows are bold?', '统计绿色单元格中的数值'):
            hint, = AdaptiveViews(question).recommend(dict(merged_ranges=['A1:A3']), self.args)
            self.assertEqual((hint['tool'], hint['level']), (IMAGE, 2))
        for question in ('Highlight the maximum in red', 'Apply a yellow fill to B1:B2',
                         'Sum the values and make the result bold', '将结果填充为绿色'):
            self.assertEqual(AdaptiveViews(question).recommend({}, self.args), [], question)

    def test_layout_hint_and_deduplication_per_sheet(self):
        advisor = AdaptiveViews('Compare sales')
        read = dict(rows=[[1, 'City', 'Sales', None, 'Town', 'Tax'], [2, 'A', 7, None, 'B', 8]])
        hint, = advisor.recommend(read, self.args, turn=1)
        self.assertEqual((hint['tool'], hint['level']), (IMAGE, 1))
        self.assertEqual(advisor.recommend(read, self.args), [])
        advisor.record_view(IMAGE, self.args, 1)
        other = dict(self.args, sheet_name='Other')
        self.assertTrue(advisor.recommend(read, other))
        advisor.record_view(IMAGE, other, 2)
        advisor.record_view(IMAGE, dict(self.args, range='C15:D20'), 3)
        advisor.record_view(LATEX, self.args, 4)
        self.assertNotIn('matched_turn', hint)
        advisor.record_view(IMAGE, dict(self.args, range='B2:E4'), 5)
        self.assertEqual(hint['matched_turn'], 5)

    def test_prior_view_covering_region_suppresses_suggestion(self):
        advisor = AdaptiveViews('Compare totals')
        advisor.record_view(LATEX, self.args, 2)
        self.assertEqual(advisor.recommend(dict(merged_ranges=['A1:A3']), self.args), [])

    def test_cli_and_saved_prompt(self):
        parser = argparse.ArgumentParser()
        add_agent_arguments(parser)
        self.assertEqual(parser.parse_args([]).agent_policy, 'agenda')
        args = parser.parse_args(['--agent_policy', 'adaptive', '--model_name', 'test'])
        with tempfile.TemporaryDirectory() as folder:
            record_run(folder, args, [], dataset='realhit_complex_800', data_dir=folder)
            config = json.loads((Path(folder) / 'config.json').read_text())
        self.assertEqual(config['parameters']['agent_policy'], 'adaptive')
        self.assertEqual(config['system_prompt'], system_prompt_for('adaptive', workbook=False))
        self.assertNotIn('MUST inspect', config['system_prompt'])


if __name__ == '__main__':
    unittest.main()
