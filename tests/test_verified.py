"""Verified single-case files, sheet/range semantics and resume behavior."""
import json
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch

from openpyxl import Workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'src'))
from core.datasets import spreadsheet_tasks
from core.eval.spreadsheet import compare_workbooks, run_solution_one_data


class VerifiedTests(unittest.TestCase):
    def test_release_adapter_and_one_case_execution(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            release = root / 'spreadsheet_400'
            folder = release / '13-1'
            folder.mkdir(parents=True)
            Workbook().save(folder / '1_13-1_init.xlsx')
            Workbook().save(folder / '1_13-1_golden.xlsx')
            records = [dict(id='13-1', instruction='fill', instruction_type='Sheet-Level Manipulation',
                            answer_sheet='LISTS', answer_position='A1', spreadsheet_path='spreadsheet/13-1'),
                       dict(id='bad', exclude='invalid reference')]
            other = release / 'bad'
            other.mkdir()
            Workbook().save(other / '1_bad_init.xlsx')
            Workbook().save(other / '1_bad_golden.xlsx')
            records[1].update(spreadsheet_path='spreadsheet/bad')
            (root / 'spreadsheet_400.json').write_text(json.dumps(records))
            before = {str(p.relative_to(root)): p.read_bytes() for p in root.rglob('*') if p.is_file()}
            tasks = spreadsheet_tasks('verified', data_dir=root)
            self.assertEqual(len(tasks), 2)  # exclude is a release note, not a filter.
            task = tasks[0]
            self.assertEqual(task['input_file'], '1_13-1_init.xlsx')
            self.assertEqual(len(task['test_cases']), 1)
            self.assertEqual(Path(task['real_dir']), folder)
            self.assertEqual({str(p.relative_to(root)): p.read_bytes() for p in root.rglob('*') if p.is_file()}, before)
            self.assertFalse((folder / 'agent_input').exists())
            task.update(solution='load("1_13-1_init.xlsx"); save("1_13-1_output.xlsx")', error=None)
            output = root / 'outs/run/spreadsheet'
            output.mkdir(parents=True)
            Workbook().save(output / task['output_file'])
            task['output_dir'] = str(output)

            class Client:
                calls = []

                def execute(self, code):
                    self.calls.append(code)
                    Workbook().save(output / task['output_file'])
                    return ''

            client = Client()
            with patch('core.eval.spreadsheet_modes.augment.compare_workbooks', return_value=(True, 'Success')) as compare:
                result = run_solution_one_data(task, client, 'run')
                self.assertEqual(compare.call_args.args[0], str(folder / '1_13-1_golden.xlsx'))
                self.assertTrue(compare.call_args.args[3] == 'A1')
            self.assertEqual(len(client.calls), 1)
            self.assertEqual(result['test_case_results'], [1])
            self.assertEqual(result['total_soft_restriction'], 1)
            self.assertEqual(result['total_hard_restriction'], 1)
            self.assertTrue((output / task['output_file']).is_file())
            (output / task['output_file']).unlink()
            self.assertFalse((output / task['output_file']).exists())

    def test_verified_uses_its_own_root_and_actual_golden_filename(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            folder = root / 'spreadsheet_400/42930'
            folder.mkdir(parents=True)
            Workbook().save(folder / '1_42930_init.xlsx')
            # This numbering mismatch exists in the supplied release.
            Workbook().save(folder / '1_43930_golden.xlsx')
            (root / 'spreadsheet_400.json').write_text(json.dumps([
                dict(id=42930, spreadsheet_path='spreadsheet/42930')]))
            # A same-ID task from all_912 must never be used for Verified.
            other = root / 'spreadsheet/42930'
            other.mkdir(parents=True)
            Workbook().save(other / '1_42930_input.xlsx')
            task, = spreadsheet_tasks('verified', data_dir=root)
            self.assertEqual(Path(task['real_dir']), folder)
            self.assertEqual(task['test_cases'][0]['answer_file'], str(folder / '1_43930_golden.xlsx'))

    def test_target_sheet_all_ranges_and_whole_columns(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            gt, proc = root / 'golden.xlsx', root / 'output.xlsx'
            wb = Workbook()
            wb.active.title = 'RANGES'
            wb.create_sheet('LISTS')['A1'] = 2
            wb['LISTS']['B1'] = 5
            wb.create_sheet('Sheet3')['A1'] = 7
            wb.create_sheet('Sheet4')['A1'] = 8
            wb.create_sheet('b2b, sez, de')['A1'] = 9
            wb.create_sheet('HR ')['A1'] = 10
            wb.save(gt)
            wb['LISTS']['A1'] = 99
            wb.save(proc)
            check = lambda refs, sheet=None: compare_workbooks(gt, proc, 'Sheet-Level Manipulation', refs, sheet)[0]
            self.assertFalse(check('A1', 'LISTS'))
            self.assertFalse(check('LISTS!A1,RANGES!A1'))
            self.assertFalse(check('RANGES!A1,LISTS!A1'))
            self.assertTrue(check("'b2b, sez, de'!A1"))
            self.assertFalse(check("'HR '!A1"))
            self.assertTrue(check('A1', 'HR '))
            self.assertTrue(check("Sheet3'!A:G,'Sheet4'!A:G"))
            wb['Sheet3']['A5'] = 100
            wb.save(proc)
            self.assertFalse(check("Sheet3'!A:G,'Sheet4'!A:G"))

    def test_strict_official_value_normalization(self):
        from core.eval.spreadsheet_official import compare_cell_value
        self.assertTrue(compare_cell_value(1.234, '1.23'))
        self.assertTrue(compare_cell_value('', None))
        self.assertFalse(compare_cell_value(' label ', 'label'))

    def test_failed_final_code_cannot_score_a_trial_workbook(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            output = root / 'run/spreadsheet'
            output.mkdir(parents=True)
            stale = output / '1_sample_output.xlsx'
            Workbook().save(stale)

            class Client:
                def execute(self, code):
                    return 'RuntimeError Traceback (most recent call last)\nRuntimeError: broken code'

            task = dict(id='sample', dataset='verified', solution='raise RuntimeError()',
                        instruction_type='Cell-Level Manipulation', answer_position='A1',
                        test_cases=[dict(input_file='initial.xlsx', output_file=stale.name,
                                         answer_file=str(root / 'golden.xlsx'))])
            result = run_solution_one_data(task, Client(), str(root / 'run'))
            self.assertEqual(result['test_case_results'], [0])
            self.assertIn('Generated Python failed', result['test_case_messages'][0])
            self.assertFalse(stale.exists())


if __name__ == '__main__':
    unittest.main()
