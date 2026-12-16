"""Original inputs and final outputs are used through Docker mount mappings."""
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))
from core.solver.spreadsheet import SpreadSheetSolver


class DirectMountTests(unittest.TestCase):
    def test_submission_and_all_cases_use_originals_and_write_final_workbooks(self):
        for dataset, count, ending, mode in [(d, c, e, m) for d, c, e in
                (('spreadsheet', 3, 'input'), ('verified', 1, 'init'))
                for m in ('augment', 'official', 'aug_recalc', 'offic_recalc')]:
            with self.subTest(dataset=dataset, mode=mode), tempfile.TemporaryDirectory() as temporary:
                root = Path(temporary)
                source = root / 'data' / dataset / 'sample'
                source.mkdir(parents=True)
                cases = []
                for index in range(1, count + 1):
                    input_name = f'{index}_sample_{ending}.xlsx'
                    reference = source / f'{index}_sample_answer.xlsx'
                    book = Workbook()
                    book.active['A1'] = index * 7
                    book.save(source / input_name)
                    book.active['A1'] = index * 14
                    book.save(reference)
                    book.close()
                    cases.append(dict(input_file=input_name, answer_file=str(reference),
                                      output_file=f'{index}_sample_output.xlsx'))
                before = {p.name: p.read_bytes() for p in source.iterdir()}
                solver = SpreadSheetSolver(suffix='direct-mount-test', eval_version=mode)
                solver.out = root / 'outs' / 'run'
                output_dir = solver.out / 'spreadsheet'
                expected_mounts = {str(source): '/mnt/data/input', str(output_dir): '/mnt/data/output'}
                program = (
                    'import openpyxl\n'
                    f'book = openpyxl.load_workbook("/mnt/data/input/{cases[0]["input_file"]}")\n'
                    'book.active["A1"] = book.active["A1"].value * 2\n'
                    'book.save("/mnt/data/output/1_sample_output.xlsx")\n'
                    'book.close()\n'
                )
                executions = []

                class Kernel:
                    def __init__(self, url, mounts):
                        self.mounts = mounts

                    def execute(self, code):
                        executions.append(dict(self.mounts))
                        # Execute a fixed local fixture program with the same path mapping.
                        for host, container in self.mounts.items():
                            code = code.replace(container + '/', host + '/')
                        exec(code, {})
                        return 'completed'

                def converse(prompt, mounts, messages, events, trace, submit, **kwargs):
                    self.assertEqual(mounts, expected_mounts)
                    self.assertIn(f'/mnt/data/input/{cases[0]["input_file"]}', prompt)
                    # Same directory is used for a submission trial and formal execution.
                    submit(program)
                    self.assertTrue((output_dir / cases[0]['output_file']).is_file())
                    return program

                task = dict(id='sample', dataset=dataset, real_dir=str(source),
                            input_file=cases[0]['input_file'], output_file=cases[0]['output_file'],
                            test_cases=cases, instruction='Double A1',
                            instruction_type='Cell-Level Manipulation', answer_position='A1')
                with patch.object(solver.agent, 'run', side_effect=converse), \
                        patch('core.solver.spreadsheet.ClientJupyterKernel', Kernel), \
                        patch('core.client.ClientJupyterKernel', Kernel):
                    result = solver(task)
                self.assertIsNone(result['error'], result['error'])
                self.assertEqual(result['test_case_results'], [1] * count)
                self.assertEqual(len(executions), count + 1)
                self.assertTrue(all(m == expected_mounts for m in executions))
                self.assertEqual({p.name: p.read_bytes() for p in source.iterdir()}, before)
                expected = {'spreadsheet', 'recalc_spreadsheet'} if mode.endswith('recalc') else {'spreadsheet'}
                self.assertEqual({p.name for p in solver.out.iterdir()}, expected)
                self.assertEqual(len(list(output_dir.glob('*.xlsx'))), count)
                for index, case in enumerate(cases, 1):
                    book = load_workbook(output_dir / case['output_file'])
                    self.assertEqual(book.active['A1'].value, index * 14)
                    book.close()


if __name__ == '__main__':
    unittest.main()
