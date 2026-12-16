"""Data fidelity, formula-score parity and final-response failure handling."""
import ast
import hashlib
import json
from pathlib import Path
import re
import sys
import tempfile
import unittest
from typing import Any, Dict, List
from unittest.mock import patch

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'src'))
from core.nl2formula import DEFAULT_DATA, prepare_table, read_structure, read_tasks
from core.eval.nl2formula import FormulaExecutor, ExecutionStatus, score_formula
from core.solver.nl2formula import NL2FormulaSolver
from nl2formula import is_complete


class NL2FormulaTests(unittest.TestCase):
    def test_real_source_and_input_only_fidelity(self):
        before = hashlib.sha256(DEFAULT_DATA.read_bytes()).hexdigest()
        task, = read_tasks(task_ids=['t00000_q000'])
        raw = json.loads(DEFAULT_DATA.read_text())[0]
        self.assertEqual(task['Table'], raw['Table'])
        self.assertEqual(task['Question'], raw['t5Formulas'][0]['Question'])
        with tempfile.TemporaryDirectory() as tmp:
            view = prepare_table(task, tmp)
            folder = Path(view['real_dir'])
            payload = json.loads((folder / 'raw_table.json').read_text())
            self.assertEqual(set(payload), {'TableName', 'Table'})
            self.assertEqual(payload['Table'], task['Table'])
            self.assertEqual((folder / 'raw_table.json').stat().st_mode & 0o444, 0o444)
            book = load_workbook(folder / 'table.xlsx')
            actual = [[c.value if c.value is not None else '' for c in row]
                      for row in book.active]
            book.close()
            self.assertEqual(actual, task['Table'])
            self.assertEqual({p.name for p in folder.iterdir()}, {'raw_table.json', 'table.xlsx'})
        self.assertEqual(hashlib.sha256(DEFAULT_DATA.read_bytes()).hexdigest(), before)

    def test_literal_string_cells_and_display_coordinates(self):
        task = dict(table_id='t', TableName='unchanged', Table=[
            ['0', 'A', 'B'], ['1', ' label ', 'value'],
            ['2', '=1+1', '001.00'], ['3', '', '  x  ']])
        with tempfile.TemporaryDirectory() as tmp:
            view = prepare_table(task, tmp)
            book = load_workbook(Path(view['real_dir']) / 'table.xlsx')
            self.assertEqual(book.active['B3'].value, '=1+1')
            self.assertEqual(book.active['B3'].data_type, 's')
            self.assertEqual(book.active['C3'].value, '001.00')
            self.assertEqual(book.active['C4'].value, '  x  ')
            book.close()

    def test_metrics_match_official_evaluator(self):
        # Execute only the pure scoring functions from the unchanged upstream file;
        # avoid importing its unrelated torch/model-loading dependencies.
        path = ROOT / 'src/core/eval/formulaspin_reference/evaluate.py'
        tree = ast.parse(path.read_text())
        names = {'extract_formula_sketch', 'normalize_references', 'compute_metrics'}
        tree.body = [node for node in tree.body if isinstance(node, ast.FunctionDef)
                     and node.name in names]
        scope = dict(re=re, Any=Any, Dict=Dict, List=List,
                     FormulaExecutor=FormulaExecutor, ExecutionStatus=ExecutionStatus)
        exec(compile(tree, str(path), 'exec'), scope)
        task, = read_tasks(task_ids=['t00000_q000'])
        predictions = [task['Formula'], task['Formula2'], '5', 'NO_SUCH_FUNCTION(A1)']
        refs = [task['Formula'], task['Formula2']]
        for pred in predictions:
            with self.subTest(pred=pred):
                actual = score_formula(pred, task)
                expected = scope['compute_metrics']([pred], [refs], [task['Table']], FormulaExecutor())
                for key in ('exact_match', 'execution_accuracy', 'execution_success_rate', 'sketch_match'):
                    self.assertEqual(actual[key], expected[key])
        self.assertEqual(score_formula(task['Formula2'], task)['prediction_value'], 5)
        self.assertEqual(score_formula('5', task)['exact_match'], 0)

    def test_tools_not_ground_truth_and_truncation_not_success(self):
        task, = read_tasks(task_ids=['t00000_q000'])
        with tempfile.TemporaryDirectory() as tmp:
            task.update(prepare_table(task, tmp))
            cache = Path(task['real_dir']) / 'table_Table_unit.json'
            cache.write_text(json.dumps(dict(messages=[dict(role='assistant', content='structure')],
                                            structure='structure', error=None)))
            solver = NL2FormulaSolver('unused', 'unused', 'unit')
            with patch('core.solver.nl2formula.tool_call_resp') as loop, \
                    patch('core.solver.nl2formula.model_resp', return_value=dict(
                        finish_reason='length', message=dict(role='assistant', content='MIN('))):
                result = solver(task)
                self.assertFalse(is_complete(result))
                self.assertIn('Incomplete final response', result['error'])
                prompt = loop.call_args.args[2][0]['content']
                self.assertIn(task['Question'], prompt)
                self.assertIn(json.dumps(task['Table'], ensure_ascii=False), prompt)
                self.assertNotIn(task['Formula2'], prompt)
            cache.write_text(json.dumps(dict(messages=[dict(role='tool', content='raw output')],
                                            structure='raw output', error=None)))
            with self.assertRaises(ValueError):
                read_structure(task['real_dir'], 'unit')


if __name__ == '__main__':
    unittest.main()
