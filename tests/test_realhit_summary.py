"""Aggregation parity, failure denominators and safe refresh of historical results."""
import importlib.util
import json
from pathlib import Path
import sys
import tempfile
import unittest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'src'))
from core.eval.realhit import aggregate_results, build_eval_entry, is_format_valid
from reevaluate_realhit import refresh_results


def result(identity, kind, score, answer='No', error=None):
    return dict(id=identity, Question='Original question', QuestionType=kind,
                solution=answer, error=error, eval=dict(F1=score, EM=score,
                **{'ROUGE-L': score, 'SacreBLEU': score}, Model_Answer=answer))


class RealHitSummaryTests(unittest.TestCase):
    def test_overall_weights_questions_and_keeps_failed_denominator(self):
        rows = [result(1, 'Fact Checking', 100), result(2, 'Fact Checking', 0),
                result(3, 'Numerical Reasoning', 100),
                dict(id=4, QuestionType='Structure Comprehending', error='timeout', eval={})]
        scores = aggregate_results(rows)
        self.assertEqual(list(scores), ['Overall', 'Fact Checking', 'Numerical Reasoning', 'Structure Comprehending'])
        self.assertEqual(scores['Overall']['F1'], 50)
        self.assertEqual(scores['Overall']['FormatValid'], 75)
        self.assertEqual(scores['Structure Comprehending']['F1'], 0)

    def test_format_valid_is_not_label_compliance_or_correctness(self):
        self.assertTrue(is_format_valid(result(1, 'Fact Checking', 0, 'No')))
        self.assertFalse(is_format_valid(result(1, 'Fact Checking', 0, '  ')))
        self.assertFalse(is_format_valid(result(1, 'Fact Checking', 0, 'No', 'request failed')))
        self.assertFalse(is_format_valid(dict(result(1, 'Fact Checking', 100), format_valid=0)))

    def test_baseline_schema_and_aggregation_parity(self):
        path = ROOT.parent / 'table_baselines/SpreadsheetAgent/src/core/eval/realhit.py'
        spec = importlib.util.spec_from_file_location('baseline_realhit_scores', path)
        baseline = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(baseline)
        rows = [result(1, 'Fact Checking', 37.25),
                result(2, 'Numerical Reasoning', None, None, 'failed'),
                result(3, 'Structure Comprehending', 83.12)]
        self.assertEqual(aggregate_results(rows), baseline.aggregate_results(rows))
        self.assertEqual(build_eval_entry(rows[0]), baseline.build_eval_entry(rows[0]))

    def test_refresh_preserves_trace_answers_and_saved_scores(self):
        row = result(1, 'Fact Checking', 50)
        row['runs'] = [dict(messages=[dict(role='assistant', content='COMPLETE TRACE')])]
        with tempfile.TemporaryDirectory() as folder:
            p = Path(folder)
            (p / 'realhit.jsonl').write_text(json.dumps(row) + '\n')
            (p / 'config.json').write_text('HISTORICAL CODE AND MODEL VERSION')
            refresh_results(p)
            updated = json.loads((p / 'realhit.jsonl').read_text())
            self.assertEqual(updated.pop('format_valid'), 1)
            self.assertEqual(updated, row)
            self.assertEqual((p / 'config.json').read_text(), 'HISTORICAL CODE AND MODEL VERSION')
            scores = json.loads((p / 'realhit_score.json').read_text())
            self.assertEqual(scores['Overall']['F1'], 50)
            self.assertEqual(scores['Overall']['FormatValid'], 100)
            entries = json.loads((p / 'realhit_eval.json').read_text())
            self.assertEqual(entries[0]['format_valid'], 1)
            before = (p / 'realhit.jsonl').read_bytes()
            refresh_results(p)
            self.assertEqual((p / 'realhit.jsonl').read_bytes(), before)

    def test_missing_metric_refuses_to_overwrite_results(self):
        row = result(1, 'Fact Checking', 100)
        del row['eval']['ROUGE-L']
        with tempfile.TemporaryDirectory() as folder:
            p = Path(folder) / 'realhit.jsonl'
            p.write_text(json.dumps(row) + '\n')
            before = p.read_bytes()
            with self.assertRaisesRegex(ValueError, 'missing saved ROUGE-L'):
                refresh_results(p.parent)
            self.assertEqual(p.read_bytes(), before)

    def test_refresh_recomputes_stale_format_flag(self):
        row = dict(result(1, 'Fact Checking', 0, 'No'), format_valid=0)
        with tempfile.TemporaryDirectory() as folder:
            p = Path(folder) / 'realhit.jsonl'
            p.write_text(json.dumps(row) + '\n')
            refresh_results(p.parent)
            self.assertEqual(json.loads(p.read_text())['format_valid'], 1)


if __name__ == '__main__':
    unittest.main()
