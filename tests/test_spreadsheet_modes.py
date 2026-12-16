"""Workbook counterexamples for the four documented SpreadsheetBench modes."""
import json
from pathlib import Path
import shutil
import sys
import tempfile
import unittest
from unittest.mock import patch

import openpyxl
from openpyxl.styles import Font, PatternFill
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'src'))
from core.eval import spreadsheet_augment as augment
from core.eval import spreadsheet_official as official
from core.eval import spreadsheet_recalc as recalc
from reevaluate_spreadsheet import evaluate_run
from core.datasets import spreadsheet_tasks

class SavedCopyCache:
    def __init__(self, prepared=None):
        self.prepared = prepared
        self.sources = []

    def prepare(self, source):
        self.sources.append(Path(source))
        return self.prepared or Path(source)

    def prepare_copy(self, source, target):
        prepared = self.prepare(source)
        target = Path(target)
        target.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(prepared, target)
        return target


class EvaluatorTests(unittest.TestCase):
    def test_worker_reuses_office_but_recalculates_each_new_document(self):
        with tempfile.TemporaryDirectory() as temporary, recalc.FormulaCache(reuse_office=True) as cache:
            folder = Path(temporary)
            outputs = []
            for index, formula in enumerate(('=2+2', '=3+3')):
                book = openpyxl.Workbook()
                book.active['A1'] = formula
                source = folder / f'source{index}.xlsx'
                book.save(source)
                book.close()
                target = folder / 'recalc_spreadsheet' / source.name
                cache.prepare_copy(source, target)
                outputs.append(cache.office_session.process.pid)
                values = openpyxl.load_workbook(target, data_only=True)
                self.assertEqual(values.active['A1'].value, 4 if index == 0 else 6)
                values.close()
            self.assertEqual(outputs[0], outputs[1])
    def test_complete_dataset_sizes_and_no_id_specific_metadata_fixes(self):
        data = Path(__file__).resolve().parents[1] / 'src/data'
        for name, count, sheets in [('spreadsheet', 912, 351), ('verified', 400, 125)]:
            tasks = spreadsheet_tasks(name)
            self.assertEqual(len(tasks), count)
            self.assertEqual(sum('Sheet' in t['instruction_type'] for t in tasks), sheets)
            self.assertEqual({len(t['test_cases']) for t in tasks}, {3 if name == 'spreadsheet' else 1})
            metadata = json.loads((data / ('spreadsheet.json' if name == 'spreadsheet' else 'spreadsheet_400.json')).read_text())
            originals = {str(t['id']): t for t in metadata}
            for task in tasks:
                for key in ('instruction', 'answer_position', 'answer_sheet'):
                    self.assertEqual(task.get(key), originals[str(task['id'])].get(key))
            if name == 'verified':
                self.assertTrue({'56225', '56274'} <= {str(t['id']) for t in tasks})
            else:
                missing = [(str(t['id']), i) for t in tasks for i, c in enumerate(t['test_cases'], 1)
                           if not (Path(t['real_dir']) / c['input_file']).is_file()]
                self.assertEqual(set(missing), {('43026', 2), ('43026', 3), ('46444', 2),
                                               ('46444', 3), ('4714', 2), ('4714', 3), ('52964', 3)})

    def test_read_only_cli_routes_all_modes_and_preserves_other_scores(self):
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            data, run = root / 'data', root / 'run'
            case = data / 'spreadsheet_400/sample'
            case.mkdir(parents=True)
            book = openpyxl.Workbook()
            book.active['A1'] = 4
            book.save(case / '1_sample_init.xlsx')
            book.save(case / '1_sample_golden.xlsx')
            book.active['A1'] = '=2+2'
            (run / 'spreadsheet').mkdir(parents=True)
            source = run / 'spreadsheet/1_sample_output.xlsx'
            book.save(source)
            book.close()
            (data / 'spreadsheet_400.json').write_text(json.dumps([
                dict(id='sample', spreadsheet_path='spreadsheet/sample', instruction_type='Cell',
                     answer_position='A1', exclude='release note must not exclude')]))
            (run / 'spreadsheet.jsonl').write_text('Historical trace without a solution field\n')
            old = {p: recalc.sha256(p) for p in (source, case / '1_sample_golden.xlsx', run / 'spreadsheet.jsonl')}
            with patch('requests.post', side_effect=AssertionError('Read-only scoring called a model')):
                scores = evaluate_run(run, 'verified', ('augment', 'official', 'aug_recalc', 'offic_recalc'),
                                      data_root=data, workers=2)
            self.assertEqual(scores['augment']['hard_all'], 0)
            self.assertEqual(scores['official']['hard_all'], 0)
            self.assertEqual(scores['aug_recalc']['hard_all'], 1)
            self.assertEqual(scores['offic_recalc']['hard_all'], 1)
            for path, digest in old.items():
                self.assertEqual(recalc.sha256(path), digest)
            snapshot = run / 'recalc_spreadsheet/1_sample_output.xlsx'
            self.assertTrue(snapshot.is_file())
            self.assertEqual({p.name for p in snapshot.parent.iterdir()}, {snapshot.name})
            official_hash = recalc.sha256(run / 'spreadsheet_accuracy_official.json')
            evaluate_run(run, 'verified', ('augment',), data_root=data, workers=1, overwrite=True)
            self.assertEqual(recalc.sha256(run / 'spreadsheet_accuracy_official.json'), official_hash)
            self.assertFalse(list(run.glob('*manifest*')))
            self.assertFalse(list(run.glob('*cache*.json')))
    def setUp(self):
        self.folder = tempfile.TemporaryDirectory(prefix='augment_recalc_test_')
        self.root = Path(self.folder.name)
        self.gold = self.root / 'gold.xlsx'
        self.output = self.root / 'output.xlsx'

    def tearDown(self):
        self.folder.cleanup()

    def write(self, path, sheets):
        book = openpyxl.Workbook()
        book.remove(book.active)
        for name, cells in sheets.items():
            ws = book.create_sheet(name)
            for coordinate, value in cells.items():
                ws[coordinate] = value
        book.save(path)
        book.close()

    def compare_pair(self, position, answer_sheet='', output=None):
        output = output or self.output
        direct = augment.compare_workbooks(str(self.gold), str(output), 'Cell', position, answer_sheet)
        cache = SavedCopyCache()
        prepared = recalc.compare_workbooks(self.gold, output, 'Cell', position, answer_sheet, cache=cache)
        self.assertEqual(direct, prepared)
        self.assertNotIn(self.gold, cache.sources)
        return direct

    def test_offic_recalc_preserves_official_rules(self):
        cases = [
            ({'Sheet1': {'A1': ' A '}}, {'Sheet1': {'A1': 'A'}}, 'A1', ''),
            ({'First': {'A1': 1}, 'LISTS': {'A1': 2}},
             {'First': {'A1': 1}, 'LISTS': {'A1': 999}}, 'A1', 'LISTS'),
            ({'Sheet1': {'A1': 1}}, {'Sheet1': {'A1': 1}}, 'Sheet1!A:G', ''),
            ({'b2b, sez, de': {'A1': 1}}, {'b2b, sez, de': {'A1': 1}}, "'b2b, sez, de'!A1", ''),
            ({'Sheet1': {'BD2': 1}}, {'Sheet1': {'BD2': 999}}, 'Sheet1!BD2:308', ''),
            ({'Sheet1': {'A1': 1}, 'Last': {'A1': 2}},
             {'Sheet1': {'A1': 999}, 'Last': {'A1': 2}}, 'Sheet1!A1,Last!A1', ''),
        ]
        for gold, output, position, answer_sheet in cases:
            with self.subTest(position=position, answer_sheet=answer_sheet):
                self.write(self.gold, gold)
                self.write(self.output, output)
                expected = official.compare_workbooks(str(self.gold), str(self.output), 'Cell', position)
                actual = recalc.compare_workbooks(self.gold, self.output, 'Cell', position, answer_sheet,
                                                  cache=SavedCopyCache(), eval_version='offic_recalc')
                self.assertEqual(actual, expected)

    def test_offic_recalc_ignores_cf_colors(self):
        self.write(self.gold, {'Sheet1': {'A1': 1}})
        source = self.root / 'CF_output.xlsx'
        self.write(source, {'Sheet1': {'A1': 1}})
        book = openpyxl.load_workbook(self.gold)
        book.active['A1'].fill = PatternFill(fill_type='solid', fgColor='FFFF0000')
        book.save(self.gold)
        book.close()
        for mode, expected in [('aug_recalc', False), ('offic_recalc', True)]:
            result = recalc.compare_workbooks(self.gold, source, 'Cell', 'A1', cache=SavedCopyCache(), eval_version=mode)
            self.assertEqual(result[0], expected)

    def test_all_regions_and_sheets_participate(self):
        self.write(self.gold, {'First': {'A1': 1}, 'Second': {'B2': 2}, 'Last': {'C3': 3}})
        for wrong_sheet, coordinate in [('First', 'A1'), ('Second', 'B2')]:
            with self.subTest(wrong_sheet=wrong_sheet):
                values = {'First': {'A1': 1}, 'Second': {'B2': 2}, 'Last': {'C3': 3}}
                values[wrong_sheet][coordinate] = 99
                self.write(self.output, values)
                self.assertFalse(self.compare_pair('First!A1,Second!B2,Last!C3')[0])

    def test_answer_sheet_and_text_strip(self):
        self.write(self.gold, {'First': {'A1': 1}, 'LISTS': {'A1': ' A '}})
        self.write(self.output, {'First': {'A1': 999}, 'LISTS': {'A1': 'A'}})
        self.assertTrue(self.compare_pair('A1', 'LISTS')[0])
        self.assertFalse(official.compare_workbooks(str(self.gold), str(self.output), 'Cell', 'A1')[0])

    def test_commas_columns_rows_and_extra_output(self):
        self.write(self.gold, {'b2b, sez, de': {'A1': 1, 'G2': 2}})
        self.write(self.output, {'b2b, sez, de': {'A1': 1, 'G2': 2}})
        for position in ["'b2b, sez, de'!A:G", "'b2b, sez, de'!1:2", "'b2b, sez, de'!$A$1:$G$2"]:
            with self.subTest(position=position):
                self.assertTrue(self.compare_pair(position)[0])
        self.write(self.output, {'b2b, sez, de': {'A1': 1, 'G2': 2, 'A3': 99}})
        self.assertFalse(self.compare_pair("'b2b, sez, de'!A:G")[0])

    def test_bad_reference_is_not_silently_corrected_by_recalc(self):
        self.write(self.gold, {'Sheet1': {'BD2': 1}})
        self.write(self.output, {'Sheet1': {'BD2': 1}})
        self.assertFalse(self.compare_pair("'Sheet1'!BD2:308")[0])

    def test_existing_whitespace_name_boundary_is_shared(self):
        self.write(self.gold, {'HR ': {'A1': 1}})
        self.write(self.output, {'HR ': {'A1': 1}})
        self.assertFalse(self.compare_pair("'HR '!A1")[0])
        self.assertTrue(self.compare_pair('A1')[0])

    def test_missing_golden_and_error_values_use_augment_rules(self):
        for value in [None, '#VALUE!']:
            with self.subTest(value=value):
                self.write(self.gold, {'Sheet1': {'A1': value}})
                self.write(self.output, {'Sheet1': {'A1': value}})
                self.assertTrue(self.compare_pair('A1')[0])

    def test_missing_output_uses_same_failure_rule(self):
        self.write(self.gold, {'Sheet1': {'A1': 1}})
        self.assertFalse(self.compare_pair('A1')[0])

    def test_cf_decision_follows_original_path_even_in_cache(self):
        self.write(self.gold, {'Sheet1': {'A1': 1}})
        source = self.root / 'CF_output.xlsx'
        self.write(source, {'Sheet1': {'A1': 1}})
        book = openpyxl.load_workbook(self.gold)
        book.active['A1'].fill = PatternFill(fill_type='solid', fgColor='FFFF0000')
        book.save(self.gold)
        book.close()
        cached = self.root / 'hash_workbook.xlsx'
        shutil.copy2(source, cached)
        self.assertTrue(augment.compare_workbooks(str(self.gold), str(cached), 'Cell', 'A1')[0])
        result = recalc.compare_workbooks(self.gold, source, 'Cell', 'A1', cache=SavedCopyCache(cached))
        self.assertFalse(result[0])
        self.assertIn('Fill color', result[1])

    def test_cf_font_rule_and_non_cf_ignores_color(self):
        self.write(self.gold, {'Sheet1': {'A1': 1}})
        book = openpyxl.load_workbook(self.gold)
        book.active['A1'].font = Font(color='FFFF0000')
        book.save(self.gold)
        book.close()
        self.write(self.output, {'Sheet1': {'A1': 1}})
        self.assertTrue(self.compare_pair('A1')[0])
        source = self.root / 'CF_output.xlsx'
        shutil.copy2(self.output, source)
        self.assertFalse(self.compare_pair('A1', output=source)[0])

    def test_real_office_recalculates_only_output(self):
        self.write(self.gold, {'Sheet1': {'A1': 4}})
        self.write(self.output, {'Sheet1': {'A1': '=2+2'}})
        originals = {path: recalc.sha256(path) for path in [self.gold, self.output]}
        self.assertFalse(augment.compare_workbooks(str(self.gold), str(self.output), 'Cell', 'A1')[0])
        scored = self.root / 'recalc_spreadsheet/output.xlsx'
        with recalc.FormulaCache() as cache:
            result = recalc.compare_workbooks(self.gold, self.output, 'Cell', 'A1', cache=cache, output_copy=scored)
            self.assertTrue(result[0], result)
            direct = augment.compare_workbooks(str(self.gold), str(scored), 'Cell', 'A1')
            self.assertEqual(result, direct)
            temporary_cache = cache.root
        self.assertFalse(temporary_cache.exists())
        for path, digest in originals.items():
            self.assertEqual(recalc.sha256(path), digest)

    def test_shared_snapshot_reused_and_invalidated_when_source_changes(self):
        self.write(self.gold, {'Sheet1': {'A1': 4}})
        self.write(self.output, {'Sheet1': {'A1': '=2+2'}})
        scored = self.root / 'recalc_spreadsheet/output.xlsx'
        with recalc.FormulaCache() as cache, patch.object(cache, 'prepare', wraps=cache.prepare) as prepare:
            for mode in ['aug_recalc', 'offic_recalc']:
                self.assertTrue(recalc.compare_workbooks(self.gold, self.output, 'Cell', 'A1', cache=cache,
                                                       output_copy=scored, eval_version=mode)[0])
            self.assertEqual(prepare.call_count, 1)
            digest = recalc.sha256(scored)
            # A different prediction must invalidate the shared snapshot.
            self.write(self.output, {'Sheet1': {'A1': 5}})
            self.assertFalse(recalc.compare_workbooks(self.gold, self.output, 'Cell', 'A1', cache=cache,
                                                     output_copy=scored, eval_version='offic_recalc')[0])
            self.assertEqual(prepare.call_count, 2)
            self.assertNotEqual(recalc.sha256(scored), digest)
            self.assertFalse((self.root / 'spreadsheet_recalc_cache.json').exists())

