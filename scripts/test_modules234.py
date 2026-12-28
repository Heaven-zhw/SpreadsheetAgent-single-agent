"""Focused tests for candidate grounding, soft ECV, and output audit."""
import io
import json
import sys
import tempfile
import unittest
from contextlib import redirect_stdout
from pathlib import Path
from zipfile import ZipFile
from xml.etree import ElementTree

from openpyxl import Workbook, load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))
from core import utils
from core.ecv import binding_access_report, binding_result_report, collect_binding_access
from core.output_audit import audit_output
from core.sheet_ground import inject_grounding
from core.solver.single_agent import feature_options


class Module234Tests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.path = Path(self.tmp.name) / 'input.xlsx'
        book = Workbook()
        sheet = book.active
        sheet['A1'], sheet['B1'], sheet['C1'] = 'Label', 'First', 'Second'
        for row, values in enumerate((('a', 1, 10), ('b', 2, 20), ('c', 3, 30)), 2):
            for col, value in enumerate(values, 1):
                sheet.cell(row, col).value = value
        book.save(self.path)
        self.mounts = {self.tmp.name: '/mnt/data/input'}
        self.registry = {}

    def _candidate(self, query='First'):
        result = utils.probe_region(dict(question='find', path='/mnt/data/input/input.xlsx',
                                         sheet_name='Sheet', query=query),
                                    mount_dir=self.mounts, grounding_mode='candidate',
                                    candidate_registry=self.registry)
        payload = json.loads(result['content'])
        return payload, next(item for item in payload['candidate_bindings']
                             if item['header_cell'] == ('B1' if query == 'First' else 'C1'))

    def _select(self, candidate):
        result = utils.select_binding(dict(question='select', path='/mnt/data/input/input.xlsx',
                                           sheet_name='Sheet', candidate_id=candidate['candidate_id']),
                                      mount_dir=self.mounts, grounding_mode='candidate',
                                      candidate_registry=self.registry)
        payload = json.loads(result['content'])
        binding = dict(self.registry[payload['candidate_ids'][0]])
        binding['binding_id'] = f"{binding['sheet']}!{binding['header_cell']}"
        binding['candidate_mode'] = True
        binding['path'] = str(self.path)
        return binding

    def test_candidate_id_registers_and_records_keep_excel_rows_aligned(self):
        payload, first = self._candidate()
        self.assertIn('candidate_id', first)
        self.assertIn('data_range', first)
        binding_a = self._select(first)
        _, second = self._candidate('Second')
        binding_b = self._select(second)
        code = inject_grounding(
            "print(context.records(['Sheet!B1', 'Sheet!C1']))", 'candidate',
            [binding_a, binding_b]).replace('/mnt/data/input', self.tmp.name)
        with redirect_stdout(io.StringIO()) as stream:
            exec(code, {})
        output = stream.getvalue()
        self.assertIn("'excel_row': 2", output)
        self.assertIn("'Sheet!B1': 1", output)
        self.assertIn("'Sheet!C1': 10", output)

    def test_candidate_binding_reads_exact_coordinates_in_a_fresh_kernel(self):
        _, candidate = self._candidate()
        binding = self._select(candidate)
        code = inject_grounding("print(context.values('Sheet!B1'))", 'candidate', [binding])
        with redirect_stdout(io.StringIO()) as stream:
            exec(code, {})
        self.assertIn('[1, 2, 3]', stream.getvalue())

    def test_candidate_selection_failure_can_fall_back_without_binding(self):
        with self.assertRaises(ValueError):
            utils.select_binding(dict(question='select', path='/mnt/data/input/input.xlsx',
                                      sheet_name='Sheet', candidate_id='missing'),
                                 mount_dir=self.mounts, grounding_mode='candidate',
                                 candidate_registry=self.registry)

    def test_ecv_without_binding_is_not_applicable_and_mismatch_is_soft_warning(self):
        self.assertEqual(binding_access_report([], [], 'trial')['status'], 'not_applicable')
        binding = dict(binding_id='Sheet!B1', candidate_id='candidate_B1', data_range='B2:B4',
                       record_count=3, excel_rows=[2, 3, 4])
        events = [dict(kind='binding_access', stage='trial', binding_id='Sheet!B1',
                       candidate_id='candidate_B1', data_range='B2:B4', record_count=3,
                       excel_rows=[2, 3, 4]),
                  dict(kind='binding_result', stage='trial', binding_ids=['Sheet!B1'],
                       operation='sum', claimed=1, expected=6, status='mismatch')]
        report = binding_result_report(events, [binding], 'trial')
        self.assertFalse(report['errors'])
        self.assertEqual(report['warnings'][0]['type'], 'binding_result_mismatch')

    def test_simple_recalculation_and_complex_filter_are_distinguished(self):
        binding = self._select(self._candidate()[1])
        code = inject_grounding(
            "x = sum(context.values('Sheet!B1')); context.report_result(x, 'sum', 'Sheet!B1')",
            'candidate', [binding]).replace('/mnt/data/input', self.tmp.name)
        events = []
        with redirect_stdout(io.StringIO()) as stream:
            exec(code, {})
        collect_binding_access(stream.getvalue(), events, 'exploration')
        self.assertEqual(events[-1]['status'], 'ok')
        binding['exclude_labels'] = ['c']
        code = inject_grounding(
            "context.report_result(3, 'sum', 'Sheet!B1')", 'candidate', [binding]).replace(
                '/mnt/data/input', self.tmp.name)
        events = []
        with redirect_stdout(io.StringIO()) as stream:
            exec(code, {})
        collect_binding_access(stream.getvalue(), events, 'exploration')
        self.assertEqual(events[-1]['status'], 'unverified')

    def test_output_audit_is_independent_and_text_has_no_question_type_input(self):
        output = Path(self.tmp.name) / 'output.xlsx'
        book = load_workbook(self.path)
        book.active['B2'] = 99
        book.save(output)
        report = audit_output(self.path, output, answer_position='B2', answer_sheet='Sheet')
        self.assertEqual(report['errors'], [])
        self.assertEqual(audit_output(answer='[Final Answer]: 7')['status'], 'ok')
        self.assertEqual(audit_output(answer='')['errors'], ['empty_answer'])

    def test_output_audit_accepts_comma_separated_target_sheet_names(self):
        output = Path(self.tmp.name) / 'multi.xlsx'
        book = load_workbook(self.path)
        book.create_sheet('Existing Task')
        book.active['B2'] = 99
        book.save(output)
        report = audit_output(self.path, output, answer_position='B2',
                              answer_sheet='Sheet,Existing Task')
        self.assertNotIn('wrong_region', report['errors'])

    def test_output_audit_without_separate_sheet_field(self):
        output = self.path.with_name('output.xlsx')
        book = load_workbook(self.path)
        book.create_sheet('Another')
        book.save(self.path)
        for sheet, region in [('Sheet', 'B2'), ('Another', "'Another'!B2")]:
            with self.subTest(region=region):
                book = load_workbook(self.path)
                book[sheet]['B2'] = 42
                book.save(output)
                report = audit_output(self.path, output, answer_position=region)
                self.assertEqual(report['errors'], [])
                self.assertEqual(report['changed_inside'], 1)
                wrong = audit_output(self.path, output, answer_position='C4')
                self.assertIn('wrong_region', wrong['errors'])
                uncertain = audit_output(self.path, output, answer_position='?')
                self.assertIn('unresolved_region', uncertain['warnings'])
                self.assertEqual(uncertain['errors'], [])
                missing = audit_output(self.path, output, answer_position='C4', answer_sheet='Unknown')
                self.assertIn('missing_target_sheet', missing['warnings'])
                self.assertEqual(missing['errors'], [])

    def test_cached_error_is_not_a_new_error(self):
        # openpyxl writes formulas without caches. Add an Excel error cache to the fixture.
        book = load_workbook(self.path)
        book.active['C3'] = '=1/0'
        raw = self.path.with_name('raw.xlsx')
        book.save(raw)
        ns = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
        with ZipFile(raw) as source, ZipFile(self.path, 'w') as target:
            for name in source.namelist():
                data = source.read(name)
                if name == 'xl/worksheets/sheet1.xml':
                    root = ElementTree.fromstring(data)
                    cell = root.find(f".//{ns}c[@r='C3']")
                    cell.set('t', 'e')
                    cell.find(ns + 'v').text = '#DIV/0!'
                    data = ElementTree.tostring(root)
                target.writestr(name, data)
        output = self.path.with_name('output.xlsx')
        book = load_workbook(self.path, data_only=True)
        book.active['B2'] = 42
        book.save(output)
        report = audit_output(self.path, output, answer_position='B2')
        self.assertEqual(report['errors'], [])
        self.assertIn('existing_cached_error', report['warnings'])
        book.active['C3'] = '#REF!'
        book.save(output)
        self.assertEqual(audit_output(self.path, output, answer_position='B2')['new_errors'], ['Sheet!C3'])

    def test_relocated_error_and_new_duplicate(self):
        output = self.path.with_name('output.xlsx')
        book = load_workbook(self.path)
        book.active['B4'] = '#N/A'
        book.save(self.path)
        book.active.delete_rows(2)
        book.save(output)
        report = audit_output(self.path, output, answer_position='A2:C4')
        self.assertEqual(report['errors'], [])
        self.assertIn('relocated_existing_error', report['warnings'])
        book.active.append(['c', '#N/A', 30])
        book.save(output)
        report = audit_output(self.path, output, answer_position='A2:C4')
        self.assertIn('new_excel_error', report['errors'])
        self.assertEqual(len(report['new_errors']), 1)

    def test_ecv_switch_is_not_changed_by_dataset_or_output_audit_switch(self):
        class Args:
            grounding_mode = 'off'
            enable_region_probe = False
            enable_execution_verification = True
            strict_execution_verification = False
            enable_output_audit = False

        enabled = feature_options(Args(), 'realhit_complex_800')
        self.assertTrue(enabled['enable_execution_verification'])
        self.assertFalse(enabled['enable_output_audit'])
        Args.enable_execution_verification = False
        Args.enable_output_audit = True
        disabled = feature_options(Args(), 'spreadsheet_400_complex')
        self.assertFalse(disabled['enable_execution_verification'])
        self.assertTrue(disabled['enable_output_audit'])


if __name__ == '__main__':
    unittest.main()
