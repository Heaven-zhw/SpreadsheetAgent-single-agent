"""Fill appearance and full-span merge compatibility, independent of task IDs."""
import hashlib
from pathlib import Path
import sys
import tempfile
import unittest
import zipfile

import openpyxl
from openpyxl.styles import Color, PatternFill

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))
from core.eval import spreadsheet_augment as augment
from core.eval import spreadsheet_official as official
from core.eval.spreadsheet_style_compat import resolve_color, load_augment_workbook


class AugmentStyleCompatibilityTests(unittest.TestCase):
    def test_solid_background_ignored_and_visible_foreground_still_matters(self):
        a = PatternFill('solid', fgColor='FFFF0000', bgColor=Color(indexed=64))
        b = PatternFill('solid', fgColor='00FF0000', bgColor='FFC0C0C0')
        self.assertTrue(augment.compare_fill_color(a, b))
        b.fgColor = Color(rgb='FF00FF00')
        self.assertFalse(augment.compare_fill_color(a, b))

    def test_no_fill_ignores_inactive_colors(self):
        self.assertTrue(augment.compare_fill_color(PatternFill(fgColor='FF123456'),
                                                  PatternFill(bgColor='FF654321')))
        self.assertFalse(augment.compare_fill_color(PatternFill(), PatternFill('solid', fgColor='FFFFFFFF')))

    def test_patterns_compare_both_colors_and_pattern(self):
        a = PatternFill('darkGrid', fgColor='FF112233', bgColor='FF445566')
        b = PatternFill('darkGrid', fgColor='00112233', bgColor='00445566')
        self.assertTrue(augment.compare_fill_color(a, b))
        b.bgColor = 'FF000000'
        self.assertFalse(augment.compare_fill_color(a, b))
        b.bgColor = 'FF445566'; b.patternType = 'darkVertical'
        self.assertFalse(augment.compare_fill_color(a, b))

    def test_indexed_custom_palette_and_system_colors(self):
        book = openpyxl.Workbook()
        self.assertEqual(resolve_color(Color(indexed=2), book), 'FF0000')
        book._colors = ['00123456']
        self.assertEqual(resolve_color(Color(indexed=0), book), '123456')
        self.assertNotEqual(resolve_color(Color(indexed=64), book), 'C0C0C0')
        self.assertNotEqual(resolve_color(Color(indexed=64), book), resolve_color(Color(indexed=65), book))
        book.close()

    def test_theme_tint_resolves_and_small_serialization_difference_is_equal(self):
        with tempfile.TemporaryDirectory() as temporary:
            p = Path(temporary) / 'book.xlsx'
            openpyxl.Workbook().save(p)
            book = openpyxl.load_workbook(p)
            self.assertEqual(resolve_color(Color(theme=0), book), 'FFFFFF')
            self.assertEqual(resolve_color(Color(theme=1), book), '000000')
            self.assertEqual(resolve_color(Color(theme=0, tint=-0.15), book), 'D9D9D9')
            a = PatternFill('solid', fgColor=Color(theme=0, tint=-0.1499984740745262))
            b = PatternFill('solid', fgColor=Color(rgb='FFD9D9D9'))
            self.assertTrue(augment.compare_fill_color(a, b, book, book))
            book.close()

    def test_different_theme_foregrounds_do_not_compare_equal(self):
        with tempfile.TemporaryDirectory() as temporary:
            p = Path(temporary) / 'book.xlsx';openpyxl.Workbook().save(p)
            book = openpyxl.load_workbook(p)
            a, b = PatternFill('solid', fgColor=Color(theme=4)), PatternFill('solid', fgColor=Color(theme=5))
            self.assertFalse(augment.compare_fill_color(a, b, book, book))
            book.close()

    def test_full_span_merge_normalizes_without_file_or_cell_changes(self):
        for merge in ('1:4', 'B:C'):
            with self.subTest(merge=merge), tempfile.TemporaryDirectory() as temporary:
                root = Path(temporary);gold, output = root / 'gold.xlsx', root / 'out.xlsx'
                book = openpyxl.Workbook();book.active['A1'] = 'Header'
                book.active['B13'] = '50010016802654';book.save(gold);book.close()
                with zipfile.ZipFile(gold) as incoming, zipfile.ZipFile(output, 'w') as outgoing:
                    for item in incoming.infolist():
                        data = incoming.read(item.filename)
                        if item.filename == 'xl/worksheets/sheet1.xml':
                            data = data.replace(b'</sheetData>', b'</sheetData><mergeCells count="1"><mergeCell ref="'
                                                + merge.encode() + b'"/></mergeCells>')
                        outgoing.writestr(item, data)
                before = hashlib.sha256(output.read_bytes()).hexdigest()
                self.assertTrue(augment.compare_workbooks(gold, output, 'Cell', 'B13')[0])
                loaded = load_augment_workbook(output)
                self.assertEqual(loaded.active['B13'].value, '50010016802654');loaded.close()
                self.assertEqual(hashlib.sha256(output.read_bytes()).hexdigest(), before)
                self.assertFalse(official.compare_workbooks(gold, output, 'Cell', 'B13')[0])

    def test_regular_merged_cells_keep_existing_binding(self):
        with tempfile.TemporaryDirectory() as temporary:
            p = Path(temporary) / 'book.xlsx';book = openpyxl.Workbook()
            book.active.merge_cells('A1:B2');book.active['A1'] = 3;book.save(p);book.close()
            loaded = load_augment_workbook(p)
            self.assertEqual(str(next(iter(loaded.active.merged_cells.ranges))), 'A1:B2')
            self.assertEqual(loaded.active['A1'].value, 3);loaded.close()


if __name__ == '__main__':
    unittest.main()
