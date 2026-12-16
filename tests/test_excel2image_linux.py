"""Linux renderer compatibility with the agent's qualified Excel references."""
import base64
import io
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))
from core import excel2image_linux as renderer


class LinuxScreenshotTests(unittest.TestCase):
    def test_qualified_ranges_preserve_exact_sheet_names_and_coordinates(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / 'input.xlsx'
            book = Workbook()
            for index, name in enumerate(("Sub CO's", 'HR ', 'A!B', '中文, Ω')):
                sheet = book.active if index == 0 else book.create_sheet()
                sheet.title = name
                sheet['D5'] = 'label'
                qualified = "'" + name.replace("'", "''") + "'!$B$2:$D$5"
                book.save(path)
                self.assertEqual(renderer._resolve_selection(path, name, qualified),
                                 (name, '$B$2:$D$5'))
                self.assertEqual(renderer._resolve_selection(path, None, qualified),
                                 (name, '$B$2:$D$5'))
            book.close()
            with self.assertRaisesRegex(ValueError, 'different worksheets'):
                renderer._resolve_selection(path, 'HR ', "'Sub CO''s'!A1:B2")
            for invalid in ('A:B', '1:3', 'A0:B3', 'B2:A1', 'A1:XFE2'):
                with self.subTest(invalid=invalid), self.assertRaises(ValueError):
                    renderer._resolve_selection(path, 'HR ', invalid)

    def test_selected_region_retains_values_merges_and_basic_formatting(self):
        with tempfile.TemporaryDirectory() as folder:
            source, selected = Path(folder) / 'input.xlsx', Path(folder) / 'selected.xlsx'
            book = Workbook()
            sheet = book.active
            sheet['C4'] = 'Group'
            sheet.merge_cells('C4:D4')
            sheet['C5'] = 3.14
            sheet['C5'].number_format = '0.00%'
            sheet['C5'].font = Font(bold=True, color='FF0000')
            sheet['C5'].fill = PatternFill('solid', fgColor='FFFF00')
            sheet.column_dimensions['C'].width = 24
            sheet.row_dimensions[5].height = 32
            book.save(source)
            book.close()
            renderer._copy_range_to_workbook(source, 'Sheet', 'C4:D5', selected)
            cropped = load_workbook(selected)
            try:
                sheet = cropped.active
                self.assertEqual(sheet['A1'].value, 'Group')
                self.assertEqual(sheet['A2'].value, 3.14)
                self.assertEqual(str(next(iter(sheet.merged_cells.ranges))), 'A1:B1')
                self.assertEqual(sheet['A2'].number_format, '0.00%')
                self.assertTrue(sheet['A2'].font.bold)
                self.assertEqual(sheet['A2'].fill.fgColor.rgb, '00FFFF00')
                self.assertEqual(sheet.column_dimensions['A'].width, 24)
                self.assertEqual(sheet.row_dimensions[2].height, 32)
            finally:
                cropped.close()

    def test_http_protocol_returns_base64_and_passes_configured_dpi(self):
        client = renderer.create_app(dpi=144).test_client()
        self.assertEqual(client.get('/healthz').json, {'status': 'ok'})
        self.assertEqual(client.post('/excel2img').status_code, 400)
        encoded = base64.b64encode(b'png-content').decode()
        with patch.object(renderer, 'convert_excel_to_base64', return_value=encoded) as convert:
            response = client.post('/excel2img', data={
                'file': (io.BytesIO(b'workbook'), 'input.xlsx'),
                'page': "Sub CO's", '_range': "'Sub CO''s'!B2:E8"})
        self.assertEqual(response.status_code, 200)
        self.assertEqual(response.json, {'image_base64': encoded})
        self.assertEqual(convert.call_args.kwargs['cell_range'], "'Sub CO''s'!B2:E8")
        self.assertEqual(convert.call_args.kwargs['dpi'], 144)


if __name__ == '__main__':
    unittest.main()
