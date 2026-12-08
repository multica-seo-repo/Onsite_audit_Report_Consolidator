import sys
import tempfile
import unittest
from pathlib import Path
import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'scripts'))
from technical import read_technical

class TechnicalSubset(unittest.TestCase):
    def test_single_soft_check_maps_to_partial_27_1(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / '26-28 Example_technical_audit_2026-01-01.xlsx'
            book = openpyxl.Workbook()
            sheet = book.active
            sheet.title = 'Checklist'
            sheet.append(['Item No.', 'Item Name', 'Check Result', 'Findings', 'Instruction', 'check_key'])
            sheet.append(['27.1', 'Suspected soft 404', 'Pass', 'Rendered sample passed.', 'None.', 'soft'])
            book.save(path)
            checks = {}
            src = dict(file=path.name, date='2026-01-01', checks=['soft'])
            read_technical(path, src, dict(company='Example', site_hosts=['example.test']), checks, [], [])
            self.assertEqual(checks['27.1']['status'], '-')
            self.assertIn('Partial', checks['27.1']['findings'])
            with self.assertRaisesRegex(ValueError, 'mismatch'):
                read_technical(path, src, dict(company='Other'), {}, [], [])
