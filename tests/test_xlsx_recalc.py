import unittest
import sys
import os
from unittest.mock import patch, MagicMock
import openpyxl

# Add repo root to path
sys.path.append(os.getcwd())

from skills.xlsx.recalc import recalc

class TestXlsxRecalc(unittest.TestCase):
    def setUp(self):
        self.test_filename = "test_recalc_verification.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Sheet1"

        # Row 1: Formula, Error string
        ws.append(["=SUM(1,2)", "#DIV/0!"])

        # Row 2: Value, Value
        ws.append([10, 20])

        # Row 3: Formula, Error string
        ws.append(["=1/0", "#N/A"])

        wb.save(self.test_filename)

    def tearDown(self):
        if os.path.exists(self.test_filename):
            os.remove(self.test_filename)

    @patch('skills.xlsx.recalc.subprocess.run')
    @patch('skills.xlsx.recalc.setup_libreoffice_macro')
    def test_recalc_parsing(self, mock_setup, mock_run):
        # Mock setup to return True
        mock_setup.return_value = True

        # Mock subprocess to return success (returncode 0)
        # We simulate that LibreOffice ran, but we rely on the file we created in setUp
        mock_run.return_value = MagicMock(returncode=0, stderr="")

        # Run recalc
        result = recalc(self.test_filename, timeout=10)

        print("Result:", result)

        # Expect:
        # Formulas: A1 ("=SUM(1,2)"), A3 ("=1/0") -> Total 2
        # Errors: B1 ("#DIV/0!"), B3 ("#N/A") -> Total 2

        self.assertEqual(result['total_formulas'], 2, "Formula count mismatch")
        self.assertEqual(result['total_errors'], 2, "Error count mismatch")

        # Check error summary details
        self.assertIn('#DIV/0!', result['error_summary'])
        self.assertIn('#N/A', result['error_summary'])

        # Check locations (approximate check)
        div_locs = result['error_summary']['#DIV/0!']['locations']
        self.assertTrue(any('B1' in loc for loc in div_locs), f"B1 not found in {div_locs}")

if __name__ == '__main__':
    unittest.main()
