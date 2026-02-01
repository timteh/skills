
import sys
import os
import unittest
from unittest.mock import patch, MagicMock
from openpyxl import Workbook

# Add skills/xlsx to path to import recalc
sys.path.append(os.path.join(os.getcwd(), 'skills', 'xlsx'))
import recalc

class TestRecalc(unittest.TestCase):
    def setUp(self):
        self.filename = "test_verify.xlsx"
        wb = Workbook()
        ws = wb.active
        ws.title = "Sheet1"

        # Add formulas
        ws['A1'] = 10
        ws['B1'] = 20
        ws['C1'] = "=SUM(A1:B1)"

        # Add errors
        # Note: Openpyxl saves these as shared strings.
        # This tests the shared string error detection path.
        ws['A2'] = "#DIV/0!"
        ws['B2'] = "#REF!"
        ws['C2'] = "Normal"

        wb.save(self.filename)

    def tearDown(self):
        if os.path.exists(self.filename):
            os.remove(self.filename)

    @patch('recalc.subprocess.run')
    @patch('recalc.setup_libreoffice_macro')
    def test_recalc_parsing(self, mock_setup, mock_run):
        # Mock setup to return True
        mock_setup.return_value = True

        # Mock subprocess to return success
        mock_result = MagicMock()
        mock_result.returncode = 0
        mock_run.return_value = mock_result

        # Run recalc
        result = recalc.recalc(self.filename)

        # Check result
        self.assertEqual(result['status'], 'errors_found')
        self.assertEqual(result['total_errors'], 2)
        # Note: openpyxl might not write formula string if we just set it?
        # ws['C1'] = "=SUM(...)" writes it as formula in openpyxl.
        self.assertEqual(result['total_formulas'], 1)

        # Check specific errors
        summary = result['error_summary']
        self.assertIn('#DIV/0!', summary)
        self.assertIn('#REF!', summary)

        self.assertIn('Sheet1!A2', summary['#DIV/0!']['locations'])
        self.assertIn('Sheet1!B2', summary['#REF!']['locations'])

if __name__ == '__main__':
    unittest.main()
