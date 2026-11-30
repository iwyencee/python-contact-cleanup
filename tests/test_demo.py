"""Integration control against independently specified sample totals."""
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]


class DemoIntegration(unittest.TestCase):
    def test_sample_run(self):
        with tempfile.TemporaryDirectory() as temp:
            result = subprocess.run([sys.executable, str(ROOT / 'main.py'), '--output', temp],
                                    cwd=temp, capture_output=True, text=True, encoding="utf-8")
            self.assertEqual(result.returncode, 0, result.stderr)
            payload = json.loads((Path(temp) / 'result.json').read_text(encoding='utf-8'))
            self.assertEqual(payload['metrics']['Исходных записей'], 78)
            book = load_workbook(Path(temp) / 'report.xlsx', read_only=True)
            try:
                self.assertIn('На проверку', book.sheetnames)
                self.assertGreater(len(book.sheetnames), 2)
            finally:
                book.close()


if __name__ == '__main__':
    unittest.main()

