"""The Excel 2016 repair must be narrow, archived, and repeatable."""
import json
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from zipfile import ZipFile

from market_rates.table_validation import sha
from market_rates.workbook_namespace_repair import repair_generated_report


class NamespaceRepairTests(unittest.TestCase):
    def test_repairs_only_workbook_xml_and_archives_the_original(self):
        template = Path(__file__).resolve().parents[1]/'inputs/baseline-report.xlsx'
        with TemporaryDirectory() as directory:
            folder = Path(directory)
            output = folder/'report.xlsx'
            with ZipFile(template) as source, ZipFile(output, 'w') as target:
                for info in source.infolist():
                    data = source.read(info.filename)
                    if info.filename == 'xl/workbook.xml':
                        self.assertIn(b'xmlns:xcalcf=', data)
                        data = data.replace(
                            b' xmlns:xcalcf="http://schemas.microsoft.com/office/spreadsheetml/2018/calcfeatures"',
                            b'', 1,
                        )
                    target.writestr(info, data)
            original = output.read_bytes()
            plan = folder/'table-validation-plan.json'
            plan.write_text(json.dumps({
                'report_template': str(template),
                'report_sha256': sha(template),
                'report_output': str(output),
            }), encoding='utf8')
            result = repair_generated_report(plan)
            self.assertEqual(result['status'], 'repaired')
            self.assertEqual(Path(result['original']).read_bytes(), original)
            self.assertEqual(repair_generated_report(plan)['status'], 'already_valid')
            with ZipFile(template) as source, ZipFile(output) as fixed:
                self.assertIsNone(fixed.testzip())
                changed = [name for name in source.namelist()
                           if source.read(name) != fixed.read(name)]
                self.assertEqual(changed, ['xl/workbook.xml'])


if __name__ == '__main__':
    unittest.main()
