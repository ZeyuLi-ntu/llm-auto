"""A saved board cleanup copy is reusable only after XML repair and full QA."""
import shutil
import subprocess
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from market_rates.common import load, save
from scripts.finalize_board_rows import finalize


DECLARATION = b' xmlns:xcalcf="http://schemas.microsoft.com/office/spreadsheetml/2018/calcfeatures"'


def unbound_copy(source, target):
    with ZipFile(source) as original, ZipFile(target, 'w') as damaged:
        for info in original.infolist():
            data = original.read(info.filename)
            if info.filename == 'xl/workbook.xml':
                assert DECLARATION in data
                data = data.replace(DECLARATION, b'', 1)
            damaged.writestr(info, data)


class BoardCleanupRecoveryTests(unittest.TestCase):
    def setUp(self):
        self.temporary = TemporaryDirectory()
        self.addCleanup(self.temporary.cleanup)
        self.out = Path(self.temporary.name)
        template = Path(__file__).resolve().parents[1] / 'inputs/baseline-report.xlsx'
        self.report = self.out / 'report.xlsx'
        shutil.copyfile(template, self.report)
        self.target = self.out / 'report_合并金额行.xlsx'
        save(self.out / 'table-validation-plan.json', {
            'report_output': str(self.report), 'histories': [], 'matrices': [],
        })
        self.cleanup = {'sheets': [], 'cimb_sgd': {'delete_rows': []}}

    def test_repairs_and_reuses_saved_copy_without_excel(self):
        unbound_copy(self.report, self.target)
        with patch('scripts.finalize_board_rows.plan', return_value=self.cleanup), \
             patch('scripts.finalize_board_rows.check', return_value={'passed': True}) as checked, \
             patch('scripts.finalize_board_rows.subprocess.run') as writer:
            result = finalize(self.out)
            again = finalize(self.out)
        self.assertTrue(result['passed'])
        self.assertTrue(again['passed'])
        writer.assert_not_called()
        self.assertEqual(checked.call_count,2)
        with ZipFile(self.target) as archive:
            ET.fromstring(archive.read('xl/workbook.xml'))
        self.assertTrue(Path(load(self.out / 'table-validation-plan.json')['report_output']).samefile(self.target))

    def test_uses_fully_checked_copy_even_if_excel_shutdown_failed(self):
        def failed_shutdown(*args, **kwargs):
            command=args[0]
            unbound_copy(self.report, Path(command[command.index('-ReportOutput')+1]))
            raise subprocess.CalledProcessError(1, args[0])
        with patch('scripts.finalize_board_rows.plan', return_value=self.cleanup), \
             patch('scripts.finalize_board_rows.check', return_value={'passed': True}) as checked, \
             patch('scripts.finalize_board_rows.subprocess.run', side_effect=failed_shutdown):
            result = finalize(self.out)
        self.assertTrue(result['passed'])
        checked.assert_called_once()
        with ZipFile(self.target) as archive:
            ET.fromstring(archive.read('xl/workbook.xml'))

    def test_failed_rebuild_does_not_recheck_stale_target_or_publish(self):
        self.target.write_bytes(b'incomplete saved copy')
        before=self.target.read_bytes()
        with patch('scripts.finalize_board_rows.plan', return_value=self.cleanup), \
             patch('scripts.finalize_board_rows.check') as checked, \
             patch('scripts.finalize_board_rows.subprocess.run', side_effect=subprocess.CalledProcessError(1, ['powershell'])):
            with self.assertRaises(subprocess.CalledProcessError):
                finalize(self.out)
        checked.assert_not_called()
        self.assertEqual(self.target.read_bytes(),before)
        self.assertNotIn('cleanup_plan',load(self.out/'table-validation-plan.json'))

    def test_rejected_new_copy_never_replaces_old_target(self):
        self.target.write_bytes(b'old incomplete file')
        def write_candidate(*args, **kwargs):
            command=args[0]
            shutil.copyfile(self.report, command[command.index('-ReportOutput')+1])
        with patch('scripts.finalize_board_rows.plan', return_value=self.cleanup), \
             patch('scripts.finalize_board_rows.check', side_effect=AssertionError(('USD挂牌','B77:B79','missing bank merge'))), \
             patch('scripts.finalize_board_rows.subprocess.run', side_effect=write_candidate):
            with self.assertRaisesRegex(AssertionError,'missing bank merge'):
                finalize(self.out)
        self.assertEqual(self.target.read_bytes(),b'old incomplete file')
        self.assertNotIn('cleanup_plan',load(self.out/'table-validation-plan.json'))


if __name__ == '__main__':
    unittest.main()
