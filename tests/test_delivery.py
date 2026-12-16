"""Publication should be all-or-nothing and safe to resume."""
from datetime import date
from decimal import Decimal
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import patch
import subprocess

from market_rates.delivery import publish_four, verify_delivery, validate_native_books
from market_rates.common import save


class DeliveryTests(TestCase):
    def test_native_check_owns_guard_without_outer_runner(self):
        with TemporaryDirectory() as tmp:
            root=Path(tmp);active=[]
            class Guard:
                def __init__(self,path):self.path=path
                def __enter__(self):active.append(self)
                def __exit__(self,*args):active.pop()
            def native(command,**kwargs):
                self.assertEqual(len(active),1)
                self.assertEqual(active[0].path,root/'office-activation-guard.log')
                self.assertEqual(kwargs,dict(check=True,timeout=600))
                save(command[command.index('-Out')+1],dict(passed=True,file_count=1))
            with patch('market_rates.delivery.OfficeActivationGuard',Guard),patch('market_rates.delivery.subprocess.run',side_effect=native):
                result=validate_native_books({'report':root/'report.xlsx'},root)
            self.assertTrue(result['passed']);self.assertFalse(active)

    def test_native_failure_still_exits_guard_and_blocks_delivery(self):
        with TemporaryDirectory() as tmp:
            root=Path(tmp);active=[]
            class Guard:
                def __init__(self,path):pass
                def __enter__(self):active.append(True)
                def __exit__(self,*args):active.pop()
            def native(command,**kwargs):
                self.assertTrue(active)
                raise subprocess.CalledProcessError(1,command)
            with patch('market_rates.delivery.OfficeActivationGuard',Guard),patch('market_rates.delivery.subprocess.run',side_effect=native):
                with self.assertRaises(subprocess.CalledProcessError):
                    validate_native_books({'report':root/'report.xlsx'},root)
            self.assertFalse(active)
            self.assertTrue((root/'native-open-input.json').exists())

    def test_four_files_resume_and_changed_input_rejected(self):
        with TemporaryDirectory() as tmp:
            root=Path(tmp)
            report,rainbow,prior=(root/n for n in ('report.xlsx','rainbow.xlsx','prior.xlsx'))
            for p in (report,rainbow,prior):p.write_bytes(p.name.encode())
            templates={'report':report,'rainbow':rainbow}
            def formatter(source,template,output,**kwargs):
                Path(output).write_bytes(b'formatted-'+Path(source).read_bytes())
                return {'output':str(output),'validation':{'passed':True},'rates':[Decimal('0.0355')]}
            with patch('market_rates.delivery.Book'),patch('market_rates.delivery.infer_date',return_value=date(2026,10,8)), \
                 patch('market_rates.delivery.format_report',side_effect=formatter) as report_fn, \
                 patch('market_rates.delivery.format_rainbow',side_effect=formatter), \
                 patch('market_rates.delivery.validate_native_books',return_value={'passed':True}):
                output=root/'output'
                result=publish_four(report,rainbow,templates,output)
                self.assertEqual(len(list(output.glob('*.xlsx'))),4)
                self.assertEqual(Path(result['files']['raw_report']).read_bytes(),report.read_bytes())
                self.assertEqual(publish_four(report,rainbow,templates,output),result)
                self.assertEqual(report_fn.call_count,1)
                self.assertNotIn('previous_path',report_fn.call_args.kwargs)
                self.assertEqual(result['comparison_mode'],'latest_two_columns')
                self.assertNotIn('previous_sha256',result['inputs'])
                prior.write_bytes(b'changed historical comparison')
                self.assertEqual(publish_four(report,rainbow,templates,output),result)
                prior.unlink()
                self.assertEqual(publish_four(report,rainbow,templates,output),result)
                report.write_bytes(b'changed')
                with self.assertRaisesRegex(ValueError,'输入已改变'):
                    publish_four(report,rainbow,templates,output)
                Path(result['files']['formatted_report']).unlink()
                with self.assertRaisesRegex(ValueError,'缺失或被修改'):
                    verify_delivery(output)

    def test_failed_second_formatter_never_publishes_partial_delivery(self):
        with TemporaryDirectory() as tmp:
            root=Path(tmp)
            report,rainbow=(root/n for n in ('report.xlsx','rainbow.xlsx'))
            for p in (report,rainbow):p.write_bytes(b'original')
            def first(source,template,output,**kwargs):
                Path(output).write_bytes(b'first output')
                return {}
            with patch('market_rates.delivery.Book'),patch('market_rates.delivery.infer_date',return_value=date(2026,10,8)), \
                 patch('market_rates.delivery.format_report',side_effect=first), \
                 patch('market_rates.delivery.format_rainbow',side_effect=ValueError('bad second input')):
                with self.assertRaisesRegex(ValueError,'bad second input'):
                    publish_four(report,rainbow,{'report':report,'rainbow':rainbow},root/'output')
                self.assertFalse((root/'output').exists())
                self.assertEqual(report.read_bytes(),b'original')

