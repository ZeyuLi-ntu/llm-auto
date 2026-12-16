import tempfile
from pathlib import Path
import unittest
from market_rates.common import save
from market_rates.table_validation import sha
from market_rates.task_recovery import reason
from scripts.run_fx_promo import resumable_attempt


class FxAttemptRecoveryTests(unittest.TestCase):
    def test_reuse_requires_identical_source_and_both_workbooks(self):
        with tempfile.TemporaryDirectory() as tmp:
            root=Path(tmp);source=root/'source';source.mkdir()
            save(source/'run.json',{'id':'source-1'})
            base={}
            for kind in ('report','rainbow'):
                book=root/(kind+'.xlsx');book.write_bytes(kind.encode())
                base[kind+'_output']=str(book)
            out=root/'fx-promo-20261215-test';out.mkdir()
            save(out/'workflow.json',dict(status='failed',source_run=str(source),source_sha256=sha(source/'run.json')))
            save(out/'table-validation-plan.json',{**{k+'_template':base[k+'_output'] for k in ('report','rainbow')},**{k+'_sha256':sha(base[k+'_output']) for k in ('report','rainbow')}})
            self.assertEqual(resumable_attempt(source,base,root),out)
            Path(base['rainbow_output']).write_bytes(b'changed')
            self.assertIsNone(resumable_attempt(source,base,root))
            Path(base['rainbow_output']).write_bytes(b'rainbow')
            save(source/'run.json',{'id':'source-2'})
            self.assertIsNone(resumable_attempt(source,base,root))

    def test_excel_busy_800ac472_is_recoverable(self):
        self.assertEqual(reason(RuntimeError('Exception from HRESULT: 0x800AC472')),'excel_busy')


if __name__=='__main__':unittest.main()
