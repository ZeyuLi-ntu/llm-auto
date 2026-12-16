"""The shipped default rolls forward; saved manual selections stay fixed."""
from pathlib import Path
from tempfile import TemporaryDirectory
import shutil
import unittest
from unittest.mock import patch
from market_rates.common import load,save
from market_rates.runtime import ensure_configuration
from market_rates.input_workbooks import configuration,resolve_inputs
from market_rates.table_validation import sha

ROOT=Path(__file__).resolve().parents[1]
LEGACY=dict(mode='selected',report='inputs/baseline-report.xlsx',rainbow='inputs/baseline-rainbow.xlsx')

class DefaultInputRolloverTests(unittest.TestCase):
    def setUp(self):
        temp=TemporaryDirectory();self.addCleanup(temp.cleanup);self.root=Path(temp.name)
        (self.root/'config').mkdir()
        for name in ('project','input-workbooks','format-templates','runtime','ollama.runtime'):
            shutil.copy2(ROOT/'config'/(name+'.example.json'),self.root/'config'/(name+'.example.json'))
        self.selection=self.root/'config/input-workbooks.local.json'

    def ensure(self):
        with patch('market_rates.runtime.ROOT',self.root):ensure_configuration()

    def delivery(self):
        out=self.root/'outputs/yesterday';out.mkdir(parents=True,exist_ok=True)
        files={}
        for kind in ('raw_report','raw_rainbow','formatted_report','formatted_rainbow'):
            p=out/(kind+'.xlsx');p.write_bytes(kind.encode());files[kind]=str(p)
        save(out/'delivery.json',dict(status='complete',files=files,hashes={k:sha(p) for k,p in files.items()}))
        save(self.root/'outputs/latest-all.json',dict(output=str(out)))
        return files

    def test_untouched_legacy_config_uses_last_complete_delivery_and_keeps_backup(self):
        save(self.selection,LEGACY);before=self.selection.read_bytes();files=self.delivery()
        self.ensure()
        backup=self.selection.with_name('input-workbooks.before-auto-default.local.json')
        self.assertEqual(backup.read_bytes(),before)
        self.assertEqual(load(self.selection)['mode'],'latest')
        with patch('market_rates.runtime.ROOT',self.root):
            chosen=resolve_inputs(configuration(self.selection),self.root)
        self.assertEqual(chosen['report'],files['raw_report'])
        self.assertEqual(chosen['rainbow'],files['raw_rainbow'])
        after=self.selection.read_bytes();self.ensure()
        self.assertEqual(self.selection.read_bytes(),after)
        self.assertEqual(backup.read_bytes(),before)

    def test_chooser_saved_absolute_baseline_is_not_overridden(self):
        manual=dict(mode='selected',report=str(self.root/'inputs/baseline-report.xlsx'),rainbow=str(self.root/'inputs/baseline-rainbow.xlsx'))
        save(self.selection,manual);before=self.selection.read_bytes();self.delivery();self.ensure()
        self.assertEqual(self.selection.read_bytes(),before)
        with patch('market_rates.runtime.ROOT',self.root):
            chosen=resolve_inputs(configuration(self.selection),self.root)
        self.assertEqual(Path(chosen['report']),Path(manual['report']))

    def test_custom_relative_paths_are_not_overridden(self):
        save(self.selection,dict(LEGACY,report='inputs/custom-report.xlsx'))
        before=self.selection.read_bytes();self.ensure()
        self.assertEqual(self.selection.read_bytes(),before)

    def test_first_install_defaults_to_latest_and_initial_baseline_if_no_delivery(self):
        self.ensure()
        self.assertEqual(load(self.selection)['mode'],'latest')
        with patch('market_rates.runtime.ROOT',self.root):
            chosen=resolve_inputs(configuration(self.selection),self.root)
        self.assertEqual(chosen['report'],str(self.root/'inputs/baseline-report.xlsx'))

    def test_incomplete_or_modified_delivery_cannot_become_next_input(self):
        self.delivery();self.ensure()
        p=self.root/'outputs/yesterday/raw_report.xlsx';p.write_bytes(b'changed')
        with patch('market_rates.runtime.ROOT',self.root):
            with self.assertRaisesRegex(ValueError,'缺失或被修改'):
                resolve_inputs(configuration(self.selection),self.root)

if __name__=='__main__':unittest.main()
