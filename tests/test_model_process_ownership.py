import os
from pathlib import Path
import subprocess
from unittest import TestCase,skipUnless

class ModelProcessOwnershipTests(TestCase):
    @skipUnless(os.name=='nt','Windows service recovery')
    def test_orphans_live_parents_pid_reuse_and_unrelated_models(self):
        path=Path(__file__).with_name('check_model_process_ownership.ps1')
        env={k:v for k,v in os.environ.items() if k.lower()!='psmodulepath'}
        result=subprocess.run(['powershell','-NoProfile','-ExecutionPolicy','Bypass','-File',str(path)],env=env,capture_output=True,text=True,encoding='utf8',errors='replace',timeout=30)
        self.assertEqual(result.returncode,0,result.stdout+result.stderr)
        self.assertIn('9 scenarios passed',result.stdout)
