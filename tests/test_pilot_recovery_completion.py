import importlib
import os
from pathlib import Path
import sys
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import patch
from market_rates.common import load,save
from market_rates.demo import offer
from market_rates.task_recovery import Journal,reason
from scripts.run_market_workflow import validated_pilot_stage
from tests.fixtures import text_run

class PilotCompletionTests(TestCase):
    def setUp(self):
        tmp=TemporaryDirectory();self.addCleanup(tmp.cleanup);self.root=Path(tmp.name)
        self.run=text_run([offer('RHB','rhb-test')]);self.cfg=dict(expected_banks=['RHB'])
        save(self.root/'run.json',self.run);save(self.root/'config.snapshot.json',self.cfg)
        save(self.root/'evidence/capture.json',dict(errors=[]))

    def test_both_legacy_entrypoints_propagate_model_failure_then_resume_saved_evidence(self):
        for name in ['scripts.run_three_bank_pilot','scripts.run_scb_pilot']:
            with self.subTest(entrypoint=name),TemporaryDirectory() as tmp:
                root=Path(tmp);save(root/'run.json',self.run);save(root/'evidence/capture.json',dict(errors=[]))
                module=importlib.import_module(name)
                with patch.object(sys,'argv',['pilot','--out',str(root),'--resume']),patch('market_rates.capture_recovery.recover_pilot_capture',return_value=(self.run.copy(),self.cfg)),patch.object(module,'evaluate',return_value=dict(pending=1,groups=[])):
                    with patch.object(module,'extract',side_effect=RuntimeError('无法连接本地Ollama')):
                        with self.assertRaises(RuntimeError) as caught:module.main()
                    self.assertEqual(reason(caught.exception),'local_model')
                    self.assertFalse(load(root/'run.json')['llm']['coverage_complete'])
                    with patch.object(module,'extract',return_value=(self.run['llm'],dict(review_required=[]))):module.main()
                    self.assertTrue(load(root/'run.json')['llm']['coverage_complete'])
                    self.assertTrue(list(root.glob('failure-*.json')))

    def test_zero_exit_without_complete_result_cannot_mark_stage_complete(self):
        broken=dict(self.run,llm=dict(offers=[],coverage_complete=False,unreadable=['RHB missing route']))
        save(self.root/'run.json',broken);state=dict(completed=[])
        with patch.dict(os.environ,{'RATE_TASK_DB':str(self.root/'tasks.sqlite3')}):
            journal=Journal(self.root)
            with self.assertRaises(ValueError):validated_pilot_stage(journal,state,self.root/'workflow.json','RHB',self.root,lambda:None)
        self.assertNotIn('RHB',state['completed'])

    def test_old_false_completed_marker_is_invalidated_and_recovered(self):
        save(self.root/'run.json',dict(self.run,llm=dict(offers=[],coverage_complete=False,unreadable=['RHB missing route'])))
        state=dict(completed=['RHB']);calls=[]
        def finish():calls.append(1);save(self.root/'run.json',self.run)
        with patch.dict(os.environ,{'RATE_TASK_DB':str(self.root/'tasks.sqlite3')}):
            journal=Journal(self.root)
            validated_pilot_stage(journal,state,self.root/'workflow.json','RHB',self.root,finish)
            validated_pilot_stage(journal,state,self.root/'workflow.json','RHB',self.root,finish)
        self.assertEqual(calls,[1]);self.assertIn('RHB',state['completed'])
