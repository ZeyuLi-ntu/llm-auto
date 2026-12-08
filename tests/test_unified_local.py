import sys,unittest
from copy import deepcopy
from datetime import date
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch
from scripts.run_all import open_run_result,project_lock,preflight,resume_strategy,start_model,select_model_url
from scripts.run_board_workflow import board_inputs
from market_rates.common import save
from market_rates.input_workbooks import resolve_inputs

class UnifiedLocalTests(unittest.TestCase):
    def test_first_board_run_uses_explicit_inputs_without_previous_pointer(self):
        with TemporaryDirectory() as temp,patch('scripts.run_board_workflow.ROOT',Path(temp)):
            root=Path(temp);base=root/'base';save(base/'table-validation-plan.json',{'marker':'selected'})
            self.assertEqual(board_inputs(root/'source',base),(root/'source',{'marker':'selected'}))
            pointer=root/'outputs/latest-board-pilot.json';pointer.parent.mkdir();pointer.write_text('broken old pointer')
            self.assertEqual(board_inputs(root/'source',base)[1],{'marker':'selected'})

    def test_board_inputs_can_reuse_valid_previous_output(self):
        with TemporaryDirectory() as temp,patch('scripts.run_board_workflow.ROOT',Path(temp)):
            root=Path(temp);save(root/'base/table-validation-plan.json',{'marker':'previous'})
            save(root/'outputs/latest-board-pilot.json',{'source_run':str(root/'source'),'output':str(root/'base')})
            self.assertEqual(board_inputs(),(root/'source',{'marker':'previous'}))

    def test_first_board_run_reports_missing_inputs_clearly(self):
        with TemporaryDirectory() as temp,patch('scripts.run_board_workflow.ROOT',Path(temp)):
            with self.assertRaisesRegex(ValueError,'首次运行挂牌'):board_inputs()

    def test_model_start_uses_file_log_and_clean_child_environment(self):
        from types import SimpleNamespace
        with TemporaryDirectory() as temp,patch('scripts.run_all.subprocess.run',return_value=SimpleNamespace(returncode=0)) as process:
            start_model(temp,{'PSModulePath':'incompatible-shell-path','RATE_OLLAMA_URL':'http://127.0.0.1:11436'})
            options=process.call_args.kwargs
            self.assertNotIn('PSModulePath',options['env'])
            self.assertEqual(options['env']['RATE_OLLAMA_URL'],'http://127.0.0.1:11436')
            self.assertTrue(options['stdout'].closed)
            self.assertEqual(options['timeout'],90)

    def test_model_start_failure_blocks_preflight(self):
        from types import SimpleNamespace
        with TemporaryDirectory() as temp,patch('scripts.run_all.subprocess.run',return_value=SimpleNamespace(returncode=1)):
            with self.assertRaisesRegex(RuntimeError,'模型启动失败'):start_model(temp)

    def test_occupied_old_model_port_uses_free_loopback_port(self):
        with TemporaryDirectory() as temp,patch('scripts.run_all.ROOT',Path(temp)),patch.dict('os.environ',{'RATE_OLLAMA_URL':'http://127.0.0.1:11436'}):
            save(Path(temp)/'config/project.local.json',{})
            save(Path(temp)/'config/ollama.runtime.local.json',{'version':'0.34.4'})
            with patch('scripts.run_all._model_version',return_value='0.18.2'),patch('scripts.run_all._port_available',side_effect=lambda port: port==11437):
                self.assertEqual(select_model_url(),'http://127.0.0.1:11437')

    def test_matching_model_service_keeps_configured_port(self):
        with patch.dict('os.environ',{'RATE_OLLAMA_URL':'http://127.0.0.1:11436'}),patch('scripts.run_all._model_version',return_value='0.34.4'),patch('scripts.run_all._port_available') as available:
            self.assertEqual(select_model_url(),'http://127.0.0.1:11436')
            available.assert_not_called()

    def test_automatic_inputs_require_full_delivery_pointer(self):
        with TemporaryDirectory() as temp:
            root=Path(temp)
            save(root/'outputs/latest-fx-promo.json',{'output':'unfinished'})
            choices=resolve_inputs({'mode':'latest'},root)
            self.assertEqual(choices['report'],str(root/'inputs/baseline-report.xlsx'))
            save(root/'outputs/latest-all.json',{'output':'complete'})
            with patch('market_rates.delivery.verify_delivery',return_value={'files':{'raw_report':'report','raw_rainbow':'rainbow'}}) as verify:
                self.assertEqual(resolve_inputs({'mode':'latest'},root),dict(mode='selected',report='report',rainbow='rainbow'))
                verify.assert_called_once_with('complete')

    @unittest.skipUnless(sys.platform=='win32','Windows local runner')
    def test_completed_with_issues_opens_business_audit(self):
        with TemporaryDirectory() as temp,patch('scripts.run_all.os.startfile') as opener:
            audit=Path(temp)/'业务完整性检查.html'
            audit.touch()
            state=dict(output=temp,report='report.xlsx',business_status='completed_with_issues')
            open_run_result(state,no_open=False)
            opener.assert_called_once_with(audit)

    def state(self):
        return dict(mode='live',status='failed',started_at='2026-10-08T09:00:00',results={})

    def test_same_day_failed_live_resumes_without_changing_state(self):
        state=self.state();before=deepcopy(state)
        self.assertEqual(resume_strategy(state,date(2026,10,8))[0],'resume')
        self.assertEqual(state,before)

    def test_previous_day_live_starts_new_run_and_keeps_old_state(self):
        state=self.state();before=deepcopy(state)
        action,message=resume_strategy(state,date(2026,10,9))
        self.assertEqual(action,'fresh_live');self.assertIn('避免混合采集日期',message)
        self.assertEqual(state,before)

    def test_unknown_start_date_cannot_resume_live_into_mixed_dates(self):
        state=self.state();state.pop('started_at')
        self.assertEqual(resume_strategy(state,date(2026,10,8))[0],'fresh_live')

    def test_legacy_complete_live_restarts_but_new_delivery_is_only_verified(self):
        state=self.state();state['status']='complete'
        self.assertEqual(resume_strategy(state,date(2026,10,8))[0],'fresh_live')
        state['results']['delivery']={'status':'complete'}
        self.assertEqual(resume_strategy(state,date(2026,10,20))[0],'complete')

    def test_historical_rebuild_never_starts_live_collection(self):
        state=self.state();state['mode']='rebuild'
        self.assertEqual(resume_strategy(state,date(2026,10,20))[0],'resume')
        state['status']='complete'
        self.assertEqual(resume_strategy(state,date(2026,10,20))[0],'complete')

    def test_aware_start_date_is_compared_in_singapore_timezone(self):
        state=self.state();state['started_at']='2026-10-07T17:00:00+00:00'
        self.assertEqual(resume_strategy(state,date(2026,10,8))[0],'resume')
    @unittest.skipUnless(sys.platform=='win32','Windows local runner')
    def test_second_runner_rejected_and_lock_released_after_error(self):
        with TemporaryDirectory() as temp,patch('scripts.run_all.ROOT',Path(temp)):
            with self.assertRaisesRegex(ValueError,'stop'):
                with project_lock():
                    with self.assertRaisesRegex(RuntimeError,'已有全量任务'):
                        with project_lock():pass
                    raise ValueError('stop')
            with project_lock():pass
    def test_cloud_model_configuration_rejected_before_launch(self):
        with TemporaryDirectory() as temp,patch('scripts.run_all.ROOT',Path(temp)),patch('scripts.run_all.runtimes',return_value={}):
            config=Path(temp)/'config';config.mkdir()
            save(config/'project.local.json',dict(models=dict(provider='ollama',base_url='https://example.com')))
            with self.assertRaisesRegex(ValueError,'只允许本机Ollama'):preflight()
