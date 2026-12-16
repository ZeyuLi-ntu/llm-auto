import os
from pathlib import Path
import sys
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import patch

from market_rates.common import load,save
from market_rates.semantic_tables import choose,CIMB,SCB
from market_rates.task_recovery import Journal,execute,stage,reason,CommandFailed
from market_rates.board_wave import normalize_section
from market_rates.business_completeness import audit_sources
from market_rates.common import digest

class ContentTests(TestCase):
    def test_currency_order_and_advertisement_do_not_change_identity(self):
        tables=[dict(index=i,visible=True,heading=h,rows=[['Tenure (Month)','10k'],['3','2.00']]) for i,h in enumerate(CIMB)]
        tables.reverse();tables.insert(0,dict(index=80,visible=True,rows=[['Advert'],['2.00']]))
        for i,h in enumerate(CIMB):self.assertEqual(choose(tables,'CIMB-others-board',i)['heading'],h)
    def test_duplicate_or_missing_currency_is_not_guessed(self):
        table=dict(rows=[['Tenure (Month)','10k']],heading=CIMB[0],visible=True)
        for tables in [[],[table,table]]:
            with self.assertRaisesRegex(ValueError,'内容定位不唯一'):choose(tables,'CIMB-others-board',0)
    def test_ocbc_reordered_advertisement_is_not_a_rate_table(self):
        board=dict(rows=[['Tenure (months)','S$5,000 - S$20,000'],['1 - 2','0.05%']])
        advert=dict(rows=[['6 month promotion'],['S$5,000','9.99%']])
        self.assertIs(choose([advert,board],'OCBC-SGD-board',0),board)
    def test_ocbc_online_terms_are_distinct_from_general_opening_hours(self):
        from scripts.capture_ocbc_board import ONLINE_TERMS
        general='Rates are only available from Mondays to Fridays,excluding public and currency holidays.'
        online='Rates are only available from Mondays to Fridays (10:00AM to 6:00PM SG time).\nThe rates indicated below are for online placements only and rates may differ for branch placements.'
        self.assertIsNone(ONLINE_TERMS.search(general));self.assertIsNotNone(ONLINE_TERMS.search(online))
    def test_personal_corporate_and_tier_are_separate(self):
        personal=dict(rows=[['Currency','Rate (% p.a.)'],['Minimum (Equivalent) Personal / Corporate','1 month']])
        tier=dict(rows=[['Currency','Rate (% p.a.)'],['Minimum','1 month']])
        self.assertIs(choose([tier,personal],'BEA-others-board',0),personal)
        self.assertIs(choose([tier,personal],'BEA-others-board',1),tier)
    def test_hsbc_personal_premier_and_mobile_tables_are_not_interchangeable(self):
        rows=[['Placement Amount','1 Month','3 Month'],['SGD5,000 - SGD49,999','0.05%','0.05%']]
        personal=dict(rows=rows,text='HSBC Personal Banking Interest Rates (p.a)')
        premier=dict(rows=rows,text='HSBC Premier Interest Rates (p.a)')
        mobile=dict(rows=[['Placement Amount','SGD5,000 - SGD49,999'],['1 Month','0.05%']],text=personal['text'])
        self.assertIs(choose([premier,mobile,personal],'HSBC-SGD-board',1),personal)
    def test_new_amount_column_is_retained_and_unknown_tenor_fails(self):
        s=dict(id='cimb',bank='CIMB',currency='FX',product_id='cimb',table=0,page_id='p',amount_mode='quoted_point',rate_basis='annual_nominal',rows=[['Tenure (Month)','10k','50k','500k'],['3','2.00','2.20','0.00']])
        offers=normalize_section(s,'llm')
        self.assertEqual(len(offers),3);self.assertEqual(offers[-1]['rate_pct'],'0')
        s['rows'][1][0]='special tenure'
        with self.assertRaisesRegex(ValueError,'未识别期限'):normalize_section(s,'llm')
    def test_extra_unlabelled_rate_column_cannot_be_silently_zipped_away(self):
        s=dict(id='cimb',bank='CIMB',currency='FX',product_id='cimb',table=0,page_id='p',rows=[['Tenure (Month)','10k'],['3','2.00','9.99']])
        with self.assertRaisesRegex(ValueError,'columns changed'):normalize_section(s,'llm')

class DurableRecoveryTests(TestCase):
    def setUp(self):
        temp=TemporaryDirectory();self.addCleanup(temp.cleanup);self.root=Path(temp.name)
        self.env=patch.dict(os.environ,{'RATE_TASK_DB':str(self.root/'tasks.sqlite3')});self.env.start();self.addCleanup(self.env.stop)
    def test_child_network_failure_recovers_and_preserves_completed_stage(self):
        script=self.root/'worker.py'
        script.write_text("from pathlib import Path\np=Path(__file__).with_suffix('.count')\nn=int(p.read_text())+1 if p.exists() else 1\np.write_text(str(n))\nif n==1:raise ConnectionError('ERR_CONNECTION_RESET')\nprint('captured')\n")
        journal=Journal(self.root);state=dict(completed=[]);manifest=self.root/'workflow.json';calls=[]
        stage(journal,state,manifest,'first',lambda:calls.append('first'))
        def invoke():execute([sys.executable,str(script)],cwd=self.root,env=dict(os.environ),log_path=self.root/'child.log')
        journal.run('second',invoke,delays=(0,),sleep=lambda _:None)
        restored=load(manifest);stage(Journal(self.root),restored,manifest,'first',lambda:calls.append('DUPLICATE'))
        self.assertEqual(calls,['first']);self.assertEqual(script.with_suffix('.count').read_text(),'2')
        self.assertEqual(journal.summary()['automatic_retries'],1)
    def test_process_interruption_is_journalled_and_recovered(self):
        journal=Journal(self.root);journal.record('stage','running');calls=[]
        Journal(self.root).run('stage',lambda:calls.append(1),delays=())
        self.assertEqual(calls,[1]);self.assertEqual(journal.summary()['interrupted_steps'],1)
    def test_stalled_real_child_is_stopped_and_retry_uses_saved_checkpoint(self):
        script=self.root/'stalled.py'
        script.write_text("from pathlib import Path\nimport time\np=Path(__file__).with_suffix('.saved')\nif not p.exists():\n p.write_text('checkpoint')\n print('captured',flush=True)\n time.sleep(30)\nelse:print('resumed',flush=True)\n")
        journal=Journal(self.root)
        journal.run('stalled',lambda:execute([sys.executable,str(script)],cwd=self.root,env=dict(os.environ),log_path=self.root/'stalled.log',idle_timeout=0.5),delays=(0,),sleep=lambda _:None)
        self.assertIn('resumed',(self.root/'stalled.log').read_text())
        self.assertEqual(journal.summary()['automatic_retries'],1)
    def test_invalid_evidence_never_retried_and_outage_is_bounded(self):
        journal=Journal(self.root);calls=[]
        def bad():calls.append(1);raise ValueError('证据被修改')
        with self.assertRaises(ValueError):journal.run('bad',bad,delays=(0,0))
        self.assertEqual(len(calls),1)
        def offline():raise ConnectionError('ERR_INTERNET_DISCONNECTED')
        with self.assertRaisesRegex(CommandFailed,'TASK_RECOVERY_EXHAUSTED'):journal.run('offline',offline,delays=(0,0))
        self.assertEqual(journal.summary()['automatic_retries'],2)
    def test_model_restart_and_success(self):
        journal=Journal(self.root);ready=[]
        def model():
            if not ready:raise RuntimeError('无法连接本地Ollama')
            return 42
        self.assertEqual(journal.run('model',model,recover_model=lambda:ready.append(True),delays=(0,)),42)
    def test_excel_busy_retries_only_three_stage_attempts(self):
        self.assertEqual(reason(RuntimeError('0x80010001 (RPC_E_CALL_REJECTED)')),'excel_busy')
        calls=[]
        def busy():
            calls.append(1)
            raise RuntimeError('Call was rejected by callee (RPC_E_CALL_REJECTED)')
        with self.assertRaisesRegex(CommandFailed,'TASK_RECOVERY_EXHAUSTED'):
            Journal(self.root).run('excel-busy',busy,delays=(0,0,0,0),sleep=lambda _:None)
        self.assertEqual(len(calls),3)
    def test_permanent_404_does_not_retry(self):
        self.assertIsNone(reason(ValueError('HTTP 404')))
        self.assertIsNone(reason(ValueError('内容定位不唯一')))
        self.assertIsNone(reason(ValueError('TASK_RECOVERY_EXHAUSTED ERR_CONNECTION_RESET')))
        self.assertIsNone(reason(ValueError('OFFICE_ACTIVATION_BLOCKED RPC_E_CALL_REJECTED')))
    def test_batch_preserves_long_network_cause_across_process_boundary(self):
        from market_rates.capture_recovery import raise_capture_failures
        with self.assertRaises(ConnectionError) as caught:
            raise_capture_failures([('bank',RuntimeError('https://example.test/'+('long/'*100)+' ERR_CONNECTION_RESET'))])
        self.assertEqual(reason(CommandFailed(str(caught.exception))),'network')
    def test_batch_with_structural_failure_is_not_blindly_network_retried(self):
        from market_rates.capture_recovery import raise_capture_failures
        with self.assertRaises(ValueError) as caught:
            raise_capture_failures([('bank',ConnectionError('ERR_CONNECTION_RESET')),('other',ValueError('unknown product layout'))])
        self.assertIsNone(reason(CommandFailed(str(caught.exception))))

class BusinessAuditTests(TestCase):
    def setUp(self):
        tmp=TemporaryDirectory();self.addCleanup(tmp.cleanup);self.root=Path(tmp.name)
        s=dict(id='s',bank='CIMB',currency='FX',product_id='cimb',table=0,page_id='p',rate_basis='annual_nominal',rows=[['Tenure (Month)','10k'],['3','2.00']])
        self.offer=normalize_section(s,'llm')[0];self.sources={}
        for category in ['sgd','board','fx']:
            folder=self.root/category;self.sources[category]=folder
            page=dict(id='p',bank='CIMB',image_hashes={})
            run=dict(as_of='2026-10-14',pages=[page],evidence_hash=digest([page]),errors=[],llm=dict(offers=[self.offer],coverage_complete=True,unreadable=[]))
            save(folder/'run.json',run)
        self.scope=patch('market_rates.business_completeness.required_scope',return_value=[dict(bank='CIMB',currency='USD')]);self.scope.start();self.addCleanup(self.scope.stop)
    def audit(self):return audit_sources(self.sources,'unused.xlsx',expected_fx=['CIMB'])
    def test_duplicate_and_conflicting_quotes_block(self):
        run=load(self.sources['board']/'run.json');run['llm']['offers'].append(dict(self.offer,rate_pct='9.99'));save(self.sources['board']/'run.json',run)
        self.assertFalse(self.audit()['validation_passed'])
    def test_missing_currency_is_visible_even_when_other_rates_exist(self):
        self.scope.stop()
        with patch('market_rates.business_completeness.required_scope',return_value=[dict(bank='CIMB',currency='EUR')]):
            result=self.audit()
        self.assertFalse(result['business_complete']);self.assertTrue(any(i['kind']=='missing_scope' for i in result['issues']))
    def test_unreadable_and_evidence_bank_mismatch_block(self):
        run=load(self.sources['fx']/'run.json');run['llm']['unreadable']=['terms'];run['pages'][0]['bank']='BEA';run['evidence_hash']=digest(run['pages']);save(self.sources['fx']/'run.json',run)
        result=self.audit();self.assertFalse(result['validation_passed']);self.assertEqual(len(result['blockers']),2)
    def test_explicit_review_notice_is_visible_without_inventing_a_rate(self):
        run=load(self.sources['sgd']/'run.json');run['errors']=['TERMS_REVIEW: customer eligibility'];save(self.sources['sgd']/'run.json',run)
        result=self.audit();self.assertTrue(result['validation_passed']);self.assertFalse(result['business_complete']);self.assertEqual(len(result['records']),3)
