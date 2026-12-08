from collections import Counter
import hashlib
import json
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import patch

from market_rates.common import digest, load, save
from market_rates.source_recovery import SourceChanged, capture_with_recovery, refresh_bank
from scripts.verify_board_wave import verify, VerificationMismatch


def source_run(path, bank, rate='2.00'):
    path=Path(path);(path/'evidence').mkdir(parents=True)
    name=bank+'-source.html';data=('<table><tr><td>6M</td><td>'+rate+'</td></tr></table>').encode()
    (path/'evidence'/name).write_bytes(data)
    (path/'evidence'/(bank+'.txt')).write_text(rate,encoding='utf8')
    page=dict(id=bank,bank=bank,url='https://example.test/'+bank,text=rate,images=[],image_hashes={},sha256=hashlib.sha256(rate.encode()).hexdigest())
    task=dict(id=bank+'-rate',bank=bank,kind='grid',expected=[['6M',rate]],images=[],image_hashes={},page_id=bank)
    run=dict(id=path.name,as_of='2026-10-14',bank_dates={bank:'2026-10-14'},pages=[page],tasks=[task],
             sections=[dict(id=bank+'-section',bank=bank,rows=task['expected'],task_ids=[task['id']],page_id=bank)],
             errors=[],demo=False,source_file_hashes={name:hashlib.sha256(data).hexdigest()},
             task_hash=digest([task]),evidence_hash=digest([page]))
    save(path/'run.json',run)
    return run


def registry(bank='CIMB',currency='others'):
    return dict(bank=bank,currency_hint=currency,rate_type='board',source_id=bank+'-'+currency+'-board',url='https://www.cimb.com.sg/'+currency)


class SourceRecoveryTests(TestCase):
    def setUp(self):
        tmp=TemporaryDirectory();self.addCleanup(tmp.cleanup);self.root=Path(tmp.name)
        self.discovery=self.root/'discovery';self.out=self.root/'repairs'
        save(self.discovery/'status.json',[dict(id=bank,bank=bank,status='captured',registry=[registry(bank)]) for bank in ['BEA','CIMB']])

    def test_update_recaptures_only_changed_bank_and_requires_fresh_verification(self):
        hits=Counter();current={'rate':'1.00'}
        def capture(discovery,out,banks):
            bank=banks[0];hits[bank]+=1
            if bank=='CIMB' and current['rate']=='1.00':
                (out/'evidence').mkdir(parents=True);(out/'evidence/failed.html').write_text('old snapshot')
                raise SourceChanged(bank,'CIMB-others-board')
            source_run(out,bank,current['rate'] if bank=='CIMB' else '3.00')
        def refresh(*args):current['rate']='2.00';return 'new-version'
        with patch('market_rates.source_recovery.refresh_bank',side_effect=refresh) as call:
            run=capture_with_recovery(self.discovery,self.out,['BEA','CIMB'],capture)
        self.assertEqual(hits,{'BEA':1,'CIMB':2});call.assert_called_once_with(self.discovery,'CIMB')
        self.assertEqual(run['tasks'][1]['expected'],[['6M','2.00']])
        self.assertFalse((self.out/'wave-checks.json').exists())
        self.assertTrue(list((self.root/'repairs-parts').glob('*failed-*/evidence/failed.html')))
        requests=[]
        def answer(config,url,payload,**kw):
            rows=json.loads(payload['messages'][-1]['content']);requests.append(rows)
            return dict(done=True,done_reason='stop',message={'content':json.dumps({'rows':rows})})
        cfg=dict(text_model='fixture',num_predict=512,num_ctx=32768,think=False,keep_alive=0,timeout_seconds=5)
        with patch('scripts.verify_board_wave.settings',return_value=cfg),patch('scripts.verify_board_wave.check_model'),patch('scripts.verify_board_wave.response_cache.model_revision',return_value=None),patch('scripts.verify_board_wave.request_json',side_effect=answer):
            verify(self.out,{})
        self.assertTrue(load(self.out/'wave-checks.json')['passed'])
        self.assertEqual(requests,[[['6M','3.00']],[['6M','2.00']]])

    def test_continuous_updates_stop_then_resume_without_repeating_successful_bank(self):
        hits=Counter();unstable=[True]
        def capture(discovery,out,banks):
            bank=banks[0];hits[bank]+=1
            if bank=='CIMB' and unstable[0]:
                (out/'evidence').mkdir(parents=True);raise SourceChanged(bank,'CIMB-others-board')
            source_run(out,bank)
        with patch('market_rates.source_recovery.refresh_bank',return_value='fresh') as refresh:
            with self.assertRaisesRegex(ValueError,'自动刷新已达上限'):
                capture_with_recovery(self.discovery,self.out,['BEA','CIMB'],capture)
            self.assertEqual(refresh.call_count,2)
        self.assertEqual(hits,{'BEA':1,'CIMB':3});self.assertFalse((self.out/'run.json').exists())
        unstable[0]=False
        run=capture_with_recovery(self.discovery,self.out,['BEA','CIMB'],capture)
        self.assertEqual(hits,{'BEA':1,'CIMB':4});self.assertEqual(len(run['sections']),2)
        capture_with_recovery(self.discovery,self.out,['BEA','CIMB'],capture)
        self.assertEqual(hits,{'BEA':1,'CIMB':4})

    def test_network_failure_keeps_checkpoint_for_next_invocation(self):
        hits=Counter();offline=[True]
        def capture(discovery,out,banks):
            bank=banks[0];hits[bank]+=1
            if bank=='CIMB' and offline[0]:
                (out/'evidence').mkdir(parents=True);raise ConnectionError('ECONNRESET')
            source_run(out,bank)
        with self.assertRaises(ConnectionError):capture_with_recovery(self.discovery,self.out,['BEA','CIMB'],capture)
        offline[0]=False;capture_with_recovery(self.discovery,self.out,['BEA','CIMB'],capture)
        self.assertEqual(hits,{'BEA':1,'CIMB':2})

    def test_layout_error_does_not_trigger_refresh_or_bypass_verification(self):
        def capture(*args):raise ValueError('CIMB currency order changed')
        with patch('market_rates.source_recovery.refresh_bank') as refresh:
            with self.assertRaisesRegex(ValueError,'currency order'):capture_with_recovery(self.discovery,self.out,['CIMB'],capture)
        refresh.assert_not_called();self.assertFalse((self.out/'run.json').exists())

    def test_modified_successful_source_is_not_silently_reused(self):
        part=self.root/'repairs-parts/repairs-BEA';source_run(part,'BEA')
        (part/'evidence/BEA-source.html').write_text('tampered')
        with self.assertRaisesRegex(ValueError,'来源文件被修改'):
            capture_with_recovery(self.discovery,self.out,['BEA'],lambda *args:None)

    def test_old_model_answer_fails_after_new_capture(self):
        capture_with_recovery(self.discovery,self.out,['CIMB'],lambda d,p,bs:source_run(p,bs[0],'2.00'))
        cfg=dict(text_model='fixture',num_predict=512,num_ctx=32768,think=False,keep_alive=0,timeout_seconds=5)
        old=dict(done=True,done_reason='stop',message={'content':json.dumps({'rows':[['6M','1.00']]})})
        with patch('scripts.verify_board_wave.settings',return_value=cfg),patch('scripts.verify_board_wave.check_model'),patch('scripts.verify_board_wave.response_cache.model_revision',return_value=None),patch('scripts.verify_board_wave.request_json',return_value=old):
            with self.assertRaises(VerificationMismatch):verify(self.out,{})
        self.assertFalse(load(self.out/'wave-checks.json')['passed'])

    def make_probe(self,bad=False):
        async def probe(out,banks,records):
            self.assertEqual(banks,['CIMB']);self.assertEqual(records,[registry()])
            folder=out/'CIMB';folder.mkdir(parents=True)
            data=b'current official source';(folder/'source.txt').write_bytes(data)
            item=dict(id='CIMB',bank='CIMB',status='unavailable' if bad else 'captured',registry=records,
                      hashes={'source.txt':hashlib.sha256(data).hexdigest()})
            save(folder/'source.json',item);save(out/'status.json',[item])
        return probe

    def test_refresh_publishes_new_version_and_keeps_other_bank_and_old_snapshot(self):
        before=load(self.discovery/'status.json')
        (self.discovery/'CIMB').mkdir();(self.discovery/'CIMB/old.txt').write_text('before')
        with patch('scripts.probe_board_all.probe',side_effect=self.make_probe()):
            refresh_bank(self.discovery,'CIMB')
        after=load(self.discovery/'status.json')
        self.assertEqual(after[0],before[0]);self.assertNotEqual(after[1]['id'],before[1]['id'])
        self.assertEqual((self.discovery/'CIMB/old.txt').read_text(),'before')
        self.assertTrue(list((self.discovery/'.refresh').glob('*/transition.json')))

    def test_failed_refresh_does_not_replace_previous_version(self):
        before=(self.discovery/'status.json').read_bytes()
        with patch('scripts.probe_board_all.probe',side_effect=self.make_probe(bad=True)):
            with self.assertRaisesRegex(ValueError,'刷新仍未完整'):refresh_bank(self.discovery,'CIMB')
        self.assertEqual((self.discovery/'status.json').read_bytes(),before)

    def test_transient_refresh_failure_reaches_unified_recovery_without_publishing(self):
        from market_rates.task_recovery import reason
        before=(self.discovery/'status.json').read_bytes()
        async def unavailable(out,banks,records):
            save(out/'status.json',[dict(id='CIMB',bank='CIMB',registry=records,status='unavailable',error='ERR_CONNECTION_RESET')])
        with patch('scripts.probe_board_all.probe',side_effect=unavailable):
            with self.assertRaises(ConnectionError) as error:refresh_bank(self.discovery,'CIMB')
        self.assertEqual(reason(error.exception),'network')
        self.assertEqual((self.discovery/'status.json').read_bytes(),before)
