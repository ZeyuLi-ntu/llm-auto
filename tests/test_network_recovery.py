import asyncio
from collections import Counter
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
import socket
import sys
from tempfile import TemporaryDirectory
from threading import Thread
from types import SimpleNamespace
from unittest import TestCase
from unittest.mock import Mock, patch

import pymupdf

from market_rates.capture import capture_sources
from market_rates.capture import pdf_seed_url
from market_rates.capture_recovery import recover_pilot_capture, resume_sources
from market_rates.common import digest, load, save
from market_rates.pdf_response import checked_pdf
from market_rates.network_retry import NetworkRetryExhausted, retry_call, retry_async


class NetworkRetryTests(TestCase):
    def test_transient_status_and_reset_retry_then_succeed(self):
        call=Mock(side_effect=[ConnectionError('ECONNRESET'),SimpleNamespace(status=503),SimpleNamespace(status=200)])
        with patch('market_rates.network_retry.time.sleep') as sleep:
            self.assertEqual(retry_call(call,'https://example.test').status,200)
        self.assertEqual(call.call_count,3)
        self.assertEqual([c.args[0] for c in sleep.call_args_list],[2,5])

    def test_exhaustion_is_bounded_and_can_start_a_new_attempt(self):
        call=Mock(side_effect=ConnectionError('ECONNRESET'))
        with patch('market_rates.network_retry.time.sleep'):
            with self.assertRaisesRegex(NetworkRetryExhausted,'继续上次'):
                retry_call(call,'https://example.test')
        self.assertEqual(call.call_count,3)
        call.side_effect=None;call.return_value=SimpleNamespace(status=200)
        self.assertEqual(retry_call(call,'https://example.test').status,200)

    def test_no_retry_for_captcha_missing_source_or_schema_error(self):
        for status in (403,404):
            call=Mock(return_value=SimpleNamespace(status=status))
            self.assertEqual(retry_call(call,'https://example.test').status,status)
            call.assert_called_once()
        call=Mock(side_effect=ValueError('CIMB currency order changed'))
        with self.assertRaises(ValueError):retry_call(call,'https://example.test')
        call.assert_called_once()

    def test_async_discovery_uses_the_same_retry_policy(self):
        calls=[]
        async def request():
            calls.append(1)
            if len(calls)<3:raise ConnectionError('ECONNRESET')
            return SimpleNamespace(status=200)
        with patch('market_rates.network_retry.DELAYS',(0,0)):
            self.assertEqual(asyncio.run(retry_async(request,'https://example.test')).status,200)
        self.assertEqual(len(calls),3)

    def test_old_scb_403_can_retry_only_with_visible_chrome(self):
        with TemporaryDirectory() as temp:
            evidence = Path(temp)
            url = 'https://www.sc.com/sg/save/time-deposits/singapore-dollar-time-deposit/'
            error = 'SCB ' + url + ': ValueError: 页面HTTP 403'
            receipt = dict(pages=[], errors=[error], failures=[dict(
                source_id='scb-sgd-promo', bank='SCB', url=url, depth=0,
                error=error, retryable=False)])
            save(evidence / 'capture.json', receipt)
            config = dict(browser_channel='chrome', sources=[dict(
                id='scb-sgd-promo', bank='SCB', enabled=True,
                urls=[url], domains=['www.sc.com'], max_pages=2)])
            with self.assertRaisesRegex(ValueError, '不能作为断网重试'):
                resume_sources(config, evidence)
            with patch('market_rates.capture.capture_sources', side_effect=RuntimeError('capture started')) as capture:
                with self.assertRaisesRegex(RuntimeError, 'capture started'):
                    resume_sources(config, evidence, retry_scb_403_in_chrome=True)
                capture.assert_called_once()
            config['browser_channel'] = 'chromium'
            with patch('market_rates.capture.capture_sources', side_effect=RuntimeError('visible retry')) as capture:
                with self.assertRaisesRegex(RuntimeError, 'visible retry'):
                    resume_sources(config, evidence)
                self.assertEqual(capture.call_args.args[0]['browser_channel'], 'chrome')
            receipt['failures'][0]['visible_chrome_attempted'] = True
            save(evidence / 'capture.json', receipt)
            with self.assertRaisesRegex(ValueError, '不能作为断网重试'):
                resume_sources(config, evidence)

    def test_other_bank_403_retries_visible_chrome_once(self):
        with TemporaryDirectory() as temp:
            evidence=Path(temp)
            url='https://example.test/rates'
            error='RHB '+url+': ValueError: 页面HTTP 403'
            failure=dict(source_id='rhb-rates',bank='RHB',url=url,depth=0,
                         error=error,retryable=False,visible_chrome_attempted=False)
            save(evidence/'capture.json',dict(pages=[],errors=[error],failures=[failure]))
            config=dict(sources=[dict(id='rhb-rates',bank='RHB',enabled=True,
                                      urls=[url],domains=['example.test'],max_pages=1)])
            with patch('market_rates.capture.capture_sources',side_effect=RuntimeError('started')) as capture:
                with self.assertRaisesRegex(RuntimeError,'started'):
                    resume_sources(config,evidence)
                self.assertEqual(capture.call_args.args[0]['browser_channel'],'chrome')
            failure['visible_chrome_attempted']=True
            save(evidence/'capture.json',dict(pages=[],errors=[error],failures=[failure]))
            with self.assertRaisesRegex(ValueError,'不能作为断网重试'):
                resume_sources(config,evidence)

    def test_saved_hlb_567_retries_only_failed_sources_in_visible_chrome(self):
        with TemporaryDirectory() as temp:
            evidence=Path(temp)
            base='https://www.hlbank.com.sg'
            for suffix,marker in [('/rates','页面HTTP 567'),('/terms.pdf','PDF HTTP 567')]:
                url=base+suffix
                error='HLB '+url+': ValueError: '+marker
                failure=dict(source_id='HLB-'+suffix.strip('/'),bank='HLB',url=url,depth=0,
                             error=error,retryable=False,visible_chrome_attempted=False)
                save(evidence/'capture.json',dict(pages=[],errors=[error],failures=[failure]))
                config=dict(sources=[dict(id=failure['source_id'],bank='HLB',enabled=True,
                                          urls=[url],domains=['www.hlbank.com.sg'],max_pages=1)])
                with patch('market_rates.capture.capture_sources',side_effect=RuntimeError('visible capture')) as capture:
                    with self.assertRaisesRegex(RuntimeError,'visible capture'):
                        resume_sources(config,evidence)
                    self.assertEqual(capture.call_args.args[0]['browser_channel'],'chrome')
                    self.assertEqual(capture.call_args.args[0]['sources'][0]['urls'],[url])
                failure['visible_chrome_attempted']=True
                save(evidence/'capture.json',dict(pages=[],errors=[error],failures=[failure]))
                with self.assertRaisesRegex(ValueError,'不能作为断网重试'):
                    resume_sources(config,evidence)

    def test_pdf_seed_requires_registered_unique_same_domain_page(self):
        pdf=dict(id='CIMB-terms',bank='CIMB',domains=['www.cimb.com.sg'],
                 urls=['https://www.cimb.com.sg/terms.pdf'])
        page=dict(id='CIMB-rates',bank='CIMB',urls=['https://www.cimb.com.sg/rates'])
        self.assertEqual(pdf_seed_url(dict(sources=[page,pdf]),pdf),page['urls'][0])
        other=dict(id='CIMB-other',bank='CIMB',urls=['https://www.cimb.com.sg/other'])
        self.assertIsNone(pdf_seed_url(dict(sources=[page,other,pdf]),pdf))
        pdf['pdf_seed_url']='https://unregistered.test/rates'
        self.assertIsNone(pdf_seed_url(dict(sources=[page,pdf]),pdf))

    def test_pdf_validator_rejects_html_200(self):
        response=SimpleNamespace(status=200,headers={'content-type':'text/html'},body=lambda:b'<html>blocked</html>')
        with self.assertRaisesRegex(ValueError,'附件不是PDF.*text/html'):
            checked_pdf(response)


class RealBrowserRecoveryTests(TestCase):
    @classmethod
    def setUpClass(cls):
        with pymupdf.open() as doc:
            doc.new_page().insert_text((40,40),'Fixture terms: 6 months, rate 1.20%')
            cls.pdf=doc.tobytes()
        cls.hits=Counter();cls.offline=True
        class Handler(BaseHTTPRequestHandler):
            def do_GET(self):
                cls.hits[self.path]+=1
                if self.path=='/headless-denied' and 'HeadlessChrome' in self.headers.get('User-Agent',''):
                    self.send_response(403);self.end_headers();return
                if self.path=='/session.pdf' and self.headers.get('Referer')!=cls.base+'/seed':
                    payload=b'<html>session required</html>'
                    self.send_response(200);self.send_header('Content-Type','text/html')
                    self.send_header('Content-Length',str(len(payload)));self.end_headers();self.wfile.write(payload)
                    return
                if self.path=='/session-567.pdf' and self.headers.get('Referer')!=cls.base+'/seed':
                    self.send_response(567);self.end_headers();return
                if self.path=='/flaky' and cls.hits[self.path]<3:
                    self.send_response(503);self.end_headers();return
                if self.path in ('/terms.pdf','/branch') and cls.offline:
                    self.connection.shutdown(socket.SHUT_RDWR);self.connection.close();return
                payload=cls.pdf if self.path.endswith('.pdf') else b'<html><body><table><tr><td>6 months</td><td>1.20%</td></tr></table></body></html>'
                if self.path=='/crawl-root':payload=b'<html><body><a href="/branch">deposit rates</a></body></html>'
                if self.path=='/branch':payload=b'<html><body>1.20% <a href="/too-deep">deposit rates</a></body></html>'
                self.send_response(200)
                self.send_header('Content-Type','application/pdf' if self.path.endswith('.pdf') else 'text/html')
                self.send_header('Content-Length',str(len(payload)));self.end_headers();self.wfile.write(payload)
            def log_message(self,*args):pass
        cls.server=ThreadingHTTPServer(('127.0.0.1',0),Handler)
        cls.thread=Thread(target=cls.server.serve_forever,daemon=True);cls.thread.start()
        cls.base=f'http://127.0.0.1:{cls.server.server_port}'

    @classmethod
    def tearDownClass(cls):
        cls.server.shutdown();cls.server.server_close();cls.thread.join()

    def setUp(self):
        self.hits.clear();type(self).offline=True
        tmp=TemporaryDirectory();self.addCleanup(tmp.cleanup);self.root=Path(tmp.name)
        for target,values in [('market_rates.capture',dict(PAGE_SETTLE_MS=10,SCROLL_SETTLE_MS=10)),
                              ('market_rates.network_retry',dict(DELAYS=(0,0)))]:
            p=patch.multiple(target,**values);p.start();self.addCleanup(p.stop)

    def configuration(self,paths):
        return dict(sources=[dict(id='fixture',bank='SCB',enabled=True,domains=['127.0.0.1'],
                                 urls=[self.base+p for p in paths],max_depth=0,max_pages=8)])

    def test_real_chromium_retries_http_503(self):
        pages,errors=capture_sources(self.configuration(['/flaky']),self.root/'evidence')
        self.assertEqual(errors,[]);self.assertEqual(len(pages),1)
        self.assertEqual(self.hits['/flaky'],3)

    def test_pdf_html_200_uses_same_domain_page_then_validates_pdf(self):
        config=dict(sources=[dict(id='OCBC-rates',bank='OCBC',enabled=True,
                                  domains=['127.0.0.1'],urls=[self.base+'/seed'],max_depth=0,max_pages=1),
                             dict(id='OCBC-terms-0',bank='OCBC',enabled=True,
                                  domains=['127.0.0.1'],urls=[self.base+'/session.pdf'],max_depth=0,max_pages=1)])
        pages,errors=capture_sources(config,self.root/'evidence')
        self.assertEqual(errors,[])
        self.assertEqual(len(pages),2)
        self.assertEqual(self.hits['/session.pdf'],2)
        self.assertTrue(list((self.root/'evidence').glob('*.pdf')))

    def test_visible_chrome_pdf_567_uses_registered_page_session(self):
        config=dict(browser_channel='chrome',sources=[
            dict(id='HLB-rates',bank='HLB',enabled=True,domains=['127.0.0.1'],
                 urls=[self.base+'/seed'],max_depth=0,max_pages=1),
            dict(id='HLB-terms',bank='HLB',enabled=True,domains=['127.0.0.1'],
                 urls=[self.base+'/session-567.pdf'],max_depth=0,max_pages=1)])
        pages,errors=capture_sources(config,self.root/'evidence')
        self.assertEqual(errors,[])
        self.assertEqual(len(pages),2)
        self.assertEqual(self.hits['/session-567.pdf'],2)

    def test_non_scb_403_auto_recovers_with_visible_chrome(self):
        pages,errors=capture_sources(self.configuration(['/headless-denied']),self.root/'evidence')
        self.assertEqual(errors,[])
        self.assertEqual(len(pages),1)
        self.assertEqual(self.hits['/headless-denied'],2)
        receipt=load(self.root/'evidence/capture.json')
        self.assertEqual(len(receipt['previous_errors']),1)

    def test_pdf_reset_resume_only_downloads_failed_source_and_invalidates_old_model(self):
        config=self.configuration(['/good','/terms.pdf'])
        pages,errors=capture_sources(config,self.root/'evidence')
        self.assertEqual(len(pages),1);self.assertEqual(len(errors),1)
        self.assertEqual(self.hits['/terms.pdf'],3)
        before={p.name:p.read_bytes() for p in (self.root/'evidence').iterdir() if p.name.startswith(pages[0]['id'])}
        save(self.root/'run.json',dict(pages=pages,errors=errors,evidence_hash=digest(pages),metadata=[],llm={'stale':True}))
        save(self.root/'config.snapshot.json',config)
        save(self.root/'model-llm.json',{'result':'stale'})
        # Also migrate pre-upgrade receipts, which had only error strings.
        receipt=load(self.root/'evidence/capture.json');receipt.pop('failures')
        save(self.root/'evidence/capture.json',receipt)
        # A first continue while still offline must remain failed, not clear errors.
        with self.assertRaisesRegex(ValueError,'仍有来源'):recover_pilot_capture(self.root)
        self.assertEqual(self.hits['/good'],1)
        type(self).offline=False
        from scripts.run_next_bank_pilot import main as resume_next
        with patch.object(sys,'argv',['run_next','--out',str(self.root),'--resume','--capture-only']):
            resume_next()
        run=load(self.root/'run.json')
        self.assertEqual(run['errors'],[]);self.assertEqual(len(run['pages']),2)
        self.assertNotIn('llm',run);self.assertFalse((self.root/'model-llm.json').exists())
        self.assertEqual(len(list(self.root.glob('model-llm.json-failed-*'))),1)
        self.assertEqual(self.hits['/good'],1)
        self.assertTrue(list((self.root/'evidence/.recovery').glob('*/before.json')))
        for name,data in before.items():self.assertEqual((self.root/'evidence'/name).read_bytes(),data)
        counts=self.hits.copy();recover_pilot_capture(self.root);self.assertEqual(counts,self.hits)
        # The other SGD entry points share the same resumable source path.
        from scripts.run_three_bank_pilot import main as resume_three
        from scripts.run_scb_pilot import main as resume_scb
        for resume in (resume_three,resume_scb):
            with patch.object(sys,'argv',['resume','--out',str(self.root),'--resume','--capture-only']):resume()
        self.assertEqual(counts,self.hits)

    def test_changed_successful_evidence_stops_resume(self):
        config=self.configuration(['/good','/terms.pdf'])
        pages,errors=capture_sources(config,self.root/'evidence')
        save(self.root/'run.json',dict(pages=pages,errors=errors,evidence_hash=digest(pages)))
        save(self.root/'config.snapshot.json',config)
        (self.root/'evidence'/(pages[0]['id']+'.txt')).write_text('changed',encoding='utf8')
        type(self).offline=False
        with self.assertRaisesRegex(ValueError,'文字文件被修改'):recover_pilot_capture(self.root)

    def test_repeated_resume_preserves_link_depth_and_never_redownloads_success(self):
        config=self.configuration(['/crawl-root']);config['sources'][0]['max_depth']=1
        pages,errors=capture_sources(config,self.root/'evidence')
        save(self.root/'run.json',dict(pages=pages,errors=errors,evidence_hash=digest(pages)))
        save(self.root/'config.snapshot.json',config)
        with self.assertRaisesRegex(ValueError,'仍有来源'):recover_pilot_capture(self.root)
        type(self).offline=False
        run,_=recover_pilot_capture(self.root)
        self.assertEqual(len(run['pages']),2);self.assertEqual(run['errors'],[])
        self.assertEqual(self.hits['/crawl-root'],1);self.assertEqual(self.hits['/too-deep'],0)
