"""Exercise the production CIMB adapter against a changing local webpage."""
import asyncio
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from tempfile import TemporaryDirectory
from threading import Thread
from unittest import TestCase
from unittest.mock import patch

from market_rates.common import load
from market_rates.source_recovery import capture_with_recovery
from scripts.capture_board_repairs import capture, CIMB_HEADINGS
from scripts.probe_board_all import probe


class BrowserSourceChangeTests(TestCase):
    @classmethod
    def setUpClass(cls):
        cls.rate='1.00';cls.hits=0;cls.reordered=False
        class Handler(BaseHTTPRequestHandler):
            def do_GET(self):
                cls.hits+=1
                body='<html><body><style>table{width:700px}td,th{padding:10px}</style>'
                if cls.reordered:body+='<table><tr><td>Advertisement</td></tr></table>'
                for heading in (list(reversed(CIMB_HEADINGS)) if cls.reordered else CIMB_HEADINGS):
                    body+=f'<h3>{heading}</h3><table><tr><th>Tenure (Month)</th><th>10k</th></tr><tr><td>6 months</td><td>{cls.rate}</td></tr></table>'
                data=(body+'</body></html>').encode()
                self.send_response(200);self.send_header('Content-Length',str(len(data)));self.end_headers();self.wfile.write(data)
            def log_message(self,*args):pass
        cls.server=ThreadingHTTPServer(('127.0.0.1',0),Handler)
        cls.thread=Thread(target=cls.server.serve_forever,daemon=True);cls.thread.start()

    @classmethod
    def tearDownClass(cls):
        cls.server.shutdown();cls.server.server_close();cls.thread.join()

    def test_actual_adapter_refreshes_snapshot_then_recaptures_current_cells(self):
        with TemporaryDirectory() as temp:
            root=Path(temp);discovery=root/'discovery';out=root/'repairs'
            record=dict(bank='CIMB',currency_hint='others',rate_type='board',source_id='CIMB-others-board',
                        url=f'http://127.0.0.1:{self.server.server_port}/board')
            with patch('scripts.probe_board_all.official_url',side_effect=lambda url,bank:url),\
                 patch('scripts.probe_board_all.PAGE_SETTLE_MS',10),\
                 patch.multiple('scripts.capture_board_repairs',PAGE_SETTLE_MS=10,SCROLL_SETTLE_MS=10):
                asyncio.run(probe(discovery,['CIMB'],records=[record]))
                old_status=(discovery/'status.json').read_bytes()
                type(self).rate='2.00'
                type(self).reordered=True
                run=capture_with_recovery(discovery,out,['CIMB'],capture)
            self.assertEqual(len(run['sections']),7)
            self.assertTrue(all(s['rows'][1]==['6 months','2.00'] for s in run['sections']))
            self.assertEqual([s['table'] for s in run['sections']],list(range(7)))
            self.assertEqual([s['dom_table'] for s in run['sections']],list(range(7,0,-1)))
            self.assertNotEqual((discovery/'status.json').read_bytes(),old_status)
            self.assertIn('1.00',(discovery/'CIMB-others-board/source.txt').read_text(encoding='utf8'))
            self.assertEqual(len(list((discovery/'.refresh').glob('*/transition.json'))),1)
            self.assertFalse((out/'wave-checks.json').exists())
            before=type(self).hits
            capture_with_recovery(discovery,out,['CIMB'],capture)
            self.assertEqual(type(self).hits,before)
            state=load(root/'repairs-parts/recovery.json')
            self.assertEqual(state['status'],'captured_pending_verification')
