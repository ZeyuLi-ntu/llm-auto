"""Real Chromium regression tests for the generic HTML/PDF evidence path."""
import hashlib
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from tempfile import TemporaryDirectory
from threading import Thread
from unittest import TestCase
from unittest.mock import patch

import pymupdf

from market_rates.capture import capture_sources


class CaptureSourcesTests(TestCase):
    @classmethod
    def setUpClass(cls):
        with pymupdf.open() as doc:
            doc.new_page().insert_text((50, 50), 'PDF terms only: 12 months')
            pdf = doc.tobytes()
        html = b'''<!doctype html><style>table{width:600px}td,th{padding:20px}</style>
          <div>Outside product region: 99.99%</div>
          <button id="open" onclick="document.querySelector('#rates').hidden=false">Open rates</button>
          <table id="rates" hidden><tr><th rowspan="2">SGD</th><th>Tenor</th><th>Rate</th></tr>
          <tr><td>6 months</td><td>1.20%</td></tr><tr id="other"><td>USD</td><td>12 months</td><td>2.30%</td></tr></table>
          <div class="duplicate">First</div><div class="duplicate">Second</div>
          <div style="height:1600px"></div><div id="lazy"></div>
          <script>addEventListener('scroll',()=>{if(scrollY>0)document.querySelector('#lazy').textContent='Lazy rate 1.30%';});</script>'''

        class Handler(BaseHTTPRequestHandler):
            def do_GET(self):
                if self.path == '/redirect':
                    self.send_response(302)
                    self.send_header('Location', '/rates')
                    self.end_headers()
                    return
                data = pdf if self.path.endswith('.pdf') else html
                if self.path=='/boc':
                    data='''<!doctype html><meta charset="utf-8"><style>td,th{padding:10px}</style><div class="trs_editor_view">
                    <table><tr><td>Advertisement 99.99%</td></tr></table>
                    <table><tr><th>手机银行</th><th>期限</th><th>年利率</th></tr><tr><td>新元</td><td>6个月</td><td>1.70%</td></tr><tr><td>美元</td><td>6个月</td><td>9.99%</td></tr></table>
                    <table><tr><th>手机银行 仅限新客户</th><th>期限</th><th>年利率</th></tr><tr><td>新元</td><td>4个月</td><td>2.08%</td></tr></table></div>'''.encode('utf8')
                self.send_response(200)
                self.send_header('Content-Type', 'application/pdf' if self.path.endswith('.pdf') else 'text/html; charset=utf-8')
                self.end_headers()
                self.wfile.write(data)

            def log_message(self, *args):
                pass

        cls.server = ThreadingHTTPServer(('127.0.0.1', 0), Handler)
        cls.thread = Thread(target=cls.server.serve_forever, daemon=True)
        cls.thread.start()
        cls.base = f'http://127.0.0.1:{cls.server.server_port}'

    @classmethod
    def tearDownClass(cls):
        cls.server.shutdown()
        cls.server.server_close()
        cls.thread.join()

    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.out = Path(tmp.name) / 'evidence'
        # The local fixture is deterministic; keep production bank waits unchanged.
        waits = patch.multiple('market_rates.capture', PAGE_SETTLE_MS=100, SCROLL_SETTLE_MS=100)
        waits.start()
        self.addCleanup(waits.stop)

    def capture(self, paths=('/rates',), **options):
        source = dict(id='fixture', bank='SCB', enabled=True, domains=['127.0.0.1'],
                      urls=[self.base + p for p in paths], max_pages=len(paths), max_depth=0,
                      expand_selectors=['#open'])
        source.update(options)
        return capture_sources({'sources': [source]}, self.out)

    def assert_integrity(self, page, images=1):
        self.assertTrue(page['ok'])
        self.assertTrue(page['complete'])
        self.assertEqual(page['sha256'], hashlib.sha256(page['text'].encode()).hexdigest())
        self.assertEqual((self.out / (page['id'] + '.txt')).read_text('utf8'), page['text'])
        self.assertEqual(len(page['images']), images)
        for name in page['images']:
            self.assertTrue(name.startswith(page['id']))
            self.assertEqual(page['image_hashes'][name], hashlib.sha256((self.out / name).read_bytes()).hexdigest())

    def test_first_html_has_text_final_url_and_one_overview(self):
        pages, errors = self.capture(('/redirect',))
        self.assertEqual(errors, [])
        self.assertEqual(len(pages), 1)
        page = pages[0]
        self.assert_integrity(page)
        self.assertEqual(page['url'], self.base + '/rates')
        self.assertEqual(page['requested_url'], self.base + '/redirect')
        self.assertEqual(page['capture_scope'], 'full_page')
        self.assertIn('1.20%', page['text'])
        self.assertIn('Lazy rate 1.30%', page['text'])
        self.assertTrue((self.out / (page['id'] + '.html')).exists())
        self.assertTrue(page['images'][0].endswith('_overview.png'))

    def test_pdf_then_html_then_pdf_never_reuses_previous_evidence(self):
        pages, errors = self.capture(('/first.pdf', '/rates', '/last.pdf'))
        self.assertEqual(errors, [])
        self.assertEqual(len(pages), 3)
        for page in pages:
            self.assert_integrity(page)
            if page['requested_url'].endswith('.pdf'):
                self.assertEqual(page['capture_scope'], 'pdf')
                self.assertIn('PDF terms only', page['text'])
                self.assertNotIn('1.20%', page['text'])
            else:
                self.assertIn('1.20%', page['text'])
                self.assertNotIn('PDF terms only', page['text'])
        self.assertEqual(len({i for p in pages for i in p['images']}), 3)

    def test_configured_region_retains_only_product_text(self):
        pages, errors = self.capture(capture_selectors=['#rates'])
        self.assertEqual(errors, [])
        page = pages[0]
        self.assert_integrity(page)
        self.assertEqual(page['capture_scope'], 'configured_regions')
        self.assertIn('1.20%', page['text'])
        self.assertNotIn('99.99%', page['text'])
        self.assertIn('99.99%', (self.out / (page['id'] + '.full.txt')).read_text('utf8'))

    def test_unit_expands_merged_headers_with_one_table_overview(self):
        unit = dict(selector='#rates', product_ids=['sgd'], table_grid=True)
        pages, errors = self.capture(capture_units=[unit])
        self.assertEqual(errors, [])
        page = pages[0]
        self.assert_integrity(page)
        self.assertEqual(page['capture_scope'], 'configured_units')
        self.assertIn('SGD | 6 months | 1.20%', page['text'])
        self.assertEqual(page['units'][0]['text'], page['text'])
        self.assertEqual(page['units'][0]['image'], page['images'][0])

    def test_currency_boundary_excludes_next_currency(self):
        unit = dict(selector='#rates', product_ids=['sgd'], end_before='#other', end_before_text='USD')
        pages, errors = self.capture(capture_units=[unit])
        self.assertEqual(errors, [])
        self.assert_integrity(pages[0])
        self.assertIn('SGD | 6 months | 1.20%', pages[0]['text'])
        self.assertNotIn('USD', pages[0]['text'])
        self.assertNotIn('2.30%', pages[0]['text'])

    def test_missing_region_fails_without_capturing_unrelated_rates(self):
        pages, errors = self.capture(capture_selectors=['#removed'])
        self.assertEqual(pages, [])
        self.assertEqual(len(errors), 1)
        self.assertIn('未唯一匹配或不可见', errors[0])

    def test_ambiguous_region_fails_without_guessing(self):
        pages, errors = self.capture(capture_selectors=['.duplicate'])
        self.assertEqual(pages, [])
        self.assertEqual(len(errors), 1)
        self.assertIn('未唯一匹配或不可见', errors[0])

    def test_boc_customer_tables_reorder_without_mixing_currency_or_audience(self):
        from scripts.run_expansion_bank_pilot import BOC_WELCOME_TABLE,BOC_MOBILE_TABLE
        units=[dict(selector=BOC_WELCOME_TABLE,product_ids=['welcome']),dict(selector=BOC_MOBILE_TABLE,product_ids=['mobile'],end_before='tr:has(td:text-is("美元"))',end_before_text='美元')]
        pages,errors=self.capture(('/boc',),capture_units=units,expand_selectors=[])
        self.assertEqual(errors,[]);self.assert_integrity(pages[0],images=2)
        selected=pages[0]['units']
        self.assertIn('2.08%',selected[0]['text']);self.assertNotIn('1.70%',selected[0]['text'])
        self.assertIn('1.70%',selected[1]['text']);self.assertNotIn('2.08%',selected[1]['text'])
        self.assertNotIn('9.99%',pages[0]['text']);self.assertNotIn('99.99%',pages[0]['text'])
