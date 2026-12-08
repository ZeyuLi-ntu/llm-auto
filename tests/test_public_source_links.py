"""Public inventory follows the registered currencies, without supplying quotes."""
from pathlib import Path
from unittest import TestCase
from unittest.mock import patch

from scripts.collect_public_status import public_sources


class PublicSourceLinksTests(TestCase):
    def sources(self, cells):
        with patch('market_rates.link_registry.read_xlsx', return_value={'Links':cells}), \
             patch('scripts.collect_public_status.bank_in_scope', side_effect=lambda bank:bank=='POSB'):
            return public_sources(Path('nonexistent-test-links.xlsx'))

    def test_current_real_registry_supports_public_inventory(self):
        result=public_sources('inputs/bank-links.xlsx')
        self.assertEqual(result['POSB'],['https://www.posb.com.sg/personal/rates-online/foreign-currency-fixed-deposits.page'])
        self.assertIn('DBS',result)

    def test_moved_edited_link_and_actual_currency_are_used(self):
        result=self.sources({'A120':'posb','B120':'others','C120':'挂牌','D120':'https://www.posb.com.sg/changed-board'})
        self.assertEqual(result,{'POSB':['https://www.posb.com.sg/changed-board']})

    def test_all_registered_board_pages_are_retained_without_promotion_rows(self):
        result=self.sources({'A2':'POSB','B2':'others','C2':'board','D2':'https://www.posb.com.sg/fx',
            'B3':'SGD','C3':'board','D3':'https://www.posb.com.sg/sgd',
            'B4':'SGD','C4':'促销','D4':'https://www.posb.com.sg/promo'})
        self.assertEqual(result['POSB'],['https://www.posb.com.sg/fx','https://www.posb.com.sg/sgd'])

    def test_missing_ambiguous_and_official_domain_checks_remain_active(self):
        invalid=[{'A2':'POSB','B2':'SGD','C2':'促销','D2':'https://www.posb.com.sg/promo'},
            {'A2':'POSB','B2':'others','C2':'board','D2':'https://example.com/rates'},
            {'A2':'POSB','B2':'others','C2':'board','D2':'https://www.posb.com.sg/a',
             'B3':'others','C3':'board','D3':'https://www.posb.com.sg/b'}]
        for cells in invalid:
            with self.subTest(cells=cells),self.assertRaises(ValueError):
                self.sources(cells)
