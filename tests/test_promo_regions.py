"""Business identities for the three promotion pages with unstable DOM IDs."""
import re
import unittest
from unittest.mock import patch

from market_rates.promo_regions import HSBC_CAPTIONS, bea_product_text
from market_rates.remaining_banks import configuration


class PromoRegionTests(unittest.TestCase):
    def config(self, bank):
        with patch('market_rates.remaining_banks.load', return_value={'models': {}}), \
             patch('market_rates.remaining_banks.rate_url', return_value='https://bank.test/rates'), \
             patch('market_rates.remaining_banks.named_url', return_value='https://bank.test/terms'):
            return configuration(bank, 'unused.xlsx')

    def test_bank_configs_use_product_identity_without_generated_ids(self):
        for bank, expected in [('BEA', 1), ('HSBC', 5), ('CITI', 6)]:
            with self.subTest(bank=bank):
                sources = self.config(bank)['sources']
                units = [unit for source in sources for unit in source.get('capture_units', [])]
                self.assertEqual(len(units), expected)
                self.assertTrue(all('semantic' in unit and 'selector' not in unit for unit in units))
                self.assertTrue(all(not source.get('expand_selectors') for source in sources))

    def test_bea_requires_sgd_deposit_and_printed_annual_rate(self):
        self.assertTrue(bea_product_text('Fixed Deposit promotion: 2.00% p.a. For 6 months SGD Fixed Deposit'))
        self.assertFalse(bea_product_text('Fixed Deposit promotion: 2.00% p.a. For 6 months USD Fixed Deposit'))
        self.assertFalse(bea_product_text('Fixed Deposit promotion: SGD Fixed Deposit, terms apply'))

    def test_hsbc_customer_groups_do_not_overlap(self):
        captions = [
            'For Premier Elite customers:',
            'For Premier customers with wealth holdings or Premier FX Engaged customers3:',
            'For Premier customers without wealth holdings：',
            'For Personal Banking customers：',
        ]
        for audience, caption in zip(HSBC_CAPTIONS, captions):
            self.assertEqual([key for key, pattern in HSBC_CAPTIONS.items()
                              if re.search(pattern, caption, re.I)], [audience])


if __name__ == '__main__':
    unittest.main()
