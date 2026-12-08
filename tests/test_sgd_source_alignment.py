import unittest
from market_rates.sgd_source_alignment import align_tables

class AlignmentTests(unittest.TestCase):
    def test_singfinance_two_amount_columns_override_incomplete_model_rows(self):
        source='Tenure | Minimum Deposit Amount\n$1,000 | Tenure | $10,000\n1 month | 1.20% p.a. | 1.30% p.a.\n3 months | 1.65% p.a. | 1.75% p.a.'
        model=dict(bank='SingFinance',product_id='singfinance-sgd-online',tenor_value=1,
                   tenor_unit='M',amount_min='1000',amount_max=None,rate_pct='1.2',
                   evidence=[dict(page_id='p',quote='1.20%',locator='model')])
        rows=[model,dict(model,tenor_value=3,amount_min='10000',rate_pct='1.65')]
        pages=[dict(id='p',units=[dict(kind='rates',product_ids=['singfinance-sgd-online'],text=source)])]
        align_tables(rows,[],pages,'llm')
        self.assertEqual([(r['tenor_value'],r['amount_min'],r['amount_max'],r['rate_pct']) for r in rows],
                         [(1,'1000','10000','1.2'),(1,'10000',None,'1.3'),
                          (3,'1000','10000','1.65'),(3,'10000',None,'1.75')])
        with self.assertRaisesRegex(ValueError,'rate row changed'):
            align_tables([model],[],[dict(id='p',units=[dict(kind='rates',product_ids=['singfinance-sgd-online'],
                text=source+'\n6 months | 1.85% p.a.')])],'llm')

    def test_icbc_own_grid_recovers_year_and_missing_tiers(self):
        row=dict(bank='ICBC',product_id='icbc-sgd-promo',tenor_value=36,tenor_unit='M',channel='branch_or_instruction',amount_min='20000',rate_pct='9.99',evidence=[dict(page_id='p')])
        terms=[dict(page_id='p',product_id='icbc-sgd-promo',locator='own.png',text='SGD Counter Promotion Rates Tenor SGD20K (inclusive) to SGD200K SGD200K (inclusive) & Above 1 month 1.10% 1.10% 1 year 1.70% 1.75%')]
        rows=[row];align_tables(rows,terms,[],'llm')
        self.assertEqual(len(rows),4)
        self.assertEqual([(r['tenor_value'],r['rate_pct']) for r in rows],[(1,'1.1'),(1,'1.1'),(12,'1.7'),(12,'1.75')])
        self.assertTrue(all(r['channel']=='branch' for r in rows))
        self.assertEqual(rows[0]['amount_max'],'200000');self.assertFalse(rows[0]['max_inclusive']);self.assertIsNone(rows[-1]['amount_max'])

    def test_printed_thousands_amount(self):
        from market_rates.multi_bank_extractor import parse_money
        self.assertEqual(parse_money('20K'),'20000')
        self.assertEqual(parse_money('S$2.5k'),'2500.0')
        with self.assertRaises(ValueError):parse_money('20KB')

    def test_cimb_uses_row_and_customer_column(self):
        row=dict(bank='CIMB',product_id='cimb-sgd-online',tenor_value=6,tenor_unit='M',audience='preferred',rate_pct='1.4',evidence=[])
        pages=[dict(id='p',units=[dict(kind='rates',product_ids=['cimb-sgd-online'],text='PERSONAL BANKING\nPREFERRED BANKING\n3 Months\t1.35\t1.40\n6 Months\n1.75\n1.80')])]
        rows=[dict(row,tenor_value=t,audience=a,rate_pct=rate,evidence=[]) for t,a,rate in [(3,'personal','1.35'),(3,'preferred','1.4'),(6,'personal','1.75')]]+[row]
        self.assertEqual(len(align_tables(rows,[],pages,'llm')),1);self.assertEqual(row['rate_pct'],'1.8')
        for incomplete in (rows[:-1],[],rows+[dict(row)]):
            with self.assertRaisesRegex(ValueError,'coverage mismatch'):align_tables(incomplete,[],pages,'llm')
        with self.assertRaises(ValueError):align_tables([row],[],pages,'vlm')

    def test_cimb_reordered_customer_columns_use_printed_headings(self):
        rows=[dict(bank='CIMB',product_id='cimb-sgd-online',tenor_value=6,tenor_unit='M',audience=a,rate_pct='1',evidence=[]) for a in ['personal','preferred']]
        pages=[dict(id='p',units=[dict(kind='rates',product_ids=['cimb-sgd-online'],text='PREFERRED BANKING\nPERSONAL BANKING\n6 Months\t1.80\t1.75')])]
        align_tables(rows,[],pages,'llm')
        self.assertEqual([r['rate_pct'] for r in rows],['1.75','1.8'])

    def test_cimb_repairs_model_column_confusion_from_complete_own_table(self):
        source='TENURE PERSONAL BANKING ONLINE PROMO INTEREST RATE (%P.A.) S$10,000 AND ABOVE PREFERRED BANKING ONLINE PROMO INTEREST RATE (%P.A.) S$10,000 AND ABOVE 3 Months 1.35 1.40 6 Months 1.75 1.80'
        model=dict(bank='CIMB',product_id='cimb-sgd-online',product_name='SGD Online Fixed Deposit',
                   currency='SGD',rate_type='promo',tenor_value=3,tenor_unit='M',audience='personal',
                   channel='online',amount_min='10000',amount_max=None,min_inclusive=True,
                   max_inclusive=False,amount_currency='SGD',amount_is_equivalent=False,
                   fresh_funds='unknown',conditions='条款待复核',rate_pct='1.35',rate_basis='annual_nominal',
                   valid_from=None,valid_to=None,availability='available',
                   evidence=[dict(page_id='p',quote='1.35',locator='model')])
        rows=[dict(model,tenor_value=3,audience='personal',rate_pct='1.35'),
              dict(model,tenor_value=6,audience='personal',rate_pct='1.4')]
        pages=[dict(id='p',units=[dict(kind='rates',product_ids=['cimb-sgd-online'],text=source)])]
        changes=align_tables(rows,[],pages,'llm')
        self.assertEqual(len(rows),4)
        self.assertEqual({(r['tenor_value'],r['audience']):r['rate_pct'] for r in rows},
                         {(3,'personal'):'1.35',(3,'preferred'):'1.4',
                          (6,'personal'):'1.75',(6,'preferred'):'1.8'})
        self.assertTrue(all(r['amount_min']=='10000' and r['evidence'][0]['page_id']=='p' for r in rows))
        self.assertEqual(changes[0]['field'],'table_grid')
        with self.assertRaisesRegex(ValueError,'row structure changed'):
            align_tables([dict(model)],[],[dict(id='p',units=[dict(kind='rates',product_ids=['cimb-sgd-online'],
                text=source+' 9 Months 2.00')])],'llm')

    def test_cimb_three_customer_columns_rebuild_every_tenor(self):
        source=('PERSONAL BANKING ONLINE PROMO INTEREST RATE (%P.A.) S$10,000 AND ABOVE '
                'PREFERRED BANKING ONLINE PROMO INTEREST RATE (%P.A.) S$10,000 AND ABOVE '
                'PRIVATE WEALTH BANKING ONLINE PROMO INTEREST RATE (%P.A.) S$10,000 AND ABOVE '
                '3 Months 1.35 1.40 1.45 6 Months 2.20 2.25 2.30')
        model=dict(bank='CIMB',product_id='cimb-sgd-online',product_name='SGD Online Fixed Deposit',
                   currency='SGD',rate_type='promo',tenor_value=3,tenor_unit='M',audience='personal',
                   channel='online',amount_min='10000',amount_max=None,min_inclusive=True,
                   max_inclusive=False,amount_currency='SGD',amount_is_equivalent=False,
                   fresh_funds='unknown',conditions='条款待复核',rate_pct='1.35',rate_basis='annual_nominal',
                   valid_from=None,valid_to=None,availability='available',
                   evidence=[dict(page_id='p',quote='1.35',locator='model')])
        rows=[model]
        pages=[dict(id='p',units=[dict(kind='rates',product_ids=['cimb-sgd-online'],text=source)])]
        align_tables(rows,[],pages,'llm')
        self.assertEqual({(r['tenor_value'],r['audience']):r['rate_pct'] for r in rows},
                         {(3,'personal'):'1.35',(3,'preferred'):'1.4',(3,'private'):'1.45',
                          (6,'personal'):'2.2',(6,'preferred'):'2.25',(6,'private'):'2.3'})

    def test_uob_merged_website_rows_require_matching_own_pdfs(self):
        model=dict(bank='UOB',product_id='uob-sgd-promo',tenor_value=6,tenor_unit='M',
                   amount_min='10000',rate_pct='1.7',valid_from='2026-11-27',valid_to='2026-12-31',
                   evidence=[dict(page_id='web',quote='1.70%',locator='website')])
        pages=[dict(id='web',bank='UOB',url='https://www.uob.com.sg/rates',
                    units=[dict(kind='rates',product_ids=['uob-sgd-promo'],
                                text='6-month Minimum S$10,000 1.70% p.a.\n10-month\n12-month')])]
        for tenor in (6,10,12):
            pages.append(dict(id=str(tenor),bank='UOB',
                url=f'https://www.uob.com.sg/{tenor}-months-sgfd-tnc-cmpg.pdf',
                text=f'“{tenor}-Month Promotional Rate” refers to the promotional interest rate of 1.70% p.a. '
                     'A Fresh Funds deposit of between a minimum sum of SGD10,000 and a maximum sum applies.'))
        rows=[model];align_tables(rows,[],pages,'llm')
        self.assertEqual([(r['tenor_value'],r['rate_pct']) for r in rows],[(6,'1.7'),(10,'1.7'),(12,'1.7')])
        with self.assertRaisesRegex(ValueError,'website tenor rows and own PDFs disagree'):
            align_tables([model],[],pages[:-1],'llm')

    def test_hlf_bound_comes_from_own_text_transcript(self):
        row=dict(bank='HLF',product_id='hlf-branch-promo',tenor_value=9,amount_min='20000',amount_max=None,max_inclusive=False,rate_pct='1.55',evidence=[dict(page_id='p')])
        terms=[dict(page_id='p',product_id='hlf-branch-promo',locator='own.png',text='Deposit Amount\nS$20,000 to < S$100,000\t1.45%\t1.55%\t1.65%\nPublished rates')]
        align_tables([row],terms,[],'llm');self.assertEqual(row['amount_max'],'100000');self.assertFalse(row['max_inclusive'])
        row['rate_pct']='1.99'
        with self.assertRaisesRegex(ValueError,'rate does not match'):align_tables([row],terms,[],'llm')
