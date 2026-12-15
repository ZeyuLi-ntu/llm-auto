"""Official SGD promotion adapters for the remaining institutions in the templates."""
from market_rates.runtime import bank_links
from .common import load
from .link_registry import rate_url,named_url,bank_link

BANKS={'BEA':'bea-sgd-promo','CITI':'citi-sgd-promo','HSBC':'hsbc-sgd-promo',
       'SingFinance':'singfinance-sgd-online','Singapura Finance':'singapura-sgd-promo','Maybank':'maybank-sgd-standalone'}

def configuration(bank,links=str(bank_links())):
    cfg=load('config/project.local.json');cfg['models'].update(num_ctx=32768,num_predict=8192)
    cfg['browser_channel']='chrome'
    cfg.update(extraction_profile='multi-bank-literal-v1',transcribe_rate_units=True,expected_banks=[bank],products=[],sources=[],
       pdf_rate_products=[],pdf_rate_pages={},tenor_map={},pilot=dict(no_publication=True,scope=bank+' public SGD promotions; unavailable/app-only rates stay missing'))
    pid=BANKS[bank]
    def product(p,name):cfg['products'].append(dict(id=p,bank=bank,name=name,personal_status='unknown',expected=True))
    product(pid,bank+' SGD Fixed Deposit Promotion')
    def unit(selector=None,p=pid,kind='rates',semantic=None):
        value=dict(product_ids=[p],kind=kind)
        if selector:value['selector']=selector
        if semantic:value['semantic']=semantic
        return value
    def source(key,url,units=None,p=pid,**extra):
        from urllib.parse import urlsplit
        s=dict(id=bank+'-'+key,bank=bank,enabled=True,urls=[url],domains=[urlsplit(url).hostname],max_depth=0,max_pages=1,product_ids=[p],settle_ms=2000,**extra)
        if units:s['capture_units']=units
        cfg['sources'].append(s)
    if bank=='BEA':
        source('rates',rate_url(bank,'SGD','promo',links),
            [unit(semantic=dict(kind='bea_banner'))])
        source('terms',named_url('BEA-sgd-terms',links))
    elif bank=='HSBC':
        source('rates',rate_url(bank,'SGD','promo',links),
            [unit(semantic=dict(kind='hsbc_table',audience=audience)) for audience in
             ['premier_elite','premier_wealth','premier_standard','personal']]
            +[unit(kind='terms',semantic=dict(kind='hsbc_terms'))])
        source('terms',named_url('HSBC-sgd-terms',links))
    elif bank=='SingFinance':
        source('rates',rate_url(bank,'SGD','promo',links),
            [dict(**unit('table.pp-table'),table_grid=True),unit('.elementor-element:has(> .e-con-inner > .elementor-element-77ea46a)',kind='terms')])
    elif bank=='Singapura Finance':
        from urllib.parse import urlsplit
        counter_url=rate_url(bank,'SGD','promo',links)
        if urlsplit(counter_url).path.rstrip('/')=='/promotions':counter_url=named_url('Singapura-counter',links)
        source('counter',counter_url,
            [unit('section:has(table)'),unit('h1',kind='terms')])
        online='singapura-sgd-online';product(online,'Vivid Online Fixed Deposit Promotion')
        source('online',named_url('Singapura-online',links),
            [unit('#interest-rates',online),unit('#eligibility',online,'terms')],p=online)
    elif bank=='CITI':
        source('rates',rate_url(bank,'SGD','promo',links),
            [dict(**unit(semantic=dict(kind='citi_new_funds',section='rates')),end_before='tr:has-text("USD")'),
             unit(kind='terms',semantic=dict(kind='citi_new_funds',section='terms'))])
        for suffix,label in [('gold','Citigold'),('private','Citigold Private Client')]:
            bundle='citi-'+suffix+'-investment-bundle';product(bundle,label+' SGD Time Deposit Investment Bundle Promotion')
            source(suffix+'-bundle',rate_url(bank,'SGD','promo',links),
                [unit(p=bundle,semantic=dict(kind='citi_bundle',segment=suffix,section='rates')),
                 unit(p=bundle,kind='terms',semantic=dict(kind='citi_bundle',segment=suffix,section='terms'))],p=bundle)
    elif bank=='Maybank':
        from .link_registry import bank_link
        cfg['browser_channel']='chrome'
        cfg['products'][0]['name']='Maybank SGD Standalone Time Deposit Promotion'
        cfg['link_registry']=bank_link(links,'maybank','SGD','促销',['www.maybank2u.com.sg'])
        cfg['official_section_url']=cfg['link_registry']['url']
        cfg['scope_note']='User 2026-10-01 selected section ii Standalone Time Deposit; exclude Deposits Bundle Promotion.'
        section=dict(start=r'Standalone Time Deposit and Term Deposit-i',end=r'How to place deposit',
            context=r'Singapore Dollar Time Deposit\s*/\s*Term Deposit-i\s*/\s*iSAVvy Time Deposit Promotion',
            table_headers=['Tenure','Promotional Rates'],include_context_in_image=False,
            fallback_table_start=True)
        source('standalone',cfg['official_section_url'],[dict(**unit('body'),section_between=section)])
    return cfg
