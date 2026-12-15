"""UOB / ICBC / BOC: discover current public promotion pages from the link book."""
from market_rates.network_retry import goto as network_goto
from market_rates.browser_wait import PAGE_LOAD_TIMEOUT_MS, CONTENT_TIMEOUT_MS, SCREENSHOT_TIMEOUT_MS, PAGE_SETTLE_MS, SCROLL_SETTLE_MS
from datetime import datetime,timezone,timedelta
from pathlib import Path
import re
from urllib.parse import urlsplit
from market_rates.common import load,save
from market_rates.capture import allowed
from market_rates.link_registry import bank_link
from market_rates.boc_discovery import latest_promotion_url

BANKS={'UOB':('uob-sgd-promo','UOB SGD Fixed Deposit Promotion'),
       'ICBC':('icbc-sgd-promo','ICBC SGD Fixed Deposit Promotion'),
       'BOC':('boc-sgd-mobile','BOC SGD Mobile Fixed Deposit')}
BOC_WELCOME_TABLE='.trs_editor_view > table:has-text("仅限新客户")'
BOC_MOBILE_TABLE='.trs_editor_view > table:has-text("手机银行"):has-text("新元"):not(:has-text("仅限新客户"))'
BOC_MOBILE_TERMS='.trs_editor_view > ul:has-text("定期存款促销利率有效期")'

def configuration(links,out):
    from playwright.sync_api import sync_playwright
    cfg=load('config/project.local.json');cfg['models'].update(num_ctx=32768,num_predict=8192)
    cfg['browser_channel']='chrome'
    cfg.update(extraction_profile='multi-bank-literal-v1',transcribe_rate_units=True,expected_banks=list(BANKS),products=[],sources=[],
       tenor_map={'UOB/uob-sgd-promo/10M':'9M','BOC/boc-sgd-welcome/4M':'3M','BOC/boc-sgd-welcome/8M':'9M'},
       pilot=dict(no_publication=True,scope='UOB, ICBC, BOC SGD flat-rate promotions; board and step-up excluded'))
    out=Path(out);out.mkdir(parents=True)
    today=datetime.now(timezone(timedelta(hours=8))).strftime('%Y%m%d')
    with sync_playwright() as pw:
        browser=pw.chromium.launch(channel='chrome',headless=False,args=['--start-minimized'])
        try:
            for bank,(pid,name) in BANKS.items():
                origin=bank_link(links,bank,'SGD','promo');cfg.setdefault('link_origins',[]).append(origin)
                url=origin['url'];domain=urlsplit(url).hostname
                domains=[domain]+(['v.icbc.com.cn'] if bank=='ICBC' else [])
                cfg['products'].append(dict(id=pid,bank=bank,name=name,personal_status='unknown',expected=True))
                page=browser.new_page(viewport={'width':1440,'height':1100},locale='en-SG')
                try:
                    def guard(route):
                        if route.request.is_navigation_request() and not allowed(route.request.url,domains):route.abort()
                        else:route.continue_()
                    page.route('**/*',guard)
                    response=network_goto(page,url,wait_until='domcontentloaded',timeout=PAGE_LOAD_TIMEOUT_MS)
                    page.wait_for_timeout(PAGE_SETTLE_MS)
                    if not response or response.status>=400:raise ValueError('Official page unavailable: '+url)
                    refs=page.locator('a[href]').evaluate_all('els=>els.map(e=>({text:e.innerText,url:e.href}))')
                    save(out/(bank+'.json'),dict(url=url,links=refs,captured_at=datetime.now(timezone.utc).isoformat()))
                    if bank=='BOC':
                        url=latest_promotion_url(refs,today)
                        article=network_goto(page,url,wait_until='domcontentloaded',timeout=PAGE_LOAD_TIMEOUT_MS)
                        if not article or article.status>=400:raise ValueError('Official BOC article unavailable: '+url)
                        welcome_count=page.locator(BOC_WELCOME_TABLE).count()
                        mobile_count=page.locator(BOC_MOBILE_TABLE).count()
                        if welcome_count>1 or mobile_count!=1:
                            raise ValueError('BOC product table missing or ambiguous: '+url)
                finally:page.close()
                def source(key,u,**extra):
                    if not allowed(u,domains):raise ValueError('Unregistered official campaign domain: '+u)
                    return dict(id=key,bank=bank,enabled=True,urls=[u],domains=domains,max_depth=0,max_pages=1,product_ids=[pid],**extra)
                def unit(selector,product=pid,kind='rates'):return dict(selector=selector,product_ids=[product],kind=kind)
                if bank=='UOB':
                    cfg['sources'].append(source('UOB-rates',url,capture_units=[unit('#rates.uob-adaptive-table .desktop-table-container')],settle_ms=1500,dismiss_selectors=['.dy-custom-close-btn:visible']))
                    for tenor in [6,10,12]:
                        urls=list(dict.fromkeys(v['url'] for v in refs if v['text'].strip()==f'{tenor}-month Promotional Interest Rate'))
                        if len(urls)!=1:raise ValueError('Missing/ambiguous UOB terms')
                        s=source(f'UOB-terms-{tenor}',urls[0]);s['tenor_scope']=tenor;cfg['sources'].append(s)
                elif bank=='ICBC':
                    cfg['sources'].append(source('ICBC-rates',url,capture_units=[
                        unit('#AD5con1 table:not(:has(table)):has-text("Counter Promotion")'),
                        unit('#AD5con1 table:not(:has(table)):has-text("E-Banking")')]))
                    urls=list(dict.fromkeys(v['url'] for v in refs if urlsplit(v['url']).path.endswith('/1fixeddepositpromotion.pdf')))
                    if len(urls)!=1:raise ValueError('Missing ICBC fixed deposit terms')
                    cfg['sources'].append(source('ICBC-terms',urls[0]))
                else:
                    units=[
                        dict(**unit(BOC_MOBILE_TABLE),end_before='tr:has(td:text-is("美元"))',end_before_text='美元'),
                        unit(BOC_MOBILE_TERMS,pid,'terms')]
                    if welcome_count:
                        welcome='boc-sgd-welcome'
                        cfg['products'].append(dict(id=welcome,bank=bank,name='BOC New Customer SGD Fixed Deposit',personal_status='unknown',expected=True))
                        units.insert(0,unit(BOC_WELCOME_TABLE,welcome))
                        units.append(unit(BOC_MOBILE_TERMS,welcome,'terms'))
                    else:
                        cfg['tenor_map']={k:v for k,v in cfg['tenor_map'].items() if not k.startswith('BOC/boc-sgd-welcome/')}
                    cfg['sources'].append(source('BOC-rates',url,device_scale_factor=3,capture_units=units))
        finally:browser.close()
    return cfg

if __name__=='__main__':
    # Reuse the checked extraction/resume/evidence orchestration, not its bank config.
    import scripts.run_next_bank_pilot as runner
    runner.BANKS=BANKS;runner.configuration=configuration;runner.main()
