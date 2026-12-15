"""Capture official public pages without inventing promotional quote rows."""
import argparse
from datetime import datetime,timezone
from pathlib import Path
from market_rates.capture import capture_sources
from market_rates.common import save
from market_rates.pipeline import evidence_index
from market_rates.workbook_policy import bank_in_scope

from market_rates.link_registry import rate_url,named_url,entries

def public_sources(path=None):
    from market_rates.runtime import bank_links
    path=path or bank_links()
    keys={'DBS':['DBS-public'],'POSB':[],'MARI':['MARI-product','MARI-promo'],'TRUST':['TRUST-public']}
    sources={}
    for bank,names in keys.items():
        if not bank_in_scope(bank):continue
        if bank=='POSB':
            # This inventory records public evidence only. Use the board pages
            # actually registered by the user; never assume an SGD row exists.
            rows=[r for r in entries(path) if r['bank']=='POSB' and r['rate_type']=='board']
            if not rows:raise ValueError('POSB 挂牌公开来源链接缺失，请检查利率链接表')
            sources[bank]=list(dict.fromkeys(rate_url(bank,r['currency_hint'],'board',path) for r in rows))
        else:
            sources[bank]=[named_url(key,path) for key in names]
    return sources


def collect(out):
    from urllib.parse import urlsplit
    out=Path(out)
    if out.exists():raise ValueError('请选择新证据目录')
    cfg=dict(browser_channel='chrome',sources=[dict(id='public-'+bank,bank=bank,enabled=True,urls=urls,
      domains=sorted({urlsplit(u).hostname for u in urls}),max_depth=0,max_pages=len(urls),product_ids=[],settle_ms=1500)
      for bank,urls in public_sources().items() if bank_in_scope(bank)])
    pages,errors=capture_sources(cfg,out/'evidence');evidence_index(pages,out/'evidence')
    save(out/'status.json',dict(captured_at=datetime.now(timezone.utc).isoformat(),pages=pages,errors=errors,
      note='只登记官方页面证据；未生成报价，未宣称已覆盖 App、登录后或非公开优惠。'))
    print({'pages':len(pages),'errors':errors})

if __name__=='__main__':
    p=argparse.ArgumentParser();p.add_argument('--out',required=True);a=p.parse_args();collect(a.out)
