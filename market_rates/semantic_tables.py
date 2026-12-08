"""Resolve bank tables by their business labels, never their DOM position.

The numeric slot is a stable adapter identity (e.g. USD), not a table index.
Ambiguous/missing identities stop publication; rates never determine identity.
"""
import re
from .source_recovery import SourceChanged

TABLE_META = r"""t=>({rows:[...t.rows].map(r=>[...r.cells].map(c=>c.innerText.trim()).filter(Boolean)).filter(r=>r.length),
 text:t.innerText,heading:(document.evaluate('preceding::h3[1]',t,null,XPathResult.FIRST_ORDERED_NODE_TYPE,null).singleNodeValue?.textContent||'').trim(),
 visible:!!(t.getBoundingClientRect().width&&t.getBoundingClientRect().height)})"""
CIMB=['US Dollar','Sterling Pound','Australian Dollar','New Zealand Dollar','Euro','Canadian Dollar','Renminbi (Offshore)']
SCB=['U.S. DOLLARS','STERLING POUNDS','AUSTRALIAN DOLLARS','NEW ZEALAND DOLLARS','EURO','CANADIAN DOLLARS','HONGKONG DOLLARS','CHINESE REMINBI (CNH)']

def clean(value):
    return re.sub(r'\s+',' ',str(value)).strip().casefold()

def matches(key,slot,item):
    rows=item.get('rows',[])
    if not rows:return False
    first=clean(rows[0][0]); header=' | '.join(clean(c) for r in rows[:2] for c in r)
    if key=='CIMB-others-board':return clean(item.get('heading',''))==clean(CIMB[slot]) and first=='tenure (month)'
    if key=='SCB-others-board':return first==clean(SCB[slot])
    if key=='BEA-others-board':
        label=clean(rows[1][0]) if len(rows)>1 else ''
        return first=='currency' and label==('minimum (equivalent) personal / corporate' if slot==0 else 'minimum')
    if key=='BEA-SGD-board':return first=='terms' and 'deposit amount' in header
    if key=='Maybank-others-board':
        title={3:'Singapore Dollar Time Deposit (%p.a.)',5:'Foreign Currency Time Deposit (% p.a.) - Tier 1',7:'Foreign Currency Time Deposit (% p.a.) - Tier 2',9:'Foreign Currency Time Deposit (% p.a.) - Tier 3'}[slot]
        return first==clean(title)
    if key=='SCB-SGD-board':return first.startswith('new time deposit placements' if slot==0 else 'existing time deposit-')
    if key=='CITI-SGD-board':return first=='placement amount' and '1 to 2 weeks' in header
    if key=='DBS-SGD-board':return first=='period' and '$1,000' in header
    if key=='HSBC-SGD-board':
        return first=='placement amount' and len(rows[0])>2 and 'sgd5,000' in header and 'hsbc personal banking interest rates' in clean(item.get('text',''))
    if key=='UOB-SGD-board':return first=='tenor (% p.a.)'
    if key=='SingFinance-SGD-board':return first=='tenure' and clean(rows[0][-1])=='deposit amount'
    if key=='Singapura Finance-SGD-board':return first=='months' and 'less than' in header
    if key=='HLF-SGD-board':return 'board' in header and ('month' in header or 'tenure' in header)
    if key=='OCBC-SGD-board':return bool(re.fullmatch(r'(?:tenure|tenor)\s*\(months?\)',first)) and 's$5,000' in header
    if key=='ICBC-others-board':return first.startswith('tenor') and 'sgd' in header
    raise ValueError('未登记内容定位规则：'+key)

def choose(items,key,slot,*,visible=False):
    found=[t for t in items if (not visible or t.get('visible')) and matches(key,slot,t)]
    if len(found)!=1:raise ValueError(f'内容定位不唯一：{key} / {slot}，匹配 {len(found)} 张表；不会按旧位置猜测')
    return found[0]

def locate(page,source,key,slot,*,compare=True):
    items=[dict(t.evaluate(TABLE_META),index=i) for i,t in enumerate(page.locator('table').all())]
    live=choose(items,key,slot,visible=True)
    if compare:
        if key=='CIMB-others-board' and not any(t.get('heading') for t in source['tables']):
            candidates=[t for t in source['tables'] if t.get('rows')==live['rows']]
            if len(candidates)!=1:raise SourceChanged(source['bank'],key)
            old=candidates[0]
        else:old=choose(source['tables'],key,slot)
        if [[clean(c) for c in r] for r in live['rows']]!=[[clean(c) for c in r] for r in old['rows']]:
            raise SourceChanged(source['bank'],key)
    return page.locator('table').nth(live['index']),live

def under_heading(candidates,title):
    found=[]
    for loc in candidates.all():
        heading=loc.evaluate("e=>(document.evaluate('preceding::h3[1]',e,null,XPathResult.FIRST_ORDERED_NODE_TYPE,null).singleNodeValue?.textContent||'').trim()")
        if clean(heading)==clean(title):found.append(loc)
    if len(found)!=1:raise ValueError('产品标题下的内容缺失或重复：'+title)
    return found[0]
