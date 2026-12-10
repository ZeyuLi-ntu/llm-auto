"""Bind literal table cells using each extraction lane's own evidence only."""
import re
from copy import deepcopy
from decimal import Decimal

def align_tables(offers,terms,pages,lane):
    if lane!='llm':raise ValueError('Only the text LLM lane is supported')
    changes=[]
    hlf_units=[u for p in pages if p.get('bank')=='HLF' for u in p.get('units',[]) if u['kind']=='rates']
    if hlf_units:
        required={'hlf-branch-promo','hlf-counter-promo','hlf-digital-promo'}
        if {u['product_ids'][0] for u in hlf_units}!=required or len(hlf_units)!=3:
            raise ValueError('HLF special, branch and online source sections must all be captured')
        for unit in hlf_units:
            product=unit['product_ids'][0]
            lines=[line.strip() for line in unit['text'].splitlines() if line.strip()]
            header=next((line for line in lines if line.startswith('Deposit Amount') and 'Month' in line),None)
            if not header:raise ValueError('HLF source table header missing: '+product)
            tenors=[int(value) for value in re.findall(r'(\d+)\s*-?Month',header,re.I)]
            rows=[]
            for line in lines[lines.index(header)+1:]:
                if line.startswith('Published rates'):break
                if '%' not in line:continue
                cells=line.split('\t')
                if len(cells)!=len(tenors)+1:raise ValueError('HLF source table changed: '+product)
                minimum=re.search(r'S\$\s*([\d,]+)',cells[0])
                if not minimum:raise ValueError('HLF deposit amount changed: '+product)
                for tenor,cell in zip(tenors,cells[1:]):
                    rate=re.fullmatch(r'\s*([\d.]+)%\s*',cell)
                    if not rate:raise ValueError('HLF source rate changed: '+product)
                    rows.append((tenor,str(int(minimum[1].replace(',',''))),Decimal(rate[1])))
            actual=[r for r in offers if r['product_id']==product]
            extracted=[(r['tenor_value'],str(int(r['amount_min'])),Decimal(r['rate_pct'])) for r in actual]
            if len(actual)!=len(rows) or sorted(extracted)!=sorted(rows):
                raise ValueError('HLF source table coverage mismatch: '+product)
            channel={'hlf-branch-promo':'branch_or_online','hlf-counter-promo':'branch','hlf-digital-promo':'online'}[product]
            for row in actual:row['channel']=channel
    sing_units=[(p,u) for p in pages for u in p.get('units',[])
                if u['kind']=='rates' and u['product_ids']==['singfinance-sgd-online']]
    sing=[r for r in offers if r['product_id']=='singfinance-sgd-online']
    if sing_units or sing:
        if len(sing_units)!=1 or not sing:
            raise ValueError('SingFinance needs one complete own-source rate table')
        page,unit=sing_units[0]
        lines=[line.strip() for line in unit['text'].splitlines() if line.strip()]
        rate_rows=[line for line in lines if re.match(r'^\d+\s+months?\s*\|',line,re.I)]
        first=next((i for i,line in enumerate(lines) if line in rate_rows),len(lines))
        amounts=re.findall(r'\$\s*([\d,]+)', ' '.join(lines[:first]))
        if len(amounts)!=2 or not rate_rows or len(rate_rows)!=len(set(rate_rows)):
            raise ValueError('SingFinance amount columns or tenor rows are ambiguous')
        lows=[str(int(a.replace(',',''))) for a in amounts]
        if int(lows[0])>=int(lows[1]):
            raise ValueError('SingFinance deposit thresholds are not ascending')
        rebuilt=[];seen=set()
        for line in rate_rows:
            match=re.fullmatch(r'(\d+)\s+months?\s*\|\s*([\d.]+)%\s*p\.?a\.?\s*\|\s*([\d.]+)%\s*p\.?a\.?',line,re.I)
            if not match:raise ValueError('SingFinance rate row changed: '+line)
            tenor=int(match[1])
            if tenor in seen:raise ValueError('SingFinance repeated tenor: '+str(tenor))
            seen.add(tenor)
            template=next((r for r in sing if r['tenor_value']==tenor),sing[0])
            for index,rate in enumerate(match.groups()[1:]):
                row=deepcopy(template)
                row.update(tenor_value=tenor,tenor_unit='M',audience='all',channel='online',
                           amount_min=lows[index],amount_max=lows[1] if index==0 else None,
                           min_inclusive=True,max_inclusive=False,rate_pct=str(Decimal(rate).normalize()),
                           evidence=[dict(page_id=page['id'],quote=line,
                                          locator='own captured SGD table / '+str(tenor)+' months / minimum $'+amounts[index])])
                rebuilt.append(row)
        offers[:]=[r for r in offers if r['product_id']!='singfinance-sgd-online']+rebuilt
        changes.append(dict(bank='SingFinance',field='table_grid',before=len(sing),after=len(rebuilt),
                            lane=lane,source='own captured two-column rate table'))
    icbc=[r for r in offers if r['bank']=='ICBC']
    if icbc:
        rebuilt=[]
        for t in terms:
            text=re.sub(r'\s+',' ',t['text']).strip()
            match=re.search(r'(Counter|E-Banking) Promotion Rates',text,re.I)
            if not match:continue
            channel='branch' if match[1].lower()=='counter' else 'online'
            heads=re.findall(r'SGD([\d,.]+K?)\s*\(inclusive\)\s*(?:to SGD([\d,.]+K?)|& Above)',text,re.I)
            expected=2 if channel=='branch' else 3
            if len(heads)!=expected:raise ValueError('ICBC amount columns ambiguous')
            def money(s):
                return str(int(Decimal(s.rstrip('Kk').replace(',',''))*(1000 if s.lower().endswith('k') else 1))) if s else None
            templates=[r for r in icbc if any(e['page_id']==t['page_id'] for e in r['evidence'])]
            if not templates:raise ValueError('ICBC own table lacks source template')
            pattern=r'(\d+)\s+(months?|years?)\s+'+r'\s+'.join([r'([\d.]+)%']*expected)
            rows=list(re.finditer(pattern,text,re.I))
            if not rows:raise ValueError('ICBC empty rate grid')
            for m in rows:
                tenor=int(m[1])*(12 if m[2].lower().startswith('year') else 1)
                for (lo,hi),rate in zip(heads,m.groups()[2:]):
                    template=next((r for r in templates if r['channel']==channel and r['amount_min']==money(lo)),templates[0])
                    row=deepcopy(template)
                    row.update(tenor_value=tenor,tenor_unit='M',channel=channel,amount_min=money(lo),amount_max=money(hi),min_inclusive=True,max_inclusive=False,rate_pct=str(Decimal(rate).normalize()))
                    row['evidence'].append(dict(page_id=t['page_id'],quote=m[0],locator=t['locator']+' / own table column '+lo))
                    rebuilt.append(row)
        if rebuilt:
            changes.append(dict(bank='ICBC',field='table_grid',before=len(icbc),after=len(rebuilt),lane=lane,source='own text or screenshot transcript'))
            offers[:]=[r for r in offers if r['bank']!='ICBC']+rebuilt
    uob=[r for r in offers if r['product_id']=='uob-sgd-promo']
    uob_units=[(p,u) for p in pages for u in p.get('units',[])
               if u['kind']=='rates' and u['product_ids']==['uob-sgd-promo']]
    if uob_units and uob:
        if len(uob_units)!=1:raise ValueError('UOB needs one unambiguous promotion table')
        page,unit=uob_units[0]
        tenors=[int(t) for t in re.findall(r'\b(\d+)-month\b',unit['text'],re.I)]
        if not tenors or len(tenors)!=len(set(tenors)):
            raise ValueError('UOB promotion tenor rows are ambiguous')
        pdfs=[p for p in pages if p.get('bank')=='UOB' and p.get('url','').lower().endswith('.pdf')]
        grid={}
        for pdf in pdfs:
            text=re.sub(r'\s+',' ',pdf['text'])
            m=re.search(r'[“"]?(\d+)-Month Promotional Rate[”"]? refers to the promotional interest rate of ([\d.]+)%\s*p\.a\.',text,re.I)
            floor=re.search(r'a minimum sum of\s*SGD([\d,]+)',text,re.I)
            if not m or not floor:raise ValueError('UOB own promotion terms lack rate or minimum: '+pdf['url'])
            tenor=int(m[1])
            if tenor in grid or not pdf['url'].lower().endswith('/'+str(tenor)+'-months-sgfd-tnc-cmpg.pdf'):
                raise ValueError('UOB promotion PDF tenor is ambiguous')
            grid[tenor]=(str(Decimal(m[2]).normalize()),floor[1].replace(',',''),m[0],pdf)
        if set(tenors)!=set(grid):raise ValueError('UOB website tenor rows and own PDFs disagree')
        if len(uob)!=len(tenors) or {r['tenor_value'] for r in uob}!=set(tenors):
            if not uob[0].get('evidence') or not any(e['page_id']==page['id'] for e in uob[0]['evidence']):
                raise ValueError('UOB source table lacks a model row from its own page')
            rebuilt=[]
            for tenor in tenors:
                rate,minimum,quote,pdf=grid[tenor]
                template=next((r for r in uob if r['tenor_value']==tenor),uob[0])
                if template['amount_min']!=minimum:raise ValueError('UOB PDF minimum disagrees with website')
                row=deepcopy(template)
                row.update(tenor_value=tenor,tenor_unit='M',rate_pct=rate,
                           evidence=[dict(page_id=pdf['id'],quote=quote,locator='own promotion terms / '+str(tenor)+' months')]+[
                               e for e in template['evidence'] if e['page_id']==page['id']])
                rebuilt.append(row)
            offers[:]=[r for r in offers if r['product_id']!='uob-sgd-promo']+rebuilt
            changes.append(dict(bank='UOB',field='table_grid',before=len(uob),after=len(rebuilt),
                                lane=lane,source='own captured promotion PDFs and website tenor rows'))
    units=[(p,u) for p in pages for u in p.get('units',[]) if u['kind']=='rates' and u['product_ids']==['cimb-sgd-online']]
    cimb=[r for r in offers if r['product_id']=='cimb-sgd-online']
    if units or cimb:
        if len(units)!=1:raise ValueError('CIMB needs one unambiguous own-text rate table')
        page,unit=units[0];text=unit['text'];grid={}
        headings=re.findall(r'\b(PERSONAL|PREFERRED|PRIVATE\s+WEALTH)\s+BANKING\b',text,re.I)
        audiences=['private' if h.lower().startswith('private') else h.lower() for h in headings]
        if (len(audiences) not in (2,3) or len(set(audiences))!=len(audiences) or
                not {'personal','preferred'}<=set(audiences) or
                (len(audiences)==3 and 'private' not in audiences)):
            raise ValueError('CIMB customer columns missing or ambiguous')
        rate_columns=r'\s+'.join([r'([\d.]+)']*len(audiences))
        rows=list(re.finditer(r'(\d+)\s+Months?\s+'+rate_columns+r'(?=\s|$)',text,re.I))
        if len(rows)!=len(re.findall(r'\b\d+\s+Months?\b',text,re.I)):
            raise ValueError('CIMB source table row structure changed')
        for m in rows:
            for audience,rate in zip(audiences,m.groups()[1:]):
                key=(int(m[1]),audience)
                if key in grid:raise ValueError('Duplicate CIMB tenor row')
                grid[key]=(str(Decimal(rate).normalize()),m[0])
        actual=[(r['tenor_value'],r['audience']) for r in cimb]
        if not grid or set(actual)!=set(grid) or len(actual)!=len(grid):
            # The local model can confuse customer columns when the bank changes
            # the number of tenors. Recover only from a complete, unambiguous
            # table and a schema-complete model row for this same product.
            minimums=re.findall(r'S\$\s*([\d,]+)\s+AND\s+ABOVE',text,re.I)
            if (len(minimums)!=len(audiences) or len(set(minimums))!=1 or
                    len(re.findall(r'ONLINE PROMO INTEREST RATE\s*\(%\s*P\.?A\.?\)',text,re.I))!=len(audiences) or
                    not cimb or not all(k in cimb[0] for k in
                        ('product_name','currency','rate_type','amount_min','amount_max',
                         'min_inclusive','max_inclusive','amount_currency','amount_is_equivalent',
                         'fresh_funds','conditions','rate_basis','valid_from','valid_to','availability'))):
                raise ValueError('CIMB source table coverage mismatch: missing, extra or duplicate tenor/customer rows')
            rebuilt=[]
            for (tenor,audience),(rate,quote) in grid.items():
                template=next((r for r in cimb if r['audience']==audience),cimb[0])
                row=deepcopy(template)
                row.update(tenor_value=tenor,tenor_unit='M',audience=audience,
                           channel='online',amount_min=minimums[0].replace(',',''),
                           amount_max=None,min_inclusive=True,max_inclusive=False,
                           rate_pct=rate,
                           evidence=[dict(page_id=page['id'],quote=quote,
                                          locator='own captured SGD rate table / '+audience+' / '+str(tenor)+' months')]+[
                               e for e in template['evidence'] if e['page_id']!=page['id']])
                rebuilt.append(row)
            offers[:]=[r for r in offers if r['product_id']!='cimb-sgd-online']+rebuilt
            changes.append(dict(bank='CIMB',field='table_grid',before=len(cimb),after=len(rebuilt),
                                lane=lane,source='own captured text table'))
    for row in offers:
        if row['product_id']=='cimb-sgd-online' and lane=='llm':
            key=(row['tenor_value'],row['audience'])
            if row['tenor_unit']!='M' or key not in grid:raise ValueError('CIMB rate row association missing')
            rate,quote=grid[key]
            if row['rate_pct']!=rate:
                changes.append(dict(product=row['product_id'],tenor=row['tenor_value'],audience=row['audience'],field='rate_pct',before=row['rate_pct'],after=rate,lane=lane,source='own captured text grid'))
                row['rate_pct']=rate
                row['evidence'].append(dict(page_id=page['id'],quote=quote,locator='source table row / '+row['audience']))
        if row['bank']=='HLF':
            own=[t for t in terms if t['product_id']==row['product_id'] and t['page_id']==row['evidence'][0]['page_id']]
            matches=[]
            for t in own:
                table=re.search(r'Deposit Amount(.*?)Published rates',t['text'],re.S|re.I)
                if not table:continue
                for m in re.finditer(r'S\$([\d,]+)\s+to\s*(<|≤)\s*S\$([\d,]+)\s+([\d.]+)%\s+([\d.]+)%\s+([\d.]+)%',table[1]):
                    if Decimal(m[1].replace(',',''))!=Decimal(row['amount_min'] or '-1'):continue
                    rate_map=dict(zip([6,9,12],map(Decimal,m.groups()[3:])))
                    if row['tenor_value'] not in rate_map or rate_map[row['tenor_value']]!=Decimal(row['rate_pct']):raise ValueError('HLF own transcript rate does not match tier')
                    matches.append((m[3].replace(',',''),m[2]=='≤',t,m[0]))
            if len(matches)>1:raise ValueError('Ambiguous HLF own transcript range')
            if matches:
                maximum,inclusive,t,quote=matches[0]
                if (row['amount_max'],row['max_inclusive'])!=(maximum,inclusive):
                    changes.append(dict(product=row['product_id'],tenor=row['tenor_value'],field='amount_max',before=row['amount_max'],after=maximum,lane=lane,source='own text' if lane=='llm' else 'own screenshot transcript'))
                    row['amount_max']=maximum;row['max_inclusive']=inclusive
                    row['evidence'].append(dict(page_id=t['page_id'],quote=quote,locator=t['locator']+' / deposit tier'))
    return changes
