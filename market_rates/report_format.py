"""Repeatable, offline report finishing stage; no collection or model calls.

Public API: format_report(input_path, template_path, output_path, ...).
CLI: python -m market_rates.report_format --help
"""
from __future__ import annotations

import argparse
from collections import defaultdict
from copy import deepcopy
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from decimal import Decimal
import hashlib
import json
from pathlib import Path
import re
import tempfile
import xml.etree.ElementTree as ET

from .report_xml import Book, StyleMap, M, NS, address, col, pos, numeric, local
from .amount_rows import amount_identity
from .scope import bank_name
from .fx_product_rows import caption_identity,equal_rate_coverage
from .sgd_conditions import SGDConditions, summarize_sgd_conditions

GRID = {'SGD促销':(1,3), 'USD促销':(2,4), 'CNY促销':(1,3),
        '其他外币促销利率':(2,4), 'USD挂牌':(2,4), 'CNY挂牌':(1,3)}
DELTA_LABELS = {'当日增幅','当日最高报价变动'}
SOURCE_PATTERNS = (r'明细_\d{8}(?:_\d+)?',r'挂牌全批_\d{8}(?:_.+)?',r'外币促销_\d{8}(?:_.+)?')
CURRENCIES = {'澳元':'AUD','纽元':'NZD','新西兰元':'NZD','欧元':'EUR','英镑':'GBP',
              '加元':'CAD','港币':'HKD','美元':'USD','人民币':'CNY','新元':'SGD'}


def text(value):
    return '' if value is None else str(value).strip()


def is_source(name):
    return any(re.fullmatch(p,name) for p in SOURCE_PATTERNS)


def money(value):
    if not numeric(value):
        return text(value)
    return f'{value:,.0f}' if value == int(value) else f'{value:,f}'


def parse_date(value):
    if numeric(value) and Decimal(30000) < value < Decimal(80000):
        return (datetime(1899,12,30)+timedelta(days=float(value))).date()
    match = re.fullmatch(r'(20\d{2})[-/]?(\d{2})[-/]?(\d{2})(?:T.*)?',text(value))
    try:
        return date(*map(int,match.groups())) if match else None
    except ValueError:
        return None


def serial(day):
    return Decimal((day-date(1899,12,30)).days)


def infer_date(book):
    values = []
    for name,(bankcol,current) in GRID.items():
        if name in book.sheets:
            sheet = book.sheets[name]
            for r in range(1,min(sheet.maxrow,12)+1):
                if text(sheet.value(r,bankcol)) in ('银行','日期','Bank'):
                    value = parse_date(sheet.value(r,current))
                    if value:
                        values.append(value)
                    break
    if not values or len(set(values)) != 1:
        raise ValueError(f'Current collection date is missing or inconsistent: {values}; check the input report')
    return values[0]


def customer_is_personal(audience):
    value = text(audience).lower()
    if any(word in value for word in ('premier','preferred','priority','elite','private','corporate','citigold')):
        return False
    return value in ('personal','all','个人','普通个人','个人客户','所有个人客户','所有客群','所有客户','personal banking')


def clean_amount(value):
    """Keep source currency, numbers and open/closed bounds; never invent a bound."""
    source = text(value).replace('＜','<').replace('＞','>').replace('＝','=')
    source = source.replace('≥','>=').replace('≤','<=').replace('，',',')
    parts = [p.strip() for p in re.split(r'[；;\n]',source) if p.strip()]
    if not parts:
        return '-'
    currency = r'(?:USD|SGD|CNY|CNH|RMB|AUD|NZD|EUR|GBP|CAD|HKD|US\$|U\$|S\$|R\$|\$)'
    number = r'\d[\d,]*(?:\.\d+)?\s*(?:million|mil|[kKmM]|万)?'
    # A semicolon can separate the two halves of one published amount band,
    # e.g. "SGD >=10,000; <=1,000,000". Join only adjacent *pure* monetary
    # bounds in the same currency. Eligibility such as AUM, TRB or a personal
    # aggregate cap must stay a note and can never become the deposit upper cap.
    pure_bound = re.compile(r'^(?:且\s*|and\s+)?(?:(?P<currency>'+currency+r')\s*(?:等值\s*)?)?(?P<op>[<>]=?)\s*'+number+r'$',re.I)
    joined = []
    aliases = {'S$':'SGD','US$':'USD','U$':'USD','RMB':'CNY','R$':'CNY'}
    for part in parts:
        left = pure_bound.fullmatch(joined[-1]) if joined else None
        right = pure_bound.fullmatch(part)
        if left and right and left['op'].startswith('>') and right['op'].startswith('<'):
            lc,rc=left['currency'],right['currency']
            compatible=not rc or (lc and aliases.get(lc.upper(),lc.upper())==aliases.get(rc.upper(),rc.upper()))
            if compatible:
                joined[-1] += ' 且'+part[right.start('op'):]
                continue
        joined.append(part)
    parts = joined
    candidates = []
    for p in parts:
        if re.search(r'(?:采集|证据|截止|公告|核验|个人|personal|premier|preferred|产品)',p,re.I) and not re.search(currency+r'\s*(?:等值)?\s*[<>]?=?\s*\d',p,re.I):
            continue
        if not re.search(number,p):
            continue
        score = 4*bool(re.search(currency,p,re.I))+2*bool(re.search(r'[<>]|以上|以下|\d\s*[-–]',p))
        if any(word in p for word in ('起存','金额档位','柜台','电子银行')):
            score -= 2
        candidates.append((score,p))
    if not candidates:
        return '未列明' if any(w in source for w in ('未列','unspecified')) else '-'
    candidate = max(candidates,key=lambda item:item[0])[1]
    # Remove narrative prefixes/suffixes, preserving any bound punctuation.
    match = re.search(r'(?:'+currency+r'\s*(?:等值)?\s*)?(?:[<>]=?\s*)?'+number,candidate,re.I)
    if not match:
        return '-'
    candidate = candidate[match.start():]
    candidate = re.split(r'；|;|(?:电子银行|柜台|客户|渠道|个人|personal|online|counter|分行|须|需|必须)',candidate,flags=re.I)[0]
    candidate = re.sub(r'\s*(?:起存|起|存款|最低金额|最少)\s*$','',candidate).strip(' ，,：:/')
    candidate = re.sub(r'\s+',' ',candidate)
    return candidate.replace('>=','≥').replace('<=','≤') or '-'


def compact_notes(value):
    """Remove process narration, not financial eligibility clauses."""
    parts = re.split(r'[；;\n]',text(value))
    keep = []
    for part in parts:
        part = part.strip()
        if not part or (part.startswith(('http://','https://')) or re.match(r'^[A-Za-z]:[\\/]',part)):
            continue
        if part.lower() in ('personal','all','定期存款挂牌','外币挂牌','挂牌','渠道原文未列明','渠道未列明','未列明','not stated'):
            continue
        if re.search(r'^(?:本周已检查|新增独立产品行|证据\s*20|采集\s*20|银行标注\s*20|已核验|自动核验|核验通过|本期核验|明细有来源日期|详见明细|来源[:：]|数字未调整)',part):
            continue
        part = re.sub(r'（待复核）|\(待复核\)|沿用原调研分类|金额档位以本表上下界为准','',part)
        part = part.replace('须另询银行，不能直接套用本表','须另询银行').replace('渠道原文未列明','渠道未列明')
        replacements={'新资金要求：需要':'须新资金','新资金要求：见条款待核':'新资金要求待核',
                      '新资金要求：不限制资金':'','条款待复核':'条款待核',
                      'Fresh funds only':'须新资金','Fresh Funds':'须新资金',
                      'Existing or new Savings Account required':'须有储蓄账户',
                      'For New and Existing Customers':'新老客户均可',
                      '官网金额上限依序分档':'','月期/周期起存门槛按官网脚注分别处理':'月期/周期起存门槛分别适用'}
        for before,after in replacements.items():
            part=part.replace(before,after)
        part = part.strip(' ，,；;')
        if part and part not in keep:
            keep.append(part)
    return '；'.join(keep)


def eligibility_from_amount(value):
    cleaned=clean_amount(value)
    pure_bound=re.compile(r'^(?:USD|SGD|CNY|CNH|RMB|AUD|NZD|EUR|GBP|CAD|HKD|US\$|U\$|S\$|R\$|\$)?\s*(?:等值\s*)?(?:且\s*|and\s+)?[<>≥≤]=?\s*\d[\d,]*(?:\.\d+)?\s*(?:million|mil|[kKmM]|万)?$',re.I)
    def bare_bound(part):
        part=re.sub(r'^(?:USD|SGD|CNY|CNH|RMB|AUD|NZD|EUR|GBP|CAD|HKD|US\$|U\$|S\$|R\$|\$)\s*(?:等值\s*)?','',part,flags=re.I)
        return re.sub(r'\s+','',part.replace('>=','≥').replace('<=','≤'))
    amount_bounds={bare_bound(p) for p in cleaned.split(' 且')}
    result=[]
    for part in re.split(r'[；;\n]',text(value)):
        part=part.strip()
        if not part:
            continue
        if pure_bound.fullmatch(part) and bare_bound(re.sub(r'^(?:且\s*|and\s+)','',part,flags=re.I)) in amount_bounds:
            continue
        if clean_amount(part)==cleaned and not re.search(r'须|必须|换汇|账户|新资金|fresh|客户|premier|preferred',part,re.I):
            continue
        if re.fullmatch(r'.{0,35}\s*/\s*(?:personal|all)',part,re.I):
            continue
        result.append(part)
    return compact_notes('；'.join(result))


def channel_label(channel):
    source = text(channel).lower()
    online = any(x in source for x in ('online','app','mobile','在线','网银','电子','手机'))
    counter = any(x in source for x in ('counter','branch','分行','柜台','柜面','客户经理','指令','顾问'))
    return 'counter/online' if online and counter else 'online' if online else 'counter' if counter else '渠道未列明'


@dataclass
class Quote:
    bank: str
    tenor: str
    audience: str
    channel: str
    minimum: object
    maximum: object
    rate: Decimal
    notes: str
    actual: str
    source: str
    row: int

    @property
    def amount(self):
        if numeric(self.minimum) and numeric(self.maximum):
            if self.bank in ('SingFinance','HLF'):
                return f'S$≥{money(self.minimum)} 且 <{money(self.maximum)}'
            return f'S${money(self.minimum)}–{money(self.maximum)}'
        if numeric(self.minimum):
            return f'S$≥{money(self.minimum)}'
        if numeric(self.maximum):
            return f'S$≤{money(self.maximum)}'
        return '金额未列明'

    @property
    def caption(self):
        return self.caption_for(show_audience=False)

    def caption_for(self, *, show_audience):
        actual_label=tenor_in_chinese(self.actual)
        group_label=tenor_in_chinese(self.tenor)
        tenor_note=(f'实际{actual_label}（列在{group_label}组比较，非{group_label}报价）'
                    if self.actual!=self.tenor else '')
        return ' '.join(filter(None, (f'{self.rate*100:.2f}%',
            tenor_note,
            audience_label(self.audience) if show_audience else '',
            channel_label(self.channel), self.amount)))


def tenor_in_chinese(value):
    match=re.fullmatch(r'(\d+)([MD])',text(value),re.I)
    return f'{match[1]}{"个月" if match[2].upper()=="M" else "天"}' if match else text(value)


def audience_label(audience):
    """Normalize equivalent Personal/all labels without changing eligibility."""
    value = text(audience)
    if customer_is_personal(value):
        return 'Personal'
    return {'premier':'Premier','preferred':'Preferred'}.get(value.casefold(),value)


def show_audience_labels(quotes):
    """Show labels only when this bank/tenor's quote list has multiple classes.

    Multiple amount tiers or channels do not count as multiple customer classes;
    Personal and all-customer quotes are the same class for this display rule.
    """
    return len({audience_label(q.audience).casefold() for q in quotes if audience_label(q.audience)}) >= 2


def public_quote_captions(quotes):
    show_audience = show_audience_labels(quotes)
    captions = []
    for q in sorted(quotes,key=lambda q:(not customer_is_personal(q.audience),-q.rate,q.audience,q.amount)):
        caption = q.caption_for(show_audience=show_audience)
        if caption not in captions:
            captions.append(caption)
    return captions


def row_contexts(sheet, bankcol):
    """Identify banks from labels and section headers, never fixed row numbers."""
    section, bank, currency = None, None, sheet.name[:3]
    contexts, headers, section_rows = {}, [], []
    for r in range(1,sheet.maxrow+1):
        labels = [text(sheet.value(r,c)) for c in range(1,bankcol+2)]
        for label in labels:
            for chinese,code in CURRENCIES.items():
                if chinese in label and ('利率' in label or '存款' in label):
                    currency = code
            # Legacy CNY sheets contain the literal typo "3 monthR"/"6 monthR".
            tenor = re.fullmatch(r'(?:(?:Tenor|TDnor):\s*)?(\d+)\s*(Months?|Days?)[Rr]?',label,re.I)
            if tenor:
                section = tenor[1]+('D' if tenor[2].lower().startswith('day') else 'M')
                bank = None
                section_rows.append(r)
            elif label.lower().startswith('tenor:'):
                raise ValueError(f'{sheet.name}!row {r}: unrecognized tenor header {label!r}')
        label = text(sheet.value(r,bankcol))
        if label in ('日期','银行','Bank'):
            headers.append(r)
            bank = None
            continue
        if section and label and re.fullmatch(r'[A-Za-z][A-Za-z /&.-]*',label) and not re.match(r'Tenor|Months?|Days?',label,re.I):
            bank = bank_name(label)
        if section and bank:
            contexts[r] = (currency,section,bank)
    return contexts, headers, section_rows


def sgd_quotes(book, as_of, issues=None):
    candidates = [s for s in book.sheets.values() if re.fullmatch(r'明细_\d{8}(?:_\d+)?',s.name)
                  and text(s.value(3,8))=='年利率']
    if not candidates:
        raise ValueError('SGD verified source sheet is required (明细_YYYYMMDD[_N]); refusing to infer Personal from a total MAX')
    if 'SGD促销' not in book.sheets:
        raise ValueError('Missing SGD促销 sheet')
    def source_rank(source):
        count=sum(1 for (r,c),node in book.sheets['SGD促销'].cells.items()
                  if c==3 and node.find(M+'f') is not None and source.name in (node.find(M+'f').text or ''))
        version=re.search(r'_(\d+)$',source.name)
        return count,int(version[1]) if version and len(version[1])!=8 else 0
    candidates=[s for s in candidates if s.name.startswith('明细_'+as_of.strftime('%Y%m%d'))]
    if not candidates:
        raise ValueError(f'No SGD source sheet matches the current collection date {as_of}')
    sheet=max(candidates,key=source_rank)
    condition_source = SGDConditions(sheet)
    display = {}
    view = book.sheets['SGD促销']
    contexts,_,_ = row_contexts(view,1)
    for (r,c),element in view.cells.items():
        formula = element.find(M+'f')
        if c != 3 or r not in contexts or formula is None:
            continue
        for match in re.finditer(re.escape(sheet.name)+r"'?!(?:\$)?H(?:\$)?(\d+)",formula.text or ''):
            display[int(match[1])] = contexts[r][1]
    result = defaultdict(list)
    for r in range(4,sheet.maxrow+1):
        rate = sheet.value(r,8)
        if not numeric(rate):
            continue
        bank = bank_name(text(sheet.value(r,1)))
        actual = text(sheet.value(r,3)).upper()
        tenor = display.get(r, '9M' if actual=='8M' else actual)
        raw_notes = condition_source.for_row(r)
        summary, unresolved = summarize_sgd_conditions(raw_notes, text(sheet.value(r,4)))
        notes = compact_notes(summary)
        # Some existing source workbooks contain a pasted clause from another
        # bank. Do not promote that known contradiction into customer guidance.
        mismatch = bank!='SCB' and (raw_notes.count('Standard Chartered')>=3 or raw_notes.count('www.sc.com/sg/td')>=3)
        if mismatch or unresolved:
            reason = '源备注混入其他银行条款，资格待核' if mismatch else '另有资格条款待核（详见原始明细）'
            if issues is not None:
                issues.append({'bank':bank,'tenor':actual,'sheet':sheet.name,'row':r,
                               'reason':reason,'original_notes':raw_notes})
            if mismatch:
                notes = reason
        fresh = text(sheet.value(r,9))
        if fresh not in ('','未列明','无','否','不要求','未明确要求'):
            notes = compact_notes('新资金要求：'+fresh+'；'+notes)
        end = parse_date(sheet.value(r,11))
        if end and end < as_of:
            notes = compact_notes(notes+f'；最新公开参考，公告已截止（{end.isoformat()}）')
        if actual != tenor:
            actual_label,group_label=tenor_in_chinese(actual),tenor_in_chinese(tenor)
            notes = compact_notes(f'实际{actual_label}；列在{group_label}组比较，非{group_label}报价；'+notes)
        audience=text(sheet.value(r,4))
        if customer_is_personal(audience) and 'For Personal Banking customers' in notes:
            # This source enumerates alternative eligible customer classes.
            # Once Personal is explicit, other classes do not restrict it.
            notes='；'.join(p for p in notes.split('；') if p!='For Personal Banking customers'
                           and not re.fullmatch(r'Premier (?:Elite customers|customers.*)',p))
        q = Quote(bank,tenor,audience,text(sheet.value(r,5)),
                  sheet.value(r,6),sheet.value(r,7),rate,notes,actual,sheet.name,r)
        result[bank,tenor].append(q)
    return result


def winner(quotes):
    eligible = [q for q in quotes if customer_is_personal(q.audience)]
    return max(eligible,key=lambda q:q.rate) if eligible else None


def freeze_values(book, audit):
    from .premier_details import DETAIL_SHEET,validate_links
    linked=DETAIL_SHEET in book.sheets
    if linked:validate_links(book)
    for sheet in book.sheets.values():
        if linked and sheet.name in ('Premier Rates',DETAIL_SHEET):continue
        for (r,c),element in list(sheet.cells.items()):
            formula = element.find(M+'f')
            value = sheet.value(r,c)
            if formula is not None:
                if value is None:
                    raise ValueError(f'Missing formula cache at {sheet.name}!{address(r,c)}. Save/recalculate in Excel first.')
                audit['formulas_frozen'] += 1
                element.remove(formula)
            if element.get('t')=='e':
                audit['legacy_errors'].append({'sheet':sheet.name,'cell':address(r,c),'value':value,
                                               'formula':formula.text if formula is not None else None})
                sheet.put(r,c,'-')
            elif isinstance(value,str) and re.fullmatch(r'[+-]?\d+(?:\.\d+)?\s*%',value.strip()):
                sheet.put(r,c,Decimal(value.strip().rstrip('%').strip())/100)


def historical_rate(value):
    """Extract a rate from a legacy quote caption, keeping its source in audit."""
    rates=[]
    for part in re.split(r'[/\n；;]',text(value)):
        if re.search(r'premier|preferred|priority|elite|corporate|citigold',part,re.I) and not re.search('personal',part,re.I):
            continue
        rates.extend(Decimal(m)/100 for m in re.findall(r'(\d+(?:\.\d+)?)\s*%',part))
    return max(rates) if rates else '-'


def normalize_historical_rates(book,audit):
    for name,(bankcol,current) in GRID.items():
        if name not in book.sheets:
            continue
        sheet=book.sheets[name]
        contexts,headers,_=row_contexts(sheet,bankcol)
        delta=first_delta(sheet)
        for r in contexts:
            header=max(h for h in headers if h<r)
            for c in range(current,delta):
                value=sheet.value(r,c)
                if not parse_date(sheet.value(header,c)) or value in (None,'-','') or numeric(value):
                    continue
                rate=historical_rate(value)
                audit['historical_text_rates'].append({'sheet':name,'cell':address(r,c),'original':value,'selected':str(rate)})
                sheet.put(r,c,rate)


def first_delta(sheet):
    cols = {c for (r,c) in sheet.cells if text(sheet.value(r,c)) in DELTA_LABELS}
    if len(cols)!=1:
        raise ValueError(f'{sheet.name}: expected one current change column, found {sorted(cols)}')
    return next(iter(cols))


def existing_header(sheet, bankcol):
    return next((r for r in range(1,min(sheet.maxrow,15)+1) if text(sheet.value(r,bankcol)) in ('银行','日期','Bank')),None)


def comparison_columns(book):
    """Record the two existing leading date columns, without inserting data.

    Each section retains its own dates. New sections with no adjacent history
    stay blank; unlabelled numeric history is a layout error, not permission
    to look up another workbook or skip to older data.
    """
    result={}
    for name,(bankcol,current) in GRID.items():
        if name not in book.sheets:
            continue
        sheet=book.sheets[name]
        contexts,headers,_=row_contexts(sheet,bankcol)
        if not headers or first_delta(sheet)<=current+1:
            raise ValueError(f'{name}: missing the latest two date columns')
        sections=[]
        for index,r in enumerate(headers):
            now,prior=(parse_date(sheet.value(r,c)) for c in (current,current+1))
            end=headers[index+1] if index+1<len(headers) else sheet.maxrow+1
            empty_history=(sheet.value(r,current+1) in (None,'','-') and
                           not any(numeric(sheet.value(rr,current+1)) or historical_rate(sheet.value(rr,current+1))!='-'
                                   for rr in contexts if r<rr<end))
            if now is None or (prior is None and not empty_history) or (prior is not None and prior>now):
                raise ValueError(f'{name}!{address(r,current)}:{address(r,current+1)}: invalid latest two date columns')
            sections.append({'input_header_row':r,'current_column':col(current),'previous_column':col(current+1),
                             'current_date':now.isoformat(),'previous_date':prior.isoformat() if prior else None})
        result[name]=sections
    return result


def source_style(styles, ref, row, column, fallback=0):
    cell = ref.cells.get((row,column))
    return styles.get(cell.get('s','0') if cell is not None else fallback)


def width_map(sheet):
    result = {}
    cols = sheet.root.find(M+'cols')
    if cols is not None:
        for node in cols:
            for c in range(int(node.get('min')),int(node.get('max'))+1):
                result[c] = dict(node.attrib)
    return result


def set_columns(sheet, widths):
    old = sheet.root.find(M+'cols')
    if old is not None:
        sheet.root.remove(old)
    node = ET.Element(M+'cols')
    for c,values in sorted(widths.items()):
        values = dict(values,min=str(c),max=str(c))
        ET.SubElement(node,M+'col',values)
    sheet.insert_element(node)


def copy_layout(sheet, ref, styles, current=None, delta=None):
    # Page settings are properties of the report, not its changing row indices.
    for tag in ('sheetFormatPr','printOptions','pageMargins','pageSetup','headerFooter'):
        node = ref.root.find(M+tag)
        old = sheet.root.find(M+tag)
        if node is not None:
            if old is not None:
                sheet.root.remove(old)
            sheet.insert_element(deepcopy(node))
    widths = width_map(sheet)
    reference = width_map(ref)
    ref_delta = first_delta(ref) if current else None
    for c in range(1,sheet.maxcol+1):
        source_col = c
        if current:
            if c >= delta:
                source_col = ref_delta+c-delta
            elif c > current+1:
                source_col = min(c,ref_delta-1)
        if source_col in reference:
            widths[c] = dict(reference[source_col])
            if 'style' in widths[c]:
                # Column defaults index the workbook's cellXfs table just like
                # cell styles do. Copying the raw number can turn an unstyled
                # reference column into a bordered column in the target book.
                widths[c]['style']=str(styles.get(widths[c]['style']))
        if current and current<=c<delta:
            widths[c] = dict(widths.get(c,{}),width=str(reference.get(current if c==current else current+1,{}).get('width','12')),customWidth='1',hidden='0' if c<=current+1 else '1')
        if delta and c in (delta,delta+1,delta+2):
            widths[c] = dict(widths.get(c,{}),hidden='0',width='21' if c==delta else '42',customWidth='1')
    set_columns(sheet,widths)
    # Use a small useful frozen region; the reference sometimes freezes every
    # data row (e.g. A58). Do not reproduce an unusable full-screen frozen pane.
    views = sheet.root.find(M+'sheetViews')
    if views is not None and len(views):
        view = views[0]
        view.set('topLeftCell','A1')
        for child in list(view):
            if local(child.tag) in ('pane','selection'):
                view.remove(child)
        if current:
            header = existing_header(sheet,GRID[sheet.name][0]) or 2
            ET.SubElement(view,M+'pane',xSplit=str(current-1),ySplit=str(header),
                          topLeftCell=address(header+1,current),activePane='bottomRight',state='frozen')
            ET.SubElement(view,M+'selection',pane='bottomRight',activeCell=address(header+1,current),sqref=address(header+1,current))
        else:
            refviews = ref.root.find(M+'sheetViews')
            if refviews is not None and len(refviews):
                for child in refviews[0]:
                    if local(child.tag) in ('pane','selection'):
                        view.append(deepcopy(child))


def fitted_height(texts, widths, base=15):
    lines = 1
    for value,width in zip(texts,widths):
        count = 0
        for line in text(value).split('\n'):
            units = sum(2 if ord(ch)>255 else 1 for ch in line)
            # Excel widths use the normal font's digits, whereas report cells
            # often use 12pt type. Leave room for wider glyphs and word wraps.
            capacity=max(5,int((float(width)-2)*.86))
            count += max(1,(units+capacity-1)//capacity)
        lines = max(lines,count)
    height = max(float(base),lines*16.5+4)
    if height>409:
        raise ValueError('A cell exceeds Excel row height; move excessive qualification text to a separate business note before formatting')
    return height


def unmerge_written_cells(sheet, rows, columns, *, inherit=False):
    """Do not leave new per-row values hidden under old merged displays."""
    rows,columns=set(rows),set(columns)
    merges=sheet.root.find(M+'mergeCells')
    if merges is None:
        return
    for node in list(merges):
        ends=node.get('ref').split(':')
        (r1,c1),(r2,c2)=pos(ends[0]),pos(ends[-1])
        if not (any(r1<=r<=r2 for r in rows) and any(c1<=c<=c2 for c in columns)):
            continue
        value=sheet.value(r1,c1)
        if inherit and value is not None:
            style=sheet.cell(r1,c1).get('s','0')
            for r in range(r1,r2+1):
                for c in range(c1,c2+1):
                    if sheet.value(r,c) is None:
                        sheet.put(r,c,value,style)
        merges.remove(node)
    merges.set('count',str(len(merges)))


def quote_notes(quotes):
    """State shared restrictions once, and qualify only differing clauses."""
    if not quotes:
        return ''
    clauses=[compact_notes(q.notes).split('；') for q in quotes]
    common=[x for x in clauses[0] if x and all(x in parts for parts in clauses)]
    show_audience = show_audience_labels(quotes)
    if not show_audience:
        # A lone restricted customer class need not be repeated beside every
        # quote, but its eligibility restriction still belongs in the notes.
        audience = audience_label(quotes[0].audience)
        if re.search(r'premier|preferred|priority|elite|private|corporate|citigold',audience,re.I):
            restriction=f'仅限 {audience} 客户'
            if restriction not in common:
                common.insert(0,restriction)
    specific=defaultdict(list)
    for q,parts in zip(quotes,clauses):
        note='；'.join(x for x in parts if x and x not in common)
        if note:
            audience=audience_label(q.audience) if show_audience else ''
            label=' '.join(filter(None,(f'{q.rate*100:.2f}%',audience)))
            if label not in specific[note]:
                specific[note].append(label)
    return '\n'.join(['；'.join(common)]*(bool(common))+[' / '.join(labels)+'：'+note for note,labels in specific.items()])


def finish_history_headers(sheet, ref, styles, bankcol, current, delta):
    contexts,headers,sections=row_contexts(sheet,bankcol)
    last=delta+(2 if sheet.name=='SGD促销' else 1)
    # A generated provenance sentence may overlap the reference title cell.
    titles=[(c,ref.value(1,c)) for (r,c) in ref.cells if r==1 and isinstance(ref.value(r,c),str) and '利率' in ref.value(r,c)]
    if titles:
        c,title=titles[0]
        for (r,cc) in list(sheet.cells):
            if r==1:
                sheet.put(r,cc,None)
        sheet.put(1,bankcol,title,source_style(styles,ref,1,c))
        sections=[1]+sections
    sections+= [r for r in range(2,sheet.maxrow+1) if r not in contexts and r not in headers and
                 any('促销利率' in text(sheet.value(r,c)) for c in range(1,bankcol+1))]
    for r in sorted(set(sections)):
        label=next((sheet.value(r,c) for c in range(1,bankcol+1) if sheet.value(r,c)),None)
        if not label:
            continue
        unmerge_written_cells(sheet,[r],range(bankcol,last+1))
        for c in range(bankcol+1,last+1):
            sheet.put(r,c,None)
        sheet.put(r,bankcol,label)
        merges=sheet.root.find(M+'mergeCells')
        if merges is None:
            merges=ET.Element(M+'mergeCells');sheet.insert_element(merges)
        ET.SubElement(merges,M+'mergeCell',ref=f'{address(r,bankcol)}:{address(r,last)}')
        merges.set('count',str(len(merges)))
        sheet.height(r,25 if r==1 else 22)
    for r in headers:
        # A historic column can carry a different date number format from
        # its neighbours even when every header contains a proper Excel date.
        for c in range(current,delta):
            if parse_date(sheet.value(r,c)):
                cell=sheet.cell(r,c)
                cell.set('s',str(styles.customize(int(cell.get('s','0')),format_code='yyyy-mm-dd')))
        sheet.height(r,21)
        if sheet.name=='SGD促销':
            headerrow=r+1
            # Some supplied workbooks put the first bank directly below the
            # date header. Never replace its rate and delta with captions.
            if headerrow in row_contexts(sheet,bankcol)[0]:
                continue
            unmerge_written_cells(sheet,[headerrow],[current,current+1,delta,delta+1,delta+2])
            headstyle=styles.customize(source_style(styles,ref,4,2),wrap=True,alignment='center')
            for c,label in [(current,'Personal 最高值'),(current+1,'原表最高值'),
                            (delta,'当日最高报价变动'),(delta+1,'金额门槛'),(delta+2,'备注')]:
                sheet.put(headerrow,c,label,headstyle)
            sheet.height(headerrow,38)


def row_groups(contexts):
    result = defaultdict(list)
    for row,key in contexts.items():
        result[key].append(row)
    return result


def collapse_rows(sheet, groups, audit):
    """Caller has already resolved data conflicts into each group's first row."""
    anchors = {r:rows[0] for rows in groups for r in rows}
    deleted = {r for rows in groups for r in rows[1:]}
    rowmap, number = {}, 0
    for r in range(1,sheet.maxrow+1):
        if r not in deleted:
            number += 1
            rowmap[r] = number
    for r in deleted:
        rowmap[r] = rowmap[anchors[r]]
    # Drop removed-row cell records rather than leaving obsolete lower borders.
    sheet.cells = {(r,c):e for (r,c),e in sheet.cells.items() if r not in deleted}
    sheet.remap(rowmap=rowmap)
    audit['rows_removed'][sheet.name] = len(deleted)
    return rowmap


def apply_delta(sheet, rows, current, delta, styles, base_style):
    sheet.remove_icons()
    refs=[]
    style = styles.customize(base_style,format_code='0.00%;-0.00%;0.00%',wrap=False,alignment='right')
    for r in rows:
        now,prior = sheet.value(r,current),sheet.value(r,current+1)
        value = (now-prior).quantize(Decimal('0.0000000001')) if numeric(now) and numeric(prior) else '-'
        a,b=address(r,current),address(r,current+1)
        formula=f'IF(COUNT({a},{b})=2,ROUND({a}-{b},10),"-")'
        sheet.put(r,delta,value,style,formula)
        refs.append(address(r,delta))
    sheet.delta_rule(refs)


def format_sgd(sheet, ref, styles, quotes, audit):
    contexts, headers, _ = row_contexts(sheet,1)
    groups = row_groups(contexts)
    delta = first_delta(sheet)
    refcontexts,refheaders,_ = row_contexts(ref,1)
    refgroups = row_groups(refcontexts)
    rate_style = styles.customize(source_style(styles,ref,refheaders[0]+2,3),format_code='0.00%',wrap=False,alignment='right')
    note_style = styles.customize(source_style(styles,ref,refheaders[0]+2,2),format_code='General',wrap=True,alignment='left')
    winners = {}
    for (currency,tenor,bank),rows in groups.items():
        first=rows[0]
        available=quotes.get((bank,tenor),[])
        chosen=winner(available)
        winners[bank,tenor]=chosen
        # Include the adjacent original column in the existing historical-row
        # consolidation. Never replace it with a separate collection's rates.
        for c in range(4,delta):
            vals=[sheet.value(r,c) for r in rows if numeric(sheet.value(r,c))]
            if vals:
                if len(set(vals))>1:
                    audit['historical_consolidations'].append({'sheet':sheet.name,'bank':bank,'tenor':tenor,
                        'column':col(c),'values':sorted(set(map(str,vals))),'selected':str(max(vals)),
                        'basis':'maximum of supplied historical main-rate rows; original individual values retained here'})
                sheet.put(first,c,max(vals))
        sheet.put(first,1,text(sheet.value(first,1)),source_style(styles,ref,refgroups.get((currency,tenor,bank),[refheaders[0]+2])[0],1))
        captions=public_quote_captions(available)
        sheet.put(first,2,'\n'.join(captions) if captions else '-',note_style)
        sheet.put(first,3,chosen.rate if chosen else '-',rate_style)
        previous=sheet.value(first,4)
        sheet.put(first,4,previous,rate_style)
        if chosen and not numeric(previous):
            audit['missing_previous'].append({'sheet':sheet.name,'row':first,'bank':bank,'tenor':tenor})
        sheet.put(first,delta+1,chosen.amount if chosen else '-',note_style)
        sheet.put(first,delta+2,quote_notes(available),note_style)
        for r in rows[1:]:
            for (rr,c) in list(sheet.cells):
                if rr==r:
                    sheet.put(r,c,None)
        refrow=refgroups.get((currency,tenor,bank),[refheaders[0]+2])[0]
        base=float(ref.rows.get(refrow,{}).get('ht','15'))
        sheet.height(first,fitted_height([sheet.value(first,2),sheet.value(first,delta+2)],[50,70],base))
        if chosen:
            audit['sgd_winners'].append({'bank':bank,'tenor':tenor,'actual_tenor':chosen.actual,'rate':str(chosen.rate),
                'audience':chosen.audience,'source_sheet':chosen.source,'source_row':chosen.row})
    for r in headers:
        sheet.put(r,3,sheet.value(r,3),source_style(styles,ref,refheaders[0],3))
        sheet.put(r,4,sheet.value(r,4),source_style(styles,ref,refheaders[0],3))
        if r+1 not in contexts:
            sheet.put(r+1,delta,'当日最高报价变动')
            sheet.put(r+1,delta+1,'金额门槛')
            sheet.put(r+1,delta+2,'备注')
    for r in range(1,sheet.maxrow+1):
        if r not in contexts:
            sheet.height(r,21 if re.fullmatch(r'\d+ Months?',text(sheet.value(r,1))) or r==1 else 16.5)
    sheet.put(1,1,ref.value(1,1),source_style(styles,ref,1,1))
    mapping=collapse_rows(sheet,list(groups.values()),audit)
    current_rows=[mapping[v[0]] for v in groups.values()]
    unmerge_written_cells(sheet,current_rows,[2,3,4,delta,delta+1,delta+2])
    apply_delta(sheet,current_rows,3,delta,styles,rate_style)
    copy_layout(sheet,ref,styles,3,delta)
    widths=width_map(sheet)
    widths[delta+2]=dict(widths.get(delta+2,{}),width='70',hidden='0',customWidth='1')
    set_columns(sheet,widths)
    finish_history_headers(sheet,ref,styles,1,3,delta)
    return winners


def amount_key(label,bank):
    cleaned=clean_amount(label)
    unit=re.search(r'USD|SGD|CNY|CNH|RMB|AUD|NZD|EUR|GBP|CAD|HKD',cleaned)
    audience='premier' if re.search('premier',text(label),re.I) else 'preferred' if re.search('preferred',text(label),re.I) else 'personal'
    currency=unit[0].replace('CNH','CNY').replace('RMB','CNY') if unit else 'USD' if 'US$' in cleaned else 'SGD' if 'S$' in cleaned else 'CNY' if 'R$' in cleaned else ''
    return (currency,amount_identity(cleaned),audience)


def scb_customer_class(label, note):
    """Use explicit eligibility evidence, never a row's position in a bank block."""
    value=(text(label)+'；'+text(note)).casefold()
    if re.search(r'priority private banking|/\s*private\b|\bprivate\b',value):
        return 'Priority Private Banking'
    if re.search(r'priority banking|/\s*premier\b|\bpremier\b|\bpriority\b',value):
        return 'Priority Banking'
    if re.search(r'personal banking|/\s*personal\b|\bpersonal\b',value):
        return 'Personal Banking'
    return None


def citi_personal_product(label, note):
    """Classify the two public Citi Personal offers by their actual terms."""
    label,note=text(label).casefold(),text(note).casefold()
    heading=label.split('\n',1)[0]
    if re.search(r'citigold/private|/\s*private\b|/\s*premier\b',heading):
        return None
    if ('换汇定存促销' in label or '必须从另一币种换汇' in note or '先做兑换' in note):
        return 'conversion'
    if '新资金定存促销' in label or ('须带入新资金' in note and '现有citi客户' in note):
        return 'fresh-funds'
    return None


def citi_product_identity(label, note):
    """Match an old Citi amount-only row to a captioned row by actual terms."""
    label,note=text(label),compact_notes(note)
    if ('换汇定存促销' in label or
            ('Treasury Sales Officer' in note and '必须从另一币种换汇' in note)):
        kind='换汇定存促销'
    elif '新资金定存促销' in label or '须带入新资金' in note:
        kind='新资金定存促销'
    else:
        return None
    # This legacy process reminder repeats the explicit FX-conversion term;
    # a distinct channel or eligibility clause is never discarded.
    if kind=='换汇定存促销':
        note='；'.join(part for part in note.split('；') if part!='先做兑换')
    return kind,note.casefold()


def unaligned_citi_history(sheet, contexts, current, delta):
    """Detect a current/prior pair stranded on separate compatible rows."""
    groups=defaultdict(list)
    for r,context in contexts.items():
        if context[2]!='CITI' or '促销' not in sheet.name:
            continue
        label=sheet.value(r,current-1)
        product=citi_product_identity(label,sheet.value(r,delta+1))
        amount=amount_key(label,'CITI')
        if product and amount[1] is not None:
            groups[context,amount,product].append(r)
    stranded=[]
    for rows in groups.values():
        for new in rows:
            if not numeric(sheet.value(new,current)) or numeric(sheet.value(new,current+1)):
                continue
            for old in rows:
                if old==new or not numeric(sheet.value(old,current+1)) or numeric(sheet.value(old,current)):
                    continue
                if any(numeric(sheet.value(new,c)) and numeric(sheet.value(old,c)) and
                       sheet.value(new,c)!=sheet.value(old,c) for c in range(current,delta)):
                    continue
                stranded.append((new,old))
    return stranded


OCBC_USD_BANDS = {
    '$49,999':'USD 5,000–49,999',
    'USD ≥5,000 且≤49,999':'USD 5,000–49,999',
    '$50,000 - $99,999':'USD 50,000–99,999',
    '$100,000 - $249,999':'USD 100,000–249,999',
    '$250,000 - $499,999':'USD 250,000–499,999',
    '$500,000':'USD ≥500,000',
}


def ocbc_verified_low_rows(sheet, contexts, current, delta, audit):
    """Identify old and current low tiers only within the same OCBC tenor."""
    by_section=defaultdict(list)
    for r,context in contexts.items():
        if context[2]=='OCBC' and sheet.name=='USD挂牌':
            by_section[context].append(r)
    verified=set()
    for context,rows in by_section.items():
        old=[r for r in rows if text(sheet.value(r,current-1))=='$49,999']
        new=[r for r in rows if text(sheet.value(r,current-1))=='USD ≥5,000 且≤49,999']
        if len(old)!=1 or len(new)!=1:
            continue
        pair=(old[0],new[0])
        other={text(sheet.value(r,current-1)) for r in rows if r not in pair}
        expected={'$50,000 - $99,999','$100,000 - $249,999',
                  '$250,000 - $499,999','$500,000'}
        note=text(sheet.value(new[0],delta+1))
        if not expected <= other or '网上外币定存挂牌' not in note:
            audit['unresolved_history_alignment'].append({'sheet':sheet.name,'rows':list(pair),
                'reason':'OCBC 最低档产品或金额条件未确认一致，历史未合并'})
            continue
        conflicts=[c for c in range(current,delta) if len({sheet.value(r,c) for r in pair if numeric(sheet.value(r,c))})>1]
        if conflicts:
            audit['retained_amount_conflicts'].append({'sheet':sheet.name,'rows':list(pair),'columns':conflicts,
                                                       'reason':'OCBC 最低档历史报价冲突，未自动合并'})
            audit['unresolved_history_alignment'].append({'sheet':sheet.name,'rows':list(pair),
                'reason':'OCBC 最低档历史报价冲突，历史未合并'})
            continue
        verified.update(pair)
    return verified


def amount_interval(label):
    value=clean_amount(label)
    hits=list(re.finditer(r'(\d[\d,]*(?:\.\d+)?)\s*(mil|million|[kKmM]|万)?',value))
    if not hits or len(hits)>2:
        return None
    def number(hit):
        scale={'k':1000,'m':1000000,'mil':1000000,'million':1000000,'万':10000}.get((hit[2] or '').lower(),1)
        return Decimal(hit[1].replace(',',''))*scale
    nums=[number(h) for h in hits]
    before=value[:hits[0].start()]
    lower_inclusive=not bool(re.search(r'(?<![<>=])>(?!=)',before))
    if len(hits)==2:
        between=value[hits[0].end():hits[1].start()]
        upper_inclusive='≤' in between or '<=' in between or str(nums[1]).endswith('999')
        return nums[0],nums[1],lower_inclusive,upper_inclusive
    if re.search(r'<|≤|以下|below|up to',value,re.I):
        return None,nums[0],False,bool(re.search(r'≤|<=|以下|up to',value,re.I))
    return nums[0],None,lower_inclusive,False


def product_signature(label):
    """Full source captions carry product/customer/qualification identity.

    Legacy amount-only labels have no such identity. Do not erase product
    distinctions merely because two quoted rates and deposit amounts agree.
    """
    value=text(label)
    if '\n' in value and '/' in value:
        return caption_identity(eligibility_from_amount(value))
    return ''


def interval_contains(parent,child):
    if parent is None or child is None:
        return False
    lo,hi,li,ui=parent
    clo,chi,cli,cui=child
    lower=lo is None or (clo is not None and (lo<clo or (lo==clo and (li or not cli))))
    upper=hi is None or (chi is not None and (hi>chi or (hi==chi and (ui or not cui))))
    return lower and upper


def previous_rows(sheet,bankcol,current):
    contexts,_,_=row_contexts(sheet,bankcol)
    result=defaultdict(list)
    for r,context in contexts.items():
        value=sheet.value(r,current)
        if numeric(value):
            label=sheet.value(r,current-1)
            result[context].append((label,value))
    return result


def match_previous(label,bank,rows,currency=None):
    target=amount_key(label,bank)
    def same_unit(candidate):
        a,b=target[0] or currency,amount_key(candidate,bank)[0] or currency
        return not a or not b or a==b
    def compatible_product(candidate):
        a,b=product_signature(label),product_signature(candidate)
        return not a or not b or a==b
    # Prefer an exact complete caption when same-amount products coexist.
    found=[value for candidate,value in rows if caption_identity(candidate)==caption_identity(label)]
    if not found:
        found=[value for candidate,value in rows if amount_key(candidate,bank)[2]==target[2]
               and same_unit(candidate) and compatible_product(candidate)
               and amount_interval(candidate)==amount_interval(label) and amount_interval(label) is not None]
    if not found:
        # A newly split band may inherit a previous broader band only if that
        # older quote covers its entire interval, with compatible customer/unit.
        found=[value for candidate,value in rows if amount_key(candidate,bank)[2]==target[2]
               and same_unit(candidate) and compatible_product(candidate)
               and interval_contains(amount_interval(candidate),amount_interval(label))]
    if not found:
        # Conversely, a newly combined amount interval may be compared with
        # several prior intervals only when the entire range had ONE rate.
        # Require explicit full captions here: legacy amount-only rows do not
        # establish that separate tiers had the same product and eligibility.
        def full_identity(value):
            lines=text(value).splitlines()
            signature=product_signature(value)
            if len(lines)<2 or '/' not in lines[0] or not signature:return None
            head=caption_identity(lines[0])
            equivalent=bool(re.search(r'等值|equivalent',clean_amount(value),re.I))
            return head,signature,equivalent
        identity=full_identity(label)
        if identity is not None:
            tiers=[(amount_interval(candidate),value) for candidate,value in rows
                   if numeric(value) and same_unit(candidate) and full_identity(candidate)==identity]
            prior=equal_rate_coverage(amount_interval(label),tiers)
            if prior is not None:return prior
    return found[0] if found and len(set(found))==1 else '-'


def format_history(sheet,ref,styles,audit):
    bankcol,current=GRID[sheet.name]
    audit.setdefault('unresolved_history_alignment',[])
    audit.setdefault('citi_personal_rows',[])
    contexts,headers,_=row_contexts(sheet,bankcol)
    delta=first_delta(sheet)
    note_col=delta+1
    unmerge_written_cells(sheet,contexts,[note_col],inherit=True)
    refctx,refheaders,_=row_contexts(ref,bankcol)
    refgroups=row_groups(refctx)
    base_row=next(iter(refctx))
    amount_style=styles.customize(source_style(styles,ref,base_row,current-1),format_code='General',wrap=True,alignment='left')
    notes_style=styles.customize(amount_style,wrap=True)
    collapsed=[]
    by_identity=defaultdict(list)
    ocbc_low=ocbc_verified_low_rows(sheet,contexts,current,delta,audit)
    unresolved_rows={r:item['reason'] for item in audit['unresolved_history_alignment']
                     if item['sheet']==sheet.name for r in item['rows']}
    scb_candidates=defaultdict(list)
    citi_rows=defaultdict(list)
    citi_candidates=defaultdict(lambda:defaultdict(list))
    for r,context in contexts.items():
        bank=context[2]
        original=sheet.value(r,current-1)
        identity_amount=original
        cleaned=clean_amount(original)
        if sheet.name=='USD挂牌' and bank=='OCBC':
            if r in ocbc_low:
                identity_amount='USD 5,000–49,999'
                cleaned=OCBC_USD_BANDS[text(original)]
            elif text(original) in OCBC_USD_BANDS and text(original)!='$49,999':
                cleaned=OCBC_USD_BANDS[text(original)]
        priorvalue=sheet.value(r,current+1)
        rowref=refgroups.get(context,[base_row])[0]
        rate_style=styles.customize(source_style(styles,ref,rowref,current),wrap=False,alignment='right')
        sheet.put(r,current,sheet.value(r,current),rate_style)
        sheet.put(r,current+1,priorvalue,rate_style)
        note=eligibility_from_amount(original) if text(original)!=cleaned else ''
        existing=compact_notes(sheet.value(r,note_col))
        note=compact_notes(note+'；'+existing)
        audience=scb_customer_class(original,note) if sheet.name=='USD促销' and bank=='SCB' else None
        if sheet.name=='USD促销' and bank=='SCB':
            if cleaned=='-':cleaned='金额未列明'
            elif cleaned=='USD 25K)':cleaned='USD 25K（原表界限待核）'
            elif cleaned=='25k以上':cleaned='USD ≥25,000'
            cleaned+='\n'+(audience or '客户类别未注明')
            if audience is None:
                reason='SCB 原表未注明客户类别，未与其他客群合并'
                unresolved_rows[r]=reason
                audit['unresolved_history_alignment'].append({'sheet':sheet.name,'rows':[r],'reason':reason})
        sheet.put(r,current-1,cleaned,amount_style)
        # Remove the repeated pure amount segment; eligibility stays in notes.
        note='；'.join(p for p in note.split('；') if p and p!=cleaned)
        if r in unresolved_rows:
            note=compact_notes(note+'；'+unresolved_rows[r])
        sheet.put(r,note_col,note,notes_style)
        if bank=='CITI' and '促销' in sheet.name:
            citi_rows[context].append((r,citi_personal_product(original,note),
                                       bool(re.search(r'/\s*personal\b',text(original),re.I))))
        if sheet.value(r,bankcol) is not None:
            sheet.put(r,bankcol,sheet.value(r,bankcol),source_style(styles,ref,rowref,bankcol))
        base=float(ref.rows.get(rowref,{}).get('ht','15'))
        amount_width=float(width_map(ref).get(current-1,{}).get('width','30'))
        sheet.height(r,fitted_height([cleaned,note],[amount_width,70],base))
        key=amount_key(identity_amount,bank)
        if sheet.name=='USD促销' and bank=='SCB':
            # The visible amount alone is not a product identity: Personal,
            # Priority and Priority Private have distinct simultaneous rates.
            key=(key[0],key[1],audience or f'unknown-row-{r}')
            signature=note if audience else f'unknown-row-{r}'
            if audience and key[1] is not None:
                scb_candidates[context,key[0],key[1],audience].append((r,signature))
        elif bank=='CITI' and '促销' in sheet.name:
            signature=citi_product_identity(original,note)
            if signature and key[1] is not None:
                citi_candidates[context,key[0],key[1],signature[0]][signature[1]].append(r)
            else:
                signature=product_signature(original)
        else:
            signature=product_signature(original)
        identity=(context,key,signature)
        if bank!='CITI' and identity[1][1] is not None:
            by_identity[identity].append(r)
    for context,items in citi_rows.items():
        confirmed=[(r,product) for r,product,explicit in items
                   if explicit and product and numeric(sheet.value(r,current))]
        if not confirmed:
            audit['unresolved_history_alignment'].append({'sheet':sheet.name,
                'rows':[r for r,_,_ in items],'reason':'Citi 无本期可核实的 Personal 产品，未汇总'})
            continue
        products={product for _,product in confirmed}
        selected=max(confirmed,key=lambda item:sheet.value(item[0],current))[0]
        eligible=[r for r,product,_ in items if product in products]
        all_rows=[r for r,_,_ in items]
        anchor=all_rows[0]
        label=sheet.value(selected,current-1)
        note=compact_notes(text(sheet.value(selected,note_col))+'；仅展示 Personal 最高报价')
        sheet.put(anchor,current-1,label,amount_style)
        sheet.put(anchor,note_col,note,notes_style)
        for c in range(current,delta):
            rates=[sheet.value(r,c) for r in eligible if numeric(sheet.value(r,c))]
            sheet.put(anchor,c,max(rates) if rates else '-')
        sheet.height(anchor,fitted_height([label,note],[amount_width,70],float(sheet.rows[anchor].get('ht','15'))))
        if len(all_rows)>1:
            for r in all_rows[1:]:
                for rr,c in list(sheet.cells):
                    if rr==r:sheet.put(r,c,None)
            collapsed.append(all_rows)
        audit['citi_personal_rows'].append({'sheet':sheet.name,'tenor':context[1],
            'rows':all_rows,'included':eligible,'excluded':[r for r in all_rows if r not in eligible],
            'selected_current':selected})
    for rows in scb_candidates.values():
        if len(rows)>1 and len({signature for _,signature in rows})>1:
            affected=[r for r,_ in rows]
            reason='SCB 产品或资格条件不一致，历史未合并'
            audit['unresolved_history_alignment'].append({'sheet':sheet.name,'rows':affected,'reason':reason})
            for r in affected:
                sheet.put(r,note_col,compact_notes(text(sheet.value(r,note_col))+'；'+reason),notes_style)
    for signatures in citi_candidates.values():
        if len(signatures)<2:
            continue
        majority=max(signatures.values(),key=len)
        affected=[r for rows in signatures.values() if rows is not majority for r in rows]
        if not affected:
            continue
        reason='Citi 旧记录的产品或渠道条件不一致，未与本期合并'
        audit['unresolved_history_alignment'].append({'sheet':sheet.name,'rows':affected,'reason':reason})
        for r in affected:
            sheet.put(r,note_col,compact_notes(text(sheet.value(r,note_col))+'；'+reason),notes_style)
    for identity,rows in by_identity.items():
        if len(rows)<2:
            continue
        first=rows[0]
        # Never discard differing data from two amount/product histories.
        conflict=any(len({sheet.value(r,c) for r in rows if numeric(sheet.value(r,c))})>1 for c in range(current,delta))
        if conflict:
            reason='同一条件的历史利率存在冲突，未合并'
            audit['retained_amount_conflicts'].append({'sheet':sheet.name,'rows':rows,'amount':sheet.value(first,current-1),
                                                       'reason':reason})
            audit['unresolved_history_alignment'].append({'sheet':sheet.name,'rows':rows,'reason':reason})
            for r in rows:
                sheet.put(r,note_col,compact_notes(text(sheet.value(r,note_col))+'；'+reason),notes_style)
            continue
        for c in range(current,delta):
            values=[sheet.value(r,c) for r in rows if numeric(sheet.value(r,c))]
            if values:
                sheet.put(first,c,values[0])
        notes=list(dict.fromkeys(text(sheet.value(r,note_col)) for r in rows if sheet.value(r,note_col)))
        sheet.put(first,note_col,'；'.join(notes),notes_style)
        sheet.height(first,fitted_height([sheet.value(first,current-1),sheet.value(first,note_col)],
                                        [amount_width,70],float(sheet.rows[first].get('ht','15'))))
        for r in rows[1:]:
            for (rr,c) in list(sheet.cells):
                if rr==r:
                    sheet.put(r,c,None)
        collapsed.append(rows)
        if ((sheet.name=='USD促销' and identity[0][2]=='SCB') or
                (sheet.name=='USD挂牌' and identity[0][2]=='OCBC') or
                (identity[0][2]=='CITI' and '促销' in sheet.name)):
            audit['history_alignments'].append({'sheet':sheet.name,'rows':rows,'bank':identity[0][2],
                                                'tenor':identity[0][1],'label':sheet.value(first,current-1)})
    for r in headers:
        sheet.put(r,current+1,sheet.value(r,current+1),source_style(styles,ref,refheaders[0],current))
        sheet.put(r,note_col,'备注',source_style(styles,ref,refheaders[0],current-1))
    # Empty title/spacer rows must not acquire a dummy current rate.
    for r in range(1,sheet.maxrow+1):
        if r not in contexts and r not in headers and sheet.value(r,current)=='-':
            sheet.put(r,current,None)
        if r not in contexts:
            sheet.height(r,24.75 if r==1 else 15)
    mapping=collapse_rows(sheet,collapsed,audit)
    current_rows=sorted({mapping[r] for r in contexts})
    final_contexts,_,_=row_contexts(sheet,bankcol)
    for r in current_rows:
        now,previous=sheet.value(r,current),sheet.value(r,current+1)
        if numeric(now) and not numeric(previous):
            context=final_contexts[r]
            audit['missing_previous'].append({'sheet':sheet.name,'row':r,'bank':context[2],
                                              'amount':sheet.value(r,current-1),'tenor':context[1]})
    unmerge_written_cells(sheet,current_rows,[current-1,current,current+1,delta,note_col])
    apply_delta(sheet,current_rows,current,delta,styles,source_style(styles,ref,base_row,current))
    copy_layout(sheet,ref,styles,current,delta)
    if ref.value(1,bankcol):
        sheet.put(1,bankcol,ref.value(1,bankcol),source_style(styles,ref,1,bankcol))
    widths=width_map(sheet)
    widths[note_col]=dict(widths.get(note_col,{}),width='70',hidden='0',customWidth='1')
    set_columns(sheet,widths)
    finish_history_headers(sheet,ref,styles,bankcol,current,delta)


def format_matrix(sheet,ref,styles,audit):
    bankcol=1 if sheet.name=='SGD挂牌' else 2
    amountcol=bankcol+1
    note_cols=[c for (r,c) in sheet.cells if r==2 and text(sheet.value(r,c)) in ('金额要求','备注','其他','其他要求','Others')]
    if len(note_cols)!=1:
        raise ValueError(f'{sheet.name}: expected one qualification column, found {note_cols}')
    note_col=note_cols[0]
    unmerge_written_cells(sheet,range(3,sheet.maxrow+1),[note_col],inherit=True)
    base=3
    amountstyle=styles.customize(source_style(styles,ref,base,amountcol),format_code='General',wrap=True,alignment='left')
    notestyle=styles.customize(amountstyle,wrap=True)
    bank=None
    for r in range(3,sheet.maxrow+1):
        if sheet.value(r,bankcol):
            bank=text(sheet.value(r,bankcol))
        original=sheet.value(r,amountcol)
        if original is None:
            continue
        amount=clean_amount(original)
        note=compact_notes(sheet.value(r,note_col))
        qualifications=eligibility_from_amount(original)
        if qualifications != amount:
            note=compact_notes(qualifications+'；'+note)
        sheet.put(r,amountcol,amount,amountstyle)
        sheet.put(r,note_col,note,notestyle)
        if sheet.value(r,bankcol):
            sheet.put(r,bankcol,sheet.value(r,bankcol),source_style(styles,ref,base,bankcol))
        for c in range(amountcol+1,note_col):
            if sheet.value(r,c) is not None:
                sheet.put(r,c,sheet.value(r,c),source_style(styles,ref,base,c))
        height=27 if sheet.name=='SGD挂牌' else float(ref.rows.get(base,{}).get('ht','15.75'))
        amountwidth=float(width_map(ref).get(amountcol,{}).get('width','22'))
        sheet.height(r,fitted_height([amount,note],[amountwidth,70],height))
    sheet.put(1,bankcol,ref.value(1,bankcol),source_style(styles,ref,1,bankcol))
    sheet.put(2,note_col,'备注',source_style(styles,ref,2,amountcol))
    copy_layout(sheet,ref,styles)
    widths=width_map(sheet)
    widths[note_col]=dict(widths.get(note_col,{}),width='70',hidden='0',customWidth='1')
    for c in range(amountcol+1,note_col):
        widths[c]=dict(widths.get(c,{}),width=widths.get(c,{}).get('width','12'),hidden='0',customWidth='1')
        if float(widths[c].get('width','0'))<4:
            widths[c]['width']='12'
    set_columns(sheet,widths)
    # Ignore purely styled cells beyond the last actual business column.
    sheet.cells={key:element for key,element in sheet.cells.items() if key[1]<=note_col or sheet.value(*key) is not None}


def format_summary(sheet,ref,styles,winners,as_of):
    for (r,c),cell in list(sheet.cells.items()):
        if (r,c) in ref.cells:
            cell.set('s',str(source_style(styles,ref,r,c)))
    for r,row in ref.rows.items():
        if 'ht' in row.attrib:
            sheet.height(r,float(row.get('ht')))
    # Locate the SGD summary table rather than assuming that it fills the page.
    start=next(r for (r,c) in sheet.cells if c==2 and sheet.value(r,c)=='Bank')
    sheet.put(start-1,2,ref.value(start-1,2),source_style(styles,ref,start-1,2))
    tenorcols={c:text(sheet.value(start,c)) for c in range(3,10)}
    for r in range(start+1,sheet.maxrow+1):
        label=text(sheet.value(r,2))
        if label=='Bank' or ('利率' in label and 'SGD' not in label):
            break
        if not label:
            continue
        bank=bank_name(label)
        notes=[]
        for c,tenor in tenorcols.items():
            q=winners.get((bank,tenor))
            sheet.put(r,c,q.rate if q else '-')
            if q and q.actual!=tenor:
                notes.append(f'{tenor}列实际{q.actual}')
        # Rebuild source-dependent customer descriptions; a Preferred spread
        # from the old summary would contradict its new Personal-only values.
        chosen=[q for (b,t),q in winners.items() if b==bank and q]
        amounts=list(dict.fromkeys(q.amount for q in chosen))
        amount_style=styles.customize(int(sheet.cell(r,10).get('s','0')),format_code='General',wrap=True,alignment='left')
        sheet.put(r,10,'\n'.join(amounts) if amounts else '-',amount_style)
        note=compact_notes('；'.join(q.notes for q in chosen if q.notes))
        sheet.put(r,11,note,styles.customize(int(sheet.cell(r,11).get('s','0')),format_code='General',wrap=True,alignment='left'))
        widths=width_map(ref)
        sheet.height(r,fitted_height([sheet.value(r,10),note],
                                    [float(widths.get(c,{}).get('width','30')) for c in (10,11)],
                                    float(ref.rows.get(r,{}).get('ht','23.25'))))
    sheet.put(2,6,serial(as_of))
    copy_layout(sheet,ref,styles)


def format_premier(sheet,ref,styles):
    """Apply reference styles by column role, even after new tenors are added."""
    headers=sorted(r for r,c in sheet.cells if c==3 and text(sheet.value(r,c))=='Minimum Amount')
    ref_header=next(r for r,c in ref.cells if c==3 and text(ref.value(r,c))=='Minimum Amount')
    ref_note=next(c for r,c in ref.cells if r==ref_header and text(ref.value(r,c))=='其他')
    ref_columns={text(ref.value(ref_header,c)):c for r,c in ref.cells if r==ref_header}
    reference=width_map(ref)
    widths=width_map(sheet)
    live_rate_columns=set()
    for index,header in enumerate(headers):
        note_col=next((c for r,c in sheet.cells if r==header and text(sheet.value(r,c))=='其他'),None)
        if note_col is None:raise ValueError(f'Premier Rates header {header}: missing notes column')
        end=headers[index+1]-1 if index+1<len(headers) else sheet.maxrow+1
        rows=[r for r in range(header+1,end) if sheet.value(r,3) is not None]
        unmerge_written_cells(sheet,rows,[note_col],inherit=True)
        for c in range(1,note_col+1):
            source_col=c if c<=3 else ref_note if c==note_col else ref_columns.get(text(sheet.value(header,c)),5)
            widths[c]=dict(reference.get(source_col,{}),customWidth='1')
            if 4<=c<note_col and any(numeric(sheet.value(r,c)) for r in rows):
                live_rate_columns.add(c)
            sheet.cell(header,c).set('s',str(source_style(styles,ref,ref_header,source_col)))
            for r in rows:
                base=source_style(styles,ref,ref_header+1,source_col)
                style=styles.customize(base,format_code='0.00%' if 4<=c<note_col else 'General',wrap=True,
                                       alignment='center' if c==1 or 4<=c<note_col else 'left')
                sheet.cell(r,c).set('s',str(style))
        sheet.height(header,float(ref.rows[ref_header].get('ht','28')))
        sheet.cell(header-1,1).set('s',str(source_style(styles,ref,ref_header-1,1)))
        for r in rows:
            original=text(sheet.value(r,3))
            if re.search(r'AUM|eligible|elite customers',original,re.I):
                amount,eligibility='-',original
            else:
                amount,eligibility=clean_amount(original),eligibility_from_amount(original)
            notes=compact_notes(eligibility+'；'+text(sheet.value(r,note_col)))
            for c,value in ((3,amount),(note_col,notes)):
                sheet.put(r,c,value,int(sheet.cell(r,c).get('s','0')))
            sheet.height(r,fitted_height([sheet.value(r,2),amount,notes],
                                        [float(widths.get(c,{}).get('width','30')) for c in (2,3,note_col)],15))
    # Every live table cell above has its own imported style, including blank
    # rate cells. The reference's column-default styles contain bottom borders
    # and would otherwise draw horizontal rules across every empty spacer/tail
    # row. Keep widths and hidden flags, but do not style an entire empty column.
    for attributes in widths.values():
        attributes.pop('style',None)
    # Visibility is sheet-wide. A later currency section with no 1M quote
    # must not re-hide a column containing a current quote in another section.
    # Empty tenure columns still follow the reference's hidden preference.
    for c in live_rate_columns:
        widths[c]['hidden']='0'
        if float(widths[c].get('width','0'))<4:
            widths[c]['width']='12'
    set_columns(sheet,widths)


def format_summary_details(book,ref,styles,audit):
    """Finish every summary block using its own amount/notes headers."""
    sheet=next(s for s in book.sheets.values() if s.name.strip()=='最高报价汇总')
    headers=sorted(r for (r,c) in sheet.cells if c==2 and sheet.value(r,c)=='Bank')
    widths=width_map(sheet)
    audit['summary_rate_corrections']=[]
    for index,header in enumerate(headers[1:],1):
        multi=sheet.value(header+1,15)=='促销金额'
        labels=header+1 if multi else header
        amount=next((c for (r,c) in sheet.cells if r==labels and
                     ('amount' in text(sheet.value(r,c)).lower() or text(sheet.value(r,c))=='促销金额')),None)
        note=next((c for (r,c) in sheet.cells if r==labels and text(sheet.value(r,c)).lower() in ('others','要求','备注','其他')),None)
        if amount is None or note is None:
            raise ValueError(f'Summary header {header}: amount/qualification columns are missing')
        if multi:
            source_name='其他外币促销利率'
            widths[amount]=dict(widths.get(amount,{}),width='27',customWidth='1')
            widths[note]=dict(widths.get(note,{}),width='55',customWidth='1')
        else:
            title=' '.join(text(sheet.value(header-1,c)) for c in range(2,amount))
            source_name='USD促销' if '美元' in title and '促销' in title else 'USD挂牌' if '美元' in title else 'CNY挂牌' if '人民币' in title else None
            if source_name is None:
                raise ValueError(f'Unknown summary section: {title}')
            if ref.value(header-1,2):
                sheet.put(header-1,2,ref.value(header-1,2))
        source=book.sheets[source_name]
        bc,current=GRID[source_name]
        ctx,_,_=row_contexts(source,bc)
        groups=row_groups(ctx)
        ratecols={}
        currency=source_name[:3]
        for c in range(3,amount):
            if multi:
                label=text(sheet.value(header,c))
                for chinese,code in CURRENCIES.items():
                    if chinese in label:currency=code
            tenor=text(sheet.value(labels,c))
            if re.fullmatch(r'\d+[MD]',tenor):ratecols[c]=(currency,tenor)
        end=headers[index+1] if index+1<len(headers) else sheet.maxrow+1
        body=[]
        for r in range(labels+1,end):
            label=text(sheet.value(r,2))
            if not label or not re.fullmatch(r'[A-Za-z][A-Za-z /&.-]*',label):
                continue
            body.append(r)
            bank=bank_name(label)
            amounts=[]
            misplaced_notes=[]
            for c,(currency,tenor) in ratecols.items():
                matches=[rr for rr in groups.get((currency,tenor,bank),[]) if numeric(source.value(rr,current))]
                highest=max((source.value(rr,current) for rr in matches),default='-')
                old=sheet.value(r,c)
                # Some summary tenors have no displayed detail section (e.g.
                # CNY 18M/24M). Their valid cached rates remain authoritative.
                replacement=highest if matches else old if numeric(old) else '-'
                if not numeric(old) and old not in (None,'','-'):
                    misplaced_notes.append(text(old))
                if replacement!=old:
                    audit['summary_rate_corrections'].append({'cell':address(r,c),'bank':bank,'currency':currency,'tenor':tenor,'old':str(old),'new':str(highest)})
                    sheet.put(r,c,replacement)
                for rr in matches:
                    if source.value(rr,current)==highest:
                        value=clean_amount(source.value(rr,current-1))
                        if value not in amounts and value not in ('-','未列明'):
                            amounts.append(value)
            original=text(sheet.value(r,amount))
            extra=eligibility_from_amount(original)
            if re.search('见.*(?:挂牌|促销)|取本期|产品门槛见',original):
                extra=''
            value='\n'.join(amounts) if amounts else clean_amount(original)
            notes=compact_notes('；'.join([text(sheet.value(r,note)),extra]+misplaced_notes))
            for c,v in ((amount,value),(note,notes)):
                style=styles.customize(int(sheet.cell(r,c).get('s','0')),format_code='General',wrap=True,alignment='left')
                sheet.put(r,c,v,style)
        # USD promotional notes can use the otherwise empty J/K cells, while
        # preserving the shared widths of the SGD tenor columns above them.
        note_end=max(note,11) if source_name=='USD促销' else note
        for r in [labels]+body:
            if note_end>note and all(sheet.value(r,c) in (None,'') for c in range(note+1,note_end+1)):
                unmerge_written_cells(sheet,[r],range(note,note_end+1))
                merges=sheet.root.find(M+'mergeCells')
                if merges is None:
                    merges=ET.Element(M+'mergeCells');sheet.insert_element(merges)
                ET.SubElement(merges,M+'mergeCell',ref=f'{address(r,note)}:{address(r,note_end)}')
                merges.set('count',str(len(merges)))
                note_width=sum(float(widths.get(c,{}).get('width','12')) for c in range(note,note_end+1))
            else:
                note_width=float(widths.get(note,{}).get('width','30'))
            if r in body:
                sheet.height(r,fitted_height([sheet.value(r,amount),sheet.value(r,note)],
                    [float(widths.get(amount,{}).get('width','22')),note_width],
                    float(ref.rows.get(r,{}).get('ht','15'))))
    set_columns(sheet,widths)


def find_previous(project, input_path, as_of, *, before=None):
    """Legacy archive lookup; never used by formatting or four-file delivery.

    Select the previous collection, then its verified correction-chain tip.

    A correction retains its originating live collection's time and all three
    source dates; it is never a new observation. Only completed, hash-verified
    correction workbooks may replace that observation. File mtimes, formatting
    outputs, and unrelated correction branches cannot determine the baseline.
    """
    project=Path(project).resolve()
    input_path=Path(input_path).resolve()
    candidates=[]
    current_stamp=before
    adjacent=input_path.parent/'workflow.json'
    if adjacent.exists() and current_stamp is None:
        seen=set()
        while adjacent.is_file() and adjacent.resolve() not in seen:
            seen.add(adjacent.resolve())
            data=json.loads(adjacent.read_text(encoding='utf-8-sig'))
            if data.get('mode')!='correction' or not data.get('source_workflow'):
                current_stamp=data.get('started_at')
                break
            source=Path(data['source_workflow']).resolve()
            adjacent=source if source.name=='workflow.json' else source/'workflow.json'

    def checked_outputs(data,required=False):
        hashes=data.get('output_hashes',{})
        for kind in ('report','rainbow'):
            expected=hashes.get(kind) or hashes.get('raw_'+kind)
            value=data.get(kind)
            if required and (not expected or not value):return False
            if not expected:continue # Older completed live manifests omit hashes.
            path=Path(value) if value else None
            if path is None or not path.is_file():return False
            if hashlib.sha256(path.read_bytes()).hexdigest()!=expected.lower():return False
        return True

    def correction_report(path,data):
        if checked_outputs(data,required=True):
            return Path(data['report']).resolve()
        # A user may subsequently edit the published copy. Never trust those
        # new bytes or rewrite its audit hash. A same-date SGD correction has
        # an explicit packaging plan pointing to its original generated pair;
        # accept that pair only when BOTH files still have the original hashes.
        try:
            plan=json.loads((path.parent/'table-validation-plan.json').read_text(encoding='utf-8-sig'))
            if plan.get('correction_kind')!='sgd_same_date_correction' or not plan.get('sgd_correction_plan'):
                return None
            if any(Path(plan[kind+'_output']).resolve()!=Path(data[kind]).resolve() for kind in ('report','rainbow')):
                return None
            source=json.loads(Path(plan['sgd_correction_plan']).read_text(encoding='utf-8-sig'))
            if source.get('as_of')!=data['source_dates']['sgd'] or source.get('date_column_shift')!=0:
                return None
            original=dict(data,**{kind:source[kind+'_output'] for kind in ('report','rainbow')})
            if checked_outputs(original,required=True):
                return Path(original['report']).resolve()
        except (OSError,KeyError,TypeError,json.JSONDecodeError):
            pass
        return None

    for path in (project/'runs').glob('all-*/workflow.json'):
        data=json.loads(path.read_text(encoding='utf-8-sig'))
        if data.get('status')!='complete' or data.get('mode')!='live' or not data.get('report'):
            continue
        source_dates=data.get('source_dates',{})
        if not {'sgd','board','fx'} <= source_dates.keys():
            continue
        dates={source_dates[k] for k in ('sgd','board','fx')}
        if len(dates)!=1:
            continue
        day=next(iter(dates))
        stamp=data.get('started_at',day)
        eligible=(stamp<current_stamp if current_stamp else day<as_of.isoformat()) and day<=as_of.isoformat()
        report=Path(data['report']).resolve()
        if eligible and report.is_file() and report!=input_path and checked_outputs(data):
            candidates.append((stamp,report,path.resolve(),data))
    if not candidates:
        raise ValueError('No previous complete collection found. Supply --previous with its report workbook.')
    _,report,origin,collection=max(candidates,key=lambda x:x[0])
    corrections={}
    for path in (project/'outputs').glob('*/workflow.json'):
        data=json.loads(path.read_text(encoding='utf-8-sig'))
        if data.get('status')!='complete' or data.get('mode')!='correction' or not data.get('source_workflow'):
            continue
        if data.get('project') and Path(data['project']).resolve()!=project:
            continue
        if any(data.get('source_dates',{}).get(key)!=collection['source_dates'][key] for key in ('sgd','board','fx')):
            continue
        corrected=correction_report(path,data)
        if corrected is None or corrected==input_path:continue
        parent=Path(data['source_workflow']).resolve()
        parent=parent if parent.name=='workflow.json' else parent/'workflow.json'
        corrections[path.resolve()]=(parent,corrected)

    # Walk only explicit parent edges from the chosen live collection. This
    # rejects orphaned corrections, cycles, hash-invalid ancestors and newer
    # files that were merely reformatted or copied into the outputs directory.
    reachable={origin:report}
    pending=dict(corrections)
    while pending:
        added=[path for path,(parent,_) in pending.items() if parent in reachable]
        if not added:break
        for path in added:
            _,corrected=pending.pop(path)
            reachable[path]=corrected
    parents={parent for path,(parent,_) in corrections.items() if path in reachable}
    tips=[path for path in reachable if path not in parents]
    if len(tips)!=1:
        raise ValueError('Multiple verified correction branches for the previous collection; supply --previous explicitly: '+', '.join(str(reachable[path]) for path in tips))
    return reachable[tips[0]]


def verify_output(path,expected_sheets,audit):
    verify_book(Book(path),expected_sheets,audit)
    audit['verification']['saved_file_readback']='passed'


def verify_book(book,expected_sheets,audit):
    from .premier_details import DETAIL_SHEET,validate_links
    premier_links=validate_links(book)
    permitted={c['address']:c['formula'] for c in premier_links}
    if list(book.sheets)!=expected_sheets:
        raise AssertionError('Output business sheet order differs from reference')
    formulas=[]
    for sheet in book.sheets.values():
        for (r,c),element in sheet.cells.items():
            f=element.find(M+'f')
            if f is not None:
                if sheet.name=='Premier Rates' and permitted.get(address(r,c))==f.text:continue
                if sheet.name not in GRID or not (f.text or '').startswith('IF(COUNT('):
                    raise AssertionError(f'Unexpected remaining formula {sheet.name}!{address(r,c)}')
                formulas.append((sheet.name,address(r,c)))
            if element.get('t')=='e':
                raise AssertionError(f'Error cell remains: {sheet.name}!{address(r,c)}')
    if any(name.startswith('xl/externalLinks/') for name in book.parts):
        raise AssertionError('External links remain')
    for name,(bc,current) in GRID.items():
        if name not in book.sheets:
            continue
        sheet=book.sheets[name]
        contexts,headers,_=row_contexts(sheet,bc)
        delta=first_delta(sheet)
        original=audit['comparison_columns'][name]
        if len(headers)!=len(original):
            raise AssertionError(f'Comparison section count changed: {name}')
        for header,pair in zip(headers,original):
            if parse_date(sheet.value(header,current))!=date.fromisoformat(pair['current_date']):
                raise AssertionError(f'Current date mismatch: {name}!{address(header,current)}')
            previous_date=date.fromisoformat(pair['previous_date']) if pair['previous_date'] else None
            if parse_date(sheet.value(header,current+1))!=previous_date:
                raise AssertionError(f'Previous date mismatch: {name}!{address(header,current+1)}')
        for r in contexts:
            now,old=sheet.value(r,current),sheet.value(r,current+1)
            expected=(now-old).quantize(Decimal('0.0000000001')) if numeric(now) and numeric(old) else '-'
            if sheet.value(r,delta)!=expected:
                raise AssertionError(f'Delta mismatch at {name}!{address(r,delta)}')
        for merge in sheet.root.findall(M+'mergeCells/'+M+'mergeCell'):
            ends=merge.get('ref').split(':')
            (r1,c1),(r2,c2)=pos(ends[0]),pos(ends[-1])
            if c1<=delta<=c2 and r1!=r2 and any(r1<=r<=r2 for r in contexts):
                raise AssertionError(f'Delta cells are hidden by a merged range: {name}!{merge.get("ref")}')
        if name=='SGD促销':
            keys=list(contexts.values())
            if len(keys)!=len(set(keys)):
                raise AssertionError('SGD has multiple main-rate rows per bank/tenor')
            rows={ (v[2],v[1]):r for r,v in contexts.items() }
            for item in audit['sgd_winners']:
                row=rows[item['bank'],item['tenor']]
                if sheet.value(row,current)!=Decimal(item['rate']):
                    raise AssertionError(f'Personal maximum mismatch: {item}')
    summary=next((s for s in book.sheets.values() if s.name.strip()=='最高报价汇总'),None)
    if summary:
        header=next(r for (r,c) in summary.cells if c==2 and summary.value(r,c)=='Bank')
        expected={(x['bank'],x['tenor']):Decimal(x['rate']) for x in audit['sgd_winners']}
        for r in range(header+1,summary.maxrow+1):
            bank=text(summary.value(r,2))
            if bank=='Bank' or '利率' in bank:
                break
            if not bank:
                continue
            for c in range(3,10):
                rate=expected.get((bank_name(bank),text(summary.value(header,c))),'-')
                if summary.value(r,c)!=rate:
                    raise AssertionError(f'SGD summary maximum mismatch at {address(r,c)}')
    audit['verification']={'in_memory_checks':'passed','saved_file_readback':'not_run','delta_formula_count':len(formulas),
        'remaining_source_sheets':int(DETAIL_SHEET in book.sheets),'premier_formula_count':len(premier_links),
        'external_links':0,'excel_native_render':'not_run'}


def format_report(input_path,template_path,output_path=None,*,previous_path=None,project_root=None,dry_run=False):
    """Return a JSON-serializable audit. Never overwrite source/template/output.

    With dry_run=True the complete transformation runs in memory, then returns
    its plan and findings without creating an XLSX. The same inputs and rules
    are used by CLI and future automation integration.
    """
    if previous_path is not None:
        raise ValueError('--previous / previous_path 已取消：只比较输入工作簿现有最新两列，不接受外部比较文件。')
    input_path,template_path=Path(input_path).resolve(),Path(template_path).resolve()
    if not input_path.is_file() or not template_path.is_file():
        raise FileNotFoundError('Input or reference workbook does not exist')
    output=Path(output_path).resolve() if output_path else None
    if not dry_run and (output is None or output.exists()):
        raise ValueError('Choose a new --output path; existing files are never overwritten')
    if output in (input_path,template_path):
        raise ValueError('Output must differ from input/reference')
    original_hashes={str(p):hashlib.sha256(p.read_bytes()).hexdigest() for p in (input_path,template_path)}
    book,template=Book(input_path),Book(template_path)
    as_of=infer_date(book)
    comparisons=comparison_columns(book)
    previous_dates={pair['previous_date'] for sections in comparisons.values() for pair in sections if pair['previous_date']}
    source_note_issues=[]
    quotes=sgd_quotes(book,as_of,source_note_issues)
    expected=[name for name in template.sheets if not is_source(name)]
    from .premier_details import DETAIL_SHEET
    if DETAIL_SHEET in book.sheets and DETAIL_SHEET not in expected:expected.append(DETAIL_SHEET)
    missing=set(expected)-set(book.sheets)
    unknown=set(book.sheets)-set(expected)-{n for n in book.sheets if is_source(n)}
    if missing or unknown:
        raise ValueError(f'Unmapped sheet layout. Missing={sorted(missing)}, extra business sheets={sorted(unknown)}')
    # Row counts and bank/product membership may change. A new currency/tenor
    # scope, however, needs an explicit reference layout and summary mapping.
    # Refuse it before editing rather than silently reuse a different section.
    for name,(bankcol,_) in GRID.items():
        if name not in book.sheets:
            continue
        current_scopes={(currency,tenor) for currency,tenor,_ in row_contexts(book.sheets[name],bankcol)[0].values()}
        reference_scopes={(currency,tenor) for currency,tenor,_ in row_contexts(template.sheets[name],bankcol)[0].values()}
        unmapped=current_scopes-reference_scopes
        if unmapped:
            raise ValueError(f'Unmapped currency/tenor in {name}: {sorted(unmapped)}; add reference and summary mappings first')
    audit={'version':2,'input':str(input_path),'template':str(template_path),'previous':None,
        'comparison_mode':'latest_two_columns','comparison_source':str(input_path),'comparison_columns':comparisons,
        'as_of':as_of.isoformat(),'previous_date':next(iter(previous_dates)) if len(previous_dates)==1 else None,
        'output':str(output) if output else None,
        'dry_run':dry_run,'formulas_frozen':0,'legacy_errors':[],'rows_removed':{},'sgd_winners':[],
        'historical_consolidations':[],'history_alignments':[],'unresolved_history_alignment':[],
        'citi_personal_rows':[],
        'historical_text_rates':[],'missing_previous':[],'retained_amount_conflicts':[],
        'source_note_issues':source_note_issues,
        'policy':{'sgd_main_and_summary':'Personal maximum only; no Premier/Preferred fallback',
                  'hlf_8m':'include in 9M maximum with actual 8M note','delta':'existing latest column minus adjacent original date column; no external history lookup',
                  'legacy_errors':'replace with dash; preserve original error/formula in this report'},
        'input_sha256':original_hashes}
    freeze_values(book,audit)
    normalize_historical_rates(book,audit)
    styles=StyleMap(book,template)
    winners=format_sgd(book.sheets['SGD促销'],template.sheets['SGD促销'],styles,quotes,audit)
    for name in expected:
        if name==DETAIL_SHEET:continue
        sheet,ref=book.sheets[name],template.sheets[name]
        if name in GRID and name!='SGD促销':
            format_history(sheet,ref,styles,audit)
        elif name.endswith('挂牌') and name not in GRID:
            format_matrix(sheet,ref,styles,audit)
        elif name.strip()=='最高报价汇总':
            format_summary(sheet,ref,styles,winners,as_of)
        elif name in ('Premier Rates','Bank List'):
            for (r,c),element in sheet.cells.items():
                if (r,c) in ref.cells:
                    element.set('s',str(source_style(styles,ref,r,c)))
            for r,row in ref.rows.items():
                if 'ht' in row.attrib and (name!='Premier Rates' or r in sheet.rows):
                    sheet.height(r,float(row.get('ht')))
            copy_layout(sheet,ref,styles)
            if name=='Premier Rates':
                format_premier(sheet,ref,styles)
    summary_name=next(name for name in expected if name.strip()=='最高报价汇总')
    format_summary_details(book,template.sheets[summary_name],styles,audit)
    removed=[n for n in book.sheets if n not in expected]
    for name in removed:
        book.drop_sheet(name)
    sheet_nodes=book.workbook.find(M+'sheets')
    sheet_nodes[:]=[book.sheets[name].node for name in expected]
    book.sheets={name:book.sheets[name] for name in expected}
    book.detach_external(removed)
    audit['removed_source_sheets']=removed
    verify_book(book,expected,audit)
    if not dry_run:
        output.parent.mkdir(parents=True,exist_ok=True)
        with tempfile.TemporaryDirectory(prefix='report-format-',dir=output.parent) as folder:
            temporary=Path(folder)/'validated.xlsx'
            book.save(temporary)
            verify_output(temporary,expected,audit)
            # Exclusive output creation also protects against a concurrent run.
            with output.open('xb') as target:
                target.write(temporary.read_bytes())
        audit['output_sha256']=hashlib.sha256(output.read_bytes()).hexdigest()
    for p,digest in original_hashes.items():
        if hashlib.sha256(Path(p).read_bytes()).hexdigest()!=digest:
            raise AssertionError(f'Source changed during formatting: {p}')
    audit['sources_unchanged']=True
    return audit


def main(argv=None):
    parser=argparse.ArgumentParser(description='离线整理市场利率调研：Personal最高值、原表最新两列增幅、金额与版式对齐')
    parser.add_argument('--input',required=True,type=Path,help='待整理的完整调研工作簿（含采集明细）')
    parser.add_argument('--template',required=True,type=Path,help='格式参考工作簿')
    parser.add_argument('--previous',type=Path,help=argparse.SUPPRESS)
    parser.add_argument('--output',type=Path,help='新的输出xlsx路径，禁止覆盖已有文件')
    parser.add_argument('--project-root',type=Path,help=argparse.SUPPRESS)
    parser.add_argument('--audit',type=Path,help='处理报告JSON路径，禁止覆盖已有文件')
    parser.add_argument('--dry-run',action='store_true',help='完整预检查，仅输出报告，不生成xlsx')
    args=parser.parse_args(argv)
    if not args.dry_run and not args.output:
        parser.error('正式执行需要 --output；只检查请使用 --dry-run')
    audit_path=args.audit or (args.output.with_suffix('.format-report.json') if args.output else None)
    if audit_path and args.output and audit_path.resolve()==args.output.resolve():
        parser.error('--audit 与 --output 必须是不同路径')
    if audit_path and audit_path.exists():
        parser.error(f'报告文件已存在，请换新路径：{audit_path}')
    try:
        result=format_report(args.input,args.template,args.output,previous_path=args.previous,
                             project_root=args.project_root,dry_run=args.dry_run)
        if audit_path:
            audit_path.parent.mkdir(parents=True,exist_ok=True)
            with audit_path.open('x',encoding='utf-8') as stream:
                json.dump(result,stream,ensure_ascii=False,indent=2,default=str)
        print(json.dumps({k:result[k] for k in ('dry_run','as_of','previous_date','comparison_mode','comparison_columns','output','formulas_frozen','rows_removed','sources_unchanged')},ensure_ascii=False,indent=2))
        print(f'历史错误 {len(result["legacy_errors"])}；历史归并 {len(result["historical_consolidations"])}；相邻列缺失报价 {len(result["missing_previous"])}')
        if audit_path:
            print(f'处理报告：{audit_path}')
        return 0
    except (ValueError,FileNotFoundError,AssertionError) as exc:
        parser.exit(2,f'整理失败：{exc}\n')


if __name__=='__main__':
    raise SystemExit(main())
