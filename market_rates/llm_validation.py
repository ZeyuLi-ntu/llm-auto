"""Source-bound checks for one text result. No second model result is inferred."""
from collections import Counter
from decimal import Decimal
import re
from .schema import normalize, key, group_key
from .common import digest,load
from pathlib import Path

CONTRACT='llm-only-v1'

def require_text_run(run):
    if 'vlm' in run:raise ValueError('旧视觉／双路运行记录不能用于纯LLM版本，请重新采集')
    if not isinstance(run.get('llm'),dict):raise ValueError('缺少LLM提取结果')

def normalized_row_hashes(run):
    """Rebuild derived table rows from their verified source grids, never guesses.

    A quote such as 'amount | tenor | rate' is a table projection, not a
    contiguous passage. Accept it only if deterministic re-normalization of
    a hash-checked LLM source wave produces the entire identical offer.
    """
    from .board_wave import validate_wave,normalize_section
    pages={p['id']:digest(p) for p in run.get('pages',[])}
    def source(path):
        wave=validate_wave(path)
        if any(pages.get(p['id'])!=digest(p) for p in wave['pages']):
            raise ValueError('合并报价的来源页与已核验原件不符')
        return wave
    rows=[]
    for path in run.get('wide_sources',[]):
        wave=source(path)
        rows.extend(r for section in wave['sections'] for r in normalize_section(section,'llm'))
    if run.get('fx_sources'):
        from .fx_promo import normalize_fx
        from .pipeline import check_evidence
        from .table_validation import sha
        board_path=Path(run['board_dependency'])
        if sha(board_path/'run.json')!=run['board_dependency_sha']:raise ValueError('外币加点依赖的挂牌来源已变化')
        board=load(board_path/'run.json');require_text_run(board)
        check_evidence(board,board_path/'evidence')
        board_rows,blocked=validated_offers(board)
        if blocked:raise ValueError('外币促销依赖的挂牌结果未通过')
        if any(pages.get(p['id'])!=digest(p) for p in board['pages']):raise ValueError('挂牌依赖来源页不匹配')
        for path in run['fx_sources']:
            wave=source(path)
            rows.extend(r for section in wave['sections'] for r in normalize_fx(section,board_rows))
    return {digest(normalize(row)) for row in rows}


def offer_problems(row,run,source_rows=None):
    problems=[]
    try: row=normalize(row)
    except (ValueError,TypeError,KeyError) as exc:return ['报价结构错误：'+str(exc)]
    if row['rate_pct'] is not None and not Decimal('0')<=Decimal(row['rate_pct'])<=Decimal('25'):problems.append('利率数值超出允许范围')
    pages={p['id']:p for p in run.get('pages',[])}
    projected=digest(row) in (source_rows if source_rows is not None else normalized_row_hashes(run))
    compact=lambda x:re.sub(r'\s+','',str(x))
    for e in row['evidence']:
        page=pages.get(e['page_id'])
        if not page or not page.get('ok') or not page.get('complete') or page.get('bank')!=row['bank']:
            problems.append('来源缺失、不完整或银行不符');continue
        if not e.get('locator') or not str(e.get('quote','')).strip():problems.append('缺少原文摘录或定位');continue
        if not projected and compact(e['quote']) not in compact(page.get('text','')):problems.append('原文摘录不能在采集文字中定位')
    # Bank-specific parsers bind row/column, units and derived formulas before
    # this gate. Also reject a changed numeric result with unchanged evidence.
    numbers={Decimal(n.replace(',','')) for e in row['evidence']
             for n in re.findall(r'(?<![\d.])[+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?(?![\d.])',e['quote'])}
    if row['rate_pct'] is not None and Decimal(row['rate_pct']) not in numbers:
        problems.append('利率数值不能在来源摘录中定位')
    return sorted(set(problems))

def validated_offers(run):
    require_text_run(run)
    rows=run['llm'].get('offers',[]);counts=Counter(key(r) for r in rows)
    source_rows=normalized_row_hashes(run)
    blocked={group_key(r) for r in rows if counts[key(r)]!=1 or offer_problems(r,run,source_rows)}
    result=run['llm']
    if result.get('coverage_complete') is not True or result.get('unreadable'):
        blocked.update(group_key(r) for r in rows)
    return [r for r in rows if group_key(r) not in blocked],sorted(blocked)
