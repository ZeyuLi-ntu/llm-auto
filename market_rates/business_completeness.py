"""Cross-stage business scope, immutable provenance and normalized-rate ledger.

Missing/held records remain visible and never become zero or a full-coverage pass.
This complements source-specific table/term checks, not an independent LLM vote.
"""
from collections import Counter
from pathlib import Path
import hashlib
import html
from .common import load,save,digest
from .schema import normalize,key,facts
from .pipeline import check_evidence
from .board_coverage import required_scope,canonical_bank
from .workbook_policy import presentation_currency

def audit_sources(sources,report,*,expected_fx=None):
    ledger=[];issues=[];blockers=[];manifests=[];runs={}
    for category,root in sources.items():
        root=Path(root);run=load(root/'run.json');runs[category]=run
        check_evidence(run,root/'evidence')
        errors=[]
        for error in run.get('errors',[]):
            if isinstance(error,str) and error.startswith('TERMS_REVIEW:'):
                issues.append(dict(category=category,kind='terms_review',reason=error))
            else:errors.append(error)
        if errors:blockers.append(dict(category=category,reason='采集仍有错误',detail=errors))
        lane=run.get('llm',{})
        if lane.get('coverage_complete') is not True or lane.get('unreadable'):blockers.append(dict(category=category,reason='本地LLM报告内容不完整'))
        pages={p['id']:p for p in run['pages']};seen={}
        for raw in lane.get('offers',[]):
            offer=normalize(raw);identity=key(offer)
            if identity in seen:
                blockers.append(dict(category=category,bank=offer['bank'],reason='重复或冲突报价',record_id=identity));continue
            seen[identity]=facts(offer)
            for e in offer['evidence']:
                page=pages.get(e['page_id'])
                if page is None or canonical_bank(page['bank'])!=canonical_bank(offer['bank']):
                    blockers.append(dict(category=category,bank=offer['bank'],reason='来源银行与报价不一致',record_id=identity))
            ledger.append(dict(category=category,record_id=identity,source_run=str(root.resolve()),offer=offer))
        for issue in run.get('coverage',[])+run.get('deferred',[])+run.get('source_statuses',[]):
            issues.append(dict(category=category,kind='source_status',detail=issue))
        manifests.append(dict(category=category,path=str((root/'run.json').resolve()),sha256=hashlib.sha256((root/'run.json').read_bytes()).hexdigest(),as_of=run['as_of'],records=len(seen)))
    if len({r['as_of'] for r in manifests})!=1:blockers.append(dict(reason='三个业务部分的资料日期不一致'))
    board_pairs={(canonical_bank(o['bank']),presentation_currency(o['currency'])) for o in runs['board']['llm']['offers']}
    required=required_scope(report)
    for r in required:
        if (r['bank'],r['currency']) not in board_pairs:issues.append(dict(category='board',kind='missing_scope',bank=r['bank'],currency=r['currency'],reason='输入表要求的银行/币种没有本期报价'))
    fx=runs['fx'];fx_banks={o['bank'] for o in fx['llm']['offers']}|{s['bank'] for s in fx.get('source_statuses',[])}
    for bank in set(expected_fx or [])-fx_banks:blockers.append(dict(category='fx',bank=bank,reason='银行既无报价也无明确来源状态'))
    sgd=runs['sgd'];cfg=Path(sources['sgd'])/'config.snapshot.json'
    if cfg.exists():
        for bank in set(load(cfg)['expected_banks'])-{o['bank'] for o in sgd['llm']['offers']}:
            blockers.append(dict(category='sgd',bank=bank,reason='配置要求的银行报价缺失'))
    return dict(version=1,validation_passed=not blockers,business_complete=not blockers and not issues,
                records=ledger,source_manifests=manifests,required_board_pairs=len(required),issues=issues,blockers=blockers)

def write_audit(work,sources,report,*,expected_fx=None,plans=()):
    result=audit_sources(sources,report,expected_fx=expected_fx)
    for path in plans:
        plan=load(Path(path)/'table-validation-plan.json')
        for d in plan.get('details',[]):
            if d.get('insertable') is False:
                result['issues'].append(dict(category=plan.get('kind'),kind='held_record',bank=d.get('bank'),currency=d.get('currency'),reason=d.get('hold_reason','缺少必要信息，未写入')))
    result['business_complete']=result['validation_passed'] and not result['issues']
    result['status']='blocked' if result['blockers'] else 'complete' if result['business_complete'] else 'completed_with_issues'
    work=Path(work);save(work/'rates-ledger.json',dict(records=result.pop('records'),sources=result['source_manifests']))
    result['ledger_sha256']=hashlib.sha256((work/'rates-ledger.json').read_bytes()).hexdigest()
    save(work/'business-completeness.json',result)
    esc=lambda x:html.escape(str(x))
    rows=''.join('<tr><td>'+esc(i.get('category',''))+'</td><td>'+esc(i.get('bank',(i['detail'].get('bank','') if isinstance(i.get('detail'),dict) else '')))+'</td><td>'+esc(i.get('reason',i.get('detail','')))+'</td></tr>' for i in result['blockers']+result['issues'])
    (work/'业务完整性检查.html').write_text('<!doctype html><meta charset="utf-8"><title>业务完整性检查</title><style>body{font:16px Microsoft YaHei;margin:32px;line-height:1.6}table{border-collapse:collapse}td,th{border:1px solid #ccc;padding:9px}</style><h1>业务完整性检查</h1><p>'+('完整完成' if result['business_complete'] else '校验失败，停止交付' if result['blockers'] else '运行完成，有明确缺项或待核条件')+'</p><p>依据本期来源、输入表要求范围和逐条金额、期限、客户条件检查；没有报价不会填成零。来源无公开报价也会保留状态。</p><table><tr><th>范围</th><th>银行</th><th>说明</th></tr>'+rows+'</table>',encoding='utf8')
    if result['blockers']:raise ValueError('业务完整性检查未通过：'+str(result['blockers'][:5]))
    return result
