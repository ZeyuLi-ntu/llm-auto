"""Resume failed source downloads without replacing successful evidence."""
from copy import deepcopy
from datetime import datetime
import hashlib
from pathlib import Path
import re
import shutil
from uuid import uuid4

from .common import confined, digest, load, save
from .network_retry import event, transient


def raise_capture_failures(failures):
    """Preserve full causes across a batch/child-process boundary."""
    if not failures:return
    detail='；'.join(bank+'：'+str(error) for bank,error in failures)
    if all(transient(error) for _,error in failures):
        raise ConnectionError('采集暂时失败，已完成银行保留：'+detail)
    raise ValueError('CAPTURE_REQUIRES_REVIEW：采集未完成：'+detail)


def archive_child(path, root):
    path, root = Path(path).resolve(), Path(root).resolve()
    target = root / (path.name + '-failed-' + datetime.now().strftime('%Y%m%d-%H%M%S-') + uuid4().hex[:8])
    if path.parent != root or target.resolve().parent != root:
        raise ValueError('恢复归档路径越界')
    path.rename(target)
    return target


def validate_pages(pages, evidence):
    for page in pages:
        if page.get('sha256') != hashlib.sha256(page['text'].encode()).hexdigest():
            raise ValueError('已成功来源的文字校验不一致，停止自动恢复')
        text = confined(evidence, page['id'] + '.txt')
        if not text.exists() or text.read_text(encoding='utf-8') != page['text']:
            raise ValueError('已成功来源的文字文件被修改，停止自动恢复')
        for name, expected in page.get('image_hashes', {}).items():
            if hashlib.sha256(confined(evidence, name).read_bytes()).hexdigest() != expected:
                raise ValueError('已成功来源的图片被修改，停止自动恢复')


def failures_for(receipt, config):
    if 'failures' in receipt:
        failures = receipt['failures']
        if {f['error'] for f in failures} != set(receipt['errors']):
            raise ValueError('来源发现未完成；请检查采集范围，不能忽略未采集的链接')
        return failures
    # Compatibility with captures saved before structured failure records.
    result = []
    for error in receipt['errors']:
        match = re.match(r'(.+?) (https?://\S+): \w+:', error)
        if not match:
            raise ValueError('旧采集错误无法安全定位来源：' + error)
        bank, url = match.groups()
        candidates = [s for s in config['sources'] if s['bank'] == bank and url in s['urls']]
        if len(candidates) != 1:
            raise ValueError('旧失败来源不唯一，不能猜测重采范围：' + url)
        result.append(dict(source_id=candidates[0]['id'], bank=bank, url=url, depth=0,
                           error=error, retryable=transient(error)))
    return result


def resume_sources(config, evidence, *, retry_scb_403_in_chrome=False):
    from .capture import capture_sources, pdf_seed_url
    evidence = Path(evidence)
    receipt = load(evidence / 'capture.json')
    validate_pages(receipt['pages'], evidence)
    if not receipt['errors']:
        return receipt
    failures = failures_for(receipt, config)
    by_id={s['id']:s for s in config['sources']}
    def chrome_retry(failure):
        source=by_id.get(failure['source_id'])
        access_denied=any(marker in failure['error'] for marker in
                          ('页面HTTP 403', 'PDF HTTP 403', '页面HTTP 567', 'PDF HTTP 567'))
        html_pdf=('附件不是PDF' in failure['error'] and 'text/html' in failure['error']
                  and (source is None or failure.get('pdf_session_attempted')
                       or pdf_seed_url(config,source) is None))
        return ((access_denied or html_pdf) and not failure.get('visible_chrome_attempted')
                and (config.get('browser_channel')!='chrome' or
                     (retry_scb_403_in_chrome and failure['source_id']=='scb-sgd-promo')))
    def pdf_session_retry(failure):
        source=by_id.get(failure['source_id'])
        return ('附件不是PDF' in failure['error'] and source is not None
                and not failure.get('pdf_session_attempted')
                and pdf_seed_url(config,source) is not None)
    blocked = [f['error'] for f in failures if not f['retryable']
               and not f.get('reviewed_structure_change') and not chrome_retry(f)
               and not pdf_session_retry(f)]
    if blocked:
        raise ValueError('来源或页面结构需要处理，不能作为断网重试：' + '；'.join(blocked))
    retry_config = deepcopy(config)
    if any(chrome_retry(f) for f in failures):
        retry_config['browser_channel']='chrome'
    retry_config['sources'] = []
    for source in config['sources']:
        items = [f for f in failures if f['source_id'] == source['id']]
        if not items:
            continue
        # Retain absolute link depth and the remaining page budget across
        # repeated resumes, including legacy pages without source_id.
        existing=[p for p in receipt['pages'] if p.get('source_id')==source['id'] or
                  p['id']==hashlib.sha256((source['id']+p.get('requested_url',p['url'])).encode()).hexdigest()[:20]]
        remaining=source.get('max_pages',8)-len(existing)
        if remaining < len(items):
            raise ValueError('已保存来源超过原采集页数预算，不能扩大范围重采')
        item=deepcopy(source)
        if seed := pdf_seed_url(config, source):
            item['pdf_seed_url']=seed
        item.update(urls=[f['url'] for f in items],max_pages=remaining,
                    _initial_depths={f['url']:f['depth'] for f in items},
                    _skip_urls=[p.get('requested_url',p['url']) for p in existing])
        retry_config['sources'].append(item)
    if not retry_config['sources']:
        raise ValueError('找不到失败请求对应的冻结配置')
    attempt = evidence / '.recovery' / uuid4().hex
    save(attempt / 'before.json', receipt)
    event('capture_resume', sources=[dict(bank=f['bank'], url=f['url']) for f in failures],
          successful_pages_reused=len(receipt['pages']))
    pages, errors = capture_sources(retry_config, attempt / 'evidence')
    fresh = load(attempt / 'evidence/capture.json')
    validate_pages(pages, attempt / 'evidence')
    old_ids = {p['id'] for p in receipt['pages']}
    if old_ids & {p['id'] for p in pages} or len({p['id'] for p in pages}) != len(pages):
        raise ValueError('补采与已成功来源标识冲突，未覆盖旧资料')
    for file in (attempt / 'evidence').iterdir():
        if not file.is_file() or file.name in {'capture.json', 'index.html'}:
            continue
        dest = confined(evidence, file.name)
        if dest.exists():
            previous = attempt / 'previous-evidence'
            previous.mkdir(exist_ok=True)
            shutil.copy2(dest, previous / file.name)
        shutil.copy2(file, dest)
    merged = dict(pages=receipt['pages']+pages, errors=errors, failures=fresh['failures'],
                  complete=fresh['complete'], recovery=receipt.get('recovery', [])+[str(attempt)],
                  previous_errors=list(dict.fromkeys(receipt.get('previous_errors', [])+receipt['errors'])))
    validate_pages(merged['pages'], evidence)
    save(evidence / 'capture.json', merged)
    return merged


def recover_pilot_capture(root, *, scb_visible_chrome=False):
    """Bind fresh evidence before extraction; never reuse stale model output."""
    from .pipeline import evidence_index
    root = Path(root)
    run = load(root / 'run.json')
    config = load(root / 'config.snapshot.json')
    evidence = root / 'evidence'
    old = load(evidence / 'capture.json')
    if scb_visible_chrome:
        if old['errors'] and {source['id'] for source in config['sources']} != {'scb-sgd-promo'}:
            raise ValueError('可见 Chrome 恢复只适用于 SCB 促销来源')
        if {source['id'] for source in config['sources']} == {'scb-sgd-promo'}:
            config['browser_channel'] = 'chrome'
    receipt = resume_sources(config, evidence, retry_scb_403_in_chrome=scb_visible_chrome)
    if digest(receipt['pages']) != run['evidence_hash'] or receipt['errors'] != old['errors']:
        save(root / ('capture-before-recovery-' + uuid4().hex + '.json'), run)
        # Capture errors stop extraction, but legacy tasks might have cached it.
        for file in root.glob('model-*.json'):
            if '-previous-' not in file.stem and '-failed-' not in file.stem:
                archive_child(file, root)
        prior_errors=set(old['errors']+receipt.get('previous_errors',[]))
        non_capture = [e for e in run.get('errors', []) if e not in prior_errors
                       and not e.startswith(('TERMS_REVIEW:', 'llm:'))]
        run.update(pages=receipt['pages'], errors=non_capture+receipt['errors'],
                   evidence_hash=digest(receipt['pages']), metadata=[])
        run.pop('llm', None)
        save(root / 'run.json', run)
        evidence_index(receipt['pages'], evidence)
    if receipt['errors']:
        raise ValueError('仍有来源未下载成功；网络恢复后双击“继续上次全量任务.cmd”：' + '；'.join(receipt['errors']))
    return run, config
