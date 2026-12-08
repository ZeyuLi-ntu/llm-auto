"""Bank-scoped source refresh; captured data must still pass normal LLM checks."""
import asyncio
import hashlib
from pathlib import Path
import shutil
from uuid import uuid4

from .common import confined, digest, load, save
from .capture_recovery import archive_child
from .network_retry import event, transient


class SourceChanged(ValueError):
    def __init__(self, bank, source):
        self.bank, self.source = bank, source
        super().__init__('Source changed since discovery: ' + source)


def refresh_bank(discovery, bank):
    """Publish all fresh bank entries together, keeping the previous versions."""
    from scripts.probe_board_all import probe
    discovery = Path(discovery)
    before = load(discovery / 'status.json')
    old = [s for s in before if s['bank'] == bank]
    if not old:
        raise ValueError('来源清单中找不到银行：' + bank)
    records = [r for s in old for r in s['registry']]
    version = uuid4().hex
    staging = discovery / '.refresh' / version
    save(staging / 'before.json', old)
    # Use the frozen registry for this run, not edits made halfway through a run.
    asyncio.run(probe(staging / 'capture', [bank], records=records))
    fresh = load(staging / 'capture/status.json')
    identities = lambda xs: sorted(r['source_id'] for s in xs for r in s['registry'])
    failed=[s for s in fresh if s['status']!='captured']
    if fresh and identities(old)==identities(fresh) and failed and all(transient(s.get('error','')) for s in failed):
        raise ConnectionError(bank+' 官网刷新遇到暂时网络故障；旧来源已保留：'+'；'.join(s['error'] for s in failed))
    if not fresh or identities(old) != identities(fresh) or any(s['status'] != 'captured' for s in fresh):
        raise ValueError(bank + ' 官网刷新仍未完整，旧来源已保留；网络恢复后继续上次任务。')
    published = []
    for entry in fresh:
        src = confined(staging / 'capture', entry['id'])
        item = load(src / 'source.json')
        for name, expected in item['hashes'].items():
            if hashlib.sha256(confined(src, name).read_bytes()).hexdigest() != expected:
                raise ValueError('刷新来源文件校验失败')
        new_id = entry['id'] + '-refresh-' + version
        target = confined(discovery, new_id)
        shutil.copytree(src, target)
        item['id'] = new_id
        save(target / 'source.json', item)
        published.append(dict(entry, id=new_id))
    after = [s for s in before if s['bank'] != bank] + published
    save(staging / 'transition.json', dict(bank=bank, before=old, after=published))
    save(discovery / 'status.json', after)
    event('source_refreshed', bank=bank, version=version, sources=len(published))
    return version


def checked_capture(path):
    """Check captured bytes, not model correctness; verification follows later."""
    path = Path(path)
    run = load(path / 'run.json')
    if run.get('errors'):
        raise ValueError('来源采集仍有错误：' + str(run['errors']))
    if not run.get('pages') or not run.get('sections') or not run.get('tasks'):
        raise ValueError('来源采集不完整')
    if digest(run['pages']) != run['evidence_hash'] or digest(run['tasks']) != run['task_hash']:
        raise ValueError('采集摘要被修改')
    for item in run['pages'] + run['tasks']:
        for name, expected in item.get('image_hashes', {}).items():
            if hashlib.sha256(confined(path / 'evidence', name).read_bytes()).hexdigest() != expected:
                raise ValueError('来源证据被修改')
    for name, expected in run.get('source_file_hashes', {}).items():
        if hashlib.sha256(confined(path / 'evidence', name).read_bytes()).hexdigest() != expected:
            raise ValueError('来源文件被修改')
    return run


def merge_captures(parts, out):
    """Merge only source evidence; intentionally create no verification pass."""
    sources = [(Path(p), checked_capture(p)) for p in parts]
    out = Path(out)
    if out.exists():
        archive_child(out, out.parent)
    (out / 'evidence').mkdir(parents=True)
    run = dict(id=out.name, as_of=max(r['as_of'] for _, r in sources), bank_dates={},
               pages=[], sections=[], tasks=[], errors=[], source_file_hashes={}, demo=False,
               capture_sources=[])
    for path, source in sources:
        for key in ('pages', 'sections', 'tasks'):
            run[key].extend(source[key])
        run['bank_dates'].update(source['bank_dates'])
        run['source_file_hashes'].update(source.get('source_file_hashes', {}))
        run['capture_sources'].append(dict(path=str(path.resolve()), sha256=hashlib.sha256((path/'run.json').read_bytes()).hexdigest()))
        for file in (path / 'evidence').iterdir():
            if not file.is_file() or file.name == 'index.html':
                continue
            dest = confined(out / 'evidence', file.name)
            if dest.exists() and dest.read_bytes() != file.read_bytes():
                raise ValueError('合并来源文件名冲突')
            shutil.copy2(file, dest)
    for key in ('pages', 'sections', 'tasks'):
        if len({x['id'] for x in run[key]}) != len(run[key]):
            raise ValueError('合并来源标识重复：' + key)
    run.update(evidence_hash=digest(run['pages']), task_hash=digest(run['tasks']))
    # Write run.json last: interrupted evidence copying is never a completed bank.
    from .pipeline import evidence_index
    evidence_index(run['pages'], out/'evidence')
    save(out / 'run.json', run)
    return checked_capture(out)


def capture_with_recovery(discovery, out, banks, capture, *, max_refreshes=2):
    """Successful bank parts survive network/source failures and process restarts."""
    out = Path(out)
    if (out / 'run.json').exists():
        existing = load(out / 'run.json')
        if not existing.get('errors'):
            return checked_capture(out)
    parts = out.with_name(out.name + '-parts')
    parts.mkdir(parents=True, exist_ok=True)
    manifest = parts / 'recovery.json'
    state = load(manifest) if manifest.exists() else dict(banks={}, events=[])
    paths = []
    for bank in banks:
        part = confined(parts, out.name + '-' + bank.replace(' ', '-'))
        paths.append(part)
        if (part / 'run.json').exists() and not load(part/'run.json').get('errors'):
            checked_capture(part)
            event('bank_capture_reused', bank=bank, path=str(part))
            continue
        # Discovery may itself have exhausted network retries. Refresh that
        # bank before the adapter accesses missing tables/PDFs in its snapshot.
        status=load(Path(discovery)/'status.json')
        unavailable=[s for s in status if s['bank']==bank and s.get('status')=='unavailable']
        if unavailable and all(transient(s.get('error','')) for s in unavailable):
            refresh_bank(discovery,bank)
        for attempt in range(max_refreshes + 1):
            if part.exists():
                archive = archive_child(part, parts)
                state['events'].append(dict(bank=bank, archived=str(archive)))
            state['banks'][bank] = dict(status='capturing', attempt=attempt+1)
            save(manifest, state)
            try:
                capture(discovery, part, [bank])
                run = load(part / 'run.json')
                failures = run.get('errors', [])
                changed = next((e for e in failures if e.get('code') == 'source_changed'), None)
                if changed:
                    raise SourceChanged(bank, changed['source'])
                if failures:
                    raise ValueError('来源采集失败：' + str(failures))
                checked_capture(part)
                state['banks'][bank] = dict(status='captured', attempts=attempt+1)
                save(manifest, state)
                break
            except Exception as exc:
                changed = isinstance(exc, SourceChanged)
                state['banks'][bank] = dict(status='failed', attempt=attempt+1, error=str(exc),
                                            reason='source_changed' if changed else 'network' if transient(exc) else 'source_validation')
                save(manifest, state)
                if not changed:
                    raise
                if attempt == max_refreshes:
                    raise ValueError(bank + ' 官网持续变化，自动刷新已达上限；已成功银行保留。稍后双击“继续上次全量任务.cmd”。') from exc
                event('source_changed', bank=bank, source=exc.source, refresh=attempt+1)
                try:
                    version = refresh_bank(discovery, bank)
                except Exception as refresh_error:
                    state['banks'][bank].update(reason='refresh_failed', error=str(refresh_error))
                    save(manifest, state)
                    raise
                state['events'].append(dict(bank=bank, source_refresh=version))
                save(manifest, state)
    result=merge_captures(paths, out)
    state['status']='captured_pending_verification'
    save(manifest,state)
    return result
