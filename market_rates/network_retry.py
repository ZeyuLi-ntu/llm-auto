"""Bounded retries for transport failures, never for source/identity mismatches."""
import asyncio
import json
import os
import re
import time
from datetime import datetime, timezone
from pathlib import Path
from .browser_wait import PAGE_LOAD_TIMEOUT_MS

DELAYS = (2, 5)
TRANSIENT_STATUS = {408, 425, 429, 500, 502, 503, 504}


class NetworkRetryExhausted(ConnectionError):
    pass


def transient(error):
    if isinstance(error, (NetworkRetryExhausted, ConnectionError, TimeoutError)):
        return True
    return bool(re.search(
        r'ECONNRESET|ECONNREFUSED|ETIMEDOUT|EAI_AGAIN|socket hang up|'
        r'ERR_(?:CONNECTION_(?:RESET|CLOSED|REFUSED|ABORTED|TIMED_OUT)|'
        r'NETWORK_CHANGED|INTERNET_DISCONNECTED|NAME_NOT_RESOLVED|TIMED_OUT|EMPTY_RESPONSE)|'
        r'(?:Page\.goto|APIRequestContext\.get):.*Timeout|'
        r'(?:PDF HTTP|页面HTTP|HTTP) (?:408|425|429|500|502|503|504)\b',
        str(error), re.I | re.S))


def event(kind, **fields):
    item = dict(at=datetime.now(timezone.utc).isoformat(), kind=kind, **fields)
    text = json.dumps(item, ensure_ascii=False)
    messages={
        'network_retry':f'网络暂时失败，等待 {fields.get("wait_seconds")} 秒后重试（第 {fields.get("attempt",0)+1}/{fields.get("max_attempts")} 次）：{fields.get("url","")}',
        'network_recovered':f'网络已恢复，继续采集：{fields.get("url","")}',
        'network_exhausted':f'网络重试已达上限，进度将保留；恢复网络后继续上次任务：{fields.get("url","")}',
        'source_changed':f'{fields.get("bank","")} 官网已更新，正在重新发现并采集（第 {fields.get("refresh")} 次刷新）。',
        'source_refreshed':f'{fields.get("bank","")} 来源版本已刷新，重新采集后仍须通过核验。',
        'capture_resume':f'保留 {fields.get("successful_pages_reused")} 份成功资料，只补采失败的来源。',
        'bank_capture_reused':f'{fields.get("bank","")} 已完成采集，复用保存的证据。',
    }
    print('[自动恢复] ' + messages.get(kind,text), flush=True)
    if os.environ.get('RATE_RECOVERY_LOG'):
        path = Path(os.environ['RATE_RECOVERY_LOG'])
        path.parent.mkdir(parents=True, exist_ok=True)
        with path.open('a', encoding='utf-8') as stream:
            stream.write(text + '\n')


def retry_call(call, url):
    for attempt in range(len(DELAYS) + 1):
        try:
            response = call()
            if response is not None and response.status in TRANSIENT_STATUS:
                raise ConnectionError('HTTP ' + str(response.status))
            if attempt:
                event('network_recovered', url=url, attempts=attempt + 1)
            return response
        except Exception as exc:
            if not transient(exc):
                raise
            exhausted = attempt == len(DELAYS)
            event('network_exhausted' if exhausted else 'network_retry', url=url,
                  attempt=attempt + 1, max_attempts=len(DELAYS) + 1, error=str(exc),
                  wait_seconds=0 if exhausted else DELAYS[attempt])
            if exhausted:
                raise NetworkRetryExhausted(
                    f'网络请求重试 {attempt + 1} 次仍失败：{url}；恢复网络后双击“继续上次全量任务.cmd”。{exc}') from exc
            time.sleep(DELAYS[attempt])


async def retry_async(call, url):
    for attempt in range(len(DELAYS) + 1):
        try:
            response = await call()
            if response is not None and response.status in TRANSIENT_STATUS:
                raise ConnectionError('HTTP ' + str(response.status))
            if attempt:
                event('network_recovered', url=url, attempts=attempt + 1)
            return response
        except Exception as exc:
            if not transient(exc):
                raise
            exhausted = attempt == len(DELAYS)
            event('network_exhausted' if exhausted else 'network_retry', url=url,
                  attempt=attempt + 1, max_attempts=len(DELAYS) + 1, error=str(exc),
                  wait_seconds=0 if exhausted else DELAYS[attempt])
            if exhausted:
                raise NetworkRetryExhausted(
                    f'网络请求重试 {attempt + 1} 次仍失败：{url}；恢复网络后双击“继续上次全量任务.cmd”。{exc}') from exc
            await asyncio.sleep(DELAYS[attempt])


def goto(page, url, **kwargs):
    # Keep the framework's shared long navigation wait on every retry.
    if kwargs.pop('timeout', PAGE_LOAD_TIMEOUT_MS) != PAGE_LOAD_TIMEOUT_MS:
        raise ValueError('网页导航必须使用统一的 PAGE_LOAD_TIMEOUT_MS')
    return retry_call(lambda: page.goto(url, timeout=PAGE_LOAD_TIMEOUT_MS, **kwargs), url)


def get(request, url, **kwargs):
    return retry_call(lambda: request.get(url, **kwargs), url)


async def async_goto(page, url, **kwargs):
    if kwargs.pop('timeout', PAGE_LOAD_TIMEOUT_MS) != PAGE_LOAD_TIMEOUT_MS:
        raise ValueError('网页导航必须使用统一的 PAGE_LOAD_TIMEOUT_MS')
    return await retry_async(lambda: page.goto(url, timeout=PAGE_LOAD_TIMEOUT_MS, **kwargs), url)


async def async_get(request, url, **kwargs):
    return await retry_async(lambda: request.get(url, **kwargs), url)
