"""Bounded official-site discovery; archive text and necessary visual overviews."""
from __future__ import annotations
from market_rates.browser_wait import PAGE_LOAD_TIMEOUT_MS, CONTENT_TIMEOUT_MS, SCREENSHOT_TIMEOUT_MS, PAGE_SETTLE_MS, SCROLL_SETTLE_MS

import hashlib
import re
from datetime import datetime, timezone
from pathlib import Path
from urllib.parse import urlparse, urljoin, urldefrag
from .common import save
from .workbook_policy import bank_in_scope
from .network_retry import goto, get, transient


def allowed(url, domains):
    parsed = urlparse(url)
    return parsed.scheme in ("https", "http") and parsed.hostname in domains and not parsed.username and not parsed.password


def pdf_seed_url(config, source):
    """Use one registered HTML entry point on the PDF's own official domain."""
    explicit = source.get('pdf_seed_url')
    if explicit:
        return explicit if allowed(explicit, source['domains']) else None
    candidates = [u for item in [source] + config['sources'] if item['bank'] == source['bank']
                   for u in item['urls'] if not urlparse(u).path.lower().endswith('.pdf')]
    valid = list(dict.fromkeys(u for u in candidates if u and allowed(u, source['domains'])))
    return valid[0] if len(valid) == 1 else None


def capture_sources(config, out):
    try:
        from playwright.sync_api import sync_playwright
    except ImportError as exc:
        raise RuntimeError('安装采集依赖: pip install -e ".[live]"，再运行 python -m playwright install chromium') from exc
    out = Path(out)
    out.mkdir(parents=True, exist_ok=False)
    pages, errors, failures = [], [], []
    sources = [s for s in config["sources"] if s.get("enabled") and bank_in_scope(s['bank'])]
    if not sources:
        raise ValueError("没有启用的官方来源，请先检查config/sources.json")
    with sync_playwright() as pw:
        if config.get('browser_channel')=='chrome':
            browser = pw.chromium.launch(channel='chrome',headless=False,args=['--start-minimized'])
        else:
            browser = pw.chromium.launch(headless=True,args=['--disable-http2'])
        try:
            for source in sources:
                domains = source["domains"]
                queue = [(url, source.get('_initial_depths', {}).get(url, 0)) for url in source["urls"]]
                seen = set()
                count = 0
                scale=source.get('device_scale_factor',1)
                if scale not in [1,2,3]:raise ValueError('Unsupported capture pixel ratio')
                context = browser.new_context(viewport={"width": 1440, "height": 1100}, locale="en-SG",device_scale_factor=scale)
                # Navigation may not silently follow an off-domain replacement page.
                def route_handler(route):
                    if route.request.is_navigation_request() and not allowed(route.request.url, domains):
                        route.abort()
                    else:
                        route.continue_()
                context.route("**/*", route_handler)
                try:
                    while queue and count < source.get("max_pages", 8):
                        url, depth = queue.pop(0)
                        url = urldefrag(url)[0]
                        if url in seen or url in source.get('_skip_urls', []) or not allowed(url, domains):
                            continue
                        seen.add(url); count += 1
                        page_id = hashlib.sha256((source["id"] + url).encode()).hexdigest()[:20]
                        page = context.new_page()
                        # Evidence belongs to this URL, including when HTML follows a PDF.
                        images, region_texts = [], []
                        pdf_session_attempted = False
                        try:
                            # PDF attachment uses browser request, preserving the same session.
                            if urlparse(url).path.lower().endswith(".pdf"):
                                import pymupdf
                                def download_pdf(pdf_url, headers=None):
                                    response = get(context.request, pdf_url, timeout=PAGE_LOAD_TIMEOUT_MS,
                                                   max_redirects=0, headers=headers or {})
                                    for _ in range(3):
                                        if response.status not in (301,302,303,307,308):break
                                        target=urljoin(pdf_url,response.headers.get('location',''))
                                        if not allowed(target,domains) or target==pdf_url:
                                            raise ValueError('PDF redirect left registered domain or looped')
                                        pdf_url=target
                                        response=get(context.request,pdf_url,timeout=PAGE_LOAD_TIMEOUT_MS,
                                                     max_redirects=0,headers=headers or {})
                                    return response,pdf_url
                                response,pdf_url=download_pdf(url)
                                data = response.body() if response.status == 200 else b''
                                if (response.status in (403,567) or
                                    (response.status == 200 and not data.startswith(b"%PDF"))) and (seed := pdf_seed_url(config, source)):
                                    pdf_session_attempted = True
                                    seed_response=goto(page,seed,wait_until='domcontentloaded',timeout=PAGE_LOAD_TIMEOUT_MS)
                                    if not seed_response or seed_response.status!=200 or not allowed(page.url,domains):
                                        raise ValueError('PDF 会话入口不可用')
                                    page.wait_for_timeout(PAGE_SETTLE_MS)
                                    response,pdf_url=download_pdf(url,headers={'Referer':page.url})
                                    data=response.body() if response.status == 200 else b''
                                if response.status != 200:
                                    raise ValueError(f'PDF HTTP {response.status}')
                                if not data.startswith(b"%PDF"):
                                    raise ValueError('附件不是PDF（HTTP '+str(response.status)+', Content-Type '+response.headers.get('content-type','unknown')+'）')
                                (out / f"{page_id}.pdf").write_bytes(data)
                                doc = pymupdf.open(stream=data, filetype="pdf")
                                if len(doc) > config.get("max_pdf_pages", 30):
                                    raise ValueError("PDF页数超限，需要指定范围；未截断采集")
                                images = []
                                texts = []
                                for index, pdfpage in enumerate(doc):
                                    name = f"{page_id}_p{index+1}.png"
                                    pdfpage.get_pixmap(matrix=pymupdf.Matrix(1.5, 1.5)).save(out / name)
                                    images.append(name)
                                    texts.append(f"[PDF page {index+1}]\n" + pdfpage.get_text())
                                body, final, complete = "\n".join(texts), pdf_url, True
                            else:
                                response = goto(page, url, wait_until="domcontentloaded", timeout=PAGE_LOAD_TIMEOUT_MS)
                                if not response or response.status >= 400:
                                    raise ValueError(f"页面HTTP {response.status if response else '无响应'}")
                                if not allowed(page.url, domains):
                                    raise ValueError("跳转出已登记官方域名")
                                # Some sites reveal the body after their initial scripts
                                # settle. This explicit bounded delay is source-scoped.
                                settle = source.get('settle_ms', 0)
                                if type(settle) is not int or not 0 <= settle <= 30000:
                                    raise ValueError('settle_ms must be between 0 and 30000')
                                page.wait_for_timeout(max(PAGE_SETTLE_MS, settle))
                                # A zero-height body may contain visible positioned
                                # children (HLF). Test the selected content itself below.
                                page.locator("body").wait_for(state='attached', timeout=CONTENT_TIMEOUT_MS)
                                for selector in source.get("expand_selectors", []):
                                    for button in page.locator(selector).all():
                                        button.click(timeout=CONTENT_TIMEOUT_MS)
                                # Load lazy content using bounded scroll; do not bypass logins/CAPTCHAs.
                                last_height = 0
                                for _ in range(6):
                                    height = page.evaluate("document.documentElement.scrollHeight")
                                    if height == last_height:
                                        break
                                    page.evaluate("window.scrollTo(0, document.documentElement.scrollHeight)")
                                    page.wait_for_timeout(SCROLL_SETTLE_MS)
                                    last_height = height
                                page.evaluate("window.scrollTo(0,0)")
                                def dismiss_overlays():
                                    for selector in source.get('dismiss_selectors', []):
                                        close = page.locator(selector)
                                        if close.count() and close.first.is_visible():
                                            close.first.click(timeout=CONTENT_TIMEOUT_MS)
                                            page.wait_for_timeout(SCROLL_SETTLE_MS)
                                dismiss_overlays()
                                full_body = page.locator("body").inner_text()
                                final = page.url
                                if re.search(r"verify you are human|access denied|captcha", full_body, re.I):
                                    raise ValueError("访问验证或拦截页，需人工处理")
                                units = source.get('capture_units', [])
                                selectors = source.get("capture_selectors", [])
                                if units and selectors and selectors != [u.get('selector') for u in units]:
                                    raise ValueError('Capture selectors must match their product units')
                                if selectors or units:
                                    from .promo_regions import resolve
                                    regions = [resolve(page, unit['semantic']) if unit.get('semantic')
                                               else page.locator(unit['selector']) for unit in units] if units else [page.locator(selector) for selector in selectors]
                                    # Some official pages return their shell at DOM ready and
                                    # populate the product table shortly afterwards.
                                    for region in regions:
                                        if region.count() <= 1:
                                            try:region.first.wait_for(state='visible',timeout=CONTENT_TIMEOUT_MS)
                                            except Exception:pass
                                    if any(region.count() != 1 or not region.is_visible() for region in regions):
                                        raise ValueError("已配置的产品区域未唯一匹配或不可见，不能任意抓取其他区域")
                                    for index, region in enumerate(regions):
                                        name = f"{page_id}_region{index+1}.png"
                                        unit = units[index] if units else {}
                                        if unit.get('section_between'):
                                            from .page_sections import capture_between
                                            region_texts.append(capture_between(page, unit['section_between'], out/name))
                                        elif unit.get('end_before'):
                                            # Capture one table prefix, retaining merged headers and its currency boundary.
                                            boundary = region.locator(unit['end_before'])
                                            if boundary.count() != 1:
                                                raise ValueError('Table scope boundary missing or ambiguous')
                                            page.evaluate('window.scrollTo(0,0)')
                                            page.wait_for_timeout(SCROLL_SETTLE_MS)
                                            rect, end = region.bounding_box(), boundary.bounding_box()
                                            if not rect or not end or end['y'] <= rect['y']:
                                                raise ValueError('Invalid visible table scope')
                                            page.screenshot(path=str(out/name), full_page=True,
                                                clip=dict(x=rect['x'], y=rect['y'], width=rect['width'], height=end['y']-rect['y']),
                                                animations='disabled', timeout=SCREENSHOT_TIMEOUT_MS)
                                            region_texts.append(region.evaluate('''(table,label)=>{
                                              let grid=[],y=0;for(const row of table.querySelectorAll('tr')){
                                                if([...row.cells].some(c=>c.innerText.trim()===label))break;
                                                grid[y]??=[];let x=0;
                                                for(const cell of row.cells){while(grid[y][x]!==undefined)x++;
                                                  for(let dy=0;dy<cell.rowSpan;dy++){grid[y+dy]??=[];for(let dx=0;dx<cell.colSpan;dx++)grid[y+dy][x+dx]=cell.innerText.trim()}
                                                  x+=cell.colSpan;
                                                }y++;
                                              }return grid.slice(0,y).map(r=>r.join(' | ')).join('\\n')
                                            }''', unit.get('end_before_text') or boundary.locator('td,th').first.inner_text().strip()))
                                        else:
                                            if source.get('dismiss_selectors'):
                                                region.scroll_into_view_if_needed(timeout=CONTENT_TIMEOUT_MS)
                                                page.wait_for_timeout(PAGE_SETTLE_MS)
                                                dismiss_overlays()
                                            from .evidence_capture import table_overview
                                            table_overview(page, region, out/name)
                                            if unit.get('table_grid'):
                                                region_texts.append(region.evaluate('''table=>{let grid=[],y=0;for(const row of table.querySelectorAll('tr')){grid[y]??=[];let x=0;for(const cell of row.cells){while(grid[y][x]!==undefined)x++;for(let dy=0;dy<cell.rowSpan;dy++){grid[y+dy]??=[];for(let dx=0;dx<cell.colSpan;dx++)grid[y+dy][x+dx]=cell.innerText.trim()}x+=cell.colSpan}y++}return grid.slice(0,y).map(r=>r.join(' | ')).join('\\n')}'''))
                                            else:
                                                region_texts.append(region.inner_text())
                                        images.append(name)
                                    body = "\n\n".join(region_texts)
                                    complete = bool(body.strip())
                                else:
                                    body = full_body
                                    name = f"{page_id}_overview.png"
                                    page.screenshot(path=str(out/name),full_page=True,animations="disabled",timeout=SCREENSHOT_TIMEOUT_MS)
                                    images.append(name)
                                    complete = compact(body) == compact(page.locator("body").inner_text())
                                # Archive after widgets became visible, so the HTML
                                # snapshot contains the same captured product region.
                                final_body=page.locator('body').inner_text()
                                if re.search(r'verify you are human|access denied|captcha',final_body,re.I):
                                    raise ValueError('访问验证或拦截页，需人工处理')
                                (out / f"{page_id}.html").write_text(page.content(), encoding="utf8")
                                (out / f"{page_id}.full.txt").write_text(final_body, encoding="utf8")
                                links = page.locator("a[href]").evaluate_all("els => els.map(e => ({url:e.href,text:e.innerText}))")
                                if depth < source.get("max_depth", 1):
                                    for link in links:
                                        if re.search(source.get("link_pattern", r"deposit|fixed|time.deposit|promotion|rates|\.pdf"),
                                                     link["text"] + " " + link["url"], re.I):
                                            candidate = urljoin(final, link["url"])
                                            if allowed(candidate, domains) and urldefrag(candidate)[0] not in seen:
                                                queue.append((candidate, depth + 1))
                            (out / f"{page_id}.txt").write_text(body, encoding="utf8")
                            record = {"id": page_id, "bank": source["bank"], "source_id": source['id'], "url": final, "requested_url": url,
                                          "captured_at": datetime.now(timezone.utc).isoformat(), "text": body,
                                          "images": images, "ok": True, "complete": complete,
                                          "capture_scope": "pdf" if urlparse(url).path.lower().endswith(".pdf") else ("configured_regions" if source.get("capture_selectors") else "full_page"),
                                          "capture_selectors": source.get("capture_selectors", []) if not urlparse(url).path.lower().endswith(".pdf") else [],
                                          "sha256": hashlib.sha256(body.encode()).hexdigest(),
                                          "image_hashes": {i: hashlib.sha256((out / i).read_bytes()).hexdigest() for i in images}}
                            if source.get('capture_units') and record['capture_scope'] != 'pdf':
                                record['capture_scope'] = 'configured_units'
                                record['units'] = [{**u, 'image': images[n], 'text': region_texts[n]}
                                                   for n, u in enumerate(source['capture_units'])]
                            record['product_ids'] = source.get('product_ids', [])
                            record['terms_role'] = source.get('terms_role', 'primary')
                            pages.append(record)
                        except Exception as exc:
                            if not urlparse(url).path.lower().endswith('.pdf'):
                                try:(out / f'{page_id}.failure.html').write_text(page.content(), encoding='utf8')
                                except Exception:pass # Preserve the original navigation error.
                            message=f'{source["bank"]} {url}: {type(exc).__name__}: {str(exc)[:600]}'
                            errors.append(message)
                            failures.append(dict(source_id=source['id'],bank=source['bank'],url=url,depth=depth,
                                                 error=message,retryable=transient(exc),
                                                 pdf_session_attempted=pdf_session_attempted,
                                                 visible_chrome_attempted=config.get('browser_channel')=='chrome'))
                        finally:
                            page.close()
                            save(out / 'capture.json', dict(pages=pages, errors=errors, failures=failures, complete=False))
                    remaining = {urldefrag(u)[0] for u, _ in queue} - seen - set(source.get('_skip_urls',[]))
                    if remaining:
                        errors.append(f'{source["bank"]}来源发现达到上限，仍有{len(remaining)}个候选链接待核查')
                finally:
                    context.close()
        finally:
            browser.close()
    save(out / "capture.json", {"pages": pages, "errors": errors, "failures": failures, "complete": True})
    if config.get('browser_channel')!='chrome' and any(
            'HTTP 403' in f['error'] or 'HTTP 567' in f['error'] or
            ('附件不是PDF' in f['error'] and 'text/html' in f['error'])
            for f in failures) and all(
            f['retryable'] or 'HTTP 403' in f['error'] or 'HTTP 567' in f['error'] or
            ('附件不是PDF' in f['error'] and 'text/html' in f['error'])
            for f in failures):
        from .capture_recovery import resume_sources
        try:
            receipt = resume_sources(config, out)
        except Exception as exc:
            # Keep the original receipt usable if Chrome is missing or cannot start.
            print('可见 Chrome 补采未完成，原始证据已保留：'+str(exc), flush=True)
        else:
            return receipt['pages'], receipt['errors']
    return pages, errors


def compact(s):
    return " ".join(s.split())
