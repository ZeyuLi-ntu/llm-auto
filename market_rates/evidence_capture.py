"""Necessary visual overviews; model tasks are bound to text/HTML/PDF sources."""
from pathlib import Path
import base64
from playwright.sync_api import TimeoutError as PlaywrightTimeoutError
from .browser_wait import CONTENT_TIMEOUT_MS,SCREENSHOT_TIMEOUT_MS

def table_overview(page,locator,path):
    locator.wait_for(state='visible',timeout=CONTENT_TIMEOUT_MS)
    locator.evaluate("e=>{window.__evidenceFloating=[...document.querySelectorAll('*')].filter(x=>x!==e&&!x.contains(e)&&!e.contains(x)&&['fixed','sticky'].includes(getComputedStyle(x).position)).map(x=>[x,x.style.visibility]);window.__evidenceFloating.forEach(([x])=>x.style.visibility='hidden')}")
    try:
        try:locator.screenshot(path=str(path),animations='disabled',timeout=SCREENSHOT_TIMEOUT_MS)
        except PlaywrightTimeoutError as exc:
            if 'waiting for fonts to load' not in str(exc):raise
            # Chromium can still capture the already-visible table when a
            # remote web font never settles. Keep a real clipped screenshot.
            locator.scroll_into_view_if_needed(timeout=CONTENT_TIMEOUT_MS)
            rect=locator.bounding_box(timeout=CONTENT_TIMEOUT_MS)
            if not rect or rect['width']<=0 or rect['height']<=0:raise
            scroll=page.evaluate('()=>({x:scrollX,y:scrollY})')
            session=page.context.new_cdp_session(page)
            shot=session.send('Page.captureScreenshot',dict(format='png',captureBeyondViewport=True,
                clip=dict(x=max(0,rect['x']+scroll['x']),y=max(0,rect['y']+scroll['y']),
                          width=rect['width'],height=rect['height'],scale=1)))
            Path(path).write_bytes(base64.b64decode(shot['data']))
    finally:page.evaluate("()=>{(window.__evidenceFloating||[]).forEach(([x,v])=>x.style.visibility=v);delete window.__evidenceFloating}")

def pdf_overview(page,folder,prefix):
    """One complete preview per original PDF page, shared by all its tasks."""
    import pymupdf
    name=prefix+'-page-'+str(page.number+1)+'.png'
    path=Path(folder)/name
    if not path.exists():page.get_pixmap(matrix=pymupdf.Matrix(1.5,1.5)).save(path)
    return name
