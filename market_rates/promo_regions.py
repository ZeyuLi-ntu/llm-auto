"""Resolve the three fragile SGD promotion layouts by product meaning.

Every result must identify one visible product region. Page-generated IDs and
carousel positions are deliberately not part of the source contract.
"""
import re

from .browser_wait import CONTENT_TIMEOUT_MS, SCROLL_SETTLE_MS


def one(locator, description):
    matches = [item for item in locator.all() if item.is_visible()]
    if len(matches) != 1:
        raise ValueError(f'{description} 产品区域匹配 {len(matches)} 处，需核实页面结构')
    return matches[0]


def bea_product_text(text):
    return (bool(re.search(r'Fixed Deposit promotion', text, re.I))
            and bool(re.search(r'SGD Fixed Deposit', text, re.I))
            and bool(re.search(r'\d+(?:\.\d+)?\s*%\s*p\.?a\.?', text, re.I)))


def bea_banner(page):
    candidates = []
    for slide in page.locator('.swiper-banner-content .swiper-slide').all():
        if bea_product_text(slide.inner_text()):
            candidates.append(slide)
    if len(candidates) != 1:
        raise ValueError(f'BEA SGD 定存活动轮播匹配 {len(candidates)} 处，需核实')
    index = candidates[0].get_attribute('data-swiper-slide-index')
    if index is None or not index.isdecimal():
        raise ValueError('BEA 定存活动缺少轮播身份，需核实')
    bullets = page.locator('.swiper-banner .swiper-pagination-bullet')
    position = int(index)
    if position >= bullets.count():
        raise ValueError('BEA 定存活动轮播按钮缺失，需核实')
    bullets.nth(position).click(timeout=CONTENT_TIMEOUT_MS)
    page.wait_for_timeout(SCROLL_SETTLE_MS)
    active = page.locator('.swiper-banner-content .swiper-slide-active')
    region = one(active.locator('.content-block'), 'BEA 定存活动')
    if 'SGD Fixed Deposit' not in region.inner_text():
        raise ValueError('BEA 激活的轮播不是 SGD 定存活动')
    return region


HSBC_CAPTIONS = {
    'premier_elite': r'^For Premier Elite customers\s*[:：]?',
    'premier_wealth': r'^For Premier customers with wealth holdings or Premier FX Engaged customers',
    'premier_standard': r'^For Premier customers without wealth holdings\s*[:：]?',
    'personal': r'^For Personal Banking customers\s*[:：]?',
}


def hsbc_table(page, audience):
    pattern = HSBC_CAPTIONS[audience]
    matches = []
    for table in page.locator('table').all():
        if not table.is_visible():
            continue
        caption = table.locator('caption')
        if caption.count() != 1 or not re.search(pattern, caption.inner_text().strip(), re.I):
            continue
        heading = table.locator('thead')
        if heading.count() != 1:
            continue
        header = heading.inner_text()
        if re.search(r'Tenure', header, re.I) and re.search(r'Promotional Rate', header, re.I):
            matches.append(table)
    if len(matches) != 1 or not matches[0].is_visible():
        raise ValueError(f'HSBC {audience} 促销报价表匹配 {len(matches)} 处，需核实')
    return matches[0]


def hsbc_terms(page):
    return one(page.locator('.rich-text').filter(
        has=page.locator('p').filter(has_text=re.compile(r'SGD Time Deposits.*fresh funds', re.I))),
        'HSBC 定存活动条件')


def citi_new_funds(page, kind):
    heading = re.compile(r'New Funds Time Deposit Rates', re.I)
    title = one(page.get_by_role('heading', name=heading), 'CITI 新资金定存标题')
    container = one(title.locator('xpath=ancestor::div[contains(concat(" ",normalize-space(@class)," ")," responsivegrid ")][1]'),
                    'CITI 新资金定存区域')
    table = one(container.locator('table').filter(
        has_text='Currency / New Funds Time Deposit Amount'), 'CITI 新资金定存报价表')
    if not re.search(r'\bSGD\b', table.inner_text()):
        raise ValueError('CITI 新资金定存报价表缺少 SGD 行')
    if kind == 'terms':
        return container
    return table


def citi_bundle(page, segment, kind):
    label = {'gold': 'Citigold', 'private': 'Citigold Private Client'}[segment]
    tab = one(page.get_by_role('tab', name=label, exact=True), f'CITI {label} 标签')
    tab.click(timeout=CONTENT_TIMEOUT_MS)
    page.wait_for_timeout(SCROLL_SETTLE_MS)
    tab_id = tab.get_attribute('id')
    if not tab_id:
        raise ValueError(f'CITI {label} 标签缺少对应产品身份')
    panels = [candidate for candidate in page.locator('[role="tabpanel"]').all()
              if candidate.get_attribute('aria-labelledby') == tab_id and candidate.is_visible()]
    if len(panels) != 1:
        raise ValueError(f'CITI {label} 报价与所选客群不一致，匹配 {len(panels)} 处')
    panel = panels[0]
    rate = one(panel.locator('table').filter(
        has_text=re.compile(r'SGD\s*2-month Promotional.*Time Deposit Rate', re.I | re.S)),
        f'CITI {label} 投资组合报价')
    if kind == 'rates':
        return rate
    return one(rate.locator('xpath=ancestor::div[contains(concat(" ",normalize-space(@class)," ")," cmp-text ")][1]'),
               f'CITI {label} 投资组合条件')


def resolve(page, spec):
    kind = spec['kind']
    if kind == 'bea_banner':
        return bea_banner(page)
    if kind == 'hsbc_table':
        return hsbc_table(page, spec['audience'])
    if kind == 'hsbc_terms':
        return hsbc_terms(page)
    if kind == 'citi_new_funds':
        return citi_new_funds(page, spec['section'])
    if kind == 'citi_bundle':
        return citi_bundle(page, spec['segment'], spec['section'])
    raise ValueError('未登记的促销内容定位规则：' + str(kind))
