"""Check independent dependencies without touching the original project."""
import argparse
import importlib.metadata
import json
import os
from pathlib import Path
from shutil import disk_usage
import subprocess
import sys
from zipfile import ZipFile
from market_rates.common import load,save
from market_rates.runtime import ROOT,ensure_configuration,bank_links

def check(*,browser=True,excel=True,model=True,model_probe=False,inputs=None,links=None):
    ensure_configuration();checks=[]
    def test(name,fn):
        try:result=fn();checks.append(dict(name=name,passed=True,details=result))
        except Exception as exc:checks.append(dict(name=name,passed=False,error=str(exc)))
    def python():
        if sys.version_info<(3,11):raise ValueError('需要Python 3.11或更新版本')
        return dict(executable=sys.executable,version=sys.version)
    test('Python',python)
    for package in ('openpyxl','playwright','PyMuPDF'):test(package,lambda p=package:importlib.metadata.version(p))
    def assets():
        from market_rates.input_workbooks import configuration,resolve_inputs,validate
        from market_rates.runtime import project_path
        from market_rates.report_xml import Book
        selected=inputs if inputs is not None else resolve_inputs(configuration())
        report,rainbow=selected['report'],selected['rainbow']
        books=validate(report,rainbow)
        warnings=[]
        errors={'#REF!','#VALUE!','#DIV/0!','#NAME?','#NUM!','#N/A','#NULL!'}
        for kind,path in (('report',report),('rainbow',rainbow)):
            label='调研底稿' if kind=='report' else '彩虹底稿'
            error_count=sum(isinstance(v,str) and v in errors for sheet in books[kind].values() for v in sheet.values())
            if error_count:
                warnings.append(f'{label}已有 {error_count} 处 Excel 错误值。旧错误会保留，请核对底稿或改用已确认的历史版本。')
            with ZipFile(path) as workbook:
                if any(n.startswith('xl/externalLinks/externalLink') and n.endswith('.xml') for n in workbook.namelist()):
                    warnings.append(f'{label}包含外部工作簿链接。换电脑后原文件可能不可用，请核对引用。')
        from market_rates.link_registry import entries,official_url
        registry=Path(links) if links else bank_links()
        if not registry.is_file():raise ValueError('银行链接表不存在：'+str(registry))
        sources=entries(registry)
        if not sources:raise ValueError('银行链接表没有可识别的来源：'+str(registry))
        seen=set()
        for source in sources:
            key=source['source_id']
            if key in seen:raise ValueError('银行链接表的来源重复：'+key)
            seen.add(key)
            if source['url']:official_url(source['url'],source['bank'])
        templates=load(ROOT/'config/format-templates.local.json')
        for kind in ('report','rainbow'):Book(project_path(templates[kind]))
        return dict(report=report,rainbow=rainbow,bank_links=str(registry),free_disk_gib=round(disk_usage(ROOT).free/1024**3,1),warnings=warnings)
    test('模板与两份完整底稿',assets)
    if browser:
        def browser_check(channel=None):
            from playwright.sync_api import sync_playwright
            with sync_playwright() as pw:
                try:
                    b=pw.chromium.launch(channel=channel,headless=True)
                except Exception as exc:
                    if channel=='chrome':
                        raise RuntimeError('OCBC 外币挂牌需要桌面版 Google Chrome。安装 Chrome 后重试。') from exc
                    raise RuntimeError('Playwright Chromium 无法启动，请重新运行“首次安装.cmd”。') from exc
                try:return dict(version=b.version)
                finally:b.close()
        test('Chromium',browser_check)
        test('Google Chrome（OCBC）',lambda:browser_check('chrome'))
    if excel:
        def excel_check():
            if os.name!='nt':raise ValueError('完整Excel流程需要Windows桌面版Excel')
            command="$ErrorActionPreference='Stop';$e=New-Object -ComObject Excel.Application;try {$e.Visible=$false;$e.Version} finally {$e.Quit();[Runtime.InteropServices.Marshal]::FinalReleaseComObject($e)|Out-Null}"
            result=subprocess.run(['powershell','-NoProfile','-Command',command],capture_output=True,text=True,timeout=60)
            if result.returncode:raise RuntimeError(result.stderr.strip())
            return dict(version=result.stdout.strip())
        test('桌面Excel',excel_check)
    if model:
        from market_rates.model_adapter import preflight
        config=load(ROOT/'config/project.local.json')
        test('本机文字LLM',lambda:preflight(config))
        if model_probe and checks[-1]['passed']:
            from scripts.probe_local_model import check_structured_reply
            test('本机模型生成结构化回答',lambda:check_structured_reply(config))
    return dict(passed=all(c['passed'] for c in checks),extraction_mode='llm_only',local_only=True,project=str(ROOT),checks=checks)

def main():
    p=argparse.ArgumentParser();p.add_argument('--no-browser',action='store_true');p.add_argument('--no-excel',action='store_true');p.add_argument('--no-model',action='store_true');p.add_argument('--model-probe',action='store_true');p.add_argument('--out');a=p.parse_args()
    result=check(browser=not a.no_browser,excel=not a.no_excel,model=not a.no_model,model_probe=a.model_probe)
    if a.out:save(a.out,result)
    print(json.dumps(result,ensure_ascii=False,indent=2));return 0 if result['passed'] else 1

if __name__=='__main__':sys.exit(main())
