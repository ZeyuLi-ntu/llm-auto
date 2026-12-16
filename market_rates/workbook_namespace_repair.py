"""Repair a narrowly identified Excel 2016 OOXML namespace omission.

The caller supplies an unchanged valid source and a generated workbook copy.
The original copy is archived; every other ZIP member stays byte identical.
"""
from __future__ import annotations

import argparse
from datetime import datetime
import io
import os
from pathlib import Path
import shutil
import tempfile
import xml.etree.ElementTree as ET
from zipfile import ZipFile

from market_rates.common import load
from market_rates.table_validation import sha

WORKBOOK_XML = 'xl/workbook.xml'
CALC_FEATURE_PREFIX = b'xcalcf:'
DECLARATION = b'xmlns:xcalcf='


def _source_namespace(template: Path) -> str:
    with ZipFile(template) as archive:
        source = archive.read(WORKBOOK_XML)
    namespaces = dict(pair for _, pair in ET.iterparse(io.BytesIO(source), events=('start-ns',)))
    uri = namespaces.get('xcalcf')
    if uri != 'http://schemas.microsoft.com/office/spreadsheetml/2018/calcfeatures':
        raise ValueError('调研模板没有预期的 xcalcf 命名空间，不能自动修复')
    return uri


def _patch_xml(data: bytes, uri: str) -> bytes | None:
    try:
        ET.fromstring(data)
        return None
    except ET.ParseError as exc:
        if 'unbound prefix' not in str(exc):
            raise ValueError(f'工作簿 XML 存在其他错误：{exc}') from exc
    if CALC_FEATURE_PREFIX not in data or DECLARATION in data:
        raise ValueError('XML 错误并非已知的 xcalcf 声明遗漏，不能自动修复')
    root = data.find(b'<workbook ')
    if root < 0:
        raise ValueError('工作簿 XML 根节点异常，不能自动修复')
    end = data.find(b'>', root)
    if end < 0:
        raise ValueError('工作簿 XML 根节点未结束，不能自动修复')
    fixed = data[:end] + b' xmlns:xcalcf="' + uri.encode('ascii') + b'"' + data[end:]
    ET.fromstring(fixed)
    # This repair must not mask a second, independent malformed XML member.
    return fixed


def repair_generated_workbook(template: str | Path, output: str | Path) -> dict:
    template = Path(template).resolve()
    output = Path(output).resolve()
    if output == template or not output.is_file():
        raise ValueError('待修复的生成副本不存在或与原件相同')
    uri = _source_namespace(template)
    with ZipFile(output) as archive:
        if archive.testzip():
            raise ValueError('调研输出 ZIP 校验失败，不能只修复命名空间')
        members = [(info, archive.read(info.filename)) for info in archive.infolist()]
    source_xml = next(data for info, data in members if info.filename == WORKBOOK_XML)
    fixed_xml = _patch_xml(source_xml, uri)
    if fixed_xml is None:
        return {'status': 'already_valid', 'output': str(output)}
    for info, data in members:
        if info.filename.endswith(('.xml', '.rels')) and info.filename != WORKBOOK_XML:
            ET.fromstring(data)
    handle, temporary = tempfile.mkstemp(prefix='.report-namespace-', suffix='.xlsx', dir=output.parent)
    os.close(handle)
    temporary = Path(temporary)
    try:
        with ZipFile(temporary, 'w') as target:
            for info, data in members:
                target.writestr(info, fixed_xml if info.filename == WORKBOOK_XML else data)
        with ZipFile(temporary) as check:
            if check.testzip():
                raise ValueError('修复副本 ZIP 校验失败')
            for member in check.namelist():
                if member.endswith(('.xml', '.rels')):
                    ET.fromstring(check.read(member))
        archive_dir = output.parent/'attempts'
        archive_dir.mkdir(exist_ok=True)
        stamp = datetime.now().strftime('%Y%m%d-%H%M%S-%f')
        archive_path = archive_dir/f'{stamp}-before-namespace-repair-{output.name}'
        shutil.copy2(output, archive_path)
        if sha(archive_path) != sha(output):
            raise ValueError('修复前备份校验失败')
        os.replace(temporary, output)
        return {'status': 'repaired', 'output': str(output), 'original': str(archive_path)}
    finally:
        temporary.unlink(missing_ok=True)


def repair_generated_report(plan_path: str | Path) -> dict:
    plan_path = Path(plan_path).resolve()
    plan = load(plan_path)
    output = Path(plan['report_output']).resolve()
    template = Path(plan['report_template']).resolve()
    if output.parent != plan_path.parent:
        raise ValueError('调研输出不在本次验证目录，拒绝修改')
    if sha(template) != plan['report_sha256']:
        raise ValueError('调研模板哈希已变化，拒绝修改')
    return repair_generated_workbook(template, output)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--plan', required=True)
    args = parser.parse_args()
    print(repair_generated_report(args.plan))


if __name__ == '__main__':
    main()
