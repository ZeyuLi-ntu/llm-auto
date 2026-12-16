"""Publish four workbooks together after both reusable formatters pass."""
from pathlib import Path
from decimal import Decimal
import shutil
import subprocess
import tempfile

from .common import load, save
from .table_validation import sha
from .report_xml import Book
from .report_format import format_report, infer_date
from .rainbow_format import format_rainbow, SGD_PROMO_POLICY
from .office_dialog_guard import OfficeActivationGuard

ROOT = Path(__file__).resolve().parents[1]
CONFIG = ROOT / 'config/format-templates.local.json'


def validate_native_books(files, staging):
    """Check in a separate hidden Excel instance, without saving or updating links."""
    manifest=Path(staging)/'native-open-input.json'
    result_path=Path(staging)/'native-open-check.json'
    save(manifest,{'files':{k:str(v) for k,v in files.items()}})
    # This function is also called directly by run_all, without execute().
    # Own the guard here so it covers Excel startup, checks and shutdown on
    # every production entry path, rather than relying on an outer command.
    with OfficeActivationGuard(Path(staging)/'office-activation-guard.log'):
        subprocess.run(['powershell','-STA','-NoProfile','-ExecutionPolicy','Bypass','-File',
                        str(ROOT/'scripts/check_delivery_excel.ps1'),'-Manifest',str(manifest),
                        '-Out',str(result_path)],check=True,timeout=600)
    result=load(result_path)
    if not result.get('passed'):
        raise ValueError('交付文件未通过 Excel 原生打开检查')
    manifest.unlink()
    return result


def prepare_templates(work, config_path=CONFIG):
    """Freeze this run's layout references so resume cannot change its rules."""
    target = Path(work) / 'format-templates'
    receipt = target / 'templates.json'
    if receipt.exists():
        result = load(receipt)
        for kind in ('report', 'rainbow'):
            if sha(result[kind]) != result['hashes'][kind]:
                raise ValueError('格式样板快照已被修改：' + result[kind])
        return result
    config = load(config_path)
    target.mkdir(exist_ok=True)
    result = {'hashes': {}, 'originals': {}}
    for kind in ('report', 'rainbow'):
        from .runtime import project_path
        source = project_path(config[kind])
        if not source.is_file():
            raise FileNotFoundError('格式样板不存在，请检查 config/format-templates.local.json：' + str(source))
        output = target / (kind + '.xlsx')
        before = sha(source)
        shutil.copy2(source, output)
        if sha(output) != before or sha(source) != before:
            raise ValueError('格式样板在复制期间发生改变：' + str(source))
        result[kind] = str(output.resolve())
        result['hashes'][kind] = before
        result['originals'][kind] = str(source)
    save(receipt, result)
    return result


def _relocate(value, old, new):
    if isinstance(value, Decimal):
        return str(value)
    if isinstance(value, str):
        return value.replace(str(old), str(new))
    if isinstance(value, list):
        return [_relocate(v, old, new) for v in value]
    if isinstance(value, dict):
        return {k: _relocate(v, old, new) for k, v in value.items()}
    return value


def verify_delivery(output):
    """A completed workflow is valid only while its four delivered files agree."""
    result=load(Path(output)/'delivery.json')
    required={'raw_report','raw_rainbow','formatted_report','formatted_rainbow'}
    if result.get('status')!='complete' or set(result.get('files',{}))!=required:
        raise ValueError('四份交付记录不完整：'+str(output))
    for kind,path in result['files'].items():
        if not Path(path).is_file() or sha(path)!=result['hashes'][kind]:
            raise ValueError('已交付文件缺失或被修改：'+path)
    return result


def publish_four(report, rainbow, templates, output, *, project_root=ROOT,
                 started_at=None, previous_path=None):
    """An unsuccessful formatter never exposes a partially complete delivery.

    Existing completed delivery is reusable only if its input/output hashes
    match. Raw files retain source sheets and remain available for future runs.
    """
    if previous_path is not None:
        raise ValueError('previous_path 已取消：只比较输入工作簿现有最新两列。')
    report, rainbow, output = map(lambda p: Path(p).resolve(), (report, rainbow, output))
    as_of = infer_date(Book(report))
    receipt = output / 'delivery.json'
    inputs = {'report': str(report), 'rainbow': str(rainbow),
              'report_sha256': sha(report), 'rainbow_sha256': sha(rainbow),
              'comparison_mode':'latest_two_columns',
              'rainbow_sgd_policy':SGD_PROMO_POLICY,
              'template_hashes': {k: sha(templates[k]) for k in ('report', 'rainbow')}}
    if output.exists():
        if not receipt.exists():
            raise FileExistsError('输出目录已存在但没有完整交付记录：' + str(output))
        result = verify_delivery(output)
        if result['inputs'] != inputs:
            raise ValueError('已交付文件的输入已改变或比较口径已更新，请启动新任务或重建交付。')
        return result
    prefix = as_of.strftime('%Y%m%d')
    names = {'raw_report': prefix + '_全量_调研.xlsx',
             'raw_rainbow': prefix + '_全量_彩虹表.xlsx',
             'formatted_report': prefix + '_格式对齐_调研.xlsx',
             'formatted_rainbow': prefix + '_格式对齐_彩虹表.xlsx'}
    output.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix='.four-workbooks-', dir=output.parent) as tmp:
        staging = Path(tmp) / 'delivery'
        staging.mkdir()
        paths = {k: staging / name for k, name in names.items()}
        shutil.copy2(report, paths['raw_report'])
        shutil.copy2(rainbow, paths['raw_rainbow'])
        report_audit = format_report(report, templates['report'], paths['formatted_report'])
        rainbow_audit = format_rainbow(rainbow, templates['rainbow'], paths['formatted_rainbow'])
        native=validate_native_books(paths,staging)
        save(staging/'native-open-check.json',_relocate(native,staging,output))
        save(staging / 'report-format.audit.json', _relocate(report_audit, staging, output))
        save(paths['formatted_rainbow'].with_suffix('.audit.json'), _relocate(rainbow_audit, staging, output))
        if sha(report) != inputs['report_sha256'] or sha(rainbow) != inputs['rainbow_sha256']:
            raise ValueError('采集工作簿在格式整理期间发生变化。')
        result = {'version': 2, 'status': 'complete', 'as_of': as_of.isoformat(),
                  'previous':None,'comparison_mode':'latest_two_columns',
                  'rainbow_sgd_policy':SGD_PROMO_POLICY,
                  'comparison_columns':report_audit.get('comparison_columns',{}),'inputs': inputs,
                  'files': {k: str(output / name) for k, name in names.items()},
                  'hashes': {k: sha(p) for k, p in paths.items()},
                  'audit_files': [str(output / 'report-format.audit.json'),
                                  str((output / names['formatted_rainbow']).with_suffix('.audit.json')),
                                  str(output/'native-open-check.json')]}
        save(staging / 'delivery.json', result)
        staging.rename(output)
    return result
