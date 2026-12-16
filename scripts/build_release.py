"""Build a source-complete Windows release without machine state or diagnostics."""
import argparse
import hashlib
import json
from pathlib import Path, PurePosixPath
import subprocess
import tomllib
from zipfile import ZipFile, ZIP_DEFLATED

ROOT=Path(__file__).resolve().parents[1]
RELEASE_TAG='v0.3'
PRIVATE_DIRS={'.git','.venv','.tmp','dist','data','runs','outputs','history','models','migration','__pycache__','local-incidents','private-auth'}
REQUIRED={'首次安装.cmd','一键运行.cmd','选择处理文件.cmd','继续上次全量任务.cmd',
          'pyproject.toml','requirements.lock','README.md','docs/v0.3更新说明.md','config/input-workbooks.example.json',
          'inputs/bank-links.xlsx','inputs/baseline-report.xlsx','inputs/baseline-rainbow.xlsx',
          'templates/report-format.xlsx','templates/rainbow-format.xlsx',
          'market_rates/office_dialog_guard.py','scripts/excel_com_call_filter.ps1',
          'scripts/excel_workbook_state.ps1','scripts/install.ps1'}

def public_path(name):
    path=PurePosixPath(name.replace('\\','/'))
    if set(path.parts)&PRIVATE_DIRS:return False
    if path.name in {'AGENTS.md','LOCAL_HANDOFF.md'}:return False
    if path.name.startswith('.env') or path.name.endswith(('.local.json','.log','.pyc')):return False
    return True

def source_files():
    tracked=subprocess.check_output(['git','ls-files','-z'],cwd=ROOT).decode('utf8').split('\0')
    new=subprocess.check_output(['git','ls-files','--others','--exclude-standard','-z'],cwd=ROOT).decode('utf8').split('\0')
    # Newly added code can be packaged before committing; never pick up new
    # private Excel assets, data/config files or an arbitrary local directory.
    added=[n for n in new if (n.startswith(('market_rates/','scripts/','tests/')) and Path(n).suffix in {'.py','.ps1','.html'}) or (n.startswith('docs/') and n.endswith('.md')) or ('/' not in n and n.endswith('.cmd'))]
    names=sorted({n for n in tracked+added if n and public_path(n) and (ROOT/n).is_file()})
    missing=REQUIRED-set(names)
    if missing:raise ValueError('Release missing required files: '+', '.join(sorted(missing)))
    return names

def build(output):
    output=Path(output).resolve();output.mkdir(parents=True,exist_ok=True)
    version=tomllib.loads((ROOT/'pyproject.toml').read_text(encoding='utf8'))['project']['version']
    if version!='0.3.0':raise ValueError('v0.3 release must use package version 0.3.0')
    names=source_files();prefix='llm-auto-v0.3/'
    package=output/'llm-auto-v0.3-windows.zip';manifest=[]
    with ZipFile(package,'w',compression=ZIP_DEFLATED) as archive:
        for name in names:
            data=(ROOT/name).read_bytes()
            archive.writestr(prefix+name,data)
            manifest.append(dict(path=name,bytes=len(data),sha256=hashlib.sha256(data).hexdigest()))
    with ZipFile(package) as archive:
        if archive.testzip():raise ValueError('Release ZIP integrity failed')
        assert all(public_path(n[len(prefix):]) for n in archive.namelist())
    (output/'source-manifest.json').write_text(json.dumps(dict(tag=RELEASE_TAG,version=version,files=manifest),ensure_ascii=False,indent=2),encoding='utf8')
    assets=[package,output/'source-manifest.json']
    (output/'SHA256SUMS.txt').write_text(''.join(hashlib.sha256(p.read_bytes()).hexdigest()+'  '+p.name+'\n' for p in assets),encoding='ascii')
    print(json.dumps(dict(package=str(package),files=len(names),bytes=package.stat().st_size),ensure_ascii=False))
    return package

if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--out',default=str(ROOT/'dist/v0.3-release'))
    build(parser.parse_args().out)
