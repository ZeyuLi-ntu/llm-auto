"""Read-only check of the workbook files named in a validation plan."""
import argparse
import json
from pathlib import Path
from zipfile import BadZipFile, ZipFile
from xml.etree import ElementTree as ET


def inspect(path):
    path=Path(path)
    if not path.is_file():
        return {'file':str(path),'error':'文件不存在'}
    try:
        with ZipFile(path) as archive:
            bad=archive.testzip()
            if bad:
                return {'file':str(path),'member':bad,'error':'ZIP 校验失败'}
            for member in archive.namelist():
                if member.endswith(('.xml','.rels')):
                    try:ET.fromstring(archive.read(member))
                    except ET.ParseError as exc:
                        return {'file':str(path),'member':member,'error':str(exc)}
    except BadZipFile:
        return {'file':str(path),'error':'不是完整的 xlsx 文件'}
    return {'file':str(path),'error':None}


def main():
    parser=argparse.ArgumentParser()
    parser.add_argument('--plan',required=True)
    args=parser.parse_args()
    plan=json.loads(Path(args.plan).read_text(encoding='utf-8-sig'))
    for kind in ('report','rainbow'):
        for role in ('template','output'):
            result=inspect(plan[f'{kind}_{role}'])
            print(f'{kind} {role}: {json.dumps(result,ensure_ascii=False)}')


if __name__=='__main__':main()
