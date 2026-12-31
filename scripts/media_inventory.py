"""Inventory every package relationship. Remove only detached image parts in a new PPTX."""
import argparse
from collections import defaultdict
from copy import copy
import hashlib
import json
from pathlib import Path
import re
import shutil
import tempfile
from urllib.parse import unquote
from zipfile import ZipFile
from lxml import etree as ET
from inspect_deck import inspect

TYPES='[Content_Types].xml'
IMAGE=re.compile(r'ppt/media/[^/]+\.(?:png|jpe?g|gif|bmp|tiff?|svg|emf|wmf|webp)',re.I)


def fingerprint(path):
    h=hashlib.sha256()
    with path.open('rb') as f:
        for chunk in iter(lambda:f.read(1024*1024),b''):
            h.update(chunk)
    return h.hexdigest()


def inventory(source,output=None):
    source=Path(source)
    if source.suffix.lower()!='.pptx':
        raise ValueError('仅接受 PPTX')
    digest=fingerprint(source)
    links={}
    pages=inspect(source,relationships=links)
    users=defaultdict(set)
    # Include relationships from hidden pages, layouts, notes and disconnected parts.
    for owner,refs in links.items():
        for _,target in refs.values():
            users[target.casefold()].add(owner or '/')
    with ZipFile(source) as src:
        names=src.namelist()
        types=ET.fromstring(src.read(TYPES),ET.XMLParser(resolve_entities=False,no_network=True))
        defaults={n.get('Extension').lower():n.get('ContentType','') for n in types.findall('{*}Default')}
        overrides={unquote(n.get('PartName')).lstrip('/'):n for n in types.findall('{*}Override')}
        records=[]
        for name in sorted(names):
            if not name.startswith(('ppt/media/','ppt/embeddings/')) or name.endswith('/'):continue
            owners=sorted(users[name.casefold()])
            mime=(overrides[name].get('ContentType','') if name in overrides else
                  defaults.get(name.rsplit('.',1)[-1].lower(),''))
            candidate=bool(not owners and IMAGE.fullmatch(name) and mime.startswith('image/')
                           and name not in links and '%' not in name)
            records.append(dict(part=name,owners=owners,bytes=src.getinfo(name).file_size,
                                candidate=candidate))
        remove={r['part'] for r in records if r['candidate']}
        result=dict(sha256=digest,bytesBefore=source.stat().st_size,pages=len(pages),
                    resources=records,candidates=sorted(remove),output=None,reviewed=False)
        if output is None or not remove:return result
        output=Path(output)
        if output.exists() or output.suffix.lower()!='.pptx':
            raise ValueError('请另存为未使用的 PPTX 文件名')
        if any(n.lower().startswith('_xmlsignatures/') or n.lower().endswith('vbaproject.bin') for n in names):
            raise ValueError('不重写签名或宏文件')
        if len(set(n.casefold() for n in names))!=len(names):
            raise ValueError('部件名大小写冲突，无法清理')
        changed=remove.intersection(overrides)
        for name in changed:types.remove(overrides[name])
        with tempfile.TemporaryDirectory(dir=output.parent) as folder:
            trial=Path(folder)/'clean.pptx'
            with ZipFile(trial,'x') as dst:
                dst.comment=src.comment
                for info in src.infolist():
                    if info.filename in remove:continue
                    content=(ET.tostring(types,encoding='UTF-8',xml_declaration=True,standalone=True)
                             if changed and info.filename==TYPES else src.read(info))
                    dst.writestr(copy(info),content)
            if inspect(trial)!=pages:raise ValueError('页面或关联资源发生变化')
            with ZipFile(trial) as z:
                if z.testzip() or set(z.namelist())!=set(names)-remove:
                    raise ValueError('部件清单异常')
                for name in z.namelist():
                    if name==TYPES and changed:continue
                    if z.read(name)!=src.read(name):raise ValueError('非目标部件发生变化 '+name)
            if fingerprint(source)!=digest:raise ValueError('源文件发生变化')
            with trial.open('rb') as f,output.open('xb') as out:shutil.copyfileobj(f,out)
        result.update(output=str(output),bytesAfter=output.stat().st_size,
                      savedBytes=result['bytesBefore']-output.stat().st_size,removed=sorted(remove))
        return result


if __name__=='__main__':
    cli=argparse.ArgumentParser(description=__doc__)
    cli.add_argument('source')
    cli.add_argument('--output')
    args=cli.parse_args()
    print(json.dumps(inventory(args.source,args.output),ensure_ascii=False))
