"""Local Anthropic PPTX bridge. Paths are anchored to this employee skill."""
import argparse
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from inspect_deck import inspect
from zipfile import ZipFile
from lxml import etree as ET

TOOLS = Path(__file__).resolve().parents[1]/'vendor'/'anthropic-pptx'/'scripts'


def run(tool, *args):
    subprocess.run([sys.executable,'-B','-X','utf8',str(TOOLS/tool),*map(str,args)],check=True)


def duplicate(source, page, output):
    if output.exists() or output.suffix.lower()!='.pptx' or source.suffix.lower()!='.pptx':
        raise ValueError('请使用新的 PPTX 输出路径')
    links={}
    slides=inspect(source,relationships=links)
    if not 1<=page<=len(slides) or slides[page-1]['hidden']:
        raise ValueError('请选择有效的非隐藏页')
    original=slides[page-1]
    if original['charts']:
        raise ValueError('上游复制会共享图表，已停止。需要独立图表时从数据另建。')
    with ZipFile(source) as z:
        if any(n.lower().startswith('_xmlsignatures/') or n.lower().endswith('vbaproject.bin') for n in z.namelist()):
            raise ValueError('不修改已签名或包含宏的文件')
        for kind,target in links.get(original['part'],{}).values():
            if kind=='notesSlide':
                root=ET.fromstring(z.read(target),ET.XMLParser(resolve_entities=False,no_network=True))
                for shape in root.findall('.//{*}sp'):
                    ph=shape.find('.//{*}ph')
                    if ph is not None and ph.get('type')=='sldNum':
                        continue
                    if any((t.text or '').strip() for t in shape.findall('.//{*}t')):
                        raise ValueError('上游不会复制讲者备注，请使用保留备注的改稿路径')
                if root.findall('.//{*}pic') or root.findall('.//{*}graphicFrame'):
                    raise ValueError('备注含图文对象，停止复制')
    with tempfile.TemporaryDirectory(dir=output.parent) as folder:
        trial=Path(folder)/'copy.pptx'
        run('add_slide.py',source,Path(original['part']).name,'-o',trial)
        copied=inspect(trial)
        if len(copied)!=len(slides)+1:
            raise ValueError('新增页数异常')
        for old,new in zip(slides+[dict(original,notes=[])],copied):
            if any(old[k]!=new[k] for k in ('text','tables','charts','hidden','notes')):
                raise ValueError('原有页面或新增页的内容发生变化')
        run('office/validate.py',trial,'--original',source)
        with trial.open('rb') as src,output.open('xb') as dst:
            shutil.copyfileobj(src,dst)


if __name__=='__main__':
    cli=argparse.ArgumentParser(description=__doc__)
    commands=cli.add_subparsers(dest='mode',required=True)
    for mode in ('read','validate','duplicate'):
        cmd=commands.add_parser(mode)
        cmd.add_argument('source',type=Path)
        if mode=='duplicate':
            cmd.add_argument('page',type=int)
            cmd.add_argument('output',type=Path)
        if mode=='validate':
            cmd.add_argument('--original',type=Path)
    args=cli.parse_args()
    if args.mode=='duplicate':
        duplicate(args.source.resolve(),args.page,args.output.resolve())
    elif args.mode=='read':
        run('slide_text.py',args.source.resolve())
    else:
        inspect(args.source)
        extra=['--original',args.original.resolve()] if args.original else []
        run('office/validate.py',args.source.resolve(),*extra)
