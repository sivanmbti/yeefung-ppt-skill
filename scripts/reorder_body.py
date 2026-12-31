"""Reorder complete light-header body decks, keeping slide IDs and all resources."""
import argparse
import posixpath
from copy import copy
import hashlib
import json
from pathlib import Path
import shutil
import tempfile
from zipfile import ZipFile
from edit_deck import A,P,check,read
from inspect_deck import inspect
from native_charts import xml


def layout_number(z,part):
    folder,name=posixpath.split(part)
    links=read(z.read(posixpath.join(folder,'_rels',name+'.rels')))
    [link]=[r for r in links if r.get('Type').endswith('/slideLayout')]
    layout=read(z.read(posixpath.normpath(posixpath.join(folder,link.get('Target'))).lstrip('/')))
    if not layout.find(P+'cSld').get('name','').startswith('怡丰 · '):return False
    fields=layout.findall('./{*}cSld/{*}spTree/{*}sp/{*}txBody/{*}p/{*}fld[@type="slidenum"]')
    if not fields:return False
    pos=fields[0].getparent().getparent().getparent().find('./{*}spPr/{*}xfrm/{*}off')
    check(len(fields)==1 and pos is not None and
          tuple(int(pos.get(k)) for k in ('x','y'))==(1204*9525,681*9525),'请检查版式自动页码')
    return True


def footer(root,expected,automatic):
    found=[]
    for obj in root.findall('./{*}cSld/{*}spTree/{*}sp'):
        off=obj.find('./{*}spPr/{*}xfrm/{*}off')
        if off is None:continue
        pos=tuple(round(int(off.get(k))/9525) for k in ('x','y'))
        if pos==(1204,681):
            nodes=obj.findall('./{*}txBody/{*}p/{*}r/{*}t')
            fields=obj.findall('./{*}txBody/{*}p/{*}fld[@type="slidenum"]/{*}t')
            nodes+=fields
            check(len(nodes)==1 and nodes[0].text==str(expected).zfill(1 if fields else 2),'页码不符合轻量页眉正文稿')
            found.append(nodes[0])
    if automatic:
        check(not found and root.get('showMasterSp','1') not in ('0','false'),'版式页码隐藏或重复')
        return None
    check(len(found)==1,'未找到唯一正文页码')
    return found[0]


def reorder(source,order,output):
    source,output=Path(source),Path(output)
    check(source.suffix.lower()==output.suffix.lower()=='.pptx' and not output.exists(),'请使用新的 PPTX 输出路径')
    digest=hashlib.sha256(source.read_bytes()).digest()
    pages=inspect(source)
    check(all(type(i) is int for i in order) and sorted(order)==list(range(1,len(pages)+1)),'需完整且不重复的页序')
    check(len(set(p['part'] for p in pages))==len(pages),'存在复用页面')
    main='ppt/presentation.xml'
    with ZipFile(source) as z,tempfile.TemporaryDirectory(dir=output.parent) as folder:
        check(not any(n.lower().startswith('_xmlsignatures/') or n.lower().endswith('vbaproject.bin') for n in z.namelist()),'不修改签名或宏文件')
        pres=read(z.read(main))
        check(not pres.xpath('//*[local-name()="sectionLst" or local-name()="custShowLst"]'),'章节或自定义放映需在宿主核对')
        ids=pres.find(P+'sldIdLst')
        original=ids.findall(P+'sldId')
        updates={}
        for new,old in enumerate(order,1):
            part=pages[old-1]['part']
            slide=read(z.read(part))
            check(not slide.xpath('//*[local-name()="hlinkClick" or local-name()="hlinkMouseOver" or local-name()="sldZoom"]'),'含页面跳转请使用宿主')
            number=footer(slide,old,layout_number(z,part))
            if new!=old and number is not None:
                number.text=str(new).zfill(1 if number.getparent().tag==A+'fld' else 2)
                updates[part]=xml(slide)
            ids.append(original[old-1])
        updates[main]=xml(pres)
        trial=Path(folder)/'trial.pptx'
        with ZipFile(trial,'w') as out:
            for entry in z.infolist():
                name=entry.filename
                out.writestr(copy(entry),updates[name] if name in updates else z.read(entry))
        new_pages=inspect(trial)
        with ZipFile(trial) as out:
            check(not out.testzip() and z.namelist()==out.namelist(),'部件清单变化')
            check(all(z.read(n)==out.read(n) for n in z.namelist() if n not in updates),'非目标部件发生变化')
            for new,old in enumerate(order,1):
                before,after=pages[old-1],new_pages[new-1]
                check(all(before[k]==after[k] for k in ('part','hidden','notes','charts','tables','images')),'换序改变了页面内容')
                root=read(out.read(after['part']))
                number=footer(root,new,layout_number(out,after["part"]))
                if number is not None:number.text=str(old).zfill(1 if number.getparent().tag==A+'fld' else 2)
                check(xml(root)==xml(read(z.read(before['part']))),'页码以外内容发生变化')
        check(hashlib.sha256(source.read_bytes()).digest()==digest,'源文件已变化')
        with trial.open('rb') as staged,output.open('xb') as dest:
            shutil.copyfileobj(staged,dest)
    return dict(order=order,hidden=[p['page'] for p in new_pages if p['hidden']],file=str(output),reviewed=False)


if __name__=='__main__':
    cli=argparse.ArgumentParser()
    cli.add_argument('source')
    cli.add_argument('order',help='完整页序，例如 1,3,2,4,5')
    cli.add_argument('output')
    args=cli.parse_args()
    print(json.dumps(reorder(args.source,[int(x) for x in args.order.split(',')],args.output),ensure_ascii=False))
