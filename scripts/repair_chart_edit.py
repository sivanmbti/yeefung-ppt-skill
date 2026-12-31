"""Repair a stale single-series column chart after editing the embedded workbook."""
import argparse
from copy import copy, deepcopy
from decimal import Decimal
import json
from pathlib import Path
import shutil
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from check_chart_edit import check
from inspect_deck import inspect
from native_charts import C, R, ET, linked, require, select, side_text, xml


def replace_field(slide, pos, before, after):
    candidates=[]
    for shape in slide.findall('./{*}cSld/{*}spTree/{*}sp'):
        off=shape.find('./{*}spPr/{*}xfrm/{*}off')
        if off is not None and tuple(int(off.get(k)) for k in ('x','y'))==pos:
            candidates.append(shape)
    require(len(candidates)==1,'找不到唯一原位置文本框')
    nodes=candidates[0].findall('.//{*}t')
    require(len(nodes)==1 and nodes[0].text in (before,after),'目标文本已手改或分段，请人工核对')
    nodes[0].text=after


def repair(source,page,old,new,dest):
    source,dest=Path(source),Path(dest)
    require(source.suffix.lower()==dest.suffix.lower()=='.pptx' and not dest.exists(),'请指定新的 PPTX 副本')
    for b in (old,new):
        require(select(b)=='chart-column' and len(b['chart']['series'])==1 and
                b.get('aside',{}).get('kind')=='metric','只支持单系列指标侧栏柱状图')
    expected=deepcopy(old)
    expected['title']=new['title']
    values=new['chart']['series'][0]['values']
    expected['chart']['series'][0]['values']=values
    require(expected==new,'仅允许更新数值及标题')
    pages=inspect(source)
    require(1<=page<=len(pages) and not pages[page-1]['hidden'],'请选择可见图表页')
    part=pages[page-1]['part']
    with TemporaryDirectory(dir=dest.parent) as folder, ZipFile(source) as z:
        names=z.namelist()
        require(len(names)==len(set(names)) and not any(n.lower().startswith('_xmlsignatures/')
                or n.lower().endswith('vbaproject.bin') for n in names),'拒绝重复部件、签名或宏')
        def read(n):
            return ET.fromstring(z.read(n),ET.XMLParser(resolve_entities=False,no_network=True))
        slide=read(part)
        refs=list(slide.iter(C+'chart'))
        require(len(refs)==1,'只支持单图表页')
        graph=linked(z,part,refs[0].get('{'+R+'}id'),'chart')
        count=0
        for name in names:
            if name.endswith('.rels'):
                for rel in read(name):
                    if rel.get('Type')==R+'/chart':
                        owner=name.replace('/_rels/','/')[:-5]
                        count+=linked(z,owner,rel.get('Id'),'chart')==graph
        require(count==1,'图表被共享，不能局部更新')
        chart=read(graph)
        require([f.text for f in chart.iter(C+'f')]==['Sheet1!$B$1',
                f'Sheet1!$A$2:$A${len(values)+1}',f'Sheet1!$B$2:$B${len(values)+1}'],
                '图表引用区域变化')
        points=chart.findall('.//{*}ser/{*}val/{*}numRef/{*}numCache/{*}pt')
        require([p.get('idx') for p in points]==list(map(str,range(len(values)))),'缓存顺序变化')
        previous=old['chart']['series'][0]['values']
        for i,p in enumerate(points):
            v=p.find(C+'v')
            require(Decimal(v.text) in (Decimal(str(previous[i])),Decimal(str(values[i]))),'缓存出现第三种数值')
            v.text=str(values[i])
        replace_field(slide,(100*9525,100*9525),old['title'],new['title'])
        replace_field(slide,(820*9525,406*9525),side_text(old)[1],side_text(new)[1])
        changed={part:xml(slide),graph:xml(chart)}
        tmp=Path(folder)/'trial.pptx'
        with ZipFile(tmp,'w') as out:
            for entry in z.infolist():
                n=entry.filename
                out.writestr(copy(entry),changed[n] if n in changed else z.read(n))
        # The embedded workbook is never edited. Its values must already agree.
        check(tmp,page,new)
        with ZipFile(tmp) as trial:
            require(trial.namelist()==names and all(trial.read(n)==z.read(n)
                    for n in names if n not in changed),'非目标部件变化')
        with tmp.open('rb') as src,dest.open('xb') as out:
            shutil.copyfileobj(src,out)
    return dict(parts=list(changed),file=str(dest),rendered=False)


if __name__=='__main__':
    cli=argparse.ArgumentParser(description=__doc__)
    cli.add_argument('source')
    cli.add_argument('page',type=int)
    for name in ('before','after'):
        cli.add_argument(name,type=Path)
    cli.add_argument('output')
    args=cli.parse_args()
    load=lambda path:json.loads(path.read_text('utf-8-sig'))
    print(json.dumps(repair(args.source,args.page,load(args.before),load(args.after),args.output),ensure_ascii=False))
