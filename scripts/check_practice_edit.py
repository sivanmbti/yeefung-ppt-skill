"""Check a saved minimum-width exercise against the approved four-page JSON."""
import argparse
from decimal import Decimal
import io,json
from pathlib import Path
from zipfile import ZipFile
from audience_plan import check_practice
from check_chart_edit import check
from inspect_deck import inspect
from native_charts import C,R,ET,linked,require


def audit(path,plan):
    require(plan.get('exercise')=='minimum-width','请选择练习版四页 JSON')
    blocks=plan['blocks']
    check_practice(blocks)
    pages=inspect(path)
    require(len(pages)==4 and not any(p['hidden'] for p in pages),'练习页数或隐藏状态异常')
    q=pages[1]
    require(len(q['charts'])==1,'第二页应有唯一图表')
    spec=blocks[1]['chart']
    n=len(spec['categories'])
    expected=[Decimal(str(v)) for v in spec['series'][0]['values']]
    def parse(blob):
        return ET.fromstring(blob,ET.XMLParser(resolve_entities=False,no_network=True))
    with ZipFile(path) as z:
        graph=q['charts'][0]
        root=parse(z.read(graph))
        nodes=root.findall('.//{*}ser/{*}val/{*}numRef/{*}numCache/{*}pt')
        require([x.get('idx') for x in nodes]==list(map(str,range(n))),'图表缓存点位异常')
        cache=[Decimal(x.findtext(C+'v')) for x in nodes]
        require([x.text for x in root.iter(C+'f')]==['Sheet1!$B$1',
                f'Sheet1!$A$2:$A${n+1}',f'Sheet1!$B$2:$B${n+1}'],'图表引用区域已变化')
        book=linked(z,graph,root.find(C+'externalData').get('{'+R+'}id'),'package')
        with ZipFile(io.BytesIO(z.read(book))) as w:
            sheet=parse(w.read('xl/worksheets/sheet1.xml'))
            strings=[''.join(si.itertext()) for si in parse(w.read('xl/sharedStrings.xml'))]
            def label(address):
                node=sheet.find(f'.//{{*}}c[@r="{address}"]')
                require(node is not None and node.get('t')=='s' and node.find('{*}f') is None,'工作簿标签类型变化')
                return strings[int(node.findtext('{*}v'))]
            labels=[label(f'A{i}') for i in range(2,n+2)]
            series=label('B1')
            values=[]
            for i in range(2,n+2):
                cell=sheet.find(f'.//{{*}}c[@r="B{i}"]')
                require(cell is not None and cell.get('t','n')=='n' and cell.find('{*}f') is None,'测点需为原始数值')
                values.append(Decimal(cell.findtext('{*}v')))
    issues=[]
    if labels!=spec['categories'] or series!=spec['series'][0]['name']:
        issues.append('工作簿分类或系列变化')
    if values!=expected:issues.append('工作簿与核准数据不符')
    if cache!=expected:issues.append('图表缓存与核准数据不符')
    if cache!=values:issues.append('图表缓存与工作簿不同步')
    try:check(path,2,blocks[1])
    except ValueError as exc:
        if str(exc) not in ('图表缓存数值不符','工作簿数据不符'):issues.append(str(exc))
    for i,(block,page) in enumerate(zip(blocks,pages),1):
        wanted=[block['heading'],block['source'],block['title']]
        if block.get('lead'):wanted.append(block['lead'])
        wanted.extend(t for pair in block.get('items',[]) for t in pair)
        if 'chart' in block:wanted.append(spec['measure']+'（'+spec['unit']+'）')
        actual=list(page['text'])
        if actual[2:3]==[str(i)]:actual.pop(2)
        if actual!=wanted:issues.append('答案页结论、数值或依据变化' if i==3 else f'第{i}页原文或顺序变化')
    idx=values.index(min(values))
    if values.count(values[idx])!=1 or idx!=expected.index(min(expected)) or values[idx]!=min(expected):
        issues.append('工作簿最小值或位置已变，复核答案页')
    return dict(ok=not issues,workbook=list(map(str,values)),cache=list(map(str,cache)),
                expected=list(map(str,expected)),issues=issues,rendered=False)


if __name__=='__main__':
    cli=argparse.ArgumentParser()
    cli.add_argument('pptx')
    cli.add_argument('plan',type=Path)
    args=cli.parse_args()
    result=audit(args.pptx,json.loads(args.plan.read_text('utf-8-sig')))
    print(json.dumps(result,ensure_ascii=False))
    raise SystemExit(0 if result['ok'] else 1)
