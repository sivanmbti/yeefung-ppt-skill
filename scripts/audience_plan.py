"""Arrange one product image, one column chart and one proposal for a named audience."""
import argparse
from copy import deepcopy
import json
from pathlib import Path

ROUTES={
    'launch':(('photo','scene'),('proposal','briefing'),('chart','evidence')),
    'strategy':(('proposal','decision'),('chart','evidence'),('photo','detail')),
    'training':(('photo','evidence'),('chart','evidence'),('proposal','action')),
}


def arrange(doc,style):
    plan=deepcopy(doc)
    parts={}
    if len(plan['blocks'])!=3 or style not in ROUTES:
        raise ValueError('需要一页设备图、一页柱状图和一页三项提案')
    for b in plan['blocks']:
        if set(b)-{'title','heading','source','lead','items','photos','chart'}:
            raise ValueError('已指定用途、结构或跨页关系，不自动重排')
        kinds=[k for k in ('items','photos','chart') if k in b]
        if len(kinds)!=1:raise ValueError('请保留单一内容类型')
        kind={'items':'proposal','photos':'photo','chart':'chart'}[kinds[0]]
        if kind in parts:raise ValueError('重复内容类型')
        parts[kind]=b
    chart=parts['chart']['chart']
    if (chart.get('kind')!='column' or len(parts['photo']['photos'])!=1 or
        len(parts['proposal']['items'])!=3):
        raise ValueError('仅支持单图、柱状图和三项提案')
    if style=='training':chart['showTable']=True
    plan['blocks']=[dict(parts[key],purpose=purpose) for key,purpose in ROUTES[style]]
    return plan


def practice(doc):
    """Add a separate answer only for a source-confirmed, unique minimum width."""
    from native_charts import select
    plan=arrange(doc,'training')
    photo,question,proposal=plan['blocks']
    select(question)
    chart=question['chart']
    if (len(chart['series'])!=1 or chart['measure']!='通道净宽'
        or chart['unit'] not in ('米','厘米','毫米') or not question.get('lead')):
        raise ValueError('读图练习仅支持带说明的单系列通道净宽数据')
    values=chart['series'][0]['values']
    value=min(values)
    if value<=0 or values.count(value)!=1:
        raise ValueError('无法确定唯一有效的最窄位置')
    category=chart['categories'][values.index(value)]
    if question['title']!=category+'的通道最窄':
        raise ValueError('需原稿明确确认最窄位置')
    answer=dict(heading='读图答案',source=question['source'],title=question['title'],
                items=[[str(value)+chart['unit'],category+'的通道净宽'],
                       ['判断依据',question.pop('lead')]])
    question.update(title='哪个位置最窄？净宽是多少？',lead='请对比各测点的数值，报出位置、数值和单位。')
    plan['blocks']=[photo,question,answer,proposal]
    plan['exercise']='minimum-width'
    return plan


def check_practice(blocks):
    if len(blocks)!=4 or 'chart' not in blocks[1]:
        raise ValueError('请核对题页与答案页顺序')
    i,b=1,blocks[1]
    chart=b['chart']
    if not isinstance(chart,dict) or chart.get('measure')!='通道净宽' or chart.get('unit') not in ('米','厘米','毫米'):
        raise ValueError('请核对测量指标和单位')
    from native_charts import select
    select(b)
    if len(chart['series'])!=1 or i+1==len(blocks):
        raise ValueError('请核对读图题与答案页顺序')
    values=chart['series'][0]['values']
    value=min(values)
    category=chart['categories'][values.index(value)]
    answer=blocks[i+1]
    expected=[str(value)+chart['unit'],category+'的通道净宽']
    if (value<=0 or values.count(value)!=1 or answer.get('heading')!='读图答案'
        or answer.get('title')!=category+'的通道最窄'
        or not answer.get('items') or answer['items'][0]!=expected):
        raise ValueError('读图答案与题页数据不一致，请从原稿重新生成练习')


if __name__=='__main__':
    cli=argparse.ArgumentParser(description=__doc__)
    cli.add_argument('source',type=Path)
    cli.add_argument('style',choices=[*ROUTES,"practice"])
    cli.add_argument('output',type=Path)
    args=cli.parse_args()
    if args.source.resolve().parent!=args.output.parent.resolve(strict=True) or args.output.suffix.lower()!='.json':
        cli.error('请另存为原材料同目录的新 JSON，以保持图片引用')
    doc=json.loads(args.source.read_text('utf-8-sig'))
    plan=practice(doc) if args.style=='practice' else arrange(doc,args.style)
    with args.output.open('x',encoding='utf8') as stream:
        json.dump(plan,stream,ensure_ascii=False,indent=2)
