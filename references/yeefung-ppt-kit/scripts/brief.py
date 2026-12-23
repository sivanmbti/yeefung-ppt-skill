"""从经核对的业务记录选页。事实按型号隔离，目的只影响选取顺序。"""
from pathlib import Path
import json,sys,re
from product_cards import generate
ROOT=Path(__file__).resolve().parents[1]

def read(path):
 return json.loads(path.read_text('utf-8-sig'))

def select(brief,library):
 goal=brief.get('goal','').strip()
 if not goal:raise ValueError('请说明听众需要作什么决定')
 key=brief.get('product','').strip().casefold()
 matches=[p for p in library if key in [x.casefold() for x in [p['name']]+p['aliases']]]
 if len(matches)!=1:raise ValueError('未找到唯一产品，请核对型号或补录对应产品资料')
 p=matches[0]
 hits=[r for r in p['routes'] if any(t.casefold() in goal.casefold() for t in r['terms'])]
 if len(hits)!=1:raise ValueError('请将汇报目的明确为其中一个，多个目的分开生成：'+'、'.join(r['topic'] for r in p['routes']))
 r=hits[0]
 facts=p['facts']
 density=brief.get('density','标准')
 if density=='精简':density='标准'  # 历史输入
 if density not in ('标准','详版'):raise ValueError('密度只支持标准或详版')
 if density=='详版' and not r.get('density',{}).get('详版'):raise ValueError('缺少详版取材依据')
 profile=r.get('density',{}).get(density,r)
 selected=profile['use']
 if len(set(selected))!=len(selected) or not 2<=len(selected)<=6:raise ValueError('检查证据数量和重复项')
 if any(k not in facts for k in selected):raise ValueError('本型号缺少证据')
 if brief.get('conflicts'):raise ValueError('资料与已有记录冲突，先复核：'+str(brief['conflicts']))
 if not brief.get('image'):raise ValueError('缺少对应产品横向主图，不能借图')
 if p.get('internal') and not brief.get('internal'):raise ValueError('该型号当前只收录了示例数据，外发前需核实')
 rows=[facts[k] for k in selected]
 d=dict(layout='YF-PRODUCT-01',variant='cards',name=p['name'],header='产品介绍 · '+r['topic'],
        tag=p['category'],description=profile['lead'],source=p['source'],image=brief['image'],
        features=[item[:2] for item in rows],evidence=[p['source']+' · '+item[2] for item in rows])
 if brief.get('distribution')=='external':
  if p.get('internal'):raise ValueError('内部样例不得外发')
  d['distribution']='external'
 if 'note' in profile:
  if not profile.get('basis'):raise ValueError('缺少示例依据')
  d.update(noteRole=profile.get('noteRole','example'),businessNote=profile['note'],noteSource=p['source']+' · '+profile['basis'])
 from fill import paragraph,icon_id
 if any(v.startswith('@') for v,l in d['features']) and all(icon_id(l) for v,l in d['features'] if v.startswith('@')):
  d['features']=[['@semantic' if v.startswith('@') else v,l] for v,l in d['features']]
 from family import choose
 for field in ('purpose','models','focusMetric'):
  if field in r:d[field]=r[field]
 if 'window' in brief:d['window']=brief['window']
 for key in ('pageType',):
  if key in brief:d[key]=brief[key]
 if brief.get('fontMode') in ('office','brand'):d['fontMode']=brief['fontMode']
 d['family']=choose(d)
 record=dict(family=d['family'],product=p['name'],goal=goal,topic=r['topic'],reason=r['reason'],leadSource=r['basis'],
             selected={k:facts[k] for k in selected},omitted=[k for k in facts if k not in selected],
             components={'YF-C001':p['name'],'YF-C003':p['category'],'YF-C006':'通栏' if len(rows)<=3 else '双列','YF-C007':brief['image'],'YF-C008':d['header']})
 if d['family'] in ('E','F'):
  record['components']['YF-C006']='体验分段' if d['family']=='E' else '双型号对照'
 from family import emphasis
 record["emphasis"]=emphasis(d)
 record.update(audience=((brief.get('audience') or '').strip() or '客户'),density=density or '原有路线',paragraphs=[dict(text=paragraph(d['description']),basis=p['source']+' · '+r['basis'],reason=r['reason'],role='导语概括，规划建议需与现场复核')],icons=[icon_id(l) for v,l in d['features'] if v=='@semantic'])
 if 'businessNote' in d:record['paragraphs'].append(dict(text=' '.join(d['businessNote']),basis=d['noteSource'],reason='说明如何使用参数，假设条件不得写成产品承诺',role='应用示例'))
 return d,record

def main(path):
 b=read(path)
 if 'material' in b:
  from quick import run
  return run(b,path.parent)
 library=read(ROOT/'references/products.json')
 if 'record' in b:
  library=[b['record']]
 d,log=select(b,library)
 folder=path.parent
 if b.get('record') and d['image']=='@uta':raise ValueError('业务补录需要独立主图')
 for filename,obj in [('selection.json',log),('data.json',d)]:
  (folder/filename).write_text(json.dumps(obj,ensure_ascii=False,indent=2),'utf8')
 generate(d,folder)
 print(log['product'],log['topic'],log['components']['YF-C006'])
if __name__=='__main__':
 try:main(Path(sys.argv[1]))
 except (ValueError,KeyError,OSError) as e:raise SystemExit('停止生成，请核对资料。'+str(e))
