"""产品介绍试用变体。两个渲染端共用相同的行列和选版判断。"""
import re
from palette import BASE

def choose(d):
 rows=d.get('features') or []
 if not d.get('image') or not d.get('source') or len(rows)<2:
  raise ValueError('缺失：补充图、出处和至少两项有效信息')
 if len(rows)>6:raise ValueError('超限：按用途拆页，保留型号与出处')
 if not all(isinstance(p,list) and len(p)==2 and all(isinstance(t,str) and t.strip() for t in p) for p in rows):
  raise ValueError('缺失：内容不完整')
 if d.get('purpose')=='compare':
  if not d.get('businessNote') and len(d.get('description',[]))>1:raise ValueError('超限：对比表只留一行导语')
  models=d.get('models',[])
  if len(models)>2 or len(rows)>4:raise ValueError('超限：拆成两两对比或另列规格页')
  if len(models)!=2 or len(set(models))!=2 or any(not m.strip() for m in models):
   raise ValueError('缺失：需要两个不同型号')
  if any(len(v.split('|'))!=2 or not all(t.strip() for t in v.split('|')) for v,l in rows):
   raise ValueError('缺失：逐行核实两个型号的同口径值')
  if len(set(l for v,l in rows))!=len(rows):raise ValueError('比较字段重复')
  if all(v.split('|')[0].strip()==v.split('|')[1].strip() for v,l in rows):raise ValueError('缺失：比较页需要有依据的差异项')
  if 'focusMetric' in d and not any(l==d['focusMetric'] and v.split('|')[0].strip()!=v.split('|')[1].strip() for v,l in rows):
   raise ValueError('选型重点必须对应一项有差异的指标')
  return 'F'
 if d.get('purpose')=='experience':
  if len(rows)>3:raise ValueError('超限：体验页最多三段，规格另页')
  if any(v==l for v,l in rows):raise ValueError('体验标题和说明重复')
  return 'E'
 if len(rows)<=3:return 'D'
 if all(v.startswith('@') for v,l in rows):return 'A'
 if all(re.search(r'\d',v) and not v.startswith('@') for v,l in rows):return 'B'
 return 'C'

def special(d):
 return d.get('family') in ('E','F')


# One shared axis across the product series, independent of card count.
TEXT_LEFT=150
TEXT_WIDTH=380
MEDIA_GAP=64
MEDIA_LEFT=TEXT_LEFT+TEXT_WIDTH+MEDIA_GAP
MEDIA_WIDTH=1230-MEDIA_LEFT

def span(d):
 return TEXT_WIDTH

def table_row_height(d):
 # Compact a full comparison beside a single image. Detailed pages include a caption.
 return 40 if ruled(d) and len(d['features'])==4 and not d.get('businessNote') else 48

def dimensions(d,lines):
 kind=d['family']
 n=len(d['features'])
 rows=(n+1)//2 if kind in 'ABC' and n>3 else n
 step=72 if kind=='E' else table_row_height(d) if kind=="F" else 56
 table=step if kind=='F' else 0
 lead=32+16+48*lines+24
 gap=32 if d.get('businessNote') or kind in 'EF' or lines>1 else 40
 from fill import lead_rows
 group=lead+24*lead_rows(d)+gap
 height=group+table+rows*step-(0 if kind=="F" else 8)
 return lead,group,step,height

def anchor_limit(d,lines):
 return min(176,8*((632-dimensions(d,lines)[3])//8))

def flow(d,lines):
 lead,group,step,height=dimensions(d,lines)
 top=d.get('seriesTop',anchor_limit(d,lines))
 if type(top)!=int or top%8 or top>176:raise ValueError('系列起点须为 128–176 的 8 倍数')
 if top<128 or top+height>632:raise ValueError('超限：请缩短标题或拆页，保留组间留白')
 return top,top+lead,top+group,step

def cell(d,i,lines):
 top,lead,start,step=flow(d,lines)
 n=len(d['features'])
 paired=n>3 and d['family'] in 'ABC'
 w=span(d)
 col=(w-8)//2
 y=start+(step if d['family']=='F' else 0)+step*(i//2 if paired else i)
 if paired and not (n==5 and i==4):return 150+(col+8)*(i%2),y,col
 return 150,y,w

def ruled(d):
 return d.get('family')=='F' and d.get('tableStyle')!='legacy-stripes'

def columns(d=None):
 if d and ruled(d):return [(150,120),(286,104),(406,124)]
 # 128 + 128 + 124, including cell padding
 return [(166,104),(294,104),(422,100)]

TABLE_TEXT=(14,0,BASE['ink'],'l')
TABLE_HEAD=(14,1,BASE['ink'],'l')


def extra(d,start):
 if d['family']=='F':
  for j,(m,(x,w)) in enumerate(zip(['选型条件']+d['models'],columns(d))):
   yield '列名'+str(j),m,x,start,w,table_row_height(d),*TABLE_HEAD

def line(d,i,v,l,y):
 if d['family']=='F':
  values=v.split('|')
  for j,(t,(x,w)) in enumerate(zip([l]+values,columns(d))):
   style=TABLE_TEXT
   yield f'对比{i}-{j}',t,x,y,w,table_row_height(d),*style
 else:
  yield '体验序号'+str(i),f'{i+1:02}',158,y+7,32,24,20,1,BASE['accent'],'ctr'
  yield '体验标题'+str(i),v,198,y+8,span(d)-64,24,16,1,BASE['accent'],'l'
  yield '体验说明'+str(i),l,198,y+32,span(d)-64,24,14,0,BASE['muted'],'l'


def emphasis(d):
 return dict(primary=d['name'],support=None,review='同组主值统一加粗着色，表格保持中性。')

def emphasis_issues(d,items):
 issues=[]
 for name,value,x,y,w,h,size,bold,color,align in items:
  if name=='产品名称':continue
  if name.startswith(('数值','体验序号','体验标题')):
   if color!=BASE['accent'] or not bold:issues.append(name+' 卖点层级不一致')
  elif color==BASE['accent']:issues.append(name+' 误用强调色')
 return issues
