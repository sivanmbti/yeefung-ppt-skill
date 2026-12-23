from pathlib import Path
import sys
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'scripts'))
from fill import boxes,card,photo_slot,card_height
from family import flow

for kind,count in zip('ABCDEF',[4,6,6,3,3,4]):
 for lines in [1,2]:
  rows=[['2 kg','重量'],['1,000 kg','载重'],['1 m','高度'],['12 m','长度'],['3 V','电压'],['4 W','功率']][:count]
  if kind=='F':rows=[[value+'|99',label] for value,label in rows]
  if kind=='A':rows=[['@'+str(i),label] for i,(_,label) in enumerate(rows)]
  d=dict(family=kind,variant='cards',name='样品',header='产品介绍',source='内部',tag='设备',features=rows,models=['A','B'],description=['概览']*lines)
  shapes={n:(x,y,w,h,a) for n,t,x,y,w,h,z,b,c,a in boxes(d)}
  x,y,w,h,a=shapes['导语正文']
  last=card(d,count-1)
  assert last[0]+last[2]==x+w==photo_slot(d)[0]-64
  assert min(t[1] for n,t in shapes.items() if n.startswith('列名'))-y-h==32 if kind=='F' else card(d,0)[1]-y-h in (32,40)
  assert shapes['标签'][1]==min(176,632-(last[1]+card_height(d)-shapes['标签'][1]))
  assert last[1]+card_height(d)<=632
  assert card(d,count-1)[1]-card(d,count-1-(2 if kind in 'ABC' else 1))[1]==card_height(d)+(0 if kind=='F' else 8)
  if kind=='F':
   for j in range(3):
    for i in range(count):
     r=shapes[f'对比{i}-{j}']
     assert r[0]==shapes['列名'+str(j)][0] and r[-1]=='l'
  if kind in 'BCD':
   assert shapes['参数0'][0]==shapes['参数2'][0]
  if kind=='F':
   try:flow(d,4)
   except ValueError:pass
   else:raise AssertionError('overflow')
print('12 layout combinations passed')

from family import choose
d.update(description=['概览'],image='example',source='example',purpose='compare')
def accents(data):
 return [n for n,t,x,y,w,h,z,b,c,a in boxes(data) if n.startswith(('列名','对比')) and c=='002FA7']
assert accents(d)==[]
for case in (d,dict(d,focusMetric='载重')):
 assert {r[6:] for r in boxes(case) if r[0].startswith('列名')}=={(14,1,'1A1A1A','l')}
 for r in boxes(case):
  if r[0].startswith('对比'):
   expected=(14,0,'1A1A1A','l')
   assert r[6:]==expected
for key in ('未知','重量'):
 try:choose(dict(d,focusMetric=key,features=[['99|99','重量']]+rows[1:]))
 except ValueError as e:assert '重点' in str(e)
 else:raise AssertionError(key)


from fill import latin_face
assert latin_face({})=='Arial'
assert latin_face({'fontMode':'office'})=='Arial'
assert latin_face({'fontMode':'brand'})=='Barlow'

from fill import metric_runs
assert metric_runs({'family':'D'},'数值2','最长 14 小时')==[('最长 ',13,0),('14',20,1),(' 小时',13,0)]
assert not metric_runs({'family':'F'},'对比0-1','2,000 kg')
for kind in 'BCE':
 model=dict(d,family=kind,features=[['2 kg','重量'],['3 m/s','速度'],['48 V','电压'],['4 t','载荷']])
 if kind=='E':model['features']=model['features'][:3]
 pos={n:(x,y,h) for n,t,x,y,w,h,*_ in boxes(model)}
 for i in range(len(model['features'])):
  if kind=='E':
   pair={b[0]:b for b in boxes(model)}
   num,head=pair['体验序号'+str(i)],pair['体验标题'+str(i)]
   assert num[3]+1==head[3] and num[5]==head[5]==24
   assert (num[6],head[6])==(20,16) and num[7:9]==head[7:9]
  else:assert pos['数值'+str(i)][0]-card(model,i)[0]==16

from family import emphasis_issues
assert not emphasis_issues(model,boxes(model))
assert emphasis_issues(model,[('体验标题0','标题',0,0,1,1,16,0,'002FA7','l')])
focused=dict(d,focusMetric='载重')
assert not emphasis_issues(focused,boxes(focused))

from product_cards import align_series
mini=dict(name='示例',family='D',features=[['1','甲'],['2','乙']],image='sample',source='sample',description=['导语'])
full=dict(mini,family='F',purpose='compare',models=['A','B'],features=[['1|2',str(i)] for i in range(4)],description=['导语']*4,businessNote=['题','甲','乙'])
assert align_series([mini])[0]['seriesTop']==176
assert [p['seriesTop'] for p in align_series([mini,full])]==[144,144]
for bad in [dict(mini,image=''),dict(full,description=['导语']*5)]:
 try:align_series([mini,bad])
 except ValueError:pass
 else:raise AssertionError('series preflight')

from family import ruled,columns
assert ruled(d) and not ruled(dict(d,tableStyle='legacy-stripes'))
assert columns(d)==columns(dict(d,tableStyle='rules'))
assert [x for x,w in columns(d)]==[150,286,406]
for n in [2,4]:
 assert choose(dict(d,features=rows[:n]))=='F'
for bad_rows in [rows[:1],rows+[["1|2","新增"]]]:
 try:choose(dict(d,features=bad_rows))
 except ValueError:pass
 else:raise AssertionError('型号表行数越界')

from family import table_row_height
assert table_row_height(d)==40
assert table_row_height(dict(d,businessNote=['说明','甲','乙']))==48
assert table_row_height(dict(d,features=rows[:3]))==48
assert table_row_height(dict(d,tableStyle='legacy-stripes'))==48
