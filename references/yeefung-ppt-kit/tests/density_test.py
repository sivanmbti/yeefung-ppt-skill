from pathlib import Path
import sys
k=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(k/'scripts'))
from brief import read,select
from palette import BASE
from fill import INDEX,icon_asset,boxes
from family import emphasis_issues
lib=read(k/'references/products.json')
for item in INDEX.values():
 assert 'stroke="#'+BASE['accent']+'"' in icon_asset(item['id'],'svg').read_text('utf8')
 for ext in ('svg','png'):assert icon_asset(item['id'],ext).is_file()
count=0
for p in lib:
 for route in p['routes']:
  if not route.get('density'):continue
  for word,mode in [('快速','标准'),('客户交流','标准'),('复核','标准'),('详版','详版')]:
   b=dict(product=p['name'],goal=route['topic']+' '+word,internal=True,image='local',window=[0,0,1344,756])
   if word=='详版':b['density']=mode
   d,r=select(b,lib)
   assert r['density']==mode and len(r['paragraphs'])==1+(mode=='详版')
   assert all(row['basis'] for row in r['paragraphs'])
   if mode=='详版':
    for role,color in [('decision','666666'),('example','989898')]:
     notes=[b for b in boxes(dict(d,noteRole=role)) if b[0].startswith('业务说明')]
     assert [b[7] for b in notes]==[1,0] and [b[8] for b in notes]==[BASE['ink'],color]
   assert not emphasis_issues(d,boxes(d))
   count+=1
assert count>=16
print(count,'density checks OK')
