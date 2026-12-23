from pathlib import Path
import re
from lxml import etree as E
import json,sys,tempfile,zipfile
root=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(root/'scripts'))
from product_cards import generate
sample={
 "layout": "YF-PRODUCT-01",
 "variant": "cards",
 "name": "怡丰优塔 UTA",
 "header": "产品分析 · 怡丰优塔 UTA",
 "tag": "立体停车设备",
 "image": "@uta",
 "description": [
  "地面空间有限，车位向上布置",
  "车辆在塔内分层停放，集中存取"
 ],
 "source": "怡丰优塔 UTA  ·  产品分析设计稿  /  示例数据，仅供内部评审",
 "features": [
  [
   "@0",
   "模块化设计"
  ],
  [
   "@1",
   "符合国家标准"
  ],
  [
   "@2",
   "≤ 25 天安装"
  ],
  [
   "C5",
   "防腐等级"
  ],
  [
   "@4",
   "免维护设计"
  ],
  [
   "@5",
   "静音运行"
  ]
 ],
 "evidence": [
  "用户优塔设计稿 · 模块化设计（示例，待核）",
  "用户优塔设计稿 · 符合国家标准（示例，待核）",
  "用户优塔设计稿 · 安装周期（示例，待核）",
  "用户优塔设计稿 · 防腐等级（示例，待核）",
  "用户优塔设计稿 · 免维护设计（示例，待核）",
  "用户优塔设计稿 · 静音运行（示例，待核）"
 ]
}
with tempfile.TemporaryDirectory() as td:
 p=Path(td)
 for n in range(2,7):
  generate(dict(sample,features=sample['features'][:n],evidence=sample['evidence'][:n]),p)
  with zipfile.ZipFile(p/'result.pptx') as z:
   s=z.read('ppt/slides/slide2.xml').decode()
   assert s.count('name="特性底板')==n
   expected={2:'01',3:'010',4:'0110',5:'01100',6:'011001'}[n]
   boards=[o for o in E.fromstring(s.encode()).find('.//{*}spTree')[2:] if o[0][0].get('name').startswith('特性底板')]
   assert ''.join('1' if o.find('.//{*}gradFill') is not None else '0' for o in boards)==expected
   assert [int(o.find('.//{*}off').get('y')) for o in boards]==[(400+56*(j if n<=3 else j//2))*9525 for j in range(n)]
   assert 'val 1496' in s
   assert '怡丰横标' in s and '汽车展厅' not in s
  h=(p/'result.html').read_text('utf8')
  assert h.count('height:48px;background:')==n
  colors=re.findall(r'height:48px;background:([^;]+);',h)
  assert colors==['linear-gradient(90deg,#f5f9fa,#f7f8fc 43%,#e5effd)' if c=='1' else '#f6f8fc' for c in expected]
  assert 'border-radius:5.99' in h
 for change,reason in [({'description':['汽车展厅']},'定位'),({'image':''},'缺失'),({'features':sample['features']*2},'超限'),({'evidence':[]},'缺失'),({'tag':'大'*25},'超限'),({'features':[['@0','静音运行'],['C5','防腐等级']],'evidence':['a','b']},'语义')]:
  try:generate(dict(sample,**change),p)
  except ValueError as e:assert reason in str(e),str(e)
  else:raise AssertionError(change)
 for change,reason in [({'iconSet':'unreviewed'},'审核'),({'source':'产品资料'},'旧稿'),({'features':[['⚡','安装'],['C5','防腐等级']],'evidence':['a','b']},'表情')]:
  try:generate(dict(sample,**change),p)
  except ValueError as e:assert reason in str(e),str(e)
  else:raise AssertionError(change)
 print('cards 5 layouts + 9 guard checks passed')
