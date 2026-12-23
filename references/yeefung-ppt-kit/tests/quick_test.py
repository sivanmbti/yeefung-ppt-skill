import sys,tempfile
from pathlib import Path
k=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(k/'scripts'))
from quick import extract,prepare
base=k/'examples/input'
v=dict(audience='采购',reason='比较载重及速度',use=['最大载重','最高行驶速度','最大载重'],lead=[dict(text='值得一提的是，采用激光导航',lines=[3]),dict(text='采用激光导航',lines=[3])])
b=dict(product='梳齿型停车 AGV 机器人',goal='选型',audience='采购',category='停车',material='资料.txt',productLine=2,source='摘录第38页',image='agv.png',routes=[dict(terms=['选型'],topic='选型',views=[v])])
d,log=prepare(b,base)
assert len(log['changes'])==3 and d['description']==['采用激光导航']
assert d['features']==[['2.5 吨','最大载重'],['3 m/s','最高行驶速度']]
def reject(fn):
 try:fn()
 except ValueError:return
 raise AssertionError('未能拦截')
for patch in [dict(product='其他产品'),dict(goal='成本'),dict(audience='未知'),dict(conflicts=['速度']),dict(density='详版')]:
 reject(lambda:prepare(dict(b,**patch),base))
reject(lambda:extract('样品\n最大载重2吨\n最大载重3吨'))
assert not extract('样品\n最大载重2吨\n（可选）')[0]
for text in ['导航精度±5 kg','导航精度5 mm','导航精度±9 mm']:
 v['lead']=[dict(text=text,lines=[3])]
 reject(lambda:prepare(b,base))
print('quick review checks passed')

from quick import extract
assert extract('升降速度1m/s\n升降速度1.0m/s')[0]['升降速度'][0]=='1 m/s'
for value in ('1.1m/s','≤1m/s','1kg'):
 try:extract('升降速度1m/s\n升降速度'+value)
 except ValueError:pass
 else:raise AssertionError(value)
