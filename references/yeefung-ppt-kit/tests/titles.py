from pathlib import Path
import sys
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'scripts'))
from fill import title
cases=[
 ('header','产品介绍 · 梳齿型停车 AGV 机器人',[],1),
 ('header','面向大型综合交通枢纽的智能立体停车系统设备选型与调度管理方案 技术参数及运维服务说明与各阶段设备交付实施方案和检查记录',[],2),
 ('name','怡丰优塔 UTA',[],1),
 ('name','梳齿型停车 AGV 机器人',[],2),
 ('name','全自动垂直升降式立体停车设备',['全自动垂直升降式'],2),
 ('name','智慧停车设备 YF-AGV-5200',[],2),
 ('name','YF-AGV-5200-EXTREME-LONG-MODEL-2026',[],0),
 ('name','全自动垂直升降式立体停车设备',[],2),
 ('name','超长连续中文产品说明没有提供合法的语义分隔点',[],0),
 ('header','很长的标题'*20,[],0)]
for k,t,h,n in cases:
 try:lines,sz=title({k:t,k+'Breaks':h},k)
 except ValueError:
  assert n==0,t
  continue
 assert len(lines)==n and ''.join(lines).replace(' ','')==t.replace(' ',''),t
 print(lines,sz)
print(len(cases),'OK')

assert title({'name':'梳齿型停车 AGV 机器人'},'name')[0]==['梳齿型','停车 AGV 机器人']
assert title({'name':'全自动垂直升降式立体停车设备'},'name')[0]==['全自动垂直升降式','立体停车设备']
assert title({'name':'新一代智能型自动搬运系统','keepTogether':['自动搬运系统']},'name')[0][-1]=='自动搬运系统'
print('3 semantic checks OK')
