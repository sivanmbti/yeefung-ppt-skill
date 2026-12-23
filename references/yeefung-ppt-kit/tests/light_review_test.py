import sys
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'scripts'))
from copy_review import review
d=dict(header='介绍',name='Glory 6',tag='乘骑',source='彩页',features=[['6 人','每车载客量'],['最长 14 小时','每日运行时间']],description=['车辆采用激光导航。'],businessNote=['排班示例','假设场馆开放八小时。','仍需核对充电安排。'],noteSource='假设场景',evidence=['规格页','规格页'])
assert not review(d)['businessReview']
assert review(d)['checkedFields']==12
for change in [dict(description=['单次充电续航 14 小时']),dict(source='仅供内部评审'),dict(evidence=['待核','规格页']),dict(businessNote=['实际项目','场馆开放八小时。','已有运营记录。']),dict(conflicts=['载客量'])]:
 assert review(dict(d,**change))['businessReview'],change
print('light review OK')
