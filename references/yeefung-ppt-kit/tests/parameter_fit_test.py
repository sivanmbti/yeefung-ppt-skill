import sys
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'scripts'))
from parameter_fit import check

def sample(a,b,c):
    return [dict(title='规格',rows=[[f'项目{i}','1.5 m/s'] for i in range(n)]) for n in (a,b,c)]

for sizes,expected in [((3,4,2),'正常'),((5,5,3),'极限'),((5,0,3),'缺失'),((6,5,3),'超限'),((4,4,4),'超限')]:
    actual=check(sample(*sizes))
    assert actual.startswith(expected),actual
    print(sizes,actual)
for text,expected in [('', '缺失'),('限定条件'*12,'超限'),('一行\n两行','超限')]:
    groups=sample(3,3,2)
    groups[0]['rows'][0][1]=text
    assert check(groups).startswith(expected)
