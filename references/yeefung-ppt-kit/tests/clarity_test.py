from pathlib import Path
import sys,json,copy
root=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(root/'scripts'))
from copy_review import clarity,review
for text,code in [('众所周知，停车难','filler'),('It is worth noting that we test cars.','filler'),('赋能智慧物流','vague'),('We empower teams.','vague'),('全球首创','claim'),('World-class automation','claim'),('不仅是工具，更是伙伴','formula'),('Not just a car but a home','formula'),('配备急停按钮。配备急停按钮。','repeat')]:
 assert code in [a['rule'] for a in clarity([('text','body',text)])],text
for role,text in [('source','全球首创'),('body','采用激光导航，辅以磁钉导航'),('lead','配备激光防撞传感器及急停按钮'),('body','The vehicle uses laser navigation.'),('title','赋能未来'),('body','https://example.com/empower')]:
 assert not clarity([('text',role,text)],['赋能未来'])
d=json.loads((root/'examples/output/data.json').read_text('utf8'))
assert not review(d)['findings']
d['description']=['激光导航，磁钉辅助']*2
old=copy.deepcopy(d)
assert review(d)['findings'][-1]['rule']=='repeat' and d==old
print('文案清晰度 17 例通过')
