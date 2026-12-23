from pathlib import Path
import json,sys,tempfile
root=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(root/'scripts'))
import fill
d=json.loads((root/'examples/output/data.json').read_text('utf-8-sig'))
d['image']=str(root/'examples/input/agv.png')
with tempfile.TemporaryDirectory() as tmp:
 p=Path(tmp);f=p/'data.json'
 def test(expected,**kwargs):
  f.write_text(json.dumps(dict(d,**kwargs)),'utf8')
  def outputs():return [x.read_bytes() for x in sorted(p.glob('result.*'))]
  before=outputs()
  try:fill.main(f)
  except ValueError:
   assert expected in ('需核对选版','缺失状态','超限处理','输入错误') and before==outputs()
  else:assert len(outputs())==2 and expected in ('正常状态','极限状态')
  r=json.loads((p/'fit-report.json').read_text('utf8'))
  print(r)
  assert r['state']==expected
 test('正常状态',name='怡丰优塔')
 test('极限状态')
 test('极限状态',name='怡丰优塔',tag='一'*8)
 for n in range(6):test('需核对选版',features=d['features'][:n])
 for args in [dict(source=None),dict(image='missing.png'),dict(description=['一行']),dict(features=[None]*6)]:test('缺失状态',**args)
 for args in [dict(features=d['features']*2),dict(tag='一'*9),dict(name='X'*100),dict(description=['一'*20,'两行'])]:test('超限处理',**args)
 test('输入错误',features=d['features'][:1]*6)

 test('极限状态',description=['测'*19,'试'*19],source='源'*52)
 for changes in [dict(tag='W'*16),dict(description=['W'*38,'测试']),dict(features=[['WW9WW','测试']]+d['features'][1:]),dict(features=d['features']+d['features'][:1]),dict(features=d['features']+d['features'][:2]),dict(source='源'*53)]:
  test('超限处理',**changes)
 (p/'broken.png').write_bytes(b'not png')
 test('输入错误',image='broken.png')

