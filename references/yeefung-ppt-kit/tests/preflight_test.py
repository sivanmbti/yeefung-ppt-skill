from pathlib import Path
import sys,zipfile,tempfile
from xml.etree import ElementTree as ET
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'scripts'))
from preflight import audit,R
def test():
 with tempfile.TemporaryDirectory() as tmp:
  f=Path(tmp)/'trial.pptx'
  with zipfile.ZipFile(f,'w') as z:
   z.writestr('ppt/presentation.xml',f'<p xmlns:r="{R[1:-1]}"><sldIdLst><sldId r:id="s"/></sldIdLst></p>')
   z.writestr('ppt/_rels/presentation.xml.rels','<Relationships><Relationship Id="s" Target="slides/slide7.xml"/></Relationships>')
   z.writestr('ppt/slides/slide7.xml',f'<root xmlns:r="{R[1:-1]}"><sp><nv><cNvPr name="页码"/></nv><t>X</t></sp><sp><t>示例数据</t></sp><sp><t>待核</t></sp><cNvPr name="方案底板2"/><cNvPr name="案例底板0"/><blip r:embed="absent"/><hlinkClick action="ppaction://hlinksldjump" r:id="bad"/></root>')
  n,items=audit(f)
  assert n==1 and all(i==1 for i,_,_ in items)
  for keyword in ['页码未填','示例数据','待核','缺少箭头','案例照片','嵌入资源','跳转目标']:
   assert keyword in str(items).replace(' ',''),items
  assert '示例数据' not in str(audit(f,'template'))
  print('preflight regression OK')
if __name__=='__main__':test()
