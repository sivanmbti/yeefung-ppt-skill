from pathlib import Path
import sys,tempfile,zipfile
from PIL import Image
root=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(root/'scripts'))
from brief import select,read,generate
lib=read(root/'references/products.json')
with tempfile.TemporaryDirectory() as td:
 p=Path(td)
 Image.new('RGB',(640,360),'white').save(p/'test.jpg')
 count=0
 for prod in lib:
  for route in prod['routes']:
   b=dict(product=prod['name'],goal=route['topic'],internal=True,image='@uta' if prod['internal'] else 'test.jpg')
   if route.get('purpose')=='compare':b['window']=[20,20,400,320]
   d,log=select(b,lib)
   assert log['topic']==route['topic'] and set(log['selected'])==set(route['use'])
   generate(d,p)
   with zipfile.ZipFile(p/'result.pptx') as z:
    if 'window' in b:
     assert b'<a:srcRect' in z.read('ppt/slides/slide2.xml') and 'b' not in z.namelist()
     assert d['family']=='F'
    if b['image']=='test.jpg':
     assert z.read('ppt/media/product.jpg')==(p/'test.jpg').read_bytes()
     assert 'data:image/jpeg' in (p/'result.html').read_text('utf8')
   count+=1
 for patch in [dict(product='Glory 8'),dict(goal='通道和节拍'),dict(goal=''),dict(image=''),dict(conflicts=['载重']),dict(product='UTA',goal='停车')]:
  try:select(dict(dict(product='LOONG RC',goal='通道',image='test.jpg'),**patch),lib)
  except ValueError:continue
  raise AssertionError(patch)
 print(count,'routes and 6 blocks OK')
