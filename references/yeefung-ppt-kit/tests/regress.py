from pathlib import Path
import sys,io,json,zipfile,tempfile,shutil
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'scripts'))
import fill
from PIL import Image
from lxml import etree as E
def run():
 with tempfile.TemporaryDirectory() as td:
  w=Path(td)
  d=json.loads(Path(__file__).with_name('sample.json').read_text('utf-8-sig'))
  for key,value in [('features',d['features'][:4]),('name','非常非常非常长的产品名称超出容量'),('description',['仅一行']),('layout','unknown')]:
   try:fill.check(dict(d,**{key:value}))
   except ValueError:print('拦截通过',key)
   else:raise AssertionError(key)
  for i,f in enumerate(['product.png','company.png']):
   # 用现成的横版或竖版样片检查比例，不外发测试文件
   source=fill.assets/f if not i else Path(__file__).resolve().with_name('portrait.png')
   path=w/'data.json';path.write_text(json.dumps(dict(d,image=str(source))),'utf8')
   fill.main(path)
   if i:
    report=json.loads((w/'fit-report.json').read_text('utf8'))
    assert report['state']=='极限状态' and '放大' in report['reason'] and '留白' in report['reason']
   z=zipfile.ZipFile(w/'result.pptx')
   assert not z.testzip()
   s=E.fromstring(z.read('ppt/slides/slide2.xml'))
   z.close()
   txt=''.join(x.text or '' for x in s.iter(fill.A+'t'))
   assert '优塔' not in txt and 'C5' not in txt and [u.text for u in s.iter(fill.A+'t')]==[line for v in fill.boxes(d) for line in v[1].split('\n')]
   pic=next(o for o in s.iter(fill.P+'pic') if o[0][0].get('name')=='产品主图')
   t=pic.find(fill.P+'spPr').find(fill.A+'xfrm')
   x,y,b,h=[int(t[j].get(k))/9525 for j,k in [(0,'x'),(0,'y'),(1,'cx'),(1,'cy')]]
   iw,ih=Image.open(source).size
   assert abs(b/h-iw/ih)<.001 and x>=516.99 and x+b<=1230.01 and y>=197.99 and y+h<=599.01
   print('图片比例及边界通过',iw,ih)
if __name__=='__main__':run()


