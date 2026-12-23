from pathlib import Path
import sys,json,io,zipfile
root=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(root/'scripts'))
import fill
d=json.loads((root/'examples/output/data.json').read_text('utf-8-sig'))
img=(root/'examples/input/agv.png').read_bytes()
for style in (None,'solid','gradient'):
 if style is None:d.pop('tagStyle',None)
 else:d['tagStyle']=style
 h=fill.web(d,img)
 assert h.count('id="YFLOGO"')==1 and 'fill="currentColor"' in h and 'left:1094px;top:46px;width:136px;height:32px' in h
 assert ('#5284E1' in h)==(style!='solid')
 with zipfile.ZipFile(io.BytesIO(fill.ppt(d,img))) as z:
  xml=z.read('ppt/slides/slide2.xml')
  assert (b'5284E1' in xml)==(style!='solid')
print('LOGO and tag OK')

for page in ('产品介绍','案例展示','大图展示','数据分析'):
 data=dict(d,pageType=page)
 assert fill.title(data,'header')[1]==16
 assert ('width:136px;height:32px') in fill.web(data,img)
 with zipfile.ZipFile(io.BytesIO(fill.ppt(data,img))) as z:
  slide=fill.E.fromstring(z.read('ppt/slides/slide2.xml'))
  shapes={o[0][0].get('name'):o for o in list(slide.find('.//{*}spTree'))[2:]}
  assert int(shapes['怡丰横标'].find('.//{*}xfrm/{*}ext').get('cy'))==32*9525
  assert int(shapes['页标题'].find('.//{*}rPr').get('sz'))==16*75
assert fill.title(dict(d,headerStyle='standard'),'header')[1]==16
