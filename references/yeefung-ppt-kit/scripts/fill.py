from palette import BASE,STYLE,check_text,audit as audit_colors
from pathlib import Path
import json,zipfile,base64,sys,re,io,html,posixpath,unicodedata
from copy import deepcopy
from lxml import etree as E
from PIL import Image
assets=Path(__file__).resolve().parents[1]/'assets'
A='{http://schemas.openxmlformats.org/drawingml/2006/main}'
P='{http://schemas.openxmlformats.org/presentationml/2006/main}'
R='{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
def require(test,msg):
 if not test:raise ValueError(msg)
from functools import lru_cache
from PIL import ImageFont
@lru_cache(None)
def font(size):
 try:
  ft=ImageFont.truetype("NotoSansSC-VF.ttf",size*4)
  ft.set_variation_by_axes([700])
  return ft
 except (OSError,ValueError,AttributeError):return None
def measure(text,size):
 ft=font(size)
 if ft:return (ft.getlength(text) if hasattr(ft,'getlength') else ft.getsize(text)[0])/4
 return sum(.36 if c==' ' else .76 if c.isascii() and c not in 'WM' else 1.02 for c in text)*size
@lru_cache(None)
def office_font(file,size):
 try:return ImageFont.truetype(file,size*4)
 except OSError:
  import os
  local=Path(os.environ.get('LOCALAPPDATA',''))/'Microsoft/Windows/Fonts'/file
  try:return ImageFont.truetype(str(local),size*4)
  except OSError:return None

def text_width(d,text,size,bold=True):
 if not d.get('family'):return measure(text,size)
 # Reserve enough width for PowerPoint, browser and browser fallback.
 faces=['arialbd.ttf' if bold else 'arial.ttf']
 if d.get('fontMode')!='office':faces.append('Barlow-Bold.ttf' if bold else 'Barlow-Regular.ttf')
 return max(run_width(text,size,bold,face) for face in faces)

def run_width(text,size,bold,latin):
 chinese='msyhbd.ttc' if bold else 'msyh.ttc'
 total=0
 for run in re.findall(r'[ -~±°≤≥×]+|[^ -~±°≤≥×]+',text):
  ft=office_font(latin if run[0].isascii() or run[0] in '±°≤≥×' else chinese,size)
  if ft is None or not hasattr(ft,'getlength'):return measure(text,size)
  total+=ft.getlength(run)/4
 return total

def title(d,key):
 text=d[key]
 require(isinstance(text,str) and text.strip() and not any(ord(c)<32 for c in text),'标题为空或含控制字符')
 head=key=='header'
 limit=900 if head else (family.span(d) if d.get('family') else 290)
 size=16 if head else 40
 if text_width(d,text,size)<=limit:return [text],size
 hints=d.get(key+'Breaks',[])
 require(isinstance(hints,list) and all(isinstance(a,str) and a for a in hints),'分行提示应为短语数组')
 protected=d.get('keepTogether',[])
 require(isinstance(protected,list) and all(isinstance(a,str) and a.strip() for a in protected),'保护词应为非空短语')
 terms=[r'停车\s*AGV\s*机器人',r'AGV\s*机器人',r'立体停车设备',r'垂直升降式',r'[A-Za-z0-9]+(?:[-./][A-Za-z0-9]+)+',r'\d+(?:\.\d+)?\s*(?:mm|kg|m/s|kW|V|吨|%)']+[re.escape(a) for a in protected]
 spans=[m.span() for term in terms for m in re.finditer(term,text,re.I)]
 options=[a for a,b in spans if a>0 and (text[:a].endswith(('型','式','级','系列')) or text[a:b] in protected)]
 preferred=set(options)

 for m in re.finditer(r'\s+|[·，、：]',text):
  options.append(m.start() if m[0].isspace() else m.end())
 for a in hints:
  if a in text:options.append(text.index(a)+len(a));preferred.add(options[-1])
 for sz in ([size] if head else [40,38,36,32]):
  good=[]
  for k in options:
   if any(a<k<b for a,b in spans):continue
   left,right=text[:k].rstrip(),text[k:].lstrip()
   if not left or not right or left[-1] in '（【(·-' or right[0] in '，。·）】)-':continue
   if re.search(r'[A-Za-z0-9_./-]$',left) and re.match(r'[A-Za-z0-9_./-]',right):continue
   widths=text_width(d,left,sz),text_width(d,right,sz)
   if max(widths)<=limit and min(widths)>=sz*1.4:good.append((0 if k in preferred else 1,abs(widths[0]-widths[1]),left,right))
  if good:return list(min(good)[2:]),sz
 raise ValueError(key+' 超过两行容量或缺少语义断点。请提供合法分行提示，或将系列和型号分列，不能截断型号。')
def check(d):
 require(d['layout']=='YF-PRODUCT-01','版式不适用')
 require(d.get('tagStyle','gradient') in ('solid','gradient'),'胶囊底色仅支持 solid 或 gradient')
 def width(v,limit):
  require(isinstance(v,str) and v.strip() and '\n' not in v and sum(1 if unicodedata.east_asian_width(c) in ('F','W') else .5 for c in v)<=limit,'字段为空、含换行或超出容量 '+str(v))
 title(d,'name');title(d,'header')
 for k,v in dict(tag=8,source=52).items():width(d[k],v)
 require(isinstance(d['description'],list) and len(d['description'])==2,'导语需两行')
 for v in d['description']:width(v,19)
 require(isinstance(d['features'],list) and len(d['features'])==6,'需要六项有依据的指标，请更换版式或补充资料')
 for pair in d['features']:
  require(isinstance(pair,list) and len(pair)==2,'特性必须为数值和说明')
  n,label=pair;width(n,3);width(label,8);require(measure(label,12)<=99,"指标名实际过宽 "+label)
  require(len(n)<=5 and re.search('[0-9]',n),'数值格式或长度错误 '+n)
 require(len(set(y for x,y in d['features']))==6,'指标名重复')
import family
def card_accent(d,i):
 if family.special(d):return bool(i%2)
 # 每页左上从浅灰开始，按实际行列交错。末行通栏取左列。
 row,col=(i,0) if len(d['features'])<=3 else divmod(i,2)
 return (row+col)%2==1

def card_height(d):
 if family.ruled(d):return family.table_row_height(d)
 return 64 if d.get('family')=='E' else 48

def card(d,i):
 if d.get('family'):return family.cell(d,i,len(title(d,'name')[0]))
 count=len(d['features'])
 wide=count<=3 or (count==5 and i==4)
 top,step=(400,56) if d.get('variant')=='cards' else (399,58)
 return (150 if wide else 150+153*(i%2),top+step*(i if count<=3 else i//2),298 if wide else 145)

def metric_runs(d,name,value):
 if d.get('family') not in ('B','C','D') or not name.startswith('数值'):return []
 match=re.fullmatch(r'(最长\s*|最多\s*|约\s*)?([±+−-]?\d[\d,]*(?:\.\d+)?)(\s*(?:kg|mm|m/s|V|°|t|人|根|小时|%))?',value)
 if not match:return []
 prefix,num,unit=match.groups()
 return [(t,z,b) for t,z,b in ((prefix,13,0),(num,20 if d['family']=='D' else 18,1),(unit,13,0)) if t]

def metric_width(d,value):
 runs=metric_runs(d,'数值',value)
 return sum(text_width(d,t,z,b) for t,z,b in runs) if runs else text_width(d,value,16)

def tag_width(d):
 if not d.get('family'):return 120
 from math import ceil
 w=text_width(d,d['tag'],12)
 require(w<=128,'胶囊文字过长，请精简分类名称')
 return max(80,8*ceil((w+32)/8))

def paragraph_align(text):
 # Count words rather than Latin letters so model names do not dominate.
 han=len(re.findall('[一-鿿]',text))
 words=len(re.findall(r"[A-Za-z]+(?:[-'’][A-Za-z]+)*",text))
 return 'just' if han>words else 'l'

def paragraph(parts):
 chinese=paragraph_align(' '.join(parts))=='just'
 stop='。' if chinese else '.'
 return ('' if chinese else ' ').join(t.strip()+('' if t.strip().endswith(tuple('，。！？；：、,.!?;:')) else stop) for t in parts)

def line_count(d,text,width,size):
 used=0
 count=1
 for word in re.findall(r'[a-zA-Z0-9]+(?:[.,][0-9]+)*|.',text):
  length=text_width(d,word,size,False)
  require(length<=width,'超限，请精简长词或换版')
  if used+length>width:
   used=0
   count+=1
  if used or not word.isspace():used+=length
 return count

def lead_rows(d):
 parts=d['description']
 return max(len(parts),line_count(d,paragraph(parts),family.span(d),16))

def raw_boxes(d):
 # name, text, left, top, width, height, px, bold, color, align
 lines,sz=title(d,'header')
 for i,line in enumerate(lines):yield '页标题'+('续' if i else ''),line,50,45+34*i,910,34,sz,1,BASE['ink'],'l'
 yield '页脚',d['source'],50,681,940,24,12,0,BASE['subtle'],'l'
 yield '页码',d.get('page','01'),1180,681,50,24,14,0,BASE['subtle'],'r'
 lines,sz=title(d,'name')
 adaptive=bool(d.get('family'))
 width=family.span(d) if adaptive else 298
 top,lead,start,_=family.flow(d,len(lines)) if adaptive else (175,328 if len(lines)>1 else 289,0,0)
 yield '标签',d['tag'],150,top,tag_width(d),32,12,1,BASE['paper'],'ctr'
 yield '产品名称','\n'.join(lines),150,top+48 if adaptive else 218,width,48*len(lines),sz,1,BASE['accent'],'l'
 if adaptive:yield from family.extra(d,start)
 if d.get('businessNote'):
  _,up,pw,ph=photo_slot(d)
  w,h=d['window'][2:] if d.get('window') else d.get('_photoSize',(pw,ph))
  caption=round(up+(ph+min(ph,pw*h/w))/2)+16
  note=d['businessNote']
  color=BASE['muted' if d.get('noteRole')=='decision' else 'subtle']
  yield '业务说明0',note[0],family.MEDIA_LEFT,caption,family.MEDIA_WIDTH,20,13,1,BASE['ink'],'l'
  yield '业务说明正文',paragraph(note[1:]),family.MEDIA_LEFT,caption+28,432,40,13,0,color,'l'
 if adaptive:
  yield '导语正文',paragraph(d['description']),150,lead,width,24*lead_rows(d),16,0,BASE['ink'],'l'
 else:
  for i,v in enumerate(d['description']):yield '导语'+str(i+1),v,150,lead+24*i,width,24,15,0,BASE['ink'],'l'
 for i,(val,label) in enumerate(d['features']):
  if family.special(d):
   yield from family.line(d,i,val,label,card(d,i)[1])
   continue
  if d.get('variant')=='cards':
   x,y,w=card(d,i)
   if val.startswith('@'):
    yield '特性'+str(i),label,x+(48 if adaptive else 47),y,w-(52 if adaptive else 51),48,12,int(len(d['features'])==4),BASE['ink'],'l'
   else:
    if adaptive and w>=280:
      sizes=[metric_width(d,value) for value,_ in d["features"]]
      lead=8*int((max(sizes)+11)//8)
      yield "数值"+str(i),val,x+16,y,lead,48,16,1,BASE['accent'],"l"
      yield "参数"+str(i),label,x+32+lead,y,w-lead-48,48,14,0,BASE['muted'],"l"
      continue
    if w==298:
     width=round(measure(val,16))+6
     if d.get('family')=='D':
      widths=[round(measure(value,16))+6 for value,_ in d['features']]
      if max(widths)-min(widths)<=24:width=max(widths)
     yield '数值'+str(i),val,x+14,y,width,48,16,1,BASE['accent'],'l'
     yield '参数'+str(i),label,x+24+width,y,260-width,48,12,0,BASE['muted'],'l'
     continue
    if adaptive:
     # Align each stack of values and captions to a common pair of axes.
     if any(v.startswith('@') for v,_ in d['features']):
      yield '数值'+str(i),val,x,y,48,48,16,1,BASE['accent'],'ctr'
      yield '参数'+str(i),label,x+48,y,w-56,48,12,0,BASE['ink'],'l'
     else:
      longest=max(metric_width(d,v) for v,_ in d['features'][i%2::2])
      lead=8*int((longest+11)//8)
      yield '数值'+str(i),val,x+16,y,lead,48,16,1,BASE['accent'],'l'
      yield '参数'+str(i),label,x+24+lead,y,w-32-lead,48,12,0,BASE['ink'],'l'
     continue
    lead=max(44,round(measure(val,16))+14)
    yield '数值'+str(i),val,x,y,lead,48,16,1,BASE['accent'],'ctr'
    yield '参数'+str(i),label,x+lead+2,y,w-lead-7,48,12,0,BASE['ink'],'l'
   continue
  x,y=150+153*(i%2),399+58*(i//2)
  yield '数值'+str(i+1),val,x+1,y,44,48,16 if len(val)<=3 else 14,1,BASE['accent'],'ctr'
  yield '参数'+str(i+1),label,x+47,y,98,48,12,0,BASE['ink'],'l'
INDEX=json.loads((assets.parent/'references/icon-index.json').read_text('utf8'))
def icon_id(label):
 return INDEX.get(''.join(label.split()),{}).get('id')

def icon_asset(idx,ext):
 return assets/('uta' if idx.isdigit() else 'lucide')/f'{idx}.{ext}'

def icon_key(d,i):
 val,label=d['features'][i]
 if val=='@semantic':return icon_id(label)
 if val.startswith('@'):return val[1:]
 if (val,label)==('C5','防腐等级') and any(v in ('@0','@1','@2','@4','@5') for v,_ in d['features']):return '3'

def boxes(d):
 for item in raw_boxes(d):
  name=item[0]
  if name.startswith('数值') and item[1]=='C5' and icon_key(d,int(name[2:]))=='3':continue
  if name in ('导语正文','业务说明正文'):
   item=(*item[:-1],paragraph_align(item[1]))
  check_text(name,item[8])
  yield item

def latin_face(d):
 return 'Barlow' if d.get('fontMode')=='brand' else 'Arial'

def photo_slot(d):
 if d.get('family'):
  return family.MEDIA_LEFT,168,family.MEDIA_WIDTH,376
 return 517,198,713,401

def photo_left(d,w):
 left,_,pw,_=photo_slot(d)
 return left if d.get('family') else left+(pw-w)/2

def ppt(d,img):
 left,up,pw,ph=photo_slot(d)
 with zipfile.ZipFile(assets/'base.pptx') as z:files={n:z.read(n) for n in z.namelist()}
 def read(k):return E.fromstring(files[k])
 def save(k,x):files[k]=E.tostring(x,encoding='UTF-8',xml_declaration=True,standalone=True)
 key='ppt/slides/slide2.xml';s=read(key);tree=s.find('.//'+P+'spTree')
 sh={o[0][0].get('name'):o for o in list(tree)[2:]}
 fills=[deepcopy(sh['特性底板'+str(k)].find(P+'spPr').find(A+kind))
        for k,kind in enumerate(('solidFill','gradFill'))]
 sh['页脚分隔线'].find(P+'spPr').find('.//'+A+'srgbClr').set('val',BASE['rule'])
 if d.get('family'):
  top=family.flow(d,len(title(d,'name')[0]))[0]
  sh['标签底色'].find(P+'spPr').find(A+'xfrm')[1].set('cx',str(tag_width(d)*9525))
  sh['标签底色'].find(P+'spPr').find(A+'xfrm')[0].set('y',str(top*9525))
 logo=sh['怡丰横标'].find(P+'spPr').find(A+'xfrm')
 logo[0].attrib.update(dict(x=str(1094*9525),y=str(46*9525)))
 logo[1].attrib.update(dict(cx=str(136*9525),cy=str(32*9525)))
 if d.get('variant')=='cards':
  for keyname in list(sh):
   if keyname.startswith('图标'):tree.remove(sh.pop(keyname))
  relpath='ppt/slides/_rels/slide2.xml.rels'
  links=read(relpath)
  for i in range(len(d['features'])):
   idx=icon_key(d,i)
   if idx is None:continue
   x,y,_=card(d,i)
   pic=deepcopy(sh['怡丰横标'])
   pic[0][0].attrib.clear()
   pic[0][0].attrib.update(dict(id=str(500+i),name='图标'+idx))
   svg=E.fromstring(icon_asset(idx,'svg').read_bytes())
   w,h=int(svg.get('width')),int(svg.get('height'))
   tr=pic.find(P+'spPr').find(A+'xfrm')
   tr[0].attrib.update(dict(x=str(round((x+24-w/2)*9525)),y=str(round((y+24-h/2)*9525))))
   tr[1].attrib.update(dict(cx=str(w*9525),cy=str(h*9525)))
   for ext,node in [('svg',pic.find('.//{*}svgBlip')),('png',pic.find('.//'+A+'blip'))]:
    rid=f'rIdIcon{i}{ext}'
    target=f'uta{idx}.{ext}'
    node.set(R+'embed',rid)
    E.SubElement(links,links[0].tag,Id=rid,Type=R[1:-1]+'/image',Target='../media/'+target)
    files['ppt/media/'+target]=icon_asset(idx,ext).read_bytes()
   tree.append(pic)
  save(relpath,links)
  if d.get('family')=='F' and not family.ruled(d):
   head=deepcopy(sh['特性底板1'])
   head[0][0].attrib.update(dict(id='510',name='表头底板'))
   tr=head.find(P+'spPr').find(A+'xfrm')
   tr[0].attrib.update(dict(x=str(150*9525),y=str((card(d,0)[1]-48)*9525)))
   tr[1].attrib.update(dict(cx=str(family.span(d)*9525),cy=str(48*9525)))
   tree.append(head)
 for n,o in sh.items():
  if n.startswith('特性底板') and family.ruled(d):
   tree.remove(o)
   i=int(n[-1])
   if i<len(d['features']):
    x,y,w=card(d,i)
    line=deepcopy(sh['页脚分隔线'])
    line[0][0].clear()
    line[0][0].attrib.update(dict(id=str(510+i),name='表格分隔线'+str(i)))
    tr=line.find(P+'spPr').find(A+'xfrm')
    tr[0].attrib.update(dict(x=str(x*9525),y=str(y*9525)))
    tr[1].set('cx',str(w*9525))
    tree.append(line)
   continue
  if n.startswith('特性底板'):
   sp=o.find(P+'spPr')
   old=next(t for t in sp if t.tag in (A+'solidFill',A+'gradFill'))
   sp.replace(old,deepcopy(fills[card_accent(d,int(n[-1]))]))
  if n=='优塔':
   o[0][0].set('name','产品主图')
   rel=o.find('.//'+A+'blip').get(R+'embed')
   tr=o.find(P+'spPr').find(A+'xfrm')
   w,h=Image.open(io.BytesIO(img)).size;scale=min(pw/w,ph/h);w*=scale;h*=scale
   if d.get('variant')=='cards':
    g=o.find(P+'spPr').find(A+'prstGeom')
    g.clear()
    g.set('prst','roundRect')
    E.SubElement(E.SubElement(g,A+'avLst'),A+'gd',name='adj',fmla='val 1496')
   if d.get('window'):
    a,b,c,h0=d['window']
    W,H=Image.open(io.BytesIO(img)).size
    bf=o.find(P+'blipFill')
    sr=bf.find(A+'srcRect')
    if sr is None:
     sr=E.Element(A+'srcRect');bf.insert(1,sr)
    for side,num in zip('ltrb',[a/W,b/H,1-(a+c)/W,1-(b+h0)/H]):sr.set(side,str(round(num*100000)))
    h=min(ph,pw*h0/c);w=c*h/h0
   tr[0].attrib.update(dict(x=str(round((photo_left(d,w))*9525)),y=str(round((up+(ph-h)/2)*9525))))
   tr[1].attrib.update(dict(cx=str(round(w*9525)),cy=str(round(h*9525))))
  elif d.get('variant')=='cards' and n.startswith('特性底板'):
   index=int(n[-1])
   if index>=len(d['features']):
    tree.remove(o)
    continue
   x,y,w=card(d,index)
   tr=o.find(P+'spPr').find(A+'xfrm')
   tr[0].attrib.update(dict(x=str(x*9525),y=str(y*9525)))
   tr[1].attrib.update(dict(cx=str(w*9525),cy=str(card_height(d)*9525)))
  elif not (n.startswith('特性底板') or n in ['标签底色','怡丰横标','页脚分隔线']):tree.remove(o)
 if d.get('tagStyle','gradient')=='gradient':
  sp=sh['标签底色'].find(P+'spPr')
  grad=E.Element(A+'gradFill',rotWithShape='1')
  stops=E.SubElement(grad,A+'gsLst')
  for pos,color in [('0',BASE['accent']),('100000',STYLE['pillEnd'][1:])]:
   E.SubElement(E.SubElement(stops,A+'gs',pos=pos),A+'srgbClr',val=color)
  E.SubElement(grad,A+'lin',ang='5400000',scaled='0')
  sp.replace(sp.find(A+'solidFill'),grad)
 for idx,(n,v,x,y,w,h,size,bold,col,align) in enumerate(boxes(d),101):
  o=deepcopy(sh['产品名称' if n.startswith('产品名称') else '页标题']);tree.append(o)
  o[0][0].clear();o[0][0].attrib.update(dict(id=str(idx),name=n))
  tr=o.find(P+'spPr').find(A+'xfrm')
  for item,atts in zip(tr,[{'x':x,'y':y},{'cx':w,'cy':h}]):item.attrib.update({k:str(round(q*9525)) for k,q in atts.items()})
  tb=o.find(P+'txBody');para=tb.find(A+'p');r=para.find(A+'r');rp=r.find(A+'rPr')
  tb.find(A+'lstStyle').clear();para.find(A+'pPr').clear();para.find(A+'pPr').set('algn',align)
  rp.attrib.update(dict(sz=str(size*75),b=str(bold),spc='0'))
  if not n.startswith('产品名称'):rp.find(A+'solidFill')[0].set('val',col)
  r.find(A+'t').text=v.split('\n')[0]
  runs=metric_runs(d,n,v)
  if runs:
   prev=None
   for text,px,weight in runs:
    node=r if prev is None else deepcopy(r)
    if prev is not None:prev.addnext(node)
    node.find(A+'t').text=text
    node.find(A+'rPr').attrib.update(dict(sz=str(px*75),b=str(weight)))
    prev=node
  if n in ('导语正文','业务说明正文'):
   bp=tb.find(A+'bodyPr')
   bp.attrib.update(dict(wrap='square',anchor='t',lIns='0',rIns='0',tIns='0',bIns='0'))
   for child in list(bp):
    if child.tag in (A+'noAutofit',A+'normAutofit',A+'spAutoFit'):bp.remove(child)
   E.SubElement(bp,A+'noAutofit')
   pp=para.find(A+'pPr')
   for tag,value in [('lnSpc',1800 if size==16 else 1500),('spcBef',0),('spcAft',0)]:
    E.SubElement(E.SubElement(pp,A+tag),A+'spcPts',val=str(value))
  if n=='产品名称':
   bp=tb.find(A+'bodyPr');bp.set('wrap','square');bp.set('anchor','t')
   pp=para.find(A+'pPr');pp.set('latinLnBrk','0');pp.set('eaLnBrk','1')
   E.SubElement(E.SubElement(pp,A+'lnSpc'),A+'spcPts',val='3600')
   if '\n' in v:
    br=E.Element(A+'br');r.addnext(br);nxt=deepcopy(r);br.addnext(nxt);nxt.find(A+'t').text=v.split('\n')[1]
 audit_colors((c.get('val') for c in s.iter(A+'srgbClr')),'ppt')
 save(key,s)
 for k in ['ppt/presentation.xml','ppt/_rels/presentation.xml.rels','ppt/slides/_rels/slide2.xml.rels','[Content_Types].xml']:
  e=read(k)
  if k=='ppt/presentation.xml':
   sl=e.find(P+'sldIdLst');sl.remove(sl[0])
  elif k=='[Content_Types].xml':
   for u in list(e):
    if u.get('PartName','') in ['/ppt/slides/slide1.xml','/ppt/notesSlides/notesSlide1.xml']:e.remove(u)
  else:
   for u in list(e):
    if u.get('Target')=='slides/slide1.xml':e.remove(u)
    elif k.startswith('ppt/slides/') and u.get('Type').endswith('/image'):
     if u.get('Id')==rel:
      if img.startswith(b'\xff\xd8'):
       u.set('Target','../media/product.jpg')
      files[posixpath.normpath('ppt/slides/'+u.get('Target'))]=img
     elif u.get('Id') not in {val for el in s.iter() for val in el.attrib.values()}:e.remove(u)
  save(k,e)
 if img.startswith(b'\xff\xd8'):
  ct=read('[Content_Types].xml')
  if not any(x.get('Extension')=='jpg' for x in ct):
   E.SubElement(ct,'{http://schemas.openxmlformats.org/package/2006/content-types}Default',Extension='jpg',ContentType='image/jpeg')
  save('[Content_Types].xml',ct)
 for k in list(files):
  if re.search('/(slide|notesSlide)1[.]xml',k) or k.startswith('docProps/thumbnail'):del files[k]
 k='_rels/.rels';e=read(k)
 for u in list(e):
  if 'thumbnail' in u.get('Type'):e.remove(u)
 save(k,e)
 refs={r.get('Target','').split('/')[-1] for k in files if k.endswith('.rels') for r in read(k)}
 for k in list(files):
  if k.startswith('ppt/media/') and k.split('/')[-1] not in refs:del files[k]
 if 'docProps/app.xml' in files:
  e=read('docProps/app.xml')
  for u in list(e):
   if E.QName(u).localname in ['HeadingPairs','TitlesOfParts']:e.remove(u)
   elif E.QName(u).localname in ['Slides','Notes']:u.text='1'
  save('docProps/app.xml',e)
 for k in list(files):
  if k.startswith(('ppt/slides/slide','ppt/theme/theme')) and k.endswith('.xml'):
   root=read(k)
   for tag,face in [('latin',latin_face(d)),('ea','Microsoft YaHei')]:
    for node in root.iter(A+tag):node.set('typeface',face)
   for node in root.iter(A+'font'):
    if node.get('script')=='Hans':node.set('typeface','Microsoft YaHei')
   save(k,root)
 out=io.BytesIO()
 with zipfile.ZipFile(out,'w',8) as z:
  for k,v in files.items():z.writestr(k,v)
 return out.getvalue()
def web(d,img):
 left,up,pw,ph=photo_slot(d)
 b64=lambda x:base64.b64encode(x).decode()
 parts=['''<!doctype html><html lang="zh-CN"><meta charset="utf-8"><title>怡丰产品介绍</title><style>
 body{margin:0;background:#16181d;overflow:hidden;font-family:__WESTERN__,"Microsoft YaHei","Noto Sans SC",sans-serif}
 main{--logo-color:#002FA7;position:absolute;top:50%;left:50%;width:1280px;height:720px;transform:translate(-50%,-50%) scale(var(--s));background:radial-gradient(ellipse 490px 475px at 97% -4%,#f1f5ff 20%,transparent 96%),radial-gradient(ellipse 470px 360px at 0% 106%,#eafafa 12%,transparent),white}
 p,img,i{position:absolute;margin:0;white-space:pre;object-fit:contain}
 </style><main><i style="top:670px;left:50px;width:1180px;height:1px;background:#ddd"></i><i style="left:150px;top:175px;width:120px;height:32px;background:#002fa7;border-radius:16px"></i>''']
 if d.get('tagStyle','gradient')=='gradient':
  parts[0]=parts[0].replace('background:#002fa7;', 'background:linear-gradient(180deg,#002FA7,'+STYLE['pillEnd']+');')
 if d.get('family'):
  top=family.flow(d,len(title(d,'name')[0]))[0]
  parts[0]=parts[0].replace('top:175px',f'top:{top}px').replace('width:120px;',f'width:{tag_width(d)}px;')
 parts[0]=parts[0].replace('#ddd','#'+BASE['rule']).replace('#16181d','#'+BASE['ink']).replace('#f1f5ff',STYLE['webWash'][0]).replace('#eafafa',STYLE['webWash'][1]).replace('#002FA7','#'+BASE['accent']).replace('#002fa7','#'+BASE['accent'])
 logo=(assets/'logo.svg').read_text('utf-8-sig').replace('fill="#002FA7"','fill="currentColor"')
 parts.append(logo.replace('<svg ', '<svg role="img" aria-label="怡丰 YeeFung" style="position:absolute;left:1094px;top:46px;width:136px;height:32px;color:var(--logo-color);z-index:2" ',1))
 parts.append('<img alt="产品主图" style="left:517px;top:198px;width:713px;height:401px" src="data:image/png;base64,'+b64(img)+'">')
 if d.get('variant')=='cards':
  if img.startswith(b'\xff\xd8'):parts[-1]=parts[-1].replace('image/png','image/jpeg')
  w,h=Image.open(io.BytesIO(img)).size
  scale=min(pw/w,ph/h)
  w*=scale;h*=scale
  parts[-1]=parts[-1].replace('left:517px;top:198px;width:713px;height:401px',f'left:{photo_left(d,w)}px;top:{up+(ph-h)/2}px;width:{w}px;height:{h}px;border-radius:{min(w,h)*0.01496}px')
 if d.get('window'):
  a,b,c,h0=d['window']
  z=min(ph/h0,pw/c)
  W,H=Image.open(io.BytesIO(img)).size
  src=parts[-1].split('src="')[1].split('"')[0]
  parts[-1]=f'<div style="position:absolute;overflow:hidden;left:{photo_left(d,c*z)}px;top:{up+(ph-h0*z)/2}px;width:{c*z}px;height:{h0*z}px;border-radius:6px"><img alt="产品主图" style="left:{-a*z}px;top:{-b*z}px;width:{W*z}px;height:{H*z}px" src="{src}"></div>'
 for i in range(len(d["features"])):
  xx,yy,ww=card(d,i)
  if family.ruled(d):
   parts.append(f'<i style="left:{xx}px;top:{yy}px;width:{ww}px;height:1px;background:#{BASE["rule"]}"></i>')
   continue
  bg='linear-gradient(90deg,{},{} 43%,{})'.format(*STYLE['stripe']) if card_accent(d,i) else STYLE['card']
  bg=bg.lower()
  if d.get('family')=='F' and i==0:
   stripe='linear-gradient(90deg,{},{} 43%,{})'.format(*STYLE['stripe']).lower()
   parts.append(f'<i style="left:{xx}px;top:{yy-48}px;width:{ww}px;height:48px;background:{stripe};border-radius:4px"></i>')
  parts.append(f'<i style="left:{xx}px;top:{yy}px;width:{ww}px;height:{card_height(d)}px;background:{bg};border-radius:4px"></i>')
  if d.get('variant')=='cards' and (idx:=icon_key(d,i)) is not None:
   icon=b64(icon_asset(idx,'svg').read_bytes())
   parts.append(f'<img alt="" style="left:{xx+24}px;top:{yy+24}px;transform:translate(-50%,-50%)" src="data:image/svg+xml;base64,{icon}">')
 for n,v,x,y,w,h,size,bold,col,align in boxes(d):
  align={'just':'justify','l':'left','r':'right','ctr':'center'}[align]
  extra='background:linear-gradient(#'+BASE['accent']+','+STYLE['titleEnd']+');background-clip:text;color:transparent' if n.startswith('产品名称') else ''
  if n in ('导语正文','业务说明正文'):extra+=f';white-space:normal;text-align-last:left;line-break:strict;line-height:{24 if size==16 else 20}px'
  if n=='产品名称':extra+=';line-height:48px;white-space:pre-wrap;word-break:normal'
  runs=metric_runs(d,n,v)
  content=''.join(f'<span style="font-size:{px}px;font-weight:{700 if b else 400}">{html.escape(t)}</span>' for t,px,b in runs) if runs else html.escape(v)
  parts.append(f'<p style="left:{x}px;top:{y}px;width:{w}px;line-height:{h}px;font-size:{size}px;font-weight:{700 if bold else 400};color:#{col};text-align:{align};{extra}">{content}</p>')
 audit_colors(re.findall(r'#([0-9a-fA-F]{6})\b',''.join(parts)),'web')
 if d.get('language')=='en':
  parts[0]=parts[0].replace('lang="zh-CN"','lang="en"').replace('怡丰产品介绍',html.escape(d['name'])+' | Product Overview')
 return ''.join(parts).replace('__WESTERN__','Arial' if d.get('fontMode')=='office' else 'Barlow,Arial',1)+"""</main><script>function fit(){document.body.style.setProperty('--s',Math.min(innerWidth/1280,innerHeight/720))}fit();onresize=fit;onkeydown=e=>{if(e.key==='f')document.fullscreenElement?document.exitFullscreen():document.documentElement.requestFullscreen()}</script></html>"""
from copy_review import review
def preflight(d,folder):
 def result(state,reason,ok=False):
  return dict(state=state,reason=reason,generate=ok)
 def missing(key):return result('缺失状态','请补齐 '+key)
 if not isinstance(d,dict):return missing('版式数据对象')
 for k in ('layout','name','header','source','tag','image'):
  if not isinstance(d.get(k),str) or not d[k].strip():return missing(k)
 if d['layout']!='YF-PRODUCT-01':return result('输入错误','请更换适用版式')
 limits=[('tag',d['tag'],8),('source',d['source'],52)]
 for k,count in [('description',2),('features',6)]:
  rows=d.get(k)
  if k=='features' and isinstance(rows,list) and len(rows)<count:
   return result('需核对选版','当前为六格版。若资料完整，请按用途换版，不必补足六项；若原表有六项，请核对漏录。')
  if not isinstance(rows,list) or len(rows)<count:return missing(f'{k} 需要 {count} 项')
  if len(rows)>count:return result('超限处理',f'{k} 超过 {count} 项，请拆页或换版')
  for i,row in enumerate(rows,1):
   key=f'{k}[{i}]'
   if k=='description':row=[row]
   if not isinstance(row,list) or len(row)<(2 if k=='features' else 1) or any(not isinstance(x,str) or not x.strip() for x in row):return missing(key)
   if len(row)>2:return result('超限处理',key+' 只允许数值和说明')
   limits.extend((key,x,n) for x,n in zip(row,[19] if k=='description' else [3,8]))
 image=folder/d['image']
 if not image.is_file():return missing('image 图片文件')
 try:
  with Image.open(image) as im:
   require(im.format=='PNG','图片必须是 PNG')
   iw,ih=im.size
   im.verify()
 except (OSError,ValueError,SyntaxError) as e:return result('输入错误','请更换有效 PNG '+str(e))
 edge=[]
 scale=min(713/iw,401/ih)
 if scale>1:edge.append('主图需放大 %.2f 倍，检查清晰度或换高清图'%scale)
 if min(iw*scale/713,ih*scale/401)<.5:edge.append('主图单向占位不足一半，复核留白或换版')
 for key,v,n in limits:
  w=sum(1 if unicodedata.east_asian_width(c) in ('F','W') else .5 for c in v)
  if w>n or (n==3 and len(v)>5) or (n==8 and key.startswith('features') and measure(v,12)>99):return result('超限处理',key+' 过宽，请精简或换版')
  if w==n or (n==3 and len(v)==5):edge.append(key)
 for key in ('header','name'):
  try:lines,size=title(d,key)
  except ValueError as e:return result('超限处理',key+' '+str(e))
  if len(lines)==2:edge.append(key+' '+' / '.join(lines))
 try:check(d)
 except ValueError as e:return result('输入错误',str(e))
 for field,text,x,y,width,h,px,*_ in boxes(d):
  if field.startswith(('导语','数值','标签','页脚')) and measure(text,px)>width:
   return result('超限处理',field+' 字形测宽超过文本框，请缩短表述或换版')
 return result('极限状态','请复核 '+', '.join(edge),True) if edge else result('正常状态','容量初检通过',True)

def main(path):
 f=Path(path);d=json.loads(f.read_text('utf-8-sig'))
 if d.get('variant')=='cards':
  from product_cards import generate
  return generate(d,f.parent)
 report=preflight(d,f.parent)
 (f.parent/'fit-report.json').write_text(json.dumps(report,ensure_ascii=False,indent=2),'utf8')
 require(report['generate'],report['reason'])
 audit=review(d);(f.parent/'copy-review.json').write_text(json.dumps(audit,ensure_ascii=False,indent=2),'utf8');check(d);img=(f.parent/d['image']).read_bytes()
 with Image.open(io.BytesIO(img)) as im:
  require(im.format=='PNG','图片必须是 PNG');size=im.size;im.verify()
 px=ppt(d,img);hx=web(d,img)
 (f.parent/'result.pptx').write_bytes(px);(f.parent/'result.html').write_text(hx,'utf8')
 (f.parent/'checks.json').write_text(json.dumps(dict(typography=audit,layout=d['layout'],imageSize=size,features=6,textBoxes=len(list(boxes(d))),header=title(d,'header'),name=title(d,'name'),measurement='Noto Sans SC' if font(24) else '估算，需复核',status='结构和容量初检通过，需实测'),ensure_ascii=False),'utf8')
if __name__=='__main__':main(sys.argv[1])
