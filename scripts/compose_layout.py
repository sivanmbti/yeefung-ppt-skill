from pathlib import Path
from zipfile import ZipFile
from lxml import etree as E
import os,re,tempfile
import art_direction as art
import photo_match
def apply_titles(path,pages,blocks,roles):
 path=Path(path)

 found=set()
 with tempfile.TemporaryDirectory(dir=path.parent) as td:
  new=Path(td)/path.name
  with ZipFile(path) as src,ZipFile(new,'w') as dst:
   # PowerPoint re-rasterizes SVG previews. Restore only the named logo's fallback.
   import posixpath
   fallback=set()
   with ZipFile(Path(__file__).resolve().parents[1]/'templates/sales.pptx') as master:
    original=master.read('ppt/media/image1.png')
   for num in pages:
    sheet=E.fromstring(src.read(f'ppt/slides/slide{num}.xml'))
    rel={r.get('Id'):posixpath.normpath(posixpath.join('ppt/slides',r.get('Target'))).lstrip('/')
         for r in E.fromstring(src.read(f'ppt/slides/_rels/slide{num}.xml.rels'))}
    for pic in sheet.findall('.//{*}pic'):
     if pic.find('./{*}nvPicPr/{*}cNvPr[@name="怡丰横标"]') is not None:
      for attr,key in pic.find('./{*}blipFill/{*}blip').attrib.items():
       if attr.endswith('}embed') and rel[key].endswith('.png'):fallback.add(rel[key])
   for part in src.infolist():
    data=original if part.filename in fallback else src.read(part)
    m=re.fullmatch(r'ppt/slides/slide(\d+)\.xml',part.filename)
    if m and (i:=int(m[1])) in pages:
     root=E.fromstring(data)
     if roles[i-1]=='S04-wide':
      from portable_layout import insert_table
      block=blocks[i-1]
      insert_table(root.find('.//{*}spTree'),[block['columns']]+block['items'])
     # PowerPoint can omit a size identical to its inherited text default.
     for shape in root.findall('.//{*}sp'):
      tag=shape.find('./{*}nvSpPr/{*}cNvPr')
      if tag is None:continue
      match=re.fullmatch(r'YF-text-(\d+)-(\d+)',tag.get('name',''))
      if match:
       for run in shape.findall('./{*}txBody/{*}p/{*}r/{*}rPr'):
        if 'sz' not in run.attrib:run.set('sz',match[1])
     if blocks[i-1].get('lines'):
      from open_canvas import insert_lines
      insert_lines(root,blocks[i-1]['lines'])
     for f in root.findall('.//{*}r/{*}rPr'):
      if int(f.get('sz',0))<2300: continue
      for fill in list(f):
       if E.QName(fill).localname not in ('solidFill','gradFill'):continue
       c=fill.find('.//{*}srgbClr')
       if c is None or c.get('val')!='002FA7':continue
       f.set('sz','3000')
       f.replace(fill,E.fromstring(b'<a:gradFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:gsLst><a:gs pos="0"><a:srgbClr val="002FA7"/></a:gs><a:gs pos="100000"><a:srgbClr val="5284E1"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill>'))
       found.add(i)
     data=E.tostring(root,encoding='UTF-8',xml_declaration=True,standalone=True)
    dst.writestr(part,data)
  if found!=pages:raise ValueError(f'重点标题未完整写入，需核对页码 {sorted(found^pages)}')
  import time
  for delay in (.1,.25,.5,1,2,None):
      try:
          os.replace(new,path)
          break
      except PermissionError as err:
          if delay is None or getattr(err,'winerror',0) not in (5,32):raise
          time.sleep(delay)


import sys,json,base64
from PIL import Image
def line_width(text,size):
 # Routing estimate only. PowerPoint measures actual glyph bounds.
 import unicodedata
 return size*max((sum(1 if unicodedata.east_asian_width(c) in ('W','F') else .56 for c in line) for line in text.splitlines()),default=0)

def image_options(k,dimensions):
 # Physical frame coverage after proportional fitting. No subject cropping.
 w,h=dimensions
 ratio=w/h
 rows=k.get('items',[])
 def unused(width,height):
  relative=ratio*height/width
  return round(6*(1-min(relative,1/relative)))
 options={'side':unused(636,358)}
 if ratio<=1.18:
  options['portrait']=unused(480,500)-2
 if not rows and ratio>=1.65:
  options['wide']=unused(1180,385)-1
  # Keep the entire title and lead outside the photograph.
  if (k.get('purpose')=='scene' and w>=1180 and h>=430 and ratio>=2.05
      and all(len(k[f].splitlines())==1 and line_width(k[f],size)<=1140
              for f,size in [('title',40),('lead',16)])):
   options['panorama']=-4+unused(1180,430)
 return options

def text_candidates(k,rows):
 # Only reinterpret geometry. Parallel columns need an explicit peer relationship.
 choices={'focus':0}
 purpose=k.get('purpose')
 if len(rows)==1:
  choices['statement']=-6 if purpose=='decision' else 2
 elif len(rows)==2:
  choices['two-points']=-2 if purpose in ('action','evidence') else 5
  if k.get('relation')=='parallel':
   choices['pair-columns']=-4
 else:
  choices['parallel']=0
  choices['key-rows']=-3 if purpose in ('action','evidence') else 4
  # Explicit narrative intent only. Never impose hierarchy on peer groups.
  if not k.get('relation') and not k.get('lead') and len(rows)==3:
   if (purpose=='decision' and wrap_estimate(k['title'],40,480)==1 and
       all(wrap_estimate(a,20,480)==1 and wrap_estimate(b,24,480)==1 for a,b in rows)):
    choices['decision-brief']=-12
   if (purpose=='outcomes' and wrap_estimate(rows[0][0],20,260)==1
       and wrap_estimate(rows[0][1],20,780)<=2
       and all(wrap_estimate(a,24,480)==1 and wrap_estimate(b,20,500)<=3 for a,b in rows[1:])):
    choices['action-pair']=-12
 return choices

def wrap_estimate(value,size,width):
 import math
 return sum(max(1,math.ceil(line_width(t,size)/width)) for t in value.splitlines())

def fit_cost(role,k):
 rows=k.get('items',[])
 width={'G18':430,'focus':490,'side':445,'portrait':570,'S04':380,'parallel':1100,'statement':1000,'pair-columns':1060,'key-rows':1060,'two-points':1060}.get(role)
 cost=0
 if width and (line_width(k['title'],40)>width or '\n' in k['title']):
  cost+=16
 if width:
  lead_lines=sum(max(1,int((line_width(t,16)+width-1)//width)) for t in k['lead'].splitlines())
  if lead_lines>2:cost+=8
 limits={'statement':(1000,1000,4),'pair-columns':(498,498,4),
         'key-rows':(280,740,3),'two-points':(1060,960,3)}
 if role in limits:
  title_w,body_w,max_lines=limits[role]
  lengths=[wrap_estimate(b,16,body_w) for a,b in rows]
  if any(wrap_estimate(a,20,title_w)>1 for a,b in rows):cost+=12
  if max(lengths)>max_lines:cost+=16
  if role=='pair-columns' and max(lengths)-min(lengths)>1:cost+=8
  if role=='key-rows' and max(lengths)==1 and k.get('purpose')=='briefing':cost+=3
 if role in ('focus','parallel','side','portrait'):
  col={'focus':530,'parallel':335,'side':440,'portrait':570}[role]
  widths=[line_width(b,16) for a,b in rows]
  if any(line_width(a,20)>col for a,b in rows):cost+=10
  if any(w>col*3 for w in widths):cost+=10
  if role=='parallel' and widths:
   if max(widths)<=col and max(widths)-min(widths)<col*.6:cost-=2
   if max(widths)-min(widths)>col:cost+=4
 return cost

def narrative(k):
 purpose=k.get('purpose')
 if purpose=='outcomes':return 'action'
 if purpose in ('decision','briefing','scene','detail','trend','evidence','action'):
  return purpose
 if 'branches' in k or k.get('relation')=='sequence':return 'action'
 if k.get('relation') in ('hierarchy','timeline'):return 'detail'
 if 'columns' in k or 'chart' in k:return 'evidence'
 if k.get('photos'):return 'detail'
 return 'neutral'

def continuing(blocks,i):
 if not 0<i<len(blocks):return False
 group=blocks[i].get('sequenceGroup')
 return bool(group and blocks[i-1].get('sequenceGroup')==group)

def stable_run(blocks,i):
 return comparing(blocks,i) or continuing(blocks,i)

def coordinate_steps(blocks,choices,shared):
 # Keep a flow's reading direction even if its last page has fewer steps.
 start=0
 for stop in range(1,len(blocks)+1):
  if stop<len(blocks) and continuing(blocks,stop):continue
  if stop-start>1:
   run=blocks[start:stop]
   indices=range(start,stop)
   common=set.intersection(*(set(choices[j]) for j in indices))
   counts=[len(b['items']) for b in run]
   pitch=min(112,360//max(counts))
   first=284+(360-pitch*max(counts))//2
   allow_grid=all(wrap_estimate(a,18,250)*26<=pitch and
                  wrap_estimate(t,16,708)*24<=pitch for b in run for a,t in b['items'])
   if allow_grid:
    for b in run:b['_stepGrid']=(first,pitch)
   if common and not any(comparing(blocks,j) for j in range(start,min(stop+1,len(blocks)))):
    shared.update(range(start+1,stop))
    for j in indices:
     choices[j]={v:c for v,c in choices[j].items() if v in common}
     if allow_grid and min(counts)!=max(counts) and 'steps-rows' in choices[j]:
      choices[j]['steps-rows']-=6
  start=stop

def sequence_plan(blocks,choices,shared):
 # Retain two previous layouts per state. Reconstruct only the winning route.
 costs={(None,None):0}
 links=[]
 intent=[narrative(b) for b in blocks]
 load=[reading_load(b) for b in blocks]
 beats=art.direction(blocks,intent,load,comparing)
 styles=[{v:art.composition(v,b) for v in opts} for b,opts in zip(blocks,choices)]
 right={'side','portrait','G18','S01','S04'}
 for i,options in enumerate(choices):
  next_cost={}
  back={}
  for state,base in costs.items():
   older,prev=state
   for v,local in options.items():
    if i in shared and prev!=v:continue
    score=base+local+art.cost(beats,i,styles[i][v],styles[i-1][prev] if prev else None,
                              styles[i-2][older] if older else None)
    if prev and stable_run(blocks,i):
     if prev!=v:score+=5 if family(prev)==family(v) else 12
     elif v.startswith('canvas:') and blocks[i]['canvas'][v[7:]]!=blocks[i-1]['canvas'][v[7:]]:score+=5
    elif prev:
     same=family(prev)==family(v)
     change=intent[i]!=intent[i-1] and 'neutral' not in intent[i-1:i+1]
     if same:
      score+=3 if change else 1
      if min(load[i-1],load[i])>=100:score+=2
     elif family(prev) in right and family(v) in right:score+=1
     if older and not stable_run(blocks,i-1) and family(older)==family(v):
      if same:score+=4
      elif not change and intent[i-2]==intent[i]:score+=3
    key=(prev,v)
    if key not in next_cost or score<next_cost[key]:
     next_cost[key]=score
     back[key]=state
  if not next_cost:raise ValueError(f'第{i+1}页无兼容构图，请核对内容关系')
  links.append(back)
  costs=next_cost
 state=min(costs,key=costs.get)
 route=[]
 for back in reversed(links):
  route.append(state[1])
  state=back[state]
 return route[::-1]

def relation_options(k,items):
 relation=k['relation']
 if k.get('photos') or any(key in k for key in ('columns','branches','features','canvas')):
  raise ValueError('关系页仅接收文字要点；图片和表格另页保留')
 if relation=='sequence':
  from sequence_pages import compact_role
  if type(k.get('startAt',1)) is not int or not 1<=k.get('startAt',1)<=100-len(items):
   raise ValueError('流程起始序号必须为正整数，末项不超过 99')
  compact=compact_role(k,wrap_estimate)
  if compact and (len(items)>5 or 'stages' in k):
   return {compact:0}
 if not 2<=len(items)<=5 or not all(isinstance(row,(list,tuple)) and len(row)==2 and
       all(isinstance(t,str) and (t.strip() or (relation=='sequence' and n==1 and t==''))
           for n,t in enumerate(row)) for row in items):
  raise ValueError('每页需 2 至 5 组完整名称和说明，超限请沿业务边界续页')
 if relation=='hierarchy':
  if not isinstance(k.get('parent'),str) or not k['parent'].strip():
   raise ValueError('层级页需要有依据的上级名称')
  return {'parent-list':0}
 if (relation=='sequence' and k.get('purpose')=='action' and not k.get('sequenceGroup')
     and not k.get('lead') and len(items)==4 and all(b and wrap_estimate(a,24,224)==1
     and wrap_estimate(b,20,680)==1 for a,b in items)):
  return {'steps-ledger':-6,'steps-rows':0}
 prefix='steps' if relation=='sequence' else 'timeline'
 options={prefix+'-rows':0}
 if relation=='sequence' and compact:
  options[compact]=-4
 if len(items)<=4:
  width=(1060-40*(len(items)-1))/len(items)
  concise=all(wrap_estimate(a,20,width)==1 and wrap_estimate(b,16,width)<=3 for a,b in items)
  options[prefix+'-across']=-3 if concise else 8
 return options

def plan(blocks,alternatives=None):
 # Keep all valid alternatives until the next page is known.
 choices=[]
 for index,k in enumerate(blocks):
  if not all(isinstance(k.get(x),str) and k[x].strip() for x in ('source','title','heading')):
   raise ValueError(f'第{index+1}页缺少来源、标题或页眉')
  lead=k.setdefault('lead','')
  if not isinstance(lead,str):raise ValueError(f'第{index+1}页导语须为文字，可省略')
  if not lead.strip():
   k['lead']=''
   if 'branches' in k:raise ValueError(f'第{index+1}页缺少共同分流入口，请用 lead 说明')
  if any(key in k for key in ('preferredCanvas','elements','lines')) and 'canvas' not in k:
   raise ValueError(f'第{index+1}页指定构图需同时提供 canvas')
  items=k.get('items',[])
  pics=k.get('photos',[])
  if not all(Path(x).is_file() for x in pics):raise ValueError(f'第{index+1}页图片不可读')
  if sum(key in k for key in ('branches','columns','features'))>1:
   raise ValueError(f'第{index+1}页分流、表格和特点不能混填')
  width=3 if 'columns' in k else 2
  if not isinstance(items,list) or any(not isinstance(r,(list,tuple)) or len(r)!=width or
        not all(isinstance(t,str) for t in r) for r in items):
   raise ValueError(f'第{index+1}页每条 items 需要 {width} 个文本字段')
  k.pop('_canvas_rank',None)
  k.pop('_flow',None)
  k.pop('_stepGrid',None)
  k.pop('_bar_peak',None)
  if 'sequenceGroup' in k:
   group=k['sequenceGroup']
   if k.get('relation')!='sequence' or not isinstance(group,str) or not group.strip():
    raise ValueError('sequenceGroup 仅用于同一流程的连续正文')
   prev=blocks[index-1] if index else {}
   if prev.get('sequenceGroup')==group:
    start=prev.get('startAt',1)+len(prev['items'])
    if 'startAt' in k and k['startAt']!=start:raise ValueError(f'第{index+1}页流程编号不连续')
    k['startAt']=start
  if 'parent' in k and k.get('relation')!='hierarchy':raise ValueError('parent 仅用于层级页')
  if 'startAt' in k and k.get('relation')!='sequence':raise ValueError('startAt 仅用于流程页')
  if 'aside' in k and 'chart' not in k:
   raise ValueError(f'第{index+1}页侧栏缺少对应图表')
  if 'chart' in k:
   from native_charts import select
   try:options={select(k):0}
   except ValueError as err:raise ValueError(f'第{index+1}页 {err}') from err
  elif k.get('relation') in ('sequence','timeline','hierarchy'):
   options=relation_options(k,items)
  elif 'canvas' in k:
   if any(key in k for key in ('columns','features','branches')): raise ValueError('结构化内容须用专用路径')
   from canvas import rank
   ranked=rank(k)
   k['_canvas_rank']={'canvas:'+name:(layer,parts) for cost,name,layer,parts in ranked}
   options={'canvas:'+name:cost for cost,name,layer,parts in ranked}
   if 'preferredCanvas' in k:
    pref=k['preferredCanvas']
    if not isinstance(pref,str) or pref not in k['canvas']:
     raise ValueError(f'第{index+1}页首选构图名称不存在')
    # Keep safe alternatives for measured overflow. A preferred layout must
    # still pass rank() and cannot override a shared comparison geometry.
    if 'canvas:'+pref in options:options={'canvas:'+pref:options['canvas:'+pref]}
  elif 'branches' in k:
   if (items or pics or not isinstance(k['branches'],list) or len(k['branches'])!=2 or
       not all(isinstance(row,list) and len(row)==3 and all(isinstance(t,str) and t.strip() for t in row) for row in k['branches'])):
    raise ValueError(f'第{index+1}页需要两组条件、行动和终点，不混填条目或图片')
   options={'fork-rows' if all(len(t)<=13 for row in k['branches'] for t in row) else 'S05-fork':0}
  elif 'columns' in k:
   if not (isinstance(k['columns'],list) and len(k['columns'])==3 and 1<=len(items)<=4 and len(pics)<=1):
    raise ValueError(f'第{index+1}页表格需要三列表头、1–4 行，最多一张图')
   options={'S04' if pics else 'S04-wide':0}
   if (k.get('purpose')=='trend' and not pics and len(items)>1 and
       all(re.fullmatch(r'\d{1,9}(?:\.\d{1,3})?',r[1]) for r in items) and
       max(float(r[1]) for r in items)>0):
    options={'bar-table':0}
  elif 'features' in k:
   if len(k['features'])!=6 or len(pics)!=1 or items:raise ValueError(f'第{index+1}页特点需要六组图标说明和一张图，不混填 items')
   options={'S01':0}
  elif len(pics)==3:
   if len(items)>3:raise ValueError(f'第{index+1}页三图最多三组图注')
   options={'G18':0}
   if k.get('relation')=='parallel':
    if len(items) not in (0,3):
     raise ValueError('三图并列须按原图顺序提供三组图注或不带图注')
    # Equal status is a semantic constraint. Do not promote the first image.
    ratios=[]
    for path in pics:
     with Image.open(path) as im:ratios.append(im.width/im.height)
    options={'triptych':0,'photo-rows':4}
    if any(line_width(b,16)>700 or line_width(a,20)>344 for a,b in items):
     options['photo-rows']-=6
    if min(ratios)<.85:options['triptych']-=1
    if not items:options={'triptych':0}
   elif line_width(k['title'],40)>430:
    options['G18-head']=0
   else:options['G18-head']=5
  elif len(pics)==2:
   if len(items)!=2 or any(not isinstance(row,(list,tuple)) or len(row)!=2 or not all(isinstance(t,str) and t.strip() for t in row) for row in items):
    raise ValueError('Two photos require two matching caption pairs in source order')
   long_caption=any(any(len(t)*size>500 or len(t.splitlines())!=1 for t,size in zip(row,(20,16))) for row in items)
   options={'paired-wrap' if long_caption else 'paired':0}
  elif len(pics)==1:
   if len(items)>3:raise ValueError(f'第{index+1}页单图最多三组要点')
   with Image.open(pics[0]) as im:options=image_options(k,im.size)
  else:
   if pics or not 1<=len(items)<=3:raise ValueError(f'第{index+1}页纯文字需要 1–3 组要点，超限请重组或分页')
   options=text_candidates(k,items)
   if (len(items)==2 and k.get('relation')!='parallel' and len(items[0][0])<=13 and
       re.fullmatch(r'[^0-9]*\d+(?:\.\d+)?\s*(?:%|万元|个车位|台|人|厘米|毫米|米)',items[0][0])):
    options={'metric':0}
  if k.get('relation')=='fork' and 'branches' not in k:
   raise ValueError('Use sequence route or supply two complete branches')
  if 'parallel' in options and any(len(row[1])>55 for row in items):
   del options['parallel']
  preferred={'decision':'focus','briefing':'parallel','scene':'wide','detail':'side'}.get(k.get('purpose'))
  if 'panorama' in options:preferred='panorama'
  if preferred=='side' and 'portrait' in options:preferred='portrait'
  if preferred in options:options[preferred]-=5
  if 'side' in options:options['side-head']=-5 if k.get('purpose')=='evidence' and not items else 6
  if 'S04' in options:options['S04-head']=6
  if 'paired' in options:options['paired-wrap']=4
  if 'fork-rows' in options:options['S05-fork']=4
  # Role preferences never add incompatible layouts or authorize a chart.
  if k.get('purpose') in ('action','evidence'):
   if 'parallel' in options and k.get('relation')=='parallel':options['parallel']-=4
  for v in options:options[v]+=fit_cost(v,k)+photo_match.quality_cost(v,k)
  choices.append(options)
  # Keep fallback layouts separate from the preferred narrative.
  if alternatives is not None:
   candidates=sorted(options,key=options.get)
   if 'preferredCanvas' in k:
    candidates.extend(v for v in k['_canvas_rank'] if v not in candidates)
   for role,backup in [('metric','focus'),('fork-rows','S05-fork'),('bar-table','S04-wide')]:
    if role in options and backup not in candidates:candidates.append(backup)
   if 'metric' in options:candidates.append('two-points')
   alternatives.append(candidates)
 # Share the same geometry within a contiguous comparison when possible.
 shared=set()
 start=0
 for stop in range(1,len(blocks)+1):
  if stop<len(blocks) and comparing(blocks,stop):continue
  if stop-start>1:
   cohort=blocks[start:stop]
   bars=[i for i in range(start,stop) if 'bar-table' in choices[i]]
   if bars:
    # Never independently normalize pages that the author says are comparable.
    unit=cohort[0].get('measure')
    consistent=(len(bars)==len(cohort) and isinstance(unit,str) and unit.strip()
                and all(b.get('measure')==unit and b['columns'][1]==cohort[0]['columns'][1]
                        and unit in b['columns'][1] for b in cohort))
    if consistent:
     peak=max(float(row[1]) for b in cohort for row in b['items'])
     for b in cohort:b['_bar_peak']=peak
    else:
     for i in bars:
      choices[i]={'S04-wide':0}
      if alternatives is not None:alternatives[i]=['S04-wide']
   if any('preferredCanvas' in b for b in cohort):
    if not all('canvas' in b for b in cohort):
     raise ValueError('对照组指定画布时，须为各页提供相同构图')
    for i in range(start,stop):
     choices[i]={v:sum(parts.values()) for v,(_,parts) in blocks[i]['_canvas_rank'].items()}
   common=set(choices[start]).intersection(*choices[start+1:stop])
   if common and 'canvas' in blocks[start]:
    common={v for v in common if all(b['canvas'][v[7:]]==blocks[start]['canvas'][v[7:]] for b in blocks[start+1:stop])}
   if any('preferredCanvas' in b for b in cohort):
    preferred={'canvas:'+b['preferredCanvas'] for b in cohort if 'preferredCanvas' in b}
    if not common:raise ValueError('对照组没有共同安全画布，需整组调整')
    if len(preferred)==1 and preferred<=common:common=preferred
   if common:
    shared.update(range(start+1,stop))
    for i in range(start,stop):
     choices[i]={v:c for v,c in choices[i].items() if v in common}
  start=stop
 coordinate_steps(blocks,choices,shared)
 selected=sequence_plan(blocks,choices,shared)
 if any('chart' in b for b in blocks):
  from native_charts import scale
  scale(blocks,selected)
 if alternatives is not None:
  for i,chosen in enumerate(selected):
   # Prefer shared, fitting alternatives before breaking a comparison run.
   alternatives[i]=[chosen]+sorted((v for v in alternatives[i] if v!=chosen),
                                  key=lambda v:v not in choices[i])
 # One vertical grid per run, with the densest row setting its height.
 start=0
 for stop in range(1,len(selected)+1):
  if stop<len(selected) and selected[stop]==selected[start]:continue
  role=selected[start]
  if role in FLOW_WIDTH:
   grid=flow_grid(blocks[start:stop],role)
   for b in blocks[start:stop]:b['_flow']=grid
   if role=='parallel':
    run=blocks[start:stop]
    # Raise the reading size only when every sibling fits with spare width.
    roomy=all(b.get('purpose')=='briefing' and not b.get('lead') and
              all(wrap_estimate(a,24,300)==1 and wrap_estimate(detail,20,300)==1
                  for a,detail in b['items']) for b in run)
    for b in run:b['_roomyBrief']=roomy
  start=stop
 return selected

FLOW_WIDTH={'side':445,'portrait':570,'parallel':1100,'fork-rows':1060,'S05-fork':1060}

def flow_grid(run,role):
 width=FLOW_WIDTH[role]
 def single(text,size,w):
  return len(text.splitlines())==1 and line_width(text,size)<=w*.94
 lead=34 if all(not b['lead'] or single(b['lead'],16,width) for b in run) else 64
 if not any(b['lead'] for b in run):lead=0
 header=76+lead if lead else 62
 gap=36 if lead<=34 else 28
 if role in ('side','portrait'):
  count=max(len(b.get('items',[])) for b in run)
  heights=[]
  for i in range(count):
   short=all(single(b['items'][i][1],16,width-5) for b in run if i<len(b.get('items',[])))
   heights.append(74 if short else 114)
  total=header+(gap if count else 0)+sum(heights)
  step=min(32,max(16,(540-total)//max(1,count-1)))
  total+=step*max(0,count-1)
  top=max(100,356-total//2)
  offsets=[]
  y=top+header+gap
  for h in heights:
   offsets.append((y,h-40))
   y+=h+step
  return role,top,lead,offsets
 if role=='parallel':
  short=all(single(row[1],16,335) for b in run for row in b['items'])
  height=34 if short else 74
  section=72+40+height
 elif role=='fork-rows':
  height=112
  section=2*height
 else:
  height=0
  section=286
 top=370-(header+gap+section)//2
 return role,top,lead,(top+header+gap,height)

def family(role):
 return {'G18-head':'G18','panorama':'wide','paired-wrap':'paired','side-head':'side','S04-head':'S04'}.get(role,role)

def comparing(blocks,i):
 group=blocks[i].get('compareGroup')
 return i>0 and (blocks[i].get('compare') or (group and group==blocks[i-1].get('compareGroup')))

def reading_load(k):
 # Compare text amount only, never treat this as a measured whitespace ratio.
 fields=[k.get('lead','')]+list(k.get('columns',[]))
 fields.extend(t for _,t in k.get('elements',[]))
 fields.extend(t for t,_ in k.get('stages',[]))
 if 'chart' in k:
  spec=k['chart']
  fields.extend(spec['categories'])
  fields.extend(r['name'] for r in spec['series'])
  fields.extend(str(v) for r in spec['series'] for v in r['values'])
  if k.get('aside'):
   from native_charts import side_text
   fields.extend(side_text(k))
 for key in ('items','branches'):
  for row in k.get(key,[]):fields.extend(row)
 fields.extend(label for icon,label in k.get('features',[]))
 return sum(line_width(line,16)/16 for t in fields for line in str(t).splitlines())

def hints(blocks,roles):
 result=[]
 loads=[reading_load(k) for k in blocks]
 for i in range(1,len(roles)):
  if roles[i].startswith('chart-') and roles[i-1].startswith('chart-') and comparing(blocks,i):
   before,after=[(b.get('aside') or {}).get('kind') for b in blocks[i-1:i+1]]
   if before!=after:result.append(f'第 {i}–{i+1} 页侧栏用途不同，请复核对照时的视觉重心。')
  if comparing(blocks,i) and 'bar-table' in roles[i-1:i+1] and roles[i-1]!=roles[i]:
   result.append(f'第 {i}–{i+1} 页仅部分保留数据条，请按原始数值比较。')
  if continuing(blocks,i):
   if roles[i]!=roles[i-1]:result.append(f'第 {i}–{i+1} 页流程续页方向变化，检查文字容量与阅读顺序。')
   continue
  if comparing(blocks,i) or any(r.startswith('canvas:') for r in roles[i-1:i+1]):continue
  if min(loads[i-1:i+1])>=100 and family(roles[i-1])==family(roles[i]):
   result.append(f'第 {i}–{i+1} 页连续同构且文字较多，核对能否用已有图片或分组表格承接下一页。保留业务条件。')
 start=0
 for i in range(1,len(roles)+1):
  if i<len(roles) and family(roles[i])==family(roles[start]):
   if roles[i].startswith('canvas:') and comparing(blocks,i):
    name=roles[i][7:]
    if blocks[i]['canvas'][name]!=blocks[i-1]['canvas'][name]:
     result.append(f'第 {i}–{i+1} 页同名画布的对照位置不同，请核对。')
   if roles[i]!=roles[i-1] and comparing(blocks,i):
    result.append(f'第 {i}–{i+1} 页对照区域大小变化，请复核图片与文字位置。')
   continue
  if i-start>=3 and not all(stable_run(blocks,j) for j in range(start+1,i)):
   result.append(f'第 {start+1}–{i} 页连续同构，请核对阅读节奏。')
  if i<len(roles) and comparing(blocks,i):
   result.append(f'第 {i}–{i+1} 页对照构图不同，请核对比较项位置。')
  start=i
 return result

def chart_caption(block):
 spec=block['chart']
 name=spec['measure']+'（'+spec['unit']+'）'
 if 'total' in spec:name+='　合计 '+str(spec['total'])+' '+spec['unit']
 return name

def expected_fields(block):
 for _,text in block.get('elements',[]):yield text
 for key in ('heading','source','title','lead'):
  yield block[key]
 if 'chart' in block:
  from native_charts import side_text
  yield chart_caption(block)
  yield from side_text(block)
 if block.get('relation')=='hierarchy':yield block['parent']
 if block.get('relation')=='sequence':
  for name,_ in block.get('stages',[]):yield name
  for i in range(len(block['items'])):yield str(block.get('startAt',1)+i).zfill(2)
 yield from block.get('columns',[])
 for key in ('items','branches'):
  for row in block.get(key,[]):yield from row
 for icon,label in block.get('features',[]):yield label

def verify_sequence(slide,block):
 # A bag-of-words check cannot detect an exception bound to the wrong step.
 ordered=[]
 names={}
 offset=0
 for name,count in block.get('stages',[]):
  names[offset]=name
  offset+=count
 for i,(label,detail) in enumerate(block['items']):
  if i in names:ordered.append(names[i])
  ordered.extend([str(block.get('startAt',1)+i).zfill(2),label])
  if detail:ordered.append(detail)
 actual=[]
 for obj in slide.findall('./{*}cSld/{*}spTree/{*}sp'):
  body=obj.find('./{*}txBody')
  if body is None:continue
  value='\n'.join(''.join(t.text or '' for t in p.findall('.//{*}t')) for p in body.findall('./{*}p'))
  if value.strip():actual.append(value)
 if actual[-len(ordered):]!=[t.replace('\r\n','\n').replace('\r','\n') for t in ordered]:
  raise ValueError('流程阶段、编号、动作与说明的原生文本顺序不符')

def verify_pair(archive,part,slide,block,role='paired'):
 # Verify each photo and caption in its own row or column.
 import posixpath
 from io import BytesIO
 from PIL import ImageChops
 folder,name=posixpath.split(part)
 rels=E.fromstring(archive.read(posixpath.join(folder,'_rels',name+'.rels')))
 refs={r.get('Id'):r.get('Target') for r in rels if r.get('TargetMode')!='External'}
 photos=[]
 for pic in slide.findall('.//{*}pic'):
  off=pic.find('./{*}spPr/{*}xfrm/{*}off')
  if off is None or int(off.get('y'))<100*9525:continue
  rid=pic.find('./{*}blipFill/{*}blip').get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed')
  axis='y' if role=='photo-rows' else 'x'
  photos.append((int(off.get(axis))/9525,posixpath.normpath(posixpath.join(folder,refs[rid])).lstrip('/')))
 count=len(block['photos'])
 if len(photos)!=count:raise ValueError('并列图片数量异常')
 rows=block.get('items') or [None]*count
 for i,((coord,target),path,row) in enumerate(zip(sorted(photos),block['photos'],rows)):
  start,pitch=(259,130) if role=='photo-rows' else ((90,378) if count==3 else (110,560))
  origin=start+i*pitch
  if not origin-1<=coord<origin+pitch:raise ValueError('图片位置异常')
  blob=archive.read(target)
  if blob!=Path(path).read_bytes():
   with Image.open(path) as src,Image.open(BytesIO(blob)) as dst:
    if src.size!=dst.size or any(c.getbbox() for c in ImageChops.difference(src.convert('RGBA'),dst.convert('RGBA')).split()):
     raise ValueError('并列图片顺序或图像内容变化')
  if row is None:continue
  lines=[]
  for shape in slide.findall('.//{*}sp'):
   pos=shape.find('./{*}spPr/{*}xfrm/{*}off')
   if pos is None:continue
   x,y=int(pos.get('x'))/9525,int(pos.get('y'))/9525
   matches=(origin<=y<origin+pitch and x>=310) if role=='photo-rows' else (480<=y<670 and origin<=x<origin+pitch)
   if matches:
    lines.extend(''.join(t.itertext()) for t in shape.findall('.//{*}p'))
  if [v for v in lines if v]!=[v for field in row for v in field.splitlines() if v]:
   raise ValueError('图注位置或顺序变化')

def body_paragraphs(slide,ns):
 for frame in slide.xpath('./p:cSld/p:spTree/p:graphicFrame',namespaces=ns):
  props=frame.find('p:nvGraphicFramePr/p:cNvPr',ns)
  if props is None or props.get('hidden') in ('1','true','on'):continue
  for para in frame.xpath('a:graphic/a:graphicData/a:tbl/a:tr/a:tc/a:txBody/a:p',namespaces=ns):
   yield ''.join(para.xpath('.//a:t/text()',namespaces=ns))
 # The light-header layout owns these fixed anchors. Keep them in the
 # per-field completeness check, but never use them as evidence of body copy.
 from brand_check import FIXED
 for shape in slide.xpath('.//p:sp',namespaces=ns):
  off=shape.find('p:spPr/a:xfrm/a:off',ns)
  props=shape.find('p:nvSpPr/p:cNvPr',ns)
  if off is None or props is None or props.get('hidden') in ('1','true','on'):continue
  if tuple(round(int(off.get(axis))/9525) for axis in ('x','y')) in FIXED:continue
  for para in shape.xpath('p:txBody/a:p',namespaces=ns):
   yield ''.join(para.xpath('.//a:t/text()',namespaces=ns))

def verify_body(path,count,terms,blocks=None,roles=None):
 with ZipFile(path) as z:
  ns={'p':'http://schemas.openxmlformats.org/presentationml/2006/main','a':'http://schemas.openxmlformats.org/drawingml/2006/main'}
  doc=E.fromstring(z.read('ppt/presentation.xml'))
  if len(doc.xpath('p:sldIdLst/p:sldId',namespaces=ns))!=count:raise ValueError('Unexpected page count')
  if not terms and not blocks:return
  paragraphs=[]
  import posixpath
  rels=E.fromstring(z.read('ppt/_rels/presentation.xml.rels'))
  targets={r.get('Id'):r.get('Target') for r in rels if r.get('Type','').endswith('/slide') and r.get('TargetMode')!='External'}
  for page,node in enumerate(doc.xpath('p:sldIdLst/p:sldId',namespaces=ns),1):
   rid=node.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')
   part=posixpath.normpath(posixpath.join('ppt',targets[rid])).lstrip('/')
   slide=E.fromstring(z.read(part))
   role=roles[page-1] if roles else None
   if blocks and role=='S04-wide':
    tables=slide.xpath('./p:cSld/p:spTree/p:graphicFrame/a:graphic/a:graphicData/a:tbl',namespaces=ns)
    expected=[blocks[page-1]['columns']]+blocks[page-1]['items']
    if len(tables)!=1:raise ValueError(f'第{page}页原生表格数量错误')
    rows=[['\n'.join(''.join(p.itertext()) for p in cell.findall('./{*}txBody/{*}p'))
           for cell in row.findall('./{*}tc')] for row in tables[0].findall('./{*}tr')]
    if rows!=[list(row) for row in expected]:raise ValueError(f'第{page}页原生表格行列或内容不符')
   if blocks and blocks[page-1].get('relation')=='sequence':
    try:verify_sequence(slide,blocks[page-1])
    except ValueError as err:raise ValueError(f'第{page}页 {err}') from err
   if role and role.startswith('chart-'):
    from native_charts import verify
    try:verify(z,part,slide,blocks[page-1],role)
    except ValueError as err:raise ValueError(f'第{page}页 {err}') from err
   if blocks and 'canvas' not in blocks[page-1] and (len(blocks[page-1].get('photos',[]))==2 or role in ('triptych','photo-rows')):
    try:verify_pair(z,part,slide,blocks[page-1],role)
    except ValueError as err:raise ValueError(f'第{page}页 {err}') from err
   if slide.get('show') in ('0','false','off'):raise ValueError('Hidden slide')
   lines=[''.join(t.xpath('.//a:t/text()',namespaces=ns)) for t in slide.xpath('.//a:p',namespaces=ns)]
   if blocks:
    from collections import Counter
    paths=slide.findall('.//{*}cxnSp/{*}nvCxnSpPr/{*}cNvPr')
    if sum(p.get('name','').startswith('YF-path-') for p in paths)!=len(blocks[page-1].get('lines',[])):
     raise ValueError(f'第{page}页关系线写入不完整')
    missing=Counter(line for field in expected_fields(blocks[page-1]) for line in field.splitlines() if line)-Counter(lines)
    if missing:raise ValueError(f'第{page}页原文字段缺失或错位：{next(iter(missing))[:24]}')
   if terms:paragraphs.extend(body_paragraphs(slide,ns))
  for i,term in enumerate(terms,1):
   if not term.strip() or not any(term in t for t in paragraphs):raise ValueError(f'Missing mandatory text #{i}')

def validate_layout(data,inline,extra_terms):
 if not isinstance(data,dict) or data.get('mode')!='layout' or data.get('cover') is not False or data.get('closing'):
  raise ValueError('正文编排要求 mode="layout"、cover=false 且无封底。含封面封底请走普通整稿入口')
 unknown=set(data)-{'mode','cover','closing','blocks','lang','requiredText','exercise'}
 if unknown:raise ValueError('正文编排不接收顶层字段：'+', '.join(sorted(unknown)))
 blocks=data.get('blocks')
 if not isinstance(blocks,list) or not blocks or not all(isinstance(b,dict) for b in blocks):
  raise ValueError('blocks 需要至少一个正文块')
 allowed={'relation','heading','source','title','lead','items','stages','sequenceGroup','startAt','purpose','preserveFields'}
 if inline and (len(blocks)!=1 or blocks[0].get('relation')!='sequence' or set(blocks[0])-allowed):
  raise ValueError('内联 layout 仅接收一段纯文字流程。图片、多段或其他结构请使用 -Manuscript')
 allowed.update({'parent','compare','compareGroup','measure','columns','features','branches','photos',
                 'chart','aside','canvas','preferredCanvas','elements','lines'})
 for i,block in enumerate(blocks,1):
  unknown=set(block)-allowed
  if unknown:raise ValueError(f'第{i}块不支持字段 {", ".join(sorted(unknown))}。请核实原文归属并选择合适入口')
  if 'relation' in block and block['relation'] not in ('parallel','sequence','timeline','hierarchy','fork'):
   raise ValueError(f'第{i}块 relation 无法识别，请核对信息关系')
 terms=[]
 for values in (data.get('requiredText',[]),extra_terms):
  if not isinstance(values,list) or any(not isinstance(t,str) or not t.strip() or len(t.splitlines())!=1 for t in values):
   raise ValueError('requiredText 需要原文字符串数组，每项为一个段落内的非空原文')
  terms.extend(values)
 return blocks,terms

def build(manuscript,portable=False):
 with tempfile.TemporaryDirectory(prefix='yf-images-') as stage:
  build_with_materials(Path(stage),json.loads(manuscript),portable)

def build_with_materials(image_stage,data,portable=False):
 global s
 root=Path(__file__).resolve().parent.parent
 version=json.loads((root/'catalog/templates.json').read_text('utf-8-sig'))['version']
 if not version or not (root/'templates/sales.pptx').is_file():
  raise ValueError('未读到怡丰版本或销售母稿，停止制稿')
 final=Path(os.path.abspath(sys.argv[2]))
 dest=final
 inline=sys.argv[1]=='--flow-stdin'
 extra_terms=json.loads(base64.b64decode(sys.argv[4],validate=True)) if len(sys.argv)>4 else []
 blocks,terms=validate_layout(data,inline,extra_terms)
 if 'exercise' in data:
  if data['exercise']!='minimum-width':raise ValueError('不支持该练习类型')
  from audience_plan import check_practice
  check_practice(blocks)

 preview=sys.argv[2]=='--plan-only'
 expected=int(sys.argv[3]) if len(sys.argv)>3 else 0
 from sequence_pages import paginate,compact_actions
 blocks,pagination=paginate(blocks,expected,wrap_estimate)
 blocks,copy_edits=compact_actions(blocks,wrap_estimate)
 copy_checks=art.copy_review(blocks)
 if expected and expected!=len(blocks):raise ValueError(f'Expected {expected} pages, planned {len(blocks)}')
 if not preview:
  if dest.suffix.lower()!='.pptx':raise ValueError('请指定新的 .pptx 文件名')
  if dest.exists() or dest.with_suffix('.json').exists() or any(dest.with_name(dest.stem+str(i)+'.png').exists() for i in range(1,len(blocks)+1)):
   raise FileExistsError('Choose an unused output name. 请避开已有 PPTX、同名 JSON 和逐页 PNG，输入与输出使用不同文件名')
 base=Path.cwd() if inline else Path(sys.argv[1]).resolve().parent
 def local(path):
  f=Path(path)
  return str(f if f.is_absolute() else base/f)
 chart_engine=None
 if not preview and any('chart' in block for block in blocks):
  from native_charts import check_runtime
  chart_engine=check_runtime()
 materials=photo_match.resolve(blocks,base,image_stage,comparing)
 for block in blocks:
  if 'features' in block:
   block['features']=[[local(x) if x.lower().endswith('.svg') else x,t] for x,t in block['features']]
 inferred=art.infer_text_intent(blocks)
 alternatives=[]
 roles=plan(blocks,alternatives)
 report=dict(version=version,template='templates/sales.pptx',pages=len(roles),pagination=pagination,
             route='/'.join(roles),layoutHints=hints(blocks,roles),reviewed=False,
             copyEdits=copy_edits,copyChecks=copy_checks,inferredIntent=inferred)
 def direction_report(visual=None):
  from sequence_pages import audit_flow
  beats=art.direction(blocks,[narrative(b) for b in blocks],[reading_load(b) for b in blocks],comparing)
  result=art.audit(beats,blocks,roles,visual,copy_checks)
  for item in inferred:
   index=item['page']-1
   preferred={'outcomes':'action-pair','decision':'decision-brief','action':'key-rows'}[item['purpose']]
   chosen=roles[index]
   item.update(preferred=preferred,selected=chosen,
               alternatives=[v for v in alternatives[index] if v!=chosen])
   if chosen!=preferred:
    result['findings'].append(dict(pages=[index+1],code='intentFallback',
        message='推断的首选构图未采用，核对替代布局中的结论和条件关系。'))
  for index,chosen in enumerate(roles):
   if chosen=='action-pair' and any(wrap_estimate(t,20,500)==3 for _,t in blocks[index]['items'][1:]):
    result['findings'].append(dict(pages=[index+1],code='longOutcome',
        message='结果栏预计三行，复查末行和左右阅读顺序。'))
  for i,(block,role) in enumerate(zip(blocks,roles),1):
   if 'preferredCanvas' in block and 'canvas:'+block['preferredCanvas']!=role:
    result['findings'].append(dict(pages=[i],code='canvasFallback',
        message='首选画布未采用。核对容量、对照关系与替代构图的阅读顺序。'))
  result['findings'].extend(audit_flow(blocks))
  return result
 if preview:
  report['artDirection']=direction_report()
  report['photoReview']=photo_match.assess(materials,blocks,roles)
  report['selection']=[dict(page=i+1,purpose=narrative(block),selected=roles[i],
                            fallback=alternatives[i][1:],comparePrevious=bool(comparing(blocks,i)),continuesFlow=continuing(blocks,i))
                       for i,block in enumerate(blocks)]
  for row,b in zip(report['selection'],blocks):
   if row['selected']=='steps-rows' and '_stepGrid' in b:row['stepGrid']=b['_stepGrid']
   if 'chart' in b:
    from native_charts import chart_box
    row['axisBounds']=b.get('_axis')
    row['chartBox']=chart_box(b)
    row['aside']=(b.get('aside') or {}).get('kind')
   if '_canvas_rank' in b:
    row['canvasPenalties']={name:parts for name,(_,parts) in b['_canvas_rank'].items()}
    row['canvasCandidates']=[row['selected']]+row['fallback']
  print(json.dumps(dict(report,status='PLAN_ONLY',requiredTextChecked=False),ensure_ascii=False))
  return
 with tempfile.TemporaryDirectory(dir=final.parent) as stage:
  dest=Path(stage)/final.name
  if not portable:
   try:repairs,visual,host=render_deck(root,dest,blocks,roles,alternatives)
   except DesktopUnavailable:portable=True
  if portable:
   from portable_layout import render
   def linked(i):return stable_run(blocks,i) or (i+1<len(blocks) and stable_run(blocks,i+1))
   repairs=render(root/'templates/sales.pptx',dest,blocks,roles,alternatives,body,wrap_estimate,CapacityError,linked)
   apply_titles(dest,set(range(1,len(blocks)+1)),blocks,roles)
   if chart_engine:
    from native_charts import attach
    attach(dest,blocks,roles)
   from native_layouts import attach as attach_layouts
   attach_layouts(dest,roles)
   from brand_check import check_body
   from inspect_deck import inspect
   check_body(dest)
   inspect(dest)
   dest.with_suffix('.json').write_text(json.dumps(roles),'utf8')
   visual=[]
  report.update(engine='portable' if portable else host['product'],rendered=not portable,
                chartEngine=chart_engine,renderHost=None if portable else host)
  from visual_review import pending_review
  report['photoReview']=photo_match.assess(materials,blocks,roles)
  report['artDirection']=direction_report(visual)
  report['reviewQueue']=([dict(page=i+1,codes=['notRendered'],priority=1) for i in range(len(blocks))]
                         if portable else pending_review(visual,repairs,report['photoReview']['alerts'],report['artDirection']['findings']))
  if portable:
   for finding in report['artDirection']['findings']:
    if finding['code'] in ('intentFallback','longOutcome'):
     for page in finding['pages']:
      report['reviewQueue'][page-1]['codes'].append(finding['code'])
  report.update(route='/'.join(roles),layoutHints=hints(blocks,roles),repairs=repairs,visualReview=visual)
  verify_body(dest,len(roles),terms,blocks,roles)
  if not portable:
   from inspect_deck import inspect
   inspect(dest)
  for file in sorted(Path(stage).iterdir(),key=lambda f:f==dest):
   if file==dest or file.suffix in ('.png','.json'):
    with (final.parent/file.name).open('xb') as out:out.write(file.read_bytes())

 print(json.dumps(dict(report,status='DRAFT_OK',file=str(final),requiredTextChecked=bool(terms)),ensure_ascii=False))

class CapacityError(ValueError):pass
class DesktopUnavailable(RuntimeError):pass

def place_candidate(slide,block,candidates,baseline,page,inspect):
 from functools import partial
 from visual_review import geometry
 history=[]
 retained=None
 def discard(start,end):
  for n in range(end,start,-1):slide.Shapes(n).Delete()
 for role in candidates:
  shared=role=='steps-rows' and '_stepGrid' in block
  for release in ((False,True) if shared else (False,)):
   start=slide.Shapes.Count
   texts,media=[],[]
   draft={k:v for k,v in block.items() if k!='_stepGrid'} if release else block
   try:
    if inspect or shared:
     body(draft,role,partial(txt,boxes=texts),partial(photo,boxes=media))
    else:
     body(draft,role)
   except CapacityError as err:
    history.append(dict(role=role,code='capacity',reason=str(err),withoutGrid=release))
    discard(start,slide.Shapes.Count)
    continue
   issues=geometry(texts,media) if inspect or shared else []
   # Never leave both attempts on the slide. Keep the earlier layout on ties.
   rank=(sum(a['code']=='safeArea' for a in issues),len(issues))
   if issues:
    history.append(dict(role=role,code='geometry',reason=issues[0]['message'],
                        issues=issues,withoutGrid=release))
   if retained is None or rank<retained[0]:
    discard(baseline,start)
    retained=(rank,role,release)
   else:
    discard(start,slide.Shapes.Count)
   if not issues:break
  if retained and retained[0]==(0,0):break
 if retained:
  _,chosen,released=retained
  if released:
   block.pop('_stepGrid',None)
   next(h for h in history if h['role']==chosen)['gridReleased']=True
  return chosen,history
 raise CapacityError(f"第{page}页候选版式均超限，请拆页并保留原文。{history[-1]['reason']}")

def identify_host(app):
 # WPS can expose both PowerPoint.Application and the Microsoft display name.
 result=dict(product='unknown',executable=None,version=None,build=None)
 try:
  directory=Path(app.Path)
  if directory.is_absolute():
   matches=[(exe,label) for exe,label in [('wpp.exe','WPS'),('POWERPNT.EXE','PowerPoint')]
            if (directory/exe).is_file()]
   if len(matches)==1:result['executable'],result['product']=matches[0]
 except Exception:
  pass  # Unavailable metadata is not evidence of any particular vendor.
 for field in ('Version','Build'):
  try:result[field.lower()]=str(getattr(app,field))
  except Exception:pass
 return result

def portable_outcome_width(text,width,size):
 # Only estimate automatic wraps for full-width text. Mixed scripts need host metrics.
 import unicodedata
 if not text or not all(unicodedata.east_asian_width(c) in ('W','F') for c in text):
  return width
 lines=wrap_estimate(text,size,width)
 if lines not in (2,3) or len(text)-(lines-1)*(width//size)!=1:return width
 for ratio in (.92,.84,.76):
  candidate=int(width*ratio)
  if (wrap_estimate(text,size,candidate)==lines and
      3<=len(text)-(lines-1)*(candidate//size)<=candidate//size):
   return candidate
 return width


def balance_outcome(shape):
 """Narrow a wrapped outcome within its own column. Never alter hard breaks."""
 t=shape.TextFrame.TextRange
 if any(c in t.Text for c in ('\r','\n','\v')):return
 count=t.Lines().Count
 if count not in (2,3) or len(t.Lines(count,1).Text.strip())!=1:return
 original=shape.Width
 for ratio in (.92,.84,.76):
  shape.Width=original*ratio
  if (t.Lines().Count==count and len(t.Lines(count,1).Text.strip())>=3
      and t.BoundHeight<=shape.Height+1 and t.BoundWidth<=shape.Width+1):
   return dict(code='singleTail',beforePt=original,afterPt=shape.Width,
               lines=count,lastLength=len(t.Lines(count,1).Text.strip()))
 shape.Width=original


def render_deck(root,dest,blocks,roles,alternatives):
 repairs=[]
 global s

 try:
  import win32com.client as com
 except ImportError as error:raise DesktopUnavailable() from error
 try:app=com.Dispatch('PowerPoint.Application')
 except com.pywintypes.com_error as error:
  if error.hresult in (-2147221164,-2147221005,-2147023584):raise DesktopUnavailable() from error
  raise
 src=root/'templates/sales.pptx'
 if dest.suffix.lower()!='.pptx' or dest==src:raise ValueError('Choose another output PPTX')
 deck=app.Presentations.Open(str(src),True,False,False)
 try:
  for i in range(deck.Slides.Count,4,-1):deck.Slides(i).Delete()
  for ix,(k,v) in enumerate(zip(blocks,roles),1):
   s=deck.Slides(1 if v=='S01' else 4).Duplicate().Item(1)
   s.MoveTo(deck.Slides.Count)
   s.SlideShowTransition.Hidden=0
   for i in range(s.Shapes.Count,1,-1):
    o=s.Shapes(i)
    if v=='S01' and (i in range(4,10) or (11<=i<=15 and k['features'][[0,1,2,4,5][i-11]][0]=='@approved')):continue
    o.Delete()
   txt(50,45,910,34,k['heading'],16,True)
   line(50,671,1180)
   txt(50,681,1060,24,k['source'],12,False,'989898')
   txt(1204,681,26,24,str(ix).zfill(2),14,False,'989898')
   baseline=s.Shapes.Count
   linked=bool(stable_run(blocks,ix-1) or (ix<len(blocks) and stable_run(blocks,ix)))
   candidates=list(dict.fromkeys([v]+alternatives[ix-1]))
   inspect=len(candidates)>1 and not linked
   if linked and v.startswith('canvas:'):candidates=[v]
   chosen,history=place_candidate(s,k,candidates,baseline,ix,inspect)
   roles[ix-1]=chosen
   if chosen=='action-pair' and not linked:
    for obj in s.Shapes:
     if abs(obj.Top-434*.75)<.1 and obj.HasTextFrame and obj.TextFrame.HasText:
      change=balance_outcome(obj)
      if change:
       repairs.append(dict(page=ix,original=v,selected=chosen,reason='singleTail',
                           attempts=[change],changed=True))
   if history:
    repairs.append(dict(page=ix,original=v,selected=chosen,reason=history[0]['reason'],
                        attempts=history,changed=chosen!=v or any(h.get('gridReleased') for h in history)))
  for i in range(4,0,-1):deck.Slides(i).Delete()
  deck.SaveAs(str(dest),24)
 finally:deck.Close()
 apply_titles(dest,set(range(1,len(blocks)+1)),blocks,roles)
 if any('chart' in b for b in blocks):
  from native_charts import attach
  attach(dest,blocks,roles)
 from native_layouts import attach as attach_layouts
 attach_layouts(dest,roles)
 from brand_check import check_body
 check_body(dest)
 from visual_review import review
 visual=[]
 e=app.Presentations.Open(str(dest),True,False,False)
 try:
  if e.Slides.Count!=len(blocks):raise ValueError('重开后的页数与编排结果不一致')
  for i in range(1,len(blocks)+1):
   slide=e.Slides(i)
   texts=[]
   media=[]
   title_names=set()
   short_tails=[]
   if 'chart' in blocks[i-1]:
    charts=[shape for shape in slide.Shapes if shape.HasChart]
    if len(charts)!=1 or not charts[0].Chart.ChartType:
     raise ValueError(f'第{i}页 PowerPoint 未识别原生图表')
   for obj in slide.Shapes:
    if obj.HasTable:
     table=obj.Table
     for row in range(1,table.Rows.Count+1):
      for col in range(1,table.Columns.Count+1):
       cell=table.Cell(row,col).Shape
       frame=cell.TextFrame
       if (frame.TextRange.BoundHeight>cell.Height-frame.MarginTop-frame.MarginBottom+2 or
           frame.TextRange.BoundWidth>cell.Width-frame.MarginLeft-frame.MarginRight+2):
        raise CapacityError(f'第{i}页表格第{row}行第{col}列文字超限')
    if (obj.HasTable or obj.HasChart or obj.Type in (11,13)) and obj.Top>=75:
     media.append((obj.Name,obj.Left/.75,obj.Top/.75,obj.Width/.75,obj.Height/.75))
    if obj.HasTextFrame and obj.TextFrame.HasText:
     t=obj.TextFrame.TextRange
     if t.BoundHeight>obj.Height+2 or t.BoundWidth>obj.Width+2:
      raise CapacityError(f'第{i}页 {obj.Name} 最终文字超限，请调整分组或分页')
     if obj.Top>=75 and t.Text.strip() and not (abs(obj.Top/.75-681)<1 and t.Font.Size<=10.5):
      if t.Text.split()==blocks[i-1]['title'].split():title_names.add(obj.Name)
      if t.Lines().Count>1 and '\r' not in t.Text and '\v' not in t.Text:
       last=t.Lines(t.Lines().Count,1).Text.strip()
       if len(last)==1:short_tails.append(obj.Name)
      texts.append((obj.Name,t.BoundLeft/.75,t.BoundTop/.75,t.BoundWidth/.75,t.BoundHeight/.75,t.Font.Size/.75))
   for fix in repairs:
    if fix['page']==i and fix['reason']=='singleTail':
     fix['pageTailClearAfterReopen']=not short_tails
   preview=dest.with_name(dest.stem+str(i)+'.png')
   slide.Export(str(preview),'PNG',1280,720)
   visual.append(review(i,roles[i-1],preview,texts,visual[-1] if visual else None,comparing(blocks,i-1),media,title_names))
   for name in short_tails:
    visual[-1]['alerts'].append(dict(code='singleTail',message=f'{name} 末行仅一个字符，复核断行与可用宽度。'))
   t=next(o for o in slide.Shapes if o.HasTextFrame and o.TextFrame.HasText)
   t.TextFrame.TextRange.Text='编辑测试'
   if t.TextFrame.TextRange.Text!='编辑测试':raise ValueError(f'第{i}页重开后未通过改字检查')
  e.Saved=True
 finally:e.Close()
 dest.with_suffix('.json').write_text(json.dumps(roles),'utf8')
 return repairs,visual,identify_host(app)

def rgb(h):return int.from_bytes(bytes.fromhex(h),'little')
def txt(x,y,width,height,v,size=16,bold=False,color='1A1A1A',boxes=None,top=False):
 t=s.Shapes.AddTextbox(1,x*.75,y*.75,width*.75,height*.75)
 t.Name=f'YF-text-{round(size*75)}-{t.Id}'
 f=t.TextFrame
 f.AutoSize=0;f.WordWrap=-1
 f.MarginLeft=f.MarginTop=f.MarginBottom=f.MarginRight=0
 f.VerticalAnchor=1 if top else 3
 z=f.TextRange
 # PowerPoint TextRange expects a carriage return for a new paragraph.
 z.Text=v.replace('\r\n','\n').replace('\n','\r') if isinstance(v,str) else v
 z.Font.Name='Arial'
 z.Font.NameFarEast='微软雅黑'
 z.Font.Size=size*.75
 z.Font.Bold=-1 if bold else 0
 z.Font.Color.RGB=rgb(color)
 if z.BoundHeight>t.Height+2 or z.BoundWidth>t.Width+2:
  raise CapacityError(f'{size}px 文本框 {width:.0f}×{height:.0f} 容量不足 ({z.BoundWidth:.1f}×{z.BoundHeight:.1f} pt)')

 if boxes is not None and str(v).strip():
  boxes.append((t.Name,z.BoundLeft/.75,z.BoundTop/.75,z.BoundWidth/.75,z.BoundHeight/.75,size))

def photo(path,x,y,w,h,boxes=None):
 path=Path(path).resolve()
 from PIL import Image
 with Image.open(path) as im:r=im.width/im.height
 ww=min(w,h*r);hh=ww/r
 s.Shapes.AddPicture(str(path),0,-1,(x+(w-ww)/2)*.75,(y+(h-hh)/2)*.75,ww*.75,hh*.75)
 if boxes is not None:
  boxes.append((path.name,x+(w-ww)/2,y+(h-hh)/2,ww,hh))
def line(x,y,w):
 l=s.Shapes.AddLine(x*.75,y*.75,(x+w)*.75,y*.75).Line
 l.ForeColor.RGB=rgb('E6E6E6');l.Weight=.75

def body(k,v,txt=txt,photo=photo,line=line,graphics=None):
 if v.startswith('canvas:'):
  from open_canvas import STYLES
  for kind,box,value in k['_canvas_rank'][v][0]:
   if kind=='photo':photo(value,*box)
   else:
    size,bold,ink=STYLES[kind]
    larger={'body':18,'lead':18,'subhead':20}.get(kind,size)
    if wrap_estimate(value,larger,box[2])*larger*1.35<=box[3]:size=larger
    txt(*box,value,size,bold,ink)
  return
 pics=k.get('photos',[])
 items=k.get('items',[])
 grid=k.get('_flow')
 if v in FLOW_WIDTH:
  if not grid or grid[0]!=v:grid=flow_grid([k],v)
  _,top,lead_h,positions=grid
 def fits(text,size,width,lines=1):
  return wrap_estimate(text,size,width)<=lines
 def head(x,y,w):
  txt(x,y,w,62,k['title'],40,True,'002FA7')
  if k['lead']:txt(x,y+76,w,lead_h if v in FLOW_WIDTH else 64,k['lead'],16)
 def point(x,y,w,a,b,box=None):
  txt(x,y,w,36,a,20,True)
  if b:txt(x,y+40,w,box or (34 if len(b)*16<=w and '\n' not in b else 74),b,16)
 if v in ('S04','S01','side'):
  if v=='side' and k.get('purpose')=='scene' and not items:
   photo(pics[0],594,118,636,477)
  elif v=='side' and len(items)==3 and fits(k['title'],40,1080) and fits(k['lead'],18,1080) and all(fits(a,24,412) and fits(b,18,412,3) for a,b in items):
   txt(80,100,1120,62,k['title'],40,True,'002FA7')
   txt(80,171,1120,40,k['lead'],18)
   photo(pics[0],530,230,690,408)
   for i,(label,body) in enumerate(items):
    y=234+i*138
    line(80,y,412)
    txt(80,y+10,412,36,label,24,True,'002FA7')
    txt(80,y+50,412,82,body,18,top=True)
   return
  else:photo(pics[0],594,177,636,358)
 if v.startswith('chart-'):
  txt(100,100,1080,60,k['title'],40,True,'002FA7')
  if k['lead']:txt(100,170,1080,60,k['lead'],16)
  txt(100,245 if k['lead'] else 215,1080,32,chart_caption(k),20 if fits(chart_caption(k),20,1080) else 16,True)
  if k.get('aside'):
   from native_charts import side_text
   fields=side_text(k)
   if k['aside']['kind']=='photo':
    photo(pics[0],820,291,360,240)
    if fits(fields[0],18,360,4):
     line(820,530,360)
     txt(820,544,360,105,fields[0],18,True,'002FA7',top=True)
    else:txt(820,547,360,94,fields[0],16)
   elif k['aside']['kind']=='photo-metric':
    label,amount,unit,note=fields
    photo(pics[0],820,291,360,189)
    txt(820,493,360,30,label,16,True)
    amount_w=max(48,int(line_width(amount,24)*1.1)+4)
    if amount_w+8+line_width(unit,16)>360:
     raise CapacityError('组合侧栏数值过长，请将图片与说明另页保留')
    txt(820,526,amount_w,40,amount,24,True,'002FA7')
    txt(828+amount_w,532,352-amount_w,32,unit,16)
    txt(820,574,360,67,note,16)
   else:
    label,amount,unit,note=fields
    line(820,316,360)
    txt(820,340,360,54,label,18,True)
    amount_w=max(48,int(line_width(amount,24)*1.1)+4)
    if amount_w+8+line_width(unit,16)>360:
     raise CapacityError('重点数值与单位超出侧栏，请保留完整图表并另页说明')
    txt(820,406,amount_w,42,amount,24,True,'002FA7')
    txt(828+amount_w,414,352-amount_w,34,unit,16)
    txt(820,476,360,130,note,16)
 elif v=='steps-stages':
  # S05's connected columns. Reserve detail space only on the rows that need it.
  from sequence_pages import STAGE_GRID
  _,pitch,action_w=STAGE_GRID[len(k['stages'])]
  groups=[]
  offset=0
  for label,count in k['stages']:
   groups.append((label,offset,items[offset:offset+count]))
   offset+=count
  rows=max(len(g) for _,_,g in groups)
  heights=[92 if any(i<len(g) and g[i][1] for _,_,g in groups) else 68 for i in range(rows)]
  intro=112 if k['lead'] else 80
  top=382-(intro+82+sum(heights)-22)//2
  txt(100,top,1080,62,k['title'],40,True,'002FA7')
  if k['lead']:txt(100,top+65,1080,36,k['lead'],18)
  for j,(name,offset,steps) in enumerate(groups):
   x=100+pitch*j
   y=top+intro+12
   txt(x,y,210,42,name,24,True)
   if j+1<len(groups):
    start=x+int(line_width(name,24))+24
    if graphics:graphics.line(start,y+21,x+pitch-30-start,True)
    else:
     arrow=s.Shapes.AddLine(start*.75,(y+21)*.75,(x+pitch-30)*.75,(y+21)*.75).Line
     arrow.ForeColor.RGB=rgb('E6E6E6');arrow.Weight=1.5;arrow.EndArrowheadStyle=2
   y+=70
   for i,(a,d) in enumerate(steps):
    txt(x,y,40,36,str(k.get('startAt',1)+offset+i).zfill(2),20,True,'002FA7')
    txt(x+44,y,action_w,36,a,20,True)
    if d:txt(x+44,y+37,action_w,32,d,16)
    y+=heights[i]
 elif v=='steps-side':
  title_h=62 if wrap_estimate(k['title'],40,370)==1 else 112
  lead_h=32*wrap_estimate(k['lead'],20,370)
  top=370-(title_h+(16+lead_h if lead_h else 0))//2
  txt(100,top,390,title_h,k['title'],40,True,'002FA7')
  if lead_h:txt(100,top+title_h+16,390,lead_h,k['lead'],20)
  pitch=min(86,488//len(items))
  first=370-len(items)*pitch//2
  for j,(a,d) in enumerate(items):
   y=first+j*pitch
   if j:line(550,y,630)
   txt(550,y,54,pitch,str(k.get('startAt',1)+j).zfill(2),24,True,'002FA7')
   txt(612,y,218 if d else 568,pitch,a,20,True)
   if d:txt(850,y,330,pitch,d,16)
 elif v=='decision-brief':
  head(90,323,500)
  for j,(label,detail) in enumerate(items):
   y=160+j*148
   line(650,y,530)
   txt(650,y+16,530,36,label,20,True,'002FA7')
   txt(650,y+56,530,48,detail,24,True)
 elif v=='action-pair':
  head(100,130,1080)
  label,detail=items[0]
  txt(100,229,260,64,label,20,True)
  txt(375,229,805,64,detail,20)
  paired_wrap=any(wrap_estimate(value,20,520)>1 for _,value in items[1:])
  for j,(label,detail) in enumerate(items[1:]):
   x=100+560*j
   line(x,352,520)
   txt(x,381,520,56,label,24,True,'002FA7')
   # Balance short two-line outcomes without changing text or point size.
   width=520
   if '\n' not in detail and wrap_estimate(detail,20,width)==2:
    width=next((w for w in (360,400,440,480,520) if wrap_estimate(detail,20,w)==2),520)
   if graphics is not None:width=portable_outcome_width(detail,width,20)
   height=34 if paired_wrap and wrap_estimate(detail,20,width)==1 else 58
   if wrap_estimate(detail,20,width)==3:height=100
   txt(x,434,width,height,detail,20,top=True)
 elif v=='steps-ledger':
  head(100,108,1080)
  for j,(label,detail) in enumerate(items):
   y=218+j*100
   line(100,y,1080)
   txt(100,y+14,100,68,str(k.get('startAt',1)+j).zfill(2),24,True,'002FA7')
   txt(224,y+14,224,68,label,24,True)
   if detail:txt(484,y+14,680,68,detail,20)
 elif v in ('steps-across','timeline-across'):
  head(110,148,1060)
  width=(1060-40*(len(items)-1))/len(items)
  line(110,330,1060)
  for j,(label,detail) in enumerate(items):
   x=110+j*(width+40)
   if v=='steps-across':
    txt(x,346,width,40,str(k.get('startAt',1)+j).zfill(2),24,True,'002FA7')
    point(x,398,width,label,detail,box=108)
   else:
    txt(x,352,width,50,label,20,True,'002FA7')
    txt(x,412,width,108,detail,16)
 elif v in ('steps-rows','timeline-rows','parent-list'):
  head(110,114,1060)
  pitch=min(112,360//len(items))
  first=284+(360-pitch*len(items))//2
  if v=='steps-rows' and '_stepGrid' in k:first,pitch=k['_stepGrid']
  left=110
  if v=='parent-list':
   line(110,first,264)
   txt(110,first+12,264,100,k['parent'],24,True,'002FA7')
   left=422
  for j,(label,detail) in enumerate(items):
   y=first+j*pitch
   line(left,y,1170-left)
   x=left
   if v=='steps-rows':
    txt(left,y,62,pitch,str(k.get('startAt',1)+j).zfill(2),20,True,'002FA7')
    x+=72
   w=214 if v=='parent-list' else 250
   txt(x,y,w if detail else 1170-x,pitch,label,18,True,'002FA7' if v=='timeline-rows' else '1A1A1A')
   if detail:txt(x+w+30,y,1170-x-w-30,pitch,detail,16)
 elif v=='statement':
  head(140,195,1000)
  line(140,379,1000)
  point(140,410,1000,*items[0],box=104)
 elif v=='pair-columns':
  head(110,168,1060)
  for i,(a,b) in enumerate(items):
   x=110+562*i
   line(x,350,498)
   point(x,378,498,a,b,box=104)
 elif v=='key-rows':
  head(110,124,1060)
  for i,(a,b) in enumerate(items):
   y=292+112*i
   line(110,y,1060)
   txt(110,y+16,280,80,a,20,True)
   txt(430,y+16,740,80,b,16)
 elif v=='metric':
  head(110,138,1060)
  line(110,321,1060)
  txt(110,375,530,62,items[0][0],32,True)
  txt(110,452,530,64,items[0][1],16)
  note=items[1][1]
  width=465
  if '\n' not in note and wrap_estimate(note,16,width)==2:
   width=next((w for w in (320,360,400,440,465) if wrap_estimate(note,16,w)==2),465)
  if width<465:
   txt(705,390,465,36,items[1][0],20,True)
   txt(705,430,width,74,note,16)
  else:point(705,390,465,*items[1])
 elif v=='fork-rows':
  first,pitch=positions
  head(110,top,1060)
  for j,(condition,action,end) in enumerate(k['branches']):
   y=first+j*pitch+(pitch-66)//2
   line(110,first+j*pitch,1060)
   txt(110,y,313,66,condition,20,True,'002FA7')
   txt(470,y,305,66,action,18)
   txt(799,y,42,66,'→',20,True,'002FA7')
   txt(878,y,292,66,end,18,True)
 elif v=='bar-table':
  head(110,135,1060)
  peak=k.get('_bar_peak') or max(float(r[1]) for r in items)
  for j,row in enumerate([k['columns']]+items):
   y=292+66*j
   if j:line(110,y,1060)
   for x,w,t in zip((110,344,967),(210,198,203),row):
    txt(x,y,w,65,t,18,j==0)
   if j and float(row[1])>0:
    if graphics:
     graphics.bar(553,y+24,345*float(row[1])/peak,17)
     continue
    bar=s.Shapes.AddShape(1,553*.75,(y+24)*.75,345*.75*float(row[1])/peak,17*.75)
    bar.Fill.Solid()
    bar.Fill.ForeColor.RGB=rgb('002FA7')
    bar.Line.Visible=0
 elif v=='S04-head':
  head(110,111,1060)
  photo(pics[0],730,289,500,327)
  for j,row in enumerate([k['columns']]+items):
   y=290+j*66
   if j:line(90,y,576)
   for f,t in enumerate(row):txt(90+194*f,y,180,66,t,14,j==0)
 elif v.startswith('S04'):
  x,w=(150,380) if pics else (120,1040)
  if v=='S04-wide' and fits(k['lead'],18,w,2):
   txt(x,110,w,62,k['title'],40,True,'002FA7')
   txt(x,185,w,62,k['lead'],18)
  else:head(x,155,w)
  if v=='S04-wide':
   # Both renderers insert the same native table after the master is saved.
   for r,row in enumerate([k['columns']]+items,1):
    for c,(text,width) in enumerate(zip(row,(333,333,374)),1):
     if wrap_estimate(text,18,width-32)>2:
      raise CapacityError(f'表格第{r}行第{c}列超限，请换版或拆页')
   return
  for j,row in enumerate([k['columns']]+items):
   y=330+j*48
   for f,t in enumerate(row):txt(x+w*[0,.355,.675][f],y,w*.315,48,t,14 if pics else 17,j==0)
   if j<len(items):line(x,y+48,w)
 elif v=='S01':
  head(150,192,380)
  for i,(icon,label) in enumerate(k['features']):
   x,y=150+i%2*194,384+i//2*56
   if icon=='@approved':
    if label!=['模块化设计','符合国家标准','≤ 25 天安装',None,'免维护设计','静音运行'][i]:
     raise ValueError('特点与母稿图标不符，请核对业务含义')
   elif Path(icon).suffix.lower()=='.svg':
    s.Shapes.AddPicture(str(Path(icon).resolve()),0,-1,(x+12)*.75,(y+12)*.75,18,18)
   else:
    if len(icon)>2:raise ValueError('文字图标限两字，或提供相应 SVG')
    txt(x+10,y,32,48,icon,17,True,'002FA7')
   txt(x+48,y,134,48,label,13)
 elif v=='S05-fork':
  if len(k['branches'])==2 and fits(k['title'],40,1120) and fits(k['lead'],18,1120) and all(fits(c,24,198,2) and fits(a,20,496,5) and fits(e,18,304,5) for c,a,e in k['branches']):
   txt(80,100,1120,64,k['title'],40,True,'002FA7')
   txt(80,177,1120,40,k['lead'],18)
   for x,w,t in [(80,198,'条件'),(310,496,'执行方式'),(850,350,'结果')]:
    txt(x,249,w,36,t,18,True)
   for i,(c,a,e) in enumerate(k['branches']):
    y=300+i*166
    line(80,y,1120)
    txt(80,y+12,198,140,c,24,True,'002FA7')
    txt(310,y+12,496,140,a,20)
    txt(850,y+12,304,140,e,18,True)
   return
  first,_=positions
  head(110,top,1060)
  for i,(condition,action,end) in enumerate(k['branches']):
   x=110+555*i
   line(x,first,495)
   txt(x,first+24,495,40,condition,24,True,'002FA7')
   txt(x,first+81,495,80,action,18)
   line(x,first+188,495)
   txt(x,first+206,495,80,end,18,True)
 elif v=='triptych':
  head(90,106,1100)
  for i,path in enumerate(pics):
   x=90+378*i
   photo(path,x,264,344,212 if items else 360)
   if items:point(x,492,344,*items[i],box=104)
 elif v=='photo-rows':
  head(90,106,1100)
  for i,(path,row) in enumerate(zip(pics,items)):
   y=259+130*i
   photo(path,90,y,196,116)
   line(314,y,876)
   txt(314,y+6,876,36,row[0],20,True)
   txt(314,y+44,876,70,row[1],16)
 elif v in ('G18','G18-head'):
  banner=v=='G18-head'
  if banner:head(80,106,1100)
  else:head(80,155,430)
  for i,(a,c) in enumerate(items):
   y= (289+112*i) if banner else (323+91*i)
   metric=bool(re.match(r'^(?:约|超过|近|达到|不少于)?\s*\d',a)) and line_width(a,24)<=415
   txt(80,y,415,34 if metric else 28,a,24 if metric else (20 if fits(a,20,415) else 17),True,'002FA7')
   txt(80,y+36 if metric else y+29,415,48 if metric else 53,c,18 if fits(c,18,415,1) else (16 if metric else 15))
  ratios=[]
  for path in pics:
   with Image.open(path) as im:ratios.append(im.width/im.height)
  total=sum(ratios[1:])
  width=min(660,((370 if banner else 500)+10/total)/(1/ratios[0]+1/total))
  h=width/ratios[0];sub=(width-10)/total
  x=890-width/2;y=(455 if banner else 365)-(h+sub+10)/2
  photo(pics[0],x,y,width,h)
  for i in (1,2):
   photo(pics[i],x,y+h+10,sub*ratios[i],sub)
   x+=sub*ratios[i]+10
 elif v=='two-points':
  head(110,138,1060)
  for i,row in enumerate(items):
   y=308+i*148
   line(110,y,1060)
   txt(110,y+16,1060,40,row[0],20,True)
   txt(110,y+60,960,76,row[1],16)
 elif v=='side-head':
  head(110,111,1060)
  if items:photo(pics[0],594,282,636,358)
  else:photo(pics[0],110,265,1060,375)
  for i,row in enumerate(items):point(90,282+119*i,440,*row)
 elif v in ('paired','paired-wrap'):
  txt(110,120,1060,56,k['title'],40,True,'002FA7')
  if k['lead']:txt(110,187,1060,48,k['lead'],16)
  for i,(path,row) in enumerate(zip(pics,items)):
   x=110+560*i
   if v=='paired-wrap':
    photo(path,x,240,500,240)
    txt(x,489,500,58,row[0],20,True)
    txt(x,552,500,94,row[1],16)
    continue
   with Image.open(path) as im:width=min(500,288*im.width/im.height)
   if width>=405 and (not k['lead'] or fits(k['lead'],16,1060)) and fits(row[0],24,width) and fits(row[1],18,width,2):
    left=x+(500-width)/2
    photo(path,left,249,width,288)
    txt(left,546,width,36,row[0],24,True,'002FA7')
    txt(left,587,width,58,row[1],18,top=True)
    continue
   photo(path,x,250,500,281.25)
   txt(x,545,500,30,row[0],20,True)
   txt(x,580,500,28,row[1],16)
 elif v=='panorama':
  photo(pics[0],50,100,1180,430)
  txt(50,541,1180,62,k['title'],40,True,'002FA7')
  if k['lead']:txt(50,607,1180,36,k['lead'],18 if fits(k['lead'],18,1180) else 16)
 elif v=='portrait':
  photo(pics[0],730,106,480,500)
  head(90,top,570)
  for i,row in enumerate(items):point(90,positions[i][0],570,*row,box=positions[i][1])
 elif v=='wide':
  photo(pics[0],50,100,1180,385)
  head(100,496,1090)
 elif v=='parallel':
  if len(items)==3 and fits(k['title'],40,412,2) and fits(k['lead'],20,376,6) and all(fits(a,24,585) and fits(b,18,585,3) for a,b in items) and not k.get('_roomyBrief'):
   txt(80,147,420,122,k['title'],40,True,'002FA7',top=True)
   txt(80,228 if fits(k['title'],40,412) else 291,376,204,k['lead'],20,top=True)
   for i,(label,body) in enumerate(items):
    y=124+i*171
    line(540,y,660)
    txt(540,y+20,66,42,str(i+1).zfill(2),24,True,'002FA7')
    txt(615,y+20,585,42,label,24,True)
    txt(615,y+73,585,88,body,18,top=True)
   return
  first,detail_h=positions
  head(90,top,1100)
  for i,row in enumerate(items):
   x=90+380*i
   line(x,first,335)
   txt(x,first+12,335,44,str(i+1).zfill(2),24,True,'002FA7')
   if k.get('_roomyBrief'):
    txt(x,first+72,335,36,row[0],24,True)
    txt(x,first+112,335,detail_h,row[1],20)
   else:point(x,first+72,335,*row,box=detail_h)
 elif v=='side':
  head(90,top,445 if items else 480)
  for i,row in enumerate(items):point(90,positions[i][0],440,*row,box=positions[i][1])
 else:
  head(100,280,490)
  for i,row in enumerate(items):
   y=293-(len(items)-1)*70+i*140
   line(663,y-10,530)
   point(663,y,530,*row)
if __name__=='__main__':
 portable=sys.argv[1]=='--portable'
 if portable:del sys.argv[1]
 manuscript=(base64.b64decode(sys.stdin.buffer.read().strip(),validate=True).decode('utf-8-sig')
             if sys.argv[1]=='--flow-stdin' else Path(sys.argv[1]).read_text('utf-8-sig'))
 if sys.argv[2]=='--plan-only':
  build(manuscript)
  sys.exit(0)
 if portable or os.name!='nt':
  build(manuscript,True)
  sys.exit(0)
 try:import pywintypes
 except ImportError:
  build(manuscript,True)
  sys.exit(0)
 import time
 for attempt in range(3):
  try:
   build(manuscript)
   break
  except pywintypes.com_error:
   if Path(sys.argv[2]).exists():raise
   if attempt==2:raise
   time.sleep(2)
