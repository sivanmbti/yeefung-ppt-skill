"""Mixed evidence cards, opt-in. Never infer product facts from another page."""
import io,json,zipfile,re
from PIL import Image
from fill import line_count,lead_rows,boxes,text_width,metric_width,metric_runs,ppt,web,assets,require
from copy_review import review
from family import emphasis,emphasis_issues

ICONS={'@0':'模块化设计','@1':'符合国家标准','@2':'≤ 25 天安装','@4':'免维护设计','@5':'静音运行'}

def validate(d,folder):
 def valid(t):
  return isinstance(t,str) and bool(t.strip()) and all(ord(c)>=32 for c in t)
 if d.get('family'):
  from family import choose
  require(choose(d)==d['family'],'请依据实际内容重新选版')
 require(d.get('layout')=='YF-PRODUCT-01','版式错误')
 for key in ('name','header','tag','source','image'):
  require(valid(d.get(key)),'缺失 '+key)
 desc=d.get('description')
 note=d.get('businessNote',[])
 if 'businessNote' in d:
  require(d.get('family') and isinstance(note,list) and 2<=len(note)<=3 and all(map(valid,note)),'缺失业务小标题或说明')
  require(valid(d.get('noteSource')),'缺失业务说明依据')
 require(isinstance(desc,list) and 1<=len(desc)<=(4 if note else 2) and all(map(valid,desc)),'缺失导语或行数超限')
 if d.get('family'):
  limit=4 if note else 1 if d['family']=='F' else 2
  require(lead_rows(d)<=limit,'超限 导语，请精简或拆页，保留限定条件')
 feats=d.get('features')
 require(isinstance(feats,list) and len(feats)>=2,'缺失亮点，少于两项请改用介绍页')
 require(len(feats)<=6,'超限，按决策主题拆页并保留来源')
 require(all(isinstance(p,list) and len(p)==2 and all(map(valid,p)) for p in feats),'缺失特性内容')
 require(len({l.strip() for v,l in feats})==len(feats),'指标重复')
 evidence=d.get('evidence')
 require(isinstance(evidence,list) and len(evidence)==len(feats) and all(map(valid,evidence)),'缺失逐项出处')
 uta=bool(re.search(r'优塔|\bUTA\b',d['name'],re.I))
 if uta:
  text=' '.join([d['header'],d['tag'],*desc,*note,*[t for p in feats for t in p]])
  require('停车' in text or '车位' in text,'优塔需说明停车用途')
  require(not re.search('汽车展厅|交付中心|经销商|展车',text),'请复核优塔定位，通用页不套汽车物流场景')
 require(not any(k in d for k in ('iconSet','iconStyle','iconUrl','icons')),'外部图标未通过组件审核')
 for v,l in feats:
  require(not re.search(r'[\U0001F300-\U0001FAFF⚡⭐✅✔★🔧\uE000-\uF8FF]',v+l),'卖点不得混入表情或图标字体')
  if v=='@semantic':
   from fill import icon_id
   require(icon_id(l) and not any(a.startswith('@') and a!='@semantic' for a,b in feats),'图标语义缺失或图标家族混用')
  elif v.startswith('@'):
   require(uta and ICONS.get(v)==l,'图标与产品语义不匹配')
 if any(v.startswith('@') and v!='@semantic' for v,l in feats):
  require(uta and '示例' in d['source'],'旧稿图标限优塔示例，正式页请改用有据参数或文字')
 require(d.get('tagStyle','gradient') in ('solid','gradient'),'标签样式错误')
 builtin=d['image']=='@uta'
 if builtin:
  require(d['name']=='怡丰优塔 UTA' and '示例' in d['source'],'模板图仅用于优塔示例')
  with zipfile.ZipFile(assets/'base.pptx') as z:img=z.read('ppt/media/image13.png')
 else:
  path=folder/d['image']
  require(path.is_file(),'缺失主图，改用有依据的流程或补充图片')
  img=path.read_bytes()
 with Image.open(io.BytesIO(img)) as im:
  require(im.format in ('PNG','JPEG'),'请提供 PNG 或 JPEG')
  if d.get('window'):
   x,y,w,h=d['window']
   require(0<=x<x+w<=im.width and 0<=y<y+h<=im.height and 1<=w/h<=(16/9 if d.get('family')=='F' else 713/401),'超限，检查主图窗口及文字净空')
  else:
   require(im.width>=im.height and d.get('family')!='F','需核实主图展示窗口')
  if d.get('businessNote') and not d.get('window'):d['_photoSize']=im.size
  im.verify()
 for n,t,x,y,w,h,z,bold,*_ in boxes(d):
  if n in ('导语正文','业务说明正文'):
   require(line_count(d,t,w,z)*(24 if z==16 else 20)<=h,'超限 '+n+'，请精简或拆页')
   continue
  require(all((metric_width(d,line) if metric_runs(d,n,line) else text_width(d,line,z,bold))<=w for line in t.splitlines()),'超限 '+n+'，精简或换版，保留数字和限定语')
 return img

def generate(d,folder):
 def save(name,obj):
  (folder/name).write_text(json.dumps(obj,ensure_ascii=False,indent=2),'utf8')
 try:
  img=validate(d,folder)
  audit=review(d)
  save('copy-review.json',audit)
  if d.get('distribution')=='external' and audit['businessReview']:
   raise ValueError('需业务核实，停止外发稿生成。请查 copy-review.json')
 except (ValueError,OSError) as e:
  save('fit-report.json',dict(generate=False,reason=str(e),state='缺失状态' if '缺失' in str(e) else '超限处理' if '超限' in str(e) else '需复核'))
  raise
 audit["emphasis"]=emphasis(d)
 audit["emphasis"]["warnings"]=emphasis_issues(d,boxes(d))
 save('copy-review.json',audit)
 out=ppt(d,img)
 page=web(d,img)
 (folder/'result.pptx').write_bytes(out)
 (folder/'result.html').write_text(page,'utf8')
 state='极限状态' if len(d['features'])==(4 if d.get('family')=='F' else 6) else '正常状态'
 save('fit-report.json',dict(generate=True,state=state,reason='需人工复核资料适用范围与投影效果'))
 save('checks.json',dict(features=len(d['features']),sources=d['evidence'],status='内部试排，未核实外发依据'))

def align_series(pages):
 """Resolve all title wraps before laying out a contiguous product series."""
 from family import anchor_limit,choose
 from fill import title
 if not pages:raise ValueError('缺失：系列为空')
 for d in pages:
  require(choose(d)==d.get('family'),'请先确定系列各页版式')
 top=min(anchor_limit(d,len(title(d,'name')[0])) for d in pages)
 require(top>=128,'超限：拆分最高页面后重排系列')
 return [dict(d,seriesTop=top) for d in pages]
