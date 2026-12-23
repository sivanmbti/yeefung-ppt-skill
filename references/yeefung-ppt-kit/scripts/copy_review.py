"""Review only. Never rewrite quoted business data silently."""
import re,json,sys
from pathlib import Path
HAN=r'[\u3400-\u9fff]'
SMALL=set('a an the of in on and but to at for by or nor as via per'.split())
PROTECTED=re.compile(r'https?://[^\s，。]+|www\.\S+|[\w.+-]+@[\w.-]+|\b(?:[A-Za-z]\.){2,}|\b(?:Mr|Mrs|Ms|Dr|Prof|Inc|Ltd|vs)\.|\b\d{4}[-./]\d{1,2}[-./]\d{1,2}\b|\b(?!(?:AM|PM)-\d)[A-Za-z]+[A-Za-z0-9]*-[A-Za-z0-9]+(?:-[A-Za-z0-9]+)*\b|\bAT&T\b|\bProcter & Gamble\b')
def inspect(text,role='body',names=()):
 findings=[]
 def flag(code,reason):
  if not any(v['rule']==code for v in findings):findings.append(dict(rule=code,advice=reason))
 s=text
 for v in sorted(names,key=len,reverse=True):
  if isinstance(v,str) and v:s=s.replace(v,'BRAND')
 s=PROTECTED.sub('BRAND',s)
 zh=bool(re.search(HAN,s))
 if zh and role in ('lead','label','title','subtitle') and s.rstrip().endswith(('。','.')):
  flag('display-stop','中文标题、标签和独立短导语通常省略句末句号。保留句内逗号、引文和必要的技术标点。')
 if role=='lead':role='body'
 if re.search(HAN+r'[A-Za-z0-9]|[A-Za-z0-9]'+HAN,s):flag('mixed-space','中文与英文、数字之间留一个半角空格，正式名称按原文。')
 if re.search(HAN+r'\(|\)'+HAN,s):flag('zh-parens','中文说明及参数标签使用全角括号，例：精度（mm）。')
 if re.search(HAN+r'[,?!;:]|[,?!;:]'+HAN,s):flag('zh-marks','中文句子优先使用全角标点。')
 if re.search(r'（\s|\s）|[ \t]+[，。！？；：、]',s):flag('zh-space','删除中文标点前及全角括号内多余空格。')
 if re.search(r'[ \t]+[.,!?;:]',s):flag('before','英文标点前不留空格。')
 if re.search(r'(?<!\d)[.,!?:;](?=[A-Za-z0-9“"(])|[.,!?:;](?=[A-Za-z“"(])|[.,!?:;][ \t]{2,}|[.,!?][”’](?=[A-Za-z])',s):flag('after','英文标点后接新词时留一个半角空格，小数与时间除外。')
 if re.search(r'\(\s|\s\)|[A-Za-z0-9]\(|\)[A-Za-z0-9]|  +\(|\)  +',s):flag('en-parens','英文括号内侧无空格，外侧与单词间留一个半角空格。')
 if '"' in s or re.search(r"(?<!\w)'|'(?!\w)",s):flag('quotes','英文引语用弯引号，嵌套用弯单引号。')
 if re.search(r"[A-Za-z]'[A-Za-z]|[sS]'(?=\s|$)",s):flag('apostrophe','英文缩写和所有格使用弯撇号 ’。')
 if re.search(r'["”][.,]',s) and (not zh or '"' in s):flag('quote-stop','美式英文句号和逗号通常置于右引号内。')
 if not zh and re.search(r'(?<![\w-])\d+(?:[:.]\d+)?(?: ?[AP]M)?\s*-\s*\d+(?![\w-])|\s–|–\s',s):flag('range','范围使用短破折号 –，两侧不加空格。核实是否为负数或算式。')
 if not zh and re.search(r'\s--?\s|--|\s—|—\s',s):flag('dash','英文插入语使用无空格长破折号 —，保留复合词连字符。')
 if role=='body' and '&' in s:flag('and','正式正文优先用 and，先核对官方名称。')
 if not zh and role in ('title','subtitle'):
  words=list(re.finditer(r"[A-Za-z]+(?:[’'][A-Za-z]+)*",s))
  for i,m in enumerate(words):
   w=m.group()
   if w.isupper() or any(c.isupper() for c in w[1:]):continue
   upper=i in (0,len(words)-1) or w.lower() not in SMALL or s[:m.start()].rstrip().endswith(':')
   if w[0].isupper()!=upper:flag('title-case','复核标题大小写、首尾词、冒号后的首词及短虚词。')
 if role=='body' and not zh:
  if re.search(r'(?:^|[.!?][”’]?\s+)[“(]?[a-z]',s):flag('sentence-case','英文正文句首大写，保留官方品牌写法。')
  if re.search(r'\b[A-Z][a-z]+(?: [A-Z][a-z]*){2,}\b',s):flag('proper-name','核实连续大写词是否为专名，正文一般用句子大小写。')
 return findings
def clarity(items,names=()):
 findings=[]
 seen={}
 patterns=[
  ('filler',r'在当今.{0,18}时代|众所周知|值得一提的是|不难发现|\bin today[’\x27]s (?:fast[- ]paced|rapidly changing)|\bit is worth noting that','直接写发生了什么，保留有意义的时间条件。'),
  ('vague',r'赋能|全方位助力|降本增效|开启.{0,10}新篇章|重塑.{0,8}未来|\b(?:empower(?:s|ing)?|game.chang(?:er|ing)|seamlessly|unlock the potential)\b','具体说明谁在什么环节做了什么。没有依据的效果不要补写。'),
  ('claim',r'行业领先|全球首创|绝对安全|零风险|彻底解决|显著提升|大幅降低|\b(?:world[- ]class|industry[- ]leading|unmatched|risk[- ]free|significantly (?:improve|reduce)\w*)\b','核对比较对象、条件、时间和出处。缺证据时改用可核实事实。'),
  ('formula',r'不仅.{1,32}更是|不是.{1,30}而是|\bnot (?:only|just)\b.{1,65}\bbut (?:also )?','复核转折是否有必要，两个事实可直接陈述。')]
 for key,role,text in items:
  if role not in ('body','lead','title','subtitle','label'):continue
  clean=text
  for name in names:
   if isinstance(name,str) and name:clean=clean.replace(name,' ')
  clean=re.sub(r'https?://\S+|www\.\S+|[\w.+-]+@[\w.-]+',' ',clean)
  def add(code,match,advice):
   findings.append(dict(field=key,text=text,rule=code,fragment=match,advice=advice))
  for code,pat,advice in patterns:
   m=re.search(pat,clean,re.I)
   if m:add(code,m.group(),advice)
  if role not in ('body','lead','subtitle'):continue
  for line in re.split(r'[。！？；\n]|(?<=[.!?])\s+',clean):
   norm=re.sub(r'\s+','',line).strip('.,，').casefold()
   if len(norm)<5:continue
   if norm in seen:add('repeat',line,'与 '+seen[norm]+' 重复，核对能否合并。')
   else:seen[norm]=key
 return findings

def business_checks(d):
 issues=[]
 def flag(field,reason):
  issues.append(dict(field=field,reason=reason))
 if re.search('仅供内部|内部评审|设计稿示例',d.get('source','')):
  flag('source','内部示例，外发前需业务资料替代')
 evidence=d.get('evidence') or []
 for i,(value,label) in enumerate(d['features']):
  ref=evidence[i] if i<len(evidence) else ''
  if not ref.strip() or re.search('待核|待确认|未核实|缺失',ref):
   flag(f'features.{i}',label+' · '+(ref.split(' · ')[-1] or '缺逐项出处'))
 text=''.join(d['description']+d.get('businessNote',[]))+''.join(v+l for v,l in d['features'])
 if 'Glory 6' in d['name'] and re.search(r'(?:单次充电|续航)[^。；，]{0,8}14\s*小时|14\s*小时(?:的)?续航',text):
  flag('duration','每日运行时间不能换算成单次充电续航')
 note=''.join(d.get('businessNote',[]))
 basis=d.get('noteSource','')
 if note and (not basis.strip() or re.search('待核|未核实',basis)):
  flag('businessNote','补充应用说明依据')
 if re.search('假设|示例|未实施',basis) and note and not re.search('假设|示例|假定|举例',note):
  flag('businessNote','请在页面上明确标注假设或示例')
 if d.get('conflicts'):flag('conflicts','资料冲突，核对原件')
 return issues

def review(d):
 fields=[('header','title'),('name','title'),('tag','label'),('source','source')]
 items=[(k,r,d[k]) for k,r in fields]
 items += [('description.'+str(i),'body' if d.get('businessNote') else 'lead',v) for i,v in enumerate(d['description'])]
 items += [('features.'+str(i)+'.label','label',pair[1]) for i,pair in enumerate(d['features'])]
 items += [(f'features.{i}.value','label',v) for i,(v,l) in enumerate(d['features']) if not v.startswith('@')]
 items += [(f'businessNote.{i}','body' if i else 'subtitle',t) for i,t in enumerate(d.get('businessNote',[]))]
 items += [(f'models.{i}','label',t) for i,t in enumerate(d.get('models',[]))]
 risks=business_checks(d)
 findings=[dict(field=k,text=v,**a) for k,r,v in items for a in inspect(v,r,d.get('officialNames',[]))]
 findings.extend(clarity(items,d.get('officialNames',[])))
 return dict(businessReview=risks,checkedFields=len(items),findings=findings,manual=['专名、标题词性与缩写','复合词、数值范围与型号','粗体层级、英文斜体语义及实际换行'],status='内部使用，外发前核对' if risks else '需复核' if findings else '未发现已覆盖的机械问题，仍需语义和渲染复核')
if __name__=='__main__':
 print(json.dumps(review(json.loads(Path(sys.argv[1]).read_text('utf-8-sig'))),ensure_ascii=False,indent=2))


