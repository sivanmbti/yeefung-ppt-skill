"""单次资料选材。Agent 选原文行，程序保留原句并核对输出。"""
import re,json,sys
from pathlib import Path
from copy_review import review
from family import choose
from product_cards import validate,generate

def compact(t):
 return re.sub(r'\s+','',t)

def extract(text):
 # 只接受带明确标签与单位的单值短句。相邻限定语、表格及长句由 Agent 复核。
 rows={}; pending=[]; conflicts=set()
 pattern=r'([一-龥]{2,14})[：:]?([±≤≥]?\d+(?:[.,]\d+)*)(mm|kg|吨|t|m/s|V|小时|人|天|°)'
 lines=text.splitlines()
 for i,line in enumerate(lines,1):
  for chunk in re.split('[，；。]',compact(line)):
   if not re.search(r'\d',chunk):continue
   m=re.fullmatch(pattern,chunk)
   rot=re.fullmatch(r'(\d+)°旋转',chunk)
   if i<len(lines) and re.match(r'^[（(]|^(?:仅限|可选|条件|注[:：])',lines[i].strip()):m=rot=None
   if rot:key,num,unit='旋转',rot[1],'°'
   elif m:key,num,unit=m.groups()
   else:
    if i>1:pending.append([i,chunk])
    continue
   if re.search('可选|假设|示例|待核|不含|不适用|工况|仅限|约$|超过$',key):
    pending.append([i,chunk]);continue
   key={'最快行驶速度可达':'最高行驶速度','旋转':'旋转角度'}.get(key,key)
   val=num+('' if unit=='°' else ' ')+unit
   if key in rows and rows[key][0]!=val:
    # Only ignore trailing decimal zeros, preserving sign, limits and units.
    def canonical(value):
     return re.sub(r'([.][0-9]+)(?= )',lambda m:m[0].rstrip('0').rstrip('.'),value)
    if canonical(rows[key][0])==canonical(val):continue
    conflicts.add(key)
   rows[key]=[val,i,line]
 if conflicts:raise ValueError('同名参数存在差异，需核对型号和工况：'+'、'.join(sorted(conflicts)))
 return rows,pending

def prepare(b,folder):
 text=(folder/b['material']).read_text('utf-8-sig')
 lines=text.splitlines()
 def line(n):
  if type(n)!=int or not 1<=n<=len(lines) or not lines[n-1].strip():raise ValueError('缺少原文行')
  return lines[n-1].strip()
 if not compact(b['product']) or compact(b['product'])!=compact(line(b['productLine'])):raise ValueError('产品名称与原件不符')
 goal=b['goal'].strip();aud=((b.get('audience') or '').strip() or '客户')
 if not goal or not aud:raise ValueError('缺少对象或汇报目的')
 if b.get('conflicts'):raise ValueError('资料冲突，需核对原件')
 rows,pending=extract(text)
 routes=[r for r in b['routes'] if any(t and t in goal for t in r['terms'])]
 if len(routes)!=1:raise ValueError('目的未匹配唯一取材方向')
 r=routes[0]
 density=b.get('density','标准')
 if density not in ('标准','详版'):raise ValueError('检查版本')
 options=[v for v in r['views'] if v['audience']==aud and v.get('density','标准')==density]
 if len(options)!=1:raise ValueError('没有匹配受众和密度的取材依据')
 v=options[0]
 if not v.get('reason'):raise ValueError('缺少取舍理由')
 changes=[];use=list(dict.fromkeys(v['use']))
 if len(use)!=len(v['use']):changes.append('合并重复指标')
 missing=[n for n in use if n not in rows]
 if missing:raise ValueError('缺少可核对的数值或条件：'+'、'.join(missing))
 source=b['source']
 def cite(n):return f'{source} · 摘录第 {n} 行'
 def paragraph(group):
  final=[]
  for item in group:
   raw=item['text'].strip()
   refs=[line(n) for n in item['lines']]
   if not refs:raise ValueError('段落缺少依据')
   if item.get('quote'):
    if raw not in ''.join(refs):raise ValueError('引文与原件不一致')
   else:
    clean=re.sub('^(众所周知|值得一提的是|不难发现)[，,]','',raw)
    if clean!=raw:changes.append('删除空泛开场：'+raw)
    raw=clean
    if raw in final:
     changes.append('合并重复句：'+raw);continue
   for ref in refs:
    if any(c in ref and c not in raw for c in ('仅限','可选','不支持','不得','禁止','需另购')):
     raise ValueError('需保留原文限定条件：'+ref)
   if any(n not in re.findall(r'[±≤≥]?\d+(?:[.,]\d+)*',' '.join(refs)) for n in re.findall(r'[±≤≥]?\d+(?:[.,]\d+)*',raw)):
    raise ValueError('段落数字与引用不符：'+raw)
   for token in re.findall(r'[±≤≥]?\d+(?:[.,]\d+)*(?:mm|kg|吨|t|m/s|V|小时|人|天|°)',compact(raw)):
    if not any(re.search(r'(?<![±≤≥0-9.,])'+re.escape(token)+r'(?![a-zA-Z])',compact(ref)) for ref in refs):raise ValueError('数字单位与原件不一致')
   final.append(raw)
  return final
 d=dict(layout='YF-PRODUCT-01',variant='cards',name=b['product'],header='产品介绍 · '+r['topic'],
        tag=b['category'],description=paragraph(v['lead']),source=source,image=b['image'],
        features=[[rows[n][0],n] for n in use],evidence=[cite(rows[n][1]) for n in use])
 if density=='详版':
  if not v.get('note'):raise ValueError('缺少详版说明依据')
  d.update(businessNote=paragraph(v['note']),noteSource='、'.join(cite(n) for t in v['note'] for n in t['lines']),noteRole='decision')
 if b.get('distribution')=='external':d['distribution']='external'
 d['family']=choose(d)
 log=dict(goal=goal,audience=aud,reason=v['reason'],density=density,source=source,
          selected={n:rows[n] for n in use},omitted=[n for n in rows if n not in use],
          paragraphs=[dict(t,original=[line(n) for n in t['lines']]) for t in v['lead']+v.get('note',[])],
          pending=pending,changes=changes)
 return d,log

def run(b,folder):
 def save(name,obj):(folder/name).write_text(json.dumps(obj,ensure_ascii=False,indent=2),'utf8')
 try:
  d,log=prepare(b,folder)
  save('selection.json',log)
  if b.get('distribution')=='external' and log['pending'] and not b.get('pendingReview'):
   raise ValueError('存在未解析的数值片段，外发前核对相关性及条件')
  validate(d,folder)
  audit=review(d)
  checks={'事实':'已核对参数原句和导语数字，语义由 Agent 对照原件',
          '业务':'已匹配原文型号，场景须核对用途',
          '条件':audit['businessReview'] or '未选片段另列，复核相关限制',
          '表达':audit['findings'] or '规则未发现异常',
          '目的':log['reason'],'版面':'字段宽度和行数通过，需查看渲染'}
  save('six-checks.json',checks)
  if any(x['rule']=='claim' for x in audit['findings']):raise ValueError('存在待核实的效果承诺')
  save('data.json',d)
  generate(d,folder)
  save('status.json',dict(generated=True,review='内部预览，待核项见 selection.json 和 six-checks.json'))
 except (ValueError,KeyError,OSError,TypeError) as e:
  save('status.json',dict(generated=False,reason=str(e),review='待核实，不得沿用旧结果'))
  raise
 return d,log

if __name__=='__main__':
 path=Path(sys.argv[1])
 run(json.loads(path.read_text('utf-8-sig')),path.parent)
