"""Compose offline presentations from the bundled YeeFung web master."""
import re,html,json,sys,base64,zipfile,hashlib
from pathlib import Path
root=Path(__file__).resolve().parents[1]
def check(test,msg):
 if not test:raise ValueError(msg)
def render():
 master=root/'templates/web-master.html.in'
 if not master.exists():master,=(root/'templates').glob('怡丰品牌演示-*交互版*.html')
 src=master.read_text('utf8')
 before,after=src.split('const assets=',1)
 _,end=json.JSONDecoder().raw_decode(after)
 src=before+'const assets=[]'+after[end:]
 check(hashlib.sha256(src.encode()).hexdigest()=='d3870960726b9f8aee492af4eea4d7bcd17fd18eb6e7dba8f37d9c7769ce5865',
       '网页母稿与当前基线不同，请复核样式与交互后再生成')
 matches=list(re.finditer(r'<section data-source="(\d+)".*?</section>',src,re.S))
 pages={int(m[1]):m[0] for m in matches if m[1]!='20'}
 copy=re.compile(r'(<div class="copy[^"]*">)(.*?)(</div>)',re.S)
 ids=r'<img\b[^>]*?data-id="(\d+)"'
 if sys.argv[1:]==['--list']:
  for n,page in pages.items():
   print(n,json.dumps([html.unescape(re.sub('<[^>]*>','',m[2])) for m in copy.finditer(page)],ensure_ascii=False),re.findall(ids,page))
  return
 check(len(sys.argv)==3,'python scripts/web.py 工作稿.json 演示.html')
 file=Path(sys.argv[1]).resolve()
 data=json.loads(file.read_text('utf-8-sig'))
 rows=data['pages'];check(rows,'请提供页面')
 links={};media=[];output=[];chapter=0
 for i,row in enumerate(rows):
  n=row['source'];check(n in pages,'没有对应母稿')
  links.setdefault(next(j for j,m in enumerate(matches) if int(m[1])==n),i)
 for i,row in enumerate(rows,1):
  n=row['source'];page=pages[n]
  texts=list(row.get('text',[]))
  if n==19:
   check(not texts,'封底只使用官方组合');texts=['智造空间、驱动效率、赋能未来']
  check(len(texts)==len(copy.findall(page)),f'第{i}页文字框数量不匹配，请查看 --list')
  if n==1:texts[2]=str(len(rows))
  if n in (3,9,12,15,17):
   chapter+=1;texts[0]=f'{chapter:02}'
  number={2:1,4:20,5:13,6:3,7:3,8:2,10:3,11:3,13:3,14:3,16:2}.get(n)
  if number is not None:texts[number]=f'{i:02}'
  it=iter(texts)
  def fill(m):
   value=next(it);check(isinstance(value,str) and value.strip(),f'第{i}页有空文字')
   parts=value.splitlines()
   check(len(parts)<=m[2].count('<p'),f'第{i}页段落过多')
   def para(p):
    line=parts.pop(0) if parts else ''
    return p[1]+re.sub(r'(<span[^>]*>).*?</span>',lambda x:x[1]+html.escape(line)+'</span>' if x.start()==0 else '',p[2],flags=re.S)+p[3]
   return m[1]+re.sub(r'(<p\b[^>]*>)(.*?)(</p>)',para,m[2],flags=re.S)+m[3]
  page=copy.sub(fill,page)
  actual=[html.unescape(re.sub('<[^>]*>','',m[2])) for m in copy.finditer(page)]
  check(actual==[''.join(v.splitlines()) for v in texts],f'第{i}页存在未完整写入的文字，请检查母稿')
  def image(m):
   ref=row.get('images',{}).get(m[1]);check(ref,f'第{i}页缺图片 {m[1]}')
   if ref.startswith('@'):
    k=next((a['file'] for a in json.loads((root/'assets/catalog.json').read_text('utf8')) if a['name']==ref[1:]),None)
    check(k,'没有匹配的产品图')
    with zipfile.ZipFile(root/'templates/sales.pptx') as z:raw=(root/'assets/agv.png').read_bytes() if k=='agv.png' else z.read('ppt/media/'+k)
   else:
    path=(file.parent/ref).resolve();check(file.parent in path.parents,'图片必须在工作稿目录内');raw=path.read_bytes()
   typ='png' if raw.startswith(b'\x89PNG') else 'jpeg' if raw.startswith(b'\xff\xd8') else None
   check(typ,'请使用 PNG 或 JPEG')
   uri='data:image/'+typ+';base64,'+base64.b64encode(raw).decode()
   if uri not in media:media.append(uri)
   return m[0][:m.start(1)-m.start()]+str(media.index(uri))+'"'
  page=re.sub(ids,image,page)
  page=re.sub(r'data-to="(\d+)"',lambda m:'data-to="%s"'%links[int(m[1])] if int(m[1]) in links else '',page)
  output.append(page)
 result=src[:matches[0].start()]+''.join(output)+src[matches[-1].end():]
 result=result.replace('const assets=[]','const assets='+json.dumps(media,separators=(',',':')),1)
 result=re.sub('<title>.*?</title>',lambda m:'<title>'+html.escape(data['title'])+'</title>',result,count=1)
 with Path(sys.argv[2]).open('x',encoding='utf8') as f:f.write(result)
if __name__=='__main__':
 try:render()
 except (ValueError,KeyError,OSError) as e:sys.exit(str(e))
