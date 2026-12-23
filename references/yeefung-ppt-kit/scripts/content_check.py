from pathlib import Path
import json,sys
from copy_review import review

def summarize(root):
 groups={}
 pages=sorted(root.glob('[0-9][0-9]/data.json'))
 if not pages:raise ValueError('未找到按页存放的 data.json')
 for p in pages:
  d=json.loads(p.read_text('utf-8-sig'))
  audit=review(d)
  (p.parent/'content-check.json').write_text(json.dumps(audit,ensure_ascii=False,indent=2),'utf8')
  for item in audit['businessReview']:
   groups.setdefault((d['name'],item['reason']),[]).append(p.parent.name)
 lines=['# 内容复核摘要','',f'共检查 {len(pages)} 页。只列需要业务判断的事项。未列出的问题仍需对照原始资料，不代表通过外发审核。','']
 for (name,reason),ids in groups.items():
  lines.append(f'- 第 {"、".join(dict.fromkeys(ids))} 页 · {name} · {reason}')
 if not groups:lines.append('本轮规则未发现待核事项。')
 (root/'内容复核摘要.md').write_text(chr(10).join(lines)+chr(10),'utf8')
 return len(groups)

if __name__=='__main__':print(summarize(Path(sys.argv[1])))
