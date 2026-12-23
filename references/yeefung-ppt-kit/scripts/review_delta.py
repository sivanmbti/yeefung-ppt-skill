"""Compare actual PowerPoint exports. No API calls or slide edits."""
from pathlib import Path
import argparse, hashlib, json

def compare(current, previous=None):
    def read(folder):
        return json.loads((folder/'metrics.json').read_text('utf-8-sig'))['pages']
    pages=read(current)
    if not pages:
        raise ValueError('当前导出没有页面')
    if previous and current.resolve()==previous.resolve():
        raise ValueError('请使用独立的历史审稿目录')
    try:
        old=read(previous) if previous else []
    except (OSError,ValueError,TypeError,KeyError):
        old=[]
    if not isinstance(old,list):
        old=[]
    def digest(p):
        return hashlib.sha256(p.read_bytes()).digest()
    same=[]
    for i,page in enumerate(pages,1):
        name=f'P{i:02}.png'
        now=digest(current/name)
        if i<=len(old) and page==old[i-1]:
            try:
                if now==digest(previous/name):
                    same.append(i)
            except OSError:
                pass
    full=sorted(set(range(1,len(pages)+1))-set(same))
    adjacent=sorted(set(same)&{i+d for i in full for d in (-1,1)})
    if len(old)>len(pages) and len(pages) in same and len(pages) not in adjacent:
        adjacent.append(len(pages))
    return dict(pages=len(pages),prior_pages=len(old),inspect=full,context=adjacent,
                reuse=sorted(set(same)-set(adjacent)),token_usage=None)

if __name__=='__main__':
    parser=argparse.ArgumentParser()
    parser.add_argument('current',type=Path)
    parser.add_argument('--reviewed',type=Path)
    args=parser.parse_args()
    print(json.dumps(compare(args.current,args.reviewed)))
