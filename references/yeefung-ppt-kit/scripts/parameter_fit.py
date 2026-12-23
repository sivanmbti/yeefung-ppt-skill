"""Preflight the V3 two-column parameter layout. No content is removed."""
import json
import sys
from pathlib import Path
from fill import text_width

def check(groups):
    if not isinstance(groups,list) or len(groups)!=3:
        return '缺失或分组不符：按实际主题重组或换版'
    full=False
    for i,(group,limit,width) in enumerate(zip(groups,(5,5,3),(518,518,1100)),1):
        if not isinstance(group,dict) or not isinstance(group.get('rows'),list) or not group['rows']:
            return f'缺失：第{i}组无内容，换版或补证'
        def fits(t,w,z,b=False):
            return text_width({'family':'D','fontMode':'office'},t,z,b)<=w and len(t.splitlines())==1 and not any(c in t for c in '\r\n\t')
        title=group.get('title')
        if not isinstance(title,str) or not title.strip():
            return f'缺失：第{i}组标题'
        if len(group['rows'])>limit or not fits(title,width,18,True):
            return f'超限：第{i}组重组或拆页'
        full |= len(group['rows'])==limit
        for j,row in enumerate(group['rows'],1):
            if not isinstance(row,list) or len(row)!=2 or not all(isinstance(t,str) and t.strip() for t in row):
                return f'缺失：第{i}组第{j}行，回查资料'
            if not fits(row[0],144,16) or not fits(row[1],width-152,16):
                return f'超限：第{i}组第{j}行，移至通栏或拆页'
    return '极限' if full else '正常'

if __name__=='__main__':
    result=check(json.loads(Path(sys.argv[1]).read_text('utf-8-sig')))
    print(result)
    sys.exit(int(result not in ('正常','极限')))
