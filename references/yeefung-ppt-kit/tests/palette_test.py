from pathlib import Path
import sys
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'scripts'))
from palette import BASE,check_text,audit
assert BASE['subtle']=='989898'
for fn in [lambda:check_text('正文','707986'),lambda:check_text('正文','002FA7'),
           lambda:check_text('正文','5284E1'),lambda:audit(['AB1234'],'ppt')]:
 try:fn()
 except ValueError:continue
 raise AssertionError('未拦截未授权颜色')
audit(['5284E1','F6F8FC','E5EFFD'],'web')
