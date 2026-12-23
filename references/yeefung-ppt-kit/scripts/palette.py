import json
from pathlib import Path
from types import MappingProxyType

data=json.loads((Path(__file__).resolve().parents[1]/'references/palette.json').read_text('utf8'))
BASE=MappingProxyType({key:value[1:] for key,value in data['base'].items()})
STYLE=data['components']

def check_text(name,color):
 if color not in {BASE[r] for r in ('accent','ink','muted','subtle','paper')}:
  raise ValueError('未授权文字颜色 '+name+' '+color)
 if color==BASE['accent'] and not name.startswith(('产品名称','数值','体验序号','体验标题')):
  raise ValueError('非重点文字误用品牌色 '+name)

def audit(colors,medium):
 allowed=set(BASE.values())
 for key in ('titleEnd','pillEnd','card','stripe',medium+'Wash'):
  values=STYLE[key]
  allowed.update(v[1:] for v in (values if isinstance(values,list) else [values]))
 unknown={c.upper() for c in colors}-allowed
 if unknown:raise ValueError('色板外颜色 '+str(sorted(unknown)))
