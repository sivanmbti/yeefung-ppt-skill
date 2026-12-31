"""Small authoring API for one-off page programs. Produces data, never loads user code."""
from pathlib import Path
from lxml import etree as E

# Body styles shared with the existing PowerPoint route. Size in design pixels.
STYLES = {'title':(40,True,'002FA7'), 'lead':(16,False,'1A1A1A'),
          'label':(20,True,'1A1A1A'), 'body':(16,False,'1A1A1A'),
          'accent':(24,True,'002FA7'), 'note':(14,False,'1A1A1A'),
          'subhead':(18,True,'002FA7')}


class Page:
    """Lay out original evidence; furniture, fonts and colors stay with the renderer."""
    def __init__(self,heading,source,title,box,*,purpose='detail',name='custom'):
        self.boxes = {'title':list(box)}
        self.data = dict(heading=heading,source=source,title=title,purpose=purpose,
                         canvas={name:self.boxes},elements=[],photos=[],lines=[])

    def text(self,text,box,style='body'):
        if style not in STYLES or style in ('title','lead'):
            raise ValueError('请选择正文样式，页内只有一个主标题')
        key = 'text'+str(len(self.data['elements']))
        self.data['elements'].append([style,text])
        self.boxes[key] = list(box)

    def photo(self,path,box):
        key = 'photo'+str(len(self.data['photos']))
        self.data['photos'].append(str(Path(path).resolve()))
        self.boxes[key] = list(box)

    def line(self,x1,y1,x2,y2,kind='rule'):
        self.data['lines'].append([x1,y1,x2,y2,kind])

    def block(self):
        from copy import deepcopy
        return deepcopy(self.data)


def validate_lines(lines, boxes):
    """Only orthogonal native segments, never across text or image frames."""
    if not isinstance(lines,list):raise ValueError('线段格式错误')
    for row in lines:
        if not isinstance(row,list) or len(row)!=5:raise ValueError('线段须提供两个端点及用途')
        x,y,u,v,kind = row
        if (kind not in ('rule','link','arrow') or not all(type(n) is int for n in row[:4])
                or (x==u)==(y==v) or min(x,u)<50 or max(x,u)>1230 or min(y,v)<104 or max(y,v)>647):
            raise ValueError('线段需在正文范围内，使用水平或垂直方向')
        for left,top,w,h in boxes.values():
            if (min(x,u)<left+w+3 and max(x,u)>left-3 and
                    min(y,v)<top+h+3 and max(y,v)>top-3):
                raise ValueError('线段穿过正文框或与内容过近')


def insert_lines(slide, lines):
    """Place diagram paths behind the text as individually editable DrawingML objects."""
    from native_charts import A,P
    tree = slide.find('.//'+P+'spTree')
    ident = max(int(n.get('id')) for n in tree.iter(P+'cNvPr'))
    sub = E.SubElement
    for i,(x,y,u,v,kind) in enumerate(lines,1):
        shape = E.Element(P+'cxnSp')
        nv = sub(shape,P+'nvCxnSpPr')
        sub(nv,P+'cNvPr',id=str(ident+i),name='YF-path-'+str(i))
        sub(nv,P+'cNvCxnSpPr')
        sub(nv,P+'nvPr')
        sp = sub(shape,P+'spPr')
        tr = sub(sp,A+'xfrm')
        if u<x:tr.set('flipH','1')
        if v<y:tr.set('flipV','1')
        sub(tr,A+'off',x=str(min(x,u)*9525),y=str(min(y,v)*9525))
        sub(tr,A+'ext',cx=str(abs(x-u)*9525),cy=str(abs(y-v)*9525))
        sub(sub(sp,A+'prstGeom',prst='line'),A+'avLst')
        ln = sub(sp,A+'ln',w='9525' if kind=='rule' else '19050')
        sub(sub(ln,A+'solidFill'),A+'srgbClr',val='E6E6E6' if kind=='rule' else '002FA7')
        if kind=='arrow':sub(ln,A+'tailEnd',type='triangle',w='med',len='med')
        tree.insert(1+i,shape)

