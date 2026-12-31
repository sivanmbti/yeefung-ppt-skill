"""Image arrangements using the employee canvas geometry and text styles."""
from pathlib import Path
from PIL import Image
from native_charts import A,P,xml
from lxml import etree as E


def prepare(block,base):
    design=block.pop('design',None)
    if design is None:return []
    count={'process':3,'cases':4}.get(design)
    if not count:raise ValueError('未知图文组合 '+str(design))
    if set(block)-{'heading','title','source','lead','items','photos','views','purpose'}:
        raise ValueError('图文组合不能混用其他页面字段')
    photos=block.get('photos',[])
    rows=block.pop('items',[])
    views=block.pop('views',[None]*count)
    if not all(isinstance(x,list) and len(x)==count for x in (photos,rows,views)):
        raise ValueError(f'{design} 需要 {count} 组对应的原图和文字，缺图请换版，多余内容请分页')
    boxes={'title':[80,104,1120,64]}
    if block.get('lead'):boxes['lead']=[80,178,1120,32]
    elements=[]
    def field(style,text,box):
        boxes['text'+str(len(elements))]=box
        elements.append([style,text])
    specs=[]
    for i,(ref,row,view) in enumerate(zip(photos,rows,views)):
        if not isinstance(row,list) or len(row)!=2 or not all(isinstance(t,str) and t.strip() for t in row):
            raise ValueError('每组必须有标题和说明')
        if design=='process':
            x=80+380*i
            frame=[x,238,356,208]
            field('accent',str(i+1).zfill(2),[x,470,52,42])
            field('label',row[0],[x+60,470,296,42])
            field('body',row[1],[x,520,356,76])
        else:
            x=80+(i%2)*576
            y=(233 if block.get('lead') else 201)+(i//2)*216
            frame=[x,y,272,174]
            field('label',row[0],[x+296,y+36,244,58])
            field('subhead',row[1],[x+296,y+102,244,40])
        boxes['photo'+str(i)]=frame
        if view is not None:
            if not isinstance(ref,str) or not isinstance(view,list) or len(view)!=4 or any(type(v)!=int for v in view):
                raise ValueError('取景需要本地原图及四个像素边界')
            with Image.open(base/ref) as im:width,height=im.size
            l,t,r,b=view
            if not (0<=l<r<=width and 0<=t<b<=height):raise ValueError('图片取景超出原图')
            specs.append((frame,(l/width,t/height,1-r/width,1-b/height),(r-l)/(b-t)))
        else:specs.append(None)
    block.update(elements=elements,canvas={design:boxes})
    return specs


def set_views(data,specs):
    # Leave source files untouched. Only the PowerPoint viewport changes.
    if not specs:return data
    slide=E.fromstring(data)
    pics=[p for p in slide.iter(P+'pic') if p.find('.//'+P+'cNvPr').get('name','').startswith('原图 ')]
    if len(pics)!=len(specs):raise ValueError('照片槽位数变化')
    for pic,spec in zip(pics,specs):
        if not spec:continue
        (x,y,w,h),crop,ratio=spec
        width=min(w,h*ratio)
        height=width/ratio
        tr=pic.find('./'+P+'spPr/'+A+'xfrm')
        for tag,keys,values in [('off',('x','y'),(x+(w-width)/2,y+(h-height)/2)),('ext',('cx','cy'),(width,height))]:
            for key,v in zip(keys,values):tr.find(A+tag).set(key,str(round(9525*v)))
        fill=pic.find(P+'blipFill')
        fill.insert(1,E.Element(A+'srcRect',{k:str(round(v*100000)) for k,v in zip('ltrb',crop)}))
    return xml(slide)
