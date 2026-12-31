"""Render the existing body plan without COM. Keep the approved layout and its master."""
from copy import deepcopy
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
from lxml import etree as E
from PIL import Image
from native_charts import A, P, R, CT, REL, xml

RID = '{'+R+'}id'
SUB = E.SubElement


def coords(node, x, y, w, h):
    tr = SUB(node,A+'xfrm')
    x,y,w,h = [str(round(v*9525)) for v in (x,y,w,h)]
    SUB(tr,A+'off',x=x,y=y)
    SUB(tr,A+'ext',cx=w,cy=h)


def shape(parent, kind, name, box):
    obj = SUB(parent,P+kind)
    ident = str(1+max(int(el.get('id')) for el in parent.iter(P+'cNvPr')))
    tag = kind[0].upper()+kind[1:]+'Pr'
    nv = SUB(obj,P+'nv'+tag)
    SUB(nv,P+'cNvPr',id=ident,name=name+' '+ident)
    c = SUB(nv,P+'cNv'+tag)
    if kind=='sp' and name=='正文':c.set('txBox','1')
    SUB(nv,P+'nvPr')
    prop = SUB(obj,P+'spPr')
    coords(prop,*box)
    SUB(SUB(prop,A+'prstGeom',prst='line' if kind=='cxnSp' else 'rect'),A+'avLst')
    return obj,prop


def color(node, val):
    SUB(SUB(node,A+'solidFill'),A+'srgbClr',val=val)


class Page:
    def __init__(self, slide, links, number, wrap, overflow):
        self.slide = deepcopy(slide)
        self.tree = self.slide.find('.//'+P+'spTree')
        self.links = deepcopy(links)
        self.media = {}
        self.number = number
        self.wrap = wrap
        self.overflow = overflow

    def text(self,x,y,w,h,value,size=16,bold=False,ink='1A1A1A',top=False):
        if value and self.wrap(str(value),size,w)*size*1.2 > h+2:
            raise self.overflow(f'第{self.number}页 {size}px 文字预计超限，请换版或拆页')
        obj,prop = shape(self.tree,'sp','正文',(x,y,w,h))
        SUB(prop,A+'noFill')
        SUB(SUB(prop,A+'ln'),A+'noFill')
        body = SUB(obj,P+'txBody')
        SUB(SUB(body,A+'bodyPr',wrap='square',anchor='t' if top else 'ctr',lIns='0',tIns='0',rIns='0',bIns='0'),A+'noAutofit')
        SUB(body,A+'lstStyle')
        for line in str(value).replace('\r\n','\n').replace('\r','\n').split('\n'):
            para = SUB(body,A+'p')
            SUB(SUB(para,A+'pPr',algn='l'),A+'buNone')
            run = SUB(para,A+'r')
            attr = SUB(run,A+'rPr',lang='zh-CN',sz=str(round(size*75)),b='1' if bold else '0')
            color(attr,ink)
            SUB(attr,A+'latin',typeface='Arial')
            SUB(attr,A+'ea',typeface='微软雅黑')
            SUB(run,A+'t').text = line

    def photo(self,path,x,y,w,h):
        with Image.open(path) as im:
            if im.format not in ('PNG','JPEG') or im.getexif().get(274,1)!=1 or getattr(im,'is_animated',False):
                raise ValueError('免 Office 路径只接收方向已校正的静态 PNG 或 JPEG')
            ext = im.format.lower()
            ratio = im.width/im.height
        width = min(w,h*ratio)
        height = width/ratio
        name = f'photo{self.number}_{len(self.media)}.{ext}'
        rid = 'rId'+name.split('.')[0]
        self.media['ppt/media/'+name] = Path(path).read_bytes()
        SUB(self.links,REL+'Relationship',Id=rid,Type=R+'/image',Target='../media/'+name)
        obj,prop = shape(self.tree,'pic','原图',(x+(w-width)/2,y+(h-height)/2,width,height))
        fill = E.Element(P+'blipFill')
        SUB(fill,A+'blip',{'{'+R+'}embed':rid})
        SUB(SUB(fill,A+'stretch'),A+'fillRect')
        obj.insert(1,fill)

    def line(self,x,y,width,arrow=False):
        _,prop = shape(self.tree,'cxnSp','连接线' if arrow else '分隔线',(x,y,width,0))
        ln = SUB(prop,A+'ln',w='19050' if arrow else '9525')
        color(ln,'E6E6E6')
        if arrow:SUB(ln,A+'tailEnd',type='triangle')

    def bar(self,x,y,w,h):
        _,prop = shape(self.tree,'sp','数据条',(x,y,w,h))
        color(prop,'002FA7')
        SUB(SUB(prop,A+'ln'),A+'noFill')


def retain(node, tags):
    for child in list(node):
        if child.tag not in tags:node.remove(child)


def render(src, dest, blocks, roles, alternatives, body, wrap, overflow, linked):
    # Never copy the source's sample slides, notes, properties or unrelated media.
    with ZipFile(src) as z:
        def read(name):return E.fromstring(z.read(name))
        main = read('ppt/presentation.xml')
        types = read('[Content_Types].xml')
        slide = read('ppt/slides/slide4.xml')
        links = read('ppt/slides/_rels/slide4.xml.rels')
        files = {n:z.read(n) for n in (
            'ppt/theme/theme1.xml','ppt/slideLayouts/slideLayout7.xml',
            'ppt/slideLayouts/_rels/slideLayout7.xml.rels','ppt/media/image1.png','ppt/media/image2.svg')}
        master = read('ppt/slideMasters/slideMaster1.xml')
        refs = read('ppt/slideMasters/_rels/slideMaster1.xml.rels')
    for el in list(master.find(P+'sldLayoutIdLst')):
        if el.get(RID)!='rId7':el.getparent().remove(el)
    for ref in list(refs):
        if ref.get('Id') not in ('rId7','rId12'):refs.remove(ref)
    files['ppt/slideMasters/slideMaster1.xml'] = xml(master)
    files['ppt/slideMasters/_rels/slideMaster1.xml.rels'] = xml(refs)
    retain(main,{P+n for n in ('sldMasterIdLst','sldIdLst','sldSz','notesSz','defaultTextStyle')})
    slides = main.find(P+'sldIdLst')
    slides.clear()
    tree = slide.find('.//'+P+'spTree')
    retain(slide.find(P+'cSld'),{P+'bg',P+'spTree'})
    for obj in list(tree):
        if obj.tag not in (P+'nvGrpSpPr',P+'grpSpPr') and obj.find('.//'+P+'cNvPr[@name="怡丰横标"]') is None:
            tree.remove(obj)
    for ref in list(links):
        if ref.get('Id') not in ('rId1','rId3','rId4'):links.remove(ref)
    root = E.Element(REL+'Relationships',nsmap={None:REL[1:-1]})
    SUB(root,REL+'Relationship',Id='rId1',Type=R+'/officeDocument',Target='ppt/presentation.xml')
    files['_rels/.rels'] = xml(root)
    rels = E.Element(REL+'Relationships',nsmap={None:REL[1:-1]})
    SUB(rels,REL+'Relationship',Id='rId1',Type=R+'/slideMaster',Target='slideMasters/slideMaster1.xml')
    repairs=[]
    for i,b in enumerate(blocks,1):
        role = roles[i-1]
        if role=='S01':raise ValueError('S01 原版图标需使用桌面路径')
        history=[]
        for candidate in ([role] if linked(i-1) else alternatives[i-1]):
            page = Page(slide,links,i,wrap,overflow)
            page.text(50,45,910,34,b['heading'],16,True)
            page.line(50,671,1180)
            page.text(50,681,1060,24,b['source'],12,False,'989898')
            page.text(1204,681,26,24,str(i).zfill(2),14,False,'989898')
            try:
                body(b,candidate,page.text,page.photo,page.line,page)
            except overflow as err:
                history.append(dict(role=candidate,reason=str(err)))
                continue
            roles[i-1]=candidate
            break
        else:raise overflow(history[-1]['reason'])
        if history:repairs.append(dict(page=i,original=role,selected=candidate,attempts=history,changed=True))
        rid = 'rId'+str(i+1)
        SUB(slides,P+'sldId',{'id':str(255+i),RID:rid})
        SUB(rels,REL+'Relationship',Id=rid,Type=R+'/slide',Target=f'slides/slide{i}.xml')
        files[f'ppt/slides/slide{i}.xml']=xml(page.slide)
        files[f'ppt/slides/_rels/slide{i}.xml.rels']=xml(page.links)
        files.update(page.media)
    files['ppt/presentation.xml']=xml(main)
    files['ppt/_rels/presentation.xml.rels']=xml(rels)
    for item in list(types):
        if item.tag==CT+'Override' and (item.get('PartName')[1:] not in files or item.get('PartName').startswith('/ppt/slides/')):
            types.remove(item)
    for i in range(1,len(blocks)+1):
        SUB(types,CT+'Override',PartName=f'/ppt/slides/slide{i}.xml',
            ContentType='application/vnd.openxmlformats-officedocument.presentationml.slide+xml')
    files['[Content_Types].xml']=xml(types)
    with ZipFile(dest,'x',ZIP_DEFLATED) as z:
        for key,value in files.items():z.writestr(key,value)
    return repairs


TABLE_STYLE='{E57346BF-F160-4E5B-A4D4-A48DAD473E31}'


def table_styles(existing=None):
    styles=E.fromstring(existing) if existing else E.Element(A+'tblStyleLst',nsmap={'a':A[1:-1]},attrib={'def':TABLE_STYLE})
    if not any(style.get('styleId')==TABLE_STYLE for style in styles):
        style=SUB(styles,A+'tblStyle',styleId=TABLE_STYLE,styleName='怡丰宽表')
        for area,fill in [('wholeTbl','FFFFFF'),('band1H','EFF4FC'),('band2H','FFFFFF'),('firstRow','002FA7')]:
            cell=SUB(SUB(style,A+area),A+'tcStyle')
            color(SUB(cell,A+'fill'),fill)
    return xml(styles)


def insert_table(tree,rows):
    x,y,w = 120,302,1040
    widths = [round(w*.32),round(w*.32)]
    widths.append(w-sum(widths))
    # Reserve room for one additional row beyond the four-row input limit.
    from compose_layout import line_width
    compact = len(rows)<=4 and all(line_width(v,24)<=min(widths)-48 and '\n' not in v for row in rows for v in row)
    height = 72 if compact else 58
    frame = SUB(tree,P+'graphicFrame')
    nv = SUB(frame,P+'nvGraphicFramePr')
    ident = 1+max(int(el.get('id')) for el in tree.iter(P+'cNvPr'))
    SUB(nv,P+'cNvPr',id=str(ident),name='业务表格 '+str(ident))
    SUB(nv,P+'cNvGraphicFramePr')
    SUB(nv,P+'nvPr')
    tr = SUB(frame,P+'xfrm')
    SUB(tr,A+'off',x=str(x*9525),y=str(y*9525))
    SUB(tr,A+'ext',cx=str(w*9525),cy=str(height*len(rows)*9525))
    data = SUB(SUB(frame,A+'graphic'),A+'graphicData',
               uri='http://schemas.openxmlformats.org/drawingml/2006/table')
    table = SUB(data,A+'tbl')
    SUB(SUB(table,A+'tblPr',firstRow='1',bandRow='1'),A+'tableStyleId').text=TABLE_STYLE
    grid = SUB(table,A+'tblGrid')
    for width in widths:
        SUB(grid,A+'gridCol',w=str(width*9525))
    for i,row in enumerate(rows):
        line = SUB(table,A+'tr',h=str(height*9525))
        for j,value in enumerate(row):
            cell = SUB(line,A+'tc')
            body = SUB(cell,A+'txBody')
            SUB(body,A+'bodyPr')
            SUB(body,A+'lstStyle')
            for part in value.split('\n'):
                para = SUB(body,A+'p')
                SUB(SUB(para,A+'pPr',algn='l'),A+'buNone')
                run = SUB(para,A+'r')
                style = SUB(run,A+'rPr',lang='zh-CN',sz='1800' if compact else '1350',b='1' if not i or not j else '0')
                color(style,'FFFFFF' if not i else ('002FA7' if compact and not j else '1A1A1A'))
                SUB(style,A+'latin',typeface='Arial')
                SUB(style,A+'ea',typeface='微软雅黑')
                SUB(run,A+'t').text = part
            props = SUB(cell,A+'tcPr',anchor='ctr',marL='152400',marR='152400',marT='38100',marB='38100')
            for edge in ('L','R','T','B'):
                SUB(SUB(props,A+'ln'+edge),A+'noFill')
            # Explicit cell fills survive hosts that ignore the custom table style.
            color(props,'002FA7' if i==0 else ('EFF4FC' if i%2 else 'FFFFFF'))

