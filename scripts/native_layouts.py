"""Create reusable PowerPoint layouts for approved text grids on the sales master."""
from copy import deepcopy
from pathlib import Path
import os
import tempfile
import time
from zipfile import ZipFile, ZIP_DEFLATED
from lxml import etree as E
from native_charts import P,A,R,REL,CT,xml

RID='{'+R+'}id'
NAMES={'key-rows':'逐行要点','parallel':'并列要点','decision-brief':'决策与条件','steps-ledger':'四步操作','steps-stages':'分阶段操作','action-pair':'条件与结果',
       'chart-column':'柱状图','S04-wide':'宽表'}


def object_slot(frame, index):
    """Reserve an empty insertion area on new slides, never copy business data."""
    nv=frame.find(P+'nvGraphicFramePr')
    table=frame.find('.//'+A+'tbl') is not None
    kind='tbl' if table else 'chart'
    ph=E.SubElement(nv.find(P+'nvPr'),P+'ph',type=kind,idx=str(index))
    slot=E.Element(P+'sp')
    props=E.SubElement(slot,P+'nvSpPr')
    E.SubElement(props,P+'cNvPr',id=nv.find(P+'cNvPr').get('id'),name='表格' if table else '图表')
    E.SubElement(props,P+'cNvSpPr')
    E.SubElement(props,P+'nvPr').append(deepcopy(ph))
    transform=deepcopy(frame.find(P+'xfrm'))
    transform.tag=A+'xfrm'
    E.SubElement(slot,P+'spPr').append(transform)
    return slot


def placeholder(shape, index, title):
    nv=shape.find(P+'nvSpPr')
    nv.find(P+'cNvSpPr').attrib.pop('txBox',None)
    ph=E.Element(P+'ph',type='title' if title else 'body',idx=str(index))
    nv.find(P+'nvPr').insert(0,ph)
    sample=deepcopy(shape)
    body=sample.find(P+'txBody')
    fmt=deepcopy(body.find('.//'+A+'rPr'))
    fmt.tag=A+'defRPr'
    styles=body.find(A+'lstStyle')
    styles.clear()
    level=E.SubElement(styles,A+'lvl1pPr',algn='l',marL='0',indent='0')
    E.SubElement(level,A+'buNone')
    level.append(fmt)
    for para in body.findall(A+'p'):
        body.remove(para)
    para=E.SubElement(body,A+'p')
    E.SubElement(para,A+'endParaRPr',lang='zh-CN')
    return sample


def number_slot(obj):
    # An ordinary layout field also appears on AddSlide without enabling footers.
    run=obj.find('./{*}txBody/{*}p/{*}r')
    run.tag=A+'fld'
    run.set('type','slidenum')
    run.set('id','{DB78C639-8C83-4B77-B978-D822F02B221B}')
    run.find(A+'t').text='<#>'
    return obj


def slide_number(slide,page):
    from uuid import uuid4
    for shape in slide.findall('./{*}cSld/{*}spTree/{*}sp'):
        off=shape.find('./{*}spPr/{*}xfrm/{*}off')
        if off is None or (int(off.get('x')),int(off.get('y')))!=(1204*9525,681*9525):continue
        run=shape.find('./{*}txBody/{*}p/{*}r')
        if run is None or run.findtext(A+'t')!=str(page).zfill(2):continue
        number_slot(shape)
        field=shape.find('.//'+A+'fld')
        field.set('id','{'+str(uuid4()).upper()+'}')
        field.find(A+'t').text=str(page)
        return True
    return False


def prepare(slide,links,role):
    layout=E.Element(P+'sldLayout',nsmap={'p':P[1:-1],'a':A[1:-1],'r':R},type='cust',preserve='1')
    common=E.SubElement(layout,P+'cSld',name='怡丰 · '+NAMES[role])
    background=slide.find(P+'cSld/'+P+'bg')
    if background is not None:
        common.append(deepcopy(background))
    tree=E.SubElement(common,P+'spTree')
    refs=E.Element(REL+'Relationships',nsmap={None:REL[1:-1]})
    E.SubElement(refs,REL+'Relationship',Id='rIdMaster',Type=R+'/slideMaster',
                 Target='../slideMasters/slideMaster1.xml')
    index=1
    titles=0
    source=slide.find('.//'+P+'spTree')
    for obj in list(source):
        if obj.tag in (P+'nvGrpSpPr',P+'grpSpPr'):
            tree.append(deepcopy(obj))
        elif obj.tag==P+'pic' and obj.find('./{*}nvPicPr/{*}cNvPr[@name="怡丰横标"]') is not None:
            ids={v for node in obj.iter() for k,v in node.attrib.items() if k.endswith('}embed')}
            for ref in links:
                if ref.get('Id') in ids:
                    refs.append(deepcopy(ref))
            tree.append(obj)
        elif obj.tag==P+'cxnSp':
            tree.append(obj)
        elif obj.tag==P+'graphicFrame':
            tree.append(object_slot(obj,index))
            index+=1
        elif obj.tag==P+'sp':
            title=obj.find('.//{*}rPr[@sz="3000"]') is not None
            off=obj.find('./{*}spPr/{*}xfrm/{*}off')
            if off is None:continue
            if (int(off.get('x')),int(off.get('y')))==(1204*9525,681*9525):
                tree.append(number_slot(obj))
                continue
            for color in obj.findall('.//{*}rPr//{*}srgbClr[@val="002FA7"]'):
                color.tag=A+'schemeClr'
                color.set('val','accent6')
            tree.append(placeholder(obj,0 if title else index,title))
            if title:titles+=1
            else:index+=1
    if titles!=1:raise ValueError('版式需要唯一标题')
    # Do not leave unused image relationships, or remove shared picture links.
    used={v for node in source.iter() for v in node.attrib.values()}
    for ref in list(links):
        if ref.get('Type')==R+'/image' and ref.get('Id') not in used:
            links.remove(ref)
    for node in tree.findall('.//{*}cNvPr/{*}extLst'):
        node.getparent().remove(node)
    return layout,refs


def attach(path,roles):
    if not any(role in NAMES for role in roles):return
    path=Path(path)
    changes={}
    cache={}
    master='ppt/slideMasters/slideMaster1.xml'
    master_rels='ppt/slideMasters/_rels/slideMaster1.xml.rels'
    with ZipFile(path) as z:
        read=lambda name:E.fromstring(z.read(name))
        root=read(master)
        refs=read(master_rels)
        types=read('[Content_Types].xml')
        if 'S04-wide' in roles:
            from portable_layout import table_styles
            styles='ppt/tableStyles.xml'
            if styles in z.namelist():
                changes[styles]=table_styles(z.read(styles))
            else:
                changes[styles]=table_styles()
                presentation_rels='ppt/_rels/presentation.xml.rels'
                pr=read(presentation_rels)
                E.SubElement(pr,REL+'Relationship',Id='rIdYFStyles',Type=R+'/tableStyles',Target='tableStyles.xml')
                changes[presentation_rels]=xml(pr)
                E.SubElement(types,CT+'Override',PartName='/'+styles,
                             ContentType='application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml')
        # Reserve accent6 for brand text on the sales master only.
        theme_part=next(r.get('Target') for r in refs if r.get('Type')==R+'/theme')
        if theme_part!='../theme/theme1.xml':raise ValueError('需核对销售母版主题')
        theme=read('ppt/theme/theme1.xml')
        theme.find('.//{*}clrScheme/{*}accent6/{*}srgbClr').set('val','002FA7')
        changes['ppt/theme/theme1.xml']=xml(theme)
        layouts=root.find(P+'sldLayoutIdLst')
        ident=max(int(x.get('id')) for x in layouts)
        number=max(int(n.split('slideLayout')[-1][:-4]) for n in z.namelist()
                   if n.startswith('ppt/slideLayouts/slideLayout') and n.endswith('.xml'))
        for i,role in enumerate(roles,1):
            if role not in NAMES:
                # Mixed decks use a live field even on slides without a custom layout.
                part=f'ppt/slides/slide{i}.xml'
                slide=read(part)
                if slide_number(slide,i):changes[part]=xml(slide)
                continue
            part=f'ppt/slides/slide{i}.xml'
            rel=f'ppt/slides/_rels/slide{i}.xml.rels'
            slide,links=read(part),read(rel)
            old=next(r for r in links if r.get('Type')==R+'/slideLayout')
            if old.get('Target')!='../slideLayouts/slideLayout7.xml':continue
            layout,rels=prepare(slide,links,role)
            key=(xml(layout),xml(rels))
            if key not in cache:
                number+=1
                ident+=1
                rid='rIdYFLayout'+str(number)
                name=f'slideLayout{number}.xml'
                cache[key]='../slideLayouts/'+name
                E.SubElement(layouts,P+'sldLayoutId',{'id':str(ident),RID:rid})
                E.SubElement(refs,REL+'Relationship',Id=rid,Type=R+'/slideLayout',Target=cache[key])
                E.SubElement(types,CT+'Override',PartName='/ppt/slideLayouts/'+name,
                             ContentType='application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml')
                changes['ppt/slideLayouts/'+name]=key[0]
                changes['ppt/slideLayouts/_rels/'+name+'.rels']=key[1]
            old.set('Target',cache[key])
            changes[part]=xml(slide)
            changes[rel]=xml(links)
        changes[master]=xml(root)
        changes[master_rels]=xml(refs)
        changes['[Content_Types].xml']=xml(types)
    with tempfile.TemporaryDirectory(dir=path.parent) as folder:
        tmp=Path(folder)/path.name
        with ZipFile(path) as z, ZipFile(tmp,'w',ZIP_DEFLATED) as out:
            for entry in z.infolist():
                if entry.filename not in changes:out.writestr(entry,z.read(entry))
            for name,data in changes.items():out.writestr(name,data)
        # Windows can hold a just-written Office archive briefly for scanning.
        for delay in (0.05,0.15,0.4,0.8,None):
            try:
                os.replace(tmp,path)
                break
            except PermissionError as exc:
                if delay is None or getattr(exc,'winerror',None) not in (5,32):raise
                time.sleep(delay)
