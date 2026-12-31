"""Optional chart path. Keep Office's original master, logo and slide order."""
import io
import math
import os
import posixpath
import tempfile
from decimal import Decimal
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
from lxml import etree as ET

C = '{http://schemas.openxmlformats.org/drawingml/2006/chart}'
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
REL = '{http://schemas.openxmlformats.org/package/2006/relationships}'
CT = '{http://schemas.openxmlformats.org/package/2006/content-types}'
BLUE, INK, GRAY, RULE = '002FA7', '1A1A1A', '666666', 'E6E6E6'


def check_runtime():
    """Exercise the chart workbook writer without starting Office or writing files."""
    try:
        from pptx.chart.data import CategoryChartData
        probe = CategoryChartData()
        probe.categories = ['test']
        probe.add_series('test', [1])
        if not probe.xlsx_blob.startswith(b'PK'):
            raise ValueError('未生成有效的图表工作簿')
    except ImportError:
        from chart_parts import create_from_parts
        _,_,blob=create_from_parts(dict(chart=dict(categories=['A','B'],unit='件',
            series=[dict(name='数量',values=[1,2])])), 'chart-column')
        with ZipFile(io.BytesIO(blob)) as z:
            require(z.testzip() is None,'图表工作簿自检失败')
        return 'chart-parts'
    return 'python-pptx'


def require(ok, reason):
    if not ok:
        raise ValueError(reason)


def label(s, size):
    return isinstance(s, str) and s == s.strip() and 0 < len(s) <= size and not any(
        ord(c)<32 for c in s) and not s.startswith(('=', '+', '-', '@'))


def number(x):
    return type(x) in (float, int) and abs(x) <= 10**12 and math.isfinite(x) and round(x, 4) == x


def select(block):
    spec = block['chart']
    require(isinstance(spec, dict), 'chart 须为单个图表对象')
    require(not any(block.get(key) for key in ('items','branches','columns','features','canvas','relation')),
            '图表与其他正文分开排，保留原始说明和来源')
    require(not set(spec)-{'kind','unit','measure','categories','series','total','showTable','equalIntervals'},
            '存在未支持的图表字段，请核对，不能静默丢弃')
    for key, limit in [('measure',22), ('unit',10)]:
        require(label(spec.get(key),limit), '须提供简明指标与单位')
    cats, series = spec.get('categories'), spec.get('series')
    require(isinstance(cats,list) and 2<=len(cats)<=8 and all(label(c,10) for c in cats)
            and len(set(cats))==len(cats), '需 2–8 个非空、可区分的分类，超限请分组')
    require(isinstance(series,list) and 1<=len(series)<=2, '限同单位的一至两组数据')
    for row in series:
        require(isinstance(row,dict) and set(row)=={'name','values'} and label(row['name'],14),
                '每个系列须明确名称与数值')
        values=row['values']
        require(isinstance(values,list) and len(values)==len(cats) and all(number(x) for x in values),
                '数字必须和分类一一对应，禁止以零补缺，最多四位小数')
    require(len(set(r['name'] for r in series))==len(series),'系列名不可重复')
    kind=spec.get('kind','auto')
    if kind=='auto':
        kind='line' if block.get('purpose')=='trend' and spec.get('equalIntervals') is True and len(cats)>=3 else 'column'
    require(kind in ('line','column','doughnut'),'仅支持柱状、折线或环形')
    require(type(spec.get('showTable',False)) is bool,'showTable 须为布尔值')
    if kind=='line':
        require(spec.get('equalIntervals') is True and len(cats)>=3, '折线须有至少三个等间隔、有序时间点')
    if kind=='doughnut':
        require(len(series)==1 and len(cats)<=4 and not spec.get('showTable'),'环形限单系列 2–4 项，不附数据表')
        total=spec.get('total')
        vals=series[0]['values']
        require(number(total) and total>0 and min(vals)>0 and
                sum(Decimal(str(x)) for x in vals)==Decimal(str(total)),
                '占比须提供可核实的正总量，各项为正且合计与总量一致')
        if spec['unit']=='%':
            require(total==100,'百分数须按 0–100 提供，合计 100')
    else:
        require('total' not in spec,'总量说明请放入正文，不作为普通分类')
        require(any(x!=0 for row in series for x in row['values']), '全零数据使用原值表')
    side=block.get('aside')
    photos=block.get('photos',[])
    if side is None:
        require(not photos,'配图需要说明图片与本页数据的关系，或将其独立成页')
    else:
        require(isinstance(side,dict) and side.get('kind') in ('photo','metric','photo-metric'),
                '图表侧栏支持 photo、metric 或 photo-metric')
        require(len(cats)<=5 and not spec.get('showTable') and max(map(len,cats))<=7,
                '侧栏会挤压图表，请保留完整图表并将旁注另页呈现')
        require(label(side.get('note'),64),'侧栏需要简明依据或适用条件，长说明另页保留')
        combined=side['kind']=='photo-metric'
        if combined:
            require(label(side['note'],36),'组合说明最多 36 字符，超限请将现场证据另页保留')
        if side['kind']=='photo' or combined:
            require((combined or set(side)=={'kind','note'}) and len(photos)==1,'配图侧栏需要一张有依据的原图')
            from PIL import Image
            with Image.open(photos[0]) as image:
                ratio=image.width/image.height
            require(.65<=ratio<=2.6,'图像比例不适合侧栏，请用独立竖图或宽幅版')
            if combined:
                require(1.2<=ratio<=2.4,'组合侧栏需要横图，竖图请单独呈现')
        if side['kind']!='photo':
            require((combined or not photos) and set(side)=={'kind','category','series','note'},
                    '指标侧栏必须指定分类、系列和说明，不接受另填数值')
            require(side['category'] in cats and any(r['name']==side['series'] for r in series),
                    '重点指标未命中原始分类或系列，禁止猜测')
    check_ratio(block)
    check_difference(block)
    check_extreme(block)
    return 'chart-'+kind


def check_extreme(block):
    """Check explicit category + measured quantity claims, never infer from a substring."""
    spec=block['chart']
    if len(spec['series'])!=1:return
    measure=spec['measure']
    forms={measure:('最低','最高')}
    if measure.endswith('净宽'):
        forms[measure]=('最小','最大')
        if measure[:-2]:forms[measure[:-2]]=('最窄','最宽')
    elif measure.endswith(('时长','时间')):
        forms[measure]=('最短','最长')
    title=block.get('title','').strip().rstrip('。')
    values=spec['series'][0]['values']
    for i,category in enumerate(spec['categories']):
        for subject,words in forms.items():
            for word,fn in zip(words,(min,max)):
                prefix=category+'的'+subject
                if title not in (prefix+word,prefix+'并列'+word):continue
                extreme=fn(values)
                require(values[i]==extreme,'图表标题极值与数据不一致，请核对分类及结论')
                require((values.count(extreme)>1)==(title==prefix+'并列'+word),
                        '图表标题与并列情况不符，请核对并列说明')


def check_difference(block):
    """Only compare explicit count differences for two lines with a shared sample."""
    import re
    spec=block['chart']
    if (len(spec['series'])!=1 or len(spec['categories'])!=2 or
        spec['measure']!='首次漏读' or spec['unit']!='件'):
        return
    title=''.join(block.get('title','').split())
    values=spec['series'][0]['values']
    for i,category in enumerate(spec['categories']):
        match=re.fullmatch(r'同样抽检[^，]+，'+re.escape(category)+r'(多|少)漏读([0-9]+|[零一二两三四五六七八九十])件',title)
        if match:
            literal=match[2].replace('两','二')
            count=int(literal) if literal.isdigit() else '零一二三四五六七八九十'.index(literal)
            delta=Decimal(str(values[i]))-Decimal(str(values[1-i]))
            require(count>0 and delta==(count if match[1]=='多' else -count),
                    '图表标题差值与漏读数据不一致，请核对多、少和件数')


def check_ratio(block):
    """Only interpret an explicit, exact comparison of two named categories."""
    import re
    spec=block['chart']
    if len(spec['series'])!=1 or len(spec['categories'])!=2:
        return
    title=''.join(block.get('title','').split())
    values=spec['series'][0]['values']
    for i in (0,1):
        left,right=[re.escape(''.join(spec['categories'][j].split())) for j in (i,1-i)]
        measure=re.escape(''.join(spec['measure'].split()))
        match=re.fullmatch(left+r'[^，。；是约]{0,12}'+measure+'是'+right+r'的(\d+(?:\.\d+)?)倍',title)
        if match:
            a,b=map(lambda x:Decimal(str(x)),(values[i],values[1-i]))
            require(b>0 and a>=0 and a==b*Decimal(match[1]),
                    '图表标题倍数与数据不一致，请重新核对比较对象、分母和倍数')


def chart_box(block):
    return (100,291,656,350) if block.get('aside') else (100,291,1080,350)


def side_text(block):
    side=block.get('aside')
    if not side:
        return ()
    if side['kind']=='photo':
        return (side['note'],)
    spec=block['chart']
    series=next(row for row in spec['series'] if row['name']==side['series'])
    value=series['values'][spec['categories'].index(side['category'])]
    amount=format(Decimal(str(value)),',f')
    return (side['category']+' · '+side['series'],amount,spec['unit'],side['note'])


def scale(blocks,roles):
    for b in blocks:
        b.pop('_axis',None)
    start=0
    for stop in range(1,len(blocks)+1):
        if stop<len(blocks) and (blocks[stop].get('compare') or
                (blocks[stop].get('compareGroup') and blocks[stop].get('compareGroup')==blocks[stop-1].get('compareGroup'))):
            continue
        group=[i for i in range(start,stop) if roles[i].startswith('chart-')]
        if len(group)>1:
            keys={(roles[i],blocks[i]['chart']['measure'],blocks[i]['chart']['unit'],
                   tuple(r['name'] for r in blocks[i]['chart']['series'])) for i in group}
            frames={(chart_box(blocks[i]),bool(blocks[i]['chart'].get('showTable'))) for i in group}
            require(len(frames)==1,'对照组须统一图框和内置数据表设置，请将单独的补充信息另页保留')
            require(len(keys)==1,'跨页图表须核对图种、指标、单位和系列顺序，口径不同请分开')
        if len(group)>1 and roles[group[0]]!='chart-doughnut':
            values=[v for i in group for r in blocks[i]['chart']['series'] for v in r['values']]
            lo,hi=min(0,min(values)),max(0,max(values))
            step=10**math.floor(math.log10(max(abs(lo),hi)/5))
            bounds=(math.floor(lo*1.1/step)*step, math.ceil(hi*1.1/step)*step)
            for i in group:
                blocks[i]['_axis']=bounds
        start=stop


def create(block,role):
    try:
        return create_library(block,role)
    except ImportError:
        from chart_parts import create_from_parts
        return create_from_parts(block,role)


def create_library(block,role):
    # Use the library only for an isolated, single-chart package.
    from pptx import Presentation
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
    from pptx.dml.color import RGBColor
    from pptx.util import Pt
    spec=block['chart']
    ring=role=='chart-doughnut'
    table=spec.get('showTable',False)
    types={'chart-column':XL_CHART_TYPE.COLUMN_CLUSTERED,
           'chart-line':XL_CHART_TYPE.LINE,'chart-doughnut':XL_CHART_TYPE.DOUGHNUT}
    deck=Presentation()
    deck.slide_width,deck.slide_height=1280*9525,720*9525
    slide=deck.slides.add_slide(deck.slide_layouts[6])
    precision=max(max(0,-Decimal(str(v)).normalize().as_tuple().exponent)
                  for r in spec['series'] for v in r['values'])
    fmt='#,##0'+('.'+'0'*precision if precision else '')
    data=CategoryChartData(number_format=fmt)
    data.categories=spec['categories']
    for row in spec['series']:
        data.add_series(row['name'],row['values'],number_format=fmt)
    box=chart_box(block)
    chart=slide.shapes.add_chart(types[role],*(n*9525 for n in box),data).chart
    def style(font,size=11):
        font.name='Arial'
        font.size=Pt(size)
        font.color.rgb=RGBColor.from_string(INK)
    style(chart.font)
    chart.has_title=False
    chart.has_legend=ring or (len(spec['series'])>1 and not table)
    if chart.has_legend:
        chart.legend.position=XL_LEGEND_POSITION.RIGHT if ring else XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout=False
        style(chart.legend.font)
    if not ring:
        axis=chart.value_axis
        if '_axis' in block:
            axis.minimum_scale,axis.maximum_scale=block['_axis']
        elif min(v for r in spec['series'] for v in r['values'])>=0:
            axis.minimum_scale=0
        axis.has_major_gridlines=True
        axis.major_gridlines.format.line.color.rgb=RGBColor.from_string(RULE)
        style(axis.tick_labels.font,10)
        style(chart.category_axis.tick_labels.font)
    plot=chart.plots[0]
    plot.has_data_labels=not table
    if not table:
        labels=plot.data_labels
        labels.show_value=True
        if role=='chart-line':
            from pptx.enum.chart import XL_LABEL_POSITION
            labels.position=XL_LABEL_POSITION.ABOVE
        labels.number_format=fmt+('"%"' if spec['unit']=='%' else '')
        style(labels.font)
    for idx,series in enumerate(chart.series):
        color=RGBColor.from_string((BLUE,GRAY)[idx])
        if ring:
            for point,tone in zip(series.points,(BLUE,GRAY,'989898',RULE)):
                point.format.fill.solid()
                point.format.fill.fore_color.rgb=RGBColor.from_string(tone)
        elif role=='chart-line':
            series.smooth=False
            series.format.line.color.rgb=color
            series.format.line.width=Pt(2)
        else:
            series.format.fill.solid()
            series.format.fill.fore_color.rgb=color
    buf=io.BytesIO()
    deck.save(buf)
    with ZipFile(buf) as package:
        frame=ET.fromstring(package.read('ppt/slides/slide1.xml')).find('.//'+P+'graphicFrame')
        root=ET.fromstring(package.read('ppt/charts/chart1.xml'))
        book=package.read(next(n for n in package.namelist() if n.startswith('ppt/embeddings/') and n.endswith('.xlsx')))
    for run in root.findall('.//'+A+'defRPr'):
        if run.find(A+'ea') is None:
            ET.SubElement(run,A+'ea',typeface='微软雅黑')
    # Keep light gridlines and avoid theme-dependent fills on the chart area.
    if not ring:
        for node in root.findall('.//'+C+'majorGridlines'):
            line=node.find('./'+C+'spPr/'+A+'ln')
            if line is not None:line.set('w','9525')
    if table:
        area=root.find('.//'+C+'plotArea')
        grid=ET.Element(C+'dTable')
        for key,val in [('showHorzBorder','1'),('showVertBorder','0'),('showOutline','0'),('showKeys','1')]:
            ET.SubElement(grid,C+key,val=val)
        before=next((i for i,n in enumerate(area) if n.tag in (C+'spPr',C+'extLst')),len(area))
        area.insert(before,grid)
    return frame,root,book


def xml(root):
    return ET.tostring(root,encoding='UTF-8',xml_declaration=True,standalone=True)


def attach(path,blocks,roles):
    # Patch new parts only. No round trip of brand assets through python-pptx.
    updates={}
    with ZipFile(path) as z:
        types=ET.fromstring(z.read('[Content_Types].xml'))
        taken=set(z.namelist())
        for i,(b,role) in enumerate(zip(blocks,roles),1):
            if not role.startswith('chart-'):continue
            frame,chart,workbook=create(b,role)
            part=f'ppt/slides/slide{i}.xml'
            relpart=f'ppt/slides/_rels/slide{i}.xml.rels'
            slide=ET.fromstring(z.read(part))
            rels=ET.fromstring(z.read(relpart))
            number=i
            while True:
                graph=f'ppt/charts/chart{number}.xml'
                graphrel=f'ppt/charts/_rels/chart{number}.xml.rels'
                data=f'ppt/embeddings/YFData{number}.xlsx'
                if not taken.intersection((graph,graphrel,data)):break
                number+=1
            taken.update((graph,graphrel,data))
            rid=f'rIdYFChart{number}'
            while any(r.get('Id')==rid for r in rels):rid+='x'
            frame.find('.//'+C+'chart').set('{'+R+'}id',rid)
            tree=slide.find('.//'+P+'spTree')
            meta=frame.find('.//'+P+'cNvPr')
            meta.set('id',str(max(int(t.get('id')) for t in tree.iter(P+'cNvPr'))+1))
            meta.set('name','怡丰数据图表 '+str(i))
            tree.insert(next((j for j,t in enumerate(tree) if t.tag==P+'extLst'),len(tree)),frame)
            ET.SubElement(rels,REL+'Relationship',Id=rid,Type=R+'/chart',Target=posixpath.relpath(graph,'ppt/slides'))
            links=ET.Element(REL+'Relationships',nsmap={None:REL[1:-1]})
            ext=chart.find(C+'externalData')
            require(ext is not None,'图表缺少工作簿引用')
            ET.SubElement(links,REL+'Relationship',Id=ext.get('{'+R+'}id'),Type=R+'/package',
                          Target=posixpath.relpath(data,'ppt/charts'))
            for name,kind in [(graph,'drawingml.chart+xml'),(data,'spreadsheetml.sheet')]:
                ET.SubElement(types,CT+'Override',PartName='/'+name,
                              ContentType='application/vnd.openxmlformats-officedocument.'+kind)
            updates.update({part:xml(slide),relpart:xml(rels),graph:xml(chart),graphrel:xml(links),data:workbook})
        updates['[Content_Types].xml']=xml(types)
    with tempfile.TemporaryDirectory(dir=path.parent) as td:
        new=Path(td)/path.name
        with ZipFile(path) as src, ZipFile(new,'w',compression=ZIP_DEFLATED) as out:
            for part in src.infolist():
                data=updates.pop(part.filename,None)
                out.writestr(part,src.read(part) if data is None else data)
            for name,data in updates.items():out.writestr(name,data)
        import time
        for delay in (.1,.25,.5,1,2,None):
            try:
                os.replace(new,path)
                break
            except PermissionError as err:
                if delay is None or getattr(err,'winerror',0) not in (5,32):raise
                time.sleep(delay)


def linked(z,part,rid,kind):
    folder,name=posixpath.split(part)
    links=ET.fromstring(z.read(posixpath.join(folder,'_rels',name+'.rels')))
    refs=[r for r in links if r.get('Id')==rid and r.get('Type')==R+'/'+kind]
    require(len(refs)==1 and refs[0].get('TargetMode')!='External','图表引用异常或指向外部文件')
    return posixpath.normpath(posixpath.join(folder,refs[0].get('Target'))).lstrip('/')


def verify(z,part,slide,b,role):
    spec=b['chart']
    refs=list(slide.iter(C+'chart'))
    require(len(refs)==1,'原生图表数量异常')
    frame=refs[0].getparent().getparent().getparent()
    transform=frame.find(P+'xfrm')
    require(transform is not None,'找不到图表定位信息')
    actual=tuple(int(transform.find(A+tag).get(attr)) for tag,attrs in
                 [('off',('x','y')),('ext',('cx','cy'))] for attr in attrs)
    require(actual==tuple(v*9525 for v in chart_box(b)),'图表框尺寸或位置偏离计划')
    if b.get('photos'):
        pics=[]
        for pic in slide.iter(P+'pic'):
            off=pic.find('./'+P+'spPr/'+A+'xfrm/'+A+'off')
            if off is not None and int(off.get('y'))>200*9525:
                pics.append(pic)
        require(len(pics)==1,'图表侧栏原图数量不符')
        pic=pics[0]
        transform=pic.find('./'+P+'spPr/'+A+'xfrm')
        off,ext=transform.find(A+'off'),transform.find(A+'ext')
        px,py,pw,ph=(int(el.get(key))/9525 for el,key in
                     [(off,'x'),(off,'y'),(ext,'cx'),(ext,'cy')])
        bottom=481 if b['aside']['kind']=='photo-metric' else 532
        require(px>=819 and py>=290 and px+pw<=1181 and py+ph<=bottom,'侧栏图像越界')
        rid=pic.find('./'+P+'blipFill/'+A+'blip').get('{'+R+'}embed')
        blob=z.read(linked(z,part,rid,'image'))
        if blob!=Path(b['photos'][0]).read_bytes():
            from PIL import Image,ImageChops
            with Image.open(b['photos'][0]) as src,Image.open(io.BytesIO(blob)) as dst:
                require(src.size==dst.size and not any(c.getbbox() for c in
                        ImageChops.difference(src.convert('RGBA'),dst.convert('RGBA')).split()),
                        '图表侧栏图片与输入不符')
    graph=linked(z,part,refs[0].get('{'+R+'}id'),'chart')
    root=ET.fromstring(z.read(graph))
    kind={'chart-line':'lineChart','chart-column':'barChart','chart-doughnut':'doughnutChart'}[role]
    plot=root.find('.//'+C+kind)
    require(plot is not None,'图表类型与计划不一致')
    require((root.find('.//'+C+'dTable') is not None)==bool(spec.get('showTable')),'数据表设置不符')
    series=plot.findall(C+'ser')
    require(len(series)==len(spec['series']),'图表系列数量不符')
    for item,row in zip(series,spec['series']):
        def points(key):
            return [p.findtext(C+'v') for p in item.find(C+key).iter(C+'pt')]
        require(points('cat')==spec['categories'] and points('tx')==[row['name']],'分类或系列错位')
        require([Decimal(x) for x in points('val')]==[Decimal(str(x)) for x in row['values']],'图表缓存数值不符')
    book=linked(z,graph,root.find(C+'externalData').get('{'+R+'}id'),'package')
    with ZipFile(io.BytesIO(z.read(book))) as x:
        strings=[''.join(si.itertext()) for si in ET.fromstring(x.read('xl/sharedStrings.xml'))]
        sheet=ET.fromstring(x.read('xl/worksheets/sheet1.xml'))
        cells={}
        for c in sheet.findall('.//{*}c'):
            require(c.find('{*}f') is None,'工作簿意外包含公式')
            val=c.findtext('{*}v')
            if val is not None:
                cells[c.get('r')]=strings[int(val)] if c.get('t')=='s' else Decimal(val)
        for i,name in enumerate(spec['categories'],2):
            require(cells.get('A'+str(i))==name,'工作簿分类错位')
        for col,row in zip('BC',spec['series']):
            require(cells.get(col+'1')==row['name'],'工作簿系列错位')
            for i,val in enumerate(row['values'],2):
                require(cells.get(col+str(i))==Decimal(str(val)),'工作簿数据不符')
