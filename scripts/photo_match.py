"""Resolve explicit source references locally, without guessing from filenames."""
from hashlib import sha256
from pathlib import Path
from io import BytesIO
from PIL import Image


def embedded(ref,base,cache,stage):
    from pptx.package import Package
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    if set(ref)-{'reviewedRoundRect'}!={'deck','page','shapePath','sha256','subject'}:
        raise ValueError('原图引用须包含 deck、page、shapePath、sha256 和 subject')
    if not all(isinstance(ref[k],str) and ref[k].strip() for k in ('deck','sha256','subject')):
        raise ValueError('请核对图片来源、摘要和主体')
    deck=(base/ref['deck']).resolve()
    if deck.suffix.lower()!='.pptx' or not deck.is_file():
        raise ValueError('未找到来源 PPTX')
    if deck not in cache:
        cache[deck]=Package.open(str(deck)).main_document_part.presentation
    slides=cache[deck].slides
    page,ids=ref['page'],ref['shapePath']
    if type(page)!=int or not 1<=page<=len(slides):
        raise ValueError('来源页码无效')
    if not isinstance(ids,list) or not ids or any(type(i)!=int or i<1 for i in ids):
        raise ValueError('图片对象路径无效')
    shapes=slides[page-1].shapes
    for pos,ident in enumerate(ids):
        matches=[s for s in shapes if s.shape_id==ident]
        if len(matches)!=1:
            raise ValueError('来源对象不唯一或已经移动，请重新核对原稿')
        shape=matches[0]
        if shape.rotation or shape._element.xpath('./*/a:xfrm[@flipH="1" or @flipV="1" or @flipH="true" or @flipV="true"]'):
            raise ValueError('含旋转或翻转，请人工确认展示方向')
        if pos<len(ids)-1:
            if shape.shape_type!=MSO_SHAPE_TYPE.GROUP:
                raise ValueError('原图组路径已变化')
            shapes=shape.shapes
    if shape.shape_type!=MSO_SHAPE_TYPE.PICTURE:
        raise ValueError('目标不是嵌入图片')
    if shape._element.xpath('./p:nvPicPr/p:cNvPr[@hidden="1" or @hidden="true"]'):
        raise ValueError('隐藏图片不能直接取用')
    if any((shape.crop_left,shape.crop_right,shape.crop_top,shape.crop_bottom)):
        raise ValueError('原图含裁切，禁止直接展开隐藏区域')
    if shape._element.xpath('.//*[local-name()="svgBlip"]'):
        raise ValueError('矢量图请使用原始文件，不取预览图')
    if shape._element.xpath('./p:blipFill/a:blip[@r:link or *[not(self::a:extLst)]] | ./p:spPr/a:custGeom | ./p:spPr/a:prstGeom[@prst!="rect" and @prst!="roundRect"]'):
        raise ValueError('链接、效果或蒙版图片需另行核对')
    if shape._element.xpath('./p:spPr/a:prstGeom[@prst="roundRect"]') and ref.get('reviewedRoundRect') is not True:
        raise ValueError('请核对完整原图四角后再确认圆角框取图')
    blob=shape.image.blob
    digest=sha256(blob).hexdigest()
    if digest!=ref['sha256']:
        raise ValueError('图片内容与取材记录不符，请重新核图')
    with Image.open(BytesIO(blob)) as im:
        if im.format not in ('PNG','JPEG') or getattr(im,'is_animated',False):
            raise ValueError('仅直接复用静态 PNG 或 JPEG 原图')
        target=stage/(digest+('.png' if im.format=='PNG' else '.jpg'))
    if not target.exists():
        target.write_bytes(blob)
    return target,dict(deck=deck.name,page=page,shapePath=ids,subject=ref['subject'])


def resolve(blocks,base,stage,comparing):
    decks,known,seen={},{},{}
    records,alerts=[],[]
    for i,b in enumerate(blocks):
        photos=b.get('photos',[])
        if not isinstance(photos,list):
            raise ValueError(f'第{i+1}页 photos 必须按图片顺序排列')
        paths=[]
        b['_photoPixels']=[]
        for j,ref in enumerate(photos):
            where=f'第{i+1}页第{j+1}张图'
            try:
                if isinstance(ref,dict):
                    path,source=embedded(ref,base,decks,stage)
                elif isinstance(ref,str) and ref.strip():
                    path=(base/ref).resolve()
                    source=dict(file=path.name)
                else:
                    raise ValueError('缺少有效图片路径或原稿引用')
                if not path.is_file():
                    raise ValueError('图片不存在，请核对原件或改用无图版式')
                if path not in known:
                    with Image.open(path) as im:
                        pixels=im.size
                    known[path]=(sha256(path.read_bytes()).hexdigest(),pixels)
                digest,pixels=known[path]
            except (ValueError,OSError,KeyError,AttributeError,NotImplementedError) as exc:
                raise ValueError(f'{where}取材失败：{exc}') from exc
            paths.append(str(path))
            b['_photoPixels'].append(pixels)
            row=dict(page=i+1,slot=j+1,source=source,sha256=digest,pixels=pixels)
            records.append(row)
            def flag(code,message):
                alerts.append(dict(page=i+1,slot=j+1,code=code,message=message))
            if digest in seen:
                prior=seen[digest]
                if prior['page']==i+1:
                    flag('duplicatePhoto','同页多处引用同一原图，请核对图注与顺序。')
                elif not (prior['page']==i and comparing(blocks,i)):
                    flag('reusedPhoto',f"与第{prior['page']}页第{prior['slot']}张图相同，请确认重复展示的用途。")
                a,c=prior['source'].get('subject'),source.get('subject')
                if a and c and a.strip()!=c.strip():
                    flag('subjectConflict',f"同一原图在第{prior['page']}页与本页标注的主体不同，请对照原件。")
            seen[digest]=row
        b['photos']=paths
    return dict(pictures=records,alerts=alerts)

def frame(role,block):
    if role=='side' and block.get('purpose')=='scene' and not block.get('items'):
        return (636,477)
    if role=='side-head':
        return (636,358) if block.get('items') else (1060,375)
    if role.startswith('chart-') and block.get('photos'):
        return (360,189 if block['aside']['kind']=='photo-metric' else 240)
    return {'side':(636,358),'S04':(636,358),'S01':(636,358),'S04-head':(500,327),
            'wide':(1180,385),'panorama':(1180,430),'portrait':(480,500),
            'paired':(500,281.25),'paired-wrap':(500,240),'photo-rows':(196,116),
            'triptych':(344,212 if block.get('items') else 360)}.get(role)


def enlargement(role,block,pixels):
    box=frame(role,block)
    return min(box[0]/pixels[0],box[1]/pixels[1]) if box else None


def quality_cost(role,block):
    scales=[enlargement(role,block,p) or 1 for p in block.get('_photoPixels',[])]
    return min(12,round(8*max(0,max(scales,default=1)-1.15)))


def assess(materials,blocks,roles):
    result=dict(pictures=[],alerts=list(materials['alerts']))
    for row in materials['pictures']:
        i=row['page']-1
        ratio=enlargement(roles[i],blocks[i],row['pixels'])
        result['pictures'].append(dict(row,scale=round(ratio,2) if ratio else None))
        if ratio and ratio>1.25:
            result['alerts'].append(dict(page=i+1,slot=row['slot'],code='photoScale',
                message=f'预计放大至原图的 {ratio:.2f} 倍，请检查细节或改用更高清的同源图。'))
    return result
