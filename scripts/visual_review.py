"""Advisory review of existing PowerPoint exports. Never changes slide content."""
from PIL import Image


def occupancy(path):
    # Count active 32 px tiles, excluding header, footer and edge margins.
    # Count dark pixels; pale product photos can be underrepresented.
    with Image.open(path) as src:
        if src.size != (1280,720):
            return None
        gray=src.convert('L')
        active=[]
        for y in range(104,648,32):
            for x in range(64,1216,32):
                hist=gray.crop((x,y,x+32,y+32)).histogram()
                if sum(hist[:195])>=14 or sum(hist[:222])>=240:
                    active.append((x+16,y+16))
    if not active:
        return dict(coverage=0,center=None,span=0)
    return dict(coverage=round(len(active)/(36*17),3),
                center=[round(sum(v)/len(active)) for v in zip(*active)],
                span=max(y for x,y in active)-min(y for x,y in active)+32)


def geometry(texts,media):
    """Share thresholds between live PowerPoint candidates and reopened slides."""
    alerts=[]
    def add(code,message):
        alerts.append(dict(code=code,message=message))
    for i,(name,x,y,w,h,size) in enumerate(texts):
        if y+h>670 or x+w>1281 or x< -1:
            add('safeArea',f'{name} 进入页脚或超出左右边界，请核对断行。')
        for other,u,v,p,q in media:
            dx=min(x+w,u+p)-max(x,u)
            dy=min(y+h,v+q)-max(y,v)
            if dx>3 and dy>3 and dx*dy>.08*w*h:
                add('mediaOverlap',f'{name} 与 {other} 图框相交，检查是否遮挡主体、图例或数字。')
        for other,u,v,p,q,_ in texts[:i]:
            dx=min(x+w,u+p)-max(x,u)
            dy=min(y+h,v+q)-max(y,v)
            if dx>3 and dy>3 and dx*dy>.06*min(w*h,p*q):
                add('overlap',f'{other} 与 {name} 文字边界相交，检查遮挡。')
    return alerts


def review(page,role,path,texts,previous,compare,media=(),title_names=None):
    metrics=occupancy(path)
    alerts=[]
    def add(code,message):
        alerts.append(dict(code=code,message=message))
    if metrics is None:
        add('size','预览尺寸不符，未估算正文分布。')
    else:
        if not metrics['center']:
            add('empty','未识别到明显正文，请检查导出是否空白或对比度过低。')
        elif metrics['coverage']<.10 and metrics['span']<288 and role not in ('statement','focus'):
            add('sparse','内容集中在较窄区域，检查是否能与相邻同主题页合并。')
        if metrics['coverage']>.68 and len(texts)>12:
            add('dense','图文占用范围较大，检查说明、图例与页脚之间的间距。')
        if metrics['center'] and abs(metrics['center'][1]-376)>96:
            add('vertical','画面重心偏上或偏下，检查上下留白。')
    title=None
    competing=[]
    for i,(name,x,y,w,h,size) in enumerate(texts):
        is_title=name in title_names if title_names is not None else size>=38
        if is_title:
            title=[round(x),round(y)]
            if abs(size-40)>.5:
                add('titleScale',f'{name} 重点标题实测 {size:.1f} px，请与同级标题核对。')
        elif 0<size<13:
            add('smallText',f'{name} 正文仅 {size:.1f} px，请核对原生版式字号。')
        elif size>=38:
            competing.append(name)
        elif size>=30 and w*h>22000:
            add('emphasis',f'{name} 的大字号覆盖范围较大，确认与主标题谁先被读到。')
    alerts.extend(geometry(texts,media))
    if competing:
        add('rivalFocus','与主标题接近或同大的文字为 '+ '、'.join(competing)+'，复核是否确需并列强调。')
    if title_names is not None and not title:
        add('titleUnknown','未定位到独立主标题，需人工确认标题层级与位置。')
    if previous and (compare or role==previous['role']):
        old=previous['title']
        if old and title and (abs(old[0]-title[0])>16 or abs(old[1]-title[1])>16):
            add('anchor',f'与第{page-1}页标题起点变化超过 16 px，检查翻页跳动。')
        prior=previous.get('media',[])
        if compare and len(prior)==len(media)==1:
            _,x,y,w,h=media[0]
            _,u,v,p,q=prior[0]
            if abs(x+w/2-u-p/2)>24 or abs(y+h/2-v-q/2)>24:
                add('mediaAnchor',f'与第{page-1}页图框中心差异较大，检查对照位置。')
        before=previous['distribution']
        if metrics and before and abs(metrics['coverage']-before['coverage'])>.28:
            add('densityChange',f'与第{page-1}页的内容分布变化较大，核对对照关系和图片比例。')
    return dict(page=page,role=role,title=title,distribution=metrics,media=media,alerts=alerts)


def pending_review(visual,repairs,photos=(),sequence=()):
    queue=[]
    critical={'smallText','subjectConflict','duplicatePhoto','empty','safeArea','overlap','mediaOverlap','titleUnknown','size'}
    extras={}
    for alert in photos:
        extras.setdefault(alert['page'],[]).append(alert['code'])
    for finding in sequence:
        for number in finding['pages']:
            extras.setdefault(number,[]).append(finding['code'])
    for row in visual:
        codes=list(dict.fromkeys([a['code'] for a in row['alerts']]+extras.get(row['page'],[])))
        if codes:
            queue.append(dict(page=row['page'],codes=codes,
                              priority=1 if critical.intersection(codes) else 2))
    for repair in repairs:
        page=repair['page']
        repair['remainingGeometry']=[a['code'] for a in visual[page-1]['alerts']
                                     if a['code'] in ('overlap','safeArea','mediaOverlap')]
    return sorted(queue,key=lambda r:(r['priority'],r['page']))
