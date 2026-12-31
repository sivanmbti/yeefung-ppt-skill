"""Resolve assistant-authored placements against original content, never raw XML."""

def spacing(a,b):
    x,y,w,h=a
    u,v,p,q=b
    return max(0,u-x-w,x-u-p)+max(0,v-y-h,y-v-q)


def penalties(boxes,visible,slack):
    # Use fitted image bounds and estimated text ink, not oversized placeholders.
    mass=cx=cy=0
    coverage=[]
    photo_count=sum(k.startswith('photo') for k in boxes)
    for key,(x,y,w,h) in visible.items():
        weight=w*h
        if key.startswith('photo'):
            frame=boxes[key]
            coverage.append(weight/(frame[2]*frame[3])*min(1,weight/(145000/photo_count)))
        elif key=='title':
            weight*=1.4
        cx+=(x+w/2)*weight
        cy+=(y+h/2)*weight
        mass+=weight
    # A central tolerance band leaves room for intentional asymmetry.
    balance=max(0,abs(cx/mass-640)-155)/110+max(0,abs(cy/mass-375)-75)/60
    pairs=[('title','lead')] if 'lead' in boxes else []
    pairs.extend((k,'body'+k[5:]) for k in boxes if k.startswith('label') and 'body'+k[5:] in boxes)
    gaps=[]
    for key,detail in pairs:
        a,b=visible[key],visible[detail]
        gap=spacing(a,b)
        limit=64 if key=='title' else 40
        unrelated=[spacing(a,visible[t]) for t in visible if t.startswith('body') and t!=detail]
        wrong=key!='title' and unrelated and min(unrelated)<gap
        gaps.append(min(3,max(0,gap-limit)/45)+(2 if wrong else 0))
    left=min(b[0] for b in visible.values())
    right=max(b[0]+b[2] for b in visible.values())
    top=min(b[1] for b in visible.values())
    bottom=max(b[1]+b[3] for b in visible.values())
    return dict(textRisk=round(max(0,.16-slack)*18,2),
                imageWaste=round(6*(1-sum(coverage)/len(coverage)),2) if coverage else 0,
                grouping=round(2*sum(gaps)/max(1,len(gaps)),2),
                balance=round(min(5,balance),2),
                emptyMargins=round(max(0,650-(right-left))/180+max(0,290-(bottom-top))/90,2))


def rank(block):
    from PIL import Image
    from open_canvas import STYLES,validate_lines
    ratios={}
    styles={}
    fields={'title':block['title']}
    if block.get('lead'):fields['lead']=block['lead']
    for i,row in enumerate(block.get('elements',[])):
        if not isinstance(row,list) or len(row)!=2 or not isinstance(row[0],str) or row[0] not in STYLES or row[0] in ('title','lead'):
            raise ValueError('自由文字须提供已登记正文样式和内容')
        key='text'+str(i)
        styles[key],fields[key]=row
    for i,(a,b) in enumerate(block.get('items',[])):
        fields['label'+str(i)]=a
        if not isinstance(b,str):raise ValueError('画布说明必须是文字，无说明可用空字符串')
        if b:fields['body'+str(i)]=b
    for i,path in enumerate(block.get('photos',[])):
        fields['photo'+str(i)]=path
        with Image.open(path) as im:ratios['photo'+str(i)]=im.width/im.height
    if len(fields)==1:raise ValueError('正文只有标题，需提供依据、要点或原图')
    if not isinstance(block['canvas'],dict):raise ValueError('canvas 须为命名候选的映射')
    choices=[]
    for name,boxes in block['canvas'].items():
        if not isinstance(boxes,dict) or set(boxes)!=set(fields): continue
        visible={}
        rows=[]
        slack=1
        for key,box in boxes.items():
            if not isinstance(box,list) or len(box)!=4 or not all(type(n) is int for n in box): break
            x,y,w,h=box
            if x<50 or y<104 or w<=0 or h<=0 or x+w>1230 or y+h>647: break
            if any(x<xx+ww+8 and xx<x+w+8 and y<yy+hh+8 and yy<y+h+8
                   for _,(xx,yy,ww,hh),_ in rows): break
            kind=styles.get(key,key.rstrip('0123456789'))
            value=fields[key]
            if not isinstance(value,str) or not value.strip(): break
            if kind!='photo':
                size=STYLES[kind][0]
                units=sum(max(1,-(-sum(0.6 if ord(c)<128 else 1 for c in line)*size//w))
                          for line in value.splitlines())
                required=units*size*1.36
                if required>h: break
                slack=min(slack,1-required/h)
                ink=min(w,max(sum(.6 if ord(c)<128 else 1 for c in line)*size for line in value.splitlines()))
                visible[key]=(x,y+(h-required)/2,ink,required)
            else:
                rw=min(w,h*ratios[key])
                rh=rw/ratios[key]
                visible[key]=(x+(w-rw)/2,y+(h-rh)/2,rw,rh)
            rows.append((kind,box,value))
        else:
            try:validate_lines(block.get('lines',[]),boxes)
            except ValueError:
                if len(block['canvas'])==1:raise
                continue
            parts=penalties(boxes,visible,slack)
            choices.append((round(sum(parts.values()),2),name,rows,parts))
    if not choices: raise ValueError('画布候选存在缺项、越界、冲突或容量不足，换版或分页')
    return sorted(choices,key=lambda c:c[0])

def choose(block):
    return rank(block)[0][1:3]
