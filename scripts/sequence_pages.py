"""Paginate ordered text before final layout selection. Never split a step."""

# Columns, maximum steps per stage, horizontal pitch, action box width.
STAGE_GRID={2:(4,580,456),3:(3,380,296)}


def normalize_flow(b):
    """A plain action has no invented explanation. A supplied pair needs both fields."""
    if b.get('relation')!='sequence':
        if 'stages' in b:
            raise ValueError('stages 仅用于连续操作')
        return b
    if any(key in b for key in ('chart','columns','branches','features','canvas','parent','aside')) or b.get('photos'):
        raise ValueError('流程只接收文字，图片或结构化数据须另排')
    if not isinstance(b.get('title'),str) or not b['title'].strip() or not isinstance(b.get('lead',''),str):
        raise ValueError('流程需要标题，导语可省略')
    rows=b.get('items')
    if not isinstance(rows,list) or not 2<=len(rows)<=99:
        raise ValueError('流程须提供 2–99 个有序动作')
    clean=[]
    for i,r in enumerate(rows,1):
        if isinstance(r,str) and r.strip():
            clean.append([r,''])
        elif isinstance(r,list) and len(r)==2 and all(isinstance(t,str) and t.strip() for t in r):
            clean.append(r)
        else:
            raise ValueError(f'第 {i} 步缺动作或说明。只有动作时直接写字符串')
    if 'stages' in b:
        stages=b['stages']
        if not isinstance(stages,list) or len(stages) not in STAGE_GRID:
            raise ValueError('仅在原文能分为两个或三个阶段时填写 stages')
        limit=STAGE_GRID[len(stages)][0]
        if (
            any(not isinstance(s,list) or len(s)!=2 or not isinstance(s[0],str) or not s[0].strip()
                or type(s[1]) is not int or not 1<=s[1]<=limit for s in stages) or
            sum(s[1] for s in stages)!=len(rows)):
            raise ValueError(f'每阶段须有名称和 1–{limit} 步，总数须与动作数相符')
    return dict(b,items=clean,lead=b.get('lead',''))


def compact_actions(blocks,wrap):
    """Keep the full instruction as one label only within a single staged step."""
    import re
    edits=[]
    result=list(blocks)
    for i,b in enumerate(blocks):
        if (b.get('relation')!='sequence' or 'stages' not in b or b.get('preserveFields') or
                type(b.get('startAt',1)) is not int or
                b.get('compare') or b.get('compareGroup') or b.get('sequenceGroup') or
                (i+1<len(blocks) and blocks[i+1].get('compare'))):
            continue
        width=STAGE_GRID[len(b['stages'])][2]-16
        rows=list(b['items'])
        for j,(action,detail) in enumerate(rows):
            if not detail or not 2<=len(action)<=16 or not detail.endswith(action):
                continue
            prefix=detail[:-len(action)]
            if prefix and not re.search(r'(?:才可|才能|才|方可|方能|后再|后可|，再)$',prefix):
                continue
            if '\n' in detail or '\r' in detail or wrap(detail,20,width)>1:
                continue
            rows[j]=[detail,'']
            edits.append(dict(page=i+1,step=b.get('startAt',1)+j,action=action,retained=detail))
        result[i]=dict(b,items=rows)
    return result,edits


def compact_role(b,wrap):
    """Reuse the staged flow or the headline + list only where the actual text fits."""
    rows=b['items']
    def fits(t,size,w,n=1):
        return wrap(t,size,w)<=n
    if 'stages' in b:
        width=STAGE_GRID[len(b['stages'])][2]-16
        if (fits(b['title'],40,1020) and fits(b['lead'],18,1000) and
            all(fits(title,24,196) for title,_ in b['stages']) and
            all(fits(a,20,width) and fits(d,16,width) for a,d in rows)):
            return 'steps-stages'
        raise ValueError('阶段流程文字超限。沿实际阶段分块并保留各阶段标题、原文和连续编号')
    if (5<=len(rows)<=8 and fits(b['title'],40,370,2) and fits(b['lead'],20,370,4) and
        all(fits(a,20,200) and fits(d,16,304,2) if d else fits(a,20,510) for a,d in rows)):
        return 'steps-side'
    return None


def options(rows,wrap):
    # Dynamic programming: keep the least crowded, most balanced split per page count.
    paths=[{} for _ in range(len(rows)+1)]
    paths[0][0]=(0,())
    for end in range(2,len(rows)+1):
        for count in range(5,1,-1):
            start=end-count
            if start<0 or not paths[start]:
                continue
            pitch=min(112,360//count)
            chunk=rows[start:end]
            tall=max(max(wrap(a,18,250 if b else 988)*26,wrap(b,16,708)*24) for a,b in chunk)
            if tall>pitch:
                continue
            for pages,(cost,sizes) in paths[start].items():
                choice=(cost+count*count,sizes+(count,))
                old=paths[end].get(pages+1)
                if not old or choice[0]<old[0] or (choice[0]==old[0] and choice[1]>old[1]):
                    paths[end][pages+1]=choice
    return paths[-1]


def paginate(blocks,expected,wrap):
    blocks=[normalize_flow(b) for b in blocks]
    groups={b.get('sequenceGroup') for b in blocks if isinstance(b.get('sequenceGroup'),str)}
    plans={0:(0,())}
    expanded=set()
    for i,b in enumerate(blocks):
        rows=b.get('items',[])
        variants={1:(0,())}
        if b.get('relation')=='sequence' and 'stages' in b:
            compact_role(b,wrap)
        elif b.get('relation')=='sequence' and len(rows)>5:
            if b.get('compare') or b.get('compareGroup') or (i+1<len(blocks) and blocks[i+1].get('compare')):
                raise ValueError('对照流程请按对应步骤成组拆页')
            variants=options(rows,wrap)
            if compact_role(b,wrap):
                variants[1]=(0,(len(rows),))
            if not variants:
                raise ValueError(f'第{i+1}段单步说明超出行高，请另页保留详情')
            expanded.add(i)
        new={}
        for pages,(cost,parts) in plans.items():
            for n,(weight,sizes) in variants.items():
                if not expected and n!=min(variants):continue
                total=pages+n
                if total not in new or cost+weight<new[total][0]:
                    new[total]=(cost+weight,parts+(sizes,))
        plans=new
    if not expanded:return blocks,[]
    if expected and expected not in plans:
        raise ValueError(f'指定 {expected} 页无法完整排入，当前可用页数 {sorted(plans)}')
    out,report=[],[]
    for i,(b,sizes) in enumerate(zip(blocks,plans[expected or min(plans)][1])):
        if not sizes:
            out.append(b)
            continue
        group=b.get('sequenceGroup')
        if 'sequenceGroup' not in b:
            group=f'auto-flow-{i+1}'
            while group in groups:group+='-'
            groups.add(group)
        start=0
        report.append(dict(block=i+1,firstPage=len(out)+1,stepsPerPage=sizes))
        if len(sizes)==1:
            out.append(b)
            continue
        for j,count in enumerate(sizes):
            page=dict(b,sequenceGroup=group,items=b['items'][start:start+count])
            if j:
                # The introduction belongs to the complete flow, not to every chunk.
                page['lead']=''
                page.pop('startAt',None)
            out.append(page)
            start+=count
    return out,report


def audit_flow(blocks):
    """Turn likely repetition into a copy-editing question, never a deletion."""
    from difflib import SequenceMatcher
    import re
    def plain(text):
        return re.sub(r'[\W_]+','',text).casefold()
    findings=[]
    for i,b in enumerate(blocks):
        if b.get('relation')!='sequence':
            continue
        echoes=[]
        stages=[plain(name) for name,_ in b.get('stages',[])]
        if stages and (len(set(stages))!=len(stages) or all(
                re.fullmatch(r'(?:第?[一二三123]+阶段|阶段0?[一二三123]|第?[一二三123]+部分|part[123]|phase[123])',s)
                for s in stages)):
            findings.append(dict(pages=[i+1],code='stageEvidence',
                message='阶段名重复或只有序号。对照原文检查业务边界，原文指定的阶段保留，否则用连续清单。'))
        conditions=[]
        for n,(action,detail) in enumerate(b['items'],b.get('startAt',1)):
            a,d=plain(action),plain(detail)
            if len(a)>=2 and d.endswith(a) and re.search(r'(才可|才能|才|方可|方能|后再|后可)$',d[:-len(a)]):
                conditions.append(str(n).zfill(2))
            elif a and d and len(d)<=len(a)+5 and SequenceMatcher(None,a,d).ratio()>=.60:
                echoes.append(str(n).zfill(2))
        if conditions:
            findings.append(dict(pages=[i+1],code='actionCondition',steps=conditions,
                message='第 '+'、'.join(conditions)+' 步含前置条件。可将条件与动作合成一句，保留限制语气。必须逐字保留或合并后超限时保持原文。'))
        if echoes:
            findings.append(dict(pages=[i+1],code='actionEcho',steps=echoes,
                message='复核第 '+'、'.join(echoes)+' 步说明是否只重复动作。保留条件、对象和例外。'))
        if (i and b.get('sequenceGroup') and b['sequenceGroup']==blocks[i-1].get('sequenceGroup')
                and b['title']==blocks[i-1]['title'] and b['lead'] and b['lead']==blocks[i-1].get('lead')):
            findings.append(dict(pages=[i,i+1],code='repeatedFlowIntro',
                message='同一流程连续使用相同标题与导语，请核对能否合页或仅保留必要提醒。'))
    return findings
