"""Soft preferences over content-compatible candidates, never a page quota."""
def composition(role, block):
    if role.startswith('chart-'):
        return 'chart-side' if block.get('aside') else 'chart'
    if role.startswith('canvas:'):
        return 'custom'
    if role in ('decision-brief','statement','metric','focus'):
        return 'headline'
    if role in ('wide','panorama'):
        return 'scene'
    if role in ('side','portrait','S04','S01','G18'):
        return 'right-image'
    if role in ('action-pair','paired','paired-wrap','triptych','pair-columns','parallel',
                'timeline-across','steps-across','steps-stages'):
        return 'columns'
    if role in ('side-head','S04-head','G18-head'):
        return 'top-image'
    return 'rows'


def direction(blocks, intent, load, comparing):
    plan=[]
    for i,b in enumerate(blocks):
        linked=bool(comparing(blocks,i) or
                    (i+1<len(blocks) and comparing(blocks,i+1)))
        group=b.get('sequenceGroup')
        flow=bool(group and ((i and blocks[i-1].get('sequenceGroup')==group) or
                              (i+1<len(blocks) and blocks[i+1].get('sequenceGroup')==group)))
        purpose=intent[i]
        # A comparison is a continuous reading task, even at the end of a deck.
        if linked: beat='compare'
        elif flow: beat='flow'
        elif purpose=='decision': beat='conclusion'
        elif purpose=='scene': beat='scene'
        elif purpose=='action': beat='action'
        elif 'chart' in b or 'columns' in b or purpose in ('evidence','trend'): beat='evidence'
        elif i and load[i-1]>=100 and load[i]<60: beat='pause'
        else: beat='explain'
        plan.append(dict(page=i+1,beat=beat,load=round(load[i],1)))
    # Do not infer a business priority from word count or page position.
    for i,step in enumerate(plan):
        beat=step['beat']
        step['emphasis']='normal'
        if beat=='conclusion':
            step['emphasis']='decision'
        elif beat in ('evidence','explain','pause','action'):
            neighbors=[j for j in (i-1,i+1) if 0<=j<len(plan)
                       and plan[j]['beat']=='conclusion']
            if neighbors:
                step['emphasis']='support'
                step['adjacentDecisions']=[j+1 for j in neighbors]
    return plan


def cost(plan,i,current,prev,older):
    beat=plan[i]['beat']
    if beat in ('compare','flow') or current=='custom':
        return 0
    preferred={'conclusion':('headline',),'scene':('scene',),
               'action':('rows','columns'),'pause':('headline','scene'),
               'evidence':('chart','chart-side','rows','columns')}
    score=-3 if current in preferred.get(beat,()) else 0
    if not i or plan[i-1]['beat'] in ('compare','flow'):
        return score
    # The later page resolves the pair, including a decision after its evidence.
    strong=('headline','scene')
    if current in strong and prev in strong:
        if {plan[i-1]['emphasis'],plan[i]['emphasis']}=={'decision','support'}:
            score+=5
    if (i>=2 and plan[i-2]['beat'] not in ('compare','flow')
            and (current==prev==older or all(v in strong for v in (older,prev,current)))):
        score+=4
    if current==prev and current in ('headline','scene'):
        score+=3
    if current==prev and plan[i-1]['beat']!=beat:
        score+=2
    return score


def copy_findings(block,page):
    """Flag literal echoes and doubled comparators, without rewriting source facts."""
    import re
    seen=set()
    echoes=False
    doubled=False
    fields=[block.get('title'),block.get('lead')]
    fields.extend(t for _,t in block.get('elements',[]))
    for row in block.get('items',[]):
        if isinstance(row,(list,tuple)):
            fields.extend(row)
    for value in fields:
        if not isinstance(value,str):
            continue
        key=re.sub(r'\s+','',value).rstrip('。！？.!?')
        doubled |= bool(re.search(r'(?:高于|低于|超过)(?:不高于|不低于|不超过)\d',key))
        if len(key)>=8 and re.search(r'[a-zA-Z\u4e00-\u9fff]',key):
            echoes |= key in seen
            seen.add(key)
    if doubled:
        yield dict(pages=[page],code='doubleComparator',
                   message='比较词叠用。核对上限、下限和实际值，避免改变达标判断。')
    if echoes and not block.get('relation') and not block.get('columns'):
        yield dict(pages=[page],code='copyEcho',
                   message='本页有整句重复。核对标题、导语与要点，保留原始限制，合并重复表述。')


def copy_review(blocks):
    import re
    findings=[]
    evidence=[]
    for i,b in enumerate(blocks):
        findings.extend(copy_findings(b,i+1))
        # Detect recurring quantities across intervening topics, without rewriting
        # either comparison groups or quoted conditions.
        rows=[b.get('title',''),b.get('lead','')]
        rows.extend(t for _,t in b.get('elements',[]) if isinstance(t,str))
        rows.extend(v for pair in b.get('items',[]) for v in pair if isinstance(v,str))
        text=' '.join(rows)
        values=set(re.findall(r'(?<![\d.])\d+(?:\.\d+)?(?:万元|亿元|%|件|单|吨|人|台|套|辆)',re.sub(r'\s+','',text)))
        linked=bool(b.get('compare') or b.get('compareGroup') or b.get('sequenceGroup'))
        if not linked and not b.get('relation'):
            for j,prior in enumerate(evidence[:-1]):
                shared=prior & values
                if len(shared)>=3 and any(not (mid & shared) for mid in evidence[j+1:]):
                    findings.append(dict(pages=[j+1,i+1],code='returnToTopic',
                        message='隔页重复多组数值（'+'、'.join(sorted(shared)[:4])+'）。核对是否打断了同一决定，优先把依据、选项和启动条件放在一起。'))
                    break
            if len(values)>=3 and re.search(r'[两二三四五六七八九\d]项(?:叠加|合计|合并)',text):
                findings.append(dict(pages=[i+1],code='ambiguousTotal',
                    message='核对合计包含哪些项目。有多个同数量方案时，用项目名区分，避免只写项数。'))
        evidence.append(set() if linked else values)
        if not i or b.get('compare') or b.get('compareGroup') or b.get('sequenceGroup'):
            continue
        lead=b.get('lead')
        if isinstance(lead,str) and len(lead.strip())>=16 and lead==blocks[i-1].get('lead'):
            findings.append(dict(pages=[i,i+1],code='repeatedLead',
                message='相邻两页导语完全相同。核对各页新增信息，重复的必要限制与来源应保留。'))
    return findings


def repeated_grids(plan,roles):
    """One advisory per uninterrupted run. Comparisons and continuations are intentional."""
    start=0
    for end in range(1,len(plan)+1):
        first=plan[start]
        style=first['composition']
        if (end<len(plan) and roles[end]==roles[start] and plan[end]['composition']==style and
            first['beat'] not in ('compare','flow') and plan[end]['beat'] not in ('compare','flow')):
            continue
        if end-start>=3 and style in ('columns','rows','right-image','top-image'):
            yield dict(pages=list(range(start+1,end+1)),code='repeatedGrid',
                       message='连续页面重复同一布局。对照缩略图核对首要结论、证据和动作。若需要逐项查阅则保留一致布局。')
        start=end


def audit(plan,blocks,roles,visual,copy_checks=None):
    findings=copy_review(blocks) if copy_checks is None else list(copy_checks)
    start=None
    for i in range(len(plan)+1):
        if i<len(plan) and plan[i]['emphasis']=='decision':
            if start is None:start=i
        elif start is not None:
            if i-start>=2:
                findings.append(dict(pages=list(range(start+1,i+1)),code='decisionRun',
                    message='连续决策页。确认是否各需独立决定，若为同一结论的依据，请调整讲述用途并保留原文。'))
            start=None
    for i,(step,block,role) in enumerate(zip(plan,blocks,roles)):
        style=composition(role,block)
        step['composition']=style
        if (role=='steps-side' and not block.get('lead') and len(block['items'])>=5
                and 0<sum(bool(d) for _,d in block['items'])<=len(block['items'])//2):
            findings.append(dict(pages=[i+1],code='flowGrouping',
                message='标题独占一栏且仅少数动作有说明。检查原文是否有明确阶段，若有则按阶段分栏，例外紧跟对应动作。'))
        if step['emphasis']=='support' and style in ('headline','scene'):
            for page in step['adjacentDecisions']:
                if composition(roles[page-1],blocks[page-1]) in ('headline','scene'):
                    findings.append(dict(pages=sorted([i+1,page]),code='focusCompetition',
                        message='结论和相邻页面均采用强构图，请确认主次。优先让支撑页展示原始依据。'))
        if step['beat']=='compare':
            continue
        if i>=2 and all(p['beat']!='compare' for p in plan[i-2:i]):
            trio=plan[i-2:i+1]
            if min(p['load'] for p in trio)>=100:
                findings.append(dict(pages=[i-1,i,i+1],code='readingRun',
                    message='连续三页阅读量高。先列共同结论，再分组呈现证据，完整保留条件与出处。'))
            if all(p['beat']!='flow' and p['composition'] in ('headline','scene') for p in trio):
                findings.append(dict(pages=[i-1,i,i+1],code='peakRun',
                    message='连续三页强强调。保留核心结论的主导位置，支撑页优先展示原始证据。'))
        if not visual or not i or plan[i-1]['beat']=='compare':
            continue
        a,b=[v['distribution'] for v in visual[i-1:i+1]]
        if (a and b and a['center'] and b['center'] and
            abs(a['center'][0]-b['center'][0])>300 and step['beat']==plan[i-1]['beat']):
            shift=b['center'][0]-a['center'][0]
            titles=[row.get('title') for row in visual[i-1:i+1]]
            delta=titles[1][0]-titles[0][0] if all(titles) else None
            anchor='标题位置未识别' if delta is None else f'标题左缘横移 {delta:+} px'
            findings.append(dict(pages=[i,i+1],code='weightShift',
                centerDeltaX=shift,titleDeltaX=delta,
                message=f'画面重心横移 {shift:+} px，{anchor}。对照图片主体、标题与下一页阅读起点。'))
    findings.extend(repeated_grids(plan,roles))
    return dict(pages=plan,findings=findings)

def infer_text_intent(blocks):
    """Infer a preference only when the author left plain text unstructured."""
    evidence=[]
    for page,b in enumerate(blocks,1):
        if any(k in b for k in ('purpose','relation','compare','compareGroup','sequenceGroup',
               'columns','chart','canvas','branches','parent','features','measure')) or b.get('photos') or b.get('lead'):
            continue
        rows=b.get('items')
        if not isinstance(rows,list) or len(rows)!=3 or not all(
                isinstance(r,list) and len(r)==2 and all(isinstance(t,str) and t.strip() for t in r) for r in rows):
            continue
        labels=[r[0].strip().rstrip('：:') for r in rows]
        title=b.get('title')
        if not isinstance(title,str):
            continue
        pair=frozenset(labels[1:])
        if labels[0] in ('判定条件','验收条件','判定标准','判断依据','验收标准','触发条件') and pair in (
                {'达标','未达标'},{'通过','未通过'},{'满足','不满足'},{'符合','不符合'}):
            purpose,reason='outcomes','先读判定依据，再对照两种互斥结果'
        elif (any(word in title for word in ('核对','检查清单','核查清单')) and
              len(set(labels))==3 and
              any(label in ('异常处置','异常处理','停止条件','暂停条件') and
                  not any(term in detail for term in ('无需','不必','不再','不应','不暂停')) and
                  any(term in detail for term in ('立即停','禁止','不得','暂停'))
                  for label,(_,detail) in zip(labels,rows))):
            purpose,reason='action','逐行核对要求，让异常条件和处置动作在同一行对应'
        elif (title.strip().startswith(('建议','提议','拟于','拟在')) and
              any(x in labels for x in ('范围','试点范围','实施范围','适用范围')) and
              any(x in labels for x in ('目标','试点目标','验收目标','验收标准','验收条件')) and
              len(set(labels))==3):
            purpose,reason='decision','标题提出建议，正文给出范围和目标'
        else:
            continue
        blocks[page-1]=dict(b,purpose=purpose)
        evidence.append(dict(page=page,purpose=purpose,reason=reason))
    return evidence
