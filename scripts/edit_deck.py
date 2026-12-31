"""Local, guarded PPTX edits. Resolve by slide order and shape id, never by global substitution."""
import argparse
from copy import copy
import hashlib
import json
from pathlib import Path
import shutil
import tempfile
from zipfile import ZipFile
from lxml import etree as E
from inspect_deck import inspect

P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'


def check(test, message):
    if not test:
        raise ValueError(message)


def read(data):
    node = E.fromstring(data, E.XMLParser(resolve_entities=False, no_network=True))
    check(not node.getroottree().docinfo.doctype, '不支持含文档类型声明的页面')
    return node


def paragraphs(slide):
    """Include grouped shapes and native table cells. Never address fields by accident."""
    for obj in slide.iter(P+'sp', P+'graphicFrame'):
        tag = obj.find('./*/'+P+'cNvPr')
        if tag is None:
            continue
        groups=[]
        for parent in obj.iterancestors(P+'grpSp'):
            meta=parent.find(P+'nvGrpSpPr/'+P+'cNvPr')
            if meta is not None:
                groups.append(dict(shape=int(meta.get('id')),name=meta.get('name')))
        groups.reverse()
        bodies = [(None, obj.find(P+'txBody'))]
        for r, row in enumerate(obj.findall('.//'+A+'tbl/'+A+'tr'), 1):
            bodies.extend(([r, c], cell.find(A+'txBody'))
                          for c, cell in enumerate(row.findall(A+'tc'), 1))
        for cell, body in bodies:
            if body is None:
                continue
            for pos, para in enumerate(body.findall(A+'p'), 1):
                plain = all(n.tag in (A+'r', A+'pPr', A+'endParaRPr') for n in para)
                line = ''.join(n.text or '' for n in para.iter(A+'t'))
                yield dict(shape=int(tag.get('id')), name=tag.get('name'), paragraph=pos,
                           cell=cell, text=line, plain=plain, groups=groups), para


def patch_line(para, before, after):
    runs = para.findall(A+'r')
    nodes = [r.find(A+'t') for r in runs]
    check(nodes and all(n is not None for n in nodes), '原文含非普通文字')
    # Retain common prefix and suffix, including all their original run boundaries.
    left = 0
    while left < min(len(before), len(after)) and before[left] == after[left]:
        left += 1
    right = 0
    while right < min(len(before), len(after))-left and before[-1-right] == after[-1-right]:
        right += 1
    stop = len(before)-right
    positions = []
    start = 0
    for run, n in zip(runs, nodes):
        end = start+len(n.text or '')
        if (start < stop and end > left) or (left == stop and start <= left <= end):
            style = run.find(A+'rPr')
            signature = E.tostring(style, method='c14n') if style is not None else b''
            check(not run.findall('.//'+A+'hlinkClick') and not run.findall('.//'+A+'hlinkMouseOver'),
                  '涉及超链接文字，请用宿主编辑')
            positions.append((n, start, end, signature))
        start = end
    check(len({s for _, _, _, s in positions}) == 1, '变更跨不同字形或格式边界，请用宿主编辑')
    for i, (n, start, end, _) in enumerate(positions):
        old = n.text or ''
        n.text = (old[:max(0, left-start)] + (after[left:len(after)-right] if i == 0 else '')
                  + old[max(0, stop-start):])
        if n.text != n.text.strip():
            n.set('{http://www.w3.org/XML/1998/namespace}space','preserve')
    check(''.join(n.text or '' for n in nodes) == after, '文字写入与预期不一致')


def revise(source, plan=None, output=None):
    source = Path(source)
    check(source.suffix.lower()=='.pptx', '仅处理未加密的 PPTX 副本')
    if output is not None:
        output = Path(output)
        check(output.suffix.lower()=='.pptx' and not output.exists(), '须另存到未使用的 PPTX 文件名')
    digest = hashlib.sha256(source.read_bytes()).hexdigest()
    pages = inspect(source)
    with ZipFile(source) as src:
        if plan is None:
            return dict(sha256=digest, pages=[
                dict(page=p['page'], hidden=p['hidden'], part=p['part'],
                     objects=[addr for addr, _ in paragraphs(read(src.read(p['part'])))])
                for p in pages])
        check(output and set(plan)=={'sha256','edits'} and plan['sha256']==digest,
              '原件已变化或未提供原件校验值，请重新定位')
        check(isinstance(plan['edits'],list) and plan['edits'], '没有编辑项')
        check(not any(n.lower().startswith('_xmlsignatures/') or n.lower().endswith('vbaproject.bin')
                      for n in src.namelist()), '签名或宏文件不自动改写')
        roots, seen, expected, reviewed_targets = {}, set(), [], []
        for change in plan['edits']:
            check(set(change) in ({'page','shape','paragraph','before','after'},
                                  {'page','shape','paragraph','before','after','cell'}), '编辑字段不符')
            page, ident, idx = (change[k] for k in ('page','shape','paragraph'))
            cell = change.get('cell')
            check(all(type(i) is int and i>0 for i in (page,ident,idx)) and page<=len(pages),
                  '页码或对象地址无效')
            check(cell is None or (isinstance(cell,list) and len(cell)==2 and
                  all(type(i) is int and i>0 for i in cell)), '表格行列地址无效')
            part = pages[page-1]['part']
            check(sum(p['part']==part for p in pages)==1,'同页被多处复用')
            if part not in roots:
                roots[part] = read(src.read(part))
            key = (part,ident,idx,tuple(cell or ()))
            check(key not in seen, '同一段落重复指定')
            seen.add(key)
            matches = [(a,p) for a,p in paragraphs(roots[part])
                       if (a['shape'],a['paragraph'],a['cell'])==(ident,idx,cell)]
            check(len(matches)==1,'对象不存在或编号重复')
            addr, para = matches[0]
            before, after = change['before'], change['after']
            check(addr['plain'] and addr['text']==before and before and isinstance(after,str)
                  and after.strip() and after!=before and not any(ord(c)<32 for c in after),
                  '旧文不符、无变化、含字段、空白或换行')
            patch_line(para,before,after)
            expected.append((part,dict(addr,text=after)))
            reviewed_targets.append(dict(page=page,hidden=pages[page-1]['hidden'],shape=ident,
                                         paragraph=idx,cell=cell,groups=addr['groups']))
        with tempfile.TemporaryDirectory(dir=output.parent) as temp:
            trial = Path(temp)/'edited.pptx'
            with ZipFile(trial,'w') as dst:
                for info in src.infolist():
                    name = info.filename
                    data = E.tostring(roots[name],encoding='UTF-8',xml_declaration=True,standalone=True) if name in roots else src.read(info)
                    # ZipFile writes offsets and CRC back into the supplied ZipInfo.
                    # Keep src's metadata intact for the byte-for-byte readback.
                    dst.writestr(copy(info),data)
            after_pages=inspect(trial)
            check([(p['part'],p['hidden'],p['notes']) for p in after_pages]==
                  [(p['part'],p['hidden'],p['notes']) for p in pages], '页序、隐藏状态或备注发生变化')
            with ZipFile(trial) as result:
                check(src.namelist()==result.namelist() and not result.testzip(),'部件完整性异常')
                check(all(src.read(n)==result.read(n) for n in src.namelist() if n not in roots),
                      '非目标部件发生变化')
                for part, addr in expected:
                    check(sum(a==addr for a,_ in paragraphs(read(result.read(part))))==1, '重新读回失败')
            check(hashlib.sha256(source.read_bytes()).hexdigest()==digest,'原文件已变化')
            with output.open('xb') as dest, trial.open('rb') as staged:
                shutil.copyfileobj(staged,dest)
    return dict(file=str(output), pages=len(pages), changed=sorted(roots), edits=len(seen),
                targets=reviewed_targets,otherPartsUnchanged=True, reviewed=False)


if __name__=='__main__':
    cli = argparse.ArgumentParser()
    cli.add_argument('source')
    cli.add_argument('--plan',type=Path)
    cli.add_argument('--output')
    args = cli.parse_args()
    if bool(args.plan)!=bool(args.output):
        cli.error('需同时提供 --plan 和 --output')
    plan = json.loads(args.plan.read_text('utf-8-sig')) if args.plan else None
    print(json.dumps(revise(args.source,plan,args.output),ensure_ascii=False))

