"""Read-only slide inventory and scoped change check. Does not launch Office."""
import argparse, hashlib, json, posixpath, sys
from urllib.parse import unquote
from zipfile import ZipFile
from lxml import etree as ET

def scan_links(names,read):
    links={}
    external={}
    namespace='{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
    issues=[]
    for name in sorted(names):
        if not name.endswith('.rels'): continue
        folder,base=posixpath.split(name)
        folder=posixpath.dirname(folder)
        owner=posixpath.join(folder,base[:-5])
        refs=links[owner]={}
        outside=external[owner]={}
        for r in read(name):
            if not isinstance(r.tag,str): continue
            rid=r.get('Id')
            if not rid or rid in refs or rid in outside:
                issues.append(('missing or duplicate relationship ID',name,rid or '', ''))
                continue
            if not r.get('Type') or not r.get('Target'):
                issues.append(('incomplete relationship',name,rid or '', ''))
                continue
            if r.get('TargetMode')=='External':
                outside[rid]=(r.get('Type'),r.get('Target'))
                continue
            target=unquote(r.attrib['Target'].split('#')[0])
            dest=posixpath.normpath(posixpath.join(folder,target)).lstrip('/')
            if dest not in names: issues.append(('Broken internal links',name,rid,dest))
            refs[r.attrib['Id']]=(r.attrib['Type'].split('/')[-1],dest)

    # Check XML references as well as relationship targets. Never resolve external URLs.
    for owner in sorted(names):
        if not owner.startswith('ppt/') or not owner.endswith('.xml'):continue
        refs=links.get(owner,{})
        outside=external.get(owner,{})
        for obj in read(owner).iter():
            for key,rid in obj.attrib.items():
                if not key.startswith(namespace):continue
                if not rid and obj.tag in ('{http://schemas.openxmlformats.org/drawingml/2006/main}hlinkClick',
                                           '{http://schemas.openxmlformats.org/drawingml/2006/main}hlinkMouseOver'):
                    continue
                if rid not in refs and rid not in outside:
                    issues.append(('unresolved relationship ID',owner,rid,key))
                    continue
                if obj.tag=='{http://schemas.openxmlformats.org/drawingml/2006/chart}chart' and refs.get(rid,(None,))[0]!='chart':
                    issues.append(('expected chart relationship',owner,rid,refs.get(rid,('external',))[0]))
    return links,external,issues


def link_issues(path):
    with ZipFile(path) as z:
        names=set(z.namelist())
        if len(names)!=len(z.namelist()):raise ValueError('Duplicate archive paths')
        def read(name):
            return ET.fromstring(z.read(name),ET.XMLParser(resolve_entities=False,no_network=True))
        return scan_links(names,read)[2]


def link_delta(original,edited):
    from collections import Counter
    old,new=map(Counter,(link_issues(original),link_issues(edited)))
    def rows(counts):
        return [dict(code=code,part=part,id=rid,detail=detail,count=n)
                for (code,part,rid,detail),n in sorted(counts.items())]
    return dict(existing=rows(old & new),added=rows(new-old),resolved=rows(old-new))


def inspect(path, *, relationships=None):
    with ZipFile(path) as z:
        names=set(z.namelist())
        if len(names)!=len(z.namelist()):
            raise ValueError("Duplicate archive paths")
        def read(name):
            return ET.fromstring(z.read(name), ET.XMLParser(resolve_entities=False, no_network=True))
        links,external,issues=scan_links(names,read)
        if issues:raise ValueError(str(issues))
        namespace='{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
        pages=[]
        main='ppt/presentation.xml'
        for item in read(main).findall('./{*}sldIdLst/{*}sldId'):
            rid=item.get(namespace+'id')
            if links.get(main,{}).get(rid,(None,))[0]!='slide':
                raise ValueError(f'{main}: expected slide relationship {rid}')
            part=links[main][rid][1]
            slide=read(part)
            page=dict(page=len(pages)+1,part=part,hidden=slide.get('show') in ('0','false','off'),
                      text=[],tables=[],notes=[],charts=[],images=[])
            def paragraphs(node):
                return [''.join(t.text or '' for t in p.findall('.//{*}t'))
                        for p in node.findall('.//{*}p') if p.find('.//{*}t') is not None]
            for shape in slide.findall('.//{*}sp'):
                page['text'].extend(paragraphs(shape))
            for table in slide.findall('.//{*}tbl'):
                page['tables'].append([[' '.join(paragraphs(c)) for c in row.findall('./{*}tc')]
                                       for row in table.findall('./{*}tr')])
            digest=hashlib.sha256(z.read(part))
            pending=[part]
            seen={part}
            while pending:
                owner=pending.pop()
                for rid,reference in sorted(external.get(owner,{}).items()):
                    digest.update(repr((owner,rid,reference)).encode())
                for rid,(role,target) in sorted(links.get(owner,{}).items()):
                    if role not in ('slideLayout','slideMaster','theme','themeOverride','image','chart','package'):
                        continue
                    if role=='slideLayout' and owner!=part: continue
                    digest.update(repr((owner,rid,role,target)).encode())
                    if target not in seen:
                        seen.add(target)
                        pending.append(target)
                        digest.update(hashlib.sha256(z.read(target)).digest())
            for key,(kind,dest) in sorted(links.get(part,{}).items()):
                digest.update(repr((key,kind,dest)).encode())
                if kind=='notesSlide':
                    digest.update(z.read(dest))
                if kind=='notesSlide': page['notes']=paragraphs(read(dest))
                if kind=='chart': page['charts'].append(dest)
                if kind=='image': page['images'].append(dest)
            page['fingerprint']=digest.hexdigest()
            pages.append(page)
        if not pages: raise ValueError('No slides found')
        if relationships is not None:
            relationships.update(links)
        return pages

def compare(before,after,allowed):
    if len(before)!=len(after) or not allowed.issubset(range(1,len(before)+1)):
        raise ValueError('Page count or edit scope mismatch')
    return [a['page'] for a,b in zip(before,after)
            if a['page'] not in allowed and a['fingerprint']!=b['fingerprint']]

if __name__=='__main__':
    cli=argparse.ArgumentParser()
    cli.add_argument('file')
    cli.add_argument('--original')
    cli.add_argument('--allow',type=int,nargs='+')
    cli.add_argument('--link-delta',action='store_true')
    args=cli.parse_args()
    if args.link_delta:
        if not args.original or args.allow:cli.error('--link-delta requires --original and no --allow')
        delta=link_delta(args.original,args.file)
        sys.stdout.buffer.write(json.dumps(delta,ensure_ascii=False).encode('utf8'))
        sys.exit(1 if delta['added'] or delta['existing'] else 0)
    if args.allow and not args.original: cli.error('--allow requires --original')
    pages=inspect(args.file)
    changed=compare(inspect(args.original),pages,set(args.allow or [])) if args.original else []
    sys.stdout.buffer.write(json.dumps(dict(pages=pages,unexpected=changed),ensure_ascii=False).encode('utf8'))
    sys.exit(1 if changed else 0)
