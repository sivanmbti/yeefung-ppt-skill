"""Build native brand decks from the packaged cover and checked body layouts."""
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
import argparse, json, re, shutil, subprocess, sys, tempfile
from lxml import etree as E
from native_charts import P, A, R, CT, REL, xml
from brand_check import check_body
from inspect_deck import inspect
from compose_layout import line_width

ROOT = Path(__file__).resolve().parents[1]
RID = '{'+R+'}id'
MASTER = 'ppt/slideMasters/slideMaster1.xml'
LAYOUT = 'ppt/slideLayouts/slideLayout7.xml'
COVER = 'ppt/slides/slide1.xml'
SLIDES = 'ppt/presentation.xml'
LINKS = 'ppt/_rels/presentation.xml.rels'
TYPES = '[Content_Types].xml'


def fields(cover):
    if not isinstance(cover,dict) or set(cover)-{'image','footer'}!={'title','subtitle','topics'}:
        raise ValueError('品牌封面需要 title、subtitle、topics')
    topics=cover['topics']
    if not isinstance(topics,list) or len(topics)!=3:
        raise ValueError('T01 封面需三个真实主题，其他结构请另选母页')
    result=dict(title=cover['title'],subtitle=cover['subtitle'])
    result.update({'topic'+str(i):t for i,t in enumerate(topics,1)})
    for key,val in result.items():
        small=key.startswith('topic')
        if (not isinstance(val,str) or not val.strip() or any(ord(c)<32 for c in val)
                or '{{' in val or line_width(val,16 if small else 80)>(140 if small else 640)):
            raise ValueError('封面字段为空或超出单行容量 '+key)
    if len(set(t.strip() for t in topics))!=3:
        raise ValueError('封面主题重复，请核对实际章节')
    if 'footer' in cover:
        footer=cover['footer']
        if not isinstance(footer,str) or not footer.strip() or any(ord(c)<32 for c in footer) or line_width(footer,12)>900:
            raise ValueError('封面页脚超限或为空')
    return result


def cover_parts(cover):
    values=fields(cover)
    parts={}
    with ZipFile(ROOT/'templates/text5.pptx') as src:
        for original,target in [(COVER,COVER),(LAYOUT,'ppt/slideLayouts/yfCover.xml')]:
            folder,base=original.rsplit('/',1)
            node=E.fromstring(src.read(original))
            if original==COVER:
                found=set()
                for t in node.iter(A+'t'):
                    if (t.text or '').startswith('{{'):
                        key=t.text[2:-2]
                        t.text=values[key]
                        found.add(key)
                if found!=set(values):raise ValueError('封面母稿槽位变化')
                if 'footer' in cover:
                    footer=next(t for t in node.iter(A+'t') if t.text=='深圳怡丰自动化科技有限公司')
                    footer.text=cover['footer']
                    shape=next(footer.iterancestors(P+'sp'))
                    shape.find('./'+P+'spPr/'+A+'xfrm/'+A+'ext').set('cx',str(940*9525))
                if 'image' in cover:
                    from PIL import Image
                    logo=next(pic for pic in node.iter(P+'pic') if pic.find('.//'+P+'cNvPr').get('name')=='YF-55')
                    logo.find('.//'+P+'cNvPr').set('name','封面产品图')
                    blip=logo.find('.//'+A+'blip')
                    for child in list(blip):blip.remove(child)
                    with Image.open(cover['image']) as im:
                        if im.format!='PNG' or im.mode!='RGBA' or im.getextrema()[3][0]!=0:
                            raise ValueError('封面产品图需使用透明 PNG 原图')
                        # Keep a gutter even when the second line fills its slot.
                        right=1224
                        left=164+max(line_width(values[key],80) for key in ('title','subtitle'))+48
                        scale=min((right-left)/im.width,492/im.height)
                        w,h=im.width*scale,im.height*scale
                    tr=logo.find('./'+P+'spPr/'+A+'xfrm')
                    tr.find(A+'off').attrib.update({'x':str(round((right-w)*9525)),'y':str(round((360-h/2)*9525))})
                    tr.find(A+'ext').attrib.update({'cx':str(round(w*9525)),'cy':str(round(h*9525))})
            rels=E.fromstring(src.read(folder+'/_rels/'+base+'.rels'))
            for rel in list(rels):
                kind=rel.get('Type').rsplit('/',1)[-1]
                if kind=='notesSlide':rels.remove(rel)
                elif kind=='slideLayout':rel.set('Target','../slideLayouts/yfCover.xml')
                elif kind=='image':
                    name=Path(rel.get('Target')).name
                    replace=original==COVER and 'image' in cover
                    if replace and rel.get('Id')=='rId6':
                        rels.remove(rel)
                        continue
                    parts['ppt/media/cover_'+name]=(Path(cover['image']).read_bytes()
                        if replace and rel.get('Id')=='rId5' else src.read('ppt/media/'+name))
                    rel.set('Target','../media/cover_'+name)
                elif kind!='slideMaster':raise ValueError('封面关系需要复核 '+kind)
            parts[target]=xml(node)
            parts[folder+'/_rels/'+Path(target).name+'.rels']=xml(rels)
    return parts


def assemble(body,dest,cover,views):
    from brand_views import set_views
    from native_layouts import slide_number
    with ZipFile(body) as z: files={p:z.read(p) for p in z.namelist()}
    def read(p):return E.fromstring(files[p])
    main,rels,types=map(read,[SLIDES,LINKS,TYPES])
    ids=main.find(P+'sldIdLst')
    # Shift physical parts as well as the logical order. Each slide stays in the same folder.
    for i in range(len(ids),0,-1):
        src='ppt/slides/slide%d.xml'%i
        root=read(src)
        slide_number(root,i)
        for field in root.findall('.//{*}fld[@type="slidenum"]/{*}t'):
            field.text=str(i+1).zfill(2)
        files['ppt/slides/slide%d.xml'%(i+1)]=set_views(xml(root),views[i-1])
        files['ppt/slides/_rels/slide%d.xml.rels'%(i+1)]=files['ppt/slides/_rels/slide%d.xml.rels'%i]
    for rel in rels:
        if rel.get('Type')==R+'/slide':
            i=int(re.fullmatch(r'slides/slide(\d+)\.xml',rel.get('Target'))[1])
            rel.set('Target','slides/slide%d.xml'%(i+1))
    ids.insert(0,E.Element(P+'sldId',{'id':str(max(int(n.get('id')) for n in ids)+1),RID:'rIdYFCover'}))
    E.SubElement(rels,REL+'Relationship',Id='rIdYFCover',Type=R+'/slide',Target='slides/slide1.xml')
    master=read(MASTER)
    layouts=master.find(P+'sldLayoutIdLst')
    E.SubElement(layouts,P+'sldLayoutId',{'id':str(1+max(int(n.get('id')) for n in layouts)),RID:'rIdYFCover'})
    mrel='ppt/slideMasters/_rels/slideMaster1.xml.rels'
    refs=read(mrel)
    E.SubElement(refs,REL+'Relationship',Id='rIdYFCover',Type=R+'/slideLayout',Target='../slideLayouts/yfCover.xml')
    for part,kind in [('slides/slide%d.xml'%len(ids),'slide'),('slideLayouts/yfCover.xml','slideLayout')]:
        E.SubElement(types,CT+'Override',PartName='/ppt/'+part,
                     ContentType='application/vnd.openxmlformats-officedocument.presentationml.'+kind+'+xml')
    for name,node in [(SLIDES,main),(LINKS,rels),(TYPES,types),(MASTER,master),(mrel,refs)]:
        files[name]=xml(node)
    files.update(cover_parts(cover))
    with ZipFile(dest,'x',ZIP_DEFLATED) as z:
        for name,data in files.items():z.writestr(name,data)


def audit(path,cover):
    pages=inspect(path)
    if [p['part'] for p in pages]!=['ppt/slides/slide%d.xml'%i for i in range(1,len(pages)+1)] or any(p['hidden'] for p in pages):
        raise ValueError('请核对放映页序或隐藏页')
    with ZipFile(path) as z:
        for name,data in cover_parts(cover).items():
            if name not in z.namelist() or z.read(name)!=data:
                raise ValueError('未沿用 T01 品牌封面或内容不符 '+name)
        for pg in pages[1:]:
            node=E.fromstring(z.read(pg['part']))
            for cell in node.findall('.//{*}tbl/{*}tr[1]/{*}tc'):
                ink=cell.find('.//{*}rPr/{*}solidFill/{*}srgbClr')
                bg=cell.find('./{*}tcPr/{*}solidFill/{*}srgbClr')
                if ink is not None and ink.get('val')=='FFFFFF' and (bg is None or bg.get('val')!='002FA7'):
                    raise ValueError('白字表头缺少品牌蓝底')
    return check_body(path,first_body=2)


def resolve_cover(data,src):
    cover=data.get('cover')
    fields(cover)
    if 'image' in cover:
        if not isinstance(cover['image'],str) or not cover['image'].strip():raise ValueError('封面原图路径为空')
        cover['image']=str((Path(src).resolve().parent/cover['image']).resolve())
    return cover


def build(src,dest,plan=False,expected=0,required=None):
    src=Path(src).resolve()
    data=json.loads(src.read_text('utf-8-sig'))
    if data.get('mode')!='brand':raise ValueError('需要 mode=brand')
    cover=resolve_cover(data,src)
    cover_parts(cover)
    if not isinstance(data.get('blocks'),list) or not data['blocks'] or not all(isinstance(b,dict) for b in data['blocks']):
        raise ValueError('品牌整稿至少需要一个正文块')
    if any(isinstance(b.get('canvas'),dict) and {'process','cases'}.intersection(b['canvas']) for b in data['blocks']):
        raise ValueError('process 和 cases 为保留组合名称')
    if expected and expected<2:raise ValueError('品牌整稿至少包含封面和一页正文')
    if required:data['requiredText']=data.get('requiredText',[])+required
    data.update(mode='layout',cover=False)
    from brand_views import prepare
    views=[prepare(b,src.parent) for b in data['blocks']]
    for b in data['blocks']:
        for ref in b.get('photos',[]):
            if isinstance(ref,dict):ref['deck']=str((src.parent/ref['deck']).resolve())
        if 'photos' in b:
            b['photos']=[str((src.parent/p).resolve()) if isinstance(p,str) else p for p in b['photos']]
        if 'features' in b:
            for row in b['features']:
                if row[0].lower().endswith('.svg'):row[0]=str((src.parent/row[0]).resolve())
    if not plan:
        dest=Path(dest).resolve()
        if dest.suffix.lower()!='.pptx' or dest.exists():raise ValueError('请选择新的 PPTX 文件名')
    with tempfile.TemporaryDirectory(prefix='yf-brand-') as tmp:
        work=Path(tmp)
        manuscript=work/'source.json'
        manuscript.write_text(json.dumps(data,ensure_ascii=False),'utf8')
        body=work/'body.pptx'
        cmd=[sys.executable,'-B','-X','utf8',str(ROOT/'scripts/compose_layout.py'),'--portable',
             str(manuscript),'--plan-only' if plan else str(body),str(expected-1 if expected else 0)]
        result=subprocess.run(cmd,encoding='utf8',capture_output=True)
        if result.returncode:raise ValueError(result.stderr.strip() or '正文编排失败')
        report=json.loads(result.stdout)
        summary=dict(version=report['version'],pages=1+report['pages'],route='T01/'+report['route'],
                     reviewed=False,rendered=False,body=report,bodyPageOffset=1)
        if plan:return dict(summary,status='PLAN_ONLY',requiredTextChecked=False)
        report.pop('file',None)
        trial=work/'brand.pptx'
        if any(views):
            # Pagination may insert continuation pages before a photo block.
            expanded=iter(v for v in views if v)
            selected=json.loads(body.with_suffix('.json').read_text('utf8'))
            views=[next(expanded) if role in ('canvas:cases','canvas:process') else [] for role in selected]
            if next(expanded,None) is not None:raise ValueError('取景与选版不一致')
        else:views=[[] for _ in range(report['pages'])]
        assemble(body,trial,cover,views)
        if audit(trial,cover)!=summary['pages']:raise ValueError('品牌页数异常')
        with trial.open('rb') as inp,dest.open('xb') as out:shutil.copyfileobj(inp,out)
        return dict(summary,status='DRAFT_OK',file=str(dest),brandChecked=True,
                    requiredTextChecked=report['requiredTextChecked'])


if __name__=='__main__':
    parser=argparse.ArgumentParser()
    parser.add_argument('src',type=Path)
    parser.add_argument('out',type=Path,nargs='?')
    parser.add_argument('--plan-only',action='store_true')
    parser.add_argument('--expected',type=int,default=0)
    parser.add_argument('--terms')
    parser.add_argument('--check',type=Path)
    args=parser.parse_args()
    if args.check:
        print(audit(args.check,resolve_cover(json.loads(args.src.read_text('utf-8-sig')),args.src)))
    else:
        if not args.plan_only and not args.out:parser.error('需要输出路径')
        import base64
        terms=json.loads(base64.b64decode(args.terms).decode('utf8')) if args.terms else []
        print(json.dumps(build(args.src,args.out,args.plan_only,args.expected,terms),ensure_ascii=False))
