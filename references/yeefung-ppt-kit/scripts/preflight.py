"""Read-only employee preflight for local PPTX. Standard library; optional PowerPoint."""
import argparse, posixpath, re, zipfile
from pathlib import Path
from urllib.parse import unquote
from xml.etree import ElementTree as ET

R='{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
def audit(path,mode='customer'):
    findings=[]
    def add(page,kind,msg):
        findings.append((page,kind,msg))
    with zipfile.ZipFile(path) as z:
        parts=set(z.namelist())
        def xml(k):
            return ET.fromstring(z.read(k))
        def relations(k):
            base,name=posixpath.split(k)
            f=base+'/_rels/'+name+'.rels'
            if f not in parts:return {}
            return {e.get('Id'):posixpath.normpath(posixpath.join(base,unquote(e.get('Target')))).lstrip('/')
                    for e in xml(f) if e.get('TargetMode')!='External'}
        p='ppt/presentation.xml'
        links=relations(p)
        slides=[links[t.get(R+'id')] for t in xml(p).findall('./{*}sldIdLst/{*}sldId')]
        if not slides:raise ValueError('没有幻灯片')
        def content(t):
            return ''.join(x.text or '' for x in t.findall('.//{*}t')).strip()
        def name(t):
            e=t.find('./*/{*}cNvPr')
            return e.get('name','') if e is not None else ''
        roots=[xml(k) for k in slides]
        fields=[{name(t):content(t) for t in r.findall('.//{*}sp')} for r in roots]
        for i,(k,r,values) in enumerate(zip(slides,roots,fields),1):
            rel=relations(k)
            names={x.get('name') for x in r.findall('.//{*}cNvPr')}
            texts=[content(t) for t in r.findall('.//{*}sp')+r.findall('.//{*}tc')]
            txt='\n'.join(texts)
            for e in r.iter():
                rid=e.get(R+'embed')
                if rid and (rel.get(rid) not in parts or not z.getinfo(rel[rid]).file_size):
                    add(i,'修复','缺少图片或嵌入资源 '+rid)
                if e.tag.split('}')[-1]=='hlinkClick' and e.get('action')=='ppaction://hlinksldjump':
                    if rel.get(e.get(R+'id')) not in slides:add(i,'修复','内部跳转目标不存在')
            for t in r.findall('.//{*}sp'):
                if not re.fullmatch(r'章节\d+',name(t)):continue
                h=t.find('.//{*}hlinkClick')
                target=rel.get(h.get(R+'id')) if h is not None else None
                if target not in slides:
                    add(i,'复核','目录未关联有效章节 '+content(t))
                else:
                    j=slides.index(target)
                    title=fields[j].get('章节名称')
                    if title and title!=content(t):
                        add(i,'复核','目录「%s」对应 P%02d「%s」，请统一名称'%(content(t),j+1,title))
            for n in names:
                for src,dst in [('方案底板','箭头'),('服务底板','箭头'),('案例底板','案例照片'),('产品底板','产品照片')]:
                    if n.startswith(src) and n[len(src):].isdigit() and dst+n[len(src):] not in names:
                        add(i,'复核',n+' 缺少 '+dst+'，检查是否删除或改名')
            if '页码' in values:
                num=values['页码']
                if num in ('','X','x','XX'):add(i,'修复','页码未填')
                elif num.isdigit() and ('怡丰 PPT 模板' in txt or '内部试用' in txt) and int(num)!=i-1:
                    add(i,'复核','页码 '+num+' 与封面不计页的顺序不符')
            markers=sorted(set(re.findall('待核对|待核(?!对)|待确认|待补充|待填写|点击此处添加|单击此处添加|TBD|XXX',txt)))
            if markers:add(i,'外发前处理','、'.join(markers)+'，核对资料后替换')
            if mode=='customer':
                sample=sorted(set(re.findall('示例数据|内部试用|仅供内部|内部评审|通用模板|·\\s*模板',txt)))
                if sample:add(i,'外发前处理','、'.join(sample)+'，检查标题、正文及页脚')
                if 'O 总览' in txt and 'E 编辑' in txt:add(i,'复核','封面含网页快捷键，确认是否适用于 PowerPoint')
            if re.search(r'NO\.\s*1|业内率先|行业第一|首批',txt,re.I):
                add(i,'复核','领先性表述需有时间、范围及依据')
            if any(n.startswith('体系证书') for n in names):
                add(i,'复核','对照证书核实有效期、名称及浅色边缘')
    return len(slides),sorted(set(findings))

def office(path,count,visual=None):
    if visual:
        from visual_review import collect,save
        visual.mkdir(parents=True,exist_ok=False)
        pages=[]
    import win32com.client
    app=win32com.client.Dispatch('PowerPoint.Application')
    def walk(shapes):
        for o in shapes:
            if o.Type==6:yield from walk(o.GroupItems)
            elif o.HasTextFrame and o.TextFrame.HasText:yield o
    deck=app.Presentations.Open(str(path.resolve()),True,False,False)
    issues=[];total=0
    try:
        if deck.Slides.Count!=count:raise ValueError('页数不一致')
        for i in range(1,count+1):
            if visual:
                sl=deck.Slides(i)
                sl.Export(str(visual.resolve()/('P%02d.png'%i)),'PNG',1280,round(1280*deck.PageSetup.SlideHeight/deck.PageSetup.SlideWidth))
                pages.append(collect(sl))
            for o in walk(deck.Slides(i).Shapes):
                total+=1
                t=o.TextFrame.TextRange
                if t.BoundWidth>o.Width+1 or t.BoundHeight>o.Height+1:
                    issues.append((i,'复核',o.Name+' 文字可能超框'))
    finally:deck.Close()
    if visual:save(visual,pages)
    return total,issues

def main():
    a=argparse.ArgumentParser()
    a.add_argument('file',type=Path)
    a.add_argument('--mode',choices=['template','customer'],default='customer')
    a.add_argument('--visual',type=Path,help='新建本地目录保存逐页渲染和视觉复核数据，需 PowerPoint')
    a.add_argument('--office',action='store_true')
    a.add_argument('--out',type=Path)
    args=a.parse_args()
    if args.file.suffix.lower()!='.pptx':a.error('仅支持 .pptx')
    if args.out and args.out.suffix.lower()!='.md':a.error('报告须用 .md')
    count,issues=audit(args.file,args.mode)
    status='未测 PowerPoint 文字边界'
    if args.visual and args.visual.exists():a.error('请指定尚不存在的视觉复核目录')
    if args.office or args.visual:
        try:
            n,extra=office(args.file,count,args.visual)
            issues+=extra
            status='PowerPoint 已只读检查 %d 个文字对象，疑似超框 %d 个'%(n,len(extra))
        except Exception as exc:
            issues.append((0,'未测','PowerPoint 检查未完成 '+type(exc).__name__))
    if args.visual and (args.visual/'index.html').is_file():status+='。已生成逐页画面与同级文字差异线索，须另做视觉诊断。'
    lines=['# 怡丰 PPT 交付自检','',args.file.name+' · '+str(count)+' 页 · '+('客户稿' if args.mode=='customer' else '模板稿'),'',status,'']
    for kind in ('修复','外发前处理','复核','未测'):
        rows=[(i,m) for i,c,m in issues if c==kind]
        if rows:
            lines+=['## '+kind,'']+['- '+('P%02d'%i if i else '全稿')+' '+m for i,m in sorted(rows)]+['']
    lines+=['## 人工复核','','请核对原始资料和图中数字、证书有效期、遮挡裁切与字体替换，逐项试用导航并在副本换图改字。','本检查不读取图片内文字，不验证事实、备注或母版，不代表已批准外发。']
    report='\n'.join(lines)
    if args.out:
        if args.out.exists() and not args.out.read_text('utf8').startswith('# 怡丰 PPT 交付自检\n'):a.error('请使用新的报告文件名')
        args.out.write_text(report,encoding='utf8')
    else:print(report)
if __name__=='__main__':main()
