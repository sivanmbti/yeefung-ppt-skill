"""Collect visual review evidence; the reviewer must inspect actual pages."""
from collections import defaultdict
from pathlib import Path
import json

def collect(slide):
    rows=[]
    def visit(shapes,group=''):
        for o in shapes:
            if o.Type==6:
                visit(o.GroupItems,group+'/'+o.Name)
                continue
            row=dict(name=o.Name,group=group,box_pt=[round(v,2) for v in (o.Left,o.Top,o.Width,o.Height)],type=o.Type)
            if o.HasTextFrame and o.TextFrame.HasText:
                t=o.TextFrame.TextRange
                row.update(text=t.Text,lines=t.Lines().Count,pt=t.Font.Size,bold=t.Font.Bold,
                           ink_pt=[round(v,2) for v in (t.BoundLeft,t.BoundTop,t.BoundWidth,t.BoundHeight)])
                try:
                    c=t.Font.Color
                    if c.Type==1:row['rgb']='#%02X%02X%02X'%tuple((c.RGB>>i)&255 for i in (0,8,16))
                except Exception:pass
            rows.append(row)
    visit(slide.Shapes)
    return rows

def variations(pages):
    stats=defaultdict(lambda:defaultdict(list))
    for i,rows in enumerate(pages,1):
        for o in rows:
            if o['name'] not in ('页标题','页脚说明','页码','分节序号','章节名称','章节编号'):continue
            for key in ('pt','bold','rgb'):
                if key in o and o[key]!=-2:stats[(o['name'],key)][o[key]].append(i)
    return [role+' '+{'pt':'字号（pt）','bold':'粗体状态','rgb':'颜色'}[attr]+'　'+' / '.join(str(v)+' · '+', '.join('P%02d'%i for i in ids) for v,ids in groups.items()) for (role,attr),groups in stats.items() if len(groups)>1]

def reading_flags(pages):
    out=[]
    for i,rows in enumerate(pages,1):
        footer=next((o['pt'] for o in rows if o['name'] in ('页脚说明','页脚') and o.get('pt',0)>0),None)
        body=[o for o in rows if o['name'].startswith(('正文','要点正文','公司介绍','项目说明','参数','条件','说明','测试能力','标准与专利')) and o.get('pt',0)>0]
        if footer and body:
            size=min(o['pt'] for o in body)
            if size<footer:out.append('P%02d 正文或条件最小 %g pt，页脚 %g pt。检查关键条件能否读清。'%(i,size,footer))
        edge=next((o['box_pt'][1] for o in rows if o['name'] in ('页脚线','页脚分隔线')),None)
        if edge:
            near=[o['name'] for o in rows if o['name'].startswith(('月桂','证书名称','奖状说明','图注','正文','要点正文','案例照片')) and o['box_pt'][1]+o['box_pt'][3]>=edge]
            if near:out.append('P%02d %s 外框触及页脚线，核实可见边缘及留白。'%(i,'、'.join(near)))
    return out

def save(folder,pages):
    import html
    notes=reading_flags(pages)+variations(pages)
    (folder/'metrics.json').write_text(json.dumps(dict(pages=pages,compare=notes),ensure_ascii=False,indent=1),'utf8')
    cards=''.join(f'<a href="P{i:02}.png"><img src="P{i:02}.png" alt="P{i:02}">P{i:02}</a>' for i in range(1,len(pages)+1))
    (folder/'index.html').write_text('<!doctype html><meta charset="utf-8"><title>怡丰 · 视觉复核</title><style>body{background:#f2f2f2;color:#1a1a1a;margin:3%;font:16px/1.6 Arial,"Microsoft YaHei"}main{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,390px),1fr));gap:18px}img{display:block;width:100%}a{color:#002fa7;text-decoration:none}h1{font-size:24px}</style><h1>视觉复核 · '+str(len(pages))+' 页</h1>点击进入整页，支持逐页对照、局部放大和原图坐标。以下为结构和文字层级复核线索，请按页型和原稿判断。<ul>'+''.join('<li>'+html.escape(n)+'</li>' for n in notes)+'</ul><main>'+cards+'</main>'+VIEWER,encoding='utf8')

VIEWER=r'''<style>
dialog{width:94vw;max-width:94vw;padding:12px;border:1px solid #e6e6e6}nav{display:flex;align-items:center;gap:6px;flex-wrap:wrap;margin-bottom:10px}button{font:inherit;color:#002fa7;border:1px solid #e6e6e6;background:white;padding:4px 10px;cursor:pointer}button[aria-pressed=true]{background:#002fa7;color:white}#view{height:76vh;overflow:auto;background:#f2f2f2}#zoom{max-width:none;cursor:crosshair}#pos{margin-left:auto;font:14px monospace}dialog::backdrop{background:#1a1a1acc}
</style>
<dialog id="inspect"><nav><button id="back">返回总览</button><button id="prev">上一页</button><strong id="num"></strong><button id="next">下一页</button><button data-scale="0">整页</button><button data-scale="1">100%</button><button data-scale="2">200%</button><button data-scale="4">400%</button><output id="pos"></output></nav><div id="view"><img id="zoom" alt="原始导出画面"></div>移动鼠标查看原图坐标，点击画面以该点为中心放大。方向键翻页，Esc 返回总览。</dialog>
<script>
const el=id=>document.getElementById(id),dlg=el('inspect'),pane=el('view'),pic=el('zoom'),cards=[...document.querySelectorAll('main a')],scales=[...document.querySelectorAll('[data-scale]')];
let page=0,scale=0;
function center(){return [(pane.scrollLeft+pane.clientWidth/2)/Math.max(1,pic.offsetWidth),(pane.scrollTop+pane.clientHeight/2)/Math.max(1,pic.offsetHeight)].map(v=>Math.min(1,v))}
function size(k,focus){
 scale=k;let w=pic.naturalWidth,h=pic.naturalHeight;if(!w)return;
 pic.style.width=(k?w*k:Math.floor(Math.min(pane.clientWidth,pane.clientHeight*w/h)))+'px';
 pic.style.imageRendering=k>1?'pixelated':'auto';
 pane.scrollLeft=pic.offsetWidth*focus[0]-pane.clientWidth/2;pane.scrollTop=pic.offsetHeight*focus[1]-pane.clientHeight/2;
 scales.forEach(b=>b.setAttribute('aria-pressed',Number(b.dataset.scale)===k))
}
function show(i,k=0,focus=[.5,.5]){
 if(i<0||i>=cards.length)return;
 if(!dlg.open)dlg.showModal();page=i;el('num').textContent=cards[i].textContent;el('pos').textContent='';
 el('prev').disabled=i===0;el('next').disabled=i===cards.length-1;
 pic.onload=()=>size(k,focus);pic.src=cards[i].href
}
function point(e){let r=pic.getBoundingClientRect();return [(e.clientX-r.left)/r.width,(e.clientY-r.top)/r.height]}
pic.onmousemove=e=>{let [x,y]=point(e);el('pos').textContent='X '+Math.floor(x*pic.naturalWidth)+'  Y '+Math.floor(y*pic.naturalHeight)+' px'};
pic.onclick=e=>size(scale>=4?0:scale?scale*2:2,point(e));
cards.forEach((c,i)=>c.onclick=e=>{e.preventDefault();show(i)});
scales.forEach(b=>b.onclick=()=>size(Number(b.dataset.scale),scale?center():[.5,.5]));
el('prev').onclick=()=>show(page-1,scale,center());el('next').onclick=()=>show(page+1,scale,center());el('back').onclick=()=>dlg.close();
dlg.onkeydown=e=>{if(['ArrowLeft','ArrowRight'].includes(e.key)){e.preventDefault();show(page+(e.key==='ArrowLeft'?-1:1),scale,center())}};
window.addEventListener('resize',()=>{if(dlg.open)size(scale,center())});
const match=location.hash.match(/^#P(\d+)-(\d+)-(\d+)$/);
if(match){show(Number(match[1])-1);pic.onload=()=>size(4,[Number(match[2])/pic.naturalWidth,Number(match[3])/pic.naturalHeight])}
</script>'''
