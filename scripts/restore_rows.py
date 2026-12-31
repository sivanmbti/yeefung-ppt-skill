"""Restore undersized single runs and colliding body slots in a native key-rows copy."""
from pathlib import Path
from zipfile import ZipFile
from copy import copy
import tempfile,shutil,argparse,json
from inspect_deck import inspect
from native_charts import ET,linked,require,xml,R


def slots(root):
    result={}
    for shape in root.findall('./{*}cSld/{*}spTree/{*}sp'):
        ph=shape.find('./{*}nvSpPr/{*}nvPr/{*}ph')
        if ph is None or ph.get('type')!='body':continue
        idx=int(ph.get('idx','0'))
        if idx<3:continue
        require(idx not in result,'占位符重复')
        result[idx]=shape
    return result


def box(shape):
    t=shape.find('./{*}spPr/{*}xfrm')
    require(t is not None and not t.attrib,'无法确认变换')
    return tuple(int(t.find('{*}'+tag).get(k)) for tag,keys in [('off',('x','y')),('ext',('cx','cy'))] for k in keys)


def collisions(boxes):
    hit=set()
    for i,(x,y,w,h) in boxes.items():
        for j,(a,b,c,d) in boxes.items():
            if i<j and min(x+w,a+c)>max(x,a) and min(y+h,b+d)>max(y,b):
                hit.update((i,j))
    return hit


def restore(src,page,dest):
    src,dest=Path(src),Path(dest)
    require(src.suffix.lower()==dest.suffix.lower()=='.pptx' and not dest.exists(),'需要新副本')
    pages=inspect(src)
    require(1<=page<=len(pages) and not pages[page-1]['hidden'],'请选择可见页')
    part=pages[page-1]['part']
    require(sum(p['part']==part for p in pages)==1,'页面复用')
    with ZipFile(src) as z,tempfile.TemporaryDirectory(dir=dest.parent) as folder:
        require(len(set(z.namelist()))==len(z.namelist()) and not any(
            n.lower().startswith('_xmlsignatures/') or n.lower().endswith('vbaproject.bin') for n in z.namelist()),'拒绝签名、宏或重复部件')
        def read(n):return ET.fromstring(z.read(n),ET.XMLParser(resolve_entities=False,no_network=True))
        slide=read(part)
        links=read(str(Path(part).parent.as_posix())+'/_rels/'+Path(part).name+'.rels')
        refs=[r for r in links if r.get('Type')==R+'/slideLayout']
        require(len(refs)==1,'版式关系不唯一')
        layout=read(linked(z,part,refs[0].get('Id'),'slideLayout'))
        require(layout.find('{*}cSld').get('name')=='怡丰 · 逐行要点','仅支持逐行要点')
        current,base=slots(slide),slots(layout)
        require(current and current.keys()==base.keys(),'原生槽位无法对应')
        boxes={i:box(s) for i,s in current.items()}
        changes=[]
        hit=collisions(boxes)
        for i,s in current.items():
            target=box(base[i])
            if i in hit and boxes[i]!=target:
                require(boxes[i][2:]==target[2:],'尺寸被修改，需人工核对')
                off=s.find('./{*}spPr/{*}xfrm/{*}off')
                off.set('x',str(target[0]))
                off.set('y',str(target[1]))
                changes.append((i,'overlap'))
            props=s.findall('.//{*}rPr')
            if any(0<int(r.get('sz','0'))<975 for r in props):
                require(len(props)==1,'混合字号需人工核对')
                size=base[i].find('.//{*}defRPr').get('sz')
                require(size in ('1200','1500'),'版式字号异常')
                props[0].set('sz',size)
                changes.append((i,'smallText'))
        require(not collisions({i:box(s) for i,s in current.items()}),'修订后仍有框相交')
        if not changes:return []
        tmp=Path(folder)/'trial.pptx'
        with ZipFile(tmp,'w') as out:
            for entry in z.infolist():
                out.writestr(copy(entry),xml(slide) if entry.filename==part else z.read(entry))
        after=inspect(tmp)
        after[page-1]['fingerprint']=pages[page-1]['fingerprint']
        require(after==pages,'内容变化')
        with ZipFile(tmp) as result:
            require(all(z.read(n)==result.read(n) for n in z.namelist() if n!=part),'非目标部件变化')
            restored=ET.fromstring(result.read(part))
            original=read(part)
            for i,reason in changes:
                old,new=slots(original)[i],slots(restored)[i]
                if reason=='smallText':
                    new.find('.//{*}rPr').set('sz',old.find('.//{*}rPr').get('sz'))
                else:
                    for key in ('x','y'):
                        new.find('.//{*}off').set(key,old.find('.//{*}off').get(key))
            require(ET.tostring(original)==ET.tostring(restored),'非目标属性变化')
        with tmp.open('rb') as f,dest.open('xb') as out:shutil.copyfileobj(f,out)
        return changes


if __name__=='__main__':
    cli=argparse.ArgumentParser()
    cli.add_argument('source')
    cli.add_argument('page',type=int)
    cli.add_argument('output')
    a=cli.parse_args()
    print(json.dumps(restore(a.source,a.page,a.output)))
