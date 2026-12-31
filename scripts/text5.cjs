'use strict';
// Fixed, small OOXML template. Store each entry unchanged except slide text.
function generate(pack,data){
 if(Object.hasOwn(pack.limits,'closing'))data={...data,closing:'智造空间、驱动效率、赋能未来'}
 const enc=new TextEncoder(),limits=pack.limits, errors=[]
 for(const [k,max] of Object.entries(limits)){
  const v=data[k]
  if(typeof v!=='string'||!v.trim()||v!==v.trim()||v.length>max||/[\x00-\x1f{}\uFFFE\uFFFF\uD800-\uDFFF]/u.test(v))
   errors.push((pack.labels[k]||k)+'（1–'+max+' 字，单行）')
 }
 for(const k of Object.keys(data))if(!Object.hasOwn(limits,k))errors.push('未知字段 '+k)
 if(errors.length)throw Error(errors.join('、'))
 const seen=new Set(),parts=[],index=[]
 let offset=0
 const u16=n=>[n&255,n>>>8&255],u32=n=>[...u16(n),...u16(n>>>16)]
 const crcTable=Array.from({length:256},(_,c)=>{
  for(let i=0;i<8;i++)c=(c>>>1)^((c&1)?0xedb88320:0)
  return c
 })
 for(const [path,b64] of Object.entries(pack.files)){
  const name=enc.encode(path)
  let bytes=Uint8Array.from(atob(b64),x=>x.charCodeAt(0))
  if(/^ppt\/slides\/slide[1-5]\.xml$/.test(path)){
   let xml=new TextDecoder().decode(bytes).replace(/\{\{(\w+)\}\}/g,(_,key)=>{
    if(!Object.hasOwn(limits,key))throw Error(key)
    seen.add(key)
    return data[key].replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;')
   })
   if(path==='ppt/slides/slide2.xml'){
    xml=xml.replace('x="1400175" y="2286000"','x="1038225" y="2857500"')
           .replace('x="1400175" y="3429000"','x="1762125" y="2857500"')
   }
   if(xml.includes('{{'))throw Error(path)
   bytes=enc.encode(xml)
  }
  let crc=-1
  for(const b of bytes)crc=crcTable[(crc^b)&255]^(crc>>>8)
  const length=u32(bytes.length)
  const common=[20,0,0,8,0,0,0,0,33,0,...u32(~crc),...length,...length,...u16(name.length),0,0]
  const header=Uint8Array.of(80,75,3,4,...common,...name)
  parts.push(header,bytes)
  index.push(Uint8Array.of(80,75,1,2,20,0,...common,0,0,0,0,0,0,0,0,0,0,...u32(offset),...name))
  offset+=header.length+bytes.length
 }
 if(seen.size!==Object.keys(limits).length)throw Error('底稿字段不匹配')
 const size=index.reduce((n,b)=>n+b.length,0),count=u16(index.length)
 const out=new Uint8Array(offset+size+22)
 let pos=0
 for(const part of [...parts,...index,Uint8Array.of(80,75,5,6,0,0,0,0,...count,...count,...u32(size),...u32(offset),0,0)]){
  out.set(part,pos);pos+=part.length
 }
 return out
}
if(typeof module!=='undefined' && require.main===module){
 const fs=require('node:fs'),path=require('node:path')

 const z=require('node:zlib')
 const about=process.argv.slice(4).includes('--about')
 const raw=fs.readFileSync(path.join(__dirname,about?'../templates/text5-about.pptx':'../templates/text5.pptx'))
 const files={}
 let pos=0
 while(raw.readUInt32LE(pos)===0x04034b50){
  const flags=raw.readUInt16LE(pos+6),method=raw.readUInt16LE(pos+8)
  if(flags&9||![0,8].includes(method))throw Error('Unsupported template ZIP')
  const end=pos+30+raw.readUInt16LE(pos+26),start=end+raw.readUInt16LE(pos+28)
  const name=raw.toString('utf8',pos+30,end)
  const body=raw.subarray(start,start+raw.readUInt32LE(pos+18))
  const bytes=method?z.inflateRawSync(body):body
  if(bytes.length!==raw.readUInt32LE(pos+22))throw Error(name)
  files[name]=bytes.toString('base64')
  pos=start+body.length
 }
 if(raw.readUInt32LE(pos)!==0x02014b50||!files['ppt/presentation.xml'])throw Error('Invalid template')
 const pack={files,labels:{},limits:require('../catalog/templates.json').limits}
 const [input,output,mode]=process.argv.slice(2).filter((v,i)=>i<2||v!=='--about')
 if(mode && mode!=='--check')throw Error('Unknown option')
 if(!output?.endsWith('.pptx'))throw Error('input.json output.pptx')
 const data=JSON.parse(fs.readFileSync(input,'utf8').replace(/^\uFEFF/,''))
 const expected=generate(pack,data)
 const verify=require('./verify.cjs')
 if(mode==='--check')verify(raw,fs.readFileSync(output),expected,data,about)
 else {
  const tmp=output+'.'+require('node:crypto').randomUUID()+'.tmp'
  fs.writeFileSync(tmp,expected,{flag:'wx'})
  try{
   verify(raw,fs.readFileSync(tmp),expected,data,about)
   fs.copyFileSync(tmp,output,fs.constants.COPYFILE_EXCL)
  }finally{fs.unlinkSync(tmp)}
 }
 console.log(JSON.stringify({status:'DRAFT_OK',file:path.resolve(output),pages:about?6:5,visualReview:false,businessReview:false}))
}
