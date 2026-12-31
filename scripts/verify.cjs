'use strict'
// Exact validation of this engine's unedited, stored ZIP only.
module.exports=function verify(template,buf,expected,data,about=false){
 if(require('node:crypto').createHash('sha256').update(template).digest('hex')!==
 (about?'ad293b751ad386a49e3d2f99df28eabd347a51179062dc36496e88cc1187c6e8':'85a7725b42c53f4808b715a18d652bb5b39ce0c3a758132cb5e3e7744d6ac439'))throw Error('Unverified template version')
 if(!buf.equals(expected))throw Error('Not the intact draft for this input')
 const end=buf.length-22
 if(buf.readUInt32LE(end)!==0x06054b50)throw Error('Invalid ZIP end')
 let pos=buf.readUInt32LE(end+16)
 const pages=new Set(),values=new Set()
 for(let i=0;i<buf.readUInt16LE(end+10);i++){
  if(buf.readUInt32LE(pos)!==0x02014b50)throw Error('Invalid directory')
  const size=buf.readUInt32LE(pos+24),n=buf.readUInt16LE(pos+28)
  const path=buf.toString('utf8',pos+46,pos+46+n)
  const offset=buf.readUInt32LE(pos+42)
  if(buf.readUInt32LE(offset)!==0x04034b50||buf.toString('utf8',offset+30,offset+30+n)!==path)throw Error(path)
  if(/^ppt\/slides\/slide\d+\.xml$/.test(path)){
   pages.add(path)
   const xml=buf.toString('utf8',offset+30+n,offset+30+n+size)
   if(xml.includes('{{')||!xml.includes('</p:sld>'))throw Error(path)
   for(const m of xml.matchAll(/<a:t(?: [^>]*)?>([^<]*)<\/a:t>/g))
    values.add(m[1].replaceAll('&lt;','<').replaceAll('&gt;','>').replaceAll('&amp;','&').trim().replace(/^｜ /,''))
  }
  pos+=46+n
 }
 if(pos!==end||pages.size!==(about?6:5))throw Error('Invalid slide count or directory')
 for(const [key,v] of Object.entries(data))if(!values.has(v))throw Error('Missing text '+key)
}
