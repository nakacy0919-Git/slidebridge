// Minimal bounded OOXML ZIP reader. No extraction to filesystem, no ZIP64 or encrypted files.
import {LIMITS} from './security.js';
const MiB=1024*1024;
export function inspectZip(buffer){
 const v=new DataView(buffer), bytes=new Uint8Array(buffer),n=v.byteLength;
 const fail=()=>{throw Error('PPTXのZIP構造が不正か、対応上限を超えています')};
 const u16=o=>v.getUint16(o,true),u32=o=>v.getUint32(o,true);
 if(n<22||n>LIMITS.source)fail();
 let end=-1;for(let p=n-22;p>=Math.max(0,n-65557);p--){if(u32(p)===0x06054b50&&p+22+u16(p+20)===n){end=p;break}}
 if(end<0||u16(end+4)||u16(end+6)||u16(end+8)!==u16(end+10))fail();
 const count=u16(end+10),size=u32(end+12),start=u32(end+16);
 if(!count||count>LIMITS.archiveEntries||size===0xffffffff||start===0xffffffff||start+size!==end)fail();
 const decoder=new TextDecoder('utf-8',{fatal:true}),entries=new Map();let p=start,total=0;
 for(let i=0;i<count;i++){
  if(p+46>end||u32(p)!==0x02014b50)fail();
  const flags=u16(p+8),method=u16(p+10),compressed=u32(p+20),plain=u32(p+24),nameLen=u16(p+28),extra=u16(p+30),comment=u16(p+32),disk=u16(p+34),offset=u32(p+42);
  if(p+46+nameLen+extra+comment>end||!nameLen||disk||flags&0x41||![0,8].includes(method)||compressed===0xffffffff||plain===0xffffffff||offset===0xffffffff||plain>LIMITS.source||compressed>LIMITS.source||plain>Math.max(compressed*1000,4*MiB))fail();
  total+=plain;if(total>LIMITS.archiveBytes)fail();
  const name=decoder.decode(bytes.subarray(p+46,p+46+nameLen));
  if(name.length>1024||name.startsWith('/')||name.includes('\\')||name.includes('\0')||name.split('/').some(x=>x==='..'||x==='.')||entries.has(name))fail();
  if(offset+30>start||u32(offset)!==0x04034b50||u16(offset+6)!==flags||u16(offset+8)!==method)fail();
  const localNameLen=u16(offset+26),localExtra=u16(offset+28),data=offset+30+localNameLen+localExtra;
  if(data+compressed>start||localNameLen!==nameLen||decoder.decode(bytes.subarray(offset+30,offset+30+localNameLen))!==name||(method===0&&plain!==compressed))fail();
  entries.set(name,{name,method,compressed,plain,data});p+=46+nameLen+extra+comment;
 }
 if(p!==end)fail();
 return {entries,bytes};
}
export function openBoundedZip(buffer){
 const {entries,bytes}=inspectZip(buffer);
 return {file(name){const entry=entries.get(name);if(!entry||name.endsWith('/'))return null;return {size:entry.plain,
  async async(kind){
   const {method,data,compressed,plain}=entry,limit=Math.min(kind==='string'?8*MiB:kind==='media'?LIMITS.mediaBytes:64*MiB,plain);
   if(plain>limit)throw Error('PPTX内の展開対象が大きすぎます');
   let out;
   if(method===0)out=bytes.slice(data,data+compressed);
   else{
    let stream;try{stream=new Blob([bytes.subarray(data,data+compressed)]).stream().pipeThrough(new DecompressionStream('deflate-raw'))}catch{throw Error('このブラウザではPPTXの安全な展開が非対応です。ChromeまたはPDFを使用してください')}
    const reader=stream.getReader();out=new Uint8Array(plain);let used=0;try{while(true){const {done,value}=await reader.read();if(done)break;if(used+value.byteLength>limit){await reader.cancel();throw Error('PPTXの展開サイズ上限を超えました')}out.set(value,used);used+=value.byteLength}if(used!==plain)throw Error('PPTXの展開サイズが一致しません')}finally{reader.releaseLock()}
   }
   if(kind==='string')return new TextDecoder('utf-8',{fatal:true}).decode(out);
   if(kind==='uint8array'||kind==='media')return out;
   throw Error('Unsupported ZIP output');
  }
 }}}
}

export async function openBoundedZipFile(file){
 const fail=()=>{throw Error('PPTXのZIP構造が不正か、対応上限を超えています')};
 const n=file.size;if(n<22||n>LIMITS.source)fail();
 const tailStart=Math.max(0,n-65557),tail=new Uint8Array(await file.slice(tailStart).arrayBuffer()),tv=new DataView(tail.buffer);let e=-1;
 for(let p=tail.length-22;p>=0;p--)if(tv.getUint32(p,true)===0x06054b50&&p+22+tv.getUint16(p+20,true)===tail.length){e=p;break}
 if(e<0||tv.getUint16(e+4,true)||tv.getUint16(e+6,true)||tv.getUint16(e+8,true)!==tv.getUint16(e+10,true))fail();
 const count=tv.getUint16(e+10,true),size=tv.getUint32(e+12,true),start=tv.getUint32(e+16,true);
 if(!count||count>LIMITS.archiveEntries||size>32*MiB||start+size!==tailStart+e)fail();
 const bytes=new Uint8Array(await file.slice(start,start+size).arrayBuffer()),v=new DataView(bytes.buffer),u16=o=>v.getUint16(o,true),u32=o=>v.getUint32(o,true),decoder=new TextDecoder('utf-8',{fatal:true}),entries=new Map();let p=0,total=0;
 for(let i=0;i<count;i++){if(p+46>size||u32(p)!==0x02014b50)fail();const flags=u16(p+8),method=u16(p+10),compressed=u32(p+20),plain=u32(p+24),nameLen=u16(p+28),extra=u16(p+30),comment=u16(p+32),disk=u16(p+34),offset=u32(p+42);
 if(p+46+nameLen+extra+comment>size||!nameLen||disk||flags&0x41||![0,8].includes(method)||compressed>LIMITS.source||plain>LIMITS.source||plain>Math.max(compressed*1000,4*MiB)||offset+30>start||(method===0&&plain!==compressed))fail();
 total+=plain;if(total>LIMITS.archiveBytes)fail();const name=decoder.decode(bytes.subarray(p+46,p+46+nameLen));if(name.length>1024||name.startsWith('/')||name.includes('\\')||name.includes('\0')||name.split('/').some(x=>x==='..'||x==='.')||entries.has(name))fail();entries.set(name,{name,flags,method,compressed,plain,offset,nameLen});p+=46+nameLen+extra+comment}
 if(p!==size)fail();
 return {file(name){const item=entries.get(name);if(!item||name.endsWith('/'))return null;return {size:item.plain,async async(kind){
 const {flags,method,compressed,plain,offset,nameLen}=item,limit=kind==='string'?8*MiB:kind==='media'?LIMITS.mediaBytes:64*MiB;if(plain>limit)throw Error('PPTX内の展開対象が大きすぎます');
 const head=new DataView(await file.slice(offset,offset+30).arrayBuffer());if(head.byteLength!==30||head.getUint32(0,true)!==0x04034b50||head.getUint16(6,true)!==flags||head.getUint16(8,true)!==method||head.getUint16(26,true)!==nameLen)fail();
 const data=offset+30+nameLen+head.getUint16(28,true);if(data+compressed>start||decoder.decode(await file.slice(offset+30,offset+30+nameLen).arrayBuffer())!==name)fail();
 const source=file.slice(data,data+compressed);let blob=source;
 if(method!==0){const reader=source.stream().pipeThrough(new DecompressionStream('deflate-raw')).getReader(),parts=[];let used=0;try{while(true){const {done,value}=await reader.read();if(done)break;used+=value.byteLength;if(used>plain||used>limit){await reader.cancel();throw Error('PPTXの展開サイズ上限を超えました')}parts.push(value)}if(used!==plain)fail();blob=new Blob(parts)}finally{reader.releaseLock()}}
 if(kind==='media')return blob;if(kind==='string')return decoder.decode(await blob.arrayBuffer());if(kind==='uint8array')return new Uint8Array(await blob.arrayBuffer());throw Error('Unsupported ZIP output')
 }}}}
}
