
import {LIMITS,assertProjectSize} from './security.js';
export const pickerTypes=[{description:'SlideBridge 講演データ',accept:{'application/octet-stream':['.slidebridge'],'application/json':['.json']}}];
export const saveTypes=[{description:'SlideBridge 大容量講演データ',accept:{'application/octet-stream':['.slidebridge']}}];
export function backupName(name){return (String(name||'presentation').replace(/[\\/:*?"<>|\u0000-\u001f]/g,'_').slice(0,120)||'presentation')+'.slidebridge'}
export const fileStamp=f=>({size:f.size,modified:f.lastModified});
export const sameStamp=(a,b)=>!!a&&!!b&&a.size===b.size&&a.modified===b.modified;
export class DriveConflict extends Error{constructor(){super('別のPCなどで同期ファイルが更新されました。上書きせず停止しました。最新版を開くか、新しい名前で保存してください。');this.name='DriveConflict'}}
function chunk64(bytes){let s='';for(let i=0;i<bytes.length;i+=8192)s+=String.fromCharCode(...bytes.subarray(i,i+8192));return btoa(s)}
// Keep videos as native Blobs while editing; encode in bounded chunks only at export.
async function makeLegacyBackup(project,minutes=60,progress=()=>{}){
 assertProjectSize(project.slides);const estimate=project.slides.reduce((n,s)=>n+(s.src?.length||0)+JSON.stringify({...s,src:undefined,videos:undefined}).length+((s.videos||[]).reduce((a,v)=>a+Math.ceil(v.blob.size/3)*4+512,0)),0);if(estimate>LIMITS.legacyBackup)throw Error('旧JSON形式の安全上限を超えます。「Driveに新規保存」で大容量形式に保存してください。');const parts=['{"format":"slidebridge-v1","name":',JSON.stringify(project.name),',"keep":',JSON.stringify(!!project.keep),',"presentationSettings":',JSON.stringify({plannedMinutes:minutes}),',"slides":['];
 for(let i=0;i<project.slides.length;i++){const {videos,...slide}=project.slides[i];if(i)parts.push(',');const json=JSON.stringify(slide);if(!videos?.length)parts.push(json);else{parts.push(json.slice(0,-1),',"videos":[');for(let j=0;j<videos.length;j++){if(j)parts.push(',');const {blob,...meta}=videos[j];if(!(blob instanceof Blob)||!/^video\/(mp4|webm|quicktime|ogg)$/.test(blob.type))throw Error('動画データが不正です');parts.push(JSON.stringify(meta).slice(0,-1),',"data":"data:',blob.type,';base64,');const chunk=3*1024*1024;for(let k=0;k<blob.size;k+=chunk)parts.push(chunk64(new Uint8Array(await blob.slice(k,k+chunk).arrayBuffer())));parts.push('"}')}parts.push(']}')}progress(i+1,project.slides.length);if(i%15===0)await new Promise(r=>setTimeout(r,0))}
 parts.push(']}');const out=new Blob(parts,{type:'application/json'});if(out.size>LIMITS.legacyBackup)throw Error('旧JSON形式の上限を超えました。大容量形式で保存してください');return out
}
const MAGIC='SBPACK2\n',FRAME_LIMIT=24*1024*1024;
function frame(value){const data=new Blob([JSON.stringify(value)],{type:'application/json'});if(data.size>FRAME_LIMIT)throw Error('講演メタデータが大きすぎます');const len=new Uint8Array(4);new DataView(len.buffer).setUint32(0,data.size,true);return [len,data]}
export async function makeBackup(project,minutes=60,progress=()=>{},legacy=false){
 if(legacy)return makeLegacyBackup(project,minutes,progress);
 assertProjectSize(project.slides);const parts=[MAGIC,...frame({name:project.name,keep:!!project.keep,plannedMinutes:minutes,count:project.slides.length})];for(let i=0;i<project.slides.length;i++){const {videos,...s}=project.slides[i],media=(videos||[]).map(({blob,...v})=>{if(!(blob instanceof Blob)||!/^video\/(mp4|webm|quicktime|ogg)$/.test(blob.type))throw Error('動画データが不正です');return {...v,mime:blob.type,size:blob.size}});parts.push(...frame({...s,videos:media}));for(const v of videos||[])parts.push(v.blob);progress(i+1,project.slides.length);if(i%15===0)await new Promise(r=>setTimeout(r,0))}const blob=new Blob(parts,{type:'application/octet-stream'});if(blob.size>LIMITS.backup)throw Error('講演ファイルが1200MiBを超えています');return blob
}
export async function readBackup(file,validate){
 if(!file||file.size<1||file.size>LIMITS.backup)throw Error('講演ファイルは1200MiB以下を指定してください');let raw,minutes;
 if(await file.slice(0,MAGIC.length).text()===MAGIC){let cursor=MAGIC.length,totalMedia=0,totalImages=0;const readFrame=async()=>{if(cursor+4>file.size)throw Error('講演ファイルが途中で切れています');const n=new DataView(await file.slice(cursor,cursor+4).arrayBuffer()).getUint32(0,true);cursor+=4;if(!n||n>FRAME_LIMIT||cursor+n>file.size)throw Error('講演メタデータのサイズが不正です');const v=JSON.parse(await file.slice(cursor,cursor+n).text());cursor+=n;return v};const head=await readFrame();if(!head||!Number.isInteger(head.count)||head.count<0||head.count>LIMITS.remoteSlides)throw Error('スライド件数が不正です');const slides=[];for(let i=0;i<head.count;i++){const s=await readFrame();if(!s||typeof s!=='object'||!Array.isArray(s.videos)||s.videos.length>LIMITS.mediaCount)throw Error('スライド形式が不正です');totalImages+=typeof s.src==='string'?s.src.length:0;if(totalImages>LIMITS.bytes)throw Error('画像合計の上限を超えました');const videos=[];for(const {mime,size,...v} of s.videos){if(!/^video\/(mp4|webm|quicktime|ogg)$/.test(mime)||!Number.isInteger(size)||size<1||(totalMedia+=size)>LIMITS.mediaBytes||cursor+size>file.size)throw Error('動画データのサイズまたは形式が不正です');videos.push({...v,blob:file.slice(cursor,cursor+size,mime)});cursor+=size}slides.push({...s,videos})}if(cursor!==file.size)throw Error('講演ファイルに余分なデータがあります');raw={format:'slidebridge-v1',name:head.name,keep:head.keep,slides};minutes=head.plannedMinutes
 }else{if(file.size>LIMITS.legacyBackup)throw Error('旧JSON形式は450MiB以下を使用してください。元のPCで大容量形式に保存し直してください。');raw=JSON.parse(await file.text());minutes=raw.presentationSettings?.plannedMinutes}
 const project=validate(raw);return {project,minutes:Number.isFinite(minutes)&&minutes>=1&&minutes<=720?Math.round(minutes):null,stamp:fileStamp(file)}
}
export async function writeBackup(handle,blob,expected){
 if(!sameStamp(fileStamp(await handle.getFile()),expected))throw new DriveConflict();
 const writer=await handle.createWritable({mode:'exclusive'});let committed=false;
 try{await writer.write(blob);if(!sameStamp(fileStamp(await handle.getFile()),expected))throw new DriveConflict();await writer.close();committed=true;const file=await handle.getFile();if(file.size!==blob.size)throw Error('保存後のサイズ確認に失敗しました');return fileStamp(file)}finally{if(!committed)try{await writer.abort()}catch{}}
}
