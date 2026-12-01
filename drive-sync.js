
import {LIMITS,assertProjectSize} from './security.js';
export const pickerTypes=[{description:'SlideBridge 講演データ',accept:{'application/json':['.slidebridge.json','.json']}}];
export function backupName(name){return (String(name||'presentation').replace(/[\\/:*?"<>|\u0000-\u001f]/g,'_').slice(0,120)||'presentation')+'.slidebridge.json'}
export const fileStamp=f=>({size:f.size,modified:f.lastModified});
export const sameStamp=(a,b)=>!!a&&!!b&&a.size===b.size&&a.modified===b.modified;
export class DriveConflict extends Error{constructor(){super('別のPCなどで同期ファイルが更新されました。上書きせず停止しました。最新版を開くか、新しい名前で保存してください。');this.name='DriveConflict'}}
function chunk64(bytes){let s='';for(let i=0;i<bytes.length;i+=8192)s+=String.fromCharCode(...bytes.subarray(i,i+8192));return btoa(s)}
// Keep videos as native Blobs while editing; encode in bounded chunks only at export.
export async function makeBackup(project,minutes=60,progress=()=>{}){
 assertProjectSize(project.slides);const parts=['{"format":"slidebridge-v1","name":',JSON.stringify(project.name),',"keep":',JSON.stringify(!!project.keep),',"presentationSettings":',JSON.stringify({plannedMinutes:minutes}),',"slides":['];
 for(let i=0;i<project.slides.length;i++){const {videos,...slide}=project.slides[i];if(i)parts.push(',');const json=JSON.stringify(slide);if(!videos?.length)parts.push(json);else{parts.push(json.slice(0,-1),',"videos":[');for(let j=0;j<videos.length;j++){if(j)parts.push(',');const {blob,...meta}=videos[j];if(!(blob instanceof Blob)||!/^video\/(mp4|webm|quicktime|ogg)$/.test(blob.type))throw Error('動画データが不正です');parts.push(JSON.stringify(meta).slice(0,-1),',"data":"data:',blob.type,';base64,');const chunk=3*1024*1024;for(let k=0;k<blob.size;k+=chunk)parts.push(chunk64(new Uint8Array(await blob.slice(k,k+chunk).arrayBuffer())));parts.push('"}')}parts.push(']}')}progress(i+1,project.slides.length);if(i%15===0)await new Promise(r=>setTimeout(r,0))}
 parts.push(']}');const out=new Blob(parts,{type:'application/json'});if(out.size>LIMITS.backup)throw Error('同期ファイルが800MiBを超えています');return out
}
export async function readBackup(file,validate){if(!file||file.size<1||file.size>LIMITS.backup)throw Error('講演ファイルは800MiB以下のSlideBridge JSONを指定してください');const raw=JSON.parse(await file.text()),project=validate(raw);const n=raw.presentationSettings?.plannedMinutes;return {project,minutes:Number.isFinite(n)&&n>=1&&n<=720?Math.round(n):null,stamp:fileStamp(file)}}
export async function writeBackup(handle,blob,expected){
 if(!sameStamp(fileStamp(await handle.getFile()),expected))throw new DriveConflict();
 const writer=await handle.createWritable({mode:'exclusive'});let committed=false;
 try{await writer.write(blob);if(!sameStamp(fileStamp(await handle.getFile()),expected))throw new DriveConflict();await writer.close();committed=true;const file=await handle.getFile();if(file.size!==blob.size)throw Error('保存後のサイズ確認に失敗しました');return fileStamp(file)}finally{if(!committed)try{await writer.abort()}catch{}}
}
