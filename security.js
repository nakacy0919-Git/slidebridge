export const LIMITS=Object.freeze({pptxSlides:1000,remoteSlides:50000,bytes:300*1024*1024,source:750*1024*1024,pdfSource:300*1024*1024,archiveBytes:2*1024*1024*1024,archiveEntries:24000,backup:1200*1024*1024,legacyBackup:450*1024*1024,mediaBytes:750*1024*1024,mediaCount:16,notes:12000,links:100,linkLength:4096,imageBytes:20*1024*1024,animationSteps:64});
export function slideImageBytes(s){return (s.src?.length||0)+(Array.isArray(s.animationFrames)?s.animationFrames.reduce((n,f)=>n+(typeof f==='string'?f.length:0),0):0)}
export function validAnimationFrames(s){const frames=s.animationFrames;if(frames==null)return [];if(!Array.isArray(frames)||frames.length>LIMITS.animationSteps||frames.some(f=>typeof f!=='string'||f.length>LIMITS.imageBytes||!/^data:image\/(jpeg|png|webp);base64,[A-Za-z0-9+/]+={0,2}$/i.test(f))||frames.length&&slideImageBytes(s)>LIMITS.imageBytes)throw Error('アニメーション画像が不正または容量超過です');return frames.slice()}
export function safeURL(value){if(typeof value!=='string'||value.length>LIMITS.linkLength)throw Error('URLの長さが上限を超えています');const u=new URL(value);if(u.protocol!=='https:'||u.username||u.password)throw Error('HTTPS URLを指定してください');return u.href}
export function validateProject(p,{preserve=false,makeId=()=>crypto.randomUUID()}={}){
 if(!p||typeof p!=='object'||p.format!=='slidebridge-v1'||!Array.isArray(p.slides))throw Error('SlideBridge形式が不正です');
 let total=0,mediaTotal=0;const ids=new Map(),used=new Set(),items=[];
 const str=(v,n,d='')=>typeof v==='string'?v.slice(0,n):d;
 const link=l=>{try{return {url:safeURL(l?.url),title:str(l?.title,120,l.url.slice(0,120))}}catch{return null}};
 for(const s of p.slides){
  if(!s||typeof s!=='object')throw Error('スライドデータが不正です');
  const old=str(s.id,200),id=preserve&&/^[a-zA-Z0-9_-]{1,200}$/.test(old)&&!used.has(old)?old:makeId();used.add(id);if(old&&!ids.has(old))ids.set(old,id);
  const a={id,title:str(s.title,200,'Slide')||'Slide',notes:str(s.notes,LIMITS.notes),type:s.type};
  if(s.type==='web')a.url=safeURL(s.url);else if(['pdf','image','pptx'].includes(s.type)&&typeof s.src==='string'&&s.src.length<=LIMITS.imageBytes&&/^data:image\/(jpeg|png|webp|gif|avif|bmp);base64,[A-Za-z0-9+/]+={0,2}$/i.test(s.src)){a.src=s.src;total+=a.src.length;if(total>LIMITS.bytes)throw Error('画像の合計サイズが上限を超えました')}else throw Error('非対応のスライドまたは画像データがあります');
  if(s.type==='pptx'){
   a.sourceGroup=str(s.sourceGroup,200);a.sourceName=str(s.sourceName,200);
   const index=Number(s.sourceIndex),count=Number(s.sourceCount||index);
   if(!Number.isInteger(index)||!Number.isInteger(count)||index<1||count<index||count>LIMITS.pptxSlides)throw Error('PowerPointページ情報が不正です');
   a.sourceIndex=index;a.sourceCount=count;const aspect=Number(s.aspect);a.aspect=Number.isFinite(aspect)&&aspect>=.1&&aspect<=10?aspect:16/9;a.approximate=!!s.approximate;a.complex=!!s.complex;
   a.transition=validateTransition(s.transition);a.animationFrames=validAnimationFrames(s);a.animationWarning=str(s.animationWarning,220);a.animationDetected=Number.isSafeInteger(s.animationDetected)&&s.animationDetected>=0?Math.min(s.animationDetected,100000):0;a.animationEffects=a.animationFrames.map((_,i)=>{const e=s.animationEffects?.[i];return {kind:['appear','fade','wipe'].includes(e?.kind)?e.kind:'appear',duration:Number.isFinite(e?.duration)?Math.max(0,Math.min(1800,e.duration)):0}});total+=a.animationFrames.reduce((n,f)=>n+f.length,0);if(total>LIMITS.bytes)throw Error('アニメーション画像の合計サイズが上限を超えました');a.videos=validateVideos(s.videos);mediaTotal+=a.videos.reduce((n,v)=>n+v.blob.size,0);if(mediaTotal>LIMITS.mediaBytes)throw Error('動画の合計が750MiBを超えています');a.videoWarnings=Array.isArray(s.videoWarnings)?s.videoWarnings.slice(0,LIMITS.mediaCount).map(v=>str(v,160)).filter(Boolean):[];
   a.links=(Array.isArray(s.links)?s.links:[]).slice(0,LIMITS.links).map(link).filter(Boolean);
   a.hotspots=(Array.isArray(s.hotspots)?s.hotspots:[]).slice(0,LIMITS.links).flatMap(h=>{const l=link(h);if(!l)return [];const [x,y,w,hh]=[h.x,h.y,h.w,h.h].map(Number);if(![x,y,w,hh].every(Number.isFinite)||x<0||y<0||w<=0||hh<=0||x+w>1.00001||y+hh>1.00001)return [];const v=h.visibleSteps;if(a.animationFrames.length&&v!==undefined&&(!Array.isArray(v)||v.length>LIMITS.animationSteps+1||v.some(k=>!Number.isInteger(k)||k<0||k>a.animationFrames.length)))return [];return [{...l,x,y,w,h:hh,...(a.animationFrames.length&&v!==undefined?{visibleSteps:[...new Set(v)]}:{})}]});
  }
  items.push({a,from:s.type==='web'?str(s.fromSlide,200):''});
 }
 for(const {a,from} of items)if(ids.has(from))a.fromSlide=ids.get(from);
 return {name:str(p.name,200,'講演')||'講演',keep:preserve&&p.keep===true,slides:items.map(o=>o.a)};
}
export function assertProjectSize(slides){if(slides.reduce((n,s)=>n+(s.videos||[]).reduce((z,v)=>z+v.blob.size,0),0)>LIMITS.mediaBytes)throw Error('動画の合計が750MiBを超えています');if(slides.reduce((n,s)=>n+slideImageBytes(s),0)>LIMITS.bytes||slides.some(s=>slideImageBytes(s)>LIMITS.imageBytes))throw Error('画像の保存容量（合計300MiBまたは1枚20MiB）を超えました。不要な資料を削除するか分割してください');}

// Fit rendered slide to the remaining per-page budget; preserve resolution first.
export function encodeSlide(canvas,budget){
 const limit=Math.min(LIMITS.imageBytes,Math.floor(budget));if(!Number.isFinite(limit)||limit<128)throw Error('画像の保存容量が不足しています');
 let work=canvas;try{for(let step=0;step<12;step++){
  for(const quality of [.94,.84,.72,.58,.42]){const src=work.toDataURL('image/jpeg',quality);if(src.startsWith('data:image/jpeg;base64,')&&src.length<=limit)return src;}
  const w=Math.max(1,Math.floor(work.width*.72)),h=Math.max(1,Math.floor(work.height*.72));if(w===work.width&&h===work.height)break;
  const next=document.createElement('canvas');next.width=w;next.height=h;try{const ctx=next.getContext('2d',{alpha:false});ctx.fillStyle='#fff';ctx.fillRect(0,0,w,h);ctx.drawImage(canvas,0,0,w,h)}catch(e){next.width=next.height=0;throw e}if(work!==canvas)work.width=work.height=0;work=next;
 }throw Error('画像の保存容量が不足しています。不要な資料を削除するか分割してください');}finally{if(work!==canvas)work.width=work.height=0;}
}

export const VIDEO_MIMES=Object.freeze({mp4:'video/mp4',m4v:'video/mp4',webm:'video/webm',mov:'video/quicktime',ogv:'video/ogg'});
const videoTypes=new Set(Object.values(VIDEO_MIMES));
export function mediaBox(x,y,w,h){const a=[x,y,w,h].map(Number);return a.every(Number.isFinite)&&a[0]>=0&&a[1]>=0&&a[2]>0&&a[3]>0&&a[0]+a[2]<=1.00001&&a[1]+a[3]<=1.00001?{x:a[0],y:a[1],w:a[2],h:a[3]}:null}
function decodeVideo(src){if(typeof src!=='string'||src.length>Math.ceil(LIMITS.mediaBytes/3)*4+64)throw Error('動画データが大きすぎます');const comma=src.indexOf(','),header=src.slice(0,comma),mime=header.slice(5,-7);if(comma<0||header!=='data:'+mime+';base64'||!videoTypes.has(mime))throw Error('動画形式が不正です');const chunks=[];let size=0;for(let p=comma+1;p<src.length;p+=65536){const a=atob(src.slice(p,p+65536)),b=new Uint8Array(a.length);for(let i=0;i<a.length;i++)b[i]=a.charCodeAt(i);size+=b.length;if(size>LIMITS.mediaBytes)throw Error('動画データが大きすぎます');chunks.push(b)}return new Blob(chunks,{type:mime})}
export function validateVideos(list){if(list==null)return [];if(!Array.isArray(list)||list.length>LIMITS.mediaCount)throw Error('動画データの件数が不正です');let sum=0;return list.map(v=>{const r=mediaBox(v?.x,v?.y,v?.w,v?.h);if(!r)throw Error('動画位置が不正です');const blob=v.blob instanceof Blob?v.blob:decodeVideo(v.data);if(!videoTypes.has(blob.type)||blob.size<1||blob.size>LIMITS.mediaBytes||(sum+=blob.size)>LIMITS.mediaBytes)throw Error('動画形式または容量が不正です');return {...r,blob,title:typeof v.title==='string'?v.title.slice(0,120):'動画'}})}

function validateTransition(t){if(!t||typeof t!=='object')return null;const kinds=['none','cut','fade','push','wipe','cover','pull','split','zoom','circle','diamond','flip','cube','gallery','morph','dissolve'];const kind=kinds.includes(t.kind)?t.kind:'fade';return {kind,original:typeof t.original==='string'&&/^[A-Za-z0-9]{1,40}$/.test(t.original)?t.original:kind,direction:['l','r','u','d','lu','ld','ru','rd','in','out'].includes(t.direction)?t.direction:'l',orient:t.orient==='vert'?'vert':'horz',duration:Number.isFinite(t.duration)?Math.max(0,Math.min(10000,t.duration)):700,throughBlack:t.throughBlack===true,approx:t.approx===true||['morph','dissolve','flip','cube','gallery','zoom','circle','diamond'].includes(kind),advanceAfter:Number.isFinite(t.advanceAfter)&&t.advanceAfter>=0?Math.min(t.advanceAfter,86400000):null,click:t.click!==false}}
