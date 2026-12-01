export const LIMITS=Object.freeze({pptxSlides:500,remoteSlides:50000,bytes:300*1024*1024,source:300*1024*1024,backup:384*1024*1024,notes:12000,links:100,linkLength:4096,imageBytes:20*1024*1024});
export function safeURL(value){if(typeof value!=='string'||value.length>LIMITS.linkLength)throw Error('URLの長さが上限を超えています');const u=new URL(value);if(u.protocol!=='https:'||u.username||u.password)throw Error('HTTPS URLを指定してください');return u.href}
export function validateProject(p,{preserve=false,makeId=()=>crypto.randomUUID()}={}){
 if(!p||typeof p!=='object'||p.format!=='slidebridge-v1'||!Array.isArray(p.slides))throw Error('SlideBridge形式が不正です');
 let total=0;const ids=new Map(),used=new Set(),items=[];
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
   a.links=(Array.isArray(s.links)?s.links:[]).slice(0,LIMITS.links).map(link).filter(Boolean);
   a.hotspots=(Array.isArray(s.hotspots)?s.hotspots:[]).slice(0,LIMITS.links).flatMap(h=>{const l=link(h);if(!l)return [];const [x,y,w,hh]=[h.x,h.y,h.w,h.h].map(Number);if(![x,y,w,hh].every(Number.isFinite)||x<0||y<0||w<=0||hh<=0||x+w>1.00001||y+hh>1.00001)return [];return [{...l,x,y,w,h:hh}]});
  }
  items.push({a,from:s.type==='web'?str(s.fromSlide,200):''});
 }
 for(const {a,from} of items)if(ids.has(from))a.fromSlide=ids.get(from);
 return {name:str(p.name,200,'講演')||'講演',keep:preserve&&p.keep===true,slides:items.map(o=>o.a)};
}
export function assertProjectSize(slides){if(slides.reduce((n,s)=>n+(s.src?.length||0),0)>LIMITS.bytes||slides.some(s=>s.src?.length>LIMITS.imageBytes))throw Error('画像の保存容量（合計300MiBまたは1枚20MiB）を超えました。不要な資料を削除するか分割してください');}

// Fit rendered slide to the remaining per-page budget; preserve resolution first.
export function encodeSlide(canvas,budget){
 const limit=Math.min(LIMITS.imageBytes,Math.floor(budget));if(!Number.isFinite(limit)||limit<128)throw Error('画像の保存容量が不足しています');
 let work=canvas;try{for(let step=0;step<12;step++){
  for(const quality of [.94,.84,.72,.58,.42]){const src=work.toDataURL('image/jpeg',quality);if(src.startsWith('data:image/jpeg;base64,')&&src.length<=limit)return src;}
  const w=Math.max(1,Math.floor(work.width*.72)),h=Math.max(1,Math.floor(work.height*.72));if(w===work.width&&h===work.height)break;
  const next=document.createElement('canvas');next.width=w;next.height=h;try{const ctx=next.getContext('2d',{alpha:false});ctx.fillStyle='#fff';ctx.fillRect(0,0,w,h);ctx.drawImage(canvas,0,0,w,h)}catch(e){next.width=next.height=0;throw e}if(work!==canvas)work.width=work.height=0;work=next;
 }throw Error('画像の保存容量が不足しています。不要な資料を削除するか分割してください');}finally{if(work!==canvas)work.width=work.height=0;}
}
