import {openBoundedZipFile} from './bounded-zip.js';
import {animationPlan,shapeId} from './animations.js';
import {transitionFromXML} from './transitions.js';
import {LIMITS,encodeSlide,VIDEO_MIMES,mediaBox} from './security.js';
// Static, local-only PowerPoint importer. Approximate preview; PDF can replace slide images.
const all=(n,k)=>Array.from(n?.getElementsByTagNameNS('*',k)||[]);
const one=(n,k)=>all(n,k)[0];
const children=(n,k)=>Array.from(n?.children||[]).filter(x=>x.localName===k);
const child=(n,k)=>children(n,k)[0];
const attr=(n,k,d='')=>n?.getAttribute(k)||d;
const relId=n=>n?.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships','id')||n?.getAttribute('r:id');
const number=(n,k,d=0)=>Number(attr(n,k,d));
const resolve=(base,target)=>{const a=target.startsWith('/')?[]:base.split('/').slice(0,-1);for(const p of target.split('/')){if(!p||p==='.')continue;if(p==='..')a.pop();else a.push(p)}return a.join('/')};
const relPath=p=>p.replace(/([^/]+)$/,'_rels/$1.rels');
const xml=s=>{if(s.length>8*1024*1024||/<!\s*(?:DOCTYPE|ENTITY)\b/i.test(s))throw Error('PPTX XMLの安全性チェックに失敗しました');const d=new DOMParser().parseFromString(s,'application/xml');if(d.querySelector('parsererror'))throw Error('PowerPoint XMLを読み取れません');return d};
const http=s=>{try{const u=new URL(s);return u.protocol==='https:'&&!u.username&&!u.password?u.href:null}catch{return null}};
async function script(url,name){if(window[name])return window[name];await new Promise((res,rej)=>{const s=document.createElement('script');s.src=url;s.onload=res;s.onerror=()=>rej(Error('ライブラリを読み込めません。通信を確認してください。'));document.head.append(s)});return window[name]}
export async function readPptx(file,progress=()=>{},budget=LIMITS.bytes){
 if(file.size>LIMITS.source)throw Error('750MiB以下のPPTXを使用してください');
 const z=await openBoundedZipFile(file);
 const get=async p=>z.file(p)?xml(await z.file(p).async('string')):null;
 const rels=async p=>new Map(all(await get(relPath(p)),'Relationship').map(r=>[attr(r,'Id'),{target:attr(r,'Target'),type:attr(r,'Type'),external:attr(r,'TargetMode')==='External'}]));
 const related=(map,p,kind)=>{const r=[...map.values()].find(x=>x.type.endsWith('/'+kind)&&!x.external);return r?resolve(p,r.target):null};
 const pp='ppt/presentation.xml',pres=await get(pp),pr=await rels(pp);
 if(!pres)throw Error('PPTXではありません');
 const sz=one(pres,'sldSz'),w=number(sz,'cx',12192000),h=number(sz,'cy',6858000);
 if(!Number.isFinite(w)||!Number.isFinite(h)||w<10000||h<10000||w>100000000||h>100000000||w/h>10||h/w>10)throw Error('スライドサイズが不正です');
 const ids=all(pres,'sldId');if(!ids.length||ids.length>LIMITS.pptxSlides)throw Error('1〜1000枚のPPTXを使用してください');
 const results=[];let renderedBytes=0,videoBytes=0;const videoCache=new Map();const group=crypto.randomUUID(),base=file.name.replace(/\.pptx$/i,'');
 const palette={dk1:'000000',lt1:'FFFFFF',dk2:'223344',lt2:'EEEEEE',accent1:'4472C4',accent2:'ED7D31',accent3:'A5A5A5',accent4:'FFC000',accent5:'5B9BD5',accent6:'70AD47',tx1:'000000',bg1:'FFFFFF',tx2:'223344',bg2:'EEEEEE'};
 const theme=await get('ppt/theme/theme1.xml');for(const t of Array.from(one(theme,'clrScheme')?.children||[])){const v=t.firstElementChild;palette[t.localName]=attr(v,'lastClr',attr(v,'val',palette[t.localName]))}palette.tx1=palette.dk1;palette.bg1=palette.lt1;palette.tx2=palette.dk2;palette.bg2=palette.lt2;
 function color(n,fallback){if(!n)return fallback;const sr=one(n,'srgbClr'),sc=one(n,'schemeClr'),sys=one(n,'sysClr');const v=sr?attr(sr,'val'):sc?palette[attr(sc,'val')]:sys?attr(sys,'lastClr'):null;return /^[0-9a-f]{6}$/i.test(v||'')?'#'+v:fallback}
 function box(n){const x=one(child(n,'spPr')||child(n,'grpSpPr')||n,'xfrm');if(!x)return null;const o=child(x,'off'),e=child(x,'ext');if(!o||!e)return null;return [number(o,'x'),number(o,'y'),number(e,'cx'),number(e,'cy'),number(x,'rot')/60000]}
 const ph=n=>one(n,'ph');
 function placeholder(n,layout,master){const p=ph(n);if(!p)return null;const idx=attr(p,'idx','0'),typ=attr(p,'type','obj');for(const doc of [layout,master]){const sp=all(doc,'sp').find(x=>{const q=ph(x);return q&&(attr(q,'idx','0')===idx||attr(q,'type','obj')===typ)&&box(x)});if(sp)return sp}return null}
 async function picData(path){const f=z.file(path);if(!f)return null;const ext=path.split('.').pop().toLowerCase(),mime={jpg:'jpeg',jpeg:'jpeg',png:'png',gif:'gif',webp:'webp',bmp:'bmp'}[ext];if(!mime)return null;const bytes=await f.async('uint8array');if(bytes.length>24*1024*1024)throw Error('PPTX内の画像が24MBを超えています');const data=URL.createObjectURL(new Blob([bytes],{type:'image/'+mime}));try{return await new Promise(res=>{const im=new Image();im.onload=()=>{if(im.naturalWidth*im.naturalHeight>40000000)res(null);else res(im)};im.onerror=()=>res(null);im.src=data})}finally{URL.revokeObjectURL(data)}}
 function lines(ctx,text,max){const out=[];for(const p of text.split('\n')){let l='';for(const token of p.match(/\S+\s*|\s+/g)||['']){if(ctx.measureText(l+token).width>max&&l){out.push(l.trimEnd());l=''}if(ctx.measureText(token).width>max){for(const c of token){if(ctx.measureText(l+c).width>max&&l){out.push(l);l=''}l+=c}}else l+=token}out.push(l.trimEnd())}return out}
 for(let i=0;i<ids.length;i++){
  const r=pr.get(relId(ids[i]));if(!r||r.external)throw Error('スライド順を取得できません');
  const path=resolve(pp,r.target),doc=await get(path),rr=await rels(path);
  if(!doc)throw Error('スライド '+(i+1)+' を取得できません');
  const lp=related(rr,path,'slideLayout'),layout=lp?await get(lp):null,lr=lp?await rels(lp):new Map(),mp=lp?related(lr,lp,'slideMaster'):null,master=mp?await get(mp):null,mr=mp?await rels(mp):new Map();
  const notePath=related(rr,path,'notesSlide'),nd=notePath?await get(notePath):null;
  const notes=all(nd,'sp').filter(s=>attr(ph(s),'type')==='body').flatMap(s=>all(s,'p').map(p=>all(p,'t').map(t=>t.textContent).join(''))).join('\n');
  const links=new Map(),hotspots=[];const add=(u,label)=>{const v=http(u);if(v&&v.length<=4096&&links.size<100&&!links.has(v))links.set(v,{url:v,title:label?.trim().slice(0,120)||new URL(v).hostname});return v&&links.has(v)?v:null};
  for(const sp of all(doc,'sp'))for(const para of all(sp,'p')){const text=all(para,'t').map(t=>t.textContent).join('');for(const a of all(para,'hlinkClick')){const l=rr.get(relId(a));if(l?.external)add(l.target,text)}for(const u of text.match(/https:\/\/[^\s<>"'、。]+/g)||[])add(u.replace(/[),.;]+$/,''),text===u?'':text)}
  for(const sp of Array.from(one(doc,'spTree')?.children||[])){if(!['sp','pic'].includes(sp.localName))continue;const b=box(sp)||box(placeholder(sp,layout,master));if(!b)continue;const label=all(sp,'t').map(t=>t.textContent).join('')||attr(one(sp,'cNvPr'),'name');const found=new Set();for(const click of all(sp,'hlinkClick')){const l=rr.get(relId(click));if(l?.external){const u=add(l.target,label);if(u)found.add(u)}}for(const raw of label.match(/https:\/\/[^\s<>"'、。]+/g)||[]){const u=add(raw.replace(/[),.;]+$/,''),label===raw?'':label);if(u)found.add(u)}if(found.size===1&&!b[4]){const x=Math.max(0,b[0]/w),y=Math.max(0,b[1]/h),right=Math.min(1,(b[0]+b[2])/w),bottom=Math.min(1,(b[1]+b[3])/h);if(right>x&&bottom>y){const url=[...found][0];hotspots.push({url,title:links.get(url).title,x,y,w:right-x,h:bottom-y,shape:shapeId(sp)})}}}
  for(const l of rr.values())if(l.external&&l.type.endsWith('/hyperlink'))add(l.target,'');
  const videos=[],videoWarnings=[];for(const sp of Array.from(one(doc,'spTree')?.children||[])){if(!['sp','pic'].includes(sp.localName))continue;const candidates=[...all(sp,'media'),...all(sp,'videoFile')];if(!candidates.length)continue;const label=attr(one(sp,'cNvPr'),'name','動画').slice(0,120);const refs=candidates.map(n=>rr.get(n.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships','embed')||n.getAttribute('r:embed')||n.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships','link')||n.getAttribute('r:link'))).filter(Boolean);const rel=refs.find(r=>!r.external&&(/\/(media|video)$/.test(r.type)));const b=box(sp)||box(placeholder(sp,layout,master));const rect=b&&!b[4]&&mediaBox(b[0]/w,b[1]/h,b[2]/w,b[3]/h);if(!rel||!rect||videos.length>=LIMITS.mediaCount){videoWarnings.push(label+'：外部リンク・回転・範囲外等の動画は非対応');continue}const mp=resolve(path,rel.target),mime=VIDEO_MIMES[mp.split('.').pop().toLowerCase()];if(!mime){videoWarnings.push(label+'：非対応動画形式');continue}try{let blob=videoCache.get(mp);if(!blob){const entry=z.file(mp);if(!entry)throw Error('動画ファイルなし');if(!entry.size||videoBytes+entry.size>LIMITS.mediaBytes)throw Error('動画合計750MiB上限');blob=(await entry.async('media')).slice(0,entry.size,mime);videoCache.set(mp,blob)}if(!blob.size||videoBytes+blob.size>LIMITS.mediaBytes)throw Error('動画合計750MiB上限');videoBytes+=blob.size;videos.push({...rect,blob,title:label})}catch(e){videoWarnings.push(label+'：'+e.message)}}if(all(doc,'videoFile').length&&!videos.length&&!videoWarnings.length)videoWarnings.push('グループ化された動画は非対応');
  const titleShape=all(doc,'sp').find(s=>['title','ctrTitle'].includes(attr(ph(s),'type')));
  const title=all(titleShape,'t').map(t=>t.textContent).join('')||all(doc,'t')[0]?.textContent||base+' · '+(i+1);
  const canvas=document.createElement('canvas'),scale=Math.min(1920/w,1200/h);canvas.width=Math.max(1,Math.round(w*scale));canvas.height=Math.max(1,Math.round(h*scale));const c=canvas.getContext('2d',{alpha:false});c.scale(scale,scale);
  const bg=one(doc,'bg')||one(layout,'bg')||one(master,'bg');c.fillStyle=color(child(one(bg,'bgPr'),'solidFill'),'#ffffff');c.fillRect(0,0,w,h);
  let complex=false,hiddenShapes=new Set();const animation=animationPlan(doc);
  async function drawTree(d,map,p,isBase=false,tree=one(d,'spTree'),depth=0){if(depth>16){complex=true;return}for(const s of Array.from(tree?.children||[])){
   if(['nvGrpSpPr','grpSpPr'].includes(s.localName))continue;
   if(isBase&&ph(s))continue;if(!isBase&&hiddenShapes.has(shapeId(s)))continue;
   if(s.localName==='grpSp'){const x=child(child(s,'grpSpPr'),'xfrm'),off=child(x,'off'),ext=child(x,'ext'),co=child(x,'chOff'),ce=child(x,'chExt');const bw=number(ext,'cx'),bh=number(ext,'cy'),cw=number(ce,'cx'),ch=number(ce,'cy');if(!x||![bw,bh,cw,ch].every(v=>Number.isFinite(v)&&v>0)){complex=true;continue}c.save();try{c.translate(number(off,'x')+bw/2,number(off,'y')+bh/2);c.rotate(number(x,'rot')/60000*Math.PI/180);c.scale(attr(x,'flipH')==='1'?-1:1,attr(x,'flipV')==='1'?-1:1);c.translate(-bw/2,-bh/2);c.scale(bw/cw,bh/ch);c.translate(-number(co,'x'),-number(co,'y'));await drawTree(d,map,p,isBase,s,depth+1)}finally{c.restore()}continue}if(!['sp','pic','cxnSp'].includes(s.localName)){complex=true;continue}
   const inherited=placeholder(s,layout,master),b=box(s)||box(inherited);if(!b){complex=true;continue}
   const [x,y,bw,bh,rot]=b;if(bw<=0||bh<=0)continue;
   c.save();c.translate(x+bw/2,y+bh/2);c.rotate(rot*Math.PI/180);c.translate(-bw/2,-bh/2);c.beginPath();c.rect(0,0,bw,bh);c.clip();
   const props=child(s,'spPr');
   if(s.localName==='pic'){
    const blip=one(s,'blip'),id=blip?.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships','embed')||blip?.getAttribute('r:embed'),rel=map.get(id),im=rel&&!rel.external?await picData(resolve(p,rel.target)):null;
    if(im){const cr=one(s,'srcRect'),l=number(cr,'l')/100000,t=number(cr,'t')/100000,ri=number(cr,'r')/100000,bo=number(cr,'b')/100000;const sw=im.width*(1-l-ri),sh=im.height*(1-t-bo);if(sw>0&&sh>0)c.drawImage(im,im.width*l,im.height*t,sw,sh,0,0,bw,bh)}else complex=true;
   }else{
    const fill=child(props,'solidFill'),ln=child(props,'ln'),stroke=color(child(ln,'solidFill'),null),geom=attr(child(props,'prstGeom'),'prst','rect');
    c.beginPath();if(geom==='ellipse')c.ellipse(bw/2,bh/2,bw/2,bh/2,0,0,2*Math.PI);else if(s.localName==='cxnSp'){c.moveTo(0,0);c.lineTo(bw,bh)}else c.rect(0,0,bw,bh);if(fill){c.fillStyle=color(fill,'#ffffff');c.fill()}if(stroke){c.strokeStyle=stroke;c.lineWidth=number(ln,'w',12700);c.stroke()}if(!['rect','ellipse','line'].includes(geom))complex=true;
    const tx=child(s,'txBody'),bp=child(tx,'bodyPr'),pad=number(bp,'lIns',91440),right=number(bp,'rIns',91440);let yy=number(bp,'tIns',45720);
    let paragraphIndex=0;for(const para of children(tx,'p')){const hideParagraph=!isBase&&hiddenShapes.has(shapeId(s)+':'+paragraphIndex++);const text=all(para,'t').map(t=>t.textContent).join('');if(!text){yy+=200000;continue}const pp=child(para,'pPr'),rp=one(para,'rPr')||child(pp,'defRPr'),ip=one(inherited,'defRPr'),isTitle=['title','ctrTitle'].includes(attr(ph(s),'type'));const pt=number(rp,'sz',number(ip,'sz',isTitle?3200:2000))/100*12700;const family=attr(one(rp,'latin'),'typeface',attr(one(ip,'latin'),'typeface','Arial')).replace(/["\\]/g,'');c.font=(attr(rp,'b')==='1'?'bold ':'')+pt+'px "'+family+'", sans-serif';c.fillStyle=color(child(rp,'solidFill')||child(ip,'solidFill'),'#172033');c.textBaseline='top';const align=attr(pp,'algn',isTitle?'l':'l');c.textAlign=align==='ctr'?'center':align==='r'?'right':'left';const xx=align==='ctr'?bw/2:align==='r'?bw-right:pad;for(const line of lines(c,text,Math.max(1,bw-pad-right))){if(!hideParagraph)c.fillText(line,xx,yy);yy+=pt*1.2}}
   }c.restore();
  }}
  if(attr(doc.documentElement,'showMasterSp')!=='0'){if(master)await drawTree(master,mr,mp,true);if(layout)await drawTree(layout,lr,lp,true)}
  const slideBudget=Math.floor((budget-renderedBytes)/(ids.length-i));let animationFrames=[],animationWarning=animation.warning,src;const states=animation.states;let baseCanvas=null;if(states.length){try{const frameBudget=Math.floor(Math.min(slideBudget,LIMITS.imageBytes)/states.length);if(frameBudget<512)throw Error('保存容量不足');baseCanvas=document.createElement('canvas');baseCanvas.width=canvas.width;baseCanvas.height=canvas.height;baseCanvas.getContext('2d').drawImage(canvas,0,0);const frames=[];for(const state of states){hiddenShapes=state;c.save();c.setTransform(1,0,0,1,0,0);c.drawImage(baseCanvas,0,0);c.restore();await drawTree(doc,rr,path);frames.push(encodeSlide(canvas,frameBudget))}src=frames.pop();animationFrames=frames}catch(e){animationWarning='アニメーションの展開ができないため静止画で表示：'+String(e.message).slice(0,100);hiddenShapes=new Set();if(baseCanvas){c.save();c.setTransform(1,0,0,1,0,0);c.drawImage(baseCanvas,0,0);c.restore()}await drawTree(doc,rr,path);src=encodeSlide(canvas,slideBudget)}finally{if(baseCanvas)baseCanvas.width=baseCanvas.height=0}}else{await drawTree(doc,rr,path);src=encodeSlide(canvas,slideBudget)}if(one(doc,'timing')||one(doc,'transition'))complex=true;renderedBytes+=src.length+animationFrames.reduce((n,f)=>n+f.length,0);results.push({id:crypto.randomUUID(),type:'pptx',title:title.slice(0,200),notes:notes.slice(0,12000),src,transition:transitionFromXML(doc),animationFrames,animationEffects:animationFrames.length?animation.effects:[],animationDetected:animation.detected,animationWarning,sourceGroup:group,sourceName:file.name,sourceIndex:i+1,links:[...links.values()],hotspots:hotspots.map(({shape,...h})=>({...h,...(animationFrames.length?{visibleSteps:states.flatMap((hidden,k)=>hidden.has(shape)||[...hidden].some(id=>id.startsWith(shape+':'))?[]:[k])}:{})})),videos,videoWarnings:videoWarnings.slice(0,LIMITS.mediaCount),aspect:w/h,approximate:true,complex});
  canvas.width=canvas.height=0;progress(i+1,ids.length);
 }
 return results;
}
export async function drawQR(el,url){await script('https://cdn.jsdelivr.net/npm/qrcodejs@1.0.0/qrcode.min.js','QRCode');el.replaceChildren();new window.QRCode(el,{text:url,width:256,height:256,correctLevel:window.QRCode.CorrectLevel.M});}
