// Read PowerPoint's main timing sequence; retain supported effects even on mixed slides.
const all=(n,k)=>Array.from(n?.getElementsByTagNameNS('*',k)||[]);
const kids=(n,k)=>Array.from(n?.children||[]).filter(x=>x.localName===k);
const child=(n,k)=>kids(n,k)[0];
const attr=(n,k)=>n?.getAttribute(k)||'';
export const MAX_BUILDS=64;
export function shapeId(s){return attr(child(Array.from(s?.children||[]).find(x=>x.localName.startsWith('nv')),'cNvPr'),'id')}
const SHAPES=new Set(['sp','pic','cxnSp','grpSp']);
export function animationPlan(doc){
 const timing=all(doc,'timing')[0];if(!timing)return {states:[],effects:[],warning:'',detected:0};
 const tree=all(doc,'spTree')[0],shapes=new Map(),warnings=new Set(),operations=[],effectsByStep=new Map();let step=0,detected=0;
 function collect(n,depth=0){if(depth>16)return;for(const s of Array.from(n?.children||[])){if(!SHAPES.has(s.localName))continue;const id=shapeId(s);if(id)shapes.set(id,s);if(s.localName==='grpSp')collect(s,depth+1)}}collect(tree);
 function timingChildren(n){return Array.from(child(n,'childTnLst')?.children||[])}
 const main=all(timing,'cTn').find(n=>attr(n,'nodeType')==='mainSeq');
 const interactive=all(timing,'cTn').filter(n=>attr(n,'nodeType')==='interactiveSeq');if(interactive.length)warnings.add('個別トリガーは未対応');
 const isEffect=n=>['clickEffect','withEffect','afterEffect'].includes(attr(n,'nodeType'))||!!attr(n,'presetClass');
 function collectEffects(n,out){if(!n||attr(n,'nodeType')==='interactiveSeq')return;if(n.localName==='cTn'&&(isEffect(n)||timingChildren(n).some(c=>['set','animEffect'].includes(c.localName)))){out.push(n);return}for(const c of Array.from(n.children||[]))collectEffects(c,out)}
 function condition(n){return kids(child(n,'stCondLst'),'cond').some(c=>attr(c,'delay')==='indefinite'||['onNext','onClick'].includes(attr(c,'evt')))}
 function duration(n){const vals=[n,...all(n,'cTn')].map(t=>Number(attr(t,'dur'))).filter(v=>Number.isFinite(v)&&v>=20&&v<=10000);return vals.length?Math.max(...vals):300}
 function keysFor(t){const id=attr(t,'spid'),s=shapes.get(id);if(!s||!id||all(s,'media').length||all(s,'videoFile').length||all(t,'graphicEl').length||all(t,'subSp').length){warnings.add('一部の図表・動画・対象図形は未対応');return []}
 const pr=all(t,'pRg')[0],cr=all(t,'charRg')[0];if(cr){warnings.add('文字単位の効果は図形単位に簡略化');return [id]}
 if(!pr)return [id];const count=kids(child(s,'txBody'),'p').length,a=Number(attr(pr,'st')),b=Number(attr(pr,'end'));if(!attr(pr,'st')||!attr(pr,'end')||!Number.isInteger(a)||!Number.isInteger(b)||a<0||b<a||b>=count||b-a>1000){warnings.add('一部の段落範囲は図形単位に簡略化');return [id]}return Array.from({length:b-a+1},(_,i)=>id+':'+(a+i))}
 function append(n,k){detected++;const cls=attr(n,'presetClass'),preset=attr(n,'presetID');let targets=[],show=cls==='entr'?true:cls==='exit'?false:null;
 if(show!==null){targets=all(n,'spTgt');}else if(!cls){for(const s of all(n,'set')){const names=all(s,'attrName').map(a=>a.textContent?.trim());const val=attr(all(child(s,'to'),'strVal')[0],'val');if(names.includes('style.visibility')&&['visible','hidden'].includes(val)){for(const t of all(s,'spTgt'))for(const key of keysFor(t))operations.push({step:k,key,show:val==='visible'});targets.push(...all(s,'spTgt'))}}if(targets.length){effectsByStep.set(k,{kind:'appear',duration:0});return}
 const a=all(n,'animEffect').find(e=>['in','out'].includes(attr(e,'transition')));if(a){show=attr(a,'transition')==='in';targets=all(a,'spTgt')}}
 if(show===null){warnings.add('強調・移動・メディア効果の一部は未対応');return}if(!targets.length){warnings.add('対象が特定できない効果あり');return}
 const keys=new Set(targets.flatMap(keysFor));if(!keys.size)return;for(const key of keys)operations.push({step:k,key,show});const filter=attr(all(n,'animEffect')[0],'filter').toLowerCase();const kind=preset==='1'&&!filter?'appear':filter.startsWith('wipe')||preset==='22'?'wipe':'fade';const existing=effectsByStep.get(k);if(!existing||existing.kind==='appear')effectsByStep.set(k,{kind,duration:kind==='appear'?0:Math.min(1800,duration(n))});if(preset&& !['1','10','22'].includes(preset))warnings.add('移動などの軌道は表示効果に簡略化');
 }
 if(main&&timingChildren(main).length){for(const wrapper of timingChildren(main)){const list=[];collectEffects(wrapper,list);if(!list.length)continue;const root=child(wrapper,'cTn')||wrapper;const gated=condition(root)||list.some(n=>attr(n,'nodeType')==='clickEffect');if(gated)step++;for(const n of list)append(n,step)}}
 else{const list=[];collectEffects(timing,list);for(const n of list){if(attr(n,'nodeType')==='clickEffect'||condition(n))step++;append(n,step)}}
 // When a slide has unsupported click-only steps, omit empty clicks rather than disabling the slide.
 const used=[...new Set(operations.map(o=>o.step).filter(k=>k>0))].sort((a,b)=>a-b);
 if(used.length>MAX_BUILDS)warnings.add('65段階目以降は最終状態へまとめます');
 const visible=new Map();for(const o of operations)if(!visible.has(o.key))visible.set(o.key,!o.show);
 const apply=k=>{for(const o of operations)if(o.step===k)visible.set(o.key,o.show)};
 const snapshot=()=>new Set([...visible].filter(([,v])=>!v).map(([k])=>k));
 apply(0);const states=[snapshot()],effects=[];for(const [i,k] of used.entries()){apply(k);if(i<MAX_BUILDS){states.push(snapshot());effects.push(effectsByStep.get(k)||{kind:'appear',duration:0})}else states[states.length-1]=snapshot()}
 if(!used.length){if(operations.length)warnings.add('自動開始のみ：静止状態で表示');else warnings.add('対応可能なクリック効果なし');return {states:[],effects:[],detected,warning:[...warnings].join('／')}}
 return {states,effects,detected,warning:[...warnings].join('／')};
}
export function frameCount(slide){return Array.isArray(slide?.animationFrames)?slide.animationFrames.length:0}
export function frameSource(slide,index){return slide?.animationFrames?.[index]||slide?.src||''}
export function animationNavigation(slides,index,build,direction){const count=frameCount(slides[index]);if(direction>0&&build<count)return {index,build:build+1};if(direction<0&&build>0)return {index,build:build-1};const next=index+direction;if(next<0||next>=slides.length)return {index,build};return {index:next,build:direction<0?frameCount(slides[next]):0}}
