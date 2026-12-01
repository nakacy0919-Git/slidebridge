// Bounded PowerPoint click builds: reconstruct visibility at the end of each click.
const all=(n,k)=>Array.from(n?.getElementsByTagNameNS('*',k)||[]);
const kids=(n,k)=>Array.from(n?.children||[]).filter(x=>x.localName===k);
const attr=(n,k)=>n?.getAttribute(k)||'';
export const MAX_BUILDS=32;
export function shapeId(s){return attr(Array.from(s?.children||[]).find(x=>x.localName.startsWith('nv'))?.children?.[0],'id')}
export function animationPlan(doc){
 const timing=all(doc,'timing')[0];if(!timing)return {states:[],warning:''};
 const shapes=new Map(Array.from(all(doc,'spTree')[0]?.children||[]).filter(s=>['sp','pic','cxnSp'].includes(s.localName)).map(s=>[shapeId(s),s]));
 const fail=reason=>({states:[],warning:reason+'：静止画で表示'});
 if(all(timing,'cTn').some(n=>attr(n,'nodeType')==='interactiveSeq'))return fail('オブジェクト固有のトリガーは非対応');
 const effects=all(timing,'cTn').filter(n=>attr(n,'presetClass'));if(!effects.length)return fail('アニメーション形式は非対応');
 const operations=[],modes=new Map();let step=0;
 for(const n of effects){const cls=attr(n,'presetClass'),trigger=attr(n,'nodeType');if(!['entr','exit'].includes(cls)||!['clickEffect','withEffect','afterEffect'].includes(trigger))return fail('強調・移動・メディア動作などの複合アニメーションは非対応');
 if(trigger==='clickEffect')step++;if(step>MAX_BUILDS)return fail('アニメーション段階数が上限を超えました');
 const targets=all(n,'spTgt');if(!targets.length)return fail('アニメーション対象を特定できません');
 const keys=new Set();for(const t of targets){const id=attr(t,'spid'),s=shapes.get(id);if(!s||!id||all(s,'media').length||all(s,'videoFile').length||all(t,'charRg').length||all(t,'graphicEl').length||all(t,'subSp').length)return fail('グループ・動画・文字単位のアニメーションは非対応');
 const pr=all(t,'pRg')[0];const mode=pr?'paragraph':'shape';if(modes.has(id)&&modes.get(id)!==mode)return fail('図形全体と段落の複合アニメーションは非対応');modes.set(id,mode);
 if(pr){const tx=kids(s,'txBody')[0],count=kids(tx,'p').length,a=Number(attr(pr,'st')),b=Number(attr(pr,'end'));if(!attr(pr,'st')||!attr(pr,'end')||!Number.isInteger(a)||!Number.isInteger(b)||a<0||b<a||b>=count||b-a>1000)return fail('段落範囲を特定できません');for(let j=a;j<=b;j++)keys.add(id+':'+j)}else keys.add(id)}
 for(const key of keys)operations.push({step,key,show:cls==='entr'});
 }
 if(!operations.length||!step)return fail('クリックで進める段階がありません');
 const visible=new Map();for(const o of operations)if(!visible.has(o.key))visible.set(o.key,!o.show);
 const states=[];for(let i=0;i<=step;i++){for(const o of operations)if(o.step===i)visible.set(o.key,o.show);states.push(new Set([...visible].filter(([,v])=>!v).map(([k])=>k)))}
 return {states,warning:'表示・消去の段階を再現（時間・移動・効果は簡略化）'};
}
export function frameCount(slide){return Array.isArray(slide?.animationFrames)?slide.animationFrames.length:0}
export function frameSource(slide,index){return slide?.animationFrames?.[index]||slide?.src||''}
export function animationNavigation(slides,index,build,direction){const count=frameCount(slides[index]);if(direction>0&&build<count)return {index,build:build+1};if(direction<0&&build>0)return {index,build:build-1};const next=index+direction;if(next<0||next>=slides.length)return {index,build};return {index:next,build:direction<0?frameCount(slides[next]):0}}
