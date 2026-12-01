// AES-GCM encrypted Realtime Broadcast transport, independent of WebRTC.
const hex=/^[a-f0-9]{48}$/;
const rnd=()=>Array.from(crypto.getRandomValues(new Uint8Array(24)),v=>v.toString(16).padStart(2,'0')).join('');
const enc=new TextEncoder(),dec=new TextDecoder();
const b64=a=>{let s='';for(let i=0;i<a.length;i+=8192)s+=String.fromCharCode(...a.subarray(i,i+8192));return btoa(s)};
const unb64=s=>Uint8Array.from(atob(s),v=>v.charCodeAt(0));
export function validRelayConfig(c){return !!c&&/^https:\/\/[a-z0-9]{20}\.supabase\.co$/.test(c.url||'')&&/^sb_publishable_[a-zA-Z0-9_-]+$/.test(c.key||'')}
export async function relayCodec(secret,room){
 if(!hex.test(secret)||!/^sb-[a-f0-9]{48}$/.test(room))throw Error('Invalid room');
 const key=await crypto.subtle.importKey('raw',await crypto.subtle.digest('SHA-256',enc.encode('slidebridge-cloud-v1:'+room+':'+secret)),{name:'AES-GCM'},false,['encrypt','decrypt']);
 const aad=(from,to,n)=>enc.encode(JSON.stringify([room,from,to,n]));
 return {async seal(from,to,n,m){const iv=crypto.getRandomValues(new Uint8Array(12)),data=enc.encode(JSON.stringify(m));if(data.length>100000)throw Error('Message too large');const body=await crypto.subtle.encrypt({name:'AES-GCM',iv,additionalData:aad(from,to,n)},key,data);return {from,to,n,iv:b64(iv),body:b64(new Uint8Array(body))}},
 async open(p){if(!p||!hex.test(p.from||'')||!(p.to==='host'||hex.test(p.to||''))||!Number.isSafeInteger(p.n)||p.n<1||typeof p.iv!=='string'||p.iv.length!==16||typeof p.body!=='string'||p.body.length>140000)throw Error('Invalid frame');return JSON.parse(dec.decode(await crypto.subtle.decrypt({name:'AES-GCM',iv:unb64(p.iv),additionalData:aad(p.from,p.to,p.n)},key,unb64(p.body))))}}
}
class Events{constructor(){this.handlers=new Map()}on(n,f){const a=this.handlers.get(n)||[];a.push(f);this.handlers.set(n,a);return this}emit(n,...args){for(const f of this.handlers.get(n)||[])try{f(...args)}catch(e){console.warn('SlideBridge relay',e)}}}
let sdk;
function loadSDK(){if(window.supabase?.createClient)return Promise.resolve(window.supabase);if(!sdk)sdk=new Promise((res,rej)=>{const s=document.createElement('script');s.src='https://cdn.jsdelivr.net/npm/@supabase/supabase-js@2.119.2';s.crossOrigin='anonymous';const t=setTimeout(()=>{s.remove();rej(Error('クラウド接続ライブラリの読み込みがタイムアウトしました'))},15000);s.onload=()=>{clearTimeout(t);window.supabase?.createClient?res(window.supabase):rej(Error('クラウド接続ライブラリを利用できません'))};s.onerror=()=>{clearTimeout(t);s.remove();rej(Error('クラウド接続ライブラリの読み込みに失敗しました'))};document.head.append(s)}).catch(e=>{sdk=null;throw e});return sdk}
class RelayConnection extends Events{
 constructor(owner,remote){super();this.owner=owner;this.remote=remote;this.open=false;this.closed=false;this.dataChannel={bufferedAmount:0}}
 ready(){if(this.closed||this.open)return;this.open=true;clearInterval(this.offerTimer);this.emit('open')}
 send(data){if(!this.open||this.closed)throw Error('Relay not open');const size=JSON.stringify(data).length;if(this.dataChannel.bufferedAmount+size>1024*1024)throw Error('Relay buffer full');this.dataChannel.bufferedAmount+=size;this.owner.post(this.remote,{type:'data',data}).catch(e=>{if(!this.closed){this.emit('error',e);this.close(false)}}).finally(()=>{this.dataChannel.bufferedAmount-=size})}
 close(tell=true){if(this.closed)return;this.closed=true;this.open=false;clearInterval(this.offerTimer);if(tell)this.owner.post(this.remote,{type:'close'}).catch(()=>{});this.owner.connections.delete(this.remote);this.emit('close')}
}
export class RelayPeer extends Events{
 constructor({room,secret,role,config,createClient}){super();Object.assign(this,{room,secret,role,config,createClient});this.id=rnd();this.destroyed=false;this.disconnected=false;this.ready=false;this.connections=new Map();this.seen=new Map();this.counter=0;this.out=Promise.resolve();this.incoming=Promise.resolve();this.begin()}
 async begin(){try{if(!validRelayConfig(this.config))throw Error('専用クラウド中継が未設定です');this.codec=await relayCodec(this.secret,this.room);const create=this.createClient||(await loadSDK()).createClient;if(this.destroyed)return;this.client=create(this.config.url,this.config.key,{auth:{persistSession:false,autoRefreshToken:false,detectSessionInUrl:false},realtime:{params:{eventsPerSecond:40}}});this.channel=this.client.channel('slidebridge-'+this.room,{config:{broadcast:{self:false,ack:true}}});this.channel.on('broadcast',{event:'packet'},({payload})=>{this.incoming=this.incoming.then(()=>this.receive(payload)).catch(()=>{})});this.channel.subscribe(s=>{if(this.destroyed)return;if(s==='SUBSCRIBED'){this.ready=true;this.disconnected=false;this.emit('open',this.id)}else if(['CHANNEL_ERROR','TIMED_OUT','CLOSED'].includes(s)){this.ready=false;this.disconnected=true;for(const c of [...this.connections.values()])c.close(false);this.emit('error',Error('クラウド接続：'+s));this.emit('disconnected')}})}catch(e){if(!this.destroyed)this.emit('error',e)}}
 post(to,message){const work=this.out.then(async()=>{if(this.destroyed||!this.ready)throw Error('Relay disconnected');const packet=await this.codec.seal(this.id,to,++this.counter,message);const r=await this.channel.send({type:'broadcast',event:'packet',payload:packet});if(r!=='ok')throw Error('Relay send '+r)});this.out=work.catch(()=>{});return work}
 async receive(p){if(this.destroyed||!this.ready||!p||p.from===this.id||!(p.to===this.id||this.role==='host'&&p.to==='host')||!hex.test(p.from||'')||p.n<=(this.seen.get(p.from)||0))return;let m;try{m=await this.codec.open(p)}catch{return}if(!m||typeof m.type!=='string'||(!this.seen.has(p.from)&&this.seen.size>=64))return;this.seen.set(p.from,p.n);
 if(this.role==='host'&&m.type==='offer'&&p.to==='host'){let c=this.connections.get(p.from);if(!c){if(this.connections.size>=3)return;c=new RelayConnection(this,p.from);this.connections.set(p.from,c);this.emit('connection',c)}if(c.closed)return;await this.post(p.from,{type:'accept'});c.ready();return}
 if(this.role==='client'&&m.type==='accept'){const c=this.connections.get('host');if(!c||c.closed)return;this.connections.delete('host');c.remote=p.from;this.connections.set(p.from,c);c.ready();return}
 const c=this.connections.get(p.from);if(!c||!c.open||c.closed)return;if(m.type==='data')c.emit('data',m.data);else if(m.type==='close')c.close(false)
 }
 connect(){if(this.role!=='client'||!this.ready)return null;const c=new RelayConnection(this,'host');this.connections.set('host',c);const offer=()=>{if(!c.closed&&!c.open)this.post('host',{type:'offer'}).catch(e=>{if(!c.closed)c.emit('error',e)})};c.offerTimer=setInterval(offer,1500);offer();return c}
 reconnect(){/* SDK handles subscription rejoin. */}
 destroy(){if(this.destroyed)return;this.destroyed=true;for(const c of [...this.connections.values()])c.close(false);this.ready=false;try{this.client?.removeChannel(this.channel)}catch{}try{this.client?.realtime.disconnect()}catch{}}
}
