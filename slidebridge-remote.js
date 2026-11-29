// Optional integration for your own web apps. Use a pinned copy hosted by the app.
// Load with <script src="./slidebridge-remote.js" defer></script>.
(()=>{'use strict';
const parentOrigin='https://nakacy0919-git.github.io';
if(window.parent===window)return;
let trusted=false;try{trusted=new URL(document.referrer).origin===parentOrigin}catch{}if(!trusted)return;
function send(action){window.parent.postMessage({type:'slidebridge:remote',action},parentOrigin)}
window.addEventListener('keydown',e=>{if(e.defaultPrevented||e.repeat||e.isComposing||e.target?.closest?.('input,textarea,select,[contenteditable], [role="textbox"]'))return;let a=null;if(e.key==='PageDown')a='next';if(e.key==='PageUp')a='prev';if(e.altKey&&e.key==='ArrowRight')a='next';if(e.altKey&&e.key==='ArrowLeft')a='prev';if(e.altKey&&e.key.toLowerCase()==='b')a='black';if(a){e.preventDefault();send(a)}});
window.addEventListener('message',e=>{if(e.source!==window.parent||e.origin!==parentOrigin||e.data?.type!=='slidebridge:visibility')return;window.dispatchEvent(new CustomEvent('slidebridge-visibility',{detail:{visible:!!e.data.visible}}));if(!e.data.visible){document.querySelectorAll('audio,video').forEach(el=>el.pause());if('speechSynthesis'in window)window.speechSynthesis.cancel()}});
})();
