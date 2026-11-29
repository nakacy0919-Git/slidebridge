// Optional opt-in for an owned Web app embedded in SlideBridge.
(()=>{'use strict';
const parentOrigin='https://nakacy0919-git.github.io';
if(window.parent===window)return;
let trusted=false;try{trusted=new URL(document.referrer).origin===parentOrigin}catch{}if(!trusted)return;
let assigned={},visible=true;
const send=(action)=>window.parent.postMessage({type:'slidebridge:remote',action},parentOrigin);
const ready=()=>window.parent.postMessage({type:'slidebridge:ready'},parentOrigin);
function visibility(value){visible=value;window.dispatchEvent(new CustomEvent('slidebridge-visibility',{detail:{visible}}));if(!visible){document.querySelectorAll('audio,video').forEach(el=>el.pause());if('speechSynthesis'in window)window.speechSynthesis.cancel()}}
window.addEventListener('message',e=>{if(e.source!==window.parent||e.origin!==parentOrigin)return;const data=e.data;if(data?.type==='slidebridge:hello'){assigned={};for(const k of ['next','prev','black'])if(typeof data.keys?.[k]==='string')assigned[k]=data.keys[k];visibility(data.visible!==false);ready()}else if(data?.type==='slidebridge:visibility')visibility(!!data.visible)});
window.addEventListener('keydown',e=>{if(!visible||e.defaultPrevented||e.repeat||e.isComposing||e.target?.closest?.('input,textarea,select,[contenteditable],[role="textbox"]'))return;let a=Object.keys(assigned).find(k=>assigned[k]===e.key);if(!a){if(e.key==='PageDown')a='next';if(e.key==='PageUp')a='prev';if(e.altKey&&e.key==='ArrowRight')a='next';if(e.altKey&&e.key==='ArrowLeft')a='prev';if(e.altKey&&e.key.toLowerCase()==='b')a='black';if(e.altKey&&e.key==='Escape')a='return'}if(a){e.preventDefault();send(a)}});
ready();
})();
