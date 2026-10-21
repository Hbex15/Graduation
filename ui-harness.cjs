const fs=require('fs'),vm=require('vm'),assert=require('assert');
const script={console};vm.createContext(script);vm.runInContext(fs.readFileSync(__dirname+'/../../Code.gs','utf8'),script);
const html=script.clipboardHtml_(),js=html.match(/<script>([\s\S]*?)<\/script>/)[1];
function session(existing,extra={}){
 const draws=[];
 class El{constructor(tag){this.tag=tag;this.children=[];this.handlers={};this.hidden=true;this.clientWidth=900;this.clientHeight=380;this.classList={toggle(){}};}append(...e){this.children.push(...e);}replaceChildren(){this.children=[];}addEventListener(n,f){this.handlers[n]=f;}focus(){this.handlers.focus?.();}scrollIntoView(){}querySelector(s){return this.children.find(e=>e.className===s.slice(1));}removeAttribute(n){delete this[n];}getContext(){return{drawImage:(...a)=>draws.push(a),fillRect(){},strokeRect(){}};}getBoundingClientRect(){return{left:0,top:0,width:this.width,height:this.height};}setPointerCapture(){}toDataURL(){return 'data:image/png;base64,Q1JPUA==';}}
 const els=new Map(),events={},rpc=[];const document={createElement:t=>new El(t),getElementById:id=>{if(!els.has(id))els.set(id,new El(id));return els.get(id);},addEventListener:(n,f)=>events[n]=f};
 const run={};let ok,fail;run.withSuccessHandler=f=>(ok=f,run);run.withFailureHandler=f=>(fail=f,run);
 for(const name of ['storeClipboardDraft','syncClipboardRow','getClipboardThumbnail','getClipboardFullImage','getClipboardOriginalImage','removeClipboardImage','saveColumnCaptions','getClipboardContext','getSampleList','addRerun','saveRunMetadata','saveSampleDetails','createSample','checkSample','getWorkspaceStatus','requestRestore','applyNewFormat','getFormatStatus'])run[name]=(...args)=>rpc.push({name,args,ok,fail});
 class FileReader{readAsDataURL(f){this.result=f.data;this.onload();}}
 class Image{constructor(){this.naturalWidth=2000;this.naturalHeight=200;}set src(v){this.data=v;this.onload?.();}}
 const c={console,document,FileReader,Image,setTimeout:()=>1,clearTimeout(){},window:{innerWidth:1280,innerHeight:760,addEventListener(){}},google:{script:{run}}};vm.createContext(c);
 const create=document.createElement;document.createElement=t=>{const e=create(t);e.style={};e.setAttribute=(n,v)=>e[n]=v;e.classList.add=()=>{};e.classList.remove=()=>{};return e;};
 const lookup=document.getElementById;document.getElementById=id=>{const e=lookup(id);e.style=e.style||{};e.setAttribute=(n,v)=>e[n]=v;e.classList.add=()=>{};e.classList.remove=()=>{};e.showModal=()=>e.open=true;e.close=()=>e.open=false;e.reset=()=>{};return e;};
 const query=El.prototype.querySelector;El.prototype.querySelector=function(s){return s[0]==='.'?query.call(this,s):this.children.find(e=>e.tag===s);};
 vm.runInContext(js.replace('__CLIPBOARD_CONTEXT__',JSON.stringify({row:2,lid:'LID01',order:1,days:[],existing,...extra})),c);
 return{c,els,rpc,events,draws,eval:s=>vm.runInContext(s,c)};
}

module.exports={session};
