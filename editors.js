import {ArrowLeft, Save, FileOutput, Pencil, LoaderCircle, Printer} from 'lucide'

const origin='https://homeffice-editor.invalid'
const formats={
 word:['writer','docx','文字文档'],sheet:['sheet','xlsx','电子表格'],
 slides:['slides','pptx','演示文稿'],pdf:['pdf','pdf','PDF']
}
const direct={
 word:['docx','docm','dotx','dotm'],slides:['pptx','pptm','ppsx','ppsm','potx','potm'],
 sheet:['xlsx','xls','xlsb','xlsm','xlt','xltx','xltm','ods','ots','csv','tsv'],pdf:['pdf']
}
const extOf=name=>name.split('.').pop().toLowerCase()
const base=name=>name.replace(/\.[^.]+$/,'')
const dark=()=>document.documentElement.classList.contains('dark')
const block=393216
const editable=kind=>Object.hasOwn(formats,kind)

export function createEditors({node,btn,ib,icon,dialog,docs,send,notify,attach,close,releaseMode,load,drawTabs,remember,tools,pick,activate,current,canConvert,drop}){
 let drafts=0
 const sessions=new Map()
 function newFile(kind,src={}){
  if(!editable(kind))return
  const [,ext,label]=formats[kind]
  const name=src.name?base(src.name)+'.'+ext:'未命名'+label+(++drafts)+'.'+ext
  const d={id:crypto.randomUUID().replaceAll('-',''),kind,name,ext,size:0}
  attach(d)
  start(d,src)
 }
 function start(d,src={}){
  if(d.embedded||d.saving||d.busy||d.switching||!editable(d.kind))return
  const target=direct[d.kind].includes(d.ext)?'':formats[d.kind][1]
  if(target&&!canConvert())return notify('此旧格式需要兼容引擎转换。也可以用原软件另存为 '+target.toUpperCase()+' 后再编辑。')
  if(d.path&&d.stale)return notify('文件已变化，请先刷新预览或重新打开文件。')
  const loader=node('div','editor-loading',icon(LoaderCircle,24),target?'正在转换可编辑副本…':'正在加载内置编辑器…')
  const session=d.embedded={d,src,loader,protectedSource:!!d.path&&d.intent!=='edit'&&!d.owned,printOnReady:src.printOnReady}
  sessions.set(d.id,session)
  d.el.append(loader)
  if(d.path)send('beginEdit',target,d.id)
  else mount(session)
 }
 function dispose(d){
  const s=d.embedded
  if(!s)return
  if(s.fullscreen)fullscreen(s,false)
  sessions.delete(d.id)
  clearTimeout(s.timer)
  s.port?.postMessage({action:'dispose'})
  s.port?.close()
  s.frame?.remove();s.loader.remove()
  d.el.classList.remove('office-prompt')
  d.el.classList.remove('office-active')
  delete d.embedded
 }
 function fail(s,message){
  const {d}=s
  if(d.embedded!==s)return
  dispose(d)
  d.intent=''
  if(!d.path)close(d,true)
  else if(!d.ready&&!d.error)load(d)
  else tools(d)
  notify('未能开始编辑。'+message)
 }
 async function mount(s,ext){
  const {d}=s
  try{
   if(d.path){
    const r=await fetch('https://suye-document.invalid/file/'+d.id+'-edit',{cache:'no-store',signal:d.aborter.signal})
    if(!r.ok)throw Error('读取副本失败，请重试。')
    s.file=new File([await r.blob()],base(d.name)+'.'+(ext||d.ext))
   }
   if(d.embedded!==s)return
   const frame=s.frame=node('iframe','office-frame')
   frame.title=formats[d.kind][2]+'编辑器'
   frame.setAttribute('allow',"focus-without-user-activation 'src'; clipboard-write 'src'")
   frame.setAttribute('sandbox','allow-scripts allow-same-origin allow-modals allow-forms')
   frame.src=origin+'/editor/index.html'
   s.timer=setTimeout(()=>fail(s,'编辑组件加载超时。'),15000)
   d.el.insertBefore(frame,d.footer)
  }catch(e){fail(s,e.message)}
 }
 window.addEventListener('message',event=>{
  if(event.origin!==origin||event.data!=='homeffice:editor-loaded')return
  const s=[...sessions.values()].find(item=>item.frame?.contentWindow===event.source)
  if(!s||s.port||!event.source)return
  clearTimeout(s.timer)
  const ch=new MessageChannel(),d=s.d
  s.port=ch.port1
  s.port.onmessage=({data})=>receive(s,data)
  event.source.postMessage({action:'init',type:formats[d.kind][0],name:d.name,src:s.src,file:s.file,
   protectedSource:s.protectedSource,dark:dark(),visible:current()===d},origin,[ch.port2])
  delete s.src;delete s.file
 })
 function post(d,action,extra={}){
  d?.embedded?.port?.postMessage({action,...extra})
 }
 function fullscreen(s,on){
  if(on&&current()!==s.d)return
  s.fullscreen=on
  document.body.classList.toggle('office-fullscreen',on)
  send('fullscreen',on?'on':'off')
 }
 function visible(d,value){
  if(!value&&d?.embedded?.fullscreen)fullscreen(d.embedded,false)
  post(d,'visible',{value})
 }
 function refresh(d){
  const s=d.embedded
  if(!s?.ready)return
  const message=d.saving?'正在保存…':d.dirty?'更改未保存':!d.path?'新文档':s.protectedSource?'首次保存将创建副本':'已保存'
  const mode=node('span','status-mode',node('span','dot'),message)
  if(d.dirty)mode.classList.add('warning')
  const name=node('span','ellipsis',d.path||d.name)
  name.title=d.path||d.name
  const save=btn(Save,s.protectedSource?'保存副本':'保存',()=>saveDoc(d),'primary','保存  Ctrl+S',15)
  const saveAs=btn(FileOutput,'另存为',()=>saveDoc(d,true),'smallbtn','另存为  Ctrl+Shift+S',15)
  save.disabled=saveAs.disabled=!!d.saving
  d.footer.replaceChildren(node('span','status-mode',icon(Pencil,14),'内置编辑'),mode,name)
  if(d.path)d.footer.append(btn(ArrowLeft,'返回阅读',()=>leave(d),'smallbtn','结束编辑并返回阅读',15))
  d.footer.append(ib(Printer,'打印  Ctrl+P',()=>post(d,'print')),saveAs,save)
 }
 function saveDoc(d,as=false,after=null){
  const s=d.embedded
  if(!s?.ready||d.saving||s.requested)return
  s.requested=true;s.after=after
  post(d,'save',{as})
 }
 function confirm(d,done){
  if(d.saving)return notify('保存完成后即可继续。')
  if(!d.dirty)return done()
  const b=dialog('保存更改？')
  b.append(node('p','',d.name+' 有未保存的更改。'),node('div','row end',
    btn(null,'取消',()=>b.close(),'subtle'),
    btn(null,'放弃更改',()=>{b.close();done()},'subtle danger'),
    btn(Save,'保存',()=>{b.close();saveDoc(d,false,done)},'primary')))
  b.showModal()
 }
 function leave(d){
  confirm(d,()=>{
   dispose(d)
   d.intent='';d.dirty=false;d.noQuick=false
   drawTabs();tools(d);load(d)
  })
 }
 function receive(s,m){
  const {d}=s
  if(d.embedded!==s||!m)return
  switch(m.action){
   case 'prompt':if(!s.ready)d.el.classList.toggle('office-prompt',!!m.open);break
   case 'failure':fail(s,m.message);break
   case 'ready':
    releaseMode(d)
    d.main.replaceChildren()
    d.intent='';d.dirty=!!m.dirty
    s.ready=true
    d.el.classList.remove('office-prompt')
    d.el.classList.add('office-active')
    s.loader.remove()
    refresh(d);remember(d);drawTabs()
    if(current()===d){s.frame.focus();visible(d,true)}
    if(s.printOnReady)post(d,'print')
    break
   case 'dirty':d.dirty=!!m.value;drawTabs();refresh(d);break
   case 'busy':d.saving=!!m.value;refresh(d);break
   case 'saveDone':{
    const after=s.after
    s.after=null;s.requested=false
    if(m.ok&&!d.dirty)after?.()
    break
   }
   case 'write':write(s,m);break
   case 'fullscreen':fullscreen(s,!!m.on);break
   case 'newTab':
    if(m.type==='pdf'||m.type==='writer')newFile(m.type==='writer'?'word':'pdf',m.src)
    break
   case 'drop':if(current()===d&&m.files?.length)drop(m.files);break
   case 'command':
    if(current()!==d)return
    if(m.name==='open')pick()
    if(m.name==='close')close(d)
    if(m.name==='new')newFile(d.kind)
    if(m.name==='tab'){
     const tabs=[null,...docs.values()]
     activate(tabs[(tabs.indexOf(d)+(m.shift?-1:1)+tabs.length)%tabs.length])
    }
    break
  }
 }
 function write(s,{blob,name,mode}){
  const {d}=s
  const ext=typeof name==='string'?extOf(name):''
  if(s.tx||!(blob instanceof Blob)||(!blob.size&&!['txt','csv'].includes(ext))||blob.size>512*1024*1024||
      !['save','as','export'].includes(mode)||mode!=='export'&&ext!==formats[d.kind][1]){
   post(d,'written',{error:'文件大小或保存格式不正确。'});return
  }
  const key=crypto.randomUUID().replaceAll('-','')
  s.tx={blob,key,offset:0,mode}
  send('editorStart',String(blob.size),d.id,{key,name,mode})
 }
 async function next(s,m){
  const tx=s.tx
  if(!tx||m.key!==tx.key||m.offset!==tx.offset)return
  const {key,blob,offset}=tx
  if(offset===blob.size){
   tx.offset=-1;send('editorEnd','',s.d.id,{key});return
  }
  try{
   const part=new Uint8Array(await blob.slice(offset,offset+block).arrayBuffer())
   if(s.tx!==tx||s.d.embedded!==s)return
   let raw=''
   for(let i=0;i<part.length;i+=16384)raw+=String.fromCharCode(...part.subarray(i,i+16384))
   tx.offset+=part.length
   send('editorChunk',btoa(raw),s.d.id,{key,offset})
  }catch{
   send('editorCancel','',s.d.id,{key})
   s.tx=null;post(s.d,'written',{error:'未能读取保存数据。'})
  }
 }
 function nativeEvent(m){
  const s=sessions.get(m.id)
  if(!s)return
  const {d}=s
  if(m.action==='editReady')mount(s,m.ext)
  if(m.action==='editError')fail(s,m.message)
  if(m.action==='editorReady')next(s,m)
  if(m.action==='editorSaved'&&s.tx&&s.tx.key===m.key){
   const tx=s.tx;s.tx=null
   if(m.saved&&tx.mode!=='export'){
    Object.assign(d,{path:m.path,name:m.name,size:m.size,ext:m.ext,stale:false,missing:false,owned:true,mismatch:false})
    s.protectedSource=false
    d.changeBanner?.remove()
    d.el.querySelector('.mismatch')?.remove()
    remember(d);drawTabs();refresh(d)
    if(current()===d)send('title',m.name)
   }
   post(d,'written',{name:m.saved?m.name:null,error:m.message||''})
  }
 }
 return {start,newFile,dispose,saveDoc,refresh,visible,post,confirm,nativeEvent,
  theme:()=>sessions.forEach(({d})=>post(d,'theme',{dark:dark()}))}
}
