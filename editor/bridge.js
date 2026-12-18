// The frame owns one editor. Only the parent owns native document handles.
(() => {
  'use strict'
  const root=document.querySelector('#document')
  const modules={
    writer:['docx-export','writer'],
    sheet:['formula','sheet','sheet-io'],
    slides:['pptx-import','slides'],
    pdf:['pdf']
  }
  let port, tab, active=true, writing=false, pending, revision=0, disposed=false
  const emit=(action,extra={})=>port.postMessage({action,...extra})
  const describe=e=>String(e?.message||e||'操作失败，请重试。').slice(0,350)
  const toastError=e=>QY.toast(describe(e),'error')
  QY.setFullscreen=on=>emit('fullscreen',{on:!!on})
  QY.openTab=(type,src)=>emit('newTab',{type,src})
  QY.openDialog=()=>emit('command',{name:'open'})

  function writeBlob(blob,name,mode){
    if(pending)throw Error('请等待当前保存操作完成。')
    if(!(blob instanceof Blob))blob=new Blob([blob])
    if((!blob.size&&!['txt','csv'].includes(QY.extOf(name)))||blob.size>512*1024*1024)throw Error('输出为空或超过保存上限。')
    return new Promise((resolve,reject)=>{
      pending={resolve,reject}
      try{emit('write',{blob,name,mode})}catch(e){pending=null;reject(e)}
    })
  }
  async function task(work){
    if(writing)return false
    writing=true
    root.setAttribute('aria-busy','true')
    emit('busy',{value:true})
    try{return await work()}
    catch(e){toastError(e);return false}
    finally{
      root.removeAttribute('aria-busy')
      writing=false
      emit('busy',{value:false})
    }
  }
  QY.saveBlob=(blob,name)=>task(()=>writeBlob(blob,name,'export'))
  QY.exportFlow=(doc,ext,build)=>task(async()=>{
    const r=await writeBlob(await build(ext),QY.baseName(doc.title)+'.'+ext,'export')
    if(r)QY.toast('已导出 '+r.name,'ok')
    return !!r
  })
  QY.saveFlow=(doc,{ext,build,saveAs})=>task(async()=>{
    const version=revision
    const copy=doc.imported||saveAs
    const suffix=copy&&doc.fileName?' - 副本':''
    const name=QY.baseName(doc.title)+suffix+'.'+ext
    const result=await writeBlob(await build(ext),name,saveAs?'as':'save')
    if(!result)return false
    doc.title=doc.fileName=result.name
    doc.isNew=doc.imported=false
    if(revision===version)doc.setDirty(false)
    QY.toast(revision===version?'已保存 '+result.name:'已保存，后续更改尚未写入','ok')
    return revision===version
  })

  async function start({type,name,file,src={},protectedSource,dark,visible}){
    if(!Object.hasOwn(modules,type))throw Error('不支持此编辑器。')
    document.documentElement.dataset.theme=dark?'dark':'light'
    root.classList.add('type-'+type)
    active=visible
    for(const script of modules[type])await QY.loadScript(script+'.js')
    if(file){
      await QY.checkArchive(file)
      src.file=file
    }
    tab={
      id:QY.uid(),el:root,type,title:name,fileName:file?.name||null,isNew:!file,
      imported:!!protectedSource,dirty:false,
      setDirty(value=true){
        if(value)revision++
        if(this.dirty!==value){this.dirty=value;emit('dirty',{value})}
      },
      setTitle(value){this.title=value}
    }
    QY.tabs=[tab]
    QY.active=tab
    const prompts=new MutationObserver(()=>emit('prompt',{open:!!document.querySelector('.dlg-mask')}))
    prompts.observe(document.body,{childList:true})
    try{tab.inst=await QY.modules[type].create(tab,src)}
    finally{prompts.disconnect()}
    if(disposed){tab.inst?.destroy?.();return}
    if(!active)tab.inst?.onHide?.()
    emit('ready',{dirty:tab.dirty})
  }

  async function receive({data:m}){
    if(disposed)return
    const inst=tab?.inst
    switch(m.action){
      case 'theme': document.documentElement.dataset.theme=m.dark?'dark':'light';break
      case 'visible':
        active=m.value
        if(active)inst?.onShow?.()
        else {QY.closePopover();inst?.onHide?.()}
        break
      case 'save': {
        let ok=false
        try{if(!writing&&inst)ok=!!(await inst.save(!!m.as))}catch(e){toastError(e)}
        emit('saveDone',{ok})
        break
      }
      case 'print': if(inst?.print)await inst.print();break
      case 'written': {
        const result=pending
        pending=null
        if(m.error)result?.reject(Error(m.error))
        else result?.resolve(m.name?{name:m.name}:null)
        break
      }
      case 'dispose': dispose();break
    }
  }
  function dispose(){
    if(disposed)return
    disposed=true
    try{tab?.inst?.destroy?.()}finally{port?.close()}
  }
  window.addEventListener('pagehide',dispose)
  window.addEventListener('message',e=>{
    if(e.source!==parent||e.origin!=='https://suye.local'||port||e.data?.action!=='init'||!e.ports[0])return
    port=e.ports[0]
    port.onmessage=receive
    start(e.data).catch(e=>emit('failure',{message:describe(e)}))
  })
  window.addEventListener('keydown',e=>{
    if(e.isComposing||e.altKey||!(e.ctrlKey||e.metaKey)||document.querySelector('.dlg-mask'))return
    const k=e.key.toLowerCase()
    if(k==='s'){e.preventDefault();if(!writing)tab?.inst?.save(e.shiftKey)}
    else if(k==='p'){e.preventDefault();tab?.inst?.print?.()}
    else if(['o','w','tab','n'].includes(k)){
      e.preventDefault()
      emit('command',{name:({o:'open',w:'close',tab:'tab',n:'new'})[k],shift:e.shiftKey})
    }
  },true)
  window.addEventListener('dragover',e=>{if(e.dataTransfer.types.includes('Files'))e.preventDefault()})
  window.addEventListener('drop',async e=>{
    if(!e.dataTransfer.types.includes('Files'))return
    e.preventDefault()
    const files=[...e.dataTransfer.files]
    if(tab?.inst?.onDropFiles&&await tab.inst.onDropFiles(files,e)!==false)return
    emit('drop',{files})
  })
  window.addEventListener('unhandledrejection',e=>{if(!disposed)toastError(e.reason)})
  parent.postMessage('homeffice:editor-loaded','https://suye.local')
})()
