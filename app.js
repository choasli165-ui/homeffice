import {createElement, House, History, Star, FileOutput, Files, Scissors, RotateCw, Settings2, CircleHelp, Search, FolderOpen, LayoutGrid, List, ChevronLeft, ChevronRight, ChevronDown, ChevronUp, X, Trash2, Plus, LoaderCircle, FileWarning, RefreshCw, Minus, Maximize, MoveHorizontal, Printer, Pencil, Copy, Save, PanelLeft, Download, Folder, Layers, Clock3, Eye, ExternalLink, Ellipsis, Sun, Moon, Monitor, Play, Replace, WrapText, Check} from 'lucide'
import {createEditors} from './editors.js'
import {editorFind} from './editorFind.js'
import {createPdfWriter} from './pdfWriter.mjs'
import {mountWorkspace} from './workspace.js'
import {key,rec,config,storeHistory,rememberPage} from './history.mjs'
import {mountRail} from './rail.js'
const $=s=>document.querySelector(s)
const native=window.chrome?.webview
const send=(cmd,arg='',id='',extra={})=>native?.postMessage({cmd,arg,id,...extra})
const node=(tag,cls='',...kids)=>{let n=document.createElement(tag);n.className=cls;n.append(...kids);return n}
const icon=(name,s=18)=>createElement(name,{class:'icon',width:s,height:s,'stroke-width':1.8,'aria-hidden':true})
function btn(name,text,fn,cls='smallbtn',tip='',size=17){
 const b=node('button',cls)
 if(name)b.append(icon(name,size))
 if(text)b.append(text)
 b.onclick=fn
 if(tip){b.title=tip;b.setAttribute('aria-label',tip)}
 return b
}
const ib=(name,tip,fn,on=false)=>btn(name,'',fn,'iconbtn'+(on?' active':''),tip)
const divider=()=>node('i','divider')
const toastEl=$('#notice')
let toastTimer
function notify(message){
 toastEl.textContent=message;toastEl.showPopover()
 clearTimeout(toastTimer);toastTimer=setTimeout(()=>toastEl.hidePopover(),3400)
}
const docs=new Map()
let current=null,office=false,installed=false,untitled=0
const pdfWriter=createPdfWriter(send)
const stars=p=>!!p&&rec().some(x=>key(p)===key(x.path)&&x.star)
function record(list){
 storeHistory(list);listFiles()
}
function remember(d){
 if(!d.path)return
 const {path,name,kind,size,ext}=d
 let list=rec(),old=list.find(x=>key(x.path)===key(path))
 if(!config('remember')&&!old?.star)return
 record([{...old,path,name,kind,size,ext,time:config('remember')?Date.now():0},...list.filter(x=>x!==old)])
}
function toggle(d){
 let list=rec(),r=list.find(x=>key(x.path)===key(d.path))
 if(!r){const {path,name,kind,size,ext}=d;list.unshift(r={path,name,kind,size,ext,time:0})}
 r.star=!r.star;record(list);notify(r.star?'已添加到我的收藏':'已取消收藏')
 for(const doc of docs.values())if(doc.path===d.path)tools(doc)
}
function dialog(title){
 const box=node('dialog','modal'), close=()=>box.close()
 box.append(node('header','',node('h2','',title),ib(X,'关闭',close)))
 box.addEventListener('close',()=>box.remove())
 document.body.append(box)
 return box
}
function confirmAction(title,detail,label,act){
 const b=dialog(title)
 b.append(node('p','',detail),node('div','row end',btn(null,'取消',()=>b.close(),'subtle'),btn(null,label,()=>{b.close();act()},'primary')))
 b.showModal()
}
const systemDark=matchMedia('(prefers-color-scheme: dark)')
const themes=[['system','跟随系统',Monitor],['light','浅色',Sun],['dark','深色',Moon]]
function applyTheme(choice=localStorage.theme||'system'){
 const dark=choice==='dark'||choice==='system'&&systemDark.matches
 document.documentElement.classList.toggle('dark',dark)
 $('#appearance').replaceChildren(themeButton())
 document.querySelectorAll('.theme-choice button').forEach(b=>b.setAttribute('aria-pressed',String(b.value===choice)))
 editors.theme()
 send('theme',dark?'dark':'light')
}
function setTheme(choice){localStorage.theme=choice;applyTheme(choice)}
function themeButton(){
 const dark=document.documentElement.classList.contains('dark')
 const b=ib(dark?Sun:Moon,dark?'切换到浅色模式':'切换到深色模式',()=>setTheme(dark?'light':'dark'))
 b.classList.add('theme-btn')
 return b
}
function reportOffice(){
 const state=$('#officeStatus')
 office=installed&&config('compatibility')
 state.replaceChildren(node('span','dot'),office?'内置编辑 · 兼容引擎已启用':'内置编辑已就绪')
 state.title='查看本机编辑与转换组件'
}
function clearHistory(box){
 confirmAction('清空最近记录','将清除打开历史和阅读进度，保留收藏及磁盘文件。','清空记录',()=>{
  record(rec().filter(x=>x.star).map(x=>({...x,time:0,page:1})))
  box?.close();notify('已清空最近记录')
 })
}
function settings(){
 const b=dialog('偏好设置')
 const themeRow=node('div','theme-choice')
 for(const [value,name,ico] of themes){
  const t=btn(ico,name,()=>setTheme(value),'','',16)
  t.value=value;t.setAttribute('aria-pressed',String(value===(localStorage.theme||'system')))
  themeRow.append(t)
 }
 b.append(node('h4','','外观'),themeRow,node('h4','','阅读和记录'))
 for(const [name,text] of [['compatibility','允许使用本机 LibreOffice 进行兼容转换'],['remember','保留最近打开的文件记录'],['resume','再次打开时回到上次阅读的页码'],['quick','优先使用内置 Word 和演示快速预览']]){
  const t=node('input');t.type='checkbox';t.checked=config(name);t.disabled=name==='compatibility'&&!installed
  if(t.disabled)t.checked=false
  t.onchange=()=>{
   localStorage[name]=t.checked?'on':'off'
   if(name==='compatibility'){
    reportOffice()
    for(const d of docs.values())tools(d)
   }
  }
  b.append(node('label','row',t,text))
 }
 b.append(node('p','','记录保存在这台电脑上。清空记录不会删除文件或取消收藏。'),btn(Trash2,'清空最近记录',()=>clearHistory(b),'subtle danger'),node('h4','','本机组件'),node('p','',installed?'文字、表格、演示和 PDF 都可在本机直接编辑。启用兼容引擎后，可转换旧格式并核对打印版式。':'已内置文字、表格、演示和 PDF 编辑器。可选安装 LibreOffice 后重启，以转换旧格式和核对版式。'))
 b.showModal()
}
function help(){
 const b=dialog('homeffice办公 2.0')
 b.append(node('p','','直接拖入文件或使用「打开文件」。支持 PDF、DOC / DOCX、XLS / XLSX、PPT / PPTX、ODF、RTF、CSV、图片、TXT 与 Markdown。'),node('p','','点击「新建」直接编辑，已有文件可先预览再点「编辑」。导入文档首次保存会创建副本。宏、修订、嵌入对象和特殊版式可能丢失，请保留原件。'),node('p','','表格预览显示已保存的值，编辑器可计算常用公式。PDF 可批注、添加文字或签名。遮盖不删除原始内容，不能用于脱敏。旧格式和打印版式可通过兼容引擎转换。'))
 for(const [a,k] of [['打开文件','Ctrl + O'],['新建文本','Ctrl + N'],['搜索文件','Ctrl + K'],['查找内容','Ctrl + F'],['保存 / 另存为','Ctrl + S / Ctrl + Shift + S'],['文本替换','Ctrl + H'],['表格定位','Ctrl + G'],['从当前页放映','F5'],['从头放映','Shift + F5'],['打印文档','Ctrl + P'],['关闭标签','Ctrl + W']])b.append(node('div','row',a,node('kbd','',k)))
 b.showModal()
}
const formats={
 word:['文档','Word','#2f6fd0','W'],sheet:['表格','Excel','#14794f','X'],
 slides:['演示','PowerPoint','#c04a1a','P'],text:['文本','TXT / MD','#6a5fc4','T'],
 pdf:['PDF','PDF','#d0403c','PDF'],image:['图片','图片','#277e8b','图']
}
function fileIcon(kind,size=32){
 const [,,color,label]=formats[kind]
 const badge=node('span','file-icon',label)
 badge.style.setProperty('--size',size+'px')
 badge.style.backgroundColor=color
 badge.style.fontSize=Math.round(size*(label.length>1 ? .33 : .39)+1)+'px'
 badge.setAttribute('aria-hidden','true')
 return badge
}
const pick=(kind='',intent='')=>send('open',kind,'',{intent})
function exportChoice(){
 const b=dialog('文档转 PDF')
 b.append(node('p','',office?'选择文档类型，将通过兼容引擎生成 PDF 副本。':'选择文档后会打开内置打印界面。选择 Microsoft Print to PDF 并保存。'))
 for(const kind of ['word','sheet','slides']){
  const action=btn(null,formats[kind][1]+' 文件',()=>{b.close();pick(kind,'export')},'subtle')
  action.prepend(fileIcon(kind,20));b.append(node('div','row',action))
 }
 b.showModal()
}
$('#footnav').append(ib(CircleHelp,'使用帮助',help),ib(Settings2,'偏好设置',settings))
const editors=createEditors({node,btn,ib,icon,dialog,docs,send,notify,attach,close,releaseMode,load,drawTabs,remember,tools,pick,activate,
 current:()=>current,canConvert:()=>office,drop:files=>native?.postMessageWithAdditionalObjects({cmd:'drop'},files)})
function launch(kind,d){
 if(d)editors.start(d)
 else editors.newFile(kind)
}
const fmtSize=n=>n<1024?n+' B':n<1048576?Math.round(n/1024)+' KB':(n/1048576).toFixed(1)+' MB'
const {go,listFiles}=mountWorkspace({$,node,icon,ib,btn,send,activate,record,toggle,clearHistory,fmtSize,fileIcon,pick,newText,launch,pdfTools,exportChoice,settings})
window.addEventListener('storage',e=>{
 if(e.key==='theme')applyTheme()
 if(e.key==='compatibility'){reportOffice();for(const doc of docs.values())tools(doc)}
 if(e.key==='suyeRecords'||e.key==='layout'){listFiles();if(current)tools(current)}
})
systemDark.addEventListener('change',()=>applyTheme())
async function pdfTools(mode,d){
 try {
  const {showPdfTools}=await import('./pdfTools.js')
  if(d&&d.size>256*1024*1024)return notify('PDF 工具的输入文件上限为 256 MB。')
  const initial=d?{name:d.name,bytes:await read(d)}:null
  showPdfTools({mode,initial,notify,save:(bytes,name)=>pdfWriter.write(bytes,name,d?.id)})
 }catch(e){notify('无法载入文件，请确认原文件仍可读取。')}
}


function openMenu(anchor,entries){
 const menu=node('div','popup')
 menu.popover='auto'
 for(const [ico,text,action,tip] of entries){
  menu.append(btn(ico,text,()=>{menu.hidePopover();action()},'menuentry',tip||'',16))
 }
 menu.addEventListener('toggle',e=>{
  if(e.newState==='closed'){anchor.setAttribute('aria-expanded','false');menu.remove()}
 })
 menu.onkeydown=e=>{
  let i=[...menu.children].indexOf(document.activeElement)
  if(e.key==='ArrowUp'||e.key==='ArrowDown'){
   e.preventDefault()
   const count=menu.children.length
   menu.children[(i+count+(e.key==='ArrowDown'?1:-1))%count].focus()
  }else if(e.key==='Escape'){menu.hidePopover();anchor.focus()}
  e.stopPropagation()
 }
 document.body.append(menu);menu.showPopover();anchor.setAttribute('aria-expanded','true')
 const rect=anchor.getBoundingClientRect()
 menu.style.left=Math.max(10,Math.min(rect.right-menu.offsetWidth,innerWidth-menu.offsetWidth-10))+'px'
 menu.style.top=Math.min(rect.bottom+6,innerHeight-menu.offsetHeight-10)+'px'
 menu.firstElementChild?.focus({preventScroll:true})
}
function drawTabs(){
 const tabs=$('#tabs')
 $('#openTop').hidden=true
 let row=node('div','tabrow')
 tabs.replaceChildren(btn(House,'工作台',()=>go('home'),'tab home'+(!current?' current':'')),row,ib(Plus,'打开文件  Ctrl+O',()=>pick()))
 row.onwheel=e=>{row.scrollLeft+=e.deltaY}
 const choose=ib(ChevronDown,'所有已打开的文件',e=>openMenu(e.currentTarget,[...docs.values()].map(d=>[d===current?Check:null,d.name,()=>activate(d),d.path])))
 choose.classList.add('choose-tab');choose.hidden=docs.size<2
 tabs.append(choose)
 for(const d of docs.values()){
  const t=node('div','tab'+(current===d?' current':''))
  const b=btn(null,'',()=>activate(d),'',d.path||d.name)
  b.append(fileIcon(d.kind,18),node('span','ellipsis',(d.dirty?'● ':'')+d.name))
  t.append(b,ib(X,'关闭标签页',()=>close(d)))
  t.onauxclick=e=>{if(e.button===1)close(d)}
  row.append(t)
 }
 revealActiveTab()
}
function revealActiveTab(){
 $('#tabs .tabrow .current')?.scrollIntoView({block:'nearest',inline:'nearest'})
}
new ResizeObserver(revealActiveTab).observe($('#tabs'))
function activate(d){
 if(current!==d){
  editors.visible(current,false)
  current?.fast?.stopPresent?.()
  current?.rail?.suspend()
  current?.el.classList.remove('live')
  current?.el.setAttribute('inert','')
  current=d
 }
 $('#home').hidden=!!d
 d?.el.classList.add('live');d?.el.removeAttribute('inert')
 drawTabs();send('title',d?.name)
 if(d?.embedded?.ready){editors.visible(d,true);d.embedded.frame.focus()}
 if(d?.pdf)d.viewer.update()
 d?.rail?.refresh()
 if(d?.article&&d.find&&!d.find.hidden)runSearch(d,0)
 if(d?.editor&&!d.editor.hidden)d.editor.focus()
 if(!d)listFiles()
}
function close(d,force=false){
 if(!docs.has(d.id))return
 if(d.saving||d.embedded?.requested)return notify('正在保存，请稍候。')
 if(d.embedded&&d.dirty&&!force)return editors.confirm(d,()=>close(d,true))
 if(d.dirty&&!force)return confirmAction('放弃未保存的更改？',d.name+' 的更改尚未保存。取消后可按 Ctrl + S 保存。','放弃更改',()=>close(d,true))
 editors.dispose(d);docs.delete(d.id);d.aborter.abort();releaseMode(d)
 if(d.src)URL.revokeObjectURL(d.src)
 d.el.remove()
 send('close','',d.id)
 if(current===d)activate(Array.from(docs.values()).at(-1)||null)
 else drawTabs()
}
function attach(d){
 d.aborter=new AbortController()
 d.previewAbort=new AbortController()
 d.el=node('section','doc')
 d.toolbar=node('div','toolbar')
 d.main=node('div','content')
 d.railEl=node('div','rail')
 d.railEl.hidden=true;d.railOpen=config('thumbnails')
 d.reading=node('div','reading',d.railEl,d.main)
 d.footer=node('footer','statusbar')
 d.el.append(d.toolbar,d.reading,d.footer)
 if(d.suffix&&d.suffix!==d.ext&&!(d.suffix==='jpeg'&&d.ext==='jpg')){
  d.mismatch=true
  d.reading.before(node('div','stale mismatch','已按内容识别为 '+d.ext.toUpperCase()+'，原扩展名为 '+d.suffix.slice(0,14).toUpperCase()+'。',btn(Copy,'另存正确后缀的副本',()=>send('correct','',d.id))))
 }
 d.zoom=100
 d.main.append(node('div','message',icon(LoaderCircle,32),node('strong','',d.kind==='word'||d.kind==='slides'?'正在生成本地预览…':'正在打开…'),node('span','',d.name)))
 d.main.querySelector('svg').classList.add('spin')
 $('#views').append(d.el);docs.set(d.id,d);tools(d);activate(d)
}
function error(d,message){
 d.error=true
 d.main.replaceChildren(node('div','message',icon(FileWarning,42),node('strong','','无法预览此文件'),node('span','',message),
 node('div','row',btn(RefreshCw,'重试',()=>refresh(d),'subtle'),btn(ExternalLink,'用其他应用打开',()=>send('alternate','',d.id),'primary'))))
 tools(d)
}
function refresh(d,intent=''){
 if(d.saving)return notify('正在保存文本，请稍候。')
 if(d.missing)return notify('原文件已移动或删除，请先恢复文件。')
 const reload=()=>{close(d,true);send('recent',d.path,'',{intent})}
 if(d.dirty)return confirmAction('重新载入文件？','将放弃未保存的文本更改。','重新载入',reload)
 reload()
}
function changed(d,{missing=false,restored=false}){
 d.stale=!restored;d.missing=missing
 d.changeBanner?.remove()
 if(restored)return
 const banner=d.changeBanner=node('div','stale',missing?'原文件已移动或删除，当前预览已保留。':'原文件已在其他窗口中更改。')
 if(d.embedded)banner.append(btn(FileOutput,'另存为副本',()=>editors.saveDoc(d,true)))
 else if(!missing)banner.append(btn(RefreshCw,'刷新预览',()=>refresh(d)))
 if(d.editor)banner.append(btn(FileOutput,'另存为副本',()=>saveText(d,true)))
 d.reading.before(banner)
}
function present(d,fromStart=false){
 if(!d.fast?.present||d.fast.presenting)return
 const started=d.fast.present({from:fromStart?1:currentPage(d),onExit:()=>send('fullscreen','off')})
 if(started)send('fullscreen','on')
 else notify('没有可放映的幻灯片。')
}
function exportPdf(d){
 if(d.busy||d.switching)return notify('正在转换，请稍候再试。')
 if(d.embedded)return editors.post(d,'print')
 if(d.stale)return refresh(d,'export')
 if(!office&&['word','sheet','slides'].includes(d.kind))return editors.start(d,{printOnReady:true})
 if(['word','slides','sheet'].includes(d.kind)&&!['csv','tsv'].includes(d.ext))send('export','',d.id)
 else notify('请打开 Word、Excel 或演示文稿进行转换。')
}
const pageTotal=d=>d.pdf?.numPages||d.fast?.pages||0
const currentPage=d=>d.viewer?.currentPageNumber||d.fastPage||1
function syncPage(d,n=currentPage(d)){
 if(!pageTotal(d))return
 if(d.pageInput&&document.activeElement!==d.pageInput)d.pageInput.value=n
 if(d.prev)d.prev.disabled=n<=1
 if(d.next)d.next.disabled=n>=pageTotal(d)
 if(d.position)d.position.textContent='第 '+n+' 页，共 '+pageTotal(d)+' 页'
 d.rail?.select(n)
}
function showStatus(d){
 let mode=d.error?'打开失败':!d.ready?'正在载入':d.switching?'正在生成打印版式':d.busy?'正在导出 PDF':
  d.pdf?(d.kind==='pdf'?'PDF 阅读':'打印版式 · LibreOffice'):
  d.grid?'表格预览 · 内置引擎':d.img?'图片预览':d.fast?.pages?'快速预览 · 内置引擎':
  d.fast?'正文预览':d.dirty?'未保存':d.editing?'文本编辑':'文本预览'
 const path=node('span','ellipsis',d.path||d.name)
 path.title=d.path||d.name
 d.position=node('span','position')
 if(d.img)d.position.textContent=d.img.naturalWidth+' × '+d.img.naturalHeight
 const size=d.kind==='text'&&d.editor?d.editor.value.length.toLocaleString('zh-CN')+' 字符':fmtSize(d.size)
 d.footer.replaceChildren(node('span','status-mode'+(d.error||d.dirty?' warning':''),node('span','dot'),mode),path,d.position,node('span','',d.ext.toUpperCase()),node('span','',size))
 syncPage(d)
}
function syncRail(d){
 const show=!!(pageTotal(d)&&d.ready&&!d.error&&d.railOpen)
 d.railEl.hidden=!show
 if(show){
  if(!d.rail)d.rail=mountRail(d.railEl,d)
  else d.rail.refresh()
  d.rail.select(currentPage(d))
 }else{
  d.rail?.dispose();d.rail=null
 }
}
function fitWord(d,widthOnly=false){
 if(!d.fast?.root)return
 const pages=d.fast.pageNodes||d.fast.root.querySelectorAll('.docx-wrapper>section.docx')
 const w=pages[currentPage(d)-1]?.offsetWidth||pages[0]?.offsetWidth
 if(!w)return
 const scale=Math.floor(100*(d.viewport.clientWidth-10)/(w+40))
 d.fitWidth=widthOnly
 zoom(d,widthOnly?scale:Math.min(100,scale),true)
}
function tools(d){
 if(d.embedded?.ready)return editors.refresh(d)
 const a=node('div','bar pages'),z=node('div','bar zoom'),b=node('div','bar actions')
 d.toolbar.replaceChildren(a,z,b)
 const more=[]
 if(d.ready&&!d.error){
  if(pageTotal(d)){
   d.jump=n=>{
    if(n<1||n>pageTotal(d))return
    if(d.pdf)d.viewer.currentPageNumber=n
    else{d.fastPage=n;d.fast.go(n);rememberPage(d)}
    syncPage(d,n)
   }
   d.pageInput=node('input','pagebox')
   d.pageInput.value=currentPage(d)
   d.pageInput.setAttribute('aria-label','当前页码')
   d.pageInput.onfocus=()=>d.pageInput.select()
   d.pageInput.onchange=()=>{
    const n=Number(d.pageInput.value)
    if(Number.isInteger(n))d.jump(n)
    d.pageInput.value=currentPage(d)
   }
   d.pageInput.onkeydown=e=>{if(e.key==='Enter')d.pageInput.blur()}
   const toggleRail=ib(PanelLeft,'页面缩略图',()=>{
    d.railOpen=!d.railOpen;localStorage.thumbnails=d.railOpen?'on':'off'
    syncRail(d)
    toggleRail.setAttribute('aria-pressed',String(d.railOpen));toggleRail.classList.toggle('active',d.railOpen)
    if(d.fast?.root&&!d.manualZoom)fitWord(d,d.fitWidth)
   },d.railOpen)
   toggleRail.setAttribute('aria-pressed',String(d.railOpen))
   d.prev=ib(ChevronLeft,'上一页',()=>d.jump(currentPage(d)-1))
   d.next=ib(ChevronRight,'下一页',()=>d.jump(currentPage(d)+1))
   a.append(toggleRail,divider(),d.prev,d.pageInput,node('span','total','/ '+pageTotal(d)),d.next)
  }
  d.zoomLabel=btn(null,d.zoom+'%',()=>zoom(d,100),'pct','实际大小  Ctrl+0')
  z.append(ib(Minus,'缩小  Ctrl+-',()=>zoom(d,d.zoom-10)),d.zoomLabel,ib(Plus,'放大  Ctrl++',()=>zoom(d,d.zoom+10)))
  if(d.pdf||d.img||d.fast?.pages){
   z.append(ib(MoveHorizontal,'适合宽度',()=>d.fast?.root?fitWord(d,true):zoom(d,d.fast?100:'page-width')))
  }
  if(d.pdf||d.img)more.push([Maximize,'适合整页',()=>zoom(d,'page-fit')])
  if(d.pdf)more.push([RotateCw,'顺时针旋转视图',()=>d.viewer.pagesRotation=(d.viewer.pagesRotation+90)%360])
  if(d.fast?.present){
   b.append(btn(Play,'放映',()=>present(d),'subtle show-slides','从当前页放映  F5',15))
   more.push([Play,'从头放映  Shift+F5',()=>present(d,true)])
  }
  if(d.kind!=='image'){
   const open=!!d.find&&!d.find.hidden
   d.findBtn=ib(Search,'查找内容  Ctrl+F',()=>d.find&&!d.find.hidden?endFind(d):findbar(d),open)
   d.findBtn.setAttribute('aria-pressed',String(open));b.append(d.findBtn)
  }
  if(d.path){
   const lit=stars(d.path),star=ib(Star,lit?'取消收藏':'添加到收藏',()=>toggle(d))
   star.classList.toggle('lit',lit);star.setAttribute('aria-pressed',String(lit));b.append(star)
  }
  b.append(ib(Printer,'打印  Ctrl+P',()=>printDoc(d)))
 }
 if(d.path){
  more.push([Folder,'打开所在文件夹',()=>send('folder','',d.id)],[RefreshCw,'刷新文件',()=>refresh(d)],[ExternalLink,'用其他应用打开',()=>send('alternate','',d.id)])
  const menu=ib(Ellipsis,'更多操作',e=>openMenu(e.currentTarget,more))
  menu.setAttribute('aria-expanded','false')
  b.append(menu)
 }
 if(d.kind!=='image'&&b.childElementCount)b.append(divider())
 if(['word','sheet','slides','pdf'].includes(d.kind)){
  if(d.kind==='pdf'&&d.ready)b.append(btn(Layers,'PDF 工具',()=>pdfTools('extract',d),'subtle'))
  else if(d.kind!=='pdf'&&d.ready&&!['csv','tsv'].includes(d.ext)){
   if(canQuick(d)&&!d.noQuick&&(office||d.pdf)){
    const modes=node('div','modes')
    modes.setAttribute('role','group');modes.setAttribute('aria-label','预览方式')
    for(const printed of [false,true]){
     const active=printed===!!d.pdf
     const mode=btn(null,printed?(d.switching?'加载中…':'打印版式'):'快速预览',()=>{
      if(active)return
      if(d.stale)return refresh(d)
      if(printed)layout(d);else load(d,true)
     },'mode',printed?'通过 LibreOffice 核对分页、图表和排版':'切换至内置预览')
     mode.setAttribute('aria-pressed',String(active))
     mode.disabled=!!(d.switching||d.busy);modes.append(mode)
    }
    b.append(modes)
   }
   const out=btn(Download,d.busy?'转换中…':'导出 PDF',()=>exportPdf(d),'subtle export','导出 PDF',16)
   out.disabled=!!(d.busy||d.switching);b.append(out)
  }
  const lockedTip=d.kind==='pdf'?'加密 PDF 仅支持阅读':'请先用原软件保存未加密副本'
  const edit=btn(Pencil,d.locked?'已加密':'编辑',()=>launch('',d),'primary',d.locked?lockedTip:'使用内置编辑器',16)
  edit.disabled=!!(d.locked||d.switching||d.busy||(!d.ready&&!d.error))
  b.append(edit)
 }else if(d.kind==='image'&&d.ready){
  b.append(btn(FileOutput,'转为 PDF',()=>pdfTools('images',d),'primary','图片转 PDF'))
 }else if(d.kind==='text'&&d.ready){
  if(d.editing){
   b.append(ib(Replace,'查找和替换  Ctrl+H',()=>openEditorFind(d,true)))
   const wrap=ib(WrapText,'自动换行',()=>{
    d.editor.wrap=d.editor.wrap==='off'?'soft':'off'
    localStorage.wrap=d.editor.wrap==='off'?'off':'on'
    wrap.classList.toggle('active',d.editor.wrap!=='off')
    wrap.setAttribute('aria-pressed',String(d.editor.wrap!=='off'))
   },d.editor.wrap!=='off')
   wrap.setAttribute('aria-pressed',String(d.editor.wrap!=='off'))
   b.append(wrap)
  }
  b.append(btn(d.editing?Eye:Pencil,d.editing?'预览':'编辑',()=>toggleEditing(d),'subtle'))
  if(d.editing||d.dirty)b.append(ib(FileOutput,'另存为  Ctrl+Shift+S',()=>saveText(d,true)),btn(Save,'保存',()=>saveText(d),'primary','以 UTF-8 保存  Ctrl+S'))
 }
 syncRail(d);showStatus(d)
}
function zoom(d,value,fit=false){
 if(!d?.ready||d.embedded)return
 if(typeof value==='number')value=Math.max(25,Math.min(500,Math.round(value)))
 if(d.pdf){
  if(typeof value==='number')d.viewer.currentScale=value/100
  else d.viewer.currentScaleValue=value
  d.zoom=Math.round(d.viewer.currentScale*100)
 }else if(d.img){
  const w=(d.main.clientWidth-44)/d.img.naturalWidth,h=(d.main.clientHeight-44)/d.img.naturalHeight
  d.zoom=typeof value==='number'?value:Math.round((value==='page-width'?w:Math.min(w,h))*100)
  d.img.style.width=Math.max(1,d.img.naturalWidth*d.zoom/100)+'px'
 }else if(d.fast){
  d.manualZoom=!fit;d.zoom=value;d.fast.zoom(value)
 }else if(d.grid){
  d.zoom=Math.max(50,Math.min(200,value));d.grid.zoom(d.zoom)
 }else{
  d.zoom=value;d.editor.style.fontSize=d.article.style.fontSize=(value*.16)+'px'
 }
 if(d.zoomLabel)d.zoomLabel.textContent=d.zoom+'%'
}
function showCount(d,stat){
 if(d.counter)d.counter.textContent=stat?.total?stat.current+' / '+stat.total:d.query?.value?'无结果':''
}
function runSearch(d,direction){
 const q=d.query.value
 if(d.grid)return showCount(d,d.grid.find(q,direction))
 if(d.pdf){
  d.bus.dispatch('find',{source:d,type:direction?'again':'',query:q,highlightAll:true,caseSensitive:false,entireWord:false,findPrevious:direction<0})
  if(!q)d.counter.textContent=''
  return
 }
 if(!d.article)return
 CSS.highlights.clear()
 if(!q){showCount(d);return}
 if(!direction||q!==d.lastQuery){
  d.lastQuery=q;d.matches=[];d.match=0
  const walker=document.createTreeWalker(d.article,NodeFilter.SHOW_TEXT)
  let n,lower=q.toLowerCase()
  while((n=walker.nextNode())&&d.matches.length<5000){
   const t=n.data.toLowerCase();let pos=0
   while((pos=t.indexOf(lower,pos))>=0&&d.matches.length<5000){
    if(pos+q.length>n.length)break
    const r=new Range();r.setStart(n,pos);r.setEnd(n,pos+q.length);d.matches.push(r)
    pos+=q.length
   }
  }
 }else if(d.matches.length)d.match=(d.match+direction+d.matches.length)%d.matches.length
 if(d.matches.length){
  const r=d.matches[d.match]
  CSS.highlights.set('hit',new Highlight(...d.matches));CSS.highlights.set('current',new Highlight(r))
  d.viewport.scrollTop+=r.getBoundingClientRect().y-d.viewport.getBoundingClientRect().y-d.viewport.clientHeight/2
 }
 showCount(d,{current:d.match+1,total:d.matches.length})
}
function openEditorFind(d,replace=false){
 if(!d.editing)toggleEditing(d)
 editorFind(d,{node,btn,ib,icon,notify},replace)
}
function findbar(d){
 if(!d?.ready||d.kind==='image')return
 if(d.editing)return openEditorFind(d)
 if(!d.find){
  d.query=node('input');d.query.placeholder='查找内容'
  d.counter=node('span')
  d.find=node('div','find',icon(Search,16),d.query,d.counter,ib(ChevronUp,'上一处',()=>runSearch(d,-1)),ib(ChevronDown,'下一处',()=>runSearch(d,1)),ib(X,'关闭查找',()=>endFind(d)))
  d.query.setAttribute('aria-label','查找内容')
  d.reading.append(d.find)
  d.query.oninput=()=>runSearch(d,0)
  d.query.onkeydown=e=>{if(e.key==='Enter'&&!e.isComposing)runSearch(d,e.shiftKey?-1:1)}
 }
 d.find.hidden=false;d.query.focus();d.query.select()
 d.findBtn?.classList.add('active');d.findBtn?.setAttribute('aria-pressed','true')
}
function endFind(d){
 if(d.find){
  d.find.hidden=true;d.query.value=''
  d.findBtn?.classList.remove('active');d.findBtn?.setAttribute('aria-pressed','false')
  if(d.bus)d.bus.dispatch('findbarclose',{source:d})
  else runSearch(d,0)
 }
}
async function loadPdf(d,bytes){
 const pdf=await import('/pdf.js')
 const {PDFViewer,PDFLinkService,PDFFindController,EventBus}=await import('/pdf_viewer.js')
 if(!docs.has(d.id))return
 pdf.GlobalWorkerOptions.workerSrc='/pdf.worker.js'
 const opts={data:bytes,cMapUrl:'/cmaps/',cMapPacked:true,standardFontDataUrl:'/standard_fonts/',wasmUrl:'/wasm/',iccUrl:'/iccs/',isEvalSupported:false}
 const task=d.task=pdf.getDocument(opts)
 task.onPassword=(apply,reason)=>{
  d.locked=true
  const box=dialog(reason===2?'密码错误，请重试':'输入 PDF 密码')
  let accepted=false
  const input=node('input');input.type='password';input.placeholder='文件密码'
  const ok=()=>{if(input.value){accepted=true;box.close();apply(input.value)}}
  input.onkeydown=e=>{if(e.key==='Enter')ok()}
  box.append(node('p','',d.name),input,node('div','row end',btn(null,'打开',ok,'primary')))
  box.addEventListener('close',()=>{if(!accepted)close(d)})
  box.showModal();input.focus()
 }
 const doc=await task.promise
 if(!docs.has(d.id))return
 const bus=d.bus=new EventBus(),links=new PDFLinkService({eventBus:bus})
 links.externalLinkEnabled=false
 const finder=new PDFFindController({linkService:links,eventBus:bus})
 const container=node('div','viewport',node('div','pdfViewer'))
 container.tabIndex=0
 d.main.replaceChildren(container)
 const viewer=d.viewer=new PDFViewer({container,eventBus:bus,linkService:links,findController:finder,imageResourcesPath:'/images/',enableAutoLinking:false,annotationMode:pdf.AnnotationMode.ENABLE,abortSignal:d.previewAbort.signal})
 links.setViewer(viewer);links.setDocument(doc)
 bus.on('pagechanging',({pageNumber})=>{syncPage(d,pageNumber);rememberPage(d)})
 bus.on('scalechanging',({scale})=>{d.zoom=Math.round(scale*100);if(d.zoomLabel)d.zoomLabel.textContent=d.zoom+'%'})
 bus.on('updatefindmatchescount',e=>showCount(d,e.matchesCount))
 bus.on('updatefindcontrolstate',e=>showCount(d,e.matchesCount))
 await new Promise((resolve,reject)=>{
  const signal=d.previewAbort.signal
  signal.addEventListener('abort',()=>reject(signal.reason),{once:true})
  bus.on('pagesinit',()=>{
   if(signal.aborted)return
   viewer.currentScaleValue=d.kind==='slides'?'page-fit':'auto'
   const last=rec().find(x=>key(x.path)===key(d.path))?.page
   if(last>1&&last<=doc.numPages&&config('resume'))viewer.currentPageNumber=last
   d.pdf=doc;resolve()
  })
  viewer.setDocument(doc)
  viewer.firstPagePromise?.catch(reject)
 })
 d.resize=new ResizeObserver(()=>{if(d.pdf&&['page-fit','page-width','auto'].includes(viewer.currentScaleValue))viewer.currentScaleValue=viewer.currentScaleValue})
 d.resize.observe(d.main)
}


function newText(){
 const d={id:'draft'+(++untitled),kind:'text',name:'未命名'+untitled+'.txt',ext:'txt',size:0}
 attach(d);initText(d,'');d.ready=true;toggleEditing(d)
}
function initText(d,content){
 d.editor=node('textarea','editing')
 d.editor.value=content;d.original=d.editor.value
 d.editor.wrap=config('wrap')?'soft':'off'
 d.editor.hidden=true;d.editor.spellcheck=false;d.editor.placeholder='在此输入文本…'
 d.editor.oninput=()=>{let dirty=d.original!==d.editor.value;if(dirty!==d.dirty){d.dirty=dirty;drawTabs()}showStatus(d)}
 d.article=node('article','article')
 d.viewport=node('div','viewport',d.article,d.editor);d.main.replaceChildren(d.viewport)
 renderText(d)
}
function renderText(d){
 if(d.marked&&d.editor.value.length<=1048576){
  d.article.className='article rich'
  d.article.innerHTML=d.purify.sanitize(d.marked.parse(d.editor.value),{ALLOWED_TAGS:['h1','h2','h3','h4','h5','h6','p','br','em','i','strong','b','blockquote','pre','code','ol','ul','li','table','thead','tr','th','tbody','td','del','hr','s','sup','sub'],ALLOWED_ATTR:[]})
 }else d.article.textContent=d.editor.value
}
function toggleEditing(d){
 if(d.saving)return
 if(d.sourceFind)d.sourceFind.box.hidden=true
 endFind(d)
 d.editing=!d.editing
 d.editor.hidden=!d.editing;d.article.hidden=d.editing
 if(d.editing)d.editor.focus()
 else renderText(d)
 tools(d)
}
function saveText(d,as=false){
 if(d.saving)return
 if(d.otherEncoding&&!as)return confirmAction('另存为 UTF-8 文本','检测到原文件使用其他编码。为保留原有编码的文件，请另选文件名。','选择位置',()=>saveText(d,true))
 d.saving=true;d.editor.readOnly=true
 const text=d.editor.value.replace(/\n/g,d.eol||'\r\n')
 if(text.length>8388608||new TextEncoder().encode(text).length>8388608){
  d.editor.readOnly=false;d.saving=false
  return notify('文本超过 8 MB，请分成较小的文件保存。')
 }
 try{send('textSave',as?'as':'',d.id,{key:d.id,text})}
 catch{d.editor.readOnly=false;d.saving=false;notify('未能开始保存，请重试。')}
}
function afterTextSave(m){
 const d=docs.get(m.key);if(!d)return
 d.saving=false;d.editor.readOnly=false
 if(!m.saved)return
 notify('文本已保存')
 d.dirty=false
 if(key(d.path)!==key(m.path)){
  close(d,true);send('recent',m.path,'',{intent:'textEdit'})
 }else{
  d.original=d.editor.value;d.size=m.size;d.otherEncoding=false;d.stale=false
  d.changeBanner?.remove();d.missing=false
  remember(d);drawTabs();tools(d)
 }
}
async function read(d,printed=false){
 const r=await fetch('https://suye-document.invalid/file/'+d.id+(printed?'-layout':''),{cache:'no-store',signal:d.aborter.signal})
 if(!r.ok)throw new Error('无法读取文件，请确认原件仍然存在。')
 return new Uint8Array(await r.arrayBuffer())
}
const canQuick=d=>['docx','docm','dotx','dotm','pptx','pptm','ppsx','ppsm','potx','potm'].includes(d.ext)||d.kind==='sheet'&&!['et','ett'].includes(d.ext)
function releaseMode(d){
 if(d.ready&&(d.viewer||d.fastPage))rememberPage(d,true)
 if(d.find&&!d.find.hidden)endFind(d)
 d.find?.remove()
 d.previewAbort.abort()
 if(docs.has(d.id))d.previewAbort=new AbortController()
 d.rail?.dispose();d.rail=null;d.railEl.hidden=true
 d.fast?.dispose();d.grid?.dispose();d.resize?.disconnect()
 d.manualZoom=false;d.fitWidth=false
 if(d.viewer)d.viewer.setDocument(null)
 d.task?.destroy().catch(()=>{})
 for(const k of ['find','fast','fastPage','grid','resize','pdf','viewer','bus','pageInput','task','article','viewport','lastQuery','matches','counter','query','jump','zoomLabel'])delete d[k]
 d.zoom=100;d.ready=d.error=false
}
function layout(d){
 if(!office){
  if(d.ready)return notify('可在偏好设置中启用兼容引擎。')
  return error(d,'此格式需要兼容引擎。请安装 LibreOffice 并在偏好设置中启用，或将文件另存为新格式。')
 }
 if(d.busy||d.switching)return
 if(d.stale)return refresh(d)
 d.switching=true;tools(d)
 send('layout','',d.id)
}
async function failedLayout(d,message){
 d.switching=false;d.printAfter=false
 if(d.ready){tools(d);notify(message);return}
 if(!d.noQuick&&canQuick(d))return load(d,true)
 if(['docx','docm','dotx','dotm'].includes(d.ext)&&d.size<=67108864){
  try{
   const {extractWordText}=await import('./word.js')
   const plain=await extractWordText(await read(d))
   if(plain?.trim()&&docs.has(d.id)){
    releaseMode(d)
    d.article=node('article','article',plain)
    d.viewport=node('div','viewport',d.article)
    d.main.replaceChildren(d.viewport);d.ready=true
    d.reading.before(node('div','stale','已恢复正文，图片和排版未显示。'))
    d.fast={zoom:v=>d.article.style.fontSize=(v*.16)+'px',dispose(){}}
    tools(d);remember(d);return
   }
  }catch{}
 }
 if(docs.has(d.id))error(d,message)
}
async function openLayout(d){
 try{
  const bytes=await read(d,true)
  if(!docs.has(d.id))return
  releaseMode(d);tools(d)
  await loadPdf(d,bytes)
  if(!docs.has(d.id))return
  d.switching=false;d.ready=true;tools(d);remember(d)
  if(d.intent==='export'){d.intent='';exportPdf(d)}
  if(d.printAfter){d.printAfter=false;printDoc(d)}
 }catch(e){if(docs.has(d.id))failedLayout(d,'无法显示打印版式，请用其他应用打开。')}
}
async function quickOffice(d,bytes){
 const container=d.viewport=node('div','viewport')
 d.main.replaceChildren(container)
 const onPage=n=>{d.fastPage=n;syncPage(d,n);rememberPage(d)}
 if(d.kind==='word'){
  const {mountWord}=await import('./word.js')
  const word=d.fast=await mountWord(container,bytes,d.ext,d.previewAbort.signal)
  word.onPage=onPage;d.article=word.root
  d.resize=new ResizeObserver(()=>{if(d.ready&&!d.manualZoom&&d.viewport?.clientWidth)fitWord(d,d.fitWidth)})
  d.resize.observe(container)
 }else{
  const {mountSlides}=await import('./slides.js')
  d.fast=await mountSlides(container,bytes,['pptx','pptm','ppsx'].includes(d.ext)?d.ext:'pptx',d.previewAbort.signal)
  d.fast.onPage=onPage;d.article=container
 }
 const last=config('resume')&&rec().find(x=>key(x.path)===key(d.path))?.page
 d.fastPage=last&&last<=d.fast.pages?last:1
 if(d.fastPage>1)d.fast.go(d.fastPage)
}
async function load(d,force=false){
 try{
  const suite=['word','slides','sheet'].includes(d.kind)
  if(suite&&!force&&!['csv','tsv'].includes(d.ext)&&(!canQuick(d)||office&&((d.kind!=='sheet'&&!config('quick'))||d.intent==='export')))return layout(d)
  if(force){releaseMode(d);tools(d)}
  if(d.kind==='sheet'&&d.size>33554432)throw new Error('表格超过 32 MB 预览上限，请点击「编辑」打开。')
  if(suite&&d.size>67108864)throw new Error('文档超过快速预览上限。')
  const bytes=await read(d)
  if(!docs.has(d.id))return
  if(d.kind==='sheet'){
   const {mountGrid}=await import('./grid.js')
   d.main.replaceChildren();d.grid=await mountGrid(d.main,bytes,d.ext)
  }else if(d.kind==='word'||d.kind==='slides'){
   await quickOffice(d,bytes)
  }else if(d.kind==='text'){
   let text
   if(bytes[0]===255&&bytes[1]===254||bytes[0]===254&&bytes[1]===255){
    text=new TextDecoder(bytes[0]===255?'utf-16le':'utf-16be').decode(bytes);d.otherEncoding=true
   }else{
    try{text=new TextDecoder('utf8',{fatal:true}).decode(bytes)}
    catch{text=new TextDecoder('gb18030').decode(bytes);d.otherEncoding=true}
   }
   d.eol=text.includes('\r\n')?'\r\n':'\n'
   if(['md','markdown'].includes(d.ext)){
    d.marked=(await import('marked')).marked;d.purify=(await import('dompurify')).default
   }
   initText(d,text)
  }else if(d.kind==='image'){
   d.src=URL.createObjectURL(new Blob([bytes],{type:'image/'+(d.ext==='jpg'?'jpeg':d.ext)}))
   d.img=node('img');d.img.src=d.src;await d.img.decode()
   d.main.replaceChildren(node('div','viewport imageview',d.img))
  }else await loadPdf(d,bytes)
  if(!docs.has(d.id)){releaseMode(d);return}
  d.ready=true
  if(d.img)zoom(d,d.img.naturalWidth>d.main.clientWidth-44||d.img.naturalHeight>d.main.clientHeight-44?'page-fit':100)
  tools(d);remember(d)
  if(d.intent==='export')exportPdf(d)
  if(d.intent==='textEdit'&&d.kind==='text')toggleEditing(d)
  d.intent=''
 }catch(e){
  if(!docs.has(d.id)||e.name==='AbortError')return
  const message=/[\u4e00-\u9fa5]/.test(e.message)?e.message:'文件可能已损坏、被加密或与扩展名不符。'
  if(canQuick(d)&&!['csv','tsv'].includes(d.ext)&&!d.noQuick){
   d.noQuick=true
   if(!office)return failedLayout(d,message)
   d.main.replaceChildren(node('div','message',icon(Layers,32),'正在尝试打印版式…'))
   return layout(d)
  }
  error(d,message)
 }
}
let printing=false
async function printDoc(d){
 if(!d.ready||printing)return
 if(d.embedded)return editors.post(d,'print')
 if((d.fast||d.grid)&&(!office||['csv','tsv'].includes(d.ext)))return editors.start(d,{printOnReady:true})
 if(d.busy||d.switching)return notify('正在转换，请稍候再试。')
 if(d.fast||d.grid){d.printAfter=true;layout(d);return}
 const hold=$('#print'),urls=[]
 let cancelled=false,box
 try{
  printing=true;hold.replaceChildren()
  if(d.pdf){
   box=dialog('准备打印')
   const status=node('p')
   box.append(status,btn(null,'取消',()=>box.close(),'subtle'));box.onclose=()=>{cancelled=true};box.showModal()
   for(let i=1;i<=d.pdf.numPages;i++){
    if(cancelled)return
    status.textContent='第 '+i+' / '+d.pdf.numPages+' 页'
    let page=await d.pdf.getPage(i)
    const v=page.getViewport({scale:1})
    const vp=page.getViewport({scale:Math.min(2,Math.sqrt(4000000/(v.width*v.height))),rotation:(page.rotate+d.viewer.pagesRotation)%360})
    const c=node('canvas');c.width=Math.ceil(vp.width);c.height=Math.ceil(vp.height)
    await page.render({canvasContext:c.getContext('2d'),viewport:vp,intent:'print'}).promise
    const blob=await new Promise(resolve=>c.toBlob(resolve,'image/jpeg',.94))
    c.width=c.height=0
    const im=node('img');im.src=URL.createObjectURL(blob);urls.push(im.src);hold.append(im)
    await im.decode()
   }
   if(cancelled)return
   box.close()
  }else if(d.img){const img=node('img');img.src=d.src;hold.append(img);await img.decode()}
  else {renderText(d);hold.append(d.article.cloneNode(true))}
  window.print()
 }catch(e){console.error(e);notify('未能生成打印内容。')}
 finally{
  box?.close();printing=false
  setTimeout(()=>{for(const u of urls)URL.revokeObjectURL(u);if(!printing)hold.replaceChildren()},800)
 }
}
native?.addEventListener('message',({data:m})=>{
 const d=docs.get(m.id)
 if(['editReady','editError','editorReady','editorSaved'].includes(m.action))return editors.nativeEvent(m)
 switch(m.action){
  case 'ready':installed=m.office;reportOffice();applyTheme();break
  case 'opened':attach(m);break
  case 'focus':if(d){activate(d);if(m.intent==='export'){if(d.ready||d.embedded?.ready)exportPdf(d);else d.intent='export'}}break
  case 'load':if(d){if(d.intent==='edit'){d.owned=true;editors.start(d)}else load(d)}break
  case 'layout':if(d)openLayout(d);break
  case 'layoutError':if(d)failedLayout(d,m.message);break
  case 'toast':notify(m.message);break
  case 'error':if(d)error(d,m.message);break
  case 'changed':if(d)changed(d,m);break
  case 'exporting':if(d){d.busy=m.busy;tools(d)}break
  case 'pdfReady':pdfWriter.next(m.offset);break
  case 'pdfSaved':pdfWriter.finish(m.saved);break
  case 'textSaved':afterTextSave(m);break
  case 'beforeQuit':{
   if(current?.embedded?.fullscreen){editors.visible(current,false);break}
   if(current?.fast?.presenting){current.fast.stopPresent();break}
   if(pdfWriter.busy||Array.from(docs.values()).some(d=>d.saving)){notify('保存完成后即可退出。');break}
   const leave=()=>{docs.forEach(d=>rememberPage(d,true));send('quit')}
   const dirty=Array.from(docs.values()).filter(d=>d.dirty)
   if(dirty.length){
    const box=dialog('有 '+dirty.length+' 个文件未保存')
    box.append(node('p','',dirty.slice(0,5).map(d=>d.name).join('、')+(dirty.length>5?' 等文件':'')+' 的更改将在退出后丢失。'),
     node('div','row end',btn(null,'放弃并退出',()=>{box.close();leave()},'subtle danger'),
      btn(null,'返回检查',()=>{box.close();activate(dirty[0])},'primary')))
    box.showModal()
   }
   else leave()
   break
  }
 }
})
window.onkeydown=e=>{
 if(document.querySelector('dialog[open]')||e.isComposing)return
 const d=current,k=e.key.toLowerCase(),ctrl=e.ctrlKey||e.metaKey
 if(k===' '&&e.target.closest('button'))return
 if(ctrl){
  if(k==='o')pick()
  else if(k==='n')newText()
  else if(k==='k'||(!d&&k==='f')){go('home');$('#query').focus();$('#query').select()}
  else if(k==='w'&&d)close(d)
  else if(k==='s'&&d?.embedded)editors.saveDoc(d,e.shiftKey)
  else if(k==='p'&&d?.embedded)editors.post(d,'print')
  else if(k==='f'&&d)findbar(d)
  else if(k==='h'&&d?.ready&&d.kind==='text'&&!d.saving)openEditorFind(d,true)
  else if(k==='p'&&d)printDoc(d)
  else if(k==='s'&&d?.ready&&d.kind==='text')saveText(d,e.shiftKey)
  else if(['=','+','-','0'].includes(k)&&d)zoom(d,k==='0'?100:d.zoom+(k==='-'?-10:10))
  else if(k==='tab'&&docs.size){const arr=[null,...docs.values()];activate(arr[(arr.indexOf(d)+(e.shiftKey?-1:1)+arr.length)%arr.length])}
  else return
 }else if(k==='f5'&&d?.fast?.present)present(d,e.shiftKey)
 else if(k==='escape'&&d?.sourceFind&&!d.sourceFind.box.hidden)d.sourceFind.exit()
 else if(k==='escape'&&d?.find&&!d.find.hidden)endFind(d)
 else if(d?.fast?.pages&&!e.target.matches('input,textarea')){
  if(['arrowright','pagedown'].includes(k))d.jump(d.fastPage+1)
  else if(['arrowleft','pageup'].includes(k))d.jump(d.fastPage-1)
  else if(k==='home')d.jump(1)
  else if(k==='end')d.jump(d.fast.pages)
  else if(['arrowdown','arrowup',' '].includes(k))d.viewport.scrollBy(0,k===' '?d.main.clientHeight*.8:k==='arrowdown'?80:-80)
  else return
 }else if(d?.pdf&&!e.target.matches('input,textarea')){
  if(['arrowright','pagedown'].includes(k))d.viewer.nextPage()
  else if(['arrowleft','pageup'].includes(k))d.viewer.previousPage()
  else if(k==='home')d.viewer.currentPageNumber=1
  else if(k==='end')d.viewer.currentPageNumber=d.pdf.numPages
  else if(['arrowdown','arrowup',' '].includes(k))d.viewer.container.scrollBy(0,k===' '?d.main.clientHeight*.8:k==='arrowdown'?80:-80)
  else return
 }else return
 e.preventDefault()
}
window.addEventListener('wheel',e=>{
 if(e.ctrlKey&&current&&!current.embedded&&!document.querySelector('dialog[open]')){
  e.preventDefault();zoom(current,current.zoom+(e.deltaY>0?-10:10))
 }
},{passive:false})
let dragTimer
window.addEventListener('dragover',e=>{
 if(document.querySelector('dialog[open]')||!e.dataTransfer.types.includes('Files'))return
 e.preventDefault();$('#drag').hidden=false;clearTimeout(dragTimer);dragTimer=setTimeout(()=>$('#drag').hidden=true,200)
})
window.addEventListener('drop',e=>{
 if(document.querySelector('dialog[open]'))return
 e.preventDefault();$('#drag').hidden=true
 const files=[...e.dataTransfer.files];if(files.length)native?.postMessageWithAdditionalObjects({cmd:'drop'},files)
})
applyTheme()
drawTabs()
listFiles()
send('ready')
