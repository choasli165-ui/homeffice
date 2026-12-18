import {createElement, House, History, Star, FileOutput, Files, Scissors, RotateCw, Settings2, CircleHelp, Search, FolderOpen, LayoutGrid, List, ChevronLeft, ChevronRight, ChevronDown, ChevronUp, X, Trash2, Plus, LoaderCircle, FileWarning, RefreshCw, Minus, Maximize, MoveHorizontal, Printer, Pencil, Copy, Save, PanelLeft, Download, Folder, Layers, Clock3, Eye, ExternalLink, Ellipsis, Sun, Moon, Monitor, Upload, ArrowUp, ArrowDown, Check, FileSearch} from 'lucide'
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
const docs=new Map(), key=p=>p?.toLowerCase(), rec=()=>JSON.parse(localStorage.suyeRecords||'[]')
const config=(name)=>localStorage[name]!=='off'
let current=null,view='home',office=null,saveComplete,untitled=0
const stars=p=>!!p&&rec().some(x=>key(p)===key(x.path)&&x.star)
function record(list){
 let n=0
 localStorage.suyeRecords=JSON.stringify(list.filter(x=>x.star||x.time&&++n<=100));listFiles()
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
 document.querySelectorAll('#tabs .theme-btn').forEach(b=>b.replaceWith(themeButton()))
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
 state.classList.toggle('unavailable',!office)
 state.replaceChildren(node('span','dot'),node('div','',node('strong','',office?'LibreOffice 已就绪':'未检测到 LibreOffice'),node('span','',office?'可编辑、可核对打印版式':'可使用内置预览')))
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
 for(const [name,text] of [['remember','保留最近打开的文件记录'],['resume','再次打开时回到上次阅读的页码'],['quick','优先使用内置 Word 和演示快速预览']]){
  const t=node('input');t.type='checkbox';t.checked=config(name);t.onchange=()=>{localStorage[name]=t.checked?'on':'off'}
  b.append(node('label','row',t,text))
 }
 b.append(node('p','','记录保存在这台电脑上。清空记录不会删除文件或取消收藏。'),btn(Trash2,'清空最近记录',()=>confirmAction('清空最近记录','将清除文件打开历史和阅读进度。','清空记录',()=>{record(rec().filter(x=>x.star).map(x=>({...x,time:0,page:1})));b.close();notify('已清空最近记录')}),'subtle danger'),node('h4','','本机组件'),node('p','',office?'已检测到 LibreOffice，可切换至打印版式或编辑原件。':'未检测到 LibreOffice，仍可快速阅读 DOCX、PPTX、表格与 PDF。'))
 b.showModal()
}
function help(){
 const b=dialog('素页办公 1.1')
 b.append(node('p','','直接拖入文件或使用「打开文件」。支持 PDF、DOC / DOCX、XLS / XLSX、PPT / PPTX、ODF、RTF、CSV、图片、TXT 与 Markdown。'),node('p','','新建和编辑办公文档会打开 LibreOffice 窗口。需要分享给 Office 用户时，在编辑窗口中另存为 DOCX、XLSX 或 PPTX。保存后回到此处刷新预览。点击左侧缩略图可跳页，在「更多操作」中可以打开原文件所在目录。'),node('p','','点击「转为 PDF」保存打印版式。表格预览显示已保存的值，需计算公式、查看图表或打印表格时请点「编辑」。'))
 for(const [a,k] of [['打开文件','Ctrl + O'],['新建文本','Ctrl + N'],['搜索文件','Ctrl + K'],['查找内容','Ctrl + F'],['保存文本 / 另存为','Ctrl + S / Ctrl + Shift + S'],['打印文档','Ctrl + P'],['关闭标签','Ctrl + W']])b.append(node('div','row',a,node('kbd','',k)))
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
const nav=[['home',House,'工作台'],['recent',Clock3,'最近打开'],['stars',Star,'我的收藏']]
const pick=(kind='',intent='')=>send('open',kind,'',{intent})
$('#symbol').append(icon(Layers,20))
$('#upload').append(icon(Upload,22))
for(const [k,ico,title] of nav){
 const action=btn(ico,title,()=>go(k),'','',18)
 if(k!=='home')action.append(node('span','count'))
 $('#mainnav').append(action)
}
for(const [mode,ico,label] of [['export',FileOutput,'转为 PDF'],['merge',Files,'合并'],['extract',Scissors,'提取页面'],['rotate',RotateCw,'旋转页面']]){
 const b=btn(null,'',()=>mode==='export'?exportChoice():pdfTools(mode),'action',mode==='merge'?'合并 PDF':label)
 b.append(node('span','tool-icon',icon(ico,18)),label)
 $('#toolnav').append(b)
}
function exportChoice(){
 const b=dialog('文档转 PDF')
 b.append(node('p','','选择一种文档，在预览完成后指定 PDF 的保存位置。'))
 for(const kind of ['word','sheet','slides']){
  const action=btn(null,formats[kind][1]+' 文件',()=>{b.close();pick(kind,'export')},'subtle')
  action.prepend(fileIcon(kind,20));b.append(node('div','row',action))
 }
 b.showModal()
}
$('#footnav').append(btn(CircleHelp,'使用帮助',help,''),btn(Settings2,'偏好设置',settings,''))
$('#lens').append(icon(Search,17))
$('#pick').append(icon(FolderOpen,19),'选择文件',node('kbd','','Ctrl O'))
$('#openTop').prepend(icon(FolderOpen,17))
$('#pick').onclick=$('#openTop').onclick=()=>pick()
for(const k of ['word','sheet','slides','text']){
 const b=btn(null,'',()=>k==='text'?newText():launch(k),'action',k==='text'?'新建纯文本或 Markdown 文档':'在 LibreOffice 中新建'+formats[k][0])
 b.append(fileIcon(k,30),formats[k][0])
 $('#newgroup').append(b)
}
function launch(kind,d){
 if(!office)return notify('此功能需要安装 LibreOffice。')
 send(d?'edit':'new',kind,d?.id);notify('正在打开 LibreOffice 编辑窗口…')
}
let filter='all',sortBy='time',ascending=false
function go(v,clear=true){
 view=v
 if(clear){$('#query').value='';filter='all'}
 activate(null);$('main').scrollTop=0
}
const fmtSize=n=>n<1024?n+' B':n<1048576?Math.round(n/1024)+' KB':(n/1048576).toFixed(1)+' MB'
function when(t){
 if(!t)return '—'
 const now=new Date(),then=new Date(t)
 const zero=new Date(now.getFullYear(),now.getMonth(),now.getDate())
 const yesterday=new Date(zero);yesterday.setDate(zero.getDate()-1)
 const stamp=then.toLocaleTimeString('zh-CN',{hour:'2-digit',minute:'2-digit',hour12:false})
 if(then>=zero)return '今天 '+stamp
 if(then>=yesterday)return '昨天 '+stamp
 return (then.getFullYear()===now.getFullYear()?'':then.getFullYear()+'年')+(then.getMonth()+1)+'月'+then.getDate()+'日'
}
const groups=[['all','全部'],['pdf','PDF'],['word','文档'],['sheet','表格'],['slides','演示'],['other','其他']]
for(const [type,label] of groups){
 const b=btn(null,label,()=>{filter=type;listFiles()},'filter')
 b.value=type;$('#filters').append(b)
}
function listFiles(){
 const grid=localStorage.layout==='grid',q=$('#query').value.trim().toLowerCase().replaceAll('/','\\')
 const home=view==='home'&&!q,records=rec()
 $('#start').hidden=!home;$('#openTop').hidden=home
 $('#caption').textContent=nav.find(x=>x[0]===view)[2]
 const counts=[0,records.filter(r=>r.time).length,records.filter(r=>r.star).length]
 Array.from($('#mainnav').children).forEach((b,i)=>{
  const active=view===nav[i][0]
  b.classList.toggle('active',active)
  if(active)b.setAttribute('aria-current','page');else b.removeAttribute('aria-current')
  if(i)b.lastElementChild.textContent=counts[i]
 })
 let items=records.filter(r=>view==='stars'?r.star:view==='home'&&q||r.time)
  .filter(r=>!q||key(r.path).includes(q)||key(r.name).includes(q))
  .filter(r=>filter==='all'||(filter==='other'?['image','text'].includes(r.kind):r.kind===filter))
 const order=ascending?1:-1
 items.sort((a,b)=>order*(sortBy==='name'?a.name.localeCompare(b.name,'zh-CN',{numeric:true}):(a[sortBy]||0)-(b[sortBy]||0)))
 $('#listTitle').textContent=q?'搜索结果 ('+items.length+')':home?'最近打开':view==='stars'?'收藏文件':'全部记录'
 for(const b of $('#filters').children)b.setAttribute('aria-pressed',String(b.value===filter))
 const f=$('#files'),b=$('#listbuttons');b.replaceChildren();f.replaceChildren()
 if(home&&counts[1]){
  b.append(btn(null,'查看全部',()=>go('recent',false),'smallbtn allfiles'))
  items=items.slice(0,6)
 }
 const layout=k=>{localStorage.layout=k;listFiles()}
 const switcher=node('div','switcher')
 for(const [v,label,ico] of [['list','列表视图',List],['grid','网格视图',LayoutGrid]]){
  const control=ib(ico,label,()=>layout(v),grid===(v==='grid'))
  control.setAttribute('aria-pressed',String(grid===(v==='grid')))
  switcher.append(control)
 }
 if(counts[1]||counts[2])b.append(switcher)
 f.className=grid&&items.length?'tiles':''
 if(!items.length){
  const filtered=q||filter!=='all'
  const e=node('div','empty',node('div','empty-art',icon(filtered?FileSearch:view==='stars'?Star:History,28)))
  e.append(node('strong','',filtered?'没有匹配的文件':view==='stars'?'还没有收藏文件':'暂无最近打开的文件'))
  if(filtered)e.append(btn(null,'清除搜索和筛选',()=>{$('#query').value='';filter='all';listFiles()},'smallbtn'))
  else e.append(node('small','',view==='stars'?'点击文件旁的星标，即可在这里找到它':config('remember')?'打开过的文件会显示在这里，方便下次继续阅读':'已在偏好设置中关闭文件记录'))
  f.append(e);return
 }
 if(!grid){
  const heads=node('div','colnames')
  for(const [col,name] of [['name','名称'],['size','大小'],['time','上次打开']]){
   const button=btn(null,name,()=>{
    ascending=col===sortBy?!ascending:col==='name'
    sortBy=col;listFiles()
   },'sort','按'+name+'排序')
   if(sortBy===col)button.append(icon(ascending?ArrowUp:ArrowDown,13))
   heads.append(button)
  }
  f.append(heads)
 }
 for(const r of items){
  const open=()=>send('recent',r.path),entry=node('div',grid?'tile':'fileline')
  const main=btn(null,'',open,'row',r.path)
  const dir=r.path.slice(0,r.path.lastIndexOf('\\'))||r.path
  main.append(fileIcon(r.kind),node('div','meta',node('strong','',r.name),node('small','',grid?fmtSize(r.size)+'  ·  '+when(r.time):dir)))
  const actions=node('div','file-actions',ib(Star,r.star?'取消收藏':'添加收藏',()=>toggle(r)))
  actions.firstChild.classList.toggle('lit',!!r.star)
  if(view!=='stars'&&r.time)actions.append(ib(X,'从最近记录移除，保留原文件',()=>record(rec().map(x=>x.path===r.path?{...x,time:0,page:1}:x))))
  entry.append(main)
  if(!grid){
   const date=node('span','last-open',when(r.time))
   if(r.time)date.title=new Date(r.time).toLocaleString('zh-CN')
   entry.append(node('span','',fmtSize(r.size)),date)
  }
  entry.append(actions)
  entry.onclick=e=>{if(!e.target.closest('button'))open()}
  f.append(entry)
 }
}
$('#query').oninput=listFiles
$('#query').onkeydown=e=>{
 if(e.key==='Escape'){$('#query').value='';filter='all';listFiles()}
 if(e.key==='Enter'&&!e.isComposing)$('#files button.row')?.click()
}
window.addEventListener('storage',e=>{
 if(e.key==='theme')applyTheme()
 if(e.key==='suyeRecords'||e.key==='layout'){listFiles();if(current)tools(current)}
})
systemDark.addEventListener('change',()=>applyTheme())
async function pdfTools(mode,d){
 try {
  const {showPdfTools}=await import('./pdfTools.js')
  const initial=d?{name:d.name,bytes:await read(d)}:null
  showPdfTools({mode,initial,notify,save:async(bytes,suggested)=>{
   if(saveComplete)return false
   const done=new Promise(resolve=>saveComplete=resolve)
   send('startPdf')
   for(let i=0;i<bytes.length;i+=196608){
    const chunk=bytes.subarray(i,i+196608)
    let raw=''
    for(let j=0;j<chunk.length;j+=16384)raw+=String.fromCharCode(...chunk.subarray(j,j+16384))
    send('chunk',btoa(raw))
    if(i%3145728===0)await new Promise(r=>setTimeout(r,0))
   }
   send('endPdf',suggested,d?.id);return done
  }})
 }catch(e){notify('无法载入 PDF，请重新打开文件。')}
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
 const tabs=$('#tabs');tabs.hidden=!docs.size
 let row=node('div','tabrow')
 tabs.replaceChildren(btn(House,'工作台',()=>go('home'),'tab home'+(!current?' current':'')),row,ib(Plus,'打开文件  Ctrl+O',()=>pick()))
 row.onwheel=e=>{row.scrollLeft+=e.deltaY}
 const choose=ib(ChevronDown,'所有已打开的文件',e=>openMenu(e.currentTarget,[...docs.values()].map(d=>[d===current?Check:null,d.name,()=>activate(d),d.path])))
 choose.classList.add('choose-tab');choose.hidden=docs.size<2
 tabs.append(choose,themeButton())
 for(const d of docs.values()){
  const t=node('div','tab'+(current===d?' current':''))
  const b=btn(null,'',()=>activate(d),'',d.path||d.name)
  b.append(fileIcon(d.kind,18),node('span','ellipsis',(d.dirty?'● ':'')+d.name))
  t.append(b,ib(X,'关闭标签页',()=>close(d)))
  t.onauxclick=e=>{if(e.button===1)close(d)}
  row.append(t)
 }
 row.querySelector('.current')?.scrollIntoView({block:'nearest',inline:'nearest'})
}
function activate(d){
 if(current!==d){
  current?.el.classList.remove('live')
  current?.el.setAttribute('inert','')
  current=d
 }
 $('#home').hidden=!!d
 d?.el.classList.add('live');d?.el.removeAttribute('inert')
 drawTabs();send('title',d?.name)
 if(d?.pdf)d.viewer.update()
 d?.rail?.refresh()
 if(d?.article&&d.find&&!d.find.hidden)runSearch(d,0)
 if(d?.editor&&!d.editor.hidden)d.editor.focus()
 if(!d)listFiles()
}
function close(d,force=false){
 if(!docs.has(d.id))return
 if(d.dirty&&!force)return confirmAction('放弃未保存的更改？',d.name+' 的更改尚未保存。取消后可按 Ctrl + S 保存。','放弃更改',()=>close(d,true))
 if(d.pdf||d.fastPage)rememberPage(d)
 docs.delete(d.id);d.aborter.abort();releaseMode(d)
 if(d.src)URL.revokeObjectURL(d.src)
 d.el.remove()
 if(d.path)send('close','',d.id)
 if(current===d)activate(Array.from(docs.values()).at(-1)||null)
 else drawTabs()
}
function attach(d){
 d.aborter=new AbortController()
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
 const reload=()=>{close(d,true);send('recent',d.path,'',{intent})}
 if(d.dirty)return confirmAction('重新载入文件？','将放弃未保存的文本更改。','重新载入',reload)
 reload()
}
function changed(d){
 d.stale=true
 d.el.querySelector('.stale:not(.mismatch)')?.remove()
 d.reading.before(node('div','stale','原文件已在其他窗口中更改。',btn(RefreshCw,'刷新预览',()=>refresh(d))))
}
function exportPdf(d){
 if(d.stale)return refresh(d,'export')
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
 const pages=d.fast.root.querySelectorAll('.docx-wrapper>section.docx')
 const w=pages[currentPage(d)-1]?.offsetWidth||pages[0]?.offsetWidth
 if(!w)return
 const scale=Math.floor(100*(d.viewport.clientWidth-10)/(w+40))
 d.fitWidth=widthOnly
 zoom(d,widthOnly?scale:Math.min(100,scale),true)
}
function tools(d){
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
  if(d.kind!=='image'){
   const open=!!d.find&&!d.find.hidden
   d.findBtn=ib(Search,'查找内容  Ctrl+F',()=>d.find&&!d.find.hidden?endFind(d):findbar(d),open)
   d.findBtn.setAttribute('aria-pressed',String(open));b.append(d.findBtn)
  }
  if(d.path){
   const lit=stars(d.path),star=ib(Star,lit?'取消收藏':'添加到收藏',()=>toggle(d))
   star.classList.toggle('lit',lit);star.setAttribute('aria-pressed',String(lit));b.append(star)
  }
  if(!d.grid||!['csv','tsv'].includes(d.ext))b.append(ib(Printer,'打印  Ctrl+P',()=>printDoc(d)))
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
   if(canQuick(d)&&!d.noQuick){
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
  b.append(btn(Pencil,'编辑',()=>launch('',d),'primary','用 LibreOffice 编辑原文件',16))
 }else if(d.kind==='text'&&d.ready){
  b.append(btn(d.editing?Eye:Pencil,d.editing?'预览':'编辑',()=>toggleEditing(d),'subtle'))
  if(d.editing||d.dirty)b.append(ib(FileOutput,'另存为  Ctrl+Shift+S',()=>saveText(d,true)),btn(Save,'保存',()=>saveText(d),'primary','以 UTF-8 保存  Ctrl+S'))
 }
 syncRail(d);showStatus(d)
}
function zoom(d,value,fit=false){
 if(!d?.ready)return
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
function findbar(d){
 if(!d?.ready||d.kind==='image')return
 if(d.editing)toggleEditing(d)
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
function rememberPage(d){
 if(!d.path||(!d.viewer&&!d.fastPage)||!config('resume')||!config('remember'))return
 const list=rec(),r=list.find(x=>x.path===d.path)
 if(r){r.page=d.viewer?.currentPageNumber||d.fastPage;localStorage.suyeRecords=JSON.stringify(list)}
}
async function loadPdf(d,bytes){
 const pdf=await import('/pdf.js')
 const {PDFViewer,PDFLinkService,PDFFindController,EventBus}=await import('/pdf_viewer.js')
 if(!docs.has(d.id))return
 pdf.GlobalWorkerOptions.workerSrc='/pdf.worker.js'
 const opts={data:bytes,cMapUrl:'/cmaps/',cMapPacked:true,standardFontDataUrl:'/standard_fonts/',wasmUrl:'/wasm/',iccUrl:'/iccs/',isEvalSupported:false}
 const task=d.task=pdf.getDocument(opts)
 task.onPassword=(apply,reason)=>{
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
 const viewer=d.viewer=new PDFViewer({container,eventBus:bus,linkService:links,findController:finder,imageResourcesPath:'/images/',enableAutoLinking:false,annotationMode:pdf.AnnotationMode.ENABLE,abortSignal:d.aborter.signal})
 links.setViewer(viewer);links.setDocument(doc)
 bus.on('pagechanging',({pageNumber})=>{syncPage(d,pageNumber);rememberPage(d)})
 bus.on('scalechanging',({scale})=>{d.zoom=Math.round(scale*100);if(d.zoomLabel)d.zoomLabel.textContent=d.zoom+'%'})
 bus.on('updatefindmatchescount',e=>showCount(d,e.matchesCount))
 bus.on('updatefindcontrolstate',e=>showCount(d,e.matchesCount))
 await new Promise((resolve,reject)=>{
  bus.on('pagesinit',()=>{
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
 d.saving=true
 const text=d.editor.value.replace(/\n/g,d.eol||'\r\n')
 send('textSave',as?'as':'',d.id,{key:d.id,text})
}
function afterTextSave(m){
 const d=docs.get(m.key);if(!d)return
 d.saving=false
 if(!m.saved)return
 notify('文本已保存')
 d.dirty=false
 if(key(d.path)!==key(m.path)){
  close(d,true);send('recent',m.path,'',{intent:'textEdit'})
 }else{
  d.original=d.editor.value;d.size=m.size;d.otherEncoding=false;d.stale=false
  d.el.querySelector('.stale')?.remove()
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
 endFind(d);d.find?.remove()
 d.rail?.dispose();d.rail=null;d.railEl.hidden=true
 d.fast?.dispose();d.grid?.dispose();d.resize?.disconnect()
 d.manualZoom=false;d.fitWidth=false
 if(d.viewer)d.viewer.setDocument(null)
 d.task?.destroy().catch(()=>{})
 for(const k of ['find','fast','fastPage','grid','resize','pdf','viewer','bus','pageInput','task','article','viewport','lastQuery','matches','counter','query','jump','zoomLabel'])delete d[k]
 d.zoom=100;d.ready=d.error=false
}
function layout(d){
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
 d.switching=false
 try{
  const bytes=await read(d,true)
  if(!docs.has(d.id))return
  releaseMode(d)
  await loadPdf(d,bytes)
  if(!docs.has(d.id))return
  d.ready=true;tools(d);remember(d)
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
  const word=d.fast=await mountWord(container,bytes,d.ext)
  d.article=word.root
  const pages=[...word.root.querySelectorAll('.docx-wrapper>section.docx')]
  word.go=n=>{const target=pages[n-1];if(target)container.scrollTop+=target.getBoundingClientRect().top-container.getBoundingClientRect().top-16}
  let ticking=false
  container.onscroll=()=>{if(!ticking){ticking=true;requestAnimationFrame(()=>{
   ticking=false
   if(d.fast!==word)return
   const y=container.getBoundingClientRect().top+container.clientHeight*.42
   const i=pages.findIndex(x=>x.getBoundingClientRect().bottom>=y)
   if(i>=0&&d.fastPage!==i+1)onPage(i+1)
  })}}
  d.resize=new ResizeObserver(()=>{if(d.ready&&!d.manualZoom&&d.viewport?.clientWidth)fitWord(d,d.fitWidth)})
  d.resize.observe(container)
 }else{
  const {mountSlides}=await import('./slides.js')
  d.fast=await mountSlides(container,bytes,['pptx','pptm','ppsx'].includes(d.ext)?d.ext:'pptx')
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
  if(!docs.has(d.id))return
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
 if(d.grid&&['csv','tsv'].includes(d.ext))return notify('请点击「编辑」，在 LibreOffice 的文件菜单中设置打印区域并打印。')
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
 switch(m.action){
  case 'ready':office=m.office;reportOffice();applyTheme();break
  case 'opened':attach(m);break
  case 'focus':if(d){activate(d);if(m.intent==='export'){if(d.ready)exportPdf(d);else d.intent='export'}}break
  case 'load':if(d)load(d);break
  case 'layout':if(d)openLayout(d);break
  case 'layoutError':if(d)failedLayout(d,m.message);break
  case 'toast':notify(m.message);break
  case 'error':if(d)error(d,m.message);break
  case 'changed':if(d)changed(d);break
  case 'exporting':if(d){d.busy=m.busy;tools(d)}break
  case 'pdfSaved':saveComplete?.(m.saved);saveComplete=null;break
  case 'textSaved':afterTextSave(m);break
  case 'beforeQuit':{
   const leave=()=>{docs.forEach(d=>rememberPage(d));send('quit')}
   if(Array.from(docs.values()).some(d=>d.dirty))confirmAction('退出素页办公？','有未保存的文本更改。退出后这些更改将丢失。','放弃更改并退出',leave)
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
  else if(k==='f'&&d)findbar(d)
  else if(k==='p'&&d)printDoc(d)
  else if(k==='s'&&d?.ready&&d.kind==='text')saveText(d,e.shiftKey)
  else if(['=','+','-','0'].includes(k)&&d)zoom(d,k==='0'?100:d.zoom+(k==='-'?-10:10))
  else if(k==='tab'&&docs.size){const arr=[null,...docs.values()];activate(arr[(arr.indexOf(d)+(e.shiftKey?-1:1)+arr.length)%arr.length])}
  else return
 }else if(k==='escape'&&d?.find&&!d.find.hidden)endFind(d)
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
 if(e.ctrlKey&&current&&!document.querySelector('dialog[open]')){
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
listFiles()
send('ready')
