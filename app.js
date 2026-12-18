import {createElement, House, History, Star, FileOutput, Files, Scissors, RotateCw, Settings2, CircleHelp, Search, FolderOpen, LayoutGrid, List, ChevronLeft, ChevronRight, ChevronDown, ChevronUp, ArrowRight, X, Trash2, Plus, FileText, LoaderCircle, FileWarning, RefreshCw, ZoomIn, ZoomOut, Minus, Maximize, MoveHorizontal, Printer, Pencil, Bookmark, Copy, Save, PanelLeft, FileDown, Folder, Layers, ScanLine, Check, Clock3, FilePenLine, Eye, Info, FilePlus2, Keyboard, FileStack, ExternalLink} from 'lucide'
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
let current=null,view='home',office=true,saveComplete,untitled=0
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
function settings(){
 const b=dialog('偏好设置')
 for(const [name,text] of [['remember','保留最近打开的文件记录'],['resume','再次打开时回到上次阅读的页码'],['quick','优先使用内置 Word 和演示快速预览']]){
  const t=node('input');t.type='checkbox';t.checked=config(name);t.onchange=()=>{localStorage[name]=t.checked?'on':'off'}
  b.append(node('label','row',t,text))
 }
 b.append(node('p','','记录保存在这台电脑上。清空记录不会删除文件或取消收藏。'),btn(Trash2,'清空最近记录',()=>confirmAction('清空最近记录','将清除文件打开历史和阅读进度。','清空记录',()=>{record(rec().filter(x=>x.star).map(x=>({...x,time:0,page:1})));b.close();notify('已清空最近记录')}),'subtle danger'),node('h4','','本机组件'),node('p','',office?'已检测到 LibreOffice，可切换至打印版式或编辑原件。':'未检测到 LibreOffice，仍可快速阅读 DOCX、PPTX、表格与 PDF。'))
 b.showModal()
}
function help(){
 const b=dialog('素页办公 1.0')
 b.append(node('p','','直接拖入文件或使用「打开文件」。支持 PDF、DOC / DOCX、XLS / XLSX、PPT / PPTX、ODF、RTF、CSV、图片、TXT 与 Markdown。'),node('p','','新建和编辑办公文档会打开 LibreOffice 窗口。需要分享给 Office 用户时，在编辑窗口中另存为 DOCX、XLSX 或 PPTX。保存后回到此处刷新预览。'),node('p','','用「文档转 PDF」保存打印版式。表格预览显示已保存的值，需计算公式、查看图表或打印表格时请点「编辑」。'))
 for(const [a,k] of [['打开文件','Ctrl + O'],['新建文本','Ctrl + N'],['搜索文件','Ctrl + K'],['查找内容','Ctrl + F'],['保存文本 / 另存为','Ctrl + S / Ctrl + Shift + S'],['打印文档','Ctrl + P'],['关闭标签','Ctrl + W']])b.append(node('div','row',a,node('kbd','',k)))
 b.showModal()
}
const formats={word:['新建文档','Word','#387ee0','W'],sheet:['新建表格','Excel','#20a070','X'],slides:['新建演示','PowerPoint','#ec713a','P'],text:['新建文本','TXT / MD','#7b70cf','T'],pdf:['','PDF','#eb5753','PDF'],image:['','图片','#3998ad','IMG']}
function fileIcon(kind,size=39){
 const [,,c,t]=formats[kind]
 const n=node('span')
 n.innerHTML='<svg class="papericon" width="'+size+'" height="'+size*1.11+'" viewBox="0 0 44 49" xmlns="http://www.w3.org/2000/svg"><path d="M9 6Q9 1 14 1H31L42 12V43Q42 48 37 48H14Q9 48 9 43Z" fill="'+c+'" opacity=".15"/><path d="M31 1V9Q31 12 34 12H42L31 1" fill="'+c+'" opacity=".52"/><path d="M22 21H36M22 28H36M22 35H36" stroke="'+c+'" opacity=".55" stroke-width="2.7" stroke-linecap="round"/><rect x="1" y="13" width="27" height="27" rx="5" fill="'+c+'"/><text text-anchor="middle" x="14.5" y="'+(t.length>1?30:33)+'" font-family="Segoe UI,Arial" font-size="'+(t.length>1?10:18)+'" font-weight="bold" fill="white">'+t+'</text></svg>'
 return n.firstElementChild
}
const nav=[['home',House,'工作台'],['recent',History,'最近打开'],['stars',Star,'我的收藏']]
const pick=(kind='',intent='')=>send('open',kind,'',{intent})
for(const [k,ico,title] of nav)$('#mainnav').append(btn(ico,title,()=>go(k),'','',19))
for(const [mode,ico,label] of [['export',FileOutput,'文档转 PDF'],['merge',Files,'合并 PDF'],['extract',Scissors,'提取页面'],['rotate',RotateCw,'旋转页面']]){
 $('#toolnav').append(btn(ico,label,()=>mode==='export'?exportChoice():pdfTools(mode),'','',18))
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
 let b=btn(null,'',()=>k==='text'?newText():launch(k),'',k==='text'?'新建纯文本或 Markdown 文档':'在 LibreOffice 中'+formats[k][0])
 b.append(fileIcon(k),node('div','',node('strong','',formats[k][0]),node('small','',formats[k][1])))
 $('#newgroup').append(b)
}
function launch(kind,d){
 if(!office)return notify('此功能需要安装 LibreOffice。')
 send(d?'edit':'new',kind,d?.id);notify('正在打开 LibreOffice 编辑窗口…')
}
function go(v,clear=true){
 view=v;if(clear)$('#query').value=''
 activate(null);listFiles();$('main').scrollTop=0
}
const fmtSize=n=>n<1024?n+' B':n<1048576?(n/1024).toFixed(1)+' KB':(n/1048576).toFixed(1)+' MB'
const timeFmt=new Intl.DateTimeFormat('zh-CN',{month:'2-digit',day:'2-digit',year:'numeric',hour:'2-digit',minute:'2-digit',hour12:false})
function listFiles(){
 let grid=localStorage.layout==='grid', q=$('#query').value.trim().toLowerCase(),home=view==='home'&&!q
 $('#start').hidden=!home;$('#openTop').hidden=home
 $('#caption').textContent=nav.find(x=>x[0]===view)[2]
 Array.from($('#mainnav').children).forEach((b,i)=>b.classList.toggle('active',view===nav[i][0]))
 let items=rec().filter(x=>view==='stars'?x.star:q||x.time).filter(x=>x.name.toLowerCase().includes(q))
 $('#listTitle').textContent=q?'搜索结果 ('+items.length+')':home?'最近打开':view==='stars'?'收藏文件':'全部记录'
 const f=$('#files'),b=$('#listbuttons');b.replaceChildren();f.replaceChildren()
 if(home&&items.length>6){
  b.append(btn(ArrowRight,'查看全部',()=>go('recent'),'smallbtn'),divider());items=items.slice(0,6)
 }
 const layout=k=>{localStorage.layout=k;listFiles()}
 b.append(ib(List,'列表视图',()=>layout('list'),!grid),ib(LayoutGrid,'网格视图',()=>layout('grid'),grid))
 f.className=grid&&items.length?'tiles':''
 if(!items.length){
  const e=node('div','empty')
  e.innerHTML='<svg width="82" height="70" viewBox="0 0 82 70" fill="none"><ellipse cx="41" cy="61" rx="33" ry="5" fill="#eaf1ee"/><rect x="17" y="11" width="37" height="47" rx="6" transform="rotate(-12 35 33)" fill="#e3f1eb" stroke="#bcd6ca"/><rect x="24" y="8" width="37" height="48" rx="5" fill="white" stroke="#bbd5c9" stroke-width="1.6"/><path d="M32 20H52M32 28H49M32 36H44" stroke="#c1dace" stroke-width="3.5" stroke-linecap="round"/><circle cx="58" cy="48" r="14" fill="#ddf1e8" stroke="#81b5a2" stroke-width="1.7"/><path d="M58 40V48L63 51" stroke="#5b9e86" stroke-width="2" stroke-linecap="round"/><path d="M11 9V17M7 13H15M72 20V26M69 23H75" stroke="#a3cebf" stroke-width="2" stroke-linecap="round"/></svg>'
  e.append(q?'没有匹配的文件':view==='stars'?'还没有收藏文件':'暂无最近打开的文件',node('small','',q?'换个关键词试试':view==='stars'?'点击文件旁的星标，即可在这里找到它':config('remember')?'打开过的文件会显示在这里，方便下次继续阅读':'已在偏好设置中关闭文件记录'))
  f.append(e);return
 }
 if(!grid)f.append(node('div','colnames',...['文件名称','大小','上次打开',''].map(t=>node('span','',t))))
 for(const r of items){
  const open=()=>send('recent',r.path),entry=node('div',grid?'tile':'fileline')
  const main=btn(null,'',open,'row',r.path)
  main.append(fileIcon(r.kind,grid?38:30),node('div','meta',node('strong','',r.name),node('small','',grid?fmtSize(r.size)+'  ·  '+r.ext.toUpperCase():r.path.slice(0,r.path.lastIndexOf('\\')))))
  const actions=node('div','file-actions',ib(Star,r.star?'取消收藏':'添加收藏',()=>toggle(r)))
  actions.firstChild.classList.toggle('lit',!!r.star)
  if(view!=='stars')actions.append(ib(X,'从最近记录移除，保留原文件',()=>record(rec().map(x=>x.path===r.path?{...x,time:0,page:1}:x))))
  entry.append(main)
  if(!grid)entry.append(node('span','',fmtSize(r.size)),node('span','',r.time?timeFmt.format(new Date(r.time)):'—'))
  entry.append(actions)
  entry.onclick=e=>{if(!e.target.closest('button'))open()}
  f.append(entry)
 }
}
$('#query').oninput=listFiles
$('#query').onkeydown=e=>{if(e.key==='Escape'){$('#query').value='';listFiles()}if(e.key==='Enter')$('#files button')?.click()}
window.addEventListener('storage',()=>{listFiles();if(current)tools(current)})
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


function drawTabs(){
 const tabs=$('#tabs');tabs.hidden=!docs.size
 let row=node('div','tabrow')
 tabs.replaceChildren(btn(House,'工作台',()=>go('home'),'tab home'+(!current?' current':'')),row,ib(Plus,'打开文件  Ctrl+O',()=>pick()))
 row.onwheel=e=>{row.scrollLeft+=e.deltaY}
 for(const d of docs.values()){
  const t=node('div','tab'+(current===d?' current':''))
  const b=btn(null,'',()=>activate(d),'',d.path||d.name)
  b.append(fileIcon(d.kind,17),node('span','ellipsis',(d.dirty?'● ':'')+d.name))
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
 d.el.append(d.toolbar,d.main)
 if(d.suffix&&d.suffix!==d.ext&&!(d.suffix==='jpeg'&&d.ext==='jpg')){
  d.mismatch=true
  d.main.before(node('div','stale mismatch','已按内容识别为 '+d.ext.toUpperCase()+'，原扩展名为 '+d.suffix.slice(0,14).toUpperCase()+'。',btn(Copy,'另存正确后缀的副本',()=>send('correct','',d.id))))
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
 d.main.before(node('div','stale','原文件已在其他窗口中更改。',btn(RefreshCw,'刷新预览',()=>refresh(d))))
}
function exportPdf(d){
 if(d.stale)return refresh(d,'export')
 if(['word','slides','sheet'].includes(d.kind)&&!['csv','tsv'].includes(d.ext))send('export','',d.id)
 else notify('请打开 Word、Excel 或演示文稿进行转换。')
}
function tools(d){
 const a=node('div','bar'),b=node('div','bar')
 d.toolbar.replaceChildren(a,b)
 if(d.ready&&!d.error){
  if(d.pdf||d.fast?.pages){
   const pages=d.pdf?.numPages||d.fast.pages
   const page=()=>d.viewer?.currentPageNumber||d.fastPage||1
   const jump=n=>{if(n<1||n>pages)return;if(d.pdf)d.viewer.currentPageNumber=n;else{d.fastPage=n;d.fast.go(n);d.pageInput.value=n;rememberPage(d)}}
   d.jump=jump
   d.pageInput=node('input','pagebox');d.pageInput.value=page()
   d.pageInput.setAttribute('aria-label','当前页码')
   d.pageInput.onfocus=()=>d.pageInput.select()
   d.pageInput.onchange=()=>{
    const n=Number(d.pageInput.value)
    if(Number.isInteger(n))jump(n)
    d.pageInput.value=page()
   }
   d.pageInput.onkeydown=e=>{if(e.key==='Enter')d.pageInput.blur()}
   a.append(ib(ChevronLeft,'上一页',()=>jump(page()-1)),d.pageInput,node('span','total',' / '+pages),ib(ChevronRight,'下一页',()=>jump(page()+1)),divider())
  }
  d.zoomLabel=btn(null,d.zoom+'%',()=>zoom(d,100),'pct','实际大小  Ctrl+0')
  a.append(ib(Minus,'缩小  Ctrl+-',()=>zoom(d,d.zoom-10)),d.zoomLabel,ib(Plus,'放大  Ctrl++',()=>zoom(d,d.zoom+10)))
  if(d.pdf||d.img)a.append(ib(Maximize,'适合整页',()=>zoom(d,'page-fit')),ib(MoveHorizontal,'适合宽度',()=>zoom(d,'page-width')))
  if(d.pdf)a.append(ib(RotateCw,'顺时针旋转视图',()=>d.viewer.pagesRotation=(d.viewer.pagesRotation+90)%360))
  if(d.kind!=='image')b.append(ib(Search,'查找内容  Ctrl+F',()=>findbar(d)))
  if(d.path){
   const star=ib(Star,stars(d.path)?'取消收藏':'添加到收藏',()=>toggle(d));star.classList.toggle('lit',stars(d.path));b.append(star)
  }
  if(!d.grid||!['csv','tsv'].includes(d.ext))b.append(ib(Printer,'打印  Ctrl+P',()=>printDoc(d)))
 }
 if(d.path)b.append(ib(Folder,'打开所在文件夹',()=>send('folder','',d.id)),ib(RefreshCw,'刷新文件',()=>refresh(d)))
 if(d.kind!=='image')b.append(divider())
 if(['word','sheet','slides','pdf'].includes(d.kind)){
  if(d.kind==='pdf'&&d.ready)b.append(btn(Layers,'PDF 工具',()=>pdfTools('extract',d),'subtle'))
  else if(d.kind!=='pdf'&&d.ready&&!['csv','tsv'].includes(d.ext)){
   if(canQuick(d)&&!d.noQuick){
    const mode=btn(Layers,d.switching?'加载中…':d.pdf?'快速预览':'打印版式',()=>d.pdf?load(d,true):layout(d),'smallbtn mode',d.pdf?'切换至内置预览':'通过 LibreOffice 核对分页、图表和排版')
    mode.disabled=d.switching||d.busy;b.append(mode)
   }
   const out=btn(FileDown,d.busy?'转换中…':'导出 PDF',()=>exportPdf(d),'subtle')
   out.disabled=!!(d.busy||d.switching);b.append(out)
  }
  b.append(ib(ExternalLink,'选择其他应用打开原件',()=>send('alternate','',d.id)),btn(Pencil,'编辑',()=>launch('',d),'primary','用 LibreOffice 编辑原文件'))
 }else if(d.kind==='text'&&d.ready){
  b.append(btn(d.editing?Eye:Pencil,d.editing?'预览':'编辑',()=>toggleEditing(d),'subtle'))
  if(d.editing||d.dirty)b.append(ib(FileOutput,'另存为  Ctrl+Shift+S',()=>saveText(d,true)),btn(Save,'保存',()=>saveText(d),'primary','以 UTF-8 保存  Ctrl+S'))
 }
}
function zoom(d,value){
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
  d.zoom=value;d.fast.zoom(value)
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
  d.el.append(d.find)
  d.query.oninput=()=>runSearch(d,0)
  d.query.onkeydown=e=>{if(e.key==='Enter'&&!e.isComposing)runSearch(d,e.shiftKey?-1:1)}
 }
 d.find.hidden=false;d.query.focus();d.query.select()
}
function endFind(d){
 if(d.find){
  d.find.hidden=true;d.query.value=''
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
 bus.on('pagechanging',({pageNumber})=>{if(d.pageInput)d.pageInput.value=pageNumber;rememberPage(d)})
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
 d.editor.oninput=()=>{let dirty=d.original!==d.editor.value;if(dirty!==d.dirty){d.dirty=dirty;drawTabs()}}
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
 d.fast?.dispose();d.grid?.dispose();d.resize?.disconnect()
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
    d.main.before(node('div','stale','已恢复正文，图片和排版未显示。'))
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
 const onPage=n=>{d.fastPage=n;if(d.pageInput)d.pageInput.value=n;rememberPage(d)}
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
  if(container.scrollWidth>container.clientWidth+5){
   d.zoom=Math.max(25,Math.floor(100*(container.clientWidth-10)/container.scrollWidth))
   word.zoom(d.zoom)
  }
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
  case 'ready':office=m.office;break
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
listFiles()
send('ready')
