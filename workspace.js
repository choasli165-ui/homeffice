import {House, Star, FileOutput, Files, Scissors, RotateCw, Search, FolderOpen, LayoutGrid, List, X, Trash2, History, Clock3, ArrowUp, ArrowDown, FileSearch, FileText, Sheet, Presentation, FilePenLine, FilePlus2, Images, ShieldCheck} from 'lucide'
import {key,rec,config} from './history.mjs'

export function mountWorkspace({$,node,icon,ib,btn,send,activate,record,toggle,clearHistory,fmtSize,fileIcon,pick,newText,launch,pdfTools,exportChoice,settings}){
 let view='home',filter='all',sortBy='time',ascending=false
 function go(v,clear=true){
  view=v
  if(clear){$('#query').value='';filter='all'}
  activate(null);$('main').scrollTop=0
 }
 for(const [k,ico,label,tip] of [
  ['recent',Clock3,'最近打开','本机保留的文件记录，同一路径只计一次'],
  ['stars',Star,'我的收藏','你在本机添加了星标的文件']
 ]){
  const action=btn(ico,label,()=>go(k,false),'',tip,17)
  action.append(node('span','count'))
  $('#mainnav').append(action)
 }
 const card=(group,kind,shape,title,desc,action,tip='')=>{
  const b=btn(null,'',action,'action '+kind,tip)
  b.append(node('span','action-icon',icon(shape,kind==='pdf'?20:23)),
    node('span','action-label',node('strong','',title),node('small','',desc)))
  $(group).append(b)
 }
 for(const [k,shape,title,desc] of [
  ['word',FileText,'文字文档','报告、合同与通知'],
  ['sheet',Sheet,'电子表格','预算、数据与清单'],
  ['slides',Presentation,'演示文稿','汇报与演讲'],
  ['pdf',FilePlus2,'PDF 文档','空白页、批注与签名'],
  ['text',FilePenLine,'纯文本','笔记与 Markdown']
 ])card('#newgroup',k,shape,title,desc,()=>k==='text'?newText():launch(k),k==='text'?'新建文本  Ctrl+N':'内置编辑器新建'+title)
 for(const [mode,shape,title,desc] of [
  ['export',FileOutput,'文档转 PDF','打印或兼容转换'],
  ['images',Images,'图片转 PDF','每张图独立一页'],
  ['merge',Files,'合并 PDF','多份文件合为一份'],
  ['extract',Scissors,'提取页面','按指定顺序另存'],
  ['rotate',RotateCw,'旋转页面','调整选中页的方向']
 ])card('#toolnav','pdf',shape,title,desc,()=>mode==='export'?exportChoice():pdfTools(mode))
 for(const [kind,ext,titles] of [
  ['word','docx',['会议纪要','工作周报','通知公告']],
  ['sheet','xlsx',['收支预算','库存清单']],
  ['slides','pptx',['项目汇报']]
 ])for(const title of titles){
  const name=title+'.'+ext
  $('#templates').append(btn(null,title,()=>send('template',name),'template '+kind,'新建并保存 '+name))
 }
 $('.brand').onclick=()=>go('home')
 $('#lens').append(icon(Search,17))
 $('#privacy').append(icon(ShieldCheck,15),'文件仅在本机处理')
 $('#officeStatus').onclick=settings
 $('#pick').append(icon(FolderOpen,19),'打开文件',node('kbd','','Ctrl O'))
 $('#openTop').prepend(icon(FolderOpen,17))
 $('#pick').onclick=$('#openTop').onclick=()=>pick()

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
  $('#start').hidden=!home;if(!$('#home').hidden)$('#openTop').hidden=home
  $('#caption').textContent=q?'搜索结果':view==='home'?'工作台':view==='stars'?'我的收藏':'最近打开'
  const counts=[0,records.filter(r=>r.time).length,records.filter(r=>r.star).length]
  Array.from($('#mainnav').children).forEach((b,i)=>{
   const active=i===0?view!=='stars':view==='stars'
   b.classList.toggle('active',active)
   if(active)b.setAttribute('aria-current','page');else b.removeAttribute('aria-current')
   b.lastElementChild.textContent=counts[i+1]
  })
  let items=records.filter(r=>view==='stars'?r.star:view==='home'&&q||r.time)
   .filter(r=>!q||key(r.path).includes(q)||key(r.name).includes(q))
   .filter(r=>filter==='all'||(filter==='other'?['image','text'].includes(r.kind):r.kind===filter))
  const order=ascending?1:-1
  items.sort((a,b)=>order*(sortBy==='name'?a.name.localeCompare(b.name,'zh-CN',{numeric:true}):(a[sortBy]||0)-(b[sortBy]||0)))
  for(const b of $('#filters').children)b.setAttribute('aria-pressed',String(b.value===filter))
  const f=$('#files'),b=$('#listbuttons');b.replaceChildren();f.replaceChildren()
  if(q)b.append(btn(X,'清除',()=>{$('#query').value='';listFiles();$('#query').focus()},'smallbtn','清除搜索'))
  if(!home)b.append(btn(House,'返回工作台',()=>go('home'),'smallbtn back-home'))
  if(home&&counts[1]>6){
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
  if(view==='recent'&&counts[1])b.append(ib(Trash2,'清空最近记录',()=>clearHistory()))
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
  if(e.key==='Escape')go('home')
  if(e.key==='Enter'&&!e.isComposing)$('#files button.row')?.click()
 }
 return {go,listFiles}
}
