// Search the source of a text/Markdown document without leaving edit mode.
import {ChevronUp,ChevronDown,Search,Replace,X} from 'lucide'
export function editorFind(d,{node,btn,ib,icon,notify},replace=false){
 const editor=d.editor
 if(!d.sourceFind){
  const query=node('input'),replacement=node('input'),status=node('span')
  query.placeholder='查找原文，区分大小写'
  replacement.placeholder='替换为'
  for(const input of [query,replacement]){
   input.setAttribute('aria-label',input.placeholder)
   input.maxLength=4096
  }
  const prev=ib(ChevronUp,'上一处',()=>search(-1)),next=ib(ChevronDown,'下一处',()=>search(1))
  const one=btn(null,'替换',()=>apply(false)),all=btn(null,'全部替换',()=>apply(true))
  const extra=node('div','row',icon(Replace,16),replacement,one,all)
  extra.hidden=true
  const exit=()=>{box.hidden=true;editor.focus()}
  const toggle=ib(Replace,'显示或隐藏替换框',()=>{extra.hidden=!extra.hidden;(extra.hidden?query:replacement).focus()})
  const box=node('div','edit-find',node('div','row',icon(Search,16),query,status,prev,next,toggle,ib(X,'关闭查找',exit)),extra)
  d.reading.before(box)
  let match=-1,total=0
  function search(step=0,reveal=true){
   const text=editor.value,q=query.value
   if(!step){
    match=-1;total=0
    if(q){
     let p=0
     while((p=text.indexOf(q,p))!==-1){
      if(match<0)match=p
      total++;p+=q.length
     }
    }
   }else if(q&&total){
    if(step>0){
     match=text.indexOf(q,match+q.length)
     if(match<0)match=text.indexOf(q)
    }else{
     let offset=0,before=-1,last=-1
     while((offset=text.indexOf(q,offset))!==-1){
      if(offset<match)before=offset
      last=offset;offset+=q.length
     }
     match=before>=0?before:last
    }
   }
   status.textContent=q?(total?total+' 处':'无结果'):''
   one.disabled=all.disabled=prev.disabled=next.disabled=!total
   if(match<0||!reveal)return
   const focused=document.activeElement
   // Let Chromium reveal the caret, including in wrapped lines.
   editor.focus({preventScroll:true})
   editor.setSelectionRange(match,match+q.length)
   if(focused&&box.contains(focused))focused.focus({preventScroll:true})
  }
  function apply(every){
   if(editor.readOnly||match<0||!query.value)return
   const text=editor.value,q=query.value,value=replacement.value
   if(text.slice(match,match+q.length)!==q){search();return}
   const n=every?total:1
   if(text.length+n*(value.length-q.length)>8388608)return notify('替换后文本过大，请缩小替换范围。')
   const updated=every?text.replaceAll(q,()=>value):value
   const start=every?0:match,end=every?text.length:match+q.length
   const result=every?updated:text.slice(0,start)+updated+text.slice(end)
   if(new TextEncoder().encode(result).length>8388608)return notify('替换后将超过 8 MB，请缩小替换范围。')
   editor.focus()
   editor.setSelectionRange(start,end)
   // insertText preserves the native undo stack in WebView2.
   if(!document.execCommand('insertText',false,updated)){
    editor.setRangeText(updated,start,end,'end')
    editor.dispatchEvent(new Event('input'))
   }
   search()
   if(!every&&total){
    const following=editor.value.indexOf(q,start+value.length)
    if(following>=0){match=following;editor.setSelectionRange(match,match+q.length)}
   }
   notify('已替换 '+n+' 处')
  }
  query.oninput=()=>search()
  editor.addEventListener('input',()=>{
   // Never move the caret while the user is typing or composing text.
   if(!box.hidden)search(0,false)
  })
  box.onkeydown=e=>{
   if(e.isComposing||e.key!=='Enter')return
   e.preventDefault()
   if(e.target===replacement)apply(false);else search(e.shiftKey?-1:1)
  }
  d.sourceFind={box,exit,open(show){
   const selected=editor.value.slice(editor.selectionStart,editor.selectionEnd)
   if(selected.length&&selected.length<=4096&&!selected.includes('\n'))query.value=selected
   box.hidden=false;extra.hidden=!show
   query.focus();query.select();search()
  }}
 }
 d.sourceFind.open(replace)
}
