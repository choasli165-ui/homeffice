const {chromium}=require('playwright-core'),fs=require('fs'),path=require('path'),assert=require('assert/strict')
;(async()=>{
 const [, , port, run]=process.argv
 const target=path.join(run,'saved')
 const b=await chromium.connectOverCDP('http://127.0.0.1:'+port)
 const p=b.contexts()[0].pages()[0] || await b.contexts()[0].waitForEvent('page',{timeout:15000})
 p.setDefaultTimeout(15000)
 await p.waitForURL('https://suye.local/**')
 p.on('console',m=>{if(['error','warning'].includes(m.type()))console.log(m.type(),m.text().slice(0,200))})
 p.on('pageerror',e=>console.log('PAGE ERROR',e.message))
 p.on('requestfailed',r=>console.log('REQUEST FAIL',r.url().slice(0,100),r.failure().errorText))
 const wait=t=>new Promise(r=>setTimeout(r,t))
 const say=(cmd,arg='',id='')=>p.evaluate(({cmd,arg,id})=>chrome.webview.postMessage({cmd,arg,id}),{cmd,arg,id})
 const save=async(f,as=false)=>{
   const ok=await f.evaluate(async as=>await QY.active.inst.save(as),as)
   assert.ok(ok, 'save '+await f.locator('body').innerText().then(v=>v.slice(-180)))
   await wait(210)
   const name=await f.evaluate(()=>QY.active.title)
   const file=path.resolve(target,name)
   console.log('saved',name,fs.statSync(file).size)
   return file
 }
 const frame=async()=>{
   await p.waitForSelector('.live.office-active')
   return await (await p.waitForSelector('.live .office-frame')).contentFrame()
 }
 const view=async file=>{
   await say('recent',file)
   await p.waitForFunction(name=>document.querySelector('.tab.current')?.innerText.includes(name)&&!!document.querySelector('.live [title="使用内置编辑器"]:enabled'),path.basename(file))
   await p.locator('.live [title="使用内置编辑器"]').click()
   return frame()
 }
 const close=async()=>{await p.locator('.tab.current .iconbtn').click();await wait(160)}
 try{
  await p.waitForSelector('#newgroup button')
  await p.waitForFunction(()=>document.querySelector('#officeStatus')?.innerText==='内置编辑已就绪')
  for(const [kind,ext] of [['word','docx'],['sheet','xlsx'],['slides','pptx'],['pdf','pdf']]){
   await p.locator('#newgroup .'+kind).click()
   let f=await frame()
   console.log('new',kind, f.url())
   await f.evaluate(async kind=>{
    const app=QY.active.inst
    if(kind==='word'){
      app.paper.innerHTML='<p style="color:#2163d5;font-size:12pt">湖泊生态调查　 /　 野外工作手册</p><h1 style="font-size:24pt;color:#19335a">春季考察计划</h1><p>本次采样覆盖芦苇荡、湿地和浅滩三个区域。各组于上午九点前抵达指定点位，完成水温、透明度和水生植物的记录。</p><h2 style="color:#2163d5">采样安排</h2><table style="width:100%;border-collapse:collapse"><tbody><tr style="background:#204ea7;color:white"><td>区域</td><td>数量</td><td>采样时间</td></tr><tr><td>北岸芦苇荡</td><td>8 组</td><td>08:00</td></tr><tr><td>东南湿地</td><td>12 组</td><td>08:30</td></tr><tr><td>西侧浅滩</td><td>10 组</td><td>09:00</td></tr></tbody></table><h2 style="color:#2163d5">样方和标本信息</h2><p>将水样放入冷藏箱。每个编号对应一张环境照片与一份现场记录。</p>'
      app.paper.dispatchEvent(new Event('input',{bubbles:true}))
    }
    if(kind==='sheet'){
     const rows=[['湖区','本周样本','上周样本'],['北岸','18','14'],['东侧','16','19'],['湿地','26','17'],['浅滩','20','18'],['西侧','15','12'],['南岸','22','12'],['合计','=SUM(B2:B7)','=SUM(C2:C7)']]
     for(const [r,cols] of rows.entries())for(const [c,v] of cols.entries()){app.select(r,c,false,true);app.startEdit(v,false);app.commitEdit()}
     app.select(0,0,false,true);app.select(6,2,true,true)
     await app.charts.add('bar')
     app.select(7,1,false,true)
    }
    if(kind==='slides'){
     const type=(index,text)=>{app.editText(app.slide.els[index].id);app.editing.tx.innerHTML='<p>'+text+'</p>';app.editing.tx.dispatchEvent(new Event('input',{bubbles:true}));app.commitText()}
     type(1,'春季湖泊生态调查');type(2,'现场记录与采样计划')
     app.insertSlide('content')
     type(0,'春季考察目标');type(2,'01　完成六个区域的样本采集</p><p><br></p><p>02　记录水温、透明度及水生植物的分布</p><p><br></p><p>03　比较不同湖区的环境变化');app.changed(true)
    }
    if(kind==='pdf'){
      app.addAnnot(0,{type:'hl',x:36,y:40,w:160,h:20,color:'#ffd43b'})
      const form=QY.form
      QY.form=async()=>({text:'现场记录已核对',size:14,bold:true})
      await app.addText(app.pages[0],38,50);QY.form=form
    }
   },kind)
   if(kind==='word'){
     const marker=path.join(run,'cancel')
     fs.writeFileSync(marker,'')
     assert.equal(await f.evaluate(()=>QY.active.inst.save(false)),false)
     assert.equal(await f.evaluate(()=>QY.active.dirty),true)
     assert.equal(fs.readdirSync(target).length,0)
     fs.unlinkSync(marker)
     await p.locator('.tab.current .iconbtn').click()
     await p.getByRole('button',{name:'取消',exact:true}).click()
     assert.equal(await f.evaluate(()=>QY.active.dirty),true)
     console.log('PASS cancel save and close')
   }
   let file=await save(f)
   await f.evaluate(()=>QY.active.setDirty(true))
   await p.locator('.live footer .warning').waitFor()
   await p.locator('.live footer [title="保存  Ctrl+S"]').click()
   await f.waitForFunction(()=>!QY.active.dirty)
   await p.locator('.live footer [title="保存  Ctrl+S"]:enabled').waitFor()
   assert.ok(fs.statSync(file).size>0)
   await p.locator('.live [title="结束编辑并返回阅读"]').click()
   await p.waitForSelector('.live [title="使用内置编辑器"]:enabled')
   assert.equal(await p.locator('.live .office-frame').count(),0)
   await close()
   await p.waitForSelector('#home:not([hidden])')
   f=await view(file)
   const original=fs.readFileSync(file)
   const info=await f.evaluate(async k=>{
    const a=QY.active.inst
    if(k==='word')return a.paper.innerText
    if(k==='sheet')return [a.getCell(7,1),a.sheet.charts.length]
    if(k==='slides')return [a.deck.slides.length,a.deck.slides[1].els.map(e=>e.html).join('')]
    if(k==='pdf'){
      const page=await a.doc.getPage(1), viewport=page.getViewport({scale:1})
      const c=document.createElement('canvas'),ctx=c.getContext('2d')
      c.width=viewport.width;c.height=viewport.height
      await page.render({canvasContext:ctx,viewport}).promise
      const pixels=ctx.getImageData(36,40,160,20).data
      let text=0,highlight=0
      for(let i=0;i<pixels.length;i+=4){
        const r=pixels[i],g=pixels[i+1],b=pixels[i+2]
        if(r<90 && g<90 && b<90)text++
        if(r>230 && g>200 && b<215)highlight++
      }
      return [a.n,text,highlight]
    }
   },kind)
   console.log('reopened',kind,JSON.stringify(info).slice(0,270))
   if(kind==='word'){assert.match(info,/春季考察计划/);assert.match(info,/东南湿地/)}
   if(kind==='slides'){assert.equal(info[0],2);assert.match(info[1],/春季考察目标/)}
   if(kind==='sheet'){assert.equal(info[0].cv,117);assert.equal(info[1],1)}
   if(kind==='pdf'){
     const [,text,highlight]=info
     assert.equal(info[0],1)
     assert.ok(text>40,'text rendered')
     assert.ok(highlight>1000,'highlight rendered')
   }
   const copy=await save(f)
   assert.notEqual(copy,file)
   assert.ok(original.equals(fs.readFileSync(file)),'preserve imported file')
   assert.equal(path.extname(copy),'.'+ext)
   if(kind==='word'){
     // Simulate a different application writing in our place.
     const foreign=Buffer.from('new content from outside')
     fs.writeFileSync(copy,foreign)
     await f.evaluate(()=>{
       const a=QY.active.inst
       a.paper.append('改动')
       a.paper.dispatchEvent(new Event('input',{bubbles:true}))
     })
     assert.equal(await f.evaluate(()=>QY.active.inst.save(false)),false)
     assert.equal(await f.evaluate(()=>QY.active.dirty),true)
     assert.ok(foreign.equals(fs.readFileSync(copy)))
     await p.locator('.tab.current .iconbtn').click()
     await p.getByRole('button',{name:'放弃更改',exact:true}).click()
     await p.waitForSelector('#home:not([hidden])')
     console.log('PASS external modification protected')
     continue
   }
   await close()
   await p.waitForSelector('#home:not([hidden])')
  }
  console.log('ROUNDTRIPS COMPLETE')
 }catch(e){console.log(e.message,await p.locator('body').innerText().then(v=>v.slice(-300)),p.frames().map(f=>f.url()));process.exitCode=1}
 finally{await b.close()}
})().catch(e=>{console.error(e); process.exit(1)})
