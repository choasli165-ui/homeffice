import assert from 'node:assert/strict'
import test from 'node:test'
import {parseHistory,rec,storeHistory,rememberPage} from '../history.mjs'
import {createPdfWriter} from '../pdfWriter.mjs'

const item={name:'笔记.md',kind:'text',path:'D:\\notes\\笔记.md',time:40,star:true}
test('旧版记录按 Windows 路径去重，忽略损坏的记录',()=>{
 assert.deepEqual(parseHistory('#'),[])
 assert.deepEqual(parseHistory('{}'),[])
 assert.deepEqual(parseHistory(JSON.stringify([item,null,'',{}, {...item,path:item.path.toUpperCase()}])),[item])
})
test('保留已收藏的文件和最近一百条普通记录',()=>{
 globalThis.localStorage={}
 storeHistory([...Array.from({length:130},(_,i)=>({...item,path:'D:\\'+i,star:false})),item])
 assert.equal(rec().length,101)
 assert.deepEqual(rec().at(-1),item)
})
test('关页前立即写入阅读位置，后台延迟任务不能恢复已清空的记录',async()=>{
 globalThis.localStorage={}
 storeHistory([item])
 const doc={path:item.path.toUpperCase(),fastPage:3}
 rememberPage(doc,true)
 assert.equal(rec()[0].page,3)
 doc.fastPage=6
 rememberPage(doc)
 storeHistory([{...item,page:1,time:0}])
 await new Promise(r=>setTimeout(r,310))
 assert.equal(rec()[0].page,1)
})
test('大文件导出仅在上个分块写入后继续，二次点击不重复发起',async()=>{
 const sent=[],writer=createPdfWriter((...args)=>sent.push(args))
 const bytes=Uint8Array.from({length:1000001},(_,i)=>i%251)
 const done=writer.write(bytes,'汇报.pdf','doc')
 assert.equal(await writer.write(bytes,'汇报.pdf','doc'),false)
 assert.deepEqual(sent.shift(),['startPdf','1000001'])
 let offset=0
 while(offset<bytes.length){
  writer.next(offset)
  assert.equal(sent.length,1)
  const [action,data]=sent.shift()
  assert.equal(action,'chunk')
  const part=Buffer.from(data,'base64')
  assert.ok(part.length<=393216)
  assert.deepEqual(new Uint8Array(part),bytes.subarray(offset,offset+part.length))
  offset+=part.length
 }
 writer.next(offset)
 assert.deepEqual(sent.shift(),['endPdf','汇报.pdf','doc'])
 writer.finish(true)
 assert.equal(await done,true)
 assert.equal(writer.busy,false)
})
test('取消后不再发送旧数据且可以重新导出',async()=>{
 const sent=[],writer=createPdfWriter((...args)=>sent.push(args))
 const done=writer.write(new Uint8Array(10),'a.pdf')
 writer.finish(false)
 writer.next(0)
 assert.equal(await done,false)
 assert.equal(sent.length,1)
 assert.equal(writer.busy,false)
})
