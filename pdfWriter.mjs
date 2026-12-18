// Keep at most one encoded block in transit. The native side acknowledges
// stream writes before we encode the next block.
export function createPdfWriter(send) {
  let transfer = null
  function finish(saved) {
    if (!transfer) return
    const {resolve} = transfer
    transfer = null
    resolve(saved)
  }
  function write(bytes, name, id = '') {
    if (transfer || !bytes.length || bytes.length > 512 * 1024 * 1024) return Promise.resolve(false)
    return new Promise((resolve,reject) => {
      transfer = {bytes,name,id,resolve,offset:0}
      try { send('startPdf', String(bytes.length)) }
      catch (error) { transfer = null; reject(error) }
    })
  }
  function next(offset) {
    const item = transfer
    if (!item || item.offset !== offset) return
    try {
      if (item.offset === item.bytes.length) {
        item.offset = -1
        send('endPdf',item.name,item.id)
        return
      }
      const part = item.bytes.subarray(offset, offset + 393216)
      let text = ''
      for (let i=0; i<part.length; i+=16384)
        text += String.fromCharCode(...part.subarray(i,i+16384))
      item.offset += part.length
      send('chunk',btoa(text))
    } catch {
      finish(false)
      send('cancelPdf')
    }
  }
  return {write,next,finish,get busy(){return !!transfer}}
}
