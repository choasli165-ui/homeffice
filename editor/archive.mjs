import {unzipSync} from 'fflate'

// Inspect directory entries without expanding document data in JavaScript.
const MiB = 1024*1024
window.QY.checkArchive = async file => {
  const ext = QY.extOf(file.name)
  if (ext === 'pdf') return
  if (file.size > 64 * MiB) throw Error('文件超过 64 MB 的 Office 编辑上限，可继续使用预览。')
  if (ext === 'csv' || ext === 'tsv') return
  const bytes = new Uint8Array(await file.arrayBuffer())
  if (bytes[0] !== 80 || bytes[1] !== 75) {
    if (['xls','xlt'].includes(ext)) return
    throw Error('文档内容与格式不符，或文件已加密。')
  }
  let entries=0,size=0
  unzipSync(bytes, {filter(f) {
    size += f.originalSize
    if (++entries > 12000 || f.originalSize > 96*MiB || size > 256*MiB ||
        !Number.isSafeInteger(size) || f.originalSize < 0) throw Error('文件解压后过大，请拆分后编辑。')
    if (f.name.split(/[\\/]/).includes('..') || ![0,8].includes(f.compression))
      throw Error('文档内部路径或压缩方式不受支持。')
    return false
  }})
  if (!entries) throw Error('文档内容为空或文件已损坏。')
}
