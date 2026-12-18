// Use the pre-1.2 key and Windows path identity for seamless upgrades.
export const key = path => path?.toLowerCase()
export const config = name => localStorage[name] !== 'off'
const supported = new Set(['word','sheet','slides','text','image','pdf'])

export function parseHistory(raw) {
  let data
  try { data = JSON.parse(raw || '[]') } catch { return [] }
  if (!Array.isArray(data)) return []
  const seen = new Set()
  return data.filter(r => {
    if (!r || !supported.has(r.kind) || typeof r.path !== 'string' || !r.path ||
        typeof r.name !== 'string' || !r.name || !(r.time || r.star)) return false
    const path = key(r.path)
    if (seen.has(path)) return false
    seen.add(path)
    return true
  })
}

export const rec = () => parseHistory(localStorage.suyeRecords)
export function storeHistory(records) {
  let n = 0
  localStorage.suyeRecords = JSON.stringify(records.filter(x => x.star || (x.time && ++n <= 100)))
}

// A large PDF can fire many pagechanging events in one scroll. Store the last
// page only, and look up the current record at flush time to respect removals.
export function rememberPage(d, now = false) {
  clearTimeout(d.pageTimer)
  if (!d.path || !(d.viewer || d.fastPage) || !config('resume') || !config('remember')) return
  const page = d.viewer?.currentPageNumber || d.fastPage
  const save = () => {
    if (!config('resume') || !config('remember')) return
    const list = rec(), r = list.find(x => key(x.path) === key(d.path))
    if (r?.time && r.page !== page) {
      r.page = page
      storeHistory(list)
    }
  }
  if (now) save()
  else d.pageTimer = setTimeout(save, 250)
}
