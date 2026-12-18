// Only the visible pages and a small look-ahead window have live thumbnails.
// The main viewers own all page resources and blob URLs.
let nextRail = 0

function frameSize(sheet, width, height, maxWidth, maxHeight) {
  const ratio = Math.min(maxWidth / width, maxHeight / height)
  sheet.style.width = Math.max(1, width * ratio) + 'px'
  sheet.style.height = Math.max(1, height * ratio) + 'px'
  return ratio
}

function officeThumb(sheet, page, wordStyles, maxWidth, maxHeight, slideSize) {
  // The nodes here come only from word.js / slides.js after sanitization.
  // A fresh, inert copy is independent of preview zoom and search highlighting.
  const width = slideSize?.width || page.offsetWidth
  const height = slideSize?.height || page.offsetHeight
  if (!width || !height) throw Error('Empty page')
  const host = document.createElement('span')
  host.style.cssText = 'width:' + width + 'px;height:' + height + 'px'
  host.style.transform = 'scale(' + frameSize(sheet, width, height, maxWidth, maxHeight) + ')'
  const clone = page.cloneNode(true)
  for (const img of clone.querySelectorAll('img')) img.loading = 'eager'
  if (wordStyles) {
    const shadow = host.attachShadow({ mode:'open' })
    shadow.adoptedStyleSheets = [wordStyles]
    const body = document.createElement('div')
    const wrapper = document.createElement('div')
    body.className = 'word-body'
    wrapper.className = 'docx-wrapper'
    wrapper.style.cssText = 'padding:0;display:block'
    wrapper.append(clone)
    body.append(wrapper)
    shadow.append(body)
  } else {
    // Slides have a full-size inner sheet with a viewer-specific transform.
    host.className = 'quick-slide'
    host.style.setProperty('--qs-scale', '1')
    host.append(clone)
  }
  sheet.append(host)
}

export function mountRail(container, d) {
  const { pdf, viewer, bus, fast } = d
  const count = pdf?.numPages || fast?.pages
  const prefix = 'rail-' + (++nextRail) + '-'
  const track = document.createElement('div')
  track.className = 'rail-track'
  container.replaceChildren(track)
  container.tabIndex = 0
  container.setAttribute('role','listbox')
  container.setAttribute('aria-label','页面缩略图')
  const pages = pdf ? null : fast.root
    ? fast.pageNodes || fast.root.querySelectorAll('.docx-wrapper>section.docx')
    : d.viewport.querySelectorAll('[data-slide]>.qs-sheet')
  let wordStyles
  if (!pdf && fast.root) {
    wordStyles = new CSSStyleSheet()
    wordStyles.replaceSync(fast.root.getRootNode().querySelector('style').textContent)
  }
  let selected = viewer?.currentPageNumber || d.fastPage || 1
  let width, height, stride, rotation, frame, drawing = false, closed = false, paused = false
  const rows = new Map()
  const controller = new AbortController()
  const opts = { signal:controller.signal }

  function remove(row) {
    rows.delete(row.n)
    row.render?.cancel()
    const canvas = row.sheet.querySelector('canvas')
    if (canvas) canvas.width = canvas.height = 0
    row.button.remove()
    row.sheet.replaceChildren()
  }

  function rowFor(n) {
    const button = document.createElement('button')
    button.className = 'rail-item'
    button.type = 'button'
    button.id = prefix + n
    button.tabIndex = -1
    button.dataset.page = n
    button.setAttribute('role','option')
    const skip = pages?.[n-1]?.parentElement?.dataset.hiddenSlide
    button.setAttribute('aria-label','第 ' + n + ' 页' + (skip ? '，放映时跳过' : ''))
    if (skip) button.title = '此页已隐藏，放映时跳过'
    button.setAttribute('aria-setsize',count)
    button.setAttribute('aria-posinset',n)
    button.style.top = ((n - 1) * stride) + 'px'
    const slot = document.createElement('span')
    slot.className = 'rail-slot'
    slot.setAttribute('aria-hidden','true')
    slot.style.height = height + 'px'
    const sheet = document.createElement('span')
    sheet.className = 'rail-sheet'
    sheet.inert = true
    frameSize(sheet,width,height,width,height)
    slot.append(sheet)
    button.append(slot, skip ? n + ' · 已隐藏' : String(n))
    track.append(button)
    const row = { n, button, sheet }
    rows.set(n,row)
    return row
  }

  async function renderPDF(row) {
    const page = await pdf.getPage(row.n)
    if (rows.get(row.n) !== row) return
    const rotate = (page.rotate + rotation) % 360
    const natural = page.getViewport({scale:1,rotation:rotate})
    const ratio = frameSize(row.sheet,natural.width,natural.height,width,height)
    const viewport = page.getViewport({scale:ratio * Math.min(2.5,Math.max(1.5,devicePixelRatio)),rotation:rotate})
    const canvas = document.createElement('canvas')
    canvas.width = Math.ceil(viewport.width)
    canvas.height = Math.ceil(viewport.height)
    row.render = page.render({canvas,viewport,annotationMode:0})
    await row.render.promise
    row.render = null
    if (rows.get(row.n) === row) row.sheet.append(canvas)
  }

  // Serialize PDF paints. Yield between Office page clones to preserve scrolling.
  async function draw() {
    if (closed || paused || drawing || !container.clientHeight) return
    const center = (container.scrollTop + container.clientHeight / 2 - 16) / stride + .5
    const row = [...rows.values()].filter(r=>!r.started)
      .sort((a,b)=>Math.abs(a.n-center) - Math.abs(b.n-center))[0]
    if (!row) return
    drawing = row.started = true
    try {
      if (pdf) await renderPDF(row)
      else officeThumb(row.sheet, pages[row.n-1], wordStyles, width, height, fast.slideSize)
    } catch {
      if (rows.get(row.n) === row) {
        row.sheet.textContent = '预览不可用'
        row.button.title = '跳到第 ' + row.n + ' 页'
      }
    } finally {
      drawing = false
      if (!closed) schedule()
    }
  }

  function update() {
    frame = null
    if (closed || paused || !stride || !container.clientHeight) return
    const lo = Math.max(1,Math.floor(container.scrollTop / stride) - 1)
    const hi = Math.min(count,Math.ceil((container.scrollTop + container.clientHeight) / stride) + 2)
    for (const row of rows.values()) if (row.n < lo || row.n > hi) remove(row)
    for (let n=lo; n<=hi; n++) {
      const row = rows.get(n) || rowFor(n)
      row.button.setAttribute('aria-selected',String(n===selected))
    }
    if (rows.has(selected)) container.setAttribute('aria-activedescendant',prefix+selected)
    else container.removeAttribute('aria-activedescendant')
    draw()
  }

  function schedule() {
    if (!closed && !paused && frame == null) frame = requestAnimationFrame(update)
  }

  function reveal() {
    if (paused || !stride || !container.clientHeight) return
    const top = (selected - 1) * stride
    const bottom = top + stride + 8
    if (top < container.scrollTop) container.scrollTop = top
    else if (bottom > container.scrollTop + container.clientHeight)
      container.scrollTop = bottom - container.clientHeight
  }

  function select(n) {
    if (closed || !Number.isInteger(n) || n<1 || n>count) return
    selected = n
    reveal()
    schedule()
  }

  // Inactive tabs keep their layout so a switch back is instant. Drop their
  // duplicate DOM/canvas surfaces and cancel pending PDF paints until visible.
  function suspend() {
    paused = true
    cancelAnimationFrame(frame)
    frame = null
    for (const row of rows.values()) remove(row)
    container.removeAttribute('aria-activedescendant')
  }

  function refresh() {
    if (closed) return
    if (d.el?.inert || !container.clientWidth || !container.clientHeight) return suspend()
    paused = false
    const first = viewer?.getPageView(0)?.viewport
    const natural = first || fast?.slideSize
    const ratio = natural ? natural.height/natural.width : pages?.[0]?.offsetHeight/pages?.[0]?.offsetWidth || 1.41
    const w = Math.max(1,Math.min(ratio<1 ? 106 : 92,container.clientWidth-16))
    const h = Math.round(w * Math.max(.4,Math.min(1.55,ratio)))
    const turn = viewer?.pagesRotation || 0
    if (w!==width || h!==height || rotation!==turn) {
      width=w; height=h; rotation=turn
      stride = height + 38
      track.style.height = count * stride + 'px'
      for (const row of rows.values()) remove(row)
    }
    reveal()
    schedule()
  }

  function jump(n) {
    n=Math.max(1,Math.min(count,n))
    d.jump(n)
    select(n)
  }
  container.addEventListener('click',e=>{
    const row = e.target.closest('.rail-item')
    if (!row) return
    container.focus({preventScroll:true})
    jump(Number(row.dataset.page))
  },opts)
  container.addEventListener('keydown',e=>{
    if (e.ctrlKey || e.metaKey || e.altKey) return
    const step = Math.max(1,Math.floor(container.clientHeight / stride))
    const keys = {ArrowUp:selected-1, ArrowDown:selected+1, ArrowLeft:selected-1, ArrowRight:selected+1,
      Home:1, End:count, PageDown:selected+step, PageUp:selected-step, Enter:selected, ' ':selected}
    if (!Object.hasOwn(keys,e.key)) return
    e.preventDefault()
    e.stopPropagation()
    jump(keys[e.key])
  },opts)
  container.addEventListener('scroll',schedule,{...opts,passive:true})
  const size = new ResizeObserver(refresh)
  size.observe(container)
  if (pdf) bus.on('rotationchanging',refresh)
  refresh()
  return {select, refresh, suspend, dispose() {
    if (closed) return
    closed=true
    controller.abort()
    size.disconnect()
    if (pdf) bus.off('rotationchanging',refresh)
    suspend()
    track.remove()
    for (const attr of ['role','aria-label','aria-activedescendant','tabindex']) container.removeAttribute(attr)
  }}
}
