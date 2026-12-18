// After npm ci, run node tests/reader-ui.cjs (set CHROME_CHANNEL=msedge to test Edge).
const { chromium } = require('playwright-core')
const { build } = require('esbuild')
const { zipSync, strToU8 } = require('fflate')
const path = require('node:path')
const assert = require('node:assert/strict')
const root = path.resolve(__dirname, '..')

function wordFile(count) {
  const paragraphs = Array.from({length:count}, (_,i) =>
    '<w:p><w:r>' + (i ? '<w:br w:type="page"/>' : '') + '<w:t>Page ' + (i+1) + '</w:t></w:r></w:p>')
  return zipSync({
    'word/document.xml':strToU8('<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:body>' + paragraphs.join('') + '<w:sectPr/></w:body></w:document>')
  })
}

function deckFile(count, hidden, height = 6858000) {
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const ns = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" ' +
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="' + rel + '"'
  const ids = [], refs = [], files = {}
  for (let n = 1; n <= count; n++) {
    ids.push('<p:sldId id="'+(255+n)+'" r:id="rId'+n+'"/>')
    refs.push('<Relationship Id="rId'+n+'" Type="'+rel+'/slide" Target="slides/slide'+n+'.xml"/>')
    files['ppt/slides/slide'+n+'.xml'] = strToU8('<p:sld ' + ns +
      (hidden.includes(n) ? ' show="0"' : '') + '><p:cSld><p:spTree><p:sp>' +
      '<p:spPr><a:xfrm><a:off x="200000" y="200000"/><a:ext cx="4000000" cy="1000000"/></a:xfrm></p:spPr>' +
      '<p:txBody><a:p><a:r><a:t>Slide ' + n + '</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>')
  }
  files['ppt/presentation.xml'] = strToU8('<p:presentation ' + ns + '><p:sldIdLst>' +
    ids.join('') + '</p:sldIdLst><p:sldSz cx="12192000" cy="'+height+'"/></p:presentation>')
  files['ppt/_rels/presentation.xml.rels'] = strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    refs.join('') + '</Relationships>')
  return zipSync(files)
}

async function test() {
  const bundle = await build({
    stdin:{resolveDir:root, contents:"import {mountWord} from './word.js';import {mountSlides} from './slides.js';import {mountRail} from './rail.js';Object.assign(window,{mountWord,mountSlides,mountRail});"},
    bundle:true, write:false, format:'esm'
  })
  const browser = await chromium.launch({channel:process.env.CHROME_CHANNEL || 'chrome', headless:true})
  try {
    const page = await browser.newPage({viewport:{width:920, height:615}})
    const errors = []
    page.on('pageerror', e => errors.push(e.message))
    page.setDefaultTimeout(5000)
    await page.setContent('<!doctype html><html><body><div class="doc live"><div class="reading">' +
      '<div class="rail"></div><div class="content"><div class="viewport"></div></div></div></div></body></html>')
    for (const css of ['style','word','rail','slides']) await page.addStyleTag({path:path.join(root, css+'.css')})
    await page.addScriptTag({type:'module', content:bundle.outputFiles[0].text})
    const open = (kind, bytes, abort = false) => page.evaluate(async ({kind, bytes, abort}) => {
      const el = document.querySelector('.doc'), viewport = el.querySelector('.viewport')
      const d = window.reader = {el, viewport, fastPage:1}
      const controller = new AbortController()
      if (abort) controller.abort()
      try {
        d.fast = await (kind === 'word' ? mountWord(viewport, bytes, 'docx', controller.signal)
          : mountSlides(viewport, bytes, 'pptx', controller.signal))
      } catch (e) {
        if (e.name === 'AbortError') return 'aborted'
        throw e
      }
      d.jump = n => d.fast.go(n)
      d.fast.onPage = n => { d.fastPage = n; d.rail.select(n) }
      d.rail = mountRail(el.querySelector('.rail'), d)
      return d.fast.pages
    }, {kind, bytes:new Uint8Array(bytes), abort})
    async function dispose() {
      await page.evaluate(() => { reader.rail.dispose(); reader.fast.dispose(); reader.fast.dispose() })
      assert.equal(await page.locator('.viewport > *, .rail > *, .qs-show').count(), 0)
    }

    const deck = deckFile(3, [2])
    assert.equal(await open('slides', deck, true), 'aborted')
    assert.equal(await open('slides', deck), 3)
    assert.equal(await page.evaluate(() => reader.fast.present()), true)
    const stage = page.locator('.qs-show .quick-slide')
    assert.equal(await stage.textContent(), 'Slide 1')
    await page.keyboard.press('ArrowRight')
    assert.equal(await stage.textContent(), 'Slide 3')
    await page.keyboard.press('Home')
    await page.keyboard.press('Space')
    assert.equal(await stage.textContent(), 'Slide 3')
    await page.keyboard.press('Escape')
    assert.equal(await page.evaluate(() => reader.fastPage), 3)
    assert.equal(await page.evaluate(() => reader.fast.present({from:2})), true)
    assert.equal(await stage.textContent(), 'Slide 3')
    await dispose()
    assert.equal(await open('slides', deckFile(1, [1])), 1)
    assert.equal(await page.evaluate(() => reader.fast.present()), false)
    await dispose()
    assert.equal(await open('slides', deckFile(4, [], 1016000)), 4)
    await page.evaluate(() => { reader.fast.zoom(25); reader.jump(4) })
    assert.equal(await page.evaluate(() => reader.fastPage), 4)
    await dispose()

    const doc = wordFile(300)
    assert.equal(await open('word', doc, true), 'aborted')
    for (const [kind, file] of [['word',doc], ['slides',deckFile(300, [])]]) {
      assert.equal(await open(kind, file), 300)
      await page.evaluate(() => reader.jump(298))
      const selected = page.locator('.rail-item[data-page="298"][aria-selected=true]')
      await selected.waitFor()
      assert.ok(await page.locator('.rail-item').count() < 14)
      await page.evaluate(() => { reader.el.inert = true; reader.rail.suspend() })
      assert.equal(await page.locator('.rail-item').count(), 0)
      await page.evaluate(() => { reader.el.inert = false; reader.rail.refresh() })
      await selected.waitFor()
      await page.evaluate(() => { reader.viewport.scrollTop = reader.viewport.scrollHeight })
      await page.waitForFunction(() => reader.fastPage === 300)
      await dispose()
    }
    // Hold a PDF paint open so closing a tab in the middle of drawing is deterministic.
    await page.evaluate(() => {
      const tab = document.querySelector('.doc'), rail = tab.querySelector('.rail')
      const paint = window.paint = {started:0, cancelled:0}
      const pdf = {numPages:230, async getPage() {
        return {rotate:0, getViewport:({scale}) => ({width:540*scale,height:700*scale}),
          render() {
            const {promise,reject} = Promise.withResolvers()
            paint.started++
            return {promise, cancel(){ paint.cancelled++; reject(new Error('cancelled')) }}
          }}
      }}
      paint.rail = mountRail(rail, {el:tab, pdf, bus:{on(){}, off(){}}})
    })
    await page.waitForFunction(() => paint.started === 1)
    await page.evaluate(() => paint.rail.suspend())
    assert.equal(await page.evaluate(() => paint.cancelled), 1)
    await page.evaluate(() => paint.rail.refresh())
    await page.waitForFunction(() => paint.started === 2)
    await page.evaluate(() => paint.rail.dispose())
    assert.equal(await page.evaluate(() => paint.cancelled), 2)
    assert.equal(await page.locator('.rail > *').count(), 0)
    assert.deepEqual(errors, [])
    console.log('PASS: reader navigation, suspension, cancellation, hidden slides and presentation')
  } finally {
    await browser.close()
  }
}
test().catch(error => { console.error(error); process.exitCode = 1 })
