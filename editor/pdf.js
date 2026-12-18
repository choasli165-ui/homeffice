/* Adapted from 轻页Office (MIT) for homeffice办公. */
/* 轻页 Office — PDF：阅读、搜索、批注/签名、页面管理、合并拆分、格式转换 */
(function () {
  'use strict';
  const { h, tb } = QY;
  const PDFJS_OPTS = { cMapUrl: '/cmaps/', cMapPacked: true, standardFontDataUrl: '/standard_fonts/', wasmUrl: '/wasm/', iccUrl: '/iccs/', isEvalSupported: false };
  const TOOLS = { select: '选择文字', hl: '高亮', ink: '画笔', text: '添加文字', box: '遮盖（仅覆盖外观，不能用于脱敏）' };

  /* 把文字画成透明底 PNG（这样中文不依赖 PDF 内嵌字体） */
  function textToImage(text, sizePt, color, bold) {
    const k = 3, px = sizePt * k, font = (bold ? '700 ' : '') + px + 'px "Microsoft YaHei","PingFang SC","Noto Sans CJK SC",sans-serif';
    if (String(text).length > 8192) throw new Error('文字过长，请分段插入。');
    const lines = String(text).split('\n');
    const cv = document.createElement('canvas'), g = cv.getContext('2d');
    g.font = font;
    const w = Math.max(1, ...lines.map((l) => g.measureText(l).width)), lh = px * 1.35;
    if (w + px > 16384 || lines.length * lh + px > 16384 || (w + px) * (lines.length * lh + px) > 16000000)
      throw new Error('文字区域过大，请缩小字号或分段插入。');
    cv.width = Math.ceil(w + px * 0.2); cv.height = Math.ceil(lh * lines.length + px * 0.15);
    g.font = font; g.fillStyle = color || '#000'; g.textBaseline = 'top';
    lines.forEach((l, i) => g.fillText(l, px * 0.05, i * lh + px * 0.16));
    return { url: cv.toDataURL('image/png'), w: cv.width / k, h: cv.height / k };
  }
  const rgbOf = (L, hex) => { const m = /^#?([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})/i.exec(hex || '#000000'); return L.rgb(parseInt(m[1], 16) / 255, parseInt(m[2], 16) / 255, parseInt(m[3], 16) / 255); };
  async function embedImage(doc, src) {
    let d = QY.dataURLToBytes(src);
    if (!d || !/png|jpe?g/.test(d.mime)) { const im = await QY.loadImage(src); const cv = document.createElement('canvas'); cv.width = im.naturalWidth; cv.height = im.naturalHeight; cv.getContext('2d').drawImage(im, 0, 0); d = QY.dataURLToBytes(cv.toDataURL('image/png')); }
    return /png/.test(d.mime) ? doc.embedPng(d.bytes) : doc.embedJpg(d.bytes);
  }
  async function loadLib(bytes) {
    await QY.need('pdflib');
    try { return await window.PDFLib.PDFDocument.load(bytes); }
    catch (e) { if (/encrypt/i.test(e.message || '')) throw new Error('这个 PDF 带有加密保护，只能查看，无法修改后保存。'); throw e; }
  }

  // The editor is a sandboxed frame. Render pages through PDF.js so printing
  // does not depend on a browser PDF plug-in or opening a pop-up.
  async function pageImage(doc, n, format = 'image/png') {
    const page = await doc.getPage(n), size = page.getViewport({scale:1});
    const scale = Math.min(2,8192/Math.max(size.width,size.height),Math.sqrt(16000000/(size.width*size.height)));
    const vp = page.getViewport({scale});
    const canvas = document.createElement('canvas');
    canvas.width = Math.max(1,Math.ceil(vp.width));
    canvas.height = Math.max(1,Math.ceil(vp.height));
    try {
      const ctx=canvas.getContext('2d');
      ctx.fillStyle='#fff'; ctx.fillRect(0,0,canvas.width,canvas.height);
      await page.render({canvasContext:ctx,viewport:vp,intent:'print'}).promise;
      const blob=await new Promise(resolve=>canvas.toBlob(resolve,format,0.95));
      if (!blob) throw Error('页面转图片失败。');
      return {blob,width:size.width,height:size.height};
    } finally { canvas.width=canvas.height=0; page.cleanup(); }
  }

  const tools = {
    async merge(files) {
      await QY.need('pdflib');
      const out = await window.PDFLib.PDFDocument.create();
      for (const f of files) { const src = await loadLib(f instanceof Uint8Array ? f : new Uint8Array(await f.arrayBuffer())); (await out.copyPages(src, src.getPageIndices())).forEach((p) => out.addPage(p)); }
      return out.save();
    },
    async imagesToPdf(files) {
      await QY.need('pdflib');
      const out = await window.PDFLib.PDFDocument.create();
      for (const f of files) {
        const img = await embedImage(out, await QY.blobToDataURL(f));
        const land = img.width > img.height, PW = land ? 841.89 : 595.28, PH = land ? 595.28 : 841.89, m = 24;
        const k = Math.min((PW - m * 2) / img.width, (PH - m * 2) / img.height, 1.5);
        const page = out.addPage([PW, PH]);
        page.drawImage(img, { x: (PW - img.width * k) / 2, y: (PH - img.height * k) / 2, width: img.width * k, height: img.height * k });
      }
      return out.save();
    },
  };

  class PdfApp {
    constructor(tab) {
      this.tab = tab; this.scale = 1.2; this.fit = 'width'; this.tool = 'select'; this.color = '#ffd43b';
      this.annots = {}; this.aUndo = []; this.history = []; this.pages = []; this.cur = 1;
      this.build();
    }

    build() {
      const el = this.tab.el, b = (o) => tb.btn(o), ui = (this.ui = {});
      this.toolbar = h('div', { class: 'toolbar' });
      this.pageInp = h('input', { class: 'tb-input pdf-page-inp', value: '1', title: '页码', onKeydown: (e) => { if (e.key === 'Enter') { this.goPage(parseInt(this.pageInp.value, 10) || 1); this.pageInp.blur(); } } });
      this.pageTotal = h('span', { class: 'muted', text: '/ 0' });
      ui.zoom = tb.dropdown({ title: '缩放', width: 92, value: 'width', items: [{ value: 'width', label: '适合宽度' }, { value: 'page', label: '适合整页' }, { sep: true }].concat([50, 75, 100, 125, 150, 200, 300].map((v) => ({ value: v, label: v + '%' }))), onPick: (v) => this.setZoom(v) });
      const toolBtn = (k, icon) => (ui['t_' + k] = b({ icon, title: TOOLS[k], onClick: () => this.setTool(k) }));
      this.toolbar.append(
        tb.group(b({ icon: 'save', title: '保存 (Ctrl+S)', onClick: () => this.save() }),
          b({ icon: 'download', title: '导出 / 打印', caret: true, onClick: (e, btn) => QY.menu(btn, [
            { label: '另存为 PDF…', onClick: () => this.save(true) },
            { label: '每页导出为图片 (PNG)', onClick: () => this.exportImages() }, { label: '提取全部文字 (.txt)', onClick: () => this.exportText() }, { label: '转换为 Word 可编辑文档', icon: 'doc', onClick: () => this.toWord() },
            { sep: true }, { label: '打印…', icon: 'print', hint: 'Ctrl+P', onClick: () => this.print() }]) }),
          b({ icon: 'undo', title: '撤销 (Ctrl+Z)', onClick: () => this.undo() })),
        tb.sep(),
        tb.group((ui.side = b({ icon: 'pages', title: '页面缩略图', onClick: () => this.toggleSide() })),
          b({ icon: 'chevUp', title: '上一页', onClick: () => this.goPage(this.cur - 1) }), this.pageInp, this.pageTotal, b({ icon: 'chevDown', title: '下一页', onClick: () => this.goPage(this.cur + 1) })),
        tb.sep(),
        tb.group(b({ glyph: '−', title: '缩小', onClick: () => this.setZoom(Math.round(this.scale / 1.333 * 100 / 1.2)) }), ui.zoom, b({ glyph: '+', title: '放大', onClick: () => this.setZoom(Math.round(this.scale / 1.333 * 100 * 1.2)) }),
          b({ icon: 'search', title: '搜索 (Ctrl+F)', onClick: () => this.search() })),
        tb.sep(),
        tb.group(toolBtn('select', 'cursor'), toolBtn('hl', 'highlight'), toolBtn('ink', 'pen'), toolBtn('text', 'text'), toolBtn('box', 'eraser'),
          b({ icon: 'sign', title: '手写签名', onClick: () => this.signature() }), b({ icon: 'image', title: '插入图片 / 印章', onClick: async () => { const src = await QY.pickImage(); if (src) this.placeImage(src); } }),
          (ui.color = tb.color({ glyph: '●', title: '高亮 / 画笔 / 文字的颜色', value: this.color, onPick: (c) => { if (c) this.color = c; ui.color.querySelector('.glyph').style.color = this.color; } }))),
        tb.sep(),
        tb.group(b({ icon: 'layout', label: '页面管理', title: '旋转、删除、排序、提取、插入页面', onClick: () => this.pageManager() }),
          b({ icon: 'stamp', title: '水印与页码', caret: true, onClick: (e, btn) => QY.menu(btn, [{ label: '添加文字水印…', onClick: () => this.watermark() }, { label: '添加页码…', onClick: () => this.pageNumbers() }, { sep: true }, { label: '合并其他 PDF 到末尾…', onClick: () => this.appendPdf() }]) })));
      ui.color.querySelector('.glyph').style.color = this.color;
      this.thumbs = h('div', { class: 'pdf-thumbs', hidden: true });
      this.viewer = h('div', { class: 'pdf-viewer', tabIndex: 0 });
      this.stat = h('span', { class: 'grow' });
      el.append(this.toolbar, h('div', { class: 'pdf-body' }, this.thumbs, this.viewer), h('div', { class: 'statusbar' }, this.stat, h('span', { text: '选中批注后按 Delete 删除 · Ctrl+滚轮缩放' })));
      this.bind();
      this.setTool('select');
    }

    /* ---------- 加载与渲染 ---------- */
    async load(bytes) {
      await QY.need('pdfjs');
      const task = this.loader = window.pdfjsLib.getDocument(Object.assign({ data: bytes.slice() }, PDFJS_OPTS));
      const cancelled = new Promise((_, reject) => {
        task.onPassword = async (update, reason) => {
          try {
            const result = await QY.form(reason === 2 ? '密码不正确，请重试' : '这个 PDF 需要密码', [
              { key:'password', label:'打开密码', type:'password' }
            ]);
            if (!result) {
              reject(new Error('已取消打开加密 PDF。'));
              await task.destroy();
            } else update(result.password);
          } catch (e) { reject(e); }
        };
      });
      const doc = await Promise.race([task.promise,cancelled]);
      if (this.closed || this.loader !== task) { await doc.destroy(); throw new Error('操作已取消'); }
      if (doc.numPages > 5000) { await doc.destroy(); throw new Error('PDF 编辑最多支持 5000 页，请先提取所需页面。'); }
      const first = await doc.getPage(1);
      this.releasePages();
      if (this.doc) this.doc.destroy().catch(() => {});
      this.doc = doc; this.bytes = bytes;
      this.n = this.doc.numPages;
      this.pageTotal.textContent = '/ ' + this.n;
      this.textCache = {};
      this.base = first.getViewport({ scale: 1 });
      await this.layoutPages();
    }
    calcScale() {
      const vw = this.viewer.clientWidth - 40, vh = this.viewer.clientHeight - 30;
      if (this.fit === 'width' && vw > 100) this.scale = QY.clamp(vw / this.base.width, 0.2, 4);
      else if (this.fit === 'page' && vw > 100) this.scale = QY.clamp(Math.min(vw / this.base.width, vh / this.base.height), 0.2, 4);
    }
    async layoutPages() {
      const keep = this.cur;
      this.calcScale();
      if (this.io) this.io.disconnect();
      this.viewer.textContent = '';
      this.pages = [];
      this.io = new IntersectionObserver((ents) => { ents.forEach((en) => { const p = this.pages[+en.target.dataset.i]; if (p?.el !== en.target) return; p.visible = en.isIntersecting; if (p.visible) this.renderPage(p); else if (p.rendering) this.releasePage(p); }); this.trim(); }, { root: this.viewer, rootMargin: '600px 0px' });
      // 先用第一页尺寸占位，逐页读取真实尺寸
      for (let i = 0; i < this.n; i++) {
        const el = h('div', { class: 'pdf-page', dataset: { i }, style: { width: this.base.width * this.scale + 'px', height: this.base.height * this.scale + 'px' } });
        this.viewer.append(el);
        this.pages.push({ i, el, rendered: false, visible: false });
      }
      // Only the visible neighbourhood needs actual page objects. Other pages
      // use the first page's dimensions until the user scrolls close to them.
      this.pages.forEach((p) => this.io.observe(p.el));
      this.goPage(Math.min(keep, this.n), true);
      if (!this.thumbs.hidden) this.renderThumbs();
      this.updateStat();
    }
    releasePage(p) {
      p.epoch = (p.epoch || 0) + 1;
      p.task?.cancel(); p.layer?.cancel();
      p.el.replaceChildren();
      if (p.cv) p.cv.width = p.cv.height = 0;
      p.task = p.layer = p.cv = p.tl = p.al = p.page = null;
      p.rendered = p.rendering = false;
      this.hitRanges?.delete(p.i);
    }
    releasePages() {
      this.io?.disconnect(); this.tio?.disconnect();
      this.pages.forEach(p => this.releasePage(p));
      this.hitRanges?.clear();
      window.CSS?.highlights?.delete('qy-pdf-find');
    }
    async renderPage(p) {
      if (this.paused || this.closed || p.rendered || p.rendering) return;
      p.rendering = true;
      const epoch = p.epoch = (p.epoch || 0) + 1;
      try {
        const page = await this.doc.getPage(p.i + 1);
        if (p.epoch !== epoch) return;
        p.page = page;
        p.vp1 = page.getViewport({ scale: 1 });
        const scale = this.scale, vp = page.getViewport({ scale });
        p.el.style.width = vp.width + 'px'; p.el.style.height = vp.height + 'px';
        const dpr = Math.min(window.devicePixelRatio || 1, 2.5,
          Math.sqrt(6000000 / (vp.width * vp.height)), 16384 / vp.width, 16384 / vp.height);
        const cv = p.cv = h('canvas', {
          width: Math.max(1, Math.floor(vp.width * dpr)), height: Math.max(1, Math.floor(vp.height * dpr)),
          style: { width: vp.width + 'px', height: vp.height + 'px' }
        });
        const tl = h('div', { class: 'textLayer' }), al = h('div', { class: 'pdf-annots' });
        tl.style.setProperty('--scale-factor', scale);
        tl.style.setProperty('--total-scale-factor', scale * (vp.userUnit || 1));
        p.task = page.render({ canvasContext: cv.getContext('2d'), viewport: vp, transform: dpr !== 1 ? [dpr, 0, 0, dpr, 0, 0] : null });
        await p.task.promise;
        if (p.epoch !== epoch) return;
        p.task = null;
        p.el.replaceChildren(cv, tl, al);
        p.tl = tl; p.al = al; p.rendered = true;
        this.drawAnnots(p);
        p.layer = new window.pdfjsLib.TextLayer({ textContentSource: page.streamTextContent(), container: tl, viewport: vp });
        await p.layer.render();
        if (p.epoch !== epoch) return;
        p.layer = null;
        if (this.searchQ) this.markHits(p);
      } catch (e) {
        if (p.epoch === epoch) {
          if (!p.rendered) p.el.textContent = '此页无法渲染，请检查文件。';
          console.warn('页面渲染失败', e);
        }
      } finally {
        if (p.epoch === epoch) p.rendering = false;
        this.trim();
      }
    }
    trim() {
      const live = this.pages.filter((p) => p.rendered);
      if (live.length <= 8) return;
      live.filter((p) => !p.visible).sort((a, b) => Math.abs(b.i + 1 - this.cur) - Math.abs(a.i + 1 - this.cur))
          .slice(0, live.length - 8).forEach(p => this.releasePage(p));
      this.refreshHighlights();
    }
    setZoom(v) {
      if (v === 'width' || v === 'page') { this.fit = v; this.ui.zoom.setValue(v); }
      else { this.fit = null; const pct = QY.clamp(Math.round(v), 20, 400); this.scale = pct / 100 * 1.333; this.ui.zoom.setValue(pct, pct + '%'); }
      this.rescale();
    }
    rescale() {
      const top = this.pages[this.cur - 1], ratio = top ? (this.viewer.scrollTop - top.el.offsetTop) / Math.max(1, top.el.offsetHeight) : 0;
      this.calcScale();
      this.pages.forEach((p) => { this.releasePage(p); const v = p.vp1 || this.base; p.el.style.width = v.width * this.scale + 'px'; p.el.style.height = v.height * this.scale + 'px'; });
      if (top) this.viewer.scrollTop = top.el.offsetTop + ratio * top.el.offsetHeight;
      this.pages.filter((p) => p.visible).forEach((p) => this.renderPage(p));
      this.updateStat();
    }
    goPage(n, instant) { n = QY.clamp(n, 1, this.n || 1); const p = this.pages[n - 1]; if (!p) return; this.viewer.scrollTo({ top: p.el.offsetTop - 10, behavior: instant ? 'auto' : 'smooth' }); this.cur = n; this.pageInp.value = n; }
    updateStat() { this.stat.textContent = '共 ' + this.n + ' 页　' + Math.round(this.scale / 1.333 * 100) + '%　' + QY.fmtSize(this.bytes.length) + (this.annotCount() ? '　可编辑批注 ' + this.annotCount() + ' 处' : ''); }
    annotCount() { let c = 0; for (const k in this.annots) c += this.annots[k].length; return c; }

    /* ---------- 缩略图 ---------- */
    toggleSide() { this.thumbs.hidden = !this.thumbs.hidden; this.ui.side.classList.toggle('on', !this.thumbs.hidden); if (!this.thumbs.hidden) this.renderThumbs(); if (this.fit) this.rescale(); }
    renderThumbs() {
      this.thumbs.textContent = '';
      if (this.tio) this.tio.disconnect();
      this.tio = new IntersectionObserver((ents) => ents.forEach(async (en) => {
        if (!en.isIntersecting || en.target.dataset.done) return;
        en.target.dataset.done = '1';
        try {
        const page = await this.doc.getPage(+en.target.dataset.i + 1), box = page.getViewport({scale:1});
        if (!en.target.isConnected || this.paused || this.closed) return;
        const vp = page.getViewport({ scale: Math.min(130 / box.width, 520 / box.height) });
        const cv = h('canvas', { width: Math.floor(vp.width), height: Math.floor(vp.height) });
        await page.render({ canvasContext: cv.getContext('2d'), viewport: vp }).promise;
        if (en.target.isConnected) en.target.querySelector('.pdf-tbox').replaceChildren(cv);
        } catch { delete en.target.dataset.done; }
      }), { root: this.thumbs, rootMargin: '300px 0px' });
      for (let i = 0; i < this.n; i++) {
        const v = (this.pages[i] && this.pages[i].vp1) || this.base;
        const t = h('div', { class: 'pdf-thumb' + (i + 1 === this.cur ? ' on' : ''), dataset: { i }, onClick: () => this.goPage(i + 1, true) }, h('div', { class: 'pdf-tbox', style: { width: '130px', height: Math.min(520,130 * v.height / v.width) + 'px' } }), h('span', { text: i + 1 }));
        this.thumbs.append(t); this.tio.observe(t);
      }
    }

    /* ---------- 批注 ---------- */
    pushUndo() {
      this.aUndo.push(JSON.stringify(this.annots));
      while (this.aUndo.length > 60 || (this.aUndo.length > 1 && this.aUndo.reduce((n,x)=>n+x.length,0) > 24000000)) this.aUndo.shift();
    }
    async undo() {
      if (this.transforming || this.exporting) return QY.toast('正在处理文件，请稍后再试。');
      if (this.aUndo.length) { this.annots = JSON.parse(this.aUndo.pop()); this.selA = null; this.pages.forEach((p) => p.rendered && this.drawAnnots(p)); this.updateStat(); this.tab.setDirty(); return; }
      if (this.history.length) {
        this.transforming=true; this.tab.el.inert=true;
        try {
          const prev = this.history.at(-1);
          await this.load(prev.bytes);
          this.annots = prev.annots; this.history.pop(); this.selA=null;
          this.updateStat(); this.tab.setDirty(); QY.toast('已撤销上一步页面操作');
        } finally { this.transforming=false; this.tab.el.inert=false; }
        return;
      }
      QY.toast('没有可以撤销的操作');
    }
    addAnnot(i, a) { this.pushUndo(); a.id = QY.uid(); (this.annots[i] = this.annots[i] || []).push(a); this.tab.setDirty(); this.drawAnnots(this.pages[i]); this.updateStat(); return a; }
    drawAnnots(p) {
      if (!p || !p.al) return;
      const s = this.scale, al = p.al;
      al.textContent = '';
      (this.annots[p.i] || []).forEach((a) => {
        let n;
        const pos = { left: a.x * s + 'px', top: a.y * s + 'px', width: a.w * s + 'px', height: a.h * s + 'px' };
        if (a.type === 'hl') n = h('div', { class: 'pa pa-hl', style: Object.assign({ background: a.color }, pos) });
        else if (a.type === 'box') n = h('div', { class: 'pa pa-box', style: Object.assign({ background: a.color || '#fff' }, pos) });
        else if (a.type === 'img' || a.type === 'text') n = h('div', { class: 'pa pa-img', style: pos }, h('img', { src: a.src, draggable: false, alt: '' }), h('i', { class: 'pa-grip' }));
        else if (a.type === 'ink') {
          n = h('div', { class: 'pa pa-ink', style: { left: 0, top: 0, width: '100%', height: '100%' } });
          n.innerHTML = '<svg width="100%" height="100%"><polyline fill="none" stroke="' + a.color + '" stroke-width="' + a.width * s + '" stroke-linecap="round" stroke-linejoin="round" points="' + a.pts.map((q) => (q[0] * s).toFixed(1) + ',' + (q[1] * s).toFixed(1)).join(' ') + '"/></svg>';
        }
        if (!n) return;
        n.dataset.id = a.id;
        if (this.selA === a.id) n.classList.add('sel');
        al.append(n);
      });
    }
    setTool(k) {
      this.tool = k;
      for (const t in TOOLS) this.ui['t_' + t].classList.toggle('on', t === k);
      this.viewer.dataset.tool = k;
      if (k === 'hl') { // 已经选中文字时，直接把选区高亮
        const sel = getSelection();
        if (sel.rangeCount && !sel.isCollapsed && this.viewer.contains(sel.anchorNode)) {
          const rects = [...sel.getRangeAt(0).getClientRects()].filter((r) => r.width > 1 && r.height > 1);
          let added = 0;
          this.pushUndo(); const mark = this.aUndo.length;
          rects.forEach((r) => { const p = this.pages.find((x) => { const b = x.el.getBoundingClientRect(); return r.top >= b.top - 2 && r.bottom <= b.bottom + 2; }); if (!p) return; const b = p.el.getBoundingClientRect(); const a = { type: 'hl', x: (r.left - b.left) / this.scale, y: (r.top - b.top) / this.scale, w: r.width / this.scale, h: r.height / this.scale, color: this.color, id: QY.uid() }; (this.annots[p.i] = this.annots[p.i] || []).push(a); added++; });
          if (added) { sel.removeAllRanges(); this.aUndo.length = mark; this.pages.forEach((p) => p.rendered && this.drawAnnots(p)); this.tab.setDirty(); this.updateStat(); this.setTool('select'); QY.toast('已高亮选中的文字'); } else this.aUndo.pop();
        }
      }
    }
    placeImage(src, wPt) {
      QY.loadImage(src).then((im) => {
        const p = this.pages[this.cur - 1], v = p.vp1 || this.base;
        const w = Math.min(wPt || 180, v.width * 0.6), hh = w * im.naturalHeight / im.naturalWidth;
        const viewTop = (this.viewer.scrollTop - p.el.offsetTop) / this.scale;
        const a = this.addAnnot(p.i, { type: 'img', src, x: (v.width - w) / 2, y: QY.clamp(viewTop + (this.viewer.clientHeight / this.scale - hh) / 2, 0, Math.max(0, v.height - hh)), w, h: hh });
        this.selA = a.id; this.setTool('select'); this.drawAnnots(p);
        QY.toast('已放到当前页，拖动可移动，拖右下角可缩放');
      });
    }
    async signature() {
      const cv = h('canvas', { class: 'sign-pad', width: 900, height: 360 });
      const g = cv.getContext('2d'); g.lineWidth = 5; g.lineCap = 'round'; g.lineJoin = 'round'; g.strokeStyle = '#111';
      let down = false, any = false;
      const pt = (e) => { const r = cv.getBoundingClientRect(); return [(e.clientX - r.left) * cv.width / r.width, (e.clientY - r.top) * cv.height / r.height]; };
      cv.addEventListener('pointerdown', (e) => { down = true; cv.setPointerCapture(e.pointerId); g.beginPath(); g.moveTo(...pt(e)); });
      cv.addEventListener('pointermove', (e) => { if (!down) return; any = true; g.lineTo(...pt(e)); g.stroke(); });
      cv.addEventListener('pointerup', () => { down = false; });
      const ok = await QY.dialog({ title: '手写签名', width: 520, content: h('div', null, h('div', { class: 'muted', text: '在下面的区域用鼠标或触控笔写下签名' }), cv),
        buttons: [{ label: '清空', onClick: () => { g.clearRect(0, 0, cv.width, cv.height); any = false; return false; } }, { label: '取消', value: null }, { label: '使用这个签名', primary: true, onClick: () => (any ? true : (QY.toast('请先写下签名'), false)) }] });
      if (!ok) return;
      // 裁掉四周空白
      const d = g.getImageData(0, 0, cv.width, cv.height).data; let x0 = cv.width, y0 = cv.height, x1 = 0, y1 = 0;
      for (let y = 0; y < cv.height; y += 2) for (let x = 0; x < cv.width; x += 2) if (d[(y * cv.width + x) * 4 + 3] > 10) { if (x < x0) x0 = x; if (x > x1) x1 = x; if (y < y0) y0 = y; if (y > y1) y1 = y; }
      const c2 = document.createElement('canvas'); c2.width = Math.max(4, x1 - x0 + 16); c2.height = Math.max(4, y1 - y0 + 16);
      c2.getContext('2d').drawImage(cv, x0 - 8, y0 - 8, c2.width, c2.height, 0, 0, c2.width, c2.height);
      this.placeImage(c2.toDataURL('image/png'), 150);
    }

    bind() {
      const v = this.viewer;
      v.addEventListener('scroll', () => {
        const mid = v.scrollTop + v.clientHeight * 0.35;
        let lo = 0, hi = this.pages.length - 1;
        while (lo < hi) { const m = (lo + hi + 1) >> 1; if (this.pages[m].el.offsetTop <= mid) lo = m; else hi = m - 1; }
        if (lo + 1 !== this.cur) { this.cur = lo + 1; if (document.activeElement !== this.pageInp) this.pageInp.value = this.cur; if (!this.thumbs.hidden) { [...this.thumbs.children].forEach((t, i) => t.classList.toggle('on', i === lo)); const t = this.thumbs.children[lo]; if (t) t.scrollIntoView({ block: 'nearest' }); } }
      }, { passive: true });
      v.addEventListener('wheel', (e) => { if (!e.ctrlKey) return; e.preventDefault(); clearTimeout(this._zt); this._zacc = (this._zacc || 1) * (e.deltaY < 0 ? 1.1 : 1 / 1.1); this._zt = setTimeout(() => { const f = this._zacc; this._zacc = 1; this.setZoom(this.scale / 1.333 * 100 * f); }, 60); }, { passive: false });
      this.ro = new ResizeObserver(() => { if (!this.fit || !this.doc) return; clearTimeout(this._rt); this._rt = setTimeout(() => { const old = this.scale; this.calcScale(); if (Math.abs(old - this.scale) > 0.01) { this.scale = old; this.rescale(); } }, 150); });
      this.ro.observe(v);
      v.addEventListener('keydown', (e) => {
        const ctrl = e.ctrlKey || e.metaKey;
        if (ctrl && e.key.toLowerCase() === 'f') { e.preventDefault(); this.search(); }
        else if (ctrl && e.key.toLowerCase() === 'z') { e.preventDefault(); this.undo(); }
        else if ((e.key === 'Delete' || e.key === 'Backspace') && this.selA) { e.preventDefault(); this.pushUndo(); for (const k in this.annots) this.annots[k] = this.annots[k].filter((a) => a.id !== this.selA); this.selA = null; this.pages.forEach((p) => p.rendered && this.drawAnnots(p)); this.tab.setDirty(); this.updateStat(); }
        else if (e.key === 'Escape') { this.setTool('select'); this.selA = null; this.pages.forEach((p) => p.rendered && this.drawAnnots(p)); }
        else if (e.key === 'PageDown' || e.key === 'ArrowRight') { e.preventDefault(); this.goPage(this.cur + 1, true); }
        else if (e.key === 'PageUp' || e.key === 'ArrowLeft') { e.preventDefault(); this.goPage(this.cur - 1, true); }
        else if (e.key === 'Home') this.goPage(1, true); else if (e.key === 'End') this.goPage(this.n, true);
      });
      v.addEventListener('mousedown', (e) => {
        if (e.button !== 0) return;
        const pel = e.target.closest('.pdf-page'); if (!pel) return;
        const p = this.pages[+pel.dataset.i], s = this.scale;
        const loc = (ev) => { const b = pel.getBoundingClientRect(); return [(ev.clientX - b.left) / s, (ev.clientY - b.top) / s]; };
        const drag = (mv, up) => { const m = (ev) => { ev.preventDefault(); mv(ev); }; const u = (ev) => { document.removeEventListener('mousemove', m); document.removeEventListener('mouseup', u); up && up(ev); }; document.addEventListener('mousemove', m); document.addEventListener('mouseup', u); };
        const pa = e.target.closest('.pa');
        if (pa && this.tool === 'select') {
          e.preventDefault(); v.focus({ preventScroll: true });
          const a = (this.annots[p.i] || []).find((x) => x.id === pa.dataset.id); if (!a) return;
          this.selA = a.id; this.drawAnnots(p);
          if (a.type === 'ink') return;
          const [sx, sy] = loc(e), o = Object.assign({}, a), grip = e.target.classList.contains('pa-grip'); let moved = false;
          drag((ev) => { const [x, y] = loc(ev); if (!moved) { this.pushUndo(); moved = true; } if (grip) { a.w = Math.max(8, o.w + x - sx); a.h = a.type === 'hl' || a.type === 'box' ? Math.max(4, o.h + y - sy) : a.w * o.h / o.w; } else { a.x = o.x + x - sx; a.y = o.y + y - sy; } this.drawAnnots(p); }, () => { if (moved) this.tab.setDirty(); });
          return;
        }
        if (this.tool === 'select') { if (this.selA) { this.selA = null; this.drawAnnots(p); } return; }
        e.preventDefault(); v.focus({ preventScroll: true });
        const [sx, sy] = loc(e);
        if (this.tool === 'text') { this.addText(p, sx, sy); return; }
        if (this.tool === 'ink') {
          const pts = [[sx, sy]]; const tmp = { type: 'ink', pts, color: this.color === '#ffd43b' ? '#e03131' : this.color, width: 2, id: 'tmp' };
          (this.annots[p.i] = this.annots[p.i] || []).push(tmp);
          drag((ev) => { pts.push(loc(ev)); this.drawAnnots(p); }, () => { this.annots[p.i] = this.annots[p.i].filter((x) => x !== tmp); if (pts.length > 1) this.addAnnot(p.i, { type: 'ink', pts, color: tmp.color, width: 2 }); else this.drawAnnots(p); });
          return;
        }
        const tmp = { type: this.tool, x: sx, y: sy, w: 0, h: 0, color: this.tool === 'box' ? '#ffffff' : this.color, id: 'tmp' };
        (this.annots[p.i] = this.annots[p.i] || []).push(tmp);
        drag((ev) => { const [x, y] = loc(ev); tmp.x = Math.min(sx, x); tmp.y = Math.min(sy, y); tmp.w = Math.abs(x - sx); tmp.h = Math.abs(y - sy); this.drawAnnots(p); }, () => { this.annots[p.i] = this.annots[p.i].filter((x) => x !== tmp); if (tmp.w > 3 && tmp.h > 3) this.addAnnot(p.i, { type: tmp.type, x: tmp.x, y: tmp.y, w: tmp.w, h: tmp.h, color: tmp.color }); else this.drawAnnots(p); });
      });
    }
    async addText(p, x, y) {
      const v = await QY.form('添加文字', [{ key: 'text', label: '内容', type: 'textarea', rows: 3 }, { key: 'size', label: '字号（磅）', type: 'number', value: this.lastSize || 12, min: 6, max: 96 }, { key: 'bold', label: '加粗', type: 'checkbox' }]);
      if (!v || !v.text.trim()) return;
      this.lastSize = v.size || 12;
      const color = this.color === '#ffd43b' ? '#000000' : this.color;
      let im;
      try { im = textToImage(v.text, this.lastSize, color, v.bold); }
      catch (error) { QY.toast(error.message); return; }
      const a = this.addAnnot(p.i, { type: 'text', src: im.url, x, y: y - im.h / 2, w: im.w, h: im.h });
      this.selA = a.id; this.setTool('select'); this.drawAnnots(p);
    }

    /* 把批注写进 PDF，返回新的字节 */
    async bake() {
      if (!this.annotCount()) return this.bytes;
      const L = (await QY.need('pdflib'), window.PDFLib);
      const doc = await loadLib(this.bytes);
      const pages = doc.getPages();
      for (const k in this.annots) {
        const list = this.annots[k]; if (!list.length) continue;
        const page = pages[+k], pp = await this.doc.getPage(+k + 1), vp = pp.getViewport({ scale: 1 }), rot = (pp.rotate % 360 + 360) % 360;
        const P = (x, y) => vp.convertToPdfPoint(x, y);
        for (const a of list) {
          if (a.type === 'hl' || a.type === 'box') {
            const pts = [P(a.x, a.y), P(a.x + a.w, a.y + a.h)];
            const x = Math.min(pts[0][0], pts[1][0]), y = Math.min(pts[0][1], pts[1][1]), w = Math.abs(pts[0][0] - pts[1][0]), hh = Math.abs(pts[0][1] - pts[1][1]);
            page.drawRectangle(a.type === 'hl' ? { x, y, width: w, height: hh, color: rgbOf(L, a.color), opacity: 0.38, blendMode: L.BlendMode.Multiply } : { x, y, width: w, height: hh, color: rgbOf(L, a.color || '#ffffff') });
          } else if (a.type === 'ink') {
            for (let i = 1; i < a.pts.length; i++) { const s = P(a.pts[i - 1][0], a.pts[i - 1][1]), e = P(a.pts[i][0], a.pts[i][1]); page.drawLine({ start: { x: s[0], y: s[1] }, end: { x: e[0], y: e[1] }, thickness: a.width, color: rgbOf(L, a.color), lineCap: L.LineCapStyle.Round }); }
          } else {
            const img = await embedImage(doc, a.src), o = P(a.x, a.y + a.h);
            page.drawImage(img, { x: o[0], y: o[1], width: a.w, height: a.h, rotate: L.degrees(rot) });
          }
        }
      }
      return doc.save();
    }
    /* 所有会改动页面结构的操作都走这里：先固化批注，再变换，然后重新载入 */
    async transform(fn, msg) {
      if (this.exporting || this.transforming) return QY.toast('正在处理文件，请稍后再试。');
      this.transforming = true;
      this.tab.el.inert = true;
      try {
        const baked = await this.bake();
        const out = await fn(baked);
        if (!out || this.closed) return;
        const snapshot = { bytes: this.bytes, annots: this.annots };
        await this.load(out instanceof Uint8Array ? out : new Uint8Array(out));
        this.history.push(snapshot);
        while (this.history.length > 6 || this.history.reduce((size, old) => size + old.bytes.length, 0) > 134217728) this.history.shift();
        this.annots = {}; this.aUndo = []; this.selA = null; this.updateStat();
        this.tab.setDirty();
        if (msg) QY.toast(msg, 'ok');
      } catch (e) { console.error(e); QY.alert(e.message || String(e), '操作失败'); }
      finally { this.transforming = false; this.tab.el.inert = false; }
    }
    async appendPdf() {
      const files = await QY.pickFiles('.pdf,application/pdf', true);
      if (!files.length) return;
      this.transform(async (b) => tools.merge([b].concat(files)), '已合并 ' + files.length + ' 个文件');
    }
    async watermark() {
      const v = await QY.form('文字水印', [{ key: 'text', label: '水印文字', value: '内部资料 请勿外传' }, { key: 'size', label: '字号（磅）', type: 'number', value: 42, min: 8, max: 200 }, { key: 'op', label: '不透明度（%）', type: 'number', value: 18, min: 3, max: 100 }, { key: 'ang', label: '倾斜角度', type: 'number', value: 35, min: -90, max: 90 }, { key: 'color', label: '颜色', type: 'color', value: '#c92a2a' }]);
      if (!v || !v.text.trim()) return;
      this.transform(async (b) => {
        const doc = await loadLib(b), L = window.PDFLib, im = textToImage(v.text, v.size || 42, v.color, true), img = await embedImage(doc, im.url);
        doc.getPages().forEach((page) => {
          const { width, height } = page.getSize(), th = ((v.ang || 0) + page.getRotation().angle) * Math.PI / 180;
          const cx = width / 2, cy = height / 2, dx = im.w / 2, dy = im.h / 2;
          page.drawImage(img, { x: cx - (dx * Math.cos(th) - dy * Math.sin(th)), y: cy - (dx * Math.sin(th) + dy * Math.cos(th)), width: im.w, height: im.h, rotate: L.degrees((v.ang || 0) + page.getRotation().angle), opacity: QY.clamp((v.op || 18) / 100, 0.03, 1) });
        });
        return doc.save();
      }, '已添加水印');
    }
    async pageNumbers() {
      const v = await QY.form('添加页码', [{ key: 'fmt', label: '格式', type: 'select', value: 'n/m', options: [['n', '1'], ['n/m', '1 / 10'], ['cn', '第 1 页'], ['cnm', '第 1 页 共 10 页']] }, { key: 'pos', label: '位置', type: 'select', value: 'c', options: [['c', '页脚居中'], ['r', '页脚靠右'], ['l', '页脚靠左']] }, { key: 'start', label: '起始页码', type: 'number', value: 1, min: 0 }, { key: 'size', label: '字号（磅）', type: 'number', value: 10, min: 6, max: 30 }]);
      if (!v) return;
      this.transform(async (b) => {
        const doc = await loadLib(b), pages = doc.getPages(), total = pages.length + (v.start ?? 1) - 1;
        for (let i = 0; i < pages.length; i++) {
          const n = i + (v.start ?? 1), page = pages[i];
          const source = await this.doc.getPage(i + 1), view = source.getViewport({scale:1});
          const txt = v.fmt === 'n' ? String(n) : v.fmt === 'n/m' ? n + ' / ' + total : v.fmt === 'cn' ? '第 ' + n + ' 页' : '第 ' + n + ' 页 共 ' + total + ' 页';
          const im = textToImage(txt, v.size || 10, '#333333'), img = await embedImage(doc, im.url);
          const width = view.width;
          const x = v.pos === 'c' ? (width - im.w) / 2 : v.pos === 'r' ? width - im.w - 40 : 40;
          const corner = view.convertToPdfPoint(x, view.height - 24);
          page.drawImage(img, { x:corner[0], y:corner[1], width:im.w, height:im.h, rotate:window.PDFLib.degrees(page.getRotation().angle) });
        }
        return doc.save();
      }, '已添加页码');
    }

    /* ---------- 页面管理 ---------- */
    async pageManager() {
      let items = Array.from({ length: this.n }, (_, i) => ({ src: i, rot: 0 }));
      const picked = new Set();
      this._pmLast = null;
      const grid = h('div', { class: 'pm-grid' }), info = h('span', { class: 'muted' });
      const thumbCache = {};
      const thumb = async (src, box) => {
        if (src < 0) return;
        if (!thumbCache[src]) {
          const page=await this.doc.getPage(src+1), size=page.getViewport({scale:1});
          const vp=page.getViewport({scale:Math.min(110/size.width,440/size.height)});
          const cv=document.createElement('canvas'); cv.width=vp.width; cv.height=vp.height;
          await page.render({canvasContext:cv.getContext('2d'),viewport:vp}).promise;
          thumbCache[src]=cv.toDataURL('image/jpeg',0.7); cv.width=cv.height=0;
        }
        box.style.backgroundImage = 'url(' + thumbCache[src] + ')';
      };
      const obs = new IntersectionObserver((ents) => ents.forEach((en) => { if (en.isIntersecting && !en.target.dataset.done) { en.target.dataset.done = '1'; thumb(+en.target.dataset.src, en.target.firstChild).catch(() => {}); } }), { root: grid, rootMargin: '200px' });
      const draw = () => {
        obs.disconnect();
        grid.textContent = '';
        items.forEach((it, i) => {
          const card = h('div', { class: 'pm-card' + (picked.has(it) ? ' on' : ''), draggable: true, dataset: { src: it.src },
            onClick: (e) => { if (e.shiftKey && this._pmLast != null) { const a = Math.min(this._pmLast, i), b = Math.min(items.length-1, Math.max(this._pmLast, i)); for (let k = a; k <= b; k++) picked.add(items[k]); } else if (picked.has(it)) picked.delete(it); else picked.add(it); this._pmLast = i; draw(); },
            onDragstart: (e) => { e.dataTransfer.setData('text/qy-page', String(i)); },
            onDragover: (e) => { e.preventDefault(); },
            onDrop: (e) => { e.preventDefault(); e.stopPropagation(); const from = +e.dataTransfer.getData('text/qy-page'); if (!e.dataTransfer.types.includes('text/qy-page') || !Number.isInteger(from) || from < 0 || from >= items.length || from === i) return; const [m] = items.splice(from, 1); items.splice(i, 0, m); draw(); },
          }, h('div', { class: 'pm-img', style: { transform: 'rotate(' + it.rot + 'deg)' } }), h('span', { text: (i + 1) + (it.src < 0 ? '（空白）' : it.src !== i ? '（原第 ' + (it.src + 1) + ' 页）' : '') }));
          grid.append(card); obs.observe(card);
        });
        info.textContent = '共 ' + items.length + ' 页，已选 ' + picked.size + ' 页。单击选择，Shift 连选，拖动可调整顺序。';
      };
      const need = () => { if (!picked.size) { QY.toast('请先单击选择页面'); return false; } return true; };
      const build = async (list, baked, source) => {
        const src = source || await loadLib(baked), L = window.PDFLib, out = await L.PDFDocument.create();
        const ids = list.filter(it => it.src >= 0).map(it => it.src);
        const copied = ids.length ? await out.copyPages(src,ids) : [];
        let k = 0;
        for (const item of list) {
          const pg = item.src < 0 ? out.addPage([595.28,841.89]) : out.addPage(copied[k++]);
          if (item.rot) pg.setRotation(L.degrees((pg.getRotation().angle + item.rot) % 360));
        }
        return out.save();
      };
      const bar = h('div', { class: 'pm-bar' },
        h('button', { class: 'btn sm', onClick: () => {
          if (items.length >= 5000) return QY.toast('最多支持 5000 页');
          const i = picked.size ? items.findLastIndex(it => picked.has(it)) + 1 : items.length;
          items.splice(i, 0, {src:-1,rot:0}); picked.clear(); picked.add(items[i]);
          this._pmLast = i; draw(); grid.children[i]?.scrollIntoView({block:'nearest'});
        } }, '插入空白页'),
        h('button', { class: 'btn sm', onClick: () => { if (need()) { picked.forEach((it) => { it.rot = (it.rot + 270) % 360; }); draw(); } } }, '左转 90°'),
        h('button', { class: 'btn sm', onClick: () => { if (need()) { picked.forEach((it) => { it.rot = (it.rot + 90) % 360; }); draw(); } } }, '右转 90°'),
        h('button', { class: 'btn sm danger', onClick: () => { if (!need()) return; if (picked.size >= items.length) { QY.toast('至少要保留一页'); return; } items = items.filter((it) => !picked.has(it)); picked.clear(); draw(); } }, '删除'),
        h('button', { class: 'btn sm', onClick: async () => { if (!need()) return; const bytes = await build(items.filter((it) => picked.has(it)), await this.bake()); QY.openTab('pdf', { name: QY.baseName(this.tab.title) + '-提取.pdf', data: new Uint8Array(bytes) }); QY.toast('已提取到新标签页'); } }, '提取为新文件'),
        h('button', { class: 'btn sm', onClick: () => { if (picked.size === items.length) picked.clear(); else items.forEach((it) => picked.add(it)); draw(); } }, '全选 / 取消'),
        h('button', { class: 'btn sm', onClick: () => { const odd = items.filter((_, i) => i % 2 === 0); picked.clear(); odd.forEach((it) => picked.add(it)); draw(); } }, '选奇数页'),
        h('button', { class: 'btn sm', onClick: () => { items.reverse(); draw(); } }, '倒序'),
        h('button', { class:'btn sm', onClick:async (e) => {
          const button=e.currentTarget, list=items.map(it=>({...it})), base=QY.baseName(this.tab.title);
          button.disabled=true;
          try {
            await QY.need('jszip');
            const src=await loadLib(await this.bake()), zip=new window.JSZip();
            let total=0;
            for (const [i,item] of list.entries()) {
              if (this.closed || !button.isConnected) return;
              const bytes=await build([item],null,src);
              total+=bytes.length;
              if (total>256*1024*1024) throw Error('拆分结果超过 256 MB，请分批提取。');
              zip.file(base+'-第'+(i+1)+'页.pdf',bytes);
              if (i%10===9) await new Promise(resolve=>setTimeout(resolve,0));
            }
            const blob=await zip.generateAsync({type:'blob'});
            if (this.closed || !button.isConnected) return;
            const result=await QY.saveBlob(blob,base+'-拆分.zip');
            if (result) QY.toast('已导出 '+result.name,'ok');
          } catch (error) { QY.toast(error.message,'error'); }
          finally { button.disabled=false; }
        } }, '拆分成单页文件'));
      draw();
      const ok = await QY.dialog({ title: '页面管理', width: 860, content: h('div', null, bar, grid, info), buttons: [{ label: '取消', value: null }, { label: '应用修改', primary: true, value: true }] });
      obs.disconnect();
      if (!ok) return;
      if (items.every((it, i) => it.src === i && !it.rot) && items.length === this.n) return;
      return this.transform((b) => build(items, b), '页面已更新');
    }

    /* ---------- 搜索 ---------- */
    async pageText(i) {
      if (this.textCache[i] == null) { const page = await this.doc.getPage(i + 1), tc = await page.getTextContent(); let s = '', sizes = []; tc.items.forEach((it) => { s += it.str + (it.hasEOL ? '\n' : ''); if (it.str.trim()) sizes.push(it.height); }); this.textCache[i] = s; this.textCache['h' + i] = tc.items; }
      return this.textCache[i];
    }
    markHits(p) {
      const hl = window.CSS && CSS.highlights && window.Highlight ? CSS.highlights : null;
      if (!hl || !p.tl || !this.searchQ) return;
      const needle = this.searchQ.toLowerCase(), ranges = (this.hitRanges = this.hitRanges || new Map());
      const walker = document.createTreeWalker(p.tl, NodeFilter.SHOW_TEXT), nodes = []; let text = '';
      for (let n = walker.nextNode(); n; n = walker.nextNode()) { nodes.push({ n, start: text.length }); text += n.nodeValue; }
      const low = text.toLowerCase(), list = [];
      const locate = (pos) => { let lo = 0, hi = nodes.length - 1; while (lo < hi) { const mid = (lo + hi + 1) >> 1; if (nodes[mid].start <= pos) lo = mid; else hi = mid - 1; } return [nodes[lo].n, pos - nodes[lo].start]; };
      if (nodes.length) for (let i = low.indexOf(needle); i >= 0 && list.length < 5000 && i + needle.length <= text.length; i = low.indexOf(needle, i + needle.length)) { const r = document.createRange(); const [a, ao] = locate(i), [b, bo] = locate(i + needle.length - 1); r.setStart(a, ao); r.setEnd(b, bo + 1); list.push(r); }
      ranges.set(p.i, list);
      this.refreshHighlights();
    }
    refreshHighlights() {
      const hl = window.CSS?.highlights;
      if (!hl || !this.hitRanges || !window.Highlight) return;
      const found = new window.Highlight();
      for (const matches of this.hitRanges.values()) for (const range of matches) found.add(range);
      if (found.size) hl.set('qy-pdf-find', found); else hl.delete('qy-pdf-find');
    }
    search() {
      if (this.findPanel) { this.findPanel.querySelector('input').focus(); return; }
      const q = h('input', { class: 'inp', placeholder: '在文档中搜索', value: getSelection().toString().slice(0, 50).replace(/\n/g, '') }), info = h('span', { class: 'muted' }), list = h('div', { class: 'pdf-hits' });
      let token = 0;
      const run = async () => {
        const needle = q.value.trim(), my = ++token;
        this.searchQ = needle; this.hitRanges = new Map(); list.textContent = '';
        if (window.CSS && CSS.highlights) CSS.highlights.delete('qy-pdf-find');
        if (!needle) { info.textContent = ''; return; }
        info.textContent = '搜索中…';
        let total = 0; const low = needle.toLowerCase();
        for (let i = 0; i < this.n; i++) {
          const t = (await this.pageText(i)).replace(/\n/g, ' ');
          if (my !== token) return;
          const tl = t.toLowerCase(); let c = 0, first = -1;
          for (let k = tl.indexOf(low); k >= 0; k = tl.indexOf(low, k + low.length)) { c++; if (first < 0) first = k; }
          if (c) { total += c; if (list.children.length < 300) list.append(h('button', { class: 'pdf-hit', onClick: () => this.goPage(i + 1, true) }, h('b', { text: '第 ' + (i + 1) + ' 页' + (c > 1 ? '（' + c + ' 处）' : '') }), h('span', { text: '…' + t.slice(Math.max(0, first - 14), first + needle.length + 30) + '…' }))); }
          if (i % 20 === 19) info.textContent = '已搜索 ' + (i + 1) + ' / ' + this.n + ' 页，找到 ' + total + ' 处';
        }
        info.textContent = total ? '共找到 ' + total + ' 处' : '没有找到。如果这是扫描件（图片 PDF），里面没有可搜索的文字。';
        this.pages.forEach((p) => p.rendered && this.markHits(p));
      };
      const close = () => { token++; this.searchQ = ''; this.hitRanges?.clear(); if (window.CSS && CSS.highlights) CSS.highlights.delete('qy-pdf-find'); this.findPanel.remove(); this.findPanel = null; };
      this.findPanel = h('div', { class: 'find-panel' }, h('div', { class: 'find-row' }, q, h('button', { class: 'btn sm primary', onClick: run }, '搜索'), h('button', { class: 'btn sm', onClick: close }, '关闭')), info, list);
      this.findPanel.addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); run(); } else if (e.key === 'Escape') close(); e.stopPropagation(); });
      this.tab.el.append(this.findPanel);
      q.focus(); q.select();
      if (q.value) run();
    }

    /* ---------- 导出 ---------- */
    async exportImages() {
      if (this.exporting || this.transforming) return QY.toast('正在处理文件，请稍后再试。');
      this.exporting = true;
      let temporaryDoc;
      try {
        const zipNeeded = this.n > 1; if (zipNeeded) await QY.need('jszip');
        const zip = zipNeeded ? new window.JSZip() : null, base = QY.baseName(this.tab.title);
        if (this.annotCount()) temporaryDoc = await window.pdfjsLib.getDocument(Object.assign({ data: await this.bake() }, PDFJS_OPTS)).promise;
        const baked = temporaryDoc || this.doc;
        let total = 0;
        for (let i = 1; i <= this.n; i++) {
          if (this.closed) return false;
          if (i % 5 === 1) QY.toast('正在导出第 ' + i + ' / ' + this.n + ' 页…', '', 1500);
          const {blob}=await pageImage(baked,i);
          total += blob.size;
          if (total > 256*1024*1024) throw Error('图片超过 256 MB，请先提取所需页面再导出。');
          if (!zip) { const r = await QY.saveBlob(blob, base + '.png'); if (r) QY.toast('已导出：' + r.name, 'ok'); return !!r; }
          zip.file(base + '-' + String(i).padStart(String(this.n).length, '0') + '.png', blob);
        }
        const r = await QY.saveBlob(await zip.generateAsync({ type: 'blob' }), base + '-图片.zip');
        if (r) QY.toast('已导出 ' + this.n + ' 张图片：' + r.name, 'ok');
        return !!r;
      } catch (e) { console.error(e); QY.alert('导出失败：' + (e.message || e)); return false; }
      finally { this.exporting=false; if (temporaryDoc) await temporaryDoc.destroy(); }
    }
    async allText() { const parts = []; for (let i = 0; i < this.n; i++) parts.push(await this.pageText(i)); return parts; }
    async exportText() {
      const parts = await this.allText();
      if (!parts.join('').trim()) { QY.alert('没有提取到文字。这个 PDF 可能是扫描件（每页是一张图片），需要 OCR 才能识别，本应用暂不支持。'); return; }
      return QY.exportFlow(this.tab, 'txt', () => new Blob([parts.map((t, i) => '【第 ' + (i + 1) + ' 页】\n' + t.trim()).join('\n\n')], { type: 'text/plain' }));
    }
    async toWord() {
      const parts = await this.allText();
      if (!parts.join('').trim()) { QY.alert('没有提取到文字。这个 PDF 可能是扫描件，需要 OCR 才能识别，本应用暂不支持。'); return; }
      let html = '';
      for (let i = 0; i < this.n; i++) {
        const items = this.textCache['h' + i] || [];
        const hs = items.filter((it) => it.str.trim()).map((it) => it.height).sort((a, b) => a - b), med = hs[hs.length >> 1] || 10;
        // 按行聚合，行高明显大于正文的当作标题；行距变大处分段
        let line = '', lh = 0, lastY = null, para = '', out = '';
        const flushPara = () => { if (para.trim()) out += '<p>' + QY.esc(para.trim()) + '</p>'; para = ''; };
        const flushLine = (y) => {
          const t = line; line = '';
          if (!t.trim()) { flushPara(); lastY = y; return; }
          if (lh > med * 1.35 && t.trim().length < 60) { flushPara(); out += (lh > med * 1.8 ? '<h1>' : '<h2>') + QY.esc(t.trim()) + (lh > med * 1.8 ? '</h1>' : '</h2>'); }
          else { if (lastY != null && Math.abs(lastY - y) > med * 2.1) flushPara(); const cjk = /[\u4e00-\u9fff，。；：、]$/.test(para) ; para += (para && !cjk ? ' ' : '') + t.trim(); if (/[。.!?！？：:]$/.test(t.trim()) && t.trim().length < 28) flushPara(); }
          lastY = y; lh = 0;
        };
        items.forEach((it) => { line += it.str; if (it.str.trim()) lh = Math.max(lh, it.height); if (it.hasEOL) flushLine(it.transform[5]); });
        flushLine(lastY); flushPara();
        html += (i ? '<div class="page-break"></div>' : '') + (out || '<p><br></p>');
      }
      QY.openTab('writer', { name: QY.baseName(this.tab.title) + '（转换）', data: { html } });
      QY.toast('已提取文字到新文档。版式、图片和表格线不会保留，请核对内容。', '', 5000);
    }
    async print() {
      if (this.exporting || this.transforming) return QY.toast('正在处理文件，请稍后再试。');
      this.exporting=true;
      const urls=[];
      let temporaryDoc, printed=false;
      try {
        if (this.annotCount()) temporaryDoc=await window.pdfjsLib.getDocument({...PDFJS_OPTS,data:await this.bake()}).promise;
        let total=0, html='', css='@page{margin:0}body{margin:0}img{display:block;break-after:page}img:last-child{break-after:auto}';
        for (let i=1; i<=this.n; i++) {
          if (this.closed) return;
          if (i%10===1 && this.n>3) QY.toast('正在准备打印第 '+i+' / '+this.n+' 页…','',1400);
          const {blob,width,height}=await pageImage(temporaryDoc||this.doc,i,'image/jpeg');
          total+=blob.size;
          if (total>160*1024*1024) throw Error('打印内容过大，请在“页面管理”中分批提取后打印。');
          const url=URL.createObjectURL(blob); urls.push(url);
          css+='@page p'+i+'{size:'+width+'pt '+height+'pt;margin:0}';
          html+='<img src="'+url+'" style="page:p'+i+';width:'+width+'pt;height:'+height+'pt">';
        }
        QY.printHTML(html,css); printed=true;
      } catch (e) { QY.alert('无法打印：' + (e.message || e)); }
      finally {
        this.exporting=false;
        const release=()=>urls.forEach(url=>URL.revokeObjectURL(url));
        if (printed) setTimeout(release,120000); else release();
        if (temporaryDoc) await temporaryDoc.destroy();
      }
    }
    save(saveAs) {
      if (this.transforming) { QY.toast('正在处理页面，请稍后再保存'); return false; }
      // Bake a copy. Cancelling the native picker must leave annotations,
      // undo history, selection and the unmodified backing PDF intact.
      return QY.saveFlow(this.tab, {
        ext:'pdf', saveAs,
        build:async () => new Blob([await this.bake()], { type:'application/pdf' })
      });
    }
    onHide() {
      this.paused = true;
      this.pages.forEach(p => { if (p.rendering) this.releasePage(p); });
      this.tio?.disconnect();
    }
    onShow() {
      const wasPaused = this.paused; this.paused = false;
      if (this.fit && this.doc) { const old = this.scale; this.calcScale(); if (Math.abs(old - this.scale) > 0.01) { this.scale = old; this.rescale(); } }
      if (wasPaused) {
        this.pages.filter(p => p.visible).forEach(p => this.renderPage(p));
        if (!this.thumbs.hidden) this.renderThumbs();
      }
      this.viewer.focus({ preventScroll: true });
    }
    destroy() {
      this.closed = true;
      clearTimeout(this._zt); clearTimeout(this._rt);
      this.ro.disconnect(); this.releasePages();
      this.loader?.destroy().catch(() => {});
    }
  }

  QY.registerModule('pdf', {
    tools,
    async create(tab, src) {
      const app = new PdfApp(tab);
      let bytes;
      if (src.file) bytes = new Uint8Array(await src.file.arrayBuffer());
      else if (src.data) bytes = src.data instanceof Uint8Array ? src.data : new Uint8Array(src.data);
      else {
        await QY.need('pdflib');
        const blank = await window.PDFLib.PDFDocument.create();
        blank.addPage([595.28,841.89]); bytes = await blank.save();
      }
      await app.load(bytes);
      tab.setDirty(!src.file);
      return app;
    },
  });

  /* 图片查看器（顺带提供“转为 PDF”） */
  QY.registerModule('image', {
    async create(tab, src) {
      const url = await QY.blobToDataURL(src.file);
      let zoom = 0, rot = 0;
      const img = h('img', { src: url, alt: src.file.name, draggable: false });
      const wrap = h('div', { class: 'img-view' }, img), stat = h('span', { class: 'grow' });
      const apply = () => { img.style.transform = 'rotate(' + rot + 'deg)'; if (zoom) { img.style.maxWidth = 'none'; img.style.maxHeight = 'none'; img.style.width = img.naturalWidth * zoom + 'px'; } else { img.style.maxWidth = '100%'; img.style.maxHeight = '100%'; img.style.width = ''; } stat.textContent = img.naturalWidth + ' × ' + img.naturalHeight + ' 像素　' + QY.fmtSize(src.file.size) + '　' + (zoom ? Math.round(zoom * 100) + '%' : '适合窗口'); };
      const cur = () => zoom || img.getBoundingClientRect().width / Math.max(1, img.naturalWidth);
      tab.el.append(h('div', { class: 'toolbar' },
        tb.btn({ glyph: '−', title: '缩小', onClick: () => { zoom = Math.max(0.05, cur() / 1.25); apply(); } }), tb.btn({ glyph: '+', title: '放大', onClick: () => { zoom = Math.min(8, cur() * 1.25); apply(); } }),
        tb.btn({ label: '适合窗口', onClick: () => { zoom = 0; apply(); } }), tb.btn({ label: '原始大小', onClick: () => { zoom = 1; apply(); } }), tb.sep(),
        tb.btn({ icon: 'rotate', title: '旋转 90°', onClick: () => { rot = (rot + 90) % 360; apply(); } }), tb.sep(),
        tb.btn({ icon: 'pdf', label: '转为 PDF', onClick: async () => { try { const bytes = await tools.imagesToPdf([src.file]); QY.openTab('pdf', { name: QY.baseName(src.file.name) + '.pdf', data: new Uint8Array(bytes) }); } catch (e) { QY.alert('转换失败：' + (e.message || e)); } } })),
        wrap, h('div', { class: 'statusbar' }, stat));
      await new Promise((r) => { if (img.complete) r(); else { img.onload = r; img.onerror = r; } });
      apply();
      return { destroy() {} };
    },
  });
})();
