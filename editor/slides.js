/* Adapted from 轻页Office (MIT) for homeffice办公. */
/* 轻页 Office — 演示文稿：幻灯片编辑、放映、导出 pptx / PDF */
(function () {
  'use strict';
  const { h, tb } = QY;

  const SLIDE_CSS = `
.sl-slide{position:relative;overflow:hidden;background:#fff;font-family:"Microsoft YaHei","PingFang SC","Segoe UI",sans-serif;color:#000;line-height:1.3;text-align:left;color-scheme:light}
.sl-el{position:absolute;box-sizing:border-box}
.sl-el img{width:100%;height:100%;display:block;user-select:none;-webkit-user-drag:none}
.sl-el svg{position:absolute;left:0;top:0;width:100%;height:100%;overflow:visible}
.sl-text{position:absolute;left:0;top:0;right:0;bottom:0;display:flex;flex-direction:column;box-sizing:border-box;overflow-wrap:break-word;word-break:break-word}
.sl-tx{width:100%;outline:none;min-height:1em}
.sl-tx p{margin:0}.sl-tx ul,.sl-tx ol{margin:0;padding-left:1.4em}
.sl-ph{opacity:.42}
`;
  const THEMES = [
    { name: '简约白', bg: '#ffffff', title: '#1f2329', text: '#3a4150', accent: '#2f6bff' },
    { name: '深海蓝', bg: '#10233f', title: '#ffffff', text: '#d3dcee', accent: '#5b9bff' },
    { name: '松石绿', bg: '#f1f8f5', title: '#0f4a3a', text: '#2e4b43', accent: '#1a9354' },
    { name: '暖阳橙', bg: '#fff8f0', title: '#7a2e0e', text: '#4d3a2f', accent: '#e0620d' },
    { name: '石墨黑', bg: '#1e2126', title: '#ffffff', text: '#cdd2da', accent: '#f2c200' },
    { name: '酒红', bg: '#fbf5f6', title: '#6d1028', text: '#4a3238', accent: '#b3243f' },
  ];
  const FONTS = [['', '默认字体'], ['微软雅黑', '微软雅黑'], ['宋体', '宋体'], ['黑体', '黑体'], ['楷体', '楷体'], ['仿宋', '仿宋'], ['Arial', 'Arial'], ['Times New Roman', 'Times New Roman'], ['Georgia', 'Georgia'], ['Consolas', 'Consolas']];
  const PT = [10, 12, 14, 16, 18, 20, 24, 28, 32, 36, 40, 44, 48, 54, 60, 72, 96];
  const SHAPE_NAMES = { rect: '矩形', round: '圆角矩形', ellipse: '椭圆', triangle: '三角形', diamond: '菱形', line: '直线', arrow: '箭头' };
  let cssInjected = false;

  const colorOnly = (c) => (c ? c.slice(0, 7) : c);
  /* clean=true：放映 / 打印时不显示空占位符的提示文字 */
  function renderEl(el, clean) {
    const d = h('div', { class: 'sl-el', dataset: { id: el.id }, style: { left: el.x + 'px', top: el.y + 'px', width: el.w + 'px', height: el.h + 'px', transform: el.rot ? 'rotate(' + el.rot + 'deg)' : '' } });
    if (el.type === 'image') { d.append(h('img', { src: el.src, draggable: false, alt: '' })); return d; }
    const shape = el.shape || 'rect';
    const sw = el.stroke ? (el.sw || 1) : 0;
    if (shape === 'line') {
      const mid = 'm' + el.id;
      const y1 = el.flip ? el.h : 0, y2 = el.flip ? 0 : el.h;
      d.innerHTML = '<svg><defs><marker id="' + mid + '" viewBox="0 0 10 10" refX="8" refY="5" markerWidth="5" markerHeight="5" orient="auto-start-reverse"><path d="M0 0L10 5L0 10z" fill="' + (el.stroke || '#000') + '"/></marker></defs><line x1="0" y1="' + y1 + '" x2="' + el.w + '" y2="' + y2 + '" stroke="' + (el.stroke || '#000') + '" stroke-width="' + (el.sw || 2) + '"' + (el.arrow ? ' marker-end="url(#' + mid + ')"' : '') + ' stroke-linecap="round"/><line x1="0" y1="' + y1 + '" x2="' + el.w + '" y2="' + y2 + '" stroke="transparent" stroke-width="14"/></svg>';
      return d;
    }
    if (shape === 'triangle' || shape === 'diamond') {
      const pts = shape === 'triangle' ? '50,0 100,100 0,100' : '50,0 100,50 50,100 0,50';
      d.innerHTML = '<svg viewBox="0 0 100 100" preserveAspectRatio="none"><polygon points="' + pts + '" fill="' + (el.fill || 'none') + '" stroke="' + (el.stroke || 'none') + '" stroke-width="' + sw + '" vector-effect="non-scaling-stroke" stroke-linejoin="round"/></svg>';
    } else {
      if (el.fill) d.style.background = el.fill;
      if (el.stroke) d.style.border = sw + 'px solid ' + el.stroke;
      if (shape === 'round') d.style.borderRadius = Math.round(Math.min(el.w, el.h) * 0.14) + 'px'; else if (shape === 'ellipse') d.style.borderRadius = '50%';
    }
    if ((el.html != null || el.ph || el.type === 'text') && !(clean && !el.html)) {
      const empty = !el.html;
      const tx = h('div', { class: 'sl-tx' + (empty && el.ph ? ' sl-ph' : ''), html: empty ? (el.ph ? '<p>' + QY.esc(el.ph) + '</p>' : '') : el.html });
      const pad = el.pad != null ? el.pad : 10;
      const inset = shape === 'triangle' ? { paddingTop: el.h * 0.35 + 'px' } : shape === 'ellipse' || shape === 'diamond' ? { padding: Math.round(el.h * 0.16) + 'px ' + Math.round(el.w * 0.16) + 'px' } : { padding: pad + 'px' };
      d.append(h('div', { class: 'sl-text', style: Object.assign({ justifyContent: el.valign === 'middle' ? 'center' : el.valign === 'bottom' ? 'flex-end' : 'flex-start', fontSize: (el.fs || 24) + 'px', color: el.color || '', textAlign: el.align || 'left', fontFamily: el.ff ? "'" + el.ff + "'" : '', fontWeight: el.bold ? '700' : '', lineHeight: el.lh || '' }, inset) }, tx));
    }
    return d;
  }
  function renderSlide(slide, deck, cls, clean) {
    const d = h('div', { class: 'sl-slide ' + (cls || ''), style: { width: deck.w + 'px', height: deck.h + 'px', background: slide.bg || '#fff' } });
    if (slide.bgImg) { d.style.backgroundImage = 'url("' + slide.bgImg + '")'; d.style.backgroundSize = 'cover'; d.style.backgroundPosition = 'center'; }
    slide.els.forEach((el) => d.append(renderEl(el, clean)));
    return d;
  }
  const hex6 = (c) => { if (!c) return null; const m = /^#([0-9a-f]{6})/i.exec(c); if (m) return m[1].toUpperCase(); const r = /rgba?\(\s*(\d+)[,\s]+(\d+)[,\s]+(\d+)/.exec(c); return r ? [r[1], r[2], r[3]].map((v) => (+v).toString(16).padStart(2, '0')).join('').toUpperCase() : null; };
  const alphaPct = (c) => (c && /^#[0-9a-f]{8}$/i.test(c) ? Math.round((1 - parseInt(c.slice(7), 16) / 255) * 100) : 0);

  class Slides {
    constructor(tab) {
      this.tab = tab;
      this.deck = { w: 1280, h: 720, theme: 0, slides: [] };
      this.cur = 0; this.sel = new Set(); this.editing = null;
      this.undoStack = []; this.redoStack = [];
      if (!cssInjected) { cssInjected = true; document.head.append(h('style', { text: SLIDE_CSS })); }
      this.build();
    }
    get slide() { return this.deck.slides[this.cur]; }
    get theme() { return THEMES[this.deck.theme] || THEMES[0]; }
    one() { return this.sel.size === 1 ? this.slide.els.find((e) => this.sel.has(e.id)) : null; }
    selEls() { return this.slide.els.filter((e) => this.sel.has(e.id)); }

    /* ---------- 模型 ---------- */
    snap() { return { w: this.deck.w, h: this.deck.h, theme: this.deck.theme, cur: this.cur, slides: this.deck.slides.map((s) => Object.assign({}, s, { els: s.els.map((e) => Object.assign({}, e)) })) }; }
    checkpoint() { this.undoStack.push(this.snap()); if (this.undoStack.length > 80) this.undoStack.shift(); this.redoStack.length = 0; }
    restore(s) { this.deck = { w: s.w, h: s.h, theme: s.theme, slides: s.slides }; this.cur = Math.min(s.cur, this.deck.slides.length - 1); this.sel.clear(); this.changed(true); }
    undo() { this.commitText(); const s = this.undoStack.pop(); if (!s) return; this.redoStack.push(this.snap()); this.restore(s); }
    redo() { this.commitText(); const s = this.redoStack.pop(); if (!s) return; this.undoStack.push(this.snap()); this.restore(s); }
    changed(all) { this.tab.setDirty(); this.renderStage(); this.renderThumbs(all); this.syncToolbar(); }

    newSlide(layout) {
      const t = this.theme, W = this.deck.w, H = this.deck.h, kx = W / 1280, ky = H / 720;
      const box = (x, y, w, hh, o) => Object.assign({ id: QY.uid(), type: 'text', x: x * kx, y: y * ky, w: w * kx, h: hh * ky, rot: 0, html: '', color: t.text, align: 'left', valign: 'top', pad: 10, fs: 26 }, o);
      const title = (x, y, w, hh, o) => box(x, y, w, hh, Object.assign({ fs: 44, bold: true, color: t.title, valign: 'middle', ph: '单击此处添加标题', role: 'title' }, o));
      const body = (x, y, w, hh, o) => box(x, y, w, hh, Object.assign({ ph: '单击此处添加文本', role: 'body' }, o));
      const bar = (x, y, w, hh) => ({ id: QY.uid(), type: 'shape', shape: 'rect', x: x * kx, y: y * ky, w: w * kx, h: hh * ky, rot: 0, fill: t.accent, stroke: null, sw: 1, role: 'accent' });
      const s = { bg: t.bg, bgImg: null, notes: '', els: [] };
      if (layout === 'title') s.els.push(bar(120, 330, 90, 8), title(110, 170, 1060, 150, { fs: 64, valign: 'bottom' }), body(110, 356, 1060, 80, { fs: 28, ph: '单击此处添加副标题' }));
      else if (layout === 'section') s.els.push(bar(0, 0, 36, 720), title(110, 250, 1060, 130, { fs: 56 }), body(110, 390, 1060, 70, { fs: 26, ph: '单击此处添加说明' }));
      else if (layout === 'two') s.els.push(title(70, 44, 1140, 96), bar(80, 142, 70, 6), body(70, 170, 555, 480), body(655, 170, 555, 480));
      else if (layout === 'blank') { /* 空白 */ }
      else s.els.push(title(70, 44, 1140, 96), bar(80, 142, 70, 6), body(70, 170, 1140, 480));
      return s;
    }
    addEl(el) { this.commitText(); this.checkpoint(); this.slide.els.push(el); this.sel = new Set([el.id]); this.changed(); }

    /* ---------- 界面 ---------- */
    build() {
      const el = this.tab.el;
      this.toolbar = h('div', { class: 'toolbar' });
      this.thumbs = h('div', { class: 'sl-thumbs' });
      this.stage = h('div', { class: 'sl-slide sl-stage' });
      this.fit = h('div', { class: 'sl-fit' }, this.stage);
      this.wrap = h('div', { class: 'sl-wrap', tabIndex: 0 }, this.fit);
      this.notes = h('textarea', { class: 'sl-notes', placeholder: '单击此处添加备注（放映时不显示，会保存到 pptx）', hidden: true });
      this.stat = h('span', { class: 'grow' });
      el.append(this.toolbar, h('div', { class: 'sl-body' }, this.thumbs, h('div', { class: 'sl-main' }, this.wrap, this.notes)), h('div', { class: 'statusbar' }, this.stat, h('span', { text: '双击文字可编辑 · 方向键微调位置 · F5 放映' })));
      this.buildToolbar();
      this.bind();
    }
    buildToolbar() {
      const b = (o) => tb.btn(o), T = this.toolbar, ui = (this.ui = {});
      ui.font = tb.dropdown({ title: '字体', width: 100, value: '', items: FONTS.map(([value, label]) => ({ value, label, style: { fontFamily: value || 'inherit' } })), onPick: (v) => this.textFmt('font', v) });
      ui.size = tb.dropdown({ title: '字号（磅）', width: 54, value: 20, items: PT.map((v) => ({ value: v, label: String(v) })), onPick: (v) => this.textFmt('size', v) });
      T.append(
        tb.group(b({ icon: 'save', title: '保存 (Ctrl+S)', onClick: () => this.save() }),
          b({ icon: 'download', title: '导出 / 打印', caret: true, onClick: (e, btn) => QY.menu(btn, [
            { label: '另存为 PowerPoint (.pptx)', onClick: () => this.save(true) }, { label: '导出为 PDF（通过打印）', icon: 'pdf', onClick: () => this.print(true) },
            { sep: true }, { label: '打印…', icon: 'print', hint: 'Ctrl+P', onClick: () => this.print() }]) }),
          b({ icon: 'undo', title: '撤销 (Ctrl+Z)', onClick: () => this.undo() }), b({ icon: 'redo', title: '重做 (Ctrl+Y)', onClick: () => this.redo() })),
        tb.sep(),
        tb.group(b({ icon: 'plus', label: '新建幻灯片', caret: true, onClick: (e, btn) => QY.menu(btn, [['content', '标题和内容'], ['title', '标题页'], ['section', '章节页'], ['two', '两栏内容'], ['blank', '空白']].map(([k, l]) => ({ label: l, onClick: () => this.insertSlide(k) }))) })),
        tb.sep(),
        tb.group(
          b({ icon: 'text', label: '文本框', onClick: () => this.addEl({ id: QY.uid(), type: 'text', x: this.deck.w * 0.3, y: this.deck.h * 0.4, w: this.deck.w * 0.4, h: 70, rot: 0, html: '<p>在此输入文字</p>', fs: 28, color: this.theme.text, align: 'left', valign: 'top', pad: 10 }) }),
          b({ icon: 'image', label: '图片', onClick: () => this.addImage() }),
          b({ icon: 'shape', label: '形状', caret: true, onClick: (e, btn) => QY.menu(btn, Object.keys(SHAPE_NAMES).map((k) => ({ label: SHAPE_NAMES[k], onClick: () => this.addShape(k) }))) })),
        tb.sep(),
        tb.group(ui.font, ui.size,
          (ui.bold = b({ glyph: '<b>B</b>', title: '加粗', onClick: () => this.textFmt('bold') })), (ui.italic = b({ glyph: '<i>I</i>', title: '斜体', onClick: () => this.textFmt('italic') })), (ui.underline = b({ glyph: '<u>U</u>', title: '下划线', onClick: () => this.textFmt('underline') })),
          tb.color({ glyph: 'A', title: '文字颜色', value: '#e03131', onPick: (c) => this.textFmt('color', c || '#000000') }),
          (ui.al = b({ icon: 'alignLeft', title: '左对齐', onClick: () => this.setProp({ align: 'left' }, true) })), (ui.ac = b({ icon: 'alignCenter', title: '居中', onClick: () => this.setProp({ align: 'center' }, true) })), (ui.ar = b({ icon: 'alignRight', title: '右对齐', onClick: () => this.setProp({ align: 'right' }, true) })),
          b({ glyph: '↕', title: '垂直对齐 / 行距', caret: true, onClick: (e, btn) => QY.menu(btn, [
            { label: '顶端对齐', onClick: () => this.setProp({ valign: 'top' }) }, { label: '垂直居中', onClick: () => this.setProp({ valign: 'middle' }) }, { label: '底端对齐', onClick: () => this.setProp({ valign: 'bottom' }) },
            { sep: true }, ...[1, 1.2, 1.5, 2].map((v) => ({ label: '行距 ' + v + ' 倍', onClick: () => this.setProp({ lh: String(v) }, true) }))]) }),
          b({ icon: 'listUl', title: '项目符号', onClick: () => this.textFmt('list') })),
        tb.sep(),
        tb.group(
          tb.color({ glyph: '◧', title: '形状填充', value: '#2f6bff', none: '无填充', onPick: (c) => this.setProp({ fill: c }) }),
          tb.color({ glyph: '▢', title: '形状轮廓', value: '#1f2329', none: '无轮廓', onPick: (c) => this.setProp({ stroke: c }) }),
          b({ glyph: '≡', title: '轮廓粗细', caret: true, onClick: (e, btn) => QY.menu(btn, [1, 2, 3, 4, 6, 8].map((v) => ({ label: v + ' 像素', onClick: () => this.setProp({ sw: v }) }))) }),
          b({ icon: 'layout', title: '排列', caret: true, onClick: (e, btn) => QY.menu(btn, [
            { label: '置于顶层', onClick: () => this.order('top') }, { label: '上移一层', onClick: () => this.order('up') }, { label: '下移一层', onClick: () => this.order('down') }, { label: '置于底层', onClick: () => this.order('bottom') },
            { sep: true }, { label: '水平居中于页面', onClick: () => this.alignTo('hc') }, { label: '垂直居中于页面', onClick: () => this.alignTo('vc') }, { label: '靠左', onClick: () => this.alignTo('l') }, { label: '靠右', onClick: () => this.alignTo('r') }, { label: '靠上', onClick: () => this.alignTo('t') }, { label: '靠下', onClick: () => this.alignTo('b') },
            { sep: true }, { label: '向右旋转 90°', onClick: () => this.rotate(90) }, { label: '向左旋转 90°', onClick: () => this.rotate(-90) }, { label: '取消旋转', onClick: () => this.rotate(null) }]) })),
        tb.sep(),
        tb.group(
          b({ glyph: '▨', label: '背景', caret: true, onClick: (e, btn) => QY.menu(btn, [
            { label: '背景颜色…', onClick: () => QY.colorPicker(btn, (c) => { this.checkpoint(); this.slide.bg = c || '#ffffff'; this.slide.bgImg = null; this.changed(); }, { value: this.slide.bg }) },
            { label: '背景图片…', onClick: async () => { const src = await QY.pickImage(); if (!src) return; this.checkpoint(); this.slide.bgImg = src; this.changed(); } },
            { label: '清除背景图片', disabled: !this.slide.bgImg, onClick: () => { this.checkpoint(); this.slide.bgImg = null; this.changed(); } },
            { sep: true }, { label: '把当前背景应用到全部幻灯片', onClick: () => { this.checkpoint(); const s = this.slide; this.deck.slides.forEach((x) => { x.bg = s.bg; x.bgImg = s.bgImg; }); this.changed(true); } }]) }),
          b({ glyph: '◐', label: '主题', caret: true, onClick: (e, btn) => QY.menu(btn, THEMES.map((t, i) => ({ label: t.name, checked: this.deck.theme === i, style: { borderLeft: '14px solid ' + t.accent }, onClick: () => this.applyTheme(i) }))) }),
          b({ glyph: '▭', title: '幻灯片大小', caret: true, onClick: (e, btn) => QY.menu(btn, [['宽屏 16:9', 1280, 720], ['标准 4:3', 960, 720], ['竖版 A4', 794, 1123]].map(([l, w, hh]) => ({ label: l, checked: this.deck.w === w && this.deck.h === hh, onClick: () => this.resizeDeck(w, hh) }))) }),
          (ui.notes = b({ icon: 'notes', title: '演讲者备注', onClick: () => { this.notes.hidden = !this.notes.hidden; ui.notes.classList.toggle('on', !this.notes.hidden); this.layout(); } }))),
        h('span', { class: 'tb-spacer' }),
        b({ icon: 'play', label: '放映', cls: 'accent', title: '从当前页放映 (F5)；Shift+F5 从头放映', onClick: (e) => this.present(e.shiftKey ? 0 : this.cur) }));
    }

    layout() {
      const pad = 36, aw = this.wrap.clientWidth - pad * 2, ah = this.wrap.clientHeight - pad * 2;
      if (aw <= 0 || ah <= 0) return;
      this.scale = Math.max(0.05, Math.min(aw / this.deck.w, ah / this.deck.h));
      this.stage.style.width = this.deck.w + 'px'; this.stage.style.height = this.deck.h + 'px';
      this.stage.style.transform = 'scale(' + this.scale + ')';
      this.stage.style.setProperty('--k', 1 / this.scale);
      this.fit.style.width = this.deck.w * this.scale + 'px'; this.fit.style.height = this.deck.h * this.scale + 'px';
    }
    renderStage() {
      const s = this.slide, st = this.stage;
      if (!s) return;
      st.textContent = '';
      st.style.background = s.bg || '#fff';
      st.style.backgroundImage = s.bgImg ? 'url("' + s.bgImg + '")' : ''; st.style.backgroundSize = 'cover'; st.style.backgroundPosition = 'center';
      s.els.forEach((el) => st.append(renderEl(el)));
      this.drawSel();
      if (document.activeElement !== this.notes) this.notes.value = s.notes || '';
      this.stat.textContent = '幻灯片 ' + (this.cur + 1) + ' / ' + this.deck.slides.length + '　' + this.theme.name;
    }
    drawSel() {
      this.stage.querySelectorAll('.sl-selbox').forEach((x) => x.remove());
      if (this.editing) return;
      this.selEls().forEach((el) => {
        const box = h('div', { class: 'sl-selbox', dataset: { id: el.id }, style: { left: el.x + 'px', top: el.y + 'px', width: el.w + 'px', height: el.h + 'px', transform: el.rot ? 'rotate(' + el.rot + 'deg)' : '' } });
        if (this.sel.size === 1) for (const k of (el.shape === 'line' ? ['nw', 'se', 'ne', 'sw'] : ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'])) box.append(h('i', { class: 'sl-h ' + k, dataset: { h: k } }));
        this.stage.append(box);
      });
    }
    renderThumbs(all) {
      clearTimeout(this._tt);
      const run = () => {
        const tw = 168, k = tw / this.deck.w;
        const make = (s, i) => {
          const inner = renderSlide(s, this.deck); inner.style.transform = 'scale(' + k + ')'; inner.style.transformOrigin = '0 0';
          return h('div', { class: 'sl-thumb' + (i === this.cur ? ' on' : ''), draggable: true, dataset: { i },
            onClick: () => this.go(i), onContextmenu: (e) => { e.preventDefault(); this.go(i); this.thumbMenu(e); },
            onDragstart: (e) => { e.dataTransfer.setData('text/qy-slide', String(i)); e.dataTransfer.effectAllowed = 'move'; },
            onDragover: (e) => { if ([...e.dataTransfer.types].includes('text/qy-slide')) { e.preventDefault(); } },
            onDrop: (e) => { const from = +e.dataTransfer.getData('text/qy-slide'); if (isNaN(from) || from === i) return; e.preventDefault(); e.stopPropagation(); this.checkpoint(); const [m] = this.deck.slides.splice(from, 1); this.deck.slides.splice(i, 0, m); this.cur = i; this.changed(true); },
          }, h('span', { class: 'sl-no', text: i + 1 }), h('div', { class: 'sl-mini', style: { width: tw + 'px', height: this.deck.h * k + 'px' } }, inner));
        };
        if (all || this.thumbs.children.length !== this.deck.slides.length) { this.thumbs.textContent = ''; this.deck.slides.forEach((s, i) => this.thumbs.append(make(s, i))); }
        else { const old = this.thumbs.children[this.cur]; if (old) old.replaceWith(make(this.slide, this.cur)); [...this.thumbs.children].forEach((c, i) => c.classList.toggle('on', i === this.cur)); }
      };
      if (all) run(); else this._tt = setTimeout(run, 120);
    }
    thumbMenu(e) {
      const i = this.cur, n = this.deck.slides.length;
      QY.menu({ x: e.clientX, y: e.clientY }, [
        { label: '新建幻灯片', onClick: () => this.insertSlide('content') }, { label: '复制幻灯片', onClick: () => this.dupSlide() },
        { label: '上移', disabled: i === 0, onClick: () => this.moveSlide(-1) }, { label: '下移', disabled: i === n - 1, onClick: () => this.moveSlide(1) },
        { sep: true }, { label: '删除幻灯片', danger: true, onClick: () => this.delSlide() }]);
    }
    go(i) { this.commitText(); this.cur = QY.clamp(i, 0, this.deck.slides.length - 1); this.sel.clear(); this.renderStage(); [...this.thumbs.children].forEach((c, k) => c.classList.toggle('on', k === this.cur)); const t = this.thumbs.children[this.cur]; if (t) t.scrollIntoView({ block: 'nearest' }); this.syncToolbar(); }
    insertSlide(layout) { this.commitText(); this.checkpoint(); this.deck.slides.splice(this.cur + 1, 0, this.newSlide(layout)); this.cur++; this.sel.clear(); this.changed(true); }
    dupSlide() { this.commitText(); this.checkpoint(); const s = this.slide; this.deck.slides.splice(this.cur + 1, 0, Object.assign({}, s, { els: s.els.map((e) => Object.assign({}, e, { id: QY.uid() })) })); this.cur++; this.changed(true); }
    moveSlide(d) { this.checkpoint(); const [s] = this.deck.slides.splice(this.cur, 1); this.cur += d; this.deck.slides.splice(this.cur, 0, s); this.changed(true); }
    delSlide() { this.commitText(); this.checkpoint(); this.deck.slides.splice(this.cur, 1); if (!this.deck.slides.length) this.deck.slides.push(this.newSlide('title')); this.cur = Math.min(this.cur, this.deck.slides.length - 1); this.sel.clear(); this.changed(true); }

    /* ---------- 元素操作 ---------- */
    async addImage(src) {
      src = src || (await QY.pickImage());
      if (!src) return;
      let im; try { im = await QY.loadImage(src); } catch (e) { QY.toast('图片无法读取', 'error'); return; }
      const k = Math.min(1, this.deck.w * 0.6 / im.naturalWidth, this.deck.h * 0.6 / im.naturalHeight);
      const w = im.naturalWidth * k, hh = im.naturalHeight * k;
      this.addEl({ id: QY.uid(), type: 'image', src, x: (this.deck.w - w) / 2, y: (this.deck.h - hh) / 2, w, h: hh, rot: 0 });
    }
    addShape(kind) {
      const W = this.deck.w, H = this.deck.h, t = this.theme;
      if (kind === 'line' || kind === 'arrow') this.addEl({ id: QY.uid(), type: 'shape', shape: 'line', arrow: kind === 'arrow', x: W * 0.35, y: H * 0.5, w: W * 0.3, h: 1, rot: 0, fill: null, stroke: t.accent, sw: 3 });
      else this.addEl({ id: QY.uid(), type: 'shape', shape: kind, x: W * 0.4, y: H * 0.36, w: W * 0.2, h: H * 0.28, rot: 0, fill: t.accent, stroke: null, sw: 2, html: '', fs: 22, color: '#ffffff', align: 'center', valign: 'middle', pad: 10 });
    }
    setProp(patch, textOnly) {
      const els = this.selEls().filter((e) => e.type !== 'image' && (!textOnly || e.shape !== 'line'));
      if (!els.length) { QY.toast('请先选中一个文本框或形状'); return; }
      const wasEditing = this.editing; this.commitText();
      this.checkpoint();
      els.forEach((e) => {
        const p = Object.assign({}, patch);
        if (e.type === 'text' && ('fill' in p || 'stroke' in p) && (p.fill || p.stroke)) e.type = 'shape';
        if (e.shape === 'line' && 'fill' in p) { if (p.fill) p.stroke = p.fill; delete p.fill; }
        if ('align' in p || 'lh' in p) e.html = this.mapHtml(e.html, (n) => { if ('align' in p) n.style.textAlign = ''; if ('lh' in p) n.style.lineHeight = ''; });
        Object.assign(e, p);
      });
      this.changed();
      void wasEditing;
    }
    mapHtml(html, fn) { if (!html) return html; const d = document.createElement('div'); d.innerHTML = html; d.querySelectorAll('*').forEach((n) => { fn(n); if (n.getAttribute('style') === '') n.removeAttribute('style'); }); return d.innerHTML; }
    /* 文字格式：编辑状态下作用于选中的文字，否则作用于整个文本框 */
    textFmt(kind, val) {
      if (this.editing) {
        const s = getSelection();
        if (s.rangeCount && !s.isCollapsed) {
          try { document.execCommand('styleWithCSS', false, true); } catch (e) {}
          if (kind === 'bold' || kind === 'italic' || kind === 'underline') document.execCommand(kind);
          else if (kind === 'color') document.execCommand('foreColor', false, val);
          else if (kind === 'font') document.execCommand('fontName', false, val || 'inherit');
          else if (kind === 'list') document.execCommand('insertUnorderedList');
          else if (kind === 'size') {
            document.execCommand('fontSize', false, '7');
            const px = Math.round(val / 0.75 * 10) / 10, host = this.editing.tx;
            host.querySelectorAll('font[size="7"]').forEach((f) => { const sp = document.createElement('span'); sp.style.fontSize = px + 'px'; while (f.firstChild) sp.append(f.firstChild); f.replaceWith(sp); });
            host.querySelectorAll('[style*="xxx-large"]').forEach((sp) => { sp.style.fontSize = px + 'px'; });
          }
          this.tab.setDirty();
          return;
        }
        if (kind === 'list') { document.execCommand('insertUnorderedList'); return; }
      }
      const els = this.selEls().filter((e) => e.type !== 'image' && e.shape !== 'line');
      if (!els.length) { QY.toast('请先选中一个文本框'); return; }
      this.commitText(); this.checkpoint();
      els.forEach((e) => {
        if (kind === 'size') { const px = Math.round(val / 0.75), ratio = px / (e.fs || 24); e.html = this.mapHtml(e.html, (n) => { if (n.style.fontSize && /px$/.test(n.style.fontSize)) n.style.fontSize = Math.round(parseFloat(n.style.fontSize) * ratio * 10) / 10 + 'px'; }); e.fs = px; }
        else if (kind === 'color') { e.color = val; e.html = this.mapHtml(e.html, (n) => { n.style.color = ''; if (n.tagName === 'FONT') n.removeAttribute('color'); }); }
        else if (kind === 'font') { e.ff = val; e.html = this.mapHtml(e.html, (n) => { n.style.fontFamily = ''; }); }
        else if (kind === 'bold') { e.bold = !e.bold; e.html = this.mapHtml(e.html, (n) => { n.style.fontWeight = ''; if (n.tagName === 'B' || n.tagName === 'STRONG') n.replaceWith(...n.childNodes); }); }
        else if (kind === 'italic' || kind === 'underline') {
          const d = document.createElement('div'); d.innerHTML = e.html || '';
          const tag = kind === 'italic' ? 'i' : 'u', has = d.querySelector(tag) || (kind === 'italic' ? d.querySelector('[style*="italic"]') : d.querySelector('[style*="underline"]'));
          if (has) { d.querySelectorAll(tag).forEach((n) => n.replaceWith(...n.childNodes)); d.querySelectorAll('*').forEach((n) => { if (kind === 'italic') n.style.fontStyle = ''; else n.style.textDecoration = ''; }); }
          else [...d.children].forEach((p) => { const w = document.createElement(tag); while (p.firstChild) w.append(p.firstChild); p.append(w); });
          e.html = d.innerHTML;
        } else if (kind === 'list') {
          const d = document.createElement('div'); d.innerHTML = e.html || '';
          const ul = d.querySelector('ul,ol');
          if (ul) d.querySelectorAll('ul,ol').forEach((l) => { const frag = document.createDocumentFragment(); [...l.children].forEach((li) => { const p = document.createElement('p'); while (li.firstChild) p.append(li.firstChild); frag.append(p); }); l.replaceWith(frag); });
          else { const l = document.createElement('ul'); [...d.childNodes].forEach((n) => { const li = document.createElement('li'); if (n.nodeType === 1 && n.tagName === 'P') { while (n.firstChild) li.append(n.firstChild); n.remove(); } else li.append(n); l.append(li); }); d.append(l); }
          e.html = d.innerHTML;
        }
      });
      this.changed();
    }
    order(how) {
      const els = this.slide.els, pick = this.selEls();
      if (!pick.length) return;
      this.checkpoint();
      if (how === 'top') this.slide.els = els.filter((e) => !this.sel.has(e.id)).concat(pick);
      else if (how === 'bottom') this.slide.els = pick.concat(els.filter((e) => !this.sel.has(e.id)));
      else pick.forEach((e) => { const i = this.slide.els.indexOf(e), j = how === 'up' ? i + 1 : i - 1; if (j < 0 || j >= this.slide.els.length) return; const a = this.slide.els; [a[i], a[j]] = [a[j], a[i]]; });
      this.changed();
    }
    alignTo(k) {
      const pick = this.selEls(); if (!pick.length) return;
      this.checkpoint();
      pick.forEach((e) => { if (k === 'hc') e.x = (this.deck.w - e.w) / 2; else if (k === 'vc') e.y = (this.deck.h - e.h) / 2; else if (k === 'l') e.x = 0; else if (k === 'r') e.x = this.deck.w - e.w; else if (k === 't') e.y = 0; else e.y = this.deck.h - e.h; });
      this.changed();
    }
    rotate(d) { const pick = this.selEls(); if (!pick.length) return; this.checkpoint(); pick.forEach((e) => { e.rot = d == null ? 0 : (((e.rot || 0) + d) % 360 + 360) % 360; }); this.changed(); }
    del() { if (!this.sel.size) return; this.checkpoint(); this.slide.els = this.slide.els.filter((e) => !this.sel.has(e.id)); this.sel.clear(); this.changed(); }
    applyTheme(i) {
      this.commitText(); this.checkpoint();
      const old = this.theme, t = THEMES[i];
      this.deck.theme = i;
      this.deck.slides.forEach((s) => {
        if (!s.bgImg && (!s.bg || s.bg.toLowerCase() === old.bg)) s.bg = t.bg;
        s.els.forEach((e) => {
          if (e.role === 'title') e.color = t.title; else if (e.role === 'body') e.color = t.text; else if (e.role === 'accent') e.fill = t.accent;
          else if (e.type === 'text' && e.color && e.color.toLowerCase() === old.text) e.color = t.text;
          if (e.fill && e.fill.toLowerCase() === old.accent) e.fill = t.accent;
          if (e.stroke && e.stroke.toLowerCase() === old.accent) e.stroke = t.accent;
        });
      });
      this.changed(true);
    }
    resizeDeck(w, hh) {
      if (w === this.deck.w && hh === this.deck.h) return;
      this.commitText(); this.checkpoint();
      const kx = w / this.deck.w, ky = hh / this.deck.h, kf = Math.min(kx, ky);
      this.deck.slides.forEach((s) => s.els.forEach((e) => { e.x *= kx; e.w *= kx; e.y *= ky; e.h *= ky; if (e.fs) { const nf = Math.round(e.fs * kf); e.html = this.mapHtml(e.html, (n) => { if (n.style.fontSize && /px$/.test(n.style.fontSize)) n.style.fontSize = Math.round(parseFloat(n.style.fontSize) * kf * 10) / 10 + 'px'; }); e.fs = nf; } }));
      this.deck.w = w; this.deck.h = hh;
      this.layout(); this.changed(true);
    }

    /* ---------- 文字编辑 ---------- */
    editText(id) {
      const el = this.slide.els.find((e) => e.id === id);
      if (!el || el.type === 'image' || el.shape === 'line') return;
      if (el.html == null) { el.html = ''; if (el.fs == null) Object.assign(el, { fs: 22, color: '#ffffff', align: 'center', valign: 'middle', pad: 10 }); this.renderStage(); }
      const node = this.stage.querySelector('.sl-el[data-id="' + id + '"] .sl-tx');
      if (!node) return;
      this.editing = { id, tx: node, before: el.html || '' };
      if (!el.html) { node.innerHTML = '<p><br></p>'; node.classList.remove('sl-ph'); }
      node.contentEditable = 'true';
      node.parentNode.parentNode.classList.add('editing');
      this.drawSel();
      node.focus();
      const r = document.createRange(); r.selectNodeContents(node); if (el.html) { /* 全选已有文字 */ } else r.collapse(true);
      const s = getSelection(); s.removeAllRanges(); s.addRange(r);
    }
    commitText() {
      const ed = this.editing;
      if (!ed) return;
      this.editing = null;
      const el = this.slide.els.find((e) => e.id === ed.id);
      ed.tx.contentEditable = 'false';
      if (el) {
        const html = ed.tx.textContent.trim() === '' && !ed.tx.querySelector('img,table') ? '' : ed.tx.innerHTML;
        if (html !== ed.before) { el.html = ed.before; this.checkpoint(); el.html = html; this.tab.setDirty(); }
      }
      this.renderStage(); this.renderThumbs();
    }

    /* ---------- 事件 ---------- */
    bind() {
      const st = this.stage, wrap = this.wrap;
      this.ro = new ResizeObserver(() => { this.layout(); });
      this.ro.observe(wrap);
      const drag = (onMove, onUp) => { const mv = (e) => { e.preventDefault(); onMove(e); }; const up = (e) => { document.removeEventListener('mousemove', mv); document.removeEventListener('mouseup', up); onUp && onUp(e); }; document.addEventListener('mousemove', mv); document.addEventListener('mouseup', up); };
      wrap.addEventListener('mousedown', (e) => {
        if (e.button !== 0) return;
        const handle = e.target.closest('.sl-h'), node = e.target.closest('.sl-el');
        if (this.editing) { if (node && node.dataset.id === this.editing.id) return; this.commitText(); }
        const sx = e.clientX, sy = e.clientY, k = this.scale;
        if (handle) {
          e.preventDefault();
          const el = this.one(); if (!el) return;
          const o = Object.assign({}, el), hk = handle.dataset.h; let moved = false;
          const rad = -(el.rot || 0) * Math.PI / 180;
          drag((ev) => {
            if (!moved) { this.checkpoint(); moved = true; }
            let dx = (ev.clientX - sx) / k, dy = (ev.clientY - sy) / k;
            if (el.rot) { const rx = dx * Math.cos(rad) - dy * Math.sin(rad), ry = dx * Math.sin(rad) + dy * Math.cos(rad); dx = rx; dy = ry; }
            let x = o.x, y = o.y, w = o.w, hh = o.h;
            if (/e/.test(hk)) w = o.w + dx; if (/w/.test(hk)) { w = o.w - dx; x = o.x + dx; }
            if (/s/.test(hk)) hh = o.h + dy; if (/n/.test(hk)) { hh = o.h - dy; y = o.y + dy; }
            if (el.type === 'image' && hk.length === 2 && !ev.shiftKey) { // 图片拖角时保持比例
              const ratio = o.w / o.h; if (Math.abs(w - o.w) / o.w > Math.abs(hh - o.h) / o.h) hh = w / ratio; else w = hh * ratio;
              if (/w/.test(hk)) x = o.x + o.w - w; if (/n/.test(hk)) y = o.y + o.h - hh;
            }
            const min = el.shape === 'line' ? 1 : 12;
            if (w < min) { if (/w/.test(hk)) x = o.x + o.w - min; w = min; } if (hh < min) { if (/n/.test(hk)) y = o.y + o.h - min; hh = min; }
            Object.assign(el, { x, y, w, h: hh });
            this.renderStage();
          }, () => { if (moved) this.changed(); });
          return;
        }
        if (node) {
          e.preventDefault(); wrap.focus({ preventScroll: true });
          const id = node.dataset.id;
          if (e.shiftKey) { if (this.sel.has(id)) this.sel.delete(id); else this.sel.add(id); }
          else if (!this.sel.has(id)) this.sel = new Set([id]);
          this.drawSel(); this.syncToolbar();
          const pick = this.selEls(), orig = pick.map((x) => ({ x: x.x, y: x.y })); let moved = false;
          drag((ev) => {
            const dx = (ev.clientX - sx) / k, dy = (ev.clientY - sy) / k;
            if (!moved && Math.abs(dx) + Math.abs(dy) < 3) return;
            if (!moved) { this.checkpoint(); moved = true; }
            pick.forEach((x, i) => { x.x = Math.round(orig[i].x + dx); x.y = Math.round(orig[i].y + dy); });
            // 靠近页面中线时吸附
            if (pick.length === 1) { const x = pick[0]; if (Math.abs(x.x + x.w / 2 - this.deck.w / 2) < 6) x.x = (this.deck.w - x.w) / 2; if (Math.abs(x.y + x.h / 2 - this.deck.h / 2) < 6) x.y = (this.deck.h - x.h) / 2; }
            this.renderStage();
          }, () => { if (moved) this.changed(); });
          return;
        }
        if (e.target === wrap || e.target === this.fit || e.target === st) { wrap.focus({ preventScroll: true }); if (this.sel.size) { this.sel.clear(); this.drawSel(); this.syncToolbar(); } }
      });
      wrap.addEventListener('dblclick', (e) => { const node = e.target.closest('.sl-el'); if (node && !this.editing) { this.sel = new Set([node.dataset.id]); this.editText(node.dataset.id); } });
      wrap.addEventListener('focusout', (e) => { if (this.editing && !wrap.contains(e.relatedTarget) && !(e.relatedTarget && e.relatedTarget.closest && e.relatedTarget.closest('.toolbar,.popover'))) setTimeout(() => { if (this.editing && !this.editing.tx.contains(document.activeElement)) this.commitText(); }, 120); });
      wrap.addEventListener('input', () => { if (this.editing) this.tab.setDirty(); });
      wrap.addEventListener('drop', (e) => { if (this.editing) e.preventDefault(); });
      wrap.addEventListener('paste', async (e) => {
        const dt = e.clipboardData; if (!dt) return;
        if (this.editing) { e.preventDefault(); document.execCommand('insertText', false, dt.getData('text/plain')); return; }
        e.preventDefault();
        const img = [...dt.files].find((f) => /^image\//.test(f.type));
        if (img) { this.addImage(await QY.blobToDataURL(img)); return; }
        if (QY._slClip && QY._slClip.length) { this.pasteEls(); return; }
        const text = dt.getData('text/plain').trim();
        if (text) this.addEl({ id: QY.uid(), type: 'text', x: this.deck.w * 0.2, y: this.deck.h * 0.35, w: this.deck.w * 0.6, h: 80, rot: 0, html: text.split(/\r?\n/).map((l) => '<p>' + (QY.esc(l) || '<br>') + '</p>').join(''), fs: 26, color: this.theme.text, align: 'left', valign: 'top', pad: 10 });
      });
      wrap.addEventListener('keydown', (e) => {
        const ctrl = e.ctrlKey || e.metaKey, k = e.key;
        if (e.isComposing) return;
        if (ctrl && ['s','o','p','w','tab'].includes(k.toLowerCase())) return;
        if (this.editing) { if (k === 'Escape') { e.preventDefault(); this.commitText(); wrap.focus(); } else if (ctrl && k.toLowerCase() === 'b') { e.preventDefault(); this.textFmt('bold'); } e.stopPropagation(); return; }
        if (k === 'F5') { e.preventDefault(); this.present(e.shiftKey ? 0 : this.cur); return; }
        if (ctrl) {
          const kk = k.toLowerCase();
          if (kk === 'z') { e.preventDefault(); if (e.shiftKey) this.redo(); else this.undo(); }
          else if (kk === 'y') { e.preventDefault(); this.redo(); }
          else if (kk === 'a') { e.preventDefault(); this.sel = new Set(this.slide.els.map((x) => x.id)); this.drawSel(); }
          else if (kk === 'c' || kk === 'x') { if (this.sel.size) { QY._slClip = this.selEls().map((x) => Object.assign({}, x)); if (kk === 'x') this.del(); } }
          else if (kk === 'd') { e.preventDefault(); if (this.sel.size) { QY._slClip = this.selEls().map((x) => Object.assign({}, x)); this.pasteEls(); } }
          else if (kk === 'm') { e.preventDefault(); this.insertSlide('content'); }
          return;
        }
        if (k === 'Delete' || k === 'Backspace') { e.preventDefault(); this.del(); }
        else if (k === 'Escape') { this.sel.clear(); this.drawSel(); }
        else if (k === 'Enter' && this.one()) { e.preventDefault(); this.editText(this.one().id); }
        else if (/^Arrow/.test(k) && this.sel.size) {
          e.preventDefault(); const d = e.shiftKey ? 10 : 1;
          if (!this._nudge) { this.checkpoint(); this._nudge = true; setTimeout(() => { this._nudge = false; }, 800); }
          this.selEls().forEach((x) => { if (k === 'ArrowLeft') x.x -= d; else if (k === 'ArrowRight') x.x += d; else if (k === 'ArrowUp') x.y -= d; else x.y += d; });
          this.changed();
        } else if (k === 'PageDown' || (k === 'ArrowDown' && !this.sel.size)) { e.preventDefault(); this.go(this.cur + 1); }
        else if (k === 'PageUp' || (k === 'ArrowUp' && !this.sel.size)) { e.preventDefault(); this.go(this.cur - 1); }
        else if (k.length === 1 && this.one() && this.one().type !== 'image' && this.one().shape !== 'line') { this.editText(this.one().id); /* 直接键入开始编辑 */ }
      });
      this.notes.addEventListener('input', () => { this.slide.notes = this.notes.value; this.tab.setDirty(); });
      this.thumbs.addEventListener('keydown', (e) => { if (e.key === 'Delete') this.delSlide(); });
    }
    pasteEls() { this.checkpoint(); const add = QY._slClip.map((x) => Object.assign({}, x, { id: QY.uid(), x: x.x + 24, y: x.y + 24 })); QY._slClip = add.map((x) => Object.assign({}, x)); this.slide.els.push(...add); this.sel = new Set(add.map((x) => x.id)); this.changed(); }
    onDropFiles(files) { const imgs = files.filter((f) => /^image\//.test(f.type)); if (!imgs.length || imgs.length !== files.length) return false; (async () => { for (const f of imgs) await this.addImage(await QY.blobToDataURL(f)); })(); return true; }
    syncToolbar() {
      const el = this.one(), ui = this.ui;
      const t = el && el.type !== 'image' && el.shape !== 'line' ? el : null;
      ui.bold.classList.toggle('on', !!(t && t.bold)); ui.al.classList.toggle('on', !!t && (t.align || 'left') === 'left'); ui.ac.classList.toggle('on', !!t && t.align === 'center'); ui.ar.classList.toggle('on', !!t && t.align === 'right');
      if (t) { const pt = Math.round((t.fs || 24) * 0.75); ui.size.setValue(pt, String(pt)); const f = FONTS.find((x) => x[0] === (t.ff || '')); ui.font.setValue(t.ff || '', f ? f[1] : t.ff); }
    }

    /* ---------- 放映 ---------- */
    present(from) {
      if (this.closeShow) return;
      this.commitText();
      let i = from || 0;
      const holder = h('div', { class: 'sl-show-fit' });
      const info = h('div', { class: 'sl-show-info' });
      const ov = h('div', { class: 'sl-show', tabIndex: 0 }, holder, info);
      const show = () => {
        if (i >= this.deck.slides.length) { holder.textContent = ''; holder.append(h('div', { class: 'sl-show-end', text: '放映结束，单击或按 Esc 退出' })); info.textContent = ''; return; }
        const k = Math.min(innerWidth / this.deck.w, innerHeight / this.deck.h);
        const s = renderSlide(this.deck.slides[i], this.deck, 'sl-show-slide', true);
        s.style.transform = 'scale(' + k + ')'; s.style.transformOrigin = '0 0';
        holder.style.width = this.deck.w * k + 'px'; holder.style.height = this.deck.h * k + 'px';
        holder.textContent = ''; holder.append(s);
        info.textContent = (i + 1) + ' / ' + this.deck.slides.length;
      };
      const close = this.closeShow = () => {
        if (!this.closeShow) return;
        this.closeShow = null;
        window.removeEventListener('resize', show);
        ov.remove(); QY.setFullscreen(false);
        this.go(Math.min(i, this.deck.slides.length - 1)); this.wrap.focus();
      };
      const step = (d) => { if (d > 0 && i >= this.deck.slides.length) { close(); return; } i = QY.clamp(i + d, 0, this.deck.slides.length); show(); };
      ov.addEventListener('keydown', (e) => {
        e.preventDefault(); e.stopPropagation();
        if (e.key === 'Escape') close(); else if (['ArrowRight', 'ArrowDown', 'PageDown', ' ', 'Enter'].includes(e.key)) step(1); else if (['ArrowLeft', 'ArrowUp', 'PageUp', 'Backspace'].includes(e.key)) step(-1); else if (e.key === 'Home') { i = 0; show(); } else if (e.key === 'End') { i = this.deck.slides.length - 1; show(); }
      });
      ov.addEventListener('click', () => step(1));
      ov.addEventListener('contextmenu', (e) => { e.preventDefault(); step(-1); });
      window.addEventListener('resize', show);
      document.body.append(ov);
      ov.focus();
      QY.setFullscreen(true);
      show();
    }

    /* ---------- 导出 ---------- */
    async toPPTX() {
      await QY.need('pptxgen');
      const P = new window.PptxGenJS(), deck = this.deck, IN = 96;
      P.defineLayout({ name: 'QY', width: deck.w / IN, height: deck.h / IN }); P.layout = 'QY';
      P.author = 'homeffice办公'; P.title = QY.baseName(this.tab.title);
      const host = h('div', { style: { position: 'fixed', left: '-30000px', top: '0', visibility: 'hidden' } });
      document.body.append(host);
      const SHAPE = { rect: P.ShapeType.rect, round: P.ShapeType.roundRect, ellipse: P.ShapeType.ellipse, triangle: P.ShapeType.triangle, diamond: P.ShapeType.diamond };
      const toPng = async (src) => { if (/^data:image\/(png|jpe?g|gif)/.test(src)) return src; const im = await QY.loadImage(src); const cv = document.createElement('canvas'); cv.width = im.naturalWidth || 800; cv.height = im.naturalHeight || 600; cv.getContext('2d').drawImage(im, 0, 0, cv.width, cv.height); return cv.toDataURL('image/png'); };
      const runsOf = (tx) => {
        const leaves = [...tx.querySelectorAll('p,li,td,th,div,h1,h2,h3')].filter((n) => !n.querySelector('p,li,td,th,div,h1,h2,h3,ul,ol,table'));
        const blocks = leaves.length ? leaves : [tx];
        const out = [];
        blocks.forEach((blk, bi) => {
          const bcs = getComputedStyle(blk);
          const align = /center/.test(bcs.textAlign) ? 'center' : /right|end/.test(bcs.textAlign) ? 'right' : bcs.textAlign === 'justify' ? 'justify' : 'left';
          const bullet = blk.tagName === 'LI' ? (blk.parentNode.tagName === 'OL' ? { type: 'number' } : true) : false;
          const runs = [];
          const walker = document.createTreeWalker(blk, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT, { acceptNode: (n) => (n.nodeType === 3 || n.tagName === 'BR' ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_SKIP) });
          for (let n = walker.nextNode(); n; n = walker.nextNode()) {
            if (n.nodeType !== 3) { if (runs.length && n.nextSibling) runs.push({ text: '', options: { softBreak: true } }); continue; }
            const text = n.nodeValue.replace(/[\r\n\t]+/g, ' ');
            if (!text) continue;
            const pe = n.parentElement, cs = getComputedStyle(pe);
            let u = false, st = false;
            for (let a = pe; a && a !== blk.parentNode; a = a.parentElement) { const d = getComputedStyle(a).textDecorationLine; if (/underline/.test(d)) u = true; if (/line-through/.test(d)) st = true; }
            const o = { fontSize: Math.max(1, Math.round(parseFloat(cs.fontSize) * 0.75 * 10) / 10), color: hex6(cs.color) || '000000', bold: parseInt(cs.fontWeight, 10) >= 600, italic: /italic/.test(cs.fontStyle), align };
            if (u) o.underline = { style: 'sng' }; if (st) o.strike = 'sngStrike';
            const fam = cs.fontFamily.split(',')[0].trim().replace(/^["']|["']$/g, ''); if (fam && !/^(sans-serif|serif|system-ui)$/i.test(fam)) o.fontFace = fam;
            if (bullet) o.bullet = bullet;
            runs.push({ text, options: o });
          }
          // 把软换行并入文字
          const merged = [];
          runs.forEach((r) => { if (r.options.softBreak) { if (merged.length) merged[merged.length - 1].text += '\n'; } else merged.push(r); });
          if (!merged.length) merged.push({ text: '', options: { fontSize: Math.round(parseFloat(bcs.fontSize) * 0.75), align } });
          if (bi < blocks.length - 1) merged[merged.length - 1].options.breakLine = true;
          out.push(...merged);
        });
        return out;
      };
      try {
        for (const s of deck.slides) {
          const ps = P.addSlide();
          if (s.bgImg) ps.background = { data: await toPng(s.bgImg) }; else ps.background = { color: hex6(s.bg) || 'FFFFFF' };
          const dom = renderSlide(s, deck); host.textContent = ''; host.append(dom);
          for (const el of s.els) {
            const geo = { x: el.x / IN, y: el.y / IN, w: Math.max(el.w, 1) / IN, h: Math.max(el.h, 1) / IN };
            if (el.rot) geo.rotate = el.rot;
            if (el.type === 'image') { try { ps.addImage(Object.assign({ data: await toPng(el.src) }, geo)); } catch (e) { console.warn('图片导出失败', e); } continue; }
            const line = el.stroke ? { color: hex6(el.stroke), width: Math.max(0.25, (el.sw || 1) * 0.75) } : undefined;
            if (el.shape === 'line') { ps.addShape(P.ShapeType.line, Object.assign({ line: Object.assign({ color: '000000', width: 1.5 }, line, el.arrow ? { endArrowType: 'triangle' } : null), flipV: !!el.flip }, geo)); continue; }
            const fill = el.fill ? { color: hex6(el.fill), transparency: alphaPct(el.fill) } : undefined;
            const tx = dom.querySelector('.sl-el[data-id="' + el.id + '"] .sl-tx');
            const hasText = !!(el.html && tx && tx.textContent.trim() !== '');
            if (!hasText) { if (fill || line) ps.addShape(SHAPE[el.shape] || P.ShapeType.rect, Object.assign({ fill: fill || { type: 'none' }, line }, geo)); continue; }
            const pad = (el.pad != null ? el.pad : 10) * 0.75;
            const opts = Object.assign({ shape: SHAPE[el.shape] || P.ShapeType.rect, valign: el.valign === 'middle' ? 'middle' : el.valign === 'bottom' ? 'bottom' : 'top', margin: pad, fit: 'none', wrap: true }, geo);
            if (fill) opts.fill = fill; if (line) opts.line = line;
            if (el.lh) opts.lineSpacingMultiple = Number(el.lh) / 1.2;
            ps.addText(runsOf(tx), opts);
          }
          if (s.notes) ps.addNotes(s.notes);
        }
      } finally { host.remove(); }
      return P.write({ outputType: 'blob' });
    }
    save(saveAs) { this.commitText(); return QY.saveFlow(this.tab, { ext: 'pptx', saveAs, build: () => this.toPPTX(), lossy: this.tab.fileName ? '动画与切换效果、图表、SmartArt、母版版式、艺术字等' : null }); }
    print(asPdf) {
      this.commitText();
      if (asPdf) QY.toast('在打印窗口的“目标打印机”里选择“另存为 PDF”', '', 5000);
      const d = this.deck;
      const html = d.slides.map((s) => renderSlide(s, d, '', true).outerHTML).join('');
      QY.printHTML(html, '@page{size:' + d.w + 'px ' + d.h + 'px;margin:0}html,body{margin:0;padding:0}' + SLIDE_CSS + '.sl-slide{break-after:page;page-break-after:always;-webkit-print-color-adjust:exact;print-color-adjust:exact}');
    }
    onShow() { this.layout(); this.wrap.focus({ preventScroll: true }); }
    onHide() { this.closeShow?.(); this.commitText(); }
    destroy() { this.closeShow?.(); this.ro.disconnect(); }
  }

  function buildTemplate(app, kind) {
    const d = app.deck;
    const set = (slide, texts) => { const ph = slide.els.filter((e) => e.ph); texts.forEach((t, i) => { if (ph[i] && t != null) ph[i].html = Array.isArray(t) ? '<ul>' + t.map((x) => '<li>' + QY.esc(x) + '</li>').join('') + '</ul>' : '<p>' + QY.esc(t) + '</p>'; }); return slide; };
    const year = new Date().getFullYear();
    if (kind === 'report') {
      d.theme = 1;
      d.slides = [
        set(app.newSlide('title'), [year + ' 年度工作汇报', '汇报人：×××　　部门：××××']),
        set(app.newSlide('content'), ['目录', ['工作回顾', '重点成果', '问题与不足', '下阶段计划']]),
        set(app.newSlide('section'), ['一、工作回顾', '本阶段主要工作与完成情况']),
        set(app.newSlide('two'), ['重点成果', ['完成 ×× 项目上线，覆盖 ×× 用户', '关键指标同比提升 ××%', '建立 ×× 流程规范'], ['团队规模从 × 人增长到 × 人', '获得 ×× 奖项 / 认证', '客户满意度达到 ××%']]),
        set(app.newSlide('content'), ['问题与不足', ['问题一：××××，原因是 ××××', '问题二：××××，影响了 ××××', '改进方向：××××']]),
        set(app.newSlide('content'), ['下阶段计划', ['目标一：在 × 月前完成 ××××', '目标二：将 ×× 指标提升至 ××', '所需支持：××××']]),
        set(app.newSlide('title'), ['谢谢', '请批评指正']),
      ];
    } else {
      d.theme = 2;
      d.slides = [
        set(app.newSlide('title'), ['×× 项目计划', '项目负责人：×××　　' + year + ' 年 × 月']),
        set(app.newSlide('content'), ['项目背景与目标', ['背景：为什么要做这个项目', '目标：可衡量的成功标准', '范围：包含与不包含的内容']]),
        set(app.newSlide('two'), ['里程碑与分工', ['第 1 阶段：需求与方案（× 周）', '第 2 阶段：开发与联调（× 周）', '第 3 阶段：测试与上线（× 周）'], ['产品：×××', '研发：×××、×××', '测试：×××', '运营：×××']]),
        set(app.newSlide('content'), ['风险与应对', ['风险一：×××× → 应对措施', '风险二：×××× → 应对措施', '需要决策的事项：××××']]),
      ];
    }
  }

  QY.registerModule('slides', {
    async create(tab, src) {
      const app = new Slides(tab);
      if (src.file) { const deck = await QY.pptxImport(await src.file.arrayBuffer()); app.deck = Object.assign({ theme: 0 }, deck); }
      else if (src.template) buildTemplate(app, src.template);
      else app.deck.slides = [app.newSlide('title')];
      app.cur = 0;
      app.layout(); app.renderStage(); app.renderThumbs(true); app.syncToolbar();
      tab.setDirty(false);
      return app;
    },
  });
})();
