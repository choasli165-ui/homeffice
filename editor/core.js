/* 轻页 Office — MIT · DOM 与工具栏适配，授权见 NOTICE.md */
(function () {
  'use strict';
  const QY = (window.QY = { modules: {}, tabs: [], active: null });

  /* ---------------- DOM 工具 ---------------- */
  const h = (QY.h = function (tag, props, ...kids) {
    const el = document.createElement(tag);
    if (props) {
      for (const k in props) {
        const v = props[k];
        if (v == null || v === false) continue;
        if (k === 'class') el.className = v;
        else if (k === 'style' && typeof v === 'object') Object.assign(el.style, v);
        else if (k === 'html') el.innerHTML = v;
        else if (k === 'text') el.textContent = v;
        else if (k === 'dataset') Object.assign(el.dataset, v);
        else if (k.startsWith('on') && typeof v === 'function') el.addEventListener(k.slice(2).toLowerCase(), v);
        else if (k in el && k !== 'list' && k !== 'type') { try { el[k] = v; } catch (e) { el.setAttribute(k, v); } }
        else el.setAttribute(k, v);
      }
    }
    for (const kid of kids.flat(Infinity)) {
      if (kid == null || kid === false) continue;
      el.append(kid.nodeType ? kid : document.createTextNode(String(kid)));
    }
    return el;
  });

  QY.esc = (s) => String(s == null ? '' : s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  QY.clamp = (v, a, b) => Math.max(a, Math.min(b, v));
  QY.uid = () => Math.random().toString(36).slice(2, 10);
  QY.extOf = (name) => { const m = /\.([a-z0-9]+)$/i.exec(name || ''); return m ? m[1].toLowerCase() : ''; };
  QY.baseName = (name) => String(name || '').replace(/\.[a-z0-9]+$/i, '');
  QY.debounce = (fn, ms) => { let t; return (...a) => { clearTimeout(t); t = setTimeout(() => fn(...a), ms); }; };
  QY.fmtSize = (n) => (n < 1024 ? n + ' B' : n < 1048576 ? (n / 1024).toFixed(1) + ' KB' : (n / 1048576).toFixed(1) + ' MB');
  QY.fmtTime = (t) => {
    const d = new Date(t), now = new Date(), p = (x) => String(x).padStart(2, '0');
    const hm = p(d.getHours()) + ':' + p(d.getMinutes());
    if (d.toDateString() === now.toDateString()) return '今天 ' + hm;
    return d.getFullYear() + '-' + p(d.getMonth() + 1) + '-' + p(d.getDate()) + ' ' + hm;
  };

  /* ---------------- 图标 ---------------- */
  const ICONS = {
    plus: 'M12 5v14M5 12h14', x: 'M6 6l12 12M18 6L6 18', check: 'M5 12l5 5 9-10',
    save: 'M5 3h11l3 3v15H5zM8 3v6h7V3M8 21v-7h8v7', open: 'M3 7V5h6l2 2h10v12H3z',
    print: 'M7 8V3h10v5M7 17H4V8h16v9h-3M7 14h10v7H7z',
    undo: 'M8 6L3 11l5 5M3 11h11a5 5 0 0 1 0 10h-3', redo: 'M16 6l5 5-5 5M21 11H10a5 5 0 0 0 0 10h3',
    alignLeft: 'M4 6h16M4 10h10M4 14h16M4 18h10', alignCenter: 'M4 6h16M7 10h10M4 14h16M7 18h10',
    alignRight: 'M4 6h16M10 10h10M4 14h16M10 18h10', alignJustify: 'M4 6h16M4 10h16M4 14h16M4 18h16',
    listUl: 'M9 6h11M9 12h11M9 18h11M4.5 6h.01M4.5 12h.01M4.5 18h.01',
    listOl: 'M10 6h10M10 12h10M10 18h10M4 4.5l1.2-.8V8M3.8 11h2.4l-2.4 3h2.6M3.8 16.5h2.2l-1.2 1.3c1.6 0 1.8 2.2-1.2 2.2',
    indent: 'M4 6h16M11 10h9M11 14h9M4 18h16M4 9.5l3 2.5-3 2.5z', outdent: 'M4 6h16M11 10h9M11 14h9M4 18h16M7 9.5L4 12l3 2.5z',
    table: 'M3 5h18v14H3zM3 10h18M3 15h18M9 5v14M15 5v14', image: 'M3 5h18v14H3zM3 16l5-5 4 4 3-3 6 6M15.5 9.5h.01',
    link: 'M10 14a4 4 0 0 0 5.7 0l3-3a4 4 0 0 0-5.7-5.7l-1 1M14 10a4 4 0 0 0-5.7 0l-3 3a4 4 0 0 0 5.7 5.7l1-1',
    search: 'M11 4a7 7 0 1 0 0 14 7 7 0 0 0 0-14zM21 21l-5-5', trash: 'M4 7h16M9 7V4h6v3M6 7l1 13h10l1-13M10 11v6M14 11v6',
    copy: 'M9 9h11v11H9zM5 15H4V4h11v1', download: 'M12 4v11M7 11l5 5 5-5M4 20h16', upload: 'M12 16V5M7 9l5-5 5 5M4 20h16',
    play: 'M7 4l13 8-13 8z', sun: 'M12 8a4 4 0 1 0 0 8 4 4 0 0 0 0-8zM12 2v2M12 20v2M2 12h2M20 12h2M5 5l1.5 1.5M17.5 17.5L19 19M5 19l1.5-1.5M17.5 6.5L19 5',
    moon: 'M20 14.5A8.5 8.5 0 0 1 9.5 4 8.5 8.5 0 1 0 20 14.5z', home: 'M3 11l9-8 9 8M5 10v10h5v-6h4v6h5V10',
    doc: 'M6 3h8l4 4v14H6zM14 3v4h4M9 12h6M9 16h6', sheet: 'M4 4h16v16H4zM4 9h16M4 14h16M10 4v16', slides: 'M3 5h18v12H3zM12 17v4M8 21h8',
    pdf: 'M6 3h8l4 4v14H6zM14 3v4h4M9 17v-4h1.5a1.2 1.2 0 0 1 0 2.5H9', text: 'M5 5h14M12 5v14M9 19h6',
    shape: 'M4 4h9v9H4zM15 21a5 5 0 1 0 0-10 5 5 0 0 0 0 10z', rotate: 'M20 12a8 8 0 1 1-2.3-5.6M20 4v4h-4',
    chevDown: 'M6 9l6 6 6-6', chevUp: 'M6 15l6-6 6 6', chevLeft: 'M15 6l-6 6 6 6', chevRight: 'M9 6l6 6-6 6',
    pen: 'M4 20l4-1L19 8l-3-3L5 16zM14 7l3 3', highlight: 'M4 20h16M8 15l-1-3 8-8 3 3-8 8z',
    filter: 'M4 5h16l-6 7v6l-4 2v-8z', chart: 'M4 20V4M4 20h16M8 16v-5M12 16V8M16 16v-3',
    freeze: 'M3 5h18v14H3zM3 10h18M9 5v14', fullscreen: 'M4 9V4h5M20 9V4h-5M4 15v5h5M20 15v5h-5',
    sign: 'M3 17c3-6 5-9 6-7s-2 7 0 7 3-4 5-4 1 3 3 3h4', pages: 'M8 3h11v14H8zM5 7v14h11',
    merge: 'M4 5h16v14H4zM8 12h8M10 10l-2 2 2 2M14 10l2 2-2 2', more: 'M5 12h.01M12 12h.01M19 12h.01',
    eraser: 'M4 16l9-9 6 6-6 6H8zM10 19h10', info: 'M12 3a9 9 0 1 0 0 18 9 9 0 0 0 0-18zM12 11v6M12 7.5h.01',
    layout: 'M3 4h18v16H3zM3 9h18M9 9v11', notes: 'M5 4h14v16H5zM8 8h8M8 12h8M8 16h5', stamp: 'M8 3h8l-1 8h4v4H5v-4h4zM5 20h14',
    wrap: 'M4 6h16M4 12h13a3 3 0 0 1 0 6h-4M13 16l-2 2 2 2M4 18h4', border: 'M4 4h16v16H4zM4 12h16M12 4v16',
    sortAsc: 'M4 6h7M4 12h10M4 18h13M18 4v10M15 7l3-3 3 3', sortDesc: 'M4 6h13M4 12h10M4 18h7M18 10v10M15 17l3 3 3-3',
    eye: 'M2 12s4-7 10-7 10 7 10 7-4 7-10 7S2 12 2 12zM12 9a3 3 0 1 0 0 6 3 3 0 0 0 0-6z', lock: 'M6 11h12v9H6zM9 11V8a3 3 0 0 1 6 0v3',
    brush: 'M14 3l7 7-9 5-3-3zM9 12l-5 5c0 2 1 3 3 3l5-5', break: 'M4 4v5h16V4M4 20v-5h16v5M3 12h2M8 12h2M14 12h2M19 12h2',
    sum: 'M17 5H6l6 7-6 7h11', fx: 'M9 20c2 0 2-2 2.5-5L13 7c.5-3 1-3 3-3M7 11h8', cursor: 'M5 3l14 8-6 2-2 6z',
  };
  QY.icon = function (name, size) {
    const d = ICONS[name] || ICONS.info;
    const s = size || 18;
    const span = document.createElement('span');
    span.className = 'ico';
    span.innerHTML = `<svg viewBox="0 0 24 24" width="${s}" height="${s}" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="${d}"/></svg>`;
    return span;
  };

  /* ---------------- 第三方库按需加载 ---------------- */
  const LIBS = {
    jszip: ['lib/jszip.min.js'],
    docxPreview: ['lib/jszip.min.js', 'lib/docx-preview.min.js'],
    docx: ['lib/docx.iife.js'],
    purify: ['lib/purify.min.js'],
    marked: ['lib/marked.umd.js'],
    exceljs: ['lib/exceljs.min.js'],
    xlsx: ['lib/xlsx.full.min.js'],
    chart: ['lib/chart.umd.min.js'],
    pptxgen: ['lib/jszip.min.js', 'lib/pptxgen.min.js'],
    pdflib: ['lib/pdf-lib.min.js'],
    pdfjs: [],
  };
  const scriptCache = {};
  QY.lib = {};
  QY.loadScript = function (src) {
    if (!scriptCache[src]) {
      scriptCache[src] = new Promise((res, rej) => {
        const s = document.createElement('script');
        s.src = src;
        s.onload = res;
        s.onerror = () => { delete scriptCache[src]; rej(new Error('组件加载失败：' + src)); };
        document.head.append(s);
      });
    }
    return scriptCache[src];
  };
  QY.need = async function (...names) {
    for (const n of names) {
      for (const src of LIBS[n]) await QY.loadScript(src);
      // docx 与 docx-preview 都占用全局名 docx：加载后立即各自另存
      if (n === 'docxPreview' && !QY.lib.docxPreview) QY.lib.docxPreview = window.docx;
      if (n === 'docx' && !QY.lib.docx) QY.lib.docx = window.docx;
      if (n === 'pdfjs' && !QY._pdfjsReady) {
        window.pdfjsLib = await import('/pdf.js');
        window.pdfjsLib.GlobalWorkerOptions.workerSrc = '/pdf.worker.js';
        QY._pdfjsReady = true;
      }
    }
  };

  /* ---------------- 提示 / 对话框 / 菜单 ---------------- */
  QY.toast = function (msg, type, ms) {
    const el = h('div', { class: 'toast ' + (type || '') }, msg);
    document.getElementById('toasts').append(el);
    setTimeout(() => { el.classList.add('out'); setTimeout(() => el.remove(), 300); }, ms || (type === 'error' ? 6000 : 2600));
  };

  QY.dialog = function ({ title, content, buttons, width, onOpen }) {
    return new Promise((resolve) => {
      const body = h('div', { class: 'dlg-body' });
      if (typeof content === 'string') body.append(h('div', { class: 'dlg-text', text: content }));
      else if (content) body.append(content);
      const close = (v) => { document.removeEventListener('keydown', onKey, true); mask.remove(); resolve(v); };
      const foot = h('div', { class: 'dlg-foot' });
      (buttons || [{ label: '确定', primary: true, value: true }]).forEach((b) => {
        foot.append(h('button', {
          class: 'btn' + (b.primary ? ' primary' : '') + (b.danger ? ' danger' : ''),
          onClick: async () => {
            if (b.onClick) { const r = await b.onClick(body); if (r === false) return; close(r === undefined ? b.value : r); }
            else close(b.value);
          },
        }, b.label));
      });
      const card = h('div', { class: 'dlg', style: { width: (width || 420) + 'px' }, role: 'dialog', 'aria-modal': 'true' },
        h('div', { class: 'dlg-head' }, h('span', { text: title || '' }), h('button', { class: 'dlg-x', title: '关闭', onClick: () => close(null) }, QY.icon('x', 16))),
        body, foot);
      const mask = h('div', { class: 'dlg-mask', onMousedown: (e) => { if (e.target === mask) close(null); } }, card);
      const onKey = (e) => {
        if (e.key === 'Escape') { e.stopPropagation(); close(null); }
        else if (e.key === 'Enter' && e.target.tagName !== 'TEXTAREA' && e.target.tagName !== 'BUTTON') {
          const p = foot.querySelector('.btn.primary'); if (p) { e.preventDefault(); e.stopPropagation(); p.click(); }
        }
      };
      document.addEventListener('keydown', onKey, true);
      document.body.append(mask);
      const first = body.querySelector('input,select,textarea');
      if (first) { first.focus(); if (first.select) first.select(); } else { const p = foot.querySelector('.btn.primary'); if (p) p.focus(); }
      if (onOpen) onOpen(body, close);
    });
  };
  QY.alert = (msg, title) => QY.dialog({ title: title || '提示', content: msg });
  QY.confirm = (msg, opts) => QY.dialog({
    title: (opts && opts.title) || '请确认', content: msg,
    buttons: [{ label: '取消', value: false }, { label: (opts && opts.ok) || '确定', primary: true, danger: opts && opts.danger, value: true }],
  }).then((v) => !!v);
  QY.prompt = function (title, label, def) {
    const input = h('input', { class: 'inp', type: 'text', value: def == null ? '' : def });
    return QY.dialog({
      title, content: h('label', { class: 'field' }, h('span', { text: label || '' }), input),
      buttons: [{ label: '取消', value: null }, { label: '确定', primary: true, onClick: () => input.value }],
    });
  };
  /* 表单对话框：fields = [{key,label,type:'text|number|select|checkbox|textarea|color',value,options,min,max,step}] */
  QY.form = function (title, fields, opts) {
    const els = {};
    const body = h('div', { class: 'form' }, fields.map((f) => {
      let inp;
      if (f.type === 'select') inp = h('select', { class: 'inp' }, f.options.map((o) => { const [v, l] = Array.isArray(o) ? o : [o, o]; return h('option', { value: v, selected: String(v) === String(f.value) }, l); }));
      else if (f.type === 'checkbox') inp = h('input', { type: 'checkbox', checked: !!f.value });
      else if (f.type === 'textarea') inp = h('textarea', { class: 'inp', rows: f.rows || 4, value: f.value || '' });
      else if (f.type === 'note') return h('div', { class: 'form-note', text: f.label });
      else inp = h('input', { class: 'inp', type: f.type || 'text', value: f.value == null ? '' : f.value, min: f.min, max: f.max, step: f.step, placeholder: f.placeholder });
      els[f.key] = inp;
      return h('label', { class: 'field' + (f.type === 'checkbox' ? ' inline' : '') }, h('span', { text: f.label }), inp);
    }));
    return QY.dialog({
      title, content: body, width: (opts && opts.width) || 400,
      buttons: [{ label: '取消', value: null }, {
        label: (opts && opts.ok) || '确定', primary: true, onClick: () => {
          const out = {};
          fields.forEach((f) => { if (!els[f.key]) return; const e = els[f.key]; out[f.key] = f.type === 'checkbox' ? e.checked : f.type === 'number' ? (e.value === '' ? null : Number(e.value)) : e.value; });
          return out;
        },
      }],
    });
  };

  let popEl = null;
  QY.closePopover = function () { if (popEl) { popEl.remove(); popEl = null; document.removeEventListener('mousedown', popOutside, true); document.removeEventListener('keydown', popKey, true); } };
  function popOutside(e) { if (popEl && !popEl.contains(e.target)) QY.closePopover(); }
  function popKey(e) { if (e.key === 'Escape') QY.closePopover(); }
  QY.popover = function (anchor, content, opts) {
    QY.closePopover();
    popEl = h('div', { class: 'popover ' + ((opts && opts.cls) || '') }, content);
    // 不抢走编辑区的光标
    if (!(opts && opts.focusable)) popEl.addEventListener('mousedown', (e) => { if (!/^(INPUT|SELECT|TEXTAREA)$/.test(e.target.tagName)) e.preventDefault(); });
    document.body.append(popEl);
    const r = anchor.getBoundingClientRect ? anchor.getBoundingClientRect() : { left: anchor.x, right: anchor.x, top: anchor.y, bottom: anchor.y };
    const pw = popEl.offsetWidth, ph = popEl.offsetHeight;
    let x = r.left, y = r.bottom + 4;
    if (x + pw > innerWidth - 8) x = Math.max(8, innerWidth - pw - 8);
    if (y + ph > innerHeight - 8) y = Math.max(8, r.top - ph - 4);
    popEl.style.left = x + 'px'; popEl.style.top = y + 'px';
    setTimeout(() => { document.addEventListener('mousedown', popOutside, true); document.addEventListener('keydown', popKey, true); }, 0);
    return popEl;
  };
  QY.menu = function (anchor, items, opts) {
    const list = h('div', { class: 'menu' }, items.filter(Boolean).map((it) => {
      if (it.sep) return h('div', { class: 'menu-sep' });
      if (it.header) return h('div', { class: 'menu-head', text: it.header });
      return h('button', {
        class: 'menu-item' + (it.checked ? ' checked' : '') + (it.danger ? ' danger' : ''), disabled: it.disabled,
        style: it.style, onClick: () => { QY.closePopover(); it.onClick && it.onClick(); },
      }, it.icon ? QY.icon(it.icon, 16) : h('span', { class: 'menu-gap' }, it.checked ? '✓' : ''), h('span', { class: 'menu-label', text: it.label }), it.hint ? h('span', { class: 'menu-hint', text: it.hint }) : null);
    }));
    return QY.popover(anchor, list, opts);
  };

  const PALETTE = ['#000000', '#434343', '#666666', '#999999', '#cccccc', '#efefef', '#f7f7f7', '#ffffff',
    '#c00000', '#e03131', '#f08c00', '#f2c200', '#2f9e44', '#1098ad', '#1c7ed6', '#7048e8',
    '#ffc9c9', '#ffd8a8', '#ffec99', '#d8f5a2', '#b2f2bb', '#99e9f2', '#a5d8ff', '#d0bfff',
    '#8a1c1c', '#a85d00', '#8a6d00', '#2b6a1e', '#0b5d6b', '#134e8a', '#3b2a94', '#862e9c'];
  QY.colorPicker = function (anchor, onPick, opts) {
    const custom = h('input', { type: 'color', class: 'cp-custom', value: (opts && opts.value) || '#3370ff', onChange: (e) => { QY.closePopover(); onPick(e.target.value); } });
    const box = h('div', { class: 'cp' },
      opts && opts.none ? h('button', { class: 'cp-none', onClick: () => { QY.closePopover(); onPick(null); } }, opts.none) : null,
      h('div', { class: 'cp-grid' }, PALETTE.map((c) => h('button', { class: 'cp-sw', title: c, style: { background: c }, onClick: () => { QY.closePopover(); onPick(c); } }))),
      h('label', { class: 'cp-more' }, '其他颜色', custom));
    QY.popover(anchor, box, { focusable: false });
  };

  /* ---------------- 工具栏组件 ---------------- */
  const keepFocus = (e) => e.preventDefault();
  QY.tb = {
    btn(o) {
      const b = h('button', { class: 'tb-btn' + (o.cls ? ' ' + o.cls : '') + (o.label ? ' has-label' : ''), title: o.title || o.label || '', onMousedown: keepFocus, onClick: (e) => o.onClick && o.onClick(e, b) },
        o.icon ? QY.icon(o.icon, o.size) : null, o.glyph ? h('span', { class: 'glyph', html: o.glyph }) : null, o.label ? h('span', { class: 'tb-label', text: o.label }) : null,
        o.caret ? QY.icon('chevDown', 12) : null);
      if (o.id) b.dataset.id = o.id;
      return b;
    },
    sep: () => h('span', { class: 'tb-sep' }),
    group: (...items) => h('div', { class: 'tb-group' }, items),
    /* 自绘下拉框：不会夺走编辑区焦点 */
    dropdown(o) {
      const label = h('span', { class: 'dd-label', text: o.label || '' });
      const b = h('button', { class: 'tb-dd', title: o.title || '', style: { width: o.width ? o.width + 'px' : null }, onMousedown: keepFocus }, label, QY.icon('chevDown', 12));
      b.addEventListener('click', () => {
        const items = (typeof o.items === 'function' ? o.items() : o.items).map((it) => (it.sep || it.header) ? it : { label: it.label, style: it.style, checked: b.dataset.value === String(it.value), onClick: () => { b.setValue(it.value, it.label); o.onPick(it.value, it); } });
        QY.menu(b, items, { cls: 'menu-scroll' });
      });
      b.setValue = (v, text) => {
        b.dataset.value = v == null ? '' : String(v);
        if (text == null) { const f = (typeof o.items === 'function' ? o.items() : o.items).find((it) => String(it.value) === String(v)); text = f ? f.label : (v == null ? '' : String(v)); }
        label.textContent = text;
      };
      if (o.value != null) b.setValue(o.value);
      return b;
    },
    color(o) {
      const bar = h('span', { class: 'color-bar', style: { background: o.value || 'transparent' } });
      const main = h('button', { class: 'tb-btn color-main', title: o.title, onMousedown: keepFocus, onClick: () => o.onPick(wrap.dataset.value === '' ? null : wrap.dataset.value) },
        h('span', { class: 'glyph', html: o.glyph || 'A' }), bar);
      const arrow = h('button', { class: 'tb-btn color-arrow', title: o.title, onMousedown: keepFocus, onClick: () => QY.colorPicker(wrap, (c) => { wrap.setValue(c); o.onPick(c); }, { none: o.none, value: wrap.dataset.value || undefined }) }, QY.icon('chevDown', 10));
      const wrap = h('span', { class: 'tb-color' }, main, arrow);
      wrap.setValue = (c) => { wrap.dataset.value = c || ''; bar.style.background = c || 'transparent'; bar.classList.toggle('none', !c); };
      wrap.setValue(o.value || null);
      return wrap;
    },
  };

  /* ---------------- 文件读写 ---------------- */
  const MIME = {
    docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    pdf: 'application/pdf', csv: 'text/csv', txt: 'text/plain', md: 'text/markdown', html: 'text/html',
    png: 'image/png', jpg: 'image/jpeg', zip: 'application/zip', json: 'application/json',
  };
  QY.mime = (ext) => MIME[ext] || 'application/octet-stream';

  QY.readBuffer = (file) => file.arrayBuffer();
  QY.readText = async function (file) {
    const buf = new Uint8Array(await file.arrayBuffer());
    try { return new TextDecoder('utf-8', { fatal: true }).decode(buf); }
    catch (e) { try { return new TextDecoder('gb18030').decode(buf); } catch (e2) { return new TextDecoder().decode(buf); } }
  };
  QY.blobToDataURL = (blob) => new Promise((res, rej) => { const r = new FileReader(); r.onload = () => res(r.result); r.onerror = rej; r.readAsDataURL(blob); });
  QY.dataURLToBytes = function (url) {
    const m = /^data:([^;,]+)?(;base64)?,(.*)$/s.exec(url);
    if (!m) return null;
    const bin = m[2] ? atob(m[3]) : decodeURIComponent(m[3]);
    const bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    return { bytes, mime: m[1] || 'application/octet-stream' };
  };
  QY.loadImage = (src) => new Promise((res, rej) => { const im = new Image(); im.onload = () => res(im); im.onerror = () => rej(new Error('图片无法加载')); im.src = src; });
  /* 选择文件（用隐藏的 input，所有浏览器都可用） */
  QY.pickFiles = function (accept, multiple) {
    return new Promise((res) => {
      const inp = h('input', { type: 'file', accept: accept || '', multiple: !!multiple, style: { display: 'none' } });
      inp.addEventListener('change', () => { res([...inp.files]); inp.remove(); });
      inp.addEventListener('cancel', () => { res([]); inp.remove(); });
      document.body.append(inp); inp.click();
    });
  };
  QY.pickImage = async function () {
    const [f] = await QY.pickFiles('image/*');
    if (!f) return null;
    return QY.blobToDataURL(f);
  };

  QY.printHTML = function (bodyHTML, css) {
    const f = h('iframe', { class: 'print-frame', 'aria-hidden': 'true' });
    document.body.append(f);
    const d = f.contentDocument;
    d.open();
    d.write('<!doctype html><html><head><meta charset="utf-8"><title>打印</title><style>' + (css || '') + '</style></head><body>' + bodyHTML + '</body></html>');
    d.close();
    const imgs = [...d.images].filter((im) => !im.complete);
    Promise.all(imgs.map((im) => new Promise((r) => { im.onload = im.onerror = r; }))).then(() => {
      setTimeout(() => { f.contentWindow.focus(); f.contentWindow.print(); setTimeout(() => f.remove(), 120000); }, 80);
    });
  };
  QY.registerModule = (type, mod) => { QY.modules[type] = mod; };
})();
