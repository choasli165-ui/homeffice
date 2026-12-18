/* Adapted from 轻页Office (MIT) for homeffice办公. */
/* 轻页 Office — 电子表格：数据模型、虚拟网格、选区/编辑、撤销、格式、排序筛选 */
(function () {
  'use strict';
  const { h, tb } = QY;
  const F = window.QYFormula;
  const HW = 46, HH = 24, DEF_W = 88, DEF_H = 24, KEYC = 16384;
  const key = (r, c) => r * KEYC + c;
  const MAX_ROWS = 1048576;
  const fits = (r,c,h,w) => {
    if (h > 0 && w > 0 && r >= 0 && c >= 0 && r+h <= MAX_ROWS && c+w <= KEYC && h*w <= 500000) return true;
    QY.toast('区域过大或超出工作表范围，请缩小选区。');
    return false;
  };
  const esc = QY.esc;

  function newSheet(name) {
    return { name, cells: new Map(), colW: {}, rowH: {}, merges: [], frozen: { r: 0, c: 0 }, hidden: new Set(), filter: null, charts: [] };
  }
  const cloneFilter = (f) => (f ? { r1: f.r1, c1: f.c1, r2: f.r2, c2: f.c2, cols: Object.fromEntries(Object.entries(f.cols).map(([k, v]) => [k, new Set(v)])) } : null);
  function snapSheet(s) {
    return { name: s.name, cells: new Map(s.cells), colW: Object.assign({}, s.colW), rowH: Object.assign({}, s.rowH), merges: s.merges.map((m) => Object.assign({}, m)), frozen: Object.assign({}, s.frozen), hidden: new Set(s.hidden), filter: cloneFilter(s.filter), charts: s.charts.map((c) => Object.assign({}, c)) };
  }

  const cssCache = new WeakMap();
  function styleCss(st) {
    let s = cssCache.get(st);
    if (s !== undefined) return s;
    s = '';
    if (st.b) s += 'font-weight:700;';
    if (st.i) s += 'font-style:italic;';
    if (st.u || st.s) s += 'text-decoration:' + (st.u ? 'underline ' : '') + (st.s ? 'line-through' : '') + ';';
    if (st.color) s += 'color:' + st.color + ';';
    if (st.bg) s += 'background:' + st.bg + ';background-clip:border-box;';
    if (st.fs) s += 'font-size:' + st.fs + 'pt;';
    if (st.ff) s += "font-family:'" + String(st.ff).replace(/['"<>;]/g, '') + "',var(--font);";
    if (st.al) s += 'justify-content:' + (st.al === 'center' ? 'center' : st.al === 'right' ? 'flex-end' : 'flex-start') + ';text-align:' + st.al + ';';
    if (st.va) s += 'align-items:' + (st.va === 'top' ? 'flex-start' : st.va === 'middle' ? 'center' : 'flex-end') + ';';
    if (st.wrap) s += 'white-space:pre-wrap;word-break:break-all;overflow:hidden;';
    if (st.bd) { for (const side of ['t', 'r', 'b', 'l']) if (st.bd[side]) s += 'border-' + { t: 'top', r: 'right', b: 'bottom', l: 'left' }[side] + '-color:' + st.bd[side] + ';'; }
    cssCache.set(st, s);
    return s;
  }

  const NUM_FORMATS = [
    ['', '常规'], ['0', '整数  1235'], ['0.00', '数值  1234.50'], ['#,##0.00', '千分位  1,234.50'], ['¥#,##0.00', '货币  ¥1,234.50'],
    ['0%', '百分比  12%'], ['0.00%', '百分比  12.34%'], ['0.00E+00', '科学计数  1.23E+03'],
    ['yyyy-mm-dd', '日期  2024-03-15'], ['yyyy"年"m"月"d"日"', '日期  2024年3月15日'], ['yyyy-mm-dd hh:mm', '日期时间'], ['hh:mm:ss', '时间  13:30:00'], ['@', '文本'],
  ];

  class SheetApp {
    constructor(tab) {
      this.tab = tab;
      this.sheets = [newSheet('Sheet1')];
      this.si = 0;
      this.sel = { r1: 0, c1: 0, r2: 0, c2: 0 };
      this.cur = { r: 0, c: 0 };
      this.undoStack = []; this.redoStack = [];
      this.editing = false; this.clip = null;
      this.engine = new F.Engine({
        getCell: (si, r, c) => this.sheets[si].cells.get(key(r, c)),
        sheetIndex: (n) => this.sheets.findIndex((s) => s.name.toLowerCase() === String(n).toLowerCase()),
        bounds: (si) => this.bounds(this.sheets[si]),
      });
      this.build();
    }
    get sheet() { return this.sheets[this.si]; }

    /* ---------- 模型 ---------- */
    bounds(s) {
      if (!s._b) {
        let R = 0, C = 0;
        for (const k of s.cells.keys()) { const r = Math.floor(k / KEYC), c = k % KEYC; if (r >= R) R = r + 1; if (c >= C) C = c + 1; }
        for (const m of s.merges) { if (m.r2 >= R) R = m.r2 + 1; if (m.c2 >= C) C = m.c2 + 1; }
        s._b = { rows: R, cols: C };
      }
      return s._b;
    }
    getCell(r, c) { return this.sheet.cells.get(key(r, c)); }
    setCell(r, c, cell, s) {
      s = s || this.sheet;
      if (!cell || ((cell.v == null || cell.v === '') && cell.f == null && !cell.s)) s.cells.delete(key(r, c));
      else s.cells.set(key(r, c), cell);
    }
    value(r, c, si) { si = si == null ? this.si : si; return this.engine.cellValue(si, r, c); }
    text(r, c) {
      const cell = this.getCell(r, c);
      if (!cell) return '';
      const v = cell.f != null ? this.value(r, c) : cell.v;
      return F.formatValue(v, cell.s && cell.s.fmt);
    }
    /* 单元格的可编辑原文 */
    raw(r, c) {
      const cell = this.getCell(r, c);
      if (!cell) return '';
      if (cell.f != null) return '=' + cell.f;
      const v = cell.v;
      if (v == null) return '';
      if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
      if (typeof v === 'number') {
        const fmt = cell.s && cell.s.fmt;
        if (F.isDateFmt(fmt)) { const hasTime = Math.abs(v - Math.round(v)) > 1e-9; return F.formatValue(v, v < 1 ? 'hh:mm:ss' : hasTime ? 'yyyy-mm-dd hh:mm:ss' : 'yyyy-mm-dd'); }
        if (fmt && /%/.test(fmt)) return F.formatValue(v * 100, '') + '%';
        return F.formatValue(v, '');
      }
      return String(v);
    }
    setInput(r, c, text) {
      const old = this.getCell(r, c);
      let st = old && old.s;
      if (st && st.fmt === '@' && text !== '') { this.setCell(r, c, { v: String(text), s: st }); return; }
      const p = F.parseInput(text);
      if (p.f != null) {
        let f = p.f;
        const open = (f.match(/\(/g) || []).length - (f.match(/\)/g) || []).length;
        if (open > 0 && !/"[^"]*$/.test(f.replace(/"[^"]*"/g, ''))) f += ')'.repeat(open);
        this.setCell(r, c, { f, s: st });
        return;
      }
      if (p.fmt && !(st && st.fmt)) st = Object.assign({}, st, { fmt: p.fmt });
      this.setCell(r, c, { v: p.v, s: st });
    }
    patchStyle(r, c, patch) {
      const old = this.getCell(r, c) || {};
      const st = Object.assign({}, old.s, patch);
      for (const k in st) if (st[k] == null || st[k] === false) delete st[k];
      const next = { v: old.v, f: old.f, s: Object.keys(st).length ? st : undefined };
      if (old.cv !== undefined) next.cv = old.cv;
      this.setCell(r, c, next);
    }
    mergeAt(r, c) {
      const s = this.sheet;
      if (!s.merges.length) return null;
      if (!s._mm) { s._mm = new Map(); for (const m of s.merges) for (let i = m.r1; i <= m.r2; i++) for (let j = m.c1; j <= m.c2; j++) s._mm.set(key(i, j), m); }
      return s._mm.get(key(r, c)) || null;
    }
    expandMerges(rg) {
      const s = this.sheet;
      if (!s.merges.length) return rg;
      let changed = true;
      rg = Object.assign({}, rg);
      while (changed) {
        changed = false;
        for (const m of s.merges) {
          if (m.r1 <= rg.r2 && m.r2 >= rg.r1 && m.c1 <= rg.c2 && m.c2 >= rg.c1) {
            if (m.r1 < rg.r1) { rg.r1 = m.r1; changed = true; } if (m.r2 > rg.r2) { rg.r2 = m.r2; changed = true; }
            if (m.c1 < rg.c1) { rg.c1 = m.c1; changed = true; } if (m.c2 > rg.c2) { rg.c2 = m.c2; changed = true; }
          }
        }
      }
      return rg;
    }

    /* ---------- 撤销 ---------- */
    checkpoint(all) {
      const entry = all ? { all: this.sheets.map(snapSheet), si: this.si } : { si: this.si, sheet: snapSheet(this.sheet) };
      this.undoStack.push(entry);
      let total = 0; for (const s of this.sheets) total += s.cells.size;
      const limit = Math.max(6, Math.min(100, Math.floor(4e6 / Math.max(1, total))));
      while (this.undoStack.length > limit) this.undoStack.shift();
      this.redoStack.length = 0;
    }
    swapState(from, to) {
      const e = from.pop();
      if (!e) return;
      to.push(e.all ? { all: this.sheets.map(snapSheet), si: this.si } : { si: e.si, sheet: snapSheet(this.sheets[e.si]) });
      if (e.all) this.sheets = e.all; else this.sheets[e.si] = e.sheet;
      this.si = Math.min(e.si, this.sheets.length - 1);
      this.changed(true);
      this.renderTabs();
    }
    undo() { this.commitEdit(); this.swapState(this.undoStack, this.redoStack); }
    redo() { this.commitEdit(); this.swapState(this.redoStack, this.undoStack); }

    changed(structural) {
      for (const s of this.sheets) { s._b = null; s._fk = null; if (structural) s._mm = null; }
      this.engine.invalidate();
      this.warmed = false;
      this.tab.setDirty();
      this.layout();
      this.render();
      this.updateBars();
      this.scheduleCharts();
    }
    /* 按行序预先计算公式，避免很长的依赖链导致递归过深 */
    warm() {
      this.warmed = true;
      this.sheets.forEach((s, si) => {
        if (!s._fk) { s._fk = []; for (const [k, cell] of s.cells) if (cell.f != null) s._fk.push(k); s._fk.sort((a, b) => a - b); }
        if (s._fk.length < 300) return;
        for (const k of s._fk) this.engine.cellValue(si, Math.floor(k / KEYC), k % KEYC);
      });
    }

    /* ---------- 布局 ---------- */
    layout() {
      const s = this.sheet, b = this.bounds(s);
      this.R = Math.min(MAX_ROWS,Math.max(b.rows + 60, 120, this.sel.r2 + 30));
      this.C = Math.min(KEYC,Math.max(b.cols + 8, 26, this.sel.c2 + 5));
      const X = (this.X = new Float64Array(this.C + 1)), Y = (this.Y = new Float64Array(this.R + 1));
      for (let c = 0; c < this.C; c++) X[c + 1] = X[c] + (s.colW[c] != null ? s.colW[c] : DEF_W);
      for (let r = 0; r < this.R; r++) Y[r + 1] = Y[r] + (s.hidden.has(r) ? 0 : s.rowH[r] != null ? s.rowH[r] : DEF_H);
      this.sizer.style.width = HW + X[this.C] + 'px';
      this.sizer.style.height = HH + Y[this.R] + 'px';
    }
    find(arr, n, v) { let lo = 0, hi = n - 1; while (lo < hi) { const mid = (lo + hi + 1) >> 1; if (arr[mid] <= v) lo = mid; else hi = mid - 1; } return lo; }
    rowAt(y) { return this.find(this.Y, this.R, Math.max(0, y)); }
    colAt(x) { return this.find(this.X, this.C, Math.max(0, x)); }

    /* ---------- 界面 ---------- */
    build() {
      const el = this.tab.el;
      this.toolbar = h('div', { class: 'toolbar' });
      this.nameBox = h('input', { class: 'name-box', title: '名称框：输入 B12 或 A1:C5 后回车可跳转', spellcheck: false });
      this.fx = h('input', { class: 'fx-input', spellcheck: false, placeholder: '输入内容或以 = 开头的公式' });
      this.pBody = h('div', { class: 'pane' });
      this.pTop = h('div', { class: 'pane' }); this.pLeft = h('div', { class: 'pane' }); this.pCorner = h('div', { class: 'pane' });
      this.pColH = h('div', { class: 'pane' }); this.pRowH = h('div', { class: 'pane' }); this.pCornerH = h('div', { class: 'pane' });
      this.chartLayer = h('div', { class: 'chart-layer' });
      this.editor = h('textarea', { class: 'cell-editor idle', spellcheck: false, rows: 1, autocomplete: 'off' });
      this.sizer = h('div', { class: 'grid-sizer' },
        h('div', { class: 'anchor a-colh' }, this.pColH), h('div', { class: 'anchor a-rowh' }, this.pRowH),
        h('div', { class: 'anchor a-top' }, this.pTop), h('div', { class: 'anchor a-left' }, this.pLeft),
        h('div', { class: 'anchor a-corner' }, this.pCorner, this.pCornerH),
        this.pBody, this.chartLayer, this.editor);
      this.scroller = h('div', { class: 'grid-scroller' }, this.sizer);
      this.tabsEl = h('div', { class: 'sheet-tabs' });
      this.stat = h('span', { class: 'grow' });
      this.statSel = h('span', {});
      el.append(this.toolbar,
        h('div', { class: 'fx-bar' }, this.nameBox, h('button', { class: 'fx-btn', title: '插入函数', onClick: () => this.insertFunction() }, QY.icon('fx', 16)), this.fx),
        this.scroller,
        h('div', { class: 'sheet-foot' }, this.tabsEl),
        h('div', { class: 'statusbar' }, this.stat, this.statSel));
      this.buildToolbar();
      this.bind();
      this.layout();
      this.renderTabs();
    }

    buildToolbar() {
      const T = this.toolbar;
      const b = (o) => tb.btn(o);
      this.ui = {};
      const fmtDd = (this.ui.fmt = tb.dropdown({ title: '数字格式', width: 96, value: '', items: NUM_FORMATS.map(([value, label]) => ({ value, label })), onPick: (v) => this.applyStyle({ fmt: v || null }) }));
      const fsDd = (this.ui.fs = tb.dropdown({ title: '字号', width: 54, value: 10, items: [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36].map((v) => ({ value: v, label: String(v) })), onPick: (v) => this.applyStyle({ fs: v === 10 ? null : v }) }));
      T.append(
        tb.group(b({ icon: 'save', title: '保存 (Ctrl+S)', onClick: () => this.save() }),
          b({ icon: 'download', title: '导出 / 打印', caret: true, onClick: (e, btn) => QY.menu(btn, [
            { label: '另存为 Excel 工作簿 (.xlsx)', onClick: () => this.save(true) },
            { label: '导出当前工作表为 CSV', onClick: () => QY.exportFlow(this.tab, 'csv', () => this.io.toCSV()) },
            { sep: true }, { label: '打印 / 导出 PDF…', icon: 'print', hint: 'Ctrl+P', onClick: () => this.print() }]) }),
          b({ icon: 'undo', title: '撤销 (Ctrl+Z)', onClick: () => this.undo() }), b({ icon: 'redo', title: '重做 (Ctrl+Y)', onClick: () => this.redo() })),
        tb.sep(),
        tb.group(fsDd,
          (this.ui.b = b({ glyph: '<b>B</b>', title: '加粗 (Ctrl+B)', onClick: () => this.toggleStyle('b') })),
          (this.ui.i = b({ glyph: '<i>I</i>', title: '斜体 (Ctrl+I)', onClick: () => this.toggleStyle('i') })),
          (this.ui.u = b({ glyph: '<u>U</u>', title: '下划线 (Ctrl+U)', onClick: () => this.toggleStyle('u') })),
          tb.color({ glyph: 'A', title: '文字颜色', value: '#e03131', none: '自动（黑色）', onPick: (c) => this.applyStyle({ color: c }) }),
          tb.color({ glyph: '◧', title: '填充颜色', value: '#ffec99', none: '无填充', onPick: (c) => this.applyStyle({ bg: c }) }),
          b({ icon: 'border', title: '边框', caret: true, onClick: (e, btn) => QY.menu(btn, [
            { label: '所有框线', onClick: () => this.setBorders('all') }, { label: '外侧框线', onClick: () => this.setBorders('outer') },
            { label: '下框线', onClick: () => this.setBorders('bottom') }, { label: '上框线', onClick: () => this.setBorders('top') },
            { sep: true }, { label: '无框线', onClick: () => this.setBorders('none') }]) })),
        tb.sep(),
        tb.group(
          (this.ui.al = b({ icon: 'alignLeft', title: '左对齐', onClick: () => this.applyStyle({ al: 'left' }) })),
          (this.ui.ac = b({ icon: 'alignCenter', title: '居中', onClick: () => this.applyStyle({ al: 'center' }) })),
          (this.ui.ar = b({ icon: 'alignRight', title: '右对齐', onClick: () => this.applyStyle({ al: 'right' }) })),
          b({ glyph: '↕', title: '垂直对齐', caret: true, onClick: (e, btn) => QY.menu(btn, [
            { label: '顶端对齐', onClick: () => this.applyStyle({ va: 'top' }) }, { label: '垂直居中', onClick: () => this.applyStyle({ va: 'middle' }) }, { label: '底端对齐', onClick: () => this.applyStyle({ va: null }) }]) }),
          (this.ui.wrap = b({ icon: 'wrap', title: '自动换行', onClick: () => this.toggleStyle('wrap') })),
          b({ icon: 'merge', title: '合并 / 取消合并单元格', onClick: () => this.toggleMerge() })),
        tb.sep(),
        tb.group(fmtDd,
          b({ glyph: '.0<small>+</small>', title: '增加小数位', onClick: () => this.changeDecimals(1) }),
          b({ glyph: '.0<small>−</small>', title: '减少小数位', onClick: () => this.changeDecimals(-1) })),
        tb.sep(),
        tb.group(
          b({ icon: 'sum', label: '求和', title: '自动求和等常用函数', caret: true, onClick: (e, btn) => QY.menu(btn, [['SUM', '求和'], ['AVERAGE', '平均值'], ['COUNT', '计数'], ['MAX', '最大值'], ['MIN', '最小值']].map(([fn, label]) => ({ label: label + '  ' + fn, onClick: () => this.autoFunc(fn) })).concat([{ sep: true }, { label: '更多函数…', onClick: () => this.insertFunction() }])) }),
          b({ icon: 'sortAsc', title: '升序排序', onClick: () => this.sort(true) }), b({ icon: 'sortDesc', title: '降序排序', onClick: () => this.sort(false) }),
          (this.ui.filter = b({ icon: 'filter', title: '筛选', onClick: () => this.toggleFilter() })),
          b({ icon: 'freeze', title: '冻结窗格', caret: true, onClick: (e, btn) => QY.menu(btn, [
            { label: '冻结首行', onClick: () => this.freeze(1, 0) }, { label: '冻结首列', onClick: () => this.freeze(0, 1) },
            { label: '冻结到当前单元格', hint: '左侧列 + 上方行', onClick: () => this.freeze(this.cur.r, this.cur.c) },
            { sep: true }, { label: '取消冻结', onClick: () => this.freeze(0, 0) }]) }),
          b({ icon: 'chart', label: '图表', title: '用选中的数据插入图表', caret: true, onClick: (e, btn) => QY.menu(btn, [['bar', '柱形图'], ['line', '折线图'], ['pie', '饼图'], ['hbar', '条形图'], ['area', '面积图'], ['scatter', '散点图']].map(([t, l]) => ({ label: l, onClick: () => this.charts.add(t) }))) }),
          b({ glyph: '⊞', title: '插入 / 删除行列', caret: true, onClick: (e, btn) => QY.menu(btn, this.rowColMenu()) }),
          b({ icon: 'search', title: '查找和替换 (Ctrl+F)', onClick: () => this.findReplace() })));
    }
    rowColMenu() {
      const { r1, r2, c1, c2 } = this.sel, nr = r2 - r1 + 1, nc = c2 - c1 + 1;
      return [
        { label: '在上方插入 ' + nr + ' 行', onClick: () => this.insertRows(r1, nr) }, { label: '在下方插入 ' + nr + ' 行', onClick: () => this.insertRows(r2 + 1, nr) },
        { label: '在左侧插入 ' + nc + ' 列', onClick: () => this.insertCols(c1, nc) }, { label: '在右侧插入 ' + nc + ' 列', onClick: () => this.insertCols(c2 + 1, nc) },
        { sep: true },
        { label: '删除所选行（' + nr + ' 行）', danger: true, onClick: () => this.insertRows(r1, -nr) }, { label: '删除所选列（' + nc + ' 列）', danger: true, onClick: () => this.insertCols(c1, -nc) },
        { sep: true },
        { label: '行高…', onClick: () => this.sizeDialog('row') }, { label: '列宽…', onClick: () => this.sizeDialog('col') }, { label: '自动调整列宽', onClick: () => { this.checkpoint(); for (let c = c1; c <= c2; c++) this.autoFit(c); this.changed(); } },
      ];
    }

    /* ---------- 绘制 ---------- */
    render() { if (!this.raf) this.raf = requestAnimationFrame(() => this.draw()); }
    draw() {
      this.raf = 0;
      const s = this.sheet, sc = this.scroller, X = this.X, Y = this.Y;
      const sl = sc.scrollLeft, st = sc.scrollTop, vw = sc.clientWidth, vh = sc.clientHeight;
      if (!vw || !vh) return;
      if (!this.warmed) this.warm();
      const fr = Math.min(s.frozen.r, this.R - 1), fc = Math.min(s.frozen.c, this.C - 1), fx = X[fc], fy = Y[fr];
      const r0 = Math.max(fr, this.rowAt(st + fy)), r1 = Math.min(this.R - 1, this.rowAt(st + vh - HH));
      const c0 = Math.max(fc, this.colAt(sl + fx)), c1 = Math.min(this.C - 1, this.colAt(sl + vw - HW));
      this.vis = { r0, r1, c0, c1, fr, fc };
      const cb = Math.max(fc, c0 - 10);
      this.pBody.innerHTML = this.paneHTML(r0, r1, cb, c1) + this.selHTML(fr, this.R - 1, fc, this.C - 1);
      this.pTop.innerHTML = fr ? `<div class="pbg" style="left:${sl}px;top:${HH}px;width:${vw}px;height:${fy}px"></div>` + this.paneHTML(0, fr - 1, cb, c1) + this.selHTML(0, fr - 1, fc, this.C - 1) + `<div class="fz-h" style="left:${sl}px;top:${HH + fy - 1}px;width:${vw}px"></div>` : '';
      this.pLeft.innerHTML = fc ? `<div class="pbg" style="left:${HW}px;top:${st}px;width:${fx}px;height:${vh}px"></div>` + this.paneHTML(r0, r1, 0, fc - 1) + this.selHTML(fr, this.R - 1, 0, fc - 1) + `<div class="fz-v" style="left:${HW + fx - 1}px;top:${st}px;height:${vh}px"></div>` : '';
      this.pCorner.innerHTML = fr && fc ? `<div class="pbg" style="left:${HW}px;top:${HH}px;width:${fx}px;height:${fy}px"></div>` + this.paneHTML(0, fr - 1, 0, fc - 1) + this.selHTML(0, fr - 1, 0, fc - 1) : '';
      // 表头
      const sel = this.sel;
      const colH = (a, b) => { let o = ''; for (let c = a; c <= b; c++) o += `<div class="hc${c >= sel.c1 && c <= sel.c2 ? ' on' : ''}" style="left:${HW + X[c]}px;top:0;width:${X[c + 1] - X[c]}px;height:${HH}px">${F.colName(c)}</div>`; return o; };
      const rowH = (a, b) => { let o = ''; for (let r = a; r <= b; r++) { const hgt = Y[r + 1] - Y[r]; if (!hgt) continue; o += `<div class="hc${r >= sel.r1 && r <= sel.r2 ? ' on' : ''}${s.hidden.has(r - 1) || s.hidden.has(r + 1) ? ' gap' : ''}" style="left:0;top:${HH + Y[r]}px;width:${HW}px;height:${hgt}px">${r + 1}</div>`; } return o; };
      this.pColH.innerHTML = `<div class="hbg" style="left:${sl}px;top:0;width:${vw}px;height:${HH}px"></div>` + colH(c0, c1);
      this.pRowH.innerHTML = `<div class="hbg" style="left:0;top:${st}px;width:${HW}px;height:${vh}px"></div>` + rowH(r0, r1);
      this.pCornerH.innerHTML = (fc ? colH(0, fc - 1) : '') + (fr ? rowH(0, fr - 1) : '') + `<div class="hc corner" style="left:0;top:0;width:${HW}px;height:${HH}px" title="全选"></div>`;
      this.placeEditor();
    }
    paneHTML(rA, rB, cA, cB) {
      if (rB < rA || cB < cA) return '';
      const s = this.sheet, X = this.X, Y = this.Y, si = this.si;
      const x0 = HW + X[cA], x1 = HW + X[cB + 1], y0 = HH + Y[rA], y1 = HH + Y[rB + 1];
      let out = '';
      for (let r = rA; r <= rB; r++) if (Y[r + 1] > Y[r]) out += `<i class="gh" style="top:${HH + Y[r + 1] - 1}px;left:${x0}px;width:${x1 - x0}px"></i>`;
      for (let c = cA; c <= cB; c++) out += `<i class="gv" style="left:${HW + X[c + 1] - 1}px;top:${y0}px;height:${y1 - y0}px"></i>`;
      const flt = s.filter;
      const cellHTML = (r, c, cell, m) => {
        const r2 = m ? m.r2 : r, c2 = m ? m.c2 : c;
        const w = X[c2 + 1] - X[c] + 1, hgt = Y[r2 + 1] - Y[r] + 1;
        if (hgt <= 1) return '';
        const st = cell && cell.s;
        let v = cell ? (cell.f != null ? this.engine.cellValue(si, r, c) : cell.v) : null;
        let text = v == null ? '' : F.formatValue(v, st && st.fmt);
        let cls = 'c';
        const isNum = typeof v === 'number';
        if (isNum) { cls += ' n'; if (!m && text.length * ((st && st.fs) || 10) * 0.78 + 8 > w && !(st && st.wrap)) text = '#'.repeat(Math.max(1, Math.floor((w - 8) / 8))); }
        else if (typeof v === 'boolean' || F.isErr(v)) cls += ' ct';
        if (m || (st && (st.bg || (st.al && st.al !== 'left')))) cls += ' clip';
        let inner = text === '' ? '' : `<span class="t">${esc(st && st.wrap ? text : text.replace(/\n/g, ' '))}</span>`;
        if (flt && r === flt.r1 && c >= flt.c1 && c <= flt.c2) { cls += " hasf"; inner += `<b class="fbtn${flt.cols[c] ? ' on' : ''}" data-fc="${c}">▾</b>`; }
        return `<div class="${cls}" style="left:${HW + X[c] - 1}px;top:${HH + Y[r] - 1}px;width:${w}px;height:${hgt}px;${st ? styleCss(st) : ''}">${inner}</div>`;
      };
      const done = new Set();
      for (let r = rA; r <= rB; r++) {
        if (Y[r + 1] === Y[r]) continue;
        const isFilterRow = flt && r === flt.r1;
        for (let c = cA; c <= cB; c++) {
          const m = s.merges.length ? this.mergeAt(r, c) : null;
          if (m) { if (done.has(m)) continue; done.add(m); out += cellHTML(m.r1, m.c1, s.cells.get(key(m.r1, m.c1)), m); continue; }
          const cell = s.cells.get(key(r, c));
          if (cell || (isFilterRow && c >= flt.c1 && c <= flt.c2)) out += cellHTML(r, c, cell, null);
        }
      }
      return out;
    }
    selHTML(rA, rB, cA, cB) {
      const X = this.X, Y = this.Y, sel = this.sel;
      let out = '';
      const box = (rg, cls, extra) => {
        const r1 = Math.max(rg.r1, rA), r2 = Math.min(rg.r2, rB), c1 = Math.max(rg.c1, cA), c2 = Math.min(rg.c2, cB);
        if (r2 < r1 || c2 < c1) return '';
        const open = (rg.r1 < r1 ? ' nt' : '') + (rg.r2 > r2 ? ' nb' : '') + (rg.c1 < c1 ? ' nl' : '') + (rg.c2 > c2 ? ' nr' : '');
        return `<div class="${cls}${open}" style="left:${HW + X[c1] - 1}px;top:${HH + Y[r1] - 1}px;width:${X[c2 + 1] - X[c1] + 1}px;height:${Y[r2 + 1] - Y[r1] + 1}px">${extra && rg.r2 === r2 && rg.c2 === c2 ? extra : ''}</div>`;
      };
      const multi = sel.r1 !== sel.r2 || sel.c1 !== sel.c2;
      const cm = this.mergeAt(this.cur.r, this.cur.c);
      const curRg = cm || { r1: this.cur.r, c1: this.cur.c, r2: this.cur.r, c2: this.cur.c };
      if (multi && !(cm && cm.r1 === sel.r1 && cm.r2 === sel.r2 && cm.c1 === sel.c1 && cm.c2 === sel.c2)) {
        // 选区底色：活动单元格留白
        out += box(sel, 'sel-fill');
        out += box(curRg, 'sel-cur');
      }
      out += box(sel, 'sel-box', this.editing ? '' : '<b class="fill-handle"></b>');
      if (this.fillTo) out += box(this.fillTo, 'sel-dash');
      if (this.clip && this.clip.si === this.si) out += box(this.clip.rg, 'sel-ants');
      if (this.pointRg) out += box(this.pointRg, 'sel-point');
      return out;
    }

    /* ---------- 选区与导航 ---------- */
    select(r, c, extend, keepView) {
      r = QY.clamp(r, 0, 1048575); c = QY.clamp(c, 0, KEYC - 1);
      if (extend) {
        const a = this.anchor || this.cur;
        this.sel = this.expandMerges({ r1: Math.min(a.r, r), c1: Math.min(a.c, c), r2: Math.max(a.r, r), c2: Math.max(a.c, c) });
        this.focusCell = { r, c };
      } else {
        const m = this.mergeAt(r, c);
        this.cur = { r: m ? m.r1 : r, c: m ? m.c1 : c };
        this.anchor = { r, c }; this.focusCell = { r, c };
        this.sel = m ? { r1: m.r1, c1: m.c1, r2: m.r2, c2: m.c2 } : { r1: r, c1: c, r2: r, c2: c };
      }
      if (r >= this.R - 2 || c >= this.C - 2) this.layout();
      if (!keepView) this.ensureVisible(r, c);
      this.render();
      this.updateBars();
    }
    selectRange(rg, cur) {
      this.sel = this.expandMerges(rg);
      this.cur = cur || { r: rg.r1, c: rg.c1 };
      this.anchor = Object.assign({}, this.cur); this.focusCell = { r: rg.r2, c: rg.c2 };
      if (rg.r2 >= this.R - 2 || rg.c2 >= this.C - 2) this.layout();
      this.render(); this.updateBars();
    }
    ensureVisible(r, c) {
      const sc = this.scroller, X = this.X, Y = this.Y, s = this.sheet;
      const fr = s.frozen.r, fc = s.frozen.c;
      if (c >= fc && c < this.C) {
        const lo = X[c] - X[fc], hi = X[c + 1] - (sc.clientWidth - HW);
        if (sc.scrollLeft > lo) sc.scrollLeft = lo; else if (sc.scrollLeft < hi) sc.scrollLeft = hi;
      }
      if (r >= fr && r < this.R) {
        const lo = Y[r] - Y[fr], hi = Y[r + 1] - (sc.clientHeight - HH);
        if (sc.scrollTop > lo) sc.scrollTop = lo; else if (sc.scrollTop < hi) sc.scrollTop = hi;
      }
    }
    move(dr, dc, extend) {
      const s = this.sheet;
      let { r, c } = extend ? this.focusCell || this.cur : this.cur;
      if (!extend) { const m = this.mergeAt(r, c); if (m) { if (dr > 0) r = m.r2; if (dc > 0) c = m.c2; } }
      r += dr; c += dc;
      while (dr && r >= 0 && r < this.R && s.hidden.has(r)) r += dr;
      if (r < 0 || c < 0) return;
      this.select(r, c, extend);
    }
    /* Ctrl+方向键：跳到数据区域边缘 */
    jump(dr, dc, extend) {
      let { r, c } = extend ? this.focusCell || this.cur : this.cur;
      const b = this.bounds(this.sheet), maxR = Math.max(b.rows - 1, 0), maxC = Math.max(b.cols - 1, 0);
      const filled = (rr, cc) => { const cell = this.sheet.cells.get(key(rr, cc)); return !!cell && (cell.f != null || (cell.v != null && cell.v !== '')); };
      const inB = (rr, cc) => rr >= 0 && cc >= 0 && rr <= maxR && cc <= maxC;
      let nr = r + dr, nc = c + dc;
      if (!inB(nr, nc)) { if (dr < 0) r = 0; else if (dc < 0) c = 0; }
      else if (filled(r, c) && filled(nr, nc)) { while (inB(nr, nc) && filled(nr, nc)) { r = nr; c = nc; nr += dr; nc += dc; } }
      else { while (inB(nr, nc) && !filled(nr, nc)) { nr += dr; nc += dc; } r = QY.clamp(nr, 0, Math.max(maxR, r)); c = QY.clamp(nc, 0, Math.max(maxC, c)); }
      this.select(r, c, extend);
    }
    updateBars() {
      const { r1, c1, r2, c2 } = this.sel;
      if (document.activeElement !== this.nameBox) this.nameBox.value = F.addr(this.cur.r, this.cur.c);
      if (!this.editing) this.fx.value = this.raw(this.cur.r, this.cur.c);
      const st = (this.getCell(this.cur.r, this.cur.c) || {}).s || {};
      const ui = this.ui;
      ui.b.classList.toggle('on', !!st.b); ui.i.classList.toggle('on', !!st.i); ui.u.classList.toggle('on', !!st.u); ui.wrap.classList.toggle('on', !!st.wrap);
      ui.al.classList.toggle('on', st.al === 'left'); ui.ac.classList.toggle('on', st.al === 'center'); ui.ar.classList.toggle('on', st.al === 'right');
      ui.filter.classList.toggle('on', !!this.sheet.filter);
      ui.fs.setValue(st.fs || 10);
      const known = NUM_FORMATS.find((f) => f[0] === (st.fmt || ''));
      ui.fmt.setValue(st.fmt || '', known ? known[1].split('  ')[0] : '自定义');
      // 选区统计
      let txt = '';
      if (r1 !== r2 || c1 !== c2) {
        const b = this.bounds(this.sheet);
        const R2 = Math.min(r2, b.rows - 1), C2 = Math.min(c2, b.cols - 1);
        if ((R2 - r1 + 1) * (C2 - c1 + 1) <= 300000) {
          let sum = 0, n = 0, cnt = 0, mx = -Infinity, mn = Infinity;
          for (let r = r1; r <= R2; r++) { if (this.sheet.hidden.has(r)) continue; for (let c = c1; c <= C2; c++) { const v = this.value(r, c); if (v == null || v === '') continue; cnt++; if (typeof v === 'number') { sum += v; n++; if (v > mx) mx = v; if (v < mn) mn = v; } } }
          if (n > 1) txt = '求和 ' + F.formatValue(+sum.toPrecision(12), '') + '　平均 ' + F.formatValue(+(sum / n).toPrecision(10), '') + '　最大 ' + F.formatValue(mx, '') + '　最小 ' + F.formatValue(mn, '') + '　';
          if (cnt) txt += '计数 ' + cnt;
        }
        txt = (r2 - r1 + 1) + ' 行 × ' + (c2 - c1 + 1) + ' 列　' + txt;
      }
      this.statSel.textContent = txt;
      const b = this.bounds(this.sheet);
      this.stat.textContent = this.sheet.filter && this.sheet.hidden.size ? '已筛选：隐藏 ' + this.sheet.hidden.size + ' 行' : (b.rows ? '数据范围 ' + b.rows + ' 行 × ' + b.cols + ' 列' : '就绪');
    }

    /* ---------- 编辑 ---------- */
    editorPos() {
      const { r, c } = this.editCell || this.cur, s = this.sheet, sc = this.scroller;
      const m = this.mergeAt(r, c);
      const r2 = m ? m.r2 : r, c2 = m ? m.c2 : c;
      if (r >= this.R || c >= this.C) return null;
      return { left: HW + this.X[c] + (c < s.frozen.c ? sc.scrollLeft : 0), top: HH + this.Y[r] + (r < s.frozen.r ? sc.scrollTop : 0), w: this.X[c2 + 1] - this.X[c], h: this.Y[r2 + 1] - this.Y[r] };
    }
    placeEditor() {
      const p = this.editorPos(), ed = this.editor;
      if (!p) return;
      ed.style.left = p.left - 1 + 'px'; ed.style.top = p.top - 1 + 'px';
      ed.style.minWidth = p.w + 1 + 'px'; ed.style.minHeight = p.h + 1 + 'px';
      if (this.editing) this.growEditor();
    }
    growEditor() {
      const ed = this.editor;
      ed.style.width = '0px'; ed.style.height = '0px';
      const maxW = Math.max(120, this.scroller.clientWidth - 120);
      ed.style.width = Math.min(maxW, ed.scrollWidth + 14) + 'px';
      ed.style.height = ed.scrollHeight + 2 + 'px';
    }
    focusGrid() { if (document.activeElement !== this.editor) this.editor.focus({ preventScroll: true }); }
    startEdit(initial, caretMode) {
      if (this.editing) return;
      this.editing = true; this.editCell = Object.assign({}, this.cur); this.editSi = this.si;
      this.caretMode = !!caretMode;
      const ed = this.editor;
      const val = initial == null ? this.raw(this.cur.r, this.cur.c) : initial;
      if (initial != null && val !== this.raw(this.cur.r,this.cur.c)) this.tab.setDirty();
      if (ed.value !== val) ed.value = val;
      const st = (this.getCell(this.cur.r, this.cur.c) || {}).s;
      ed.style.fontSize = ''; ed.style.fontWeight = '';
      if (st) { if (st.fs) ed.style.fontSize = st.fs + 'pt'; if (st.b) ed.style.fontWeight = '700'; }
      ed.classList.remove('idle');
      this.fx.value = ed.value;
      this.ensureVisible(this.cur.r, this.cur.c);
      this.placeEditor();
      ed.focus({ preventScroll: true });
      if (val !== '') ed.setSelectionRange(val.length, val.length);
      this.render();
    }
    endEdit() {
      this.editing = false; this.editCell = null; this.pointRg = null;
      const ed = this.editor;
      ed.value = ''; ed.classList.add('idle'); ed.style.cssText = '';
      QY.closePopover();
    }
    commitEdit(dr, dc) {
      if (!this.editing) return true;
      const { r, c } = this.editCell;
      const text = this.fromFx ? this.fx.value : this.editor.value;
      this.fromFx = false;
      if (this.editSi !== this.si) { this.si = this.editSi; this.renderTabs(); }
      this.endEdit();
      if (text !== this.raw(r, c)) {
        this.checkpoint();
        this.setInput(r, c, text);
        this.changed();
      }
      this.focusGrid();
      if (dr || dc) this.move(dr || 0, dc || 0); else { this.render(); this.updateBars(); }
      return true;
    }
    cancelEdit() { if (!this.editing) return; if (this.editSi !== this.si) { this.si = this.editSi; this.renderTabs(); this.layout(); } this.endEdit(); this.focusGrid(); this.render(); this.updateBars(); }
    /* 编辑公式时是否处于“点选单元格插入引用”的状态 */
    canPoint() {
      if (!this.editing) return false;
      const el = this.fromFx ? this.fx : this.editor;
      const v = el.value;
      if (v[0] !== '=') return false;
      const pos = el.selectionStart;
      const before = v.slice(0, pos).replace(/\s+$/, '');
      return /[=+\-*/^&(,:<>]$/.test(before) || (this.pointAt != null && this.pointAt.end === pos);
    }
    insertRef(rg) {
      this.tab.setDirty();
      const el = this.fromFx ? this.fx : this.editor;
      let txt = F.addr(rg.r1, rg.c1) + (rg.r1 !== rg.r2 || rg.c1 !== rg.c2 ? ':' + F.addr(rg.r2, rg.c2) : '');
      if (this.si !== this.editSi) { const n = this.sheet.name; txt = (/^[A-Za-z_\u4e00-\u9fff][\w.\u4e00-\u9fff]*$/.test(n) ? n : "'" + n.replace(/'/g, "''") + "'") + '!' + txt; }
      const v = el.value;
      let start = el.selectionStart, end = el.selectionEnd;
      if (this.pointAt && this.pointAt.end === start) start = this.pointAt.start;
      el.value = v.slice(0, start) + txt + v.slice(end);
      const pos = start + txt.length;
      el.setSelectionRange(pos, pos);
      this.pointAt = { start, end: pos };
      this.pointRg = rg;
      if (el === this.editor) { this.fx.value = el.value; this.growEditor(); } else this.editor.value = el.value;
      this.render();
    }

    /* ---------- 事件 ---------- */
    bind() {
      const sc = this.scroller, ed = this.editor;
      sc.addEventListener('scroll', () => this.render(), { passive: true });
      this.ro = new ResizeObserver(() => this.render());
      this.ro.observe(sc);

      const hit = (e) => {
        const rect = sc.getBoundingClientRect();
        const px = e.clientX - rect.left, py = e.clientY - rect.top;
        const s = this.sheet, fx = this.X[Math.min(s.frozen.c, this.C)], fy = this.Y[Math.min(s.frozen.r, this.R)];
        const xv = px - HW, yv = py - HH;
        const c = xv < fx ? this.colAt(xv) : this.colAt(xv + sc.scrollLeft);
        const r = yv < fy ? this.rowAt(yv) : this.rowAt(yv + sc.scrollTop);
        const colX = xv < fx ? xv : xv + sc.scrollLeft, rowY = yv < fy ? yv : yv + sc.scrollTop;
        return { px, py, r, c, colX, rowY, inScrollbar: px > sc.clientWidth || py > sc.clientHeight, head: py < HH ? (px < HW ? 'corner' : 'col') : px < HW ? 'row' : null };
      };
      const drag = (onMove, onUp) => {
        const mv = (e) => { e.preventDefault(); onMove(e); };
        const up = (e) => { document.removeEventListener('mousemove', mv); document.removeEventListener('mouseup', up); onUp && onUp(e); };
        document.addEventListener('mousemove', mv); document.addEventListener('mouseup', up);
      };
      // 表头边缘：调整列宽 / 行高
      const resizeTarget = (p) => {
        if (p.head === 'col') { for (const c of [p.c, p.c - 1]) if (c >= 0 && Math.abs(this.X[c + 1] - p.colX) <= 4) return { col: c }; }
        if (p.head === 'row') { for (const r of [p.r, p.r - 1]) if (r >= 0 && Math.abs(this.Y[r + 1] - p.rowY) <= 3) return { row: r }; }
        return null;
      };
      sc.addEventListener('mousemove', (e) => {
        if (e.buttons) return;
        const p = hit(e), rt = resizeTarget(p);
        sc.style.cursor = rt ? (rt.col != null ? 'col-resize' : 'row-resize') : e.target.classList.contains('fill-handle') ? 'crosshair' : '';
      });
      sc.addEventListener('mousedown', (e) => {
        if (e.target.closest('.chart-box')) return;
        const p = hit(e);
        if (p.inScrollbar) return;
        if (e.target === ed && this.editing) return;
        const fb = e.target.closest('.fbtn');
        if (fb) { e.preventDefault(); this.commitEdit(); this.filterMenu(+fb.dataset.fc, fb); return; }
        e.preventDefault();
        if (e.button === 2) {
          this.commitEdit();
          if (p.head === 'col') { if (p.c < this.sel.c1 || p.c > this.sel.c2 || this.sel.r2 - this.sel.r1 < this.R - 2) this.selectRange({ r1: 0, c1: p.c, r2: this.R - 1, c2: p.c }, { r: 0, c: p.c }); }
          else if (p.head === 'row') { if (p.r < this.sel.r1 || p.r > this.sel.r2 || this.sel.c2 - this.sel.c1 < this.C - 2) this.selectRange({ r1: p.r, c1: 0, r2: p.r, c2: this.C - 1 }, { r: p.r, c: 0 }); }
          else if (!p.head && (p.r < this.sel.r1 || p.r > this.sel.r2 || p.c < this.sel.c1 || p.c > this.sel.c2)) this.select(p.r, p.c, false, true);
          this.focusGrid();
          return;
        }
        const rt = resizeTarget(p);
        if (rt) {
          this.commitEdit();
          this.checkpoint();
          const s = this.sheet, startX = e.clientX, startY = e.clientY;
          const w0 = rt.col != null ? this.X[rt.col + 1] - this.X[rt.col] : 0, h0 = rt.row != null ? this.Y[rt.row + 1] - this.Y[rt.row] : 0;
          drag((ev) => {
            if (rt.col != null) s.colW[rt.col] = Math.max(8, Math.round(w0 + ev.clientX - startX)); else s.rowH[rt.row] = Math.max(6, Math.round(h0 + ev.clientY - startY));
            this.layout(); this.render();
          }, () => { this.tab.setDirty(); this.scheduleCharts(); });
          return;
        }
        // 编辑公式时点选引用
        if (!p.head && this.canPoint()) {
          const a = { r: p.r, c: p.c };
          this.insertRef({ r1: a.r, c1: a.c, r2: a.r, c2: a.c });
          drag((ev) => { const q = hit(ev); this.insertRef({ r1: Math.min(a.r, q.r), c1: Math.min(a.c, q.c), r2: Math.max(a.r, q.r), c2: Math.max(a.c, q.c) }); }, () => { (this.fromFx ? this.fx : ed).focus({ preventScroll: true }); });
          return;
        }
        this.commitEdit();
        this.focusGrid();
        if (e.target.classList.contains('fill-handle')) {
          const src = Object.assign({}, this.sel);
          drag((ev) => {
            const q = hit(ev);
            const dv = q.r > src.r2 ? q.r - src.r2 : q.r < src.r1 ? q.r - src.r1 : 0, dh = q.c > src.c2 ? q.c - src.c2 : q.c < src.c1 ? q.c - src.c1 : 0;
            if (!dv && !dh) this.fillTo = null;
            else if (Math.abs(dv) >= Math.abs(dh)) this.fillTo = { r1: Math.min(src.r1, q.r), r2: Math.max(src.r2, q.r), c1: src.c1, c2: src.c2 };
            else this.fillTo = { r1: src.r1, r2: src.r2, c1: Math.min(src.c1, q.c), c2: Math.max(src.c2, q.c) };
            this.ensureVisible(q.r, q.c); this.render();
          }, () => { const to = this.fillTo; this.fillTo = null; if (to) this.fill(src, to); else this.render(); });
          return;
        }
        if (p.head === 'corner') { this.selectRange({ r1: 0, c1: 0, r2: this.R - 1, c2: this.C - 1 }, { r: 0, c: 0 }); return; }
        if (p.head === 'col') {
          const a = e.shiftKey ? this.cur.c : p.c;
          const set = (c) => this.selectRange({ r1: 0, c1: Math.min(a, c), r2: this.R - 1, c2: Math.max(a, c) }, { r: 0, c: a });
          set(p.c); drag((ev) => set(hit(ev).c)); return;
        }
        if (p.head === 'row') {
          const a = e.shiftKey ? this.cur.r : p.r;
          const set = (r) => this.selectRange({ r1: Math.min(a, r), c1: 0, r2: Math.max(a, r), c2: this.C - 1 }, { r: a, c: 0 });
          set(p.r); drag((ev) => set(hit(ev).r)); return;
        }
        this.select(p.r, p.c, e.shiftKey, true);
        let last = p;
        drag((ev) => { const q = hit(ev); if (q.r === last.r && q.c === last.c) return; last = q; this.select(q.r, q.c, true); });
      });
      sc.addEventListener('dblclick', (e) => {
        const p = hit(e);
        if (e.target.closest('.chart-box') || p.inScrollbar) return;
        const rt = resizeTarget(p);
        if (rt && rt.col != null) { this.checkpoint(); this.autoFit(rt.col); this.changed(); return; }
        if (!p.head && !this.editing) this.startEdit(null, true);
      });
      sc.addEventListener('contextmenu', (e) => {
        if (e.target.closest('.chart-box')) return;
        e.preventDefault();
        QY.menu({ x: e.clientX, y: e.clientY }, [
          { label: '剪切', hint: 'Ctrl+X', onClick: () => this.copy(true) }, { label: '复制', hint: 'Ctrl+C', onClick: () => this.copy(false) },
          { label: '粘贴', hint: 'Ctrl+V', onClick: () => this.pasteFromClipboard() },
          { sep: true }, ...this.rowColMenu().slice(0, 7),
          { sep: true }, { label: '清除内容', hint: 'Delete', onClick: () => this.clear('content') }, { label: '清除格式', onClick: () => this.clear('format') }, { label: '全部清除', onClick: () => this.clear('all') },
          { sep: true }, { label: '行高…', onClick: () => this.sizeDialog('row') }, { label: '列宽…', onClick: () => this.sizeDialog('col') },
        ]);
      });

      // 键盘：编辑器始终持有焦点，以便直接键入（含中文输入法）
      ed.addEventListener('input', () => {
        if (!this.editing) { const v = ed.value; this.startEdit(v, false); }
        this.tab.setDirty();
        this.fromFx = false;
        this.fx.value = ed.value; this.pointAt = null; this.pointRg = null; this.growEditor();
      });
      ed.addEventListener('compositionstart', () => { if (!this.editing) this.startEdit('', false); });
      ed.addEventListener('keydown', (e) => this.onKey(e));
      ed.addEventListener('copy', (e) => { if (!this.editing) { e.preventDefault(); this.copy(false, e.clipboardData); } });
      ed.addEventListener('cut', (e) => { if (!this.editing) { e.preventDefault(); this.copy(true, e.clipboardData); } });
      ed.addEventListener('paste', (e) => { if (!this.editing) { e.preventDefault(); this.paste(e.clipboardData.getData('text/plain')); } });

      // 编辑栏
      this.fx.addEventListener('focus', () => { if (!this.editing) { this.startEdit(null, true); } this.fromFx = true; this.fx.focus(); });
      this.fx.addEventListener('input', () => { this.tab.setDirty(); this.fromFx = true; this.editor.value = this.fx.value; this.pointAt = null; this.pointRg = null; this.growEditor(); });
      this.fx.addEventListener('keydown', (e) => {
        if (e.isComposing) return;
        if (e.key === 'Enter') { e.preventDefault(); this.fromFx = true; this.commitEdit(1, 0); }
        else if (e.key === 'Escape') { e.preventDefault(); this.cancelEdit(); }
        else if (e.key === 'Tab') { e.preventDefault(); this.fromFx = true; this.commitEdit(0, e.shiftKey ? -1 : 1); }
      });
      this.nameBox.addEventListener('keydown', (e) => {
        if (e.key !== 'Enter') return;
        const m = /^\s*([A-Za-z]{1,3})(\d+)(?::([A-Za-z]{1,3})(\d+))?\s*$/.exec(this.nameBox.value);
        this.nameBox.blur();
        if (!m) { QY.toast('请输入类似 B12 或 A1:C5 的地址'); this.updateBars(); return; }
        const r1 = +m[2] - 1, c1 = F.colIndex(m[1]), r2 = m[3] ? +m[4] - 1 : r1, c2 = m[3] ? F.colIndex(m[3]) : c1;
        if (Math.min(r1,r2)<0 || Math.max(r1,r2)>=MAX_ROWS || Math.max(c1,c2)>=KEYC) {
          QY.toast('单元格地址须在 A1 和 XFD1048576 之间。'); this.updateBars(); this.focusGrid(); return;
        }
        this.commitEdit();
        this.selectRange({ r1: Math.min(r1, r2), c1: Math.min(c1, c2), r2: Math.max(r1, r2), c2: Math.max(c1, c2) });
        this.layout(); this.ensureVisible(r1, c1); this.focusGrid();
      });
    }
    onKey(e) {
      if (e.defaultPrevented || e.isComposing || e.keyCode === 229) return;
      if (this.editing && e.key === 'Enter' && e.altKey) this.tab.setDirty();
      const ctrl = e.ctrlKey || e.metaKey, k = e.key;
      if (this.editing) {
        if (k === 'Enter') { if (e.altKey) { const ed = this.editor, p = ed.selectionStart; ed.value = ed.value.slice(0, p) + '\n' + ed.value.slice(ed.selectionEnd); ed.setSelectionRange(p + 1, p + 1); this.fx.value = ed.value; this.growEditor(); e.preventDefault(); return; } e.preventDefault(); this.commitEdit(e.shiftKey ? -1 : 1, 0); }
        else if (k === 'Tab') { e.preventDefault(); this.commitEdit(0, e.shiftKey ? -1 : 1); }
        else if (k === 'Escape') { e.preventDefault(); this.cancelEdit(); }
        else if (!this.caretMode && !this.canPoint() && /^Arrow/.test(k)) { e.preventDefault(); this.commitEdit(k === 'ArrowDown' ? 1 : k === 'ArrowUp' ? -1 : 0, k === 'ArrowRight' ? 1 : k === 'ArrowLeft' ? -1 : 0); }
        return;
      }
      const ext = e.shiftKey;
      const page = Math.max(1, Math.floor((this.scroller.clientHeight - HH) / DEF_H) - 1);
      let handled = true;
      if (ctrl) {
        switch (k.toLowerCase()) {
          case 'z': if (e.shiftKey) this.redo(); else this.undo(); break;
          case 'y': this.redo(); break;
          case 'a': this.selectRange({ r1: 0, c1: 0, r2: Math.max(this.bounds(this.sheet).rows - 1, 0), c2: Math.max(this.bounds(this.sheet).cols - 1, 0) }, this.cur); break;
          case 'b': this.toggleStyle('b'); break; case 'i': this.toggleStyle('i'); break; case 'u': this.toggleStyle('u'); break;
          case 'f': case 'h': this.findReplace(); break;
          case 'd': this.fill({ r1: this.sel.r1, r2: this.sel.r1, c1: this.sel.c1, c2: this.sel.c2 }, this.sel); break;
          case 'arrowup': this.jump(-1, 0, ext); break; case 'arrowdown': this.jump(1, 0, ext); break;
          case 'arrowleft': this.jump(0, -1, ext); break; case 'arrowright': this.jump(0, 1, ext); break;
          case 'home': this.select(0, 0, ext); break;
          case 'end': { const b = this.bounds(this.sheet); this.select(Math.max(0, b.rows - 1), Math.max(0, b.cols - 1), ext); break; }
          case ';': this.checkpoint(); this.setInput(this.cur.r, this.cur.c, F.formatValue(F.todaySerial(), 'yyyy-mm-dd')); this.changed(); break;
          default: handled = false;
        }
      } else {
        switch (k) {
          case 'ArrowUp': this.move(-1, 0, ext); break; case 'ArrowDown': this.move(1, 0, ext); break;
          case 'ArrowLeft': this.move(0, -1, ext); break; case 'ArrowRight': this.move(0, 1, ext); break;
          case 'Tab': this.move(0, e.shiftKey ? -1 : 1); break;
          case 'Enter': this.move(e.shiftKey ? -1 : 1, 0); break;
          case 'Home': this.select(this.cur.r, 0, ext); break;
          case 'End': this.select(this.cur.r, Math.max(0, this.bounds(this.sheet).cols - 1), ext); break;
          case 'PageDown': this.move(page, 0, ext); break; case 'PageUp': this.move(-Math.min(page, (ext ? (this.focusCell || this.cur) : this.cur).r), 0, ext); break;
          case 'Delete': case 'Backspace': this.clear('content'); break;
          case 'F2': this.startEdit(null, true); break;
          case 'Escape': if (this.clip) { this.clip = null; this.render(); } break;
          default: handled = false;
        }
      }
      if (handled) e.preventDefault();
    }

    /* ---------- 剪贴板 ---------- */
    copy(cut, dt) {
      const rg = Object.assign({}, this.sel), s = this.sheet;
      const b = this.bounds(s);
      rg.r2 = Math.min(rg.r2, Math.max(rg.r1, b.rows - 1)); rg.c2 = Math.min(rg.c2, Math.max(rg.c1, b.cols - 1));
      if (!fits(rg.r1,rg.c1,rg.r2-rg.r1+1,rg.c2-rg.c1+1)) return;
      const lines = [], cells = [];
      for (let r = rg.r1; r <= rg.r2; r++) {
        if (s.hidden.has(r)) continue;
        const row = [], crow = [];
        for (let c = rg.c1; c <= rg.c2; c++) { const t = this.text(r, c); row.push(/[\t\n"]/.test(t) ? '"' + t.replace(/"/g, '""') + '"' : t); crow.push({ cell: s.cells.get(key(r, c)), r, c }); }
        lines.push(row.join('\t')); cells.push(crow);
      }
      const text = lines.join('\n');
      this.clip = { si: this.si, rg, cells, text, cut, merges: s.merges.filter((m) => m.r1 >= rg.r1 && m.r2 <= rg.r2 && m.c1 >= rg.c1 && m.c2 <= rg.c2).map((m) => Object.assign({}, m)) };
      if (dt) dt.setData('text/plain', text);
      else if (navigator.clipboard && navigator.clipboard.writeText) navigator.clipboard.writeText(text).catch(() => {});
      this.render();
    }
    async pasteFromClipboard() {
      let text = null;
      try { text = await navigator.clipboard.readText(); } catch (e) { /* 无权限时用内部剪贴板 */ }
      if (text == null) { if (this.clip) text = this.clip.text; else { QY.toast('浏览器不允许读取剪贴板，请用 Ctrl+V 粘贴'); return; } }
      this.paste(text);
    }
    paste(text) {
      const norm = (t) => String(t || '').replace(/\r\n?/g, '\n').replace(/\n$/, '');
      const { r, c } = { r: this.sel.r1, c: this.sel.c1 };
      if (this.clip && norm(this.clip.text) === norm(text)) {
        const cl = this.clip, hgt = cl.cells.length, wid = cl.cells[0] ? cl.cells[0].length : 0;
        // 选区是源区域的整数倍时平铺粘贴
        const sh = this.sel.r2 - this.sel.r1 + 1, sw = this.sel.c2 - this.sel.c1 + 1;
        const th = sh % hgt === 0 && sh > hgt ? sh : hgt, tw = sw % wid === 0 && sw > wid ? sw : wid;
        if (!fits(r,c,th,tw)) return;
        this.checkpoint(cl.cut && this.si !== cl.si);
        if (cl.cut) { const src = this.sheets[cl.si]; if (src) for (const row of cl.cells) for (const it of row) src.cells.delete(key(it.r, it.c)); }
        for (let i = 0; i < th; i++) for (let j = 0; j < tw; j++) {
          const it = cl.cells[i % hgt][j % wid], cell = it.cell;
          if (!cell) { this.sheet.cells.delete(key(r + i, c + j)); continue; }
          const f = cell.f != null && !cl.cut ? F.shiftFormula(cell.f, r + i - it.r, c + j - it.c) : cell.f;
          this.setCell(r + i, c + j, { v: cell.v, f: f == null ? undefined : f, s: cell.s });
        }
        if (th === hgt && tw === wid) for (const m of cl.merges) { const nm = { r1: m.r1 - cl.rg.r1 + r, r2: m.r2 - cl.rg.r1 + r, c1: m.c1 - cl.rg.c1 + c, c2: m.c2 - cl.rg.c1 + c }; this.sheet.merges = this.sheet.merges.filter((x) => !(x.r1 <= nm.r2 && x.r2 >= nm.r1 && x.c1 <= nm.c2 && x.c2 >= nm.c1)); this.sheet.merges.push(nm); }
        if (cl.cut) this.clip = null;
        this.sel = { r1: r, c1: c, r2: r + th - 1, c2: c + tw - 1 };
        this.changed(true);
        return;
      }
      let rows;
      try { rows = QY.modules.sheet.parseDelimited(norm(text), '\t'); }
      catch (e) { QY.toast(e.message,'error'); return; }
      const width = rows.reduce((n,row)=>Math.max(n,row.length),0);
      if (!rows.length || !fits(r,c,rows.length,width)) return;
      this.checkpoint();
      rows.forEach((row, i) => row.forEach((val, j) => this.setInput(r + i, c + j, val)));
      this.sel = { r1: r, c1: c, r2: r + rows.length - 1, c2: c + width - 1 };
      this.changed();
    }
    clear(what) {
      const { r1, c1, r2, c2 } = this.sel, s = this.sheet;
      this.checkpoint();
      // 只遍历有内容的单元格，整列整行清除也很快
      for (const [k, cell] of [...s.cells]) {
        const r = Math.floor(k / KEYC), c = k % KEYC;
        if (r < r1 || r > r2 || c < c1 || c > c2) continue;
        if (what === 'all') s.cells.delete(k);
        else if (what === 'content') { if (cell.s) s.cells.set(k, { s: cell.s }); else s.cells.delete(k); }
        else this.setCell(r, c, { v: cell.v, f: cell.f });
      }
      this.changed();
    }

    /* ---------- 填充 ---------- */
    fill(src, to) {
      if (!fits(to.r1,to.c1,to.r2-to.r1+1,to.c2-to.c1+1)) return;
      if (to.r1 === src.r1 && to.r2 === src.r2 && to.c1 === src.c1 && to.c2 === src.c2) return;
      this.checkpoint();
      const s = this.sheet;
      const vertical = to.c1 === src.c1 && to.c2 === src.c2;
      const fillLine = (get, set, n0, targets) => {
        // get(i) 取源第 i 个；targets: [{pos, k}]，k 为相对源末尾(正)或源开头(负)的距离
        const cells = []; for (let i = 0; i < n0; i++) cells.push(get(i));
        const numeric = cells.every((x) => x.cell && x.cell.f == null && typeof x.cell.v === 'number');
        let step = 0, isSeries = false;
        if (numeric && n0 >= 2) { step = cells[1].cell.v - cells[0].cell.v; isSeries = cells.every((x, i) => i === 0 || Math.abs(x.cell.v - cells[i - 1].cell.v - step) < 1e-9); }
        else if (numeric && n0 === 1 && F.isDateFmt(cells[0].cell.s && cells[0].cell.s.fmt)) { step = 1; isSeries = true; }
        for (const t of targets) {
          const idx = ((t.k > 0 ? t.k - 1 : t.k) % n0 + n0) % n0;
          const srcIt = cells[idx], cell = srcIt.cell;
          if (!cell) { set(t.pos, null); continue; }
          if (cell.f != null) { set(t.pos, { f: F.shiftFormula(cell.f, t.dr(srcIt), t.dc(srcIt)), s: cell.s }); continue; }
          if (isSeries) { const base = t.k > 0 ? cells[n0 - 1].cell.v : cells[0].cell.v; set(t.pos, { v: +(base + step * t.k).toPrecision(15), s: srcIt.cell.s }); continue; }
          if (typeof cell.v === 'string' && n0 === 1) { const m = /^(.*?)(\d+)(\D*)$/.exec(cell.v); if (m) { const nv = parseInt(m[2], 10) + t.k; if (nv >= 0) { set(t.pos, { v: m[1] + String(nv).padStart(m[2].length, '0') + m[3], s: cell.s }); continue; } } }
          set(t.pos, { v: cell.v, s: cell.s });
        }
      };
      if (vertical) {
        const n0 = src.r2 - src.r1 + 1;
        for (let c = src.c1; c <= src.c2; c++) {
          const targets = [];
          for (let r = src.r2 + 1; r <= to.r2; r++) targets.push({ pos: r, k: r - src.r2, dr: (it) => r - it.r, dc: () => 0 });
          for (let r = src.r1 - 1; r >= to.r1; r--) targets.push({ pos: r, k: r - src.r1, dr: (it) => r - it.r, dc: () => 0 });
          fillLine((i) => ({ cell: s.cells.get(key(src.r1 + i, c)), r: src.r1 + i, c }), (r, cell) => this.setCell(r, c, cell), n0, targets);
        }
      } else {
        const n0 = src.c2 - src.c1 + 1;
        for (let r = src.r1; r <= src.r2; r++) {
          const targets = [];
          for (let c = src.c2 + 1; c <= to.c2; c++) targets.push({ pos: c, k: c - src.c2, dr: () => 0, dc: (it) => c - it.c });
          for (let c = src.c1 - 1; c >= to.c1; c--) targets.push({ pos: c, k: c - src.c1, dr: () => 0, dc: (it) => c - it.c });
          fillLine((i) => ({ cell: s.cells.get(key(r, src.c1 + i)), r, c: src.c1 + i }), (c, cell) => this.setCell(r, c, cell), n0, targets);
        }
      }
      this.sel = Object.assign({}, to);
      this.changed();
    }

    /* ---------- 格式 ---------- */
    eachSel(fn) {
      const { r1, c1, r2, c2 } = this.sel;
      const b = this.bounds(this.sheet);
      // 整行/整列选择时，作用到已用区域和当前可见范围，避免处理上百万个空单元格
      const R2 = r2 - r1 > 5000 ? Math.min(r2, Math.max(b.rows + 20, 200)) : r2, C2 = c2 - c1 > 200 ? Math.min(c2, Math.max(b.cols + 5, 26)) : c2;
      if (!fits(r1,c1,R2-r1+1,C2-c1+1)) return;
      for (let r = r1; r <= R2; r++) for (let c = c1; c <= C2; c++) fn(r, c);
    }
    applyStyle(patch) { this.commitEdit(); this.checkpoint(); this.eachSel((r, c) => this.patchStyle(r, c, patch)); this.changed(); this.focusGrid(); }
    toggleStyle(k) { const cur = ((this.getCell(this.cur.r, this.cur.c) || {}).s || {})[k]; this.applyStyle({ [k]: cur ? null : true }); }
    setBorders(mode) {
      this.commitEdit(); this.checkpoint();
      const { r1, c1, r2, c2 } = this.sel, col = '#000000';
      this.eachSel((r, c) => {
        const old = ((this.getCell(r, c) || {}).s || {}).bd || {};
        let bd;
        if (mode === 'none') bd = null;
        else if (mode === 'all') bd = { t: col, r: col, b: col, l: col };
        else {
          bd = Object.assign({}, old);
          if (mode === 'outer') { if (r === r1) bd.t = col; if (r === r2) bd.b = col; if (c === c1) bd.l = col; if (c === c2) bd.r = col; }
          else if (mode === 'bottom') { if (r === r2) bd.b = col; } else if (mode === 'top') { if (r === r1) bd.t = col; }
          if (!Object.keys(bd).length) bd = null;
        }
        this.patchStyle(r, c, { bd });
      });
      this.changed(); this.focusGrid();
    }
    changeDecimals(d) {
      this.commitEdit(); this.checkpoint();
      this.eachSel((r, c) => {
        const cell = this.getCell(r, c);
        if (!cell) return;
        let fmt = (cell.s && cell.s.fmt) || '';
        if (F.isDateFmt(fmt) || fmt === '@') return;
        if (!fmt) { const v = cell.f != null ? this.value(r, c) : cell.v; if (typeof v !== 'number') return; const dec = (String(v).split('.')[1] || '').length; fmt = dec ? '0.' + '0'.repeat(Math.min(dec, 10)) : '0'; }
        const m = /^(.*?[0#])(?:\.(0+))?([^0#.]*)$/.exec(fmt);
        if (!m) return;
        const n = Math.max(0, (m[2] || '').length + d);
        this.patchStyle(r, c, { fmt: m[1] + (n ? '.' + '0'.repeat(n) : '') + m[3] });
      });
      this.changed(); this.focusGrid();
    }
    toggleMerge() {
      this.commitEdit();
      const s = this.sheet, { r1, c1, r2, c2 } = this.sel;
      const inside = s.merges.filter((m) => m.r1 >= r1 && m.r2 <= r2 && m.c1 >= c1 && m.c2 <= c2);
      if (!inside.length && !fits(r1,c1,r2-r1+1,c2-c1+1)) return;
      this.checkpoint();
      if (inside.length) s.merges = s.merges.filter((m) => !inside.includes(m));
      else {
        if (r1 === r2 && c1 === c2) { this.undoStack.pop(); QY.toast('请先选中两个以上的单元格'); return; }
        // 保留左上角内容，清掉其余单元格的内容
        let first = null;
        for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) { const cell = s.cells.get(key(r, c)); if (cell && (cell.f != null || (cell.v != null && cell.v !== '')) && !first) first = cell; if (r !== r1 || c !== c1) { if (cell && cell.s) s.cells.set(key(r, c), { s: cell.s }); else s.cells.delete(key(r, c)); } }
        if (first) { const st = Object.assign({}, first.s, { al: 'center', va: 'middle' }); this.setCell(r1, c1, { v: first.v, f: first.f, s: st }); }
        else this.patchStyle(r1, c1, { al: 'center', va: 'middle' });
        s.merges.push({ r1, c1, r2, c2 });
        this.cur = { r: r1, c: c1 };
      }
      this.changed(true); this.focusGrid();
    }
    measure(text, st) {
      const ctx = (SheetApp.mctx = SheetApp.mctx || document.createElement('canvas').getContext('2d'));
      ctx.font = (st && st.b ? '700 ' : '') + ((st && st.fs) || 10) + 'pt "Segoe UI","Microsoft YaHei",sans-serif';
      return ctx.measureText(text).width;
    }
    autoFit(c) {
      let w = 30;
      const s = this.sheet;
      for (const [k, cell] of s.cells) { if (k % KEYC !== c) continue; const r = Math.floor(k / KEYC); if (this.mergeAt(r, c)) continue; const t = this.text(r, c); if (t) w = Math.max(w, this.measure(t.split('\n')[0], cell.s) + 14); }
      s.colW[c] = Math.min(480, Math.ceil(w));
    }
    async sizeDialog(kind) {
      const isRow = kind === 'row', { r1, r2, c1, c2 } = this.sel, s = this.sheet;
      const cur = isRow ? (s.rowH[r1] != null ? s.rowH[r1] : DEF_H) : (s.colW[c1] != null ? s.colW[c1] : DEF_W);
      const v = await QY.form(isRow ? '行高' : '列宽', [{ key: 'v', label: (isRow ? '行高' : '列宽') + '（像素）', type: 'number', value: cur, min: 4, max: 800 }]);
      if (!v || !v.v) return;
      this.checkpoint();
      const val = QY.clamp(Math.round(v.v), 4, 800);
      if (isRow) for (let r = r1; r <= Math.min(r2, this.R - 1); r++) s.rowH[r] = val; else for (let c = c1; c <= Math.min(c2, this.C - 1); c++) s.colW[c] = val;
      this.changed();
    }
    freeze(r, c) {
      if (r>200 || c>50 || (r && this.Y[r]+HH>=this.scroller.clientHeight) || (c && this.X[c]+HW>=this.scroller.clientWidth))
        return QY.toast('冻结区域过大，请选择靠近左上角的单元格。');
      this.commitEdit(); this.checkpoint(); this.sheet.frozen = { r, c }; this.scroller.scrollTop = 0; this.scroller.scrollLeft = 0; this.changed(); this.focusGrid();
    }

    /* ---------- 行列增删 ---------- */
    shiftCells(kind, at, count) {
      const s = this.sheet, name = s.name.toLowerCase();
      const used=this.bounds(s);
      if (count>0 && (kind==='row' ? Math.max(at,used.rows)+count>MAX_ROWS : Math.max(at,used.cols)+count>KEYC)) {
        this.undoStack.pop(); QY.toast('插入后会超出工作表范围。'); return;
      }
      const next = new Map();
      for (const [k, cell] of s.cells) {
        let r = Math.floor(k / KEYC), c = k % KEYC;
        const idx = kind === 'row' ? r : c;
        if (count < 0 && idx >= at && idx < at - count) continue;
        if (idx >= at) { if (kind === 'row') r += count; else c += count; }
        if (r < 0 || c < 0 || c >= KEYC) continue;
        next.set(key(r, c), cell);
      }
      s.cells = next;
      // 修正所有工作表里指向本表的引用
      this.sheets.forEach((sh) => {
        const same = sh === s;
        for (const [k, cell] of sh.cells) {
          if (cell.f == null) continue;
          const nf = F.adjustFormula(cell.f, kind, at, count, (sn) => (sn == null ? same : sn.toLowerCase() === name));
          if (nf !== cell.f) sh.cells.set(k, { f: nf, s: cell.s });
        }
      });
      const mv = (i) => (i >= at ? i + count : i);
      const dims = kind === 'row' ? 'rowH' : 'colW', old = s[dims]; s[dims] = {};
      for (const i in old) { const n = +i; if (count < 0 && n >= at && n < at - count) continue; s[dims][mv(n)] = old[i]; }
      const a = kind === 'row' ? 'r1' : 'c1', b = kind === 'row' ? 'r2' : 'c2';
      const shiftRange = (m) => {
        m = Object.assign({}, m);
        if (count > 0) { if (m[a] >= at) { m[a] += count; m[b] += count; } else if (m[b] >= at) m[b] += count; }
        else { const n = -count, end = at + n - 1; if (m[a] > end) { m[a] -= n; m[b] -= n; } else if (m[b] >= at) { const na = Math.min(m[a], at), nb = m[b] > end ? m[b] - n : at - 1; if (nb < na || (m[a] >= at && m[b] <= end)) return null; m[a] = na; m[b] = nb; } }
        return m;
      };
      s.merges = s.merges.map(shiftRange).filter((m) => m && (m.r1 !== m.r2 || m.c1 !== m.c2));
      s.charts = s.charts.map(shiftRange).filter(Boolean);
      if (s.filter) { s.filter = null; s.hidden = new Set(); }
      if (kind === 'row' && s.frozen.r > at) s.frozen.r = Math.max(0, s.frozen.r + count);
      if (kind === 'col' && s.frozen.c > at) s.frozen.c = Math.max(0, s.frozen.c + count);
    }
    insertRows(at, count) { this.commitEdit(); this.checkpoint(true); this.shiftCells('row', at, count); this.changed(true); this.focusGrid(); }
    insertCols(at, count) { this.commitEdit(); this.checkpoint(true); this.shiftCells('col', at, count); this.changed(true); this.focusGrid(); }

    /* ---------- 排序 / 筛选 ---------- */
    region() {
      // 以活动单元格为起点的连续数据区域
      const { r1, c1, r2, c2 } = this.sel;
      if (r1 !== r2 || c1 !== c2) { const b = this.bounds(this.sheet); return { r1, c1, r2: Math.min(r2, Math.max(r1, b.rows - 1)), c2: Math.min(c2, Math.max(c1, b.cols - 1)) }; }
      const s = this.sheet, has = (r, c) => { const cell = s.cells.get(key(r, c)); return !!cell && (cell.f != null || (cell.v != null && cell.v !== '')); };
      let rg = { r1, c1, r2, c2 }, grew = true;
      const rowHas = (r, a, b) => { for (let c = a; c <= b; c++) if (has(r, c)) return true; return false; };
      const colHas = (c, a, b) => { for (let r = a; r <= b; r++) if (has(r, c)) return true; return false; };
      while (grew) {
        grew = false;
        if (rg.r1 > 0 && rowHas(rg.r1 - 1, Math.max(0, rg.c1 - 1), rg.c2 + 1)) { rg.r1--; grew = true; }
        if (rowHas(rg.r2 + 1, Math.max(0, rg.c1 - 1), rg.c2 + 1)) { rg.r2++; grew = true; }
        if (rg.c1 > 0 && colHas(rg.c1 - 1, Math.max(0, rg.r1 - 1), rg.r2 + 1)) { rg.c1--; grew = true; }
        if (colHas(rg.c2 + 1, Math.max(0, rg.r1 - 1), rg.r2 + 1)) { rg.c2++; grew = true; }
      }
      return rg;
    }
    sort(asc) {
      this.commitEdit();
      const s = this.sheet, f = s.filter;
      // 处于筛选区域内时只排序筛选范围（不会把下方的合计行卷进来）
      const inFilter = f && this.sel.r1 === this.sel.r2 && this.sel.c1 === this.sel.c2 && this.cur.r >= f.r1 && this.cur.r <= f.r2 && this.cur.c >= f.c1 && this.cur.c <= f.c2;
      const rg = inFilter ? { r1: f.r1, c1: f.c1, r2: f.r2, c2: f.c2 } : this.region(), col = QY.clamp(this.cur.c, rg.c1, rg.c2);
      if (!fits(rg.r1,rg.c1,rg.r2-rg.r1+1,rg.c2-rg.c1+1)) return;
      if (rg.r2 <= rg.r1) { QY.toast('没有可排序的数据'); return; }
      if (s.merges.some((m) => m.r1 <= rg.r2 && m.r2 >= rg.r1 && m.c1 <= rg.c2 && m.c2 >= rg.c1)) { QY.toast('排序区域里有合并单元格，请先取消合并', 'error'); return; }
      // 首行是文字而下面是数字 / 或处于筛选状态，则视为标题行
      let head = !!(s.filter && s.filter.r1 === rg.r1);
      if (!head) { const a = this.value(rg.r1, col), b = this.value(rg.r1 + 1, col); head = typeof a === 'string' && typeof b !== 'string'; if (!head) { let allText = true; for (let c = rg.c1; c <= rg.c2; c++) if (typeof this.value(rg.r1, c) !== 'string') allText = false; let anyNum = false; for (let c = rg.c1; c <= rg.c2; c++) if (typeof this.value(rg.r1 + 1, c) === 'number') anyNum = true; head = allText && anyNum; } }
      const start = rg.r1 + (head ? 1 : 0);
      const rows = [];
      for (let r = start; r <= rg.r2; r++) rows.push({ r, v: this.value(r, col) });
      const rank = (v) => (v == null || v === '' ? 3 : typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : 2);
      const coll = new Intl.Collator('zh-CN', { numeric: true });
      rows.sort((a, b) => {
        const ra = rank(a.v), rb = rank(b.v);
        if (ra === 3 || rb === 3) return ra - rb || a.r - b.r;
        if (ra !== rb) return (ra - rb) * (asc ? 1 : -1);
        const k = ra === 0 ? a.v - b.v : ra === 1 ? coll.compare(a.v, b.v) : (a.v === b.v ? 0 : a.v ? 1 : -1);
        return (asc ? k : -k) || a.r - b.r;
      });
      this.checkpoint();
      const moved = rows.map((row) => { const cells = []; for (let c = rg.c1; c <= rg.c2; c++) cells.push(s.cells.get(key(row.r, c))); return { from: row.r, cells, h: s.rowH[row.r] }; });
      moved.forEach((m, i) => {
        const r = start + i;
        m.cells.forEach((cell, j) => { const c = rg.c1 + j; if (!cell) s.cells.delete(key(r, c)); else s.cells.set(key(r, c), cell.f != null && r !== m.from ? { f: F.shiftFormula(cell.f, r - m.from, 0), s: cell.s } : cell); });
      });
      if (s.filter) this.applyFilter();
      this.changed();
      QY.toast((head ? '已保留标题行，' : '') + '按 ' + F.colName(col) + ' 列' + (asc ? '升序' : '降序') + '排列');
      this.focusGrid();
    }
    toggleFilter() {
      this.commitEdit();
      const s = this.sheet;
      this.checkpoint();
      if (s.filter) { s.filter = null; s.hidden = new Set(); }
      else {
        const rg = this.region();
        if (rg.r2 <= rg.r1) { this.undoStack.pop(); QY.toast('请先选中带标题行的数据区域'); return; }
        s.filter = { r1: rg.r1, c1: rg.c1, r2: rg.r2, c2: rg.c2, cols: {} };
      }
      this.changed(); this.focusGrid();
    }
    applyFilter() {
      const s = this.sheet, f = s.filter;
      s.hidden = new Set();
      if (!f) return;
      const b = this.bounds(s);
      f.r2 = Math.max(f.r2, Math.min(b.rows - 1, f.r2));
      for (let r = f.r1 + 1; r <= f.r2; r++) { for (const c in f.cols) { if (!f.cols[c].has(this.text(r, +c))) { s.hidden.add(r); break; } } }
    }
    filterMenu(c, anchor) {
      const s = this.sheet, f = s.filter;
      // 该列在其他列筛选条件下仍可见的取值
      const counts = new Map();
      for (let r = f.r1 + 1; r <= f.r2; r++) {
        let ok = true;
        for (const oc in f.cols) { if (+oc !== c && !f.cols[oc].has(this.text(r, +oc))) { ok = false; break; } }
        if (ok) { const t = this.text(r, c); counts.set(t, (counts.get(t) || 0) + 1); }
      }
      const coll = new Intl.Collator('zh-CN', { numeric: true });
      const vals = [...counts.keys()].sort(coll.compare);
      const allowed = f.cols[c] || new Set(vals);
      const boxes = [];
      const list = h('div', { class: 'flt-list' }, vals.map((v) => { const cb = h('input', { type: 'checkbox', checked: allowed.has(v) }); boxes.push({ cb, v }); return h('label', { class: 'flt-item' }, cb, h('span', { text: v === '' ? '（空白）' : v }), h('i', { text: counts.get(v) })); }));
      const search = h('input', { class: 'inp', placeholder: '搜索…', onInput: () => { const q = search.value.toLowerCase(); boxes.forEach((b) => { b.cb.parentNode.style.display = b.v.toLowerCase().includes(q) ? '' : 'none'; }); } });
      const setAll = (on) => boxes.forEach((b) => { if (b.cb.parentNode.style.display !== 'none') b.cb.checked = on; });
      const apply = () => {
        const picked = boxes.filter((b) => b.cb.checked).map((b) => b.v);
        this.checkpoint();
        if (picked.length === vals.length) delete f.cols[c]; else f.cols[c] = new Set(picked);
        this.applyFilter(); QY.closePopover(); this.changed(); this.focusGrid();
      };
      const box = h('div', { class: 'flt' },
        h('div', { class: 'flt-row' }, h('button', { class: 'btn sm', onClick: () => { QY.closePopover(); this.select(f.r1 + 1, c, false, true); this.sort(true); } }, '升序'), h('button', { class: 'btn sm', onClick: () => { QY.closePopover(); this.select(f.r1 + 1, c, false, true); this.sort(false); } }, '降序')),
        search,
        h('div', { class: 'flt-row' }, h('button', { class: 'link-btn', onClick: () => setAll(true) }, '全选'), h('button', { class: 'link-btn', onClick: () => setAll(false) }, '全不选')),
        list,
        h('div', { class: 'flt-row end' }, h('button', { class: 'btn sm', onClick: () => QY.closePopover() }, '取消'), h('button', { class: 'btn sm primary', onClick: apply }, '确定')));
      QY.popover(anchor, box, { focusable: true });
    }

    /* ---------- 函数 ---------- */
    autoFunc(fn) {
      this.commitEdit();
      const { r1, c1, r2, c2 } = this.sel, s = this.sheet;
      const isNum = (r, c) => { if (r < 0 || c < 0) return false; return typeof this.value(r, c) === 'number'; };
      this.checkpoint();
      if (r1 !== r2 || c1 !== c2) {
        // 选中了一片数据：在每列下方（或单行时在右侧）写入结果
        if (r1 === r2) this.setInput(r1, c2 + 1, '=' + fn + '(' + F.addr(r1, c1) + ':' + F.addr(r1, c2) + ')');
        else for (let c = c1; c <= c2; c++) { let any = false; for (let r = r1; r <= r2; r++) if (isNum(r, c)) any = true; if (any) this.setInput(r2 + 1, c, '=' + fn + '(' + F.addr(r1, c) + ':' + F.addr(r2, c) + ')'); }
        this.changed(); this.focusGrid(); return;
      }
      const { r, c } = this.cur;
      let rg = null;
      if (isNum(r - 1, c)) { let a = r - 1; while (a > 0 && isNum(a - 1, c)) a--; rg = F.addr(a, c) + ':' + F.addr(r - 1, c); }
      else if (isNum(r, c - 1)) { let a = c - 1; while (a > 0 && isNum(r, a - 1)) a--; rg = F.addr(r, a) + ':' + F.addr(r, c - 1); }
      this.undoStack.pop();
      this.startEdit('=' + fn + '(' + (rg || '') + ')', true);
      const pos = this.editor.value.length - 1;
      this.editor.setSelectionRange(rg ? pos + 1 : pos, rg ? pos + 1 : pos);
      this.growEditor();
    }
    async insertFunction() {
      const HELP = QY.modules.sheet.FUNC_HELP;
      const all = F.FUNCTIONS();
      const list = h('div', { class: 'fn-list' });
      const desc = h('div', { class: 'fn-desc muted', text: '选择一个函数查看说明' });
      let picked = null;
      const draw = (q) => {
        list.textContent = '';
        all.filter((n) => !q || n.includes(q.toUpperCase()) || (HELP[n] && HELP[n][1].includes(q))).forEach((n) => {
          const it = h('button', { class: 'fn-item', onClick: () => { picked = n; [...list.children].forEach((x) => x.classList.toggle('on', x === it)); desc.textContent = HELP[n] ? HELP[n][0] + '\n' + HELP[n][1] : n + '(…)'; }, onDblclick: () => ok.click() }, h('b', { text: n }), h('span', { text: HELP[n] ? HELP[n][1] : '' }));
          list.append(it);
        });
      };
      draw('');
      let ok;
      const res = await QY.dialog({
        title: '插入函数', width: 520,
        content: h('div', null, h('input', { class: 'inp', placeholder: '搜索函数名或用途，例如：求和、查找、日期', onInput: (e) => draw(e.target.value.trim()) }), list, desc),
        buttons: [{ label: '取消', value: null }, { label: '插入', primary: true, onClick: () => picked || false }],
        onOpen: (body) => { ok = body.parentNode.querySelector('.btn.primary'); },
      });
      if (!res) return;
      if (this.editing) this.cancelEdit();
      this.startEdit('=' + res + '()', true);
      const pos = this.editor.value.length - 1;
      this.editor.setSelectionRange(pos, pos);
      this.growEditor();
    }

    /* ---------- 查找替换 ---------- */
    findReplace() {
      this.commitEdit();
      if (this.findPanel) { this.findPanel.querySelector('input').focus(); return; }
      const q = h('input', { class: 'inp', placeholder: '查找内容' }), rp = h('input', { class: 'inp', placeholder: '替换为' });
      const info = h('span', { class: 'muted' });
      const matches = () => {
        const needle = q.value.toLowerCase(), out = [];
        if (!needle) return out;
        for (const [k] of this.sheet.cells) { const r = Math.floor(k / KEYC), c = k % KEYC; if (this.text(r, c).toLowerCase().includes(needle) || this.raw(r, c).toLowerCase().includes(needle)) out.push({ r, c }); }
        return out.sort((a, b) => a.r - b.r || a.c - b.c);
      };
      const next = (dir) => {
        const m = matches();
        if (!m.length) { info.textContent = q.value ? '未找到' : ''; return; }
        let i = m.findIndex((x) => x.r > this.cur.r || (x.r === this.cur.r && x.c > this.cur.c));
        if (dir < 0) { i = -1; for (let j = m.length - 1; j >= 0; j--) if (m[j].r < this.cur.r || (m[j].r === this.cur.r && m[j].c < this.cur.c)) { i = j; break; } if (i < 0) i = m.length - 1; }
        else if (i < 0) i = 0;
        this.select(m[i].r, m[i].c);
        info.textContent = '第 ' + (i + 1) + ' / ' + m.length + ' 处';
      };
      const replaceIn = (r, c) => {
        const cell = this.getCell(r, c); if (!cell) return false;
        const src = this.raw(r, c);
        const re = new RegExp(q.value.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'gi');
        if (!re.test(src)) return false;
        this.setInput(r, c, src.replace(re, () => rp.value));
        return true;
      };
      const close = () => { this.findPanel.remove(); this.findPanel = null; this.focusGrid(); };
      this.findPanel = h('div', { class: 'find-panel' },
        h('div', { class: 'find-row' }, q, h('button', { class: 'btn sm', title: '上一个', onClick: () => next(-1) }, '上一个'), h('button', { class: 'btn sm primary', onClick: () => next(1) }, '下一个')),
        h('div', { class: 'find-row' }, rp, h('button', { class: 'btn sm', onClick: () => { if (!q.value) return; this.checkpoint(); if (replaceIn(this.cur.r, this.cur.c)) this.changed(); else this.undoStack.pop(); next(1); } }, '替换'),
          h('button', { class: 'btn sm', onClick: () => { if (!q.value) return; const m = matches(); this.checkpoint(); let n = 0; m.forEach((x) => { if (replaceIn(x.r, x.c)) n++; }); if (n) this.changed(); else this.undoStack.pop(); info.textContent = '已替换 ' + n + ' 处'; } }, '全部替换')),
        h('div', { class: 'find-row' }, info, h('span', { class: 'tb-spacer' }), h('button', { class: 'btn sm', onClick: close }, '关闭')));
      this.findPanel.addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); next(e.shiftKey ? -1 : 1); } else if (e.key === 'Escape') close(); e.stopPropagation(); });
      this.tab.el.append(this.findPanel);
      q.focus();
    }

    /* ---------- 工作表标签 ---------- */
    renderTabs() {
      const el = this.tabsEl;
      el.textContent = '';
      el.append(h('button', { class: 'st-add', title: '新建工作表', onClick: () => this.addSheet() }, QY.icon('plus', 15)));
      this.sheets.forEach((s, i) => {
        el.append(h('button', {
          class: 'st' + (i === this.si ? ' on' : ''), text: s.name,
          onMousedown: (e) => { if (this.editing && this.canPoint()) e.preventDefault(); },
          onClick: () => this.switchSheet(i),
          onDblclick: () => this.renameSheet(i),
          onContextmenu: (e) => { e.preventDefault(); this.switchSheet(i); QY.menu({ x: e.clientX, y: e.clientY }, [
            { label: '重命名', onClick: () => this.renameSheet(i) }, { label: '复制工作表', onClick: () => this.dupSheet(i) },
            { label: '向左移动', disabled: i === 0, onClick: () => this.moveSheet(i, -1) }, { label: '向右移动', disabled: i === this.sheets.length - 1, onClick: () => this.moveSheet(i, 1) },
            { sep: true }, { label: '删除', danger: true, disabled: this.sheets.length < 2, onClick: () => this.delSheet(i) }]); },
        }));
      });
    }
    switchSheet(i) {
      if (i === this.si) return;
      if (this.editing && this.canPoint()) { this.si = i; this.layout(); this.renderTabs(); this.render(); return; } // 跨表点选引用
      this.commitEdit();
      const s = this.sheet; s._view = { sel: this.sel, cur: this.cur, sl: this.scroller.scrollLeft, st: this.scroller.scrollTop };
      this.si = i;
      const v = this.sheet._view;
      this.sel = v ? v.sel : { r1: 0, c1: 0, r2: 0, c2: 0 }; this.cur = v ? v.cur : { r: 0, c: 0 }; this.anchor = Object.assign({}, this.cur);
      this.layout();
      this.scroller.scrollLeft = v ? v.sl : 0; this.scroller.scrollTop = v ? v.st : 0;
      this.renderTabs(); this.render(); this.updateBars(); this.charts.sync(); this.focusGrid();
    }
    uniqueName(base) {
      let i = this.sheets.length + 1;
      const has = (x) => this.sheets.some((s) => s.name.toLowerCase() === x.toLowerCase());
      if (base === 'Sheet') { while (has(base+i)) i++; return base+i; }
      let n=base.slice(0,31); i=2;
      while (has(n)) { const suffix=' (' + i++ + ')'; n=base.slice(0,31-suffix.length)+suffix; }
      return n;
    }
    addSheet() { if (this.sheets.length>=256) return QY.toast('每个工作簿最多 256 个工作表。'); this.commitEdit(); this.checkpoint(true); this.sheets.push(newSheet(this.uniqueName('Sheet'))); this.switchSheet(this.sheets.length - 1); this.tab.setDirty(); }
    async renameSheet(i) {
      const s = this.sheets[i];
      const name = await QY.prompt('重命名工作表', '名称', s.name);
      if (name == null) return;
      const nn = name.trim().slice(0, 31);
      if (!nn || /[\\/?*[\]:]/.test(nn)) { QY.toast('名称不能为空，也不能包含 \\ / ? * [ ] :', 'error'); return; }
      if (this.sheets.some((x, j) => j !== i && x.name.toLowerCase() === nn.toLowerCase())) { QY.toast('已有同名工作表', 'error'); return; }
      this.checkpoint(true);
      const old = s.name;
      s.name = nn;
      this.sheets.forEach((sh) => { for (const [k, cell] of sh.cells) { if (cell.f == null) continue; const nf = F.renameSheetInFormula(cell.f, old, nn); if (nf !== cell.f) sh.cells.set(k, { f: nf, s: cell.s }); } });
      this.changed(); this.renderTabs();
    }
    dupSheet(i) {
      this.commitEdit();
      if (this.sheets.length>=256 || this.sheets.reduce((n,s)=>n+s.charts.length,this.sheets[i].charts.length)>100)
        return QY.toast('复制后将超出 256 个工作表或 100 个图表的上限。');
      this.checkpoint(true);
      const c=snapSheet(this.sheets[i]);
      c.name=this.uniqueName(this.sheets[i].name+' 副本');
      c.charts=c.charts.map(x=>({...x,id:QY.uid()}));
      this.sheets.splice(i+1,0,c); this.switchSheet(i+1); this.changed(true);
    }
    moveSheet(i, d) { this.checkpoint(true); const [s] = this.sheets.splice(i, 1); this.sheets.splice(i + d, 0, s); this.si = i + d; this.changed(true); this.renderTabs(); }
    async delSheet(i) {
      if (this.sheets.length < 2) return;
      if (!(await QY.confirm('删除工作表“' + this.sheets[i].name + '”？', { ok: '删除', danger: true }))) return;
      this.checkpoint(true);
      this.sheets.splice(i, 1);
      this.si = Math.min(this.si, this.sheets.length - 1);
      this.sel = { r1: 0, c1: 0, r2: 0, c2: 0 }; this.cur = { r: 0, c: 0 };
      this.changed(true); this.renderTabs(); this.charts.sync();
    }

    scheduleCharts() { clearTimeout(this._ct); this._ct = setTimeout(() => this.charts && this.charts.sync(), 60); }

    /* ---------- 模块接口 ---------- */
    save(saveAs) { this.commitEdit(); return QY.saveFlow(this.tab, { ext: 'xlsx', saveAs, build: () => this.io.toXLSX(), lossy: this.tab.fileName ? '图表对象、条件格式、数据验证、宏、批注等' : null }); }
    print() { this.commitEdit(); this.io.print(); }
    onShow() { this.layout(); this.render(); this.updateBars(); this.focusGrid(); }
    onHide() { this.commitEdit(); }
    destroy() { clearTimeout(this._ct); cancelAnimationFrame(this.raf); this.ro.disconnect(); this.charts.destroy(); }
  }

  QY.SheetApp = SheetApp;
  QY.sheetUtil = { newSheet, key, KEYC, HW, HH, DEF_W, DEF_H };
})();
