import * as XLSX from '@e965/xlsx';
import Papa from 'papaparse';

const COLS = 16384, ROWS = 200000, LIMIT = 500000;
const key = (r, c) => r * COLS + c;
const clamp = (v, lo, hi) => Math.max(lo, Math.min(hi, v));
const addr = (r, c) => XLSX.utils.encode_col(c) + (r + 1);
const tooBig = () => new Error('表格超出预览范围。请将大表拆分后打开，单个文件限 32 MB、50 万个单元格，每张表限 20 万行。');

function numberValue(text, cell) {
  if (cell) {
    // Use cached numbers, not a rounded/currency-formatted display value or a date serial.
    if (cell.t === 'n' && Number.isFinite(cell.v) && !(cell.z && XLSX.SSF.is_date(cell.z))) return cell.v;
  } else if (/^[-+]?(?:\d+\.?\d*|\.\d+)(?:e[-+]?\d+)?%?$/i.test(text)) {
    const n = text.endsWith('%') ? Number(text.slice(0, -1)) / 100 : Number(text);
    if (Number.isFinite(n)) return n;
  }
}

function decode(bytes) {
  if (bytes[0] === 255 && bytes[1] === 254) return new TextDecoder('utf-16le').decode(bytes);
  if (bytes[0] === 254 && bytes[1] === 255) return new TextDecoder('utf-16be').decode(bytes);
  try { return new TextDecoder('utf-8', { fatal: true }).decode(bytes); }
  catch { return new TextDecoder('gb18030').decode(bytes); }
}

// Check the ZIP directory before the spreadsheet library expands workbook XML.
function checkArchive(bytes) {
  const d = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let end = bytes.length - 22;
  const last = Math.max(0, end - 65535);
  while (end >= last && d.getUint32(end, true) !== 0x06054b50) end--;
  if (end < last) throw new Error('表格未完整保存，请检查文件是否损坏。');
  let p = d.getUint32(end + 16, true), total = 0;
  const count = d.getUint16(end + 10, true);
  if (count > 10000) throw tooBig();
  for (let i = 0; i < count; i++) {
    if (p + 46 > end || d.getUint32(p, true) !== 0x02014b50) throw new Error('无法读取表格结构，请检查文件。');
    total += d.getUint32(p + 24, true);
    if (total > 128 * 1024 * 1024) throw tooBig();
    p += 46 + d.getUint16(p + 28, true) + d.getUint16(p + 30, true) + d.getUint16(p + 32, true);
  }
}

function parseBook(bytes, ext) {
  if (bytes.byteLength > 32 * 1024 * 1024) throw tooBig();
  const book = [];
  let count = 0, merged = 0, chars = 0;
  function make(name, raw) {
    const sheet = { name, rows: 0, cols: 0, data: new Map(), merges: new Map(), widths: [],
      rowSizes: raw?.['!rows'], colSizes: raw?.['!cols'], top: 0, left: 0, selected: null };
    book.push(sheet);
    return sheet;
  }
  function add(s, r, c, text, cell) {
    const formula = cell?.f && cell.v != null ? '=' + cell.f : '';
    chars += text.length + formula.length;
    if (++count > LIMIT || r >= ROWS || c >= COLS || chars > 32000000) throw tooBig();
    s.rows = Math.max(s.rows, r + 1);
    s.cols = Math.max(s.cols, c + 1);
    const bg = cell?.s?.patternType === 'solid' && cell.s.fgColor?.rgb;
    const number = numberValue(text, cell);
    s.data.set(key(r, c), { text, formula, number, bg: /^[\da-f]{6}$/i.test(bg) ? bg : '' });
    if (text && text.length < 150) {
      const px = text.replace(/[^\u0000-\u007f]/g, 'xx').length * 7.6 + 26;
      s.widths[c] = Math.max(s.widths[c] || 0, Math.min(320, px));
    }
  }
  if (ext === 'csv' || ext === 'tsv') {
    const s = make(ext.toUpperCase());
    const input = decode(bytes);
    const sep = /^sep=(.)\r?\n/i.exec(input);
    let r = 0;
    Papa.parse(sep ? input.slice(sep[0].length) : input, {
      delimiter: ext === 'tsv' ? '\t' : (sep?.[1] || ''),
      delimitersToGuess: [',', '\t', ';', '|'],
      step({data, errors}) {
        if (errors.some(e => e.code === 'MissingQuotes')) throw new Error('表格中有未闭合的引号，请检查分隔符和引号。');
        // PapaParse emits one trailing empty record after the final line break.
        if (data.length > COLS || r > ROWS || (r === ROWS && (data.length !== 1 || data[0]))) throw tooBig();
        for (let c = 0; c < data.length; c++) if (data[c]) add(s, r, c, data[c]);
        if (data.length > 1) { s.cols = Math.max(s.cols, data.length); s.rows = r + 1; }
        r++;
      }
    });
    return book;
  }

  const zip = bytes[0] === 0x50 && bytes[1] === 0x4b;
  const ole = bytes[0] === 0xd0 && bytes[1] === 0xcf;
  const legacy = ext === 'xls' && (bytes[0] === 9 || /^\s*<([!?]|html|table|workbook)/i.test(decode(bytes.subarray(0, 200))));
  if (zip) checkArchive(bytes);
  else if (!ole && !legacy) throw new Error('无法识别表格格式，请确认扩展名正确且文件完整。');
  let wb;
  try {
    wb = XLSX.read(bytes, { type:'array', cellStyles:true, cellHTML:false, sheetRows:ROWS + 1, bookVBA:false });
  } catch (err) {
    if (/password|encrypt/i.test(err.message)) throw new Error('暂不支持加密表格，请打开未加密的副本。');
    throw new Error('无法读取表格，请确认文件完整且未加密。');
  }
  if (wb.SheetNames.length > 256) throw tooBig();
  for (const [idx, name] of wb.SheetNames.entries()) {
    if (wb.Workbook?.Sheets?.[idx]?.Hidden) continue;
    const ws = wb.Sheets[name];
    if (!ws) continue;
    const s = make(name, ws);
    if (ws['!fullref'] && XLSX.utils.decode_range(ws['!fullref']).e.r >= ROWS) throw tooBig();
    for (const a in ws) {
      if (!Object.hasOwn(ws, a) || !/^[A-Z]{1,3}\d+$/.test(a)) continue;
      const cell = ws[a];
      if (cell.t === 'z' && !cell.f) continue;
      const { r, c } = XLSX.utils.decode_cell(a);
      if (r < 0 || c < 0) continue;
      const value = cell.v == null && cell.f ? '=' + cell.f : (cell.w ?? XLSX.utils.format_cell(cell));
      add(s, r, c, String(value ?? ''), cell);
    }
    for (const m of ws['!merges'] || []) {
      const {s:start, e:end} = m;
      if (start.r < 0 || start.c < 0 || end.r < start.r || end.c < start.c) continue;
      merged += (end.r - start.r + 1) * (end.c - start.c + 1);
      if (end.c >= COLS || end.r >= ROWS || merged > LIMIT) throw tooBig();
      s.rows = Math.max(s.rows, end.r + 1);
      s.cols = Math.max(s.cols, end.c + 1);
      for (let r = start.r; r <= end.r; r++)
        for (let c = start.c; c <= end.c; c++) s.merges.set(key(r,c), m);
    }
  }
  if (!book.length) throw new Error('未找到可以显示的工作表。');
  return book;
}

function element(parent, tag, cls, text) {
  const el = document.createElement(tag);
  el.className = cls;
  if (text != null) el.textContent = text;
  parent.appendChild(el);
  return el;
}

function offsets(n, size, scale) {
  const values = new Int32Array(n + 1);
  for (let i = 0; i < n; i++) values[i + 1] = values[i] + Math.round(size(i) * scale);
  // Blink caps scrollable CSS dimensions. Keep the last row reachable at high zoom.
  const max = 30000000;
  if (values[n] > max) {
    const ratio = max / values[n];
    for (let i = 1; i <= n; i++) values[i] = Math.round(values[i] * ratio);
  }
  return values;
}

function indexAt(axis, pos) {
  let a = 0, b = axis.length - 1;
  while (a + 1 < b) {
    const mid = (a + b) >> 1;
    if (axis[mid] <= pos) a = mid;
    else b = mid;
  }
  return a;
}

// Selection, search and copy use the same visible cell model. Some workbooks
// retain values underneath merged cells even though those values cannot be seen.
function visible(s, r, c) {
  const m = s.merges.get(key(r,c));
  return !s.rowSizes?.[r]?.hidden && !s.colSizes?.[c]?.hidden && (!m || (m.s.r === r && m.s.c === c));
}

function selection(s, from, to = from) {
  const a = s.merges.get(key(from.r, from.c)), b = s.merges.get(key(to.r, to.c));
  const anchor = a?.s || from, focus = b?.s || to;
  const r0 = Math.min(anchor.r, focus.r), c0 = Math.min(anchor.c, focus.c);
  const r1 = Math.max(a?.e.r ?? anchor.r, b?.e.r ?? focus.r);
  const c1 = Math.max(a?.e.c ?? anchor.c, b?.e.c ?? focus.c);
  return {anchor, focus, r0, c0, r1, c1, multi:anchor.r !== focus.r || anchor.c !== focus.c,
    area:(r1 - r0 + 1) * (c1 - c0 + 1)};
}

function summary(s, range) {
  const {r0,c0,r1,c1,area} = range;
  let count = 0, numbers = 0, sum = 0, correction = 0;
  function include(cell, r, c) {
    if (!cell || !visible(s,r,c)) return;
    if (cell.text || cell.number !== undefined) count++;
    if (cell.number !== undefined) {
      numbers++;
      const next = cell.number - correction, total = sum + next;
      correction = (total - sum) - next;
      sum = total;
    }
  }
  // Never walk a sparse rectangle containing billions of empty grid positions.
  if (area > s.data.size) {
    for (const [id, cell] of s.data) {
      const r = Math.floor(id / COLS), c = id % COLS;
      if (r >= r0 && r <= r1 && c >= c0 && c <= c1) include(cell, r, c);
    }
  } else {
    for (let r = r0; r <= r1; r++) {
      for (let c = c0; c <= c1; c++) include(s.data.get(key(r,c)), r, c);
    }
  }
  const format = n => Number.isFinite(n) ? String(Number(n.toPrecision(12))) : '超出范围';
  return '计数 ' + count.toLocaleString() + (numbers ? '　求和 ' + format(sum) + '　平均值 ' + format(sum / numbers) : '');
}

function clipboardText(s, range) {
  const {r0,c0,r1,c1,multi,area} = range;
  if (multi && area > 100000) return null;
  const rows = [];
  const maxLength = 8 * 1024 * 1024;
  let length = 0;
  for (let r = r0; r <= (multi ? r1 : r0); r++) {
    if (s.rowSizes?.[r]?.hidden) continue;
    const fields = [];
    for (let c = c0; c <= (multi ? c1 : c0); c++) {
      if (s.colSizes?.[c]?.hidden) continue;
      let text = visible(s,r,c) ? s.data.get(key(r,c))?.text || '' : '';
      if (length + text.length > maxLength) return null;
      if (multi && /["\t\n\r]/.test(text)) text = '"' + text.replaceAll('"','""') + '"';
      if ((length += text.length + 1) > maxLength) return null;
      fields.push(text);
    }
    rows.push(fields.join('\t'));
  }
  return rows.join('\r\n');
}

export async function mountGrid(container, bytes, ext) {
  const book = parseBook(bytes, ext.toLowerCase());
  const root = element(container, 'div', 'grid-view');
  const bar = element(root, 'div', 'gv-bar');
  const address = element(bar, 'input', 'gv-address');
  address.title = '定位单元格或区域，例如 B3 或 A1:C5，按回车确认  Ctrl+G';
  address.setAttribute('aria-label', '定位单元格或区域');
  address.autocomplete = 'off';
  address.spellcheck = false;
  address.maxLength = 32;
  address.placeholder = '定位单元格';
  element(bar, 'span', 'gv-fx', 'ƒx').setAttribute('aria-hidden', 'true');
  const value = element(bar, 'div', 'gv-value', '');
  const mode = element(bar, 'span', 'gv-mode', '只读预览');
  mode.title = '拖选区域或按 Shift + 方向键扩选，按 Ctrl+C 复制显示值。公式使用文件中已保存的结果。';
  const scroller = element(root, 'div', 'gv-scroll');
  scroller.tabIndex = 0;
  scroller.setAttribute('role', 'grid');
  scroller.setAttribute('aria-readonly', 'true');
  scroller.setAttribute('aria-multiselectable', 'true');
  const plane = element(scroller, 'div', 'gv-plane');
  const body = element(plane, 'div', 'gv-body');
  const outline = element(plane, 'div', 'gv-range');
  const head = element(plane, 'div', 'gv-head');
  const side = element(plane, 'div', 'gv-side');
  const footer = element(root, 'div', 'gv-footer');
  const tabs = element(footer, 'div', 'gv-tabs');
  const status = element(footer, 'span', 'gv-status');
  status.setAttribute('role','status');
  let sheet, scale = 1, x, y, left, top, pending = 0, lastRange = '';
  let drag, frame = 0, statsTimer = 0, addressText = '';
  let paintedSelection, cells = [], axes = [];
  let query = '', matches = [], active = -1;

  for (const s of book) {
    s.tab = element(tabs, 'button', 'gv-tab', s.name);
    s.tab.type = 'button';
    s.tab.title = s.name;
    s.tab.addEventListener('click', () => { show(s); scroller.focus(); });
  }
  tabs.addEventListener('wheel', e => {
    if (e.ctrlKey || e.shiftKey || !e.deltaY || tabs.scrollWidth <= tabs.clientWidth) return;
    e.preventDefault();
    tabs.scrollLeft += e.deltaY;
  }, {passive:false});

  function layout() {
    top = Math.max(24, Math.round(29 * scale));
    left = Math.max(48, Math.round((sheet.rows > 9999 ? 68 : 50) * scale));
    root.style.setProperty('--gv-font', clamp(13.5 * scale, 8, 64) + 'px');
    root.style.setProperty('--gv-top', top + 'px');
    root.style.setProperty('--gv-left', left + 'px');
    root.style.setProperty('--gv-pad', Math.max(2, 11 * scale) + 'px');
    x = offsets(Math.max(sheet.cols, 32), i => {
      const col = sheet.colSizes?.[i];
      return col?.hidden ? 0 : clamp(Math.max((col?.wpx || 0) * 1.22, sheet.widths[i] || 0, 116), 80, 480);
    }, scale);
    y = offsets(Math.max(sheet.rows, 80), i => {
      const row = sheet.rowSizes?.[i];
      return row?.hidden ? 0 : clamp((row?.hpt || 0) * 4 / 3, 34, 112);
    }, scale);
    plane.style.width = (x.at(-1) + left) + 'px';
    plane.style.height = (y.at(-1) + top) + 'px';
    scroller.setAttribute('aria-rowcount', y.length - 1);
    scroller.setAttribute('aria-colcount', x.length - 1);
  }

  function box(parent, cls, text, l, t, w, h) {
    const el = element(parent, 'div', cls, text);
    el.style.cssText = 'left:' + l + 'px;top:' + t + 'px;width:' + w + 'px;height:' + h + 'px';
    return el;
  }

  function paintSelection() {
    const sel = sheet.selected;
    if (paintedSelection === sel) return;
    paintedSelection = sel;
    outline.hidden = !sel?.multi;
    if (sel?.multi) {
      const {r0,c0,r1,c1} = sel;
      Object.assign(outline.style, {
        left:left + x[c0] + 'px', top:top + y[r0] + 'px',
        width:x[c1+1] - x[c0] + 'px', height:y[r1+1] - y[r0] + 'px'
      });
    }
    for (const {el,r,c} of cells) {
      const active = sel?.anchor.r === r && sel.anchor.c === c;
      const inside = !!sel && r >= sel.r0 && r <= sel.r1 && c >= sel.c0 && c <= sel.c1;
      el.classList.toggle('gv-selected',active);
      el.setAttribute('aria-selected',inside);
    }
    for (const {el,i,row} of axes) {
      el.classList.toggle('gv-on', !!sel && (row ? i >= sel.r0 && i <= sel.r1 : i >= sel.c0 && i <= sel.c1));
    }
  }

  function paint(force = false) {
    const sx = scroller.scrollLeft, sy = scroller.scrollTop;
    const c0 = indexAt(x, sx), r0 = indexAt(y, sy);
    const c1 = indexAt(x, sx + scroller.clientWidth), r1 = indexAt(y, sy + scroller.clientHeight);
    const range = [c0,c1,r0,r1].join(',');
    if (range === lastRange && !force) return paintSelection();
    lastRange = range;
    paintedSelection = undefined;
    cells = [];
    axes = [];
    body.replaceChildren();
    side.replaceChildren();
    head.replaceChildren();
    element(head, 'div', 'gv-corner');
    const visibleCols = [];
    for (let c = c0; c <= c1; c++) {
      const w = x[c+1] - x[c];
      if (!w) continue;
      visibleCols.push(c);
      const el = box(head, 'gv-axis', XLSX.utils.encode_col(c), left + x[c], 0, w, top);
      axes.push({el,i:c,row:false});
    }
    const drawn = new Set();
    for (let r = r0; r <= r1; r++) {
      const h = y[r+1] - y[r];
      if (!h) continue;
      const axis = box(side, 'gv-axis', r + 1, 0, y[r], left, h);
      axes.push({el:axis,i:r,row:true});
      for (const c of visibleCols) {
        const m = sheet.merges.get(key(r,c));
        if (m && drawn.has(m)) continue;
        if (m) drawn.add(m);
        const row = m?.s.r ?? r, col = m?.s.c ?? c;
        const cell = visible(sheet,row,col) ? sheet.data.get(key(row, col)) : null;
        const hit = query && cell?.text.toLowerCase().includes(query);
        const w = x[(m?.e.c ?? c) + 1] - x[col];
        const height = y[(m?.e.r ?? r) + 1] - y[row];
        const cls = 'gv-cell' + (hit ? ' gv-match' : '') +
          (m ? ' gv-merged' : cell?.number !== undefined ? ' gv-number' : '');
        const el = box(body, cls, null, x[col] + left, y[row] + top, w, height);
        el.setAttribute('role', 'gridcell');
        cells.push({el,r:row,c:col});
        el.dataset.r = row;
        el.dataset.c = col;
        if (cell?.text) {
          element(el, 'span', '', cell.text.slice(0, 4096));
          el.title = cell.text.slice(0, 1024);
        }
        if (cell?.bg && !hit) {
          const rgb = parseInt(cell.bg,16);
          el.style.backgroundColor = '#' + cell.bg;
          if ((rgb >> 16) * .299 + ((rgb >> 8) & 255) * .587 + (rgb & 255) * .114 < 146) {
            el.style.color = 'white';
            el.style.fontWeight = '600';
          }
        }
      }
    }
    paintSelection();
  }

  function setStatus(text) {
    status.textContent = status.title = text;
  }

  function updateBar() {
    const sel = sheet.selected;
    const p = sel?.anchor;
    addressText = sel?.multi ? addr(sel.r0,sel.c0) + ':' + addr(sel.r1,sel.c1) : p ? addr(p.r,p.c) : '';
    address.value = addressText;
    address.removeAttribute('aria-invalid');
    const cell = p && visible(sheet,p.r,p.c) ? sheet.data.get(key(p.r,p.c)) : null;
    value.textContent = cell?.formula || cell?.text || '';
    value.scrollLeft = 0;
    value.scrollTop = 0;
    value.title = cell?.formula ? '已保存的值：' + cell.text.slice(0,1024) : value.textContent.slice(0,1024);
    clearTimeout(statsTimer);
    if (!sel?.multi) {
      setStatus(sheet.rows ? sheet.rows.toLocaleString() + ' 行 × ' + sheet.cols.toLocaleString() + ' 列' : '空白工作表');
    } else if (Math.min(sel.area,sheet.data.size) > 20000) {
      setStatus('正在统计选区…');
      statsTimer = setTimeout(() => setStatus(summary(sheet,sel)), 100);
    } else setStatus(summary(sheet,sel));
  }

  function show(s) {
    if (sheet === s) return;
    stopDrag();
    if (sheet) {
      sheet.top = scroller.scrollTop;
      sheet.left = scroller.scrollLeft;
      sheet.tab.classList.remove('gv-current');
    }
    sheet = s;
    s.tab.classList.add('gv-current');
    s.tab.scrollIntoView({block:'nearest', inline:'nearest'});
    scroller.setAttribute('aria-label', s.name);
    layout();
    if (!s.selected && x.at(-1) && y.at(-1)) {
      s.selected = selection(s, {r:indexAt(y,0), c:indexAt(x,0)});
    }
    scroller.scrollTo(s.left, s.top);
    updateBar();
    paint(true);
  }

  function reveal(start, end, pos, available) {
    if (start < pos || end - start > available) return start;
    return end > pos + available ? end - available : pos;
  }

  function revealCell({r,c}) {
    const m = sheet.merges.get(key(r,c));
    scroller.scrollLeft = reveal(x[m?.s.c ?? c], x[(m?.e.c ?? c) + 1], scroller.scrollLeft, scroller.clientWidth - left);
    scroller.scrollTop = reveal(y[m?.s.r ?? r], y[(m?.e.r ?? r) + 1], scroller.scrollTop, scroller.clientHeight - top);
  }

  function select(r,c,scroll,anchor,force = false) {
    sheet.selected = selection(sheet,anchor || {r,c},{r,c});
    updateBar();
    if (scroll) revealCell({r,c});
    paint(force);
  }

  function locate(text) {
    const points = text.trim().toUpperCase().split(/\s*:\s*/);
    if (points.length > 2 || !points.every(p => /^\$?[A-Z]{1,3}\$?[1-9]\d{0,5}$/.test(p))) return false;
    const targets = points.map(p => XLSX.utils.decode_cell(p.replaceAll('$','')));
    if (targets.some(({r,c}) => r >= y.length-1 || c >= x.length-1 || y[r] === y[r+1] || x[c] === x[c+1])) return false;
    const {r,c} = targets.at(-1);
    select(r,c,true,targets[0]);
    scroller.focus({preventScroll:true});
    return true;
  }
  address.addEventListener('focus', () => address.select());
  address.addEventListener('blur', () => {
    address.value = addressText;
    if (address.hasAttribute('aria-invalid')) updateBar();
  });
  address.addEventListener('keydown', e => {
    if (e.isComposing || !['Escape','Enter'].includes(e.key)) return;
    e.preventDefault();
    e.stopPropagation();
    if (e.key === 'Escape') scroller.focus({preventScroll:true});
    else if (!locate(address.value)) {
      clearTimeout(statsTimer);
      address.setAttribute('aria-invalid','true');
      setStatus('请输入可见地址，如 B3 或 A1:C5，范围至 ' + addr(y.length-2, x.length-2));
      address.select();
    }
  });
  root.addEventListener('keydown', e => {
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'g' && !e.isComposing) {
      e.preventDefault();
      address.focus();
      address.select();
    }
  });

  function stopDrag() {
    if (drag && scroller.hasPointerCapture(drag.id)) scroller.releasePointerCapture(drag.id);
    drag = null;
    cancelAnimationFrame(frame);
    frame = 0;
  }

  function track() {
    frame = 0;
    if (!drag || !scroller.clientWidth) return stopDrag();
    const rect = scroller.getBoundingClientRect();
    const dx = drag.x - rect.left - left, dy = drag.y - rect.top - top;
    const w = scroller.clientWidth - left, h = scroller.clientHeight - top;
    const sx = scroller.scrollLeft, sy = scroller.scrollTop;
    scroller.scrollBy(clamp(dx - clamp(dx,0,w),-80,80),clamp(dy - clamp(dy,0,h),-64,64));
    const c = indexAt(x,clamp(scroller.scrollLeft + clamp(dx,0,w-1),0,x.at(-1)-1));
    const r = indexAt(y,clamp(scroller.scrollTop + clamp(dy,0,h-1),0,y.at(-1)-1));
    const point = sheet.merges.get(key(r,c))?.s ?? {r,c};
    if (point.r !== sheet.selected.focus.r || point.c !== sheet.selected.focus.c) {
      select(r,c,false,sheet.selected.anchor);
    }
    if (sx !== scroller.scrollLeft || sy !== scroller.scrollTop) frame = requestAnimationFrame(track);
  }
  function pick(el,extend) {
    scroller.focus({preventScroll:true});
    select(+el.dataset.r, +el.dataset.c, false, extend && sheet.selected?.anchor);
  }
  body.addEventListener('pointerdown', e => {
    const el = e.target.closest('.gv-cell');
    if (!el || e.button !== 0 || !e.isPrimary || e.pointerType === 'touch') return;
    e.preventDefault();
    document.getSelection()?.removeAllRanges();
    pick(el,e.shiftKey);
    drag = {id:e.pointerId, x:e.clientX, y:e.clientY};
    scroller.setPointerCapture(e.pointerId);
  });
  scroller.addEventListener('pointermove', e => {
    if (drag?.id !== e.pointerId) return;
    drag.x = e.clientX;
    drag.y = e.clientY;
    if (!frame) frame = requestAnimationFrame(track);
  });
  scroller.addEventListener('pointerup', e => {
    if (drag?.id !== e.pointerId) return;
    if (frame) { cancelAnimationFrame(frame); track(); }
    stopDrag();
  });
  scroller.addEventListener('lostpointercapture', stopDrag);
  scroller.addEventListener('pointercancel', stopDrag);
  body.addEventListener('click', e => {
    const el = e.target.closest('.gv-cell');
    if (el && (!e.detail || e.pointerType === 'touch')) pick(el,e.shiftKey);
  });
  scroller.addEventListener('keydown', e => {
    if (e.altKey || e.isComposing || !sheet.selected) return;
    const ctrl = e.ctrlKey || e.metaKey, {anchor,focus} = sheet.selected;
    let {r,c} = focus;
    if (ctrl && e.key.toLowerCase() === 'a') {
      e.preventDefault();
      if (y[sheet.rows] && x[sheet.cols]) {
        select(indexAt(y,y[sheet.rows]-1),indexAt(x,x[sheet.cols]-1),false,{r:indexAt(y,0),c:indexAt(x,0)});
      }
      return;
    }
    if (e.key === 'Escape' && sheet.selected.multi) {
      e.preventDefault();
      select(anchor.r,anchor.c,true);
      return;
    }
    if (e.key === 'Home' || e.key === 'End') {
      c = indexAt(x,e.key === 'Home' ? 0 : Math.max(0,x[sheet.cols]-1));
      if (ctrl) r = indexAt(y,e.key === 'Home' ? 0 : Math.max(0,y[sheet.rows]-1));
    } else if (!ctrl && ['ArrowDown','ArrowUp','ArrowLeft','ArrowRight','Enter'].includes(e.key)) {
      const m = sheet.merges.get(key(r,c));
      const dr = e.key === 'Enter' ? (e.shiftKey ? -1 : 1) : e.key === 'ArrowDown' ? 1 : e.key === 'ArrowUp' ? -1 : 0;
      const dc = e.key === 'ArrowRight' ? 1 : e.key === 'ArrowLeft' ? -1 : 0;
      if (dr > 0 && m) r = m.e.r;
      if (dc > 0 && m) c = m.e.c;
      e.preventDefault();
      do { r += dr; c += dc; }
      while (r >= 0 && c >= 0 && r < y.length-1 && c < x.length-1 && (y[r] === y[r+1] || x[c] === x[c+1]));
      if (r < 0 || c < 0 || r >= y.length-1 || c >= x.length-1) return;
    } else return;
    e.preventDefault();
    select(r,c,true,e.shiftKey && e.key !== 'Enter' && anchor);
  });
  scroller.addEventListener('copy', e => {
    if (!sheet.selected || !e.clipboardData) return;
    e.preventDefault();
    const text = clipboardText(sheet,sheet.selected);
    if (text === null) {
      clearTimeout(statsTimer);
      setStatus('复制范围过大，请分批复制（最多 10 万格、约 800 万字符）');
    } else e.clipboardData.setData('text/plain', text);
  });
  function schedule() {
    if (!pending) pending = requestAnimationFrame(() => { pending = 0; paint(); });
  }
  scroller.addEventListener('scroll', schedule, {passive:true});
  const observer = new ResizeObserver(schedule);
  observer.observe(scroller);
  show(book[0]);

  return {
    zoom(percent) {
      const sx = scroller.scrollLeft / (x.at(-1) || 1), sy = scroller.scrollTop / (y.at(-1) || 1);
      const focus = sheet.selected?.focus;
      const keep = focus && x[focus.c] >= scroller.scrollLeft && y[focus.r] >= scroller.scrollTop
        && x[focus.c] < scroller.scrollLeft + scroller.clientWidth - left
        && y[focus.r] < scroller.scrollTop + scroller.clientHeight - top;
      scale = clamp(Number(percent) / 100 || 1, .25, 5);
      layout();
      scroller.scrollTo(sx * x.at(-1), sy * y.at(-1));
      if (keep) revealCell(focus);
      paint(true);
    },
    find(text, direction = 0) {
      const q = String(text || '').toLowerCase();
      const changed = q !== query;
      const stride = COLS * ROWS;
      if (changed) {
        query = q;
        matches = [];
        if (q) for (const [index,s] of book.entries()) {
          for (const [id, cell] of s.data) {
            if (!cell.text.toLowerCase().includes(q)) continue;
            if (visible(s,Math.floor(id / COLS),id % COLS)) matches.push(index * stride + id);
          }
        }
        matches.sort((a,b) => a-b);
        active = direction < 0 ? matches.length - 1 : 0;
      } else if (matches.length) active = direction ? (active + direction + matches.length) % matches.length : 0;
      if (matches.length) {
        const match = matches[active], id = match % stride;
        show(book[Math.floor(match / stride)]);
        select(Math.floor(id / COLS), id % COLS, true, null, changed);
      } else paint(true);
      return { current: matches.length ? active + 1 : 0, total: matches.length };
    },
    dispose() {
      stopDrag();
      clearTimeout(statsTimer);
      observer.disconnect();
      cancelAnimationFrame(pending);
      root.remove();
    }
  };
}
