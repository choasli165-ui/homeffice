import * as XLSX from '@e965/xlsx';
import Papa from 'papaparse';

const COLS = 16384, ROWS = 200000, LIMIT = 500000;
const key = (r, c) => r * COLS + c;
const clamp = (v, lo, hi) => Math.max(lo, Math.min(hi, v));
const addr = (r, c) => XLSX.utils.encode_col(c) + (r + 1);
const tooBig = () => new Error('表格超出预览范围。请将大表拆分后打开，单个文件限 32 MB、50 万个单元格，每张表限 20 万行。');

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
    if (++count > LIMIT || r >= ROWS || c >= COLS || (chars += text.length) > 32000000) throw tooBig();
    s.rows = Math.max(s.rows, r + 1);
    s.cols = Math.max(s.cols, c + 1);
    const bg = cell?.s?.patternType === 'solid' && cell.s.fgColor?.rgb;
    const numeric = cell ? cell.t === 'n' : /^[-+]?\d+(\.\d+)?%?$/.test(text);
    s.data.set(key(r, c), { text, numeric, bg: /^[\da-f]{6}$/i.test(bg) ? bg : '' });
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
        if (data.length > COLS || r > ROWS) throw tooBig();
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

export async function mountGrid(container, bytes, ext) {
  const book = parseBook(bytes, ext.toLowerCase());
  const root = element(container, 'div', 'grid-view');
  const bar = element(root, 'div', 'gv-bar');
  const address = element(bar, 'span', 'gv-address', '—');
  const value = element(bar, 'div', 'gv-value', '');
  const scroller = element(root, 'div', 'gv-scroll');
  scroller.tabIndex = 0;
  scroller.setAttribute('role', 'grid');
  const plane = element(scroller, 'div', 'gv-plane');
  const body = element(plane, 'div', 'gv-body');
  const head = element(plane, 'div', 'gv-head');
  const side = element(plane, 'div', 'gv-side');
  const footer = element(root, 'div', 'gv-footer');
  const tabs = element(footer, 'div', 'gv-tabs');
  const status = element(footer, 'span', 'gv-status');
  let sheet, scale = 1, x, y, left, top, pending = 0, lastRange = '';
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

  function paint(force = false) {
    const sx = scroller.scrollLeft, sy = scroller.scrollTop;
    const c0 = indexAt(x, sx), r0 = indexAt(y, sy);
    const c1 = indexAt(x, sx + scroller.clientWidth), r1 = indexAt(y, sy + scroller.clientHeight);
    const range = [c0,c1,r0,r1].join(',');
    if (range === lastRange && !force) return;
    lastRange = range;
    const sel = sheet.selected;
    body.replaceChildren();
    side.replaceChildren();
    head.replaceChildren();
    element(head, 'div', 'gv-corner');
    const visibleCols = [];
    for (let c = c0; c <= c1; c++) {
      const w = x[c+1] - x[c];
      if (!w) continue;
      visibleCols.push(c);
      box(head, 'gv-axis' + (sel?.c === c ? ' gv-on' : ''), XLSX.utils.encode_col(c), left + x[c], 0, w, top);
    }
    const drawn = new Set();
    for (let r = r0; r <= r1; r++) {
      const h = y[r+1] - y[r];
      if (!h) continue;
      box(side, 'gv-axis' + (sel?.r === r ? ' gv-on' : ''), r + 1, 0, y[r], left, h);
      for (const c of visibleCols) {
        const m = sheet.merges.get(key(r,c));
        if (m && drawn.has(m)) continue;
        if (m) drawn.add(m);
        const row = m?.s.r ?? r, col = m?.s.c ?? c;
        const cell = sheet.data.get(key(row, col));
        const isSelected = row === sel?.r && col === sel?.c;
        const hit = query && cell?.text.toLowerCase().includes(query);
        const w = x[(m?.e.c ?? c) + 1] - x[col];
        const height = y[(m?.e.r ?? r) + 1] - y[row];
        const cls = 'gv-cell' + (isSelected ? ' gv-selected' : '') + (hit ? ' gv-match' : '') +
          (m ? ' gv-merged' : cell?.numeric ? ' gv-number' : '');
        const el = box(body, cls, null, x[col] + left, y[row] + top, w, height);
        el.setAttribute('role', 'gridcell');
        el.setAttribute('aria-selected', isSelected);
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
  }

  function updateBar() {
    const sel = sheet.selected;
    address.textContent = sel ? addr(sel.r, sel.c) : '—';
    value.textContent = sel ? sheet.data.get(key(sel.r, sel.c))?.text ?? '' : '';
    value.scrollLeft = 0;
    value.title = value.textContent.slice(0, 1024);
  }

  function show(s) {
    if (sheet === s) return;
    if (sheet) {
      sheet.top = scroller.scrollTop;
      sheet.left = scroller.scrollLeft;
      sheet.tab.classList.remove('gv-current');
    }
    sheet = s;
    s.tab.classList.add('gv-current');
    s.tab.scrollIntoView({block:'nearest', inline:'nearest'});
    scroller.setAttribute('aria-label', s.name);
    status.textContent = s.rows ? s.rows.toLocaleString() + ' 行 × ' + s.cols.toLocaleString() + ' 列' : '空白工作表';
    layout();
    scroller.scrollTo(s.left, s.top);
    updateBar();
    paint(true);
  }

  function reveal(start, end, pos, available) {
    if (start < pos || end - start > available) return start;
    return end > pos + available ? end - available : pos;
  }

  function select(r,c,scroll) {
    const m = sheet.merges.get(key(r,c));
    sheet.selected = m?.s ?? {r,c};
    updateBar();
    if (scroll) {
      scroller.scrollLeft = reveal(x[m?.s.c ?? c], x[(m?.e.c ?? c) + 1], scroller.scrollLeft, scroller.clientWidth - left);
      scroller.scrollTop = reveal(y[m?.s.r ?? r], y[(m?.e.r ?? r) + 1], scroller.scrollTop, scroller.clientHeight - top);
    }
    paint(true);
  }

  body.addEventListener('click', e => {
    const el = e.target.closest('.gv-cell');
    if (el) select(+el.dataset.r, +el.dataset.c, false);
  });
  scroller.addEventListener('keydown', e => {
    if (e.ctrlKey || e.metaKey || e.altKey || !['ArrowDown','ArrowUp','ArrowLeft','ArrowRight'].includes(e.key)) return;
    e.preventDefault();
    let {r,c} = sheet.selected || {r:indexAt(y,scroller.scrollTop), c:indexAt(x,scroller.scrollLeft)};
    if (sheet.selected) {
      const m = sheet.merges.get(key(r,c));
      const dr = e.key === 'ArrowDown' ? 1 : e.key === 'ArrowUp' ? -1 : 0;
      const dc = e.key === 'ArrowRight' ? 1 : e.key === 'ArrowLeft' ? -1 : 0;
      if (dr > 0 && m) r = m.e.r;
      if (dc > 0 && m) c = m.e.c;
      do { r += dr; c += dc; }
      while (r >= 0 && c >= 0 && r < y.length-1 && c < x.length-1 && (y[r] === y[r+1] || x[c] === x[c+1]));
      if (r < 0 || c < 0 || r >= y.length-1 || c >= x.length-1) return;
    }
    select(r,c,true);
  });
  scroller.addEventListener('copy', e => {
    if (!sheet.selected || !e.clipboardData || document.getSelection().toString()) return;
    e.clipboardData.setData('text/plain', value.textContent);
    e.preventDefault();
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
      const old = scale;
      scale = clamp(Number(percent) / 100 || 1, .25, 5);
      const sy = scroller.scrollTop / old, sx = scroller.scrollLeft / old;
      layout();
      scroller.scrollTo(sx * scale, sy * scale);
      paint(true);
    },
    find(text, direction = 0) {
      const q = String(text || '').toLowerCase();
      if (q !== query) {
        query = q;
        matches = [];
        if (q) for (const s of book) {
          const ids = [];
          for (const [id, cell] of s.data) {
            if (!cell.text.toLowerCase().includes(q)) continue;
            const r = Math.floor(id / COLS), c = id % COLS;
            if (s.rowSizes?.[r]?.hidden || s.colSizes?.[c]?.hidden) continue;
            ids.push(id);
          }
          ids.sort((a,b) => a-b);
          for (const id of ids) matches.push({s, id});
        }
        active = direction < 0 ? matches.length - 1 : 0;
      } else if (matches.length) active = direction ? (active + direction + matches.length) % matches.length : 0;
      if (matches.length) {
        const {s,id} = matches[active];
        show(s);
        select(Math.floor(id / COLS), id % COLS, true);
      } else paint(true);
      return { current: matches.length ? active + 1 : 0, total: matches.length };
    },
    dispose() {
      observer.disconnect();
      cancelAnimationFrame(pending);
      root.remove();
    }
  };
}
