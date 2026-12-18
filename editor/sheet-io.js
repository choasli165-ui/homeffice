/* Adapted from 轻页Office (MIT) for homeffice办公. */
/* 轻页 Office — 电子表格：文件读写、打印、图表、模板 */
(function () {
  'use strict';
  const { h } = QY;
  const F = window.QYFormula;
  const { newSheet, key, KEYC, HW, HH, DEF_W, DEF_H } = QY.sheetUtil;
  const LIMIT = 500000;
  const tooLarge = () => { throw new Error('表格数据或合并区域过大，请拆分后编辑。'); };
  const valid = (r, c) => Number.isInteger(r) && Number.isInteger(c) && r >= 0 && r < 1048576 && c >= 0 && c < KEYC;
  const area = (m) => (m.r2 - m.r1 + 1) * (m.c2 - m.c1 + 1);
  const chartArea = (m) => valid(m.r1,m.c1) && valid(m.r2,m.c2) &&
    m.r1 <= m.r2 && m.c1 <= m.c2 && m.c2 - m.c1 < 100 && area(m) <= 100000;
  const CHART_PREFIX = 'homeffice:chart:v1:';

  // ExcelJS eagerly materializes every cell in merged ranges. Validate the ranges
  // before handing the workbook to it, even if the compressed ZIP is very small.
  async function inspectXlsx(buf) {
    await QY.need('jszip');
    const zip = await window.JSZip.loadAsync(buf);
    const sheets = zip.file(/^xl\/worksheets\/sheet\d+\.xml$/i);
    if (sheets.length > 256) tooLarge();
    let merges = 0, cells = 0, merged = 0;
    const decode = (col,row) => {
      const r = Number(row)-1, c = F.colIndex(col);
      if (!valid(r,c)) tooLarge();
      return {r,c};
    };
    for (const entry of sheets) {
      const xml = await entry.async('string');
      for (const _ of xml.matchAll(/<(?:\w+:)?c(?=[\s/>])/g)) if (++cells > LIMIT) tooLarge();
      for (const [,tag] of xml.matchAll(/<(?:\w+:)?mergeCell\b([^>]*)>/g)) {
        const ref = /\bref\s*=\s*["']\$?([A-Z]{1,3})\$?(\d+):\$?([A-Z]{1,3})\$?(\d+)["']/i.exec(tag);
        if (!ref || ++merges > 5000) tooLarge();
        const a=decode(ref[1],ref[2]), b=decode(ref[3],ref[4]);
        merged += (Math.abs(a.r-b.r)+1)*(Math.abs(a.c-b.c)+1);
        if (merged > LIMIT) tooLarge();
      }
    }
    // Charts are portable PNGs, with their source range and local editing
    // options in the OOXML image description. Never evaluate embedded text.
    const charts = new Map();
    let count = 0;
    for (const entry of zip.file(/^xl\/drawings\/drawing\d+\.xml$/i)) {
      const xml = await entry.async('string');
      if (!xml.includes(CHART_PREFIX)) continue;
      const doc = new DOMParser().parseFromString(xml, 'application/xml');
      for (const node of doc.getElementsByTagNameNS('*','cNvPr')) {
        const desc=node.getAttribute('descr');
        if (!desc?.startsWith(CHART_PREFIX) || desc.length > 4096 || count >= 100) continue;
        try {
          const {sheet,type,r1,c1,r2,c2,x,y,w,h,title} = JSON.parse(desc.slice(CHART_PREFIX.length));
          if (typeof sheet !== 'string' || typeof type !== 'string' || !Object.hasOwn(TYPE_NAMES,type) ||
              !chartArea({r1,c1,r2,c2}) || ![x,y,w,h].every(Number.isFinite) ||
              x<0 || y<0 || x>33554432 || y>33554432 || w<220 || h<160 || w>1800 || h>1200 ||
              typeof title !== 'string' || title.length>512) continue;
          if (!charts.has(sheet)) charts.set(sheet,[]);
          charts.get(sheet).push({id:QY.uid(),type,r1,c1,r2,c2,x,y,w,h,title});
          count++;
        } catch { /* Ignore unrelated or damaged image descriptions. */ }
      }
    }
    return charts;
  }

  /* ---------------- CSV / 剪贴板文本 ---------------- */
  function parseDelimited(text, delim) {
    const rows = [];
    let fields = 0;
    let row = [], cur = '', q = false, i = 0;
    const n = text.length;
    while (i < n) {
      if (row.length >= KEYC || fields > LIMIT || rows.length > LIMIT) tooLarge();
      const ch = text[i];
      if (q) {
        if (ch === '"') { if (text[i + 1] === '"') { cur += '"'; i += 2; continue; } q = false; i++; continue; }
        cur += ch; i++; continue;
      }
      if (ch === '"' && cur === '') { q = true; i++; continue; }
      if (ch === delim) { row.push(cur); fields++; cur = ''; i++; continue; }
      if (ch === '\n' || ch === '\r') { if (ch === '\r' && text[i + 1] === '\n') i++; row.push(cur); fields++; rows.push(row); row = []; cur = ''; i++; continue; }
      cur += ch; i++;
    }
    if (cur !== '' || row.length) { if (row.length >= KEYC || fields >= LIMIT) tooLarge(); row.push(cur); rows.push(row); }
    return rows;
  }
  function sniffDelimiter(text) {
    const line = text.slice(0, 5000).split(/\r?\n/)[0] || '';
    const count = (d) => line.split(d).length - 1;
    const c = { ',': count(','), '\t': count('\t'), ';': count(';') };
    return Object.keys(c).sort((a, b) => c[b] - c[a])[0];
  }

  /* ---------------- 颜色 ---------------- */
  const THEME = ['FFFFFF', '000000', 'E7E6E6', '44546A', '4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47'];
  function tint(hex, t) {
    const ch = [0, 2, 4].map((i) => parseInt(hex.substr(i, 2), 16));
    const out = ch.map((v) => Math.round(t < 0 ? v * (1 + t) : v + (255 - v) * t));
    return out.map((v) => QY.clamp(v, 0, 255).toString(16).padStart(2, '0')).join('');
  }
  function xlColor(c) {
    if (!c) return null;
    if (c.argb && /^(?:[a-f\d]{2})?[a-f\d]{6}$/i.test(c.argb)) return '#' + String(c.argb).slice(-6).toLowerCase();
    if (c.theme != null && THEME[c.theme]) return '#' + (c.tint ? tint(THEME[c.theme], c.tint) : THEME[c.theme]).toLowerCase();
    return null;
  }
  const toArgb = (css) => 'FF' + String(css).replace('#', '').toUpperCase().padStart(6, '0').slice(0, 6);

  const XLFN = /\b(IFS|XLOOKUP|CONCAT|TEXTJOIN|MAXIFS|MINIFS|SWITCH|IFNA|XOR|DAYS|STDEV\.S|STDEV\.P|VAR\.S|VAR\.P|MODE\.SNGL|RANK\.EQ|CEILING\.MATH|FLOOR\.MATH)\(/g;
  const addXlfn = (f) => f.split('"').map((part, i) => (i % 2 ? part : part.replace(XLFN, '_xlfn.$1('))).join('"');
  const stripXlfn = (f) => String(f).replace(/_xlfn\.|_xlws\.|_xludf\./g, '');

  class SheetIO {
    constructor(app) { this.app = app; }

    async load(file) {
      const ext = QY.extOf(file.name);
      if (ext === 'csv' || ext === 'tsv' || ext === 'txt') {
        const text = (await QY.readText(file)).replace(/^\ufeff/, '');
        this.fromRows(parseDelimited(text, ext === 'tsv' ? '\t' : sniffDelimiter(text)), QY.baseName(file.name).slice(0, 31) || 'Sheet1');
      } else if (['xlsx','xlsm','xltx','xltm'].includes(ext)) {
        const buf = await file.arrayBuffer(), charts = await inspectXlsx(buf);
        await QY.need('exceljs');
        try { await this.fromExcelJS(buf); }
        catch (e) { console.warn('ExcelJS 读取失败，改用兼容解析', e); await QY.need('xlsx'); this.fromSheetJS(buf); }
        if (charts.size) {
          await QY.need('chart');
          for (const sheet of this.app.sheets) sheet.charts = charts.get(sheet.name) || [];
        }
      } else {
        await QY.need('xlsx');
        this.fromSheetJS(await file.arrayBuffer());
        if (ext === 'ods' || ext === 'ots')
          QY.toast('已导入工作表。请核对条件格式和数字显示，保存时将创建 XLSX 副本。');
      }
      if (!this.app.sheets.length) this.app.sheets = [newSheet('Sheet1')];
      if (this.app.sheets.length > 256) tooLarge();
      let cells = 0, merged = 0;
      for (const sheet of this.app.sheets) {
        cells += sheet.cells.size;
        if (cells > LIMIT || sheet.merges.length > 5000) tooLarge();
        for (const m of sheet.merges) {
          if (!valid(m.r1,m.c1) || !valid(m.r2,m.c2) || m.r1>m.r2 || m.c1>m.c2) tooLarge();
          merged += area(m);
          if (merged > LIMIT) tooLarge();
        }
      }
    }

    fromRows(rows, name) {
      const s = newSheet(name.replace(/[\\/?*[\]:]/g, '_').replace(/^'|'$/g,'').trim() || 'Sheet1');
      rows.forEach((row, r) => row.forEach((val, c) => {
        if (val === '') return;
        // Delimited files have no formula type. Keep expressions as text so
        // opening a CSV and saving a workbook cannot create executable formulas.
        const p = val.startsWith('=') ? {v:val} : F.parseInput(val);
        s.cells.set(key(r, c), p.fmt ? { v: p.v, s: { fmt: p.fmt } } : { v: p.v });
      }));
      this.app.sheets = [s];
    }

    async fromExcelJS(buf) {
      const wb = new window.ExcelJS.Workbook();
      await wb.xlsx.load(buf);
      const sheets = [];
      const styleCache = new Map();
      const convStyle = (cell) => {
        const st = {};
        const f = cell.font, fl = cell.fill, al = cell.alignment, bd = cell.border, nf = cell.numFmt;
        if (f) {
          if (f.bold) st.b = true; if (f.italic) st.i = true; if (f.underline && f.underline !== 'none') st.u = true; if (f.strike) st.s = true;
          if (Number.isFinite(f.size) && f.size !== 11) st.fs = QY.clamp(f.size,1,400);
          if (f.name && !/^(Calibri|等线|DengXian|Arial)$/i.test(f.name)) st.ff = f.name;
          const col = xlColor(f.color); if (col && col !== '#000000') st.color = col;
        }
        if (fl && fl.type === 'pattern' && fl.pattern === 'solid') { const c = xlColor(fl.fgColor); if (c) st.bg = c; }
        if (al) {
          if (al.horizontal === 'center' || al.horizontal === 'centerContinuous') st.al = 'center'; else if (al.horizontal === 'right') st.al = 'right'; else if (al.horizontal === 'left') st.al = 'left';
          if (al.vertical === 'top') st.va = 'top'; else if (al.vertical === 'middle') st.va = 'middle';
          if (al.wrapText) st.wrap = true;
        }
        if (bd) { const b = {}; for (const [k, side] of [['t', 'top'], ['r', 'right'], ['b', 'bottom'], ['l', 'left']]) if (bd[side] && bd[side].style) b[k] = xlColor(bd[side].color) || '#000000'; if (Object.keys(b).length) st.bd = b; }
        if (nf && !/^general$/i.test(nf)) st.fmt = nf;
        const keys = Object.keys(st);
        if (!keys.length) return undefined;
        const sig = JSON.stringify(st);
        let hit = styleCache.get(sig);
        if (!hit) { hit = st; styleCache.set(sig, st); }
        return hit;
      };
      const conv = (v) => {
        if (v == null) return null;
        if (v instanceof Date) return v.getTime() / 864e5 + 25569;
        if (typeof v === 'object') {
          if (v.richText) return v.richText.map((t) => t.text).join('');
          if (v.error) return { err: String(v.error) };
          if (v.text != null) return conv(v.text);
          if ('result' in v) return conv(v.result);
          return null;
        }
        return v;
      };
      wb.worksheets.forEach((ws) => {
        const s = newSheet(ws.name);
        ws.eachRow({ includeEmpty: false }, (row, rn) => {
          const r = rn - 1;
          if (row.hidden) s.rowH[r] = 0; else if (row.height) s.rowH[r] = Math.max(2, Math.round(row.height * 96 / 72));
          // Avoid constructing thousands of empty cells for sparse rows.
          row._cells.forEach((cell, i) => {
            if (cell.isMerged && cell.master !== cell) return;
            const c = i;
            if (!valid(r,c)) tooLarge();
            let st;
            try { st = convStyle(cell); } catch (e) { st = undefined; }
            const formula = cell.formula;
            if (formula) {
              const o = { f: stripXlfn(formula), s: st };
              const res = conv(cell.result);
              if (res !== null && res !== undefined) o.cv = res;
              s.cells.set(key(r, c), o);
            } else {
              const v = conv(cell.value);
              if (v != null && v !== '') s.cells.set(key(r, c), { v, s: st });
              else if (st && (st.bg || st.bd)) s.cells.set(key(r, c), { s: st });
            }
          });
        });
        const cc = ws.columnCount || 0;
        for (let c = 1; c <= cc; c++) { const col = ws.getColumn(c); if (col.hidden) s.colW[c - 1] = 0; else if (col.width) s.colW[c - 1] = Math.max(4, Math.round(col.width * 7 + 5)); }
        const merges = ws._merges ? Object.values(ws._merges).map((m) => m.model || m) : [];
        merges.forEach((m) => { if (m && m.top) s.merges.push({ r1: m.top - 1, c1: m.left - 1, r2: m.bottom - 1, c2: m.right - 1 }); });
        const view = ws.views && ws.views[0];
        if (view && view.state === 'frozen' && valid(view.ySplit||0,view.xSplit||0)
          && (view.ySplit||0) <= 200 && (view.xSplit||0) <= 50) s.frozen = { r: view.ySplit || 0, c: view.xSplit || 0 };
        sheets.push(s);
      });
      if (!sheets.length) throw new Error('工作簿里没有工作表');
      this.app.sheets = sheets;
    }

    fromSheetJS(buf) {
      const X = window.XLSX;
      const wb = X.read(buf, { type: 'array', cellFormula: true, cellNF: true, cellDates: false });
      const sheets = [];
      wb.SheetNames.forEach((name) => {
        const ws = wb.Sheets[name], s = newSheet(name);
        if (ws && ws['!ref']) {
          for (const addr of Object.keys(ws)) {
            if (!/^[A-Z]{1,3}[1-9]\d*$/.test(addr)) continue;
            const {r,c} = X.utils.decode_cell(addr);
            if (!valid(r,c)) tooLarge();
            const cell = ws[addr];
            if (!cell) continue;
            const st = cell.z && !/^general$/i.test(cell.z) ? { fmt: String(cell.z) } : undefined;
            const v = cell.t === 'e' ? { err: cell.w || '#N/A' } : cell.v;
            if (cell.f) { const o = { f: stripXlfn(cell.f), s: st }; if (v != null) o.cv = v; s.cells.set(key(r, c), o); }
            else if (v != null && v !== '') s.cells.set(key(r, c), { v, s: st });
          }
          (ws['!merges'] || []).forEach((m) => s.merges.push({ r1: m.s.r, c1: m.s.c, r2: m.e.r, c2: m.e.c }));
          (ws['!cols'] || []).forEach((col, i) => { if (col && col.wpx) s.colW[i] = Math.round(col.wpx); else if (col && col.wch) s.colW[i] = Math.round(col.wch * 7 + 5); });
        }
        sheets.push(s);
      });
      if (!sheets.length) throw new Error('工作簿里没有工作表');
      this.app.sheets = sheets;
    }

    async toXLSX() {
      await QY.need('exceljs');
      const app = this.app;
      const chartDescriptions = [];
      if (app.sheets.some((s) => s.charts.length)) await QY.need('chart','jszip');
      const wb = new window.ExcelJS.Workbook();
      wb.creator = 'homeffice办公'; wb.created = new Date();
      const OKERR = ['#N/A', '#REF!', '#NAME?', '#DIV/0!', '#NULL!', '#VALUE!', '#NUM!'];
      const styleOf = (st) => {
        const o = {};
        const font = {};
        if (st.b) font.bold = true; if (st.i) font.italic = true; if (st.u) font.underline = true; if (st.s) font.strike = true;
        if (st.fs) font.size = st.fs; if (st.ff) font.name = st.ff; if (st.color) font.color = { argb: toArgb(st.color) };
        if (Object.keys(font).length) o.font = Object.assign({ size: 11, name: 'Calibri' }, font);
        if (st.bg) o.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: toArgb(st.bg) } };
        if (st.al || st.va || st.wrap) o.alignment = { horizontal: st.al, vertical: st.va || 'bottom', wrapText: !!st.wrap };
        if (st.bd) { o.border = {}; for (const [k, side] of [['t', 'top'], ['r', 'right'], ['b', 'bottom'], ['l', 'left']]) if (st.bd[k]) o.border[side] = { style: 'thin', color: { argb: toArgb(st.bd[k]) } }; }
        if (st.fmt) o.numFmt = st.fmt;
        return o;
      };
      const cache = new WeakMap();
      app.sheets.forEach((s, si) => {
        const ws = wb.addWorksheet(s.name, s.frozen.r || s.frozen.c ? { views: [{ state: 'frozen', xSplit: s.frozen.c, ySplit: s.frozen.r }] } : undefined);
        for (const [k, cell] of s.cells) {
          const r = Math.floor(k / KEYC), c = k % KEYC;
          const xc = ws.getCell(r + 1, c + 1);
          if (cell.f != null) {
            let v = app.engine.cellValue(si, r, c);
            if (F.isErr(v)) v = { error: OKERR.includes(v.err) ? v.err : '#VALUE!' };
            xc.value = v == null ? { formula: addXlfn(cell.f) } : { formula: addXlfn(cell.f), result: v };
          } else if (cell.v != null) xc.value = F.isErr(cell.v) ? { error: OKERR.includes(cell.v.err) ? cell.v.err : '#VALUE!' } : cell.v;
          if (cell.s) { let o = cache.get(cell.s); if (!o) { o = styleOf(cell.s); cache.set(cell.s, o); } if (o.font) xc.font = o.font; if (o.fill) xc.fill = o.fill; if (o.alignment) xc.alignment = o.alignment; if (o.border) xc.border = o.border; if (o.numFmt) xc.numFmt = o.numFmt; }
        }
        for (const c in s.colW) { const col = ws.getColumn(+c + 1); if (s.colW[c] === 0) col.hidden = true; else col.width = Math.max(0.5, (s.colW[c] - 5) / 7); }
        for (const r in s.rowH) { const row = ws.getRow(+r + 1); if (s.rowH[r] === 0) row.hidden = true; else row.height = s.rowH[r] * 0.75; }
        s.merges.forEach((m) => { try { ws.mergeCells(m.r1 + 1, m.c1 + 1, m.r2 + 1, m.c2 + 1); } catch (e) { /* 重叠的合并区域跳过 */ } });
        if (s.filter) ws.autoFilter = { from: { row: s.filter.r1 + 1, column: s.filter.c1 + 1 }, to: { row: s.filter.r2 + 1, column: s.filter.c2 + 1 } };
        if (s.charts.length) {
          const position = (offset, sizes, defaultSize, max) => {
            for (let i=0; i<max; i++) {
              const size = sizes[i] ?? defaultSize;
              if (offset < size) return i + offset / size;
              offset -= size;
            }
            return max-1;
          };
          const descriptions=[];
          for (const ch of s.charts) {
            const col=position(ch.x,s.colW,DEF_W,KEYC), row=position(ch.y,s.rowH,DEF_H,1048576);
            const imageId = wb.addImage({base64:app.charts.png(ch,si),extension:'png'});
            ws.addImage(imageId,{tl:{col,row},ext:{width:ch.w,height:ch.h}});
            const {type,r1,c1,r2,c2,x,y,w,h,title} = ch;
            descriptions.push(CHART_PREFIX + JSON.stringify({sheet:s.name,type,r1,c1,r2,c2,x,y,w,h,title}));
          }
          chartDescriptions.push(descriptions);
        }
      });
      let buf = await wb.xlsx.writeBuffer();
      if (chartDescriptions.length) {
        const zip = await window.JSZip.loadAsync(buf);
        for (const [index, descriptions] of chartDescriptions.entries()) {
          const path = 'xl/drawings/drawing' + (index + 1) + '.xml';
          const xml = await zip.file(path).async('string');
          const doc = new DOMParser().parseFromString(xml,'application/xml');
          // ExcelJS adds editAs even for one-cell anchors. OOXML allows it
          // only on two-cell anchors; strict readers drop the entire drawing.
          for (const anchor of doc.getElementsByTagNameNS('*','oneCellAnchor')) anchor.removeAttribute('editAs');
          const nodes = doc.getElementsByTagNameNS('*','cNvPr');
          if (nodes.length !== descriptions.length) throw Error('图表保存失败，请另存文件并重试。');
          descriptions.forEach((text,i) => nodes[i].setAttribute('descr',text));
          zip.file(path,new XMLSerializer().serializeToString(doc));
        }
        buf=await zip.generateAsync({type:'arraybuffer',compression:'DEFLATE'});
      }
      return new Blob([buf], { type: QY.mime('xlsx') });
    }

    toCSV() {
      const app = this.app, b = app.bounds(app.sheet);
      if (b.rows*b.cols > 2000000) throw Error('表格过大，请拆分后再导出 CSV。');
      const lines = [];
      for (let r = 0; r < b.rows; r++) {
        const row = [];
        for (let c = 0; c < b.cols; c++) {
          const cell = app.getCell(r, c);
          let t = '';
          if (cell) {
            const v = cell.f != null ? app.value(r, c) : cell.v;
            t = typeof v === 'number' && !F.isDateFmt(cell.s && cell.s.fmt) ? F.formatValue(v, '') : app.text(r, c);
            if (typeof v === 'string' && /^\s*[=+@'\-]/.test(t)) t="'"+t;
          }
          row.push(/[",\n\r]/.test(t) ? '"' + t.replace(/"/g, '""') + '"' : t);
        }
        lines.push(row.join(','));
      }
      return new Blob(['\ufeff' + lines.join('\r\n')], { type: 'text/csv;charset=utf-8' });
    }

    print() {
      const app = this.app, s = app.sheet, b = app.bounds(s);
      if (!b.rows) { QY.toast('当前工作表是空的'); return; }
      if (b.rows*b.cols > 200000 || b.rows > 5000) { QY.toast('表格过大，请拆分后打印，或另存为 XLSX。'); return; }
      const rows = b.rows;
      const tdCss = (st) => {
        let o = '';
        if (!st) return o;
        if (st.b) o += 'font-weight:700;'; if (st.i) o += 'font-style:italic;'; if (st.u) o += 'text-decoration:underline;';
        if (st.color) o += 'color:' + st.color + ';'; if (st.bg) o += 'background:' + st.bg + ';'; if (st.fs) o += 'font-size:' + st.fs + 'pt;';
        if (st.al) o += 'text-align:' + st.al + ';'; if (st.va) o += 'vertical-align:' + st.va + ';'; if (st.wrap) o += 'white-space:pre-wrap;';
        if (st.bd) for (const [k, side] of [['t', 'top'], ['r', 'right'], ['b', 'bottom'], ['l', 'left']]) if (st.bd[k]) o += 'border-' + side + ':1px solid ' + st.bd[k] + ';';
        return o;
      };
      let html = '<table><colgroup>';
      for (let c = 0; c < b.cols; c++) html += '<col style="width:' + (s.colW[c] != null ? s.colW[c] : DEF_W) + 'px">';
      html += '</colgroup>';
      const hasBorders = [...s.cells.values()].some((cell) => cell.s && cell.s.bd);
      for (let r = 0; r < rows; r++) {
        if (s.hidden.has(r) || s.rowH[r] === 0) continue;
        html += '<tr style="height:' + (s.rowH[r] != null ? s.rowH[r] : DEF_H) + 'px">';
        for (let c = 0; c < b.cols; c++) {
          const m = app.mergeAt(r, c);
          if (m && (m.r1 !== r || m.c1 !== c)) continue;
          const cell = app.getCell(r, c), v = cell ? (cell.f != null ? app.value(r, c) : cell.v) : null;
          const span = m ? ' rowspan="' + (m.r2 - m.r1 + 1) + '" colspan="' + (m.c2 - m.c1 + 1) + '"' : '';
          html += '<td' + span + ' style="' + (typeof v === 'number' ? 'text-align:right;' : '') + tdCss(cell && cell.s) + '">' + QY.esc(app.text(r, c)) + '</td>';
        }
        html += '</tr>';
      }
      html += '</table>';
      for (const chart of s.charts) {
        html+='<img style="display:block;max-width:100%;margin-top:12pt;break-inside:avoid" src="'+app.charts.png(chart,app.si)+'">';
      }
      const css = '@page{margin:12mm}body{margin:0;font:10pt "Microsoft YaHei","Segoe UI",sans-serif;color:#000}table{border-collapse:collapse;table-layout:fixed}td{padding:1px 4px;overflow:hidden;white-space:nowrap;vertical-align:bottom;' + (hasBorders ? '' : 'border:1px solid #bbb;') + '}h3{font-size:11pt;margin:0 0 6px}';
      QY.printHTML('<h3>' + QY.esc(QY.baseName(app.tab.title) + ' - ' + s.name) + '</h3>' + html, css);
    }
  }

  /* ---------------- 图表 ---------------- */
  const PALETTE = ['#2f6bff', '#1a9354', '#e0620d', '#8b5cf6', '#d6362b', '#0e9fb0', '#c2940a', '#64748b'];
  const TYPE_NAMES = { bar: '柱形图', line: '折线图', pie: '饼图', hbar: '条形图', area: '面积图', scatter: '散点图' };
  class Charts {
    constructor(app) { this.app = app; this.live = new Map(); }
    async add(type) {
      const app = this.app;
      app.commitEdit();
      const rg = app.region();
      if (!chartArea(rg)) return QY.toast('图表最多使用 100 列、10 万个单元格，请缩小选区。');
      if (app.sheets.reduce((n,s)=>n+s.charts.length,0)>=100) return QY.toast('每个工作簿最多插入 100 个图表。');
      let hasNum = false;
      for (let r = rg.r1; r <= rg.r2 && !hasNum; r++) for (let c = rg.c1; c <= rg.c2; c++) if (typeof app.value(r, c) === 'number') { hasNum = true; break; }
      if (!hasNum) { QY.toast('请先选中包含数字的数据区域（可带标题行和首列名称）'); return; }
      await QY.need('chart');
      app.checkpoint();
      const sc = app.scroller;
      app.sheet.charts.push({ id: QY.uid(), type, r1: rg.r1, c1: rg.c1, r2: rg.r2, c2: rg.c2, x: sc.scrollLeft + Math.max(40, sc.clientWidth / 2 - 240), y: sc.scrollTop + 60, w: 480, h: 300, title: '' });
      app.tab.setDirty();
      this.sync();
    }
    data(ch,si=this.app.si) {
      const app = this.app, sheet = app.sheets[si];
      const val = (r, c) => app.value(r, c, si);
      const txt = (r, c) => F.formatValue(val(r,c),sheet.cells.get(key(r,c))?.s?.fmt);
      let headRow = true, labelCol = true;
      for (let c = ch.c1 + 1; c <= ch.c2; c++) if (typeof val(ch.r1, c) === 'number') headRow = false;
      for (let r = ch.r1 + 1; r <= ch.r2; r++) if (typeof val(r, ch.c1) === 'number') labelCol = false;
      if (ch.c1 === ch.c2) { labelCol = false; headRow = typeof val(ch.r1, ch.c1) !== 'number'; }
      if (ch.type === 'scatter') labelCol = false;
      const rs = ch.r1 + (headRow ? 1 : 0), cs = ch.c1 + (labelCol ? 1 : 0);
      const labels = [];
      for (let r = rs; r <= ch.r2; r++) { if (sheet.hidden.has(r)) continue; labels.push(labelCol ? txt(r, ch.c1) : String(r - rs + 1)); }
      const series = [];
      const first = ch.type === 'scatter' && ch.c2 > ch.c1 ? cs + 1 : cs;
      for (let c = first; c <= ch.c2; c++) {
        const pts = [];
        for (let r = rs; r <= ch.r2; r++) { if (sheet.hidden.has(r)) continue; const v = val(r, c); const y = typeof v === 'number' ? v : null; pts.push(ch.type === 'scatter' ? { x: typeof val(r, cs) === 'number' ? val(r, cs) : pts.length + 1, y } : y); }
        series.push({ name: headRow ? txt(ch.r1, c) || '系列 ' + (c - first + 1) : '系列 ' + (c - first + 1), pts });
      }
      return { labels, series, si };
    }
    png(ch,si) {
      const canvas = document.createElement('canvas');
      canvas.width = ch.w; canvas.height = ch.h;
      const cfg = this.config(ch,si);
      Object.assign(cfg.options,{responsive:false,devicePixelRatio:1});
      const chart = new window.Chart(canvas,cfg);
      try {
        const ctx=canvas.getContext('2d');
        ctx.globalCompositeOperation='destination-over';
        ctx.fillStyle='#fff'; ctx.fillRect(0,0,canvas.width,canvas.height);
        return canvas.toDataURL('image/png');
      } finally { chart.destroy(); }
    }
    config(ch,si) {
      const d = this.data(ch,si);
      const pie = ch.type === 'pie';
      const type = { bar: 'bar', hbar: 'bar', line: 'line', area: 'line', pie: 'pie', scatter: 'scatter' }[ch.type];
      const datasets = (pie ? d.series.slice(0, 1) : d.series).map((s, i) => ({
        label: s.name, data: s.pts,
        backgroundColor: pie ? d.labels.map((_, k) => PALETTE[k % PALETTE.length]) : ch.type === 'area' ? PALETTE[i % PALETTE.length] + '33' : PALETTE[i % PALETTE.length],
        borderColor: pie ? '#fff' : PALETTE[i % PALETTE.length], borderWidth: pie ? 2 : ch.type === 'line' || ch.type === 'area' ? 2 : 0,
        fill: ch.type === 'area', tension: 0.25, pointRadius: ch.type === 'scatter' ? 4 : 2.5, borderRadius: type === 'bar' ? 3 : 0,
      }));
      return {
        type, data: { labels: d.labels, datasets },
        options: {
          responsive: true, maintainAspectRatio: false, animation: false, indexAxis: ch.type === 'hbar' ? 'y' : 'x',
          plugins: { legend: { display: pie || datasets.length > 1, position: pie ? 'right' : 'top', labels: { boxWidth: 12, color: '#333' } }, title: { display: !!ch.title, text: ch.title, color: '#111', font: { size: 14 } } },
          scales: pie ? {} : { x: { ticks: { color: '#444' }, grid: { color: ch.type === 'hbar' || ch.type === 'scatter' ? '#e6e6e6' : 'transparent' } }, y: { ticks: { color: '#444' }, grid: { color: ch.type === 'hbar' ? 'transparent' : '#e6e6e6' }, beginAtZero: ch.type !== 'scatter' && ch.type !== 'line' } },
        },
      };
    }
    async sync() {
      const app = this.app, charts = app.sheet.charts;
      if (charts.length && !window.Chart) { await QY.need('chart'); }
      if (charts!==app.sheet.charts || !app.chartLayer.isConnected) return;
      const ids = new Set(charts.map((c) => c.id));
      for (const [id, live] of this.live) if (!ids.has(id)) { live.chart.destroy(); live.el.remove(); this.live.delete(id); }
      charts.forEach((ch) => {
        let live = this.live.get(ch.id);
        if (!live) { live = this.mount(ch); this.live.set(ch.id, live); }
        live.ch = ch;
        const el = live.el;
        el.style.left = HW + ch.x + 'px'; el.style.top = HH + ch.y + 'px'; el.style.width = ch.w + 'px'; el.style.height = ch.h + 'px';
        const cfg = this.config(ch);
        if (live.type !== ch.type) { live.chart.destroy(); live.chart = new window.Chart(live.canvas, cfg); live.type = ch.type; }
        else { live.chart.data = cfg.data; live.chart.options = cfg.options; live.chart.update(); }
        live.name.textContent = TYPE_NAMES[ch.type] + ' · ' + F.addr(ch.r1, ch.c1) + ':' + F.addr(ch.r2, ch.c2);
      });
    }
    mount(ch) {
      const app = this.app;
      const canvas = h('canvas');
      const name = h('span', { class: 'chart-name' });
      const live = { type: ch.type, canvas, name };
      const cur = () => app.sheet.charts.find((x) => x.id === live.ch.id);
      const edit = (fn) => { const c = cur(); if (!c) return; app.checkpoint(); fn(c); app.tab.setDirty(); this.sync(); };
      const head = h('div', { class: 'chart-head' }, name,
        h('button', { class: 'tab-x', title: '图表选项', onMousedown: (e) => e.stopPropagation(), onClick: (e) => QY.menu(e.currentTarget, [
          ...Object.keys(TYPE_NAMES).map((t) => ({ label: TYPE_NAMES[t], checked: live.ch.type === t, onClick: () => edit((c) => { c.type = t; }) })),
          { sep: true },
          { label: '设置标题…', onClick: async () => { const t = await QY.prompt('图表标题', '标题', live.ch.title); if (t != null) edit((c) => { c.title = t.slice(0,512); }); } },
          { label: '数据区域改为当前选区', onClick: () => { const rg = app.region(); if (!chartArea(rg)) return QY.toast('图表数据过多，请缩小选区。'); edit((c) => Object.assign(c,rg)); } },
          { label: '保存为图片 (PNG)', onClick: () => { const off = document.createElement('canvas'); off.width = canvas.width; off.height = canvas.height; const g = off.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, off.width, off.height); g.drawImage(canvas, 0, 0); off.toBlob((b) => QY.saveBlob(b, '图表.png')); } },
          { sep: true }, { label: '删除图表', danger: true, onClick: () => { app.checkpoint(); app.sheet.charts = app.sheet.charts.filter((x) => x.id !== live.ch.id); app.tab.setDirty(); this.sync(); } }]) }, QY.icon('more', 15)));
      const grip = h('div', { class: 'chart-grip', title: '拖动调整大小' });
      const el = h('div', { class: 'chart-box' }, head, h('div', { class: 'chart-body' }, canvas), grip);
      const dragger = (handle, apply) => handle.addEventListener('mousedown', (e) => {
        if (e.button !== 0 || e.target.closest('button')) return;
        e.preventDefault(); e.stopPropagation();
        const c = cur(); if (!c) return;
        app.checkpoint();
        const sx = e.clientX, sy = e.clientY, o = Object.assign({}, c);
        const mv = (ev) => { apply(c, o, ev.clientX - sx, ev.clientY - sy); el.style.left = HW + c.x + 'px'; el.style.top = HH + c.y + 'px'; el.style.width = c.w + 'px'; el.style.height = c.h + 'px'; };
        const up = () => { document.removeEventListener('mousemove', mv); document.removeEventListener('mouseup', up); app.tab.setDirty(); live.chart.resize(); };
        document.addEventListener('mousemove', mv); document.addEventListener('mouseup', up);
      });
      dragger(head, (c, o, dx, dy) => { c.x = Math.max(0, o.x + dx); c.y = Math.max(0, o.y + dy); });
      dragger(grip, (c, o, dx, dy) => { c.w = QY.clamp(o.w + dx,220,1800); c.h = QY.clamp(o.h + dy,160,1200); });
      app.chartLayer.append(el);
      live.el = el;
      el.style.width = ch.w + 'px'; el.style.height = ch.h + 'px';
      live.chart = new window.Chart(canvas, this.config(ch));
      return live;
    }
    destroy() { for (const [, live] of this.live) { try { live.chart.destroy(); } catch (e) {} } this.live.clear(); }
  }

  /* ---------------- 模板 ---------------- */
  function builder(app, name) {
    const s = newSheet(name);
    app.sheets = [s];
    const put = (r, c, input, style) => {
      const p = F.parseInput(input == null ? '' : String(input));
      const st = Object.assign({}, p.fmt ? { fmt: p.fmt } : null, style);
      const cell = p.f != null ? { f: p.f } : { v: p.v };
      if (Object.keys(st).length) cell.s = st;
      if (cell.f != null || cell.v != null || cell.s) s.cells.set(key(r, c), cell);
    };
    return { s, put };
  }
  const BOX = { t: '#9aa3b2', r: '#9aa3b2', b: '#9aa3b2', l: '#9aa3b2' };
  const HEAD = { b: true, bg: '#e8f0fe', al: 'center', bd: BOX };
  const TEMPLATES = {
    budget(app) {
      const { s, put } = builder(app, '收支预算');
      put(0, 0, '年度收支预算表', { b: true, fs: 16, al: 'center', va: 'middle' });
      s.merges.push({ r1: 0, c1: 0, r2: 0, c2: 4 }); s.rowH[0] = 40;
      ['项目', '预算金额', '实际金额', '差额', '完成率'].forEach((t, c) => put(1, c, t, HEAD));
      const rows = [['工资收入', 180000, 186000], ['奖金', 30000, 24000], ['其他收入', 8000, 9500], null, ['房租', 48000, 48000], ['餐饮', 36000, 39200], ['交通', 9600, 8700], ['通讯', 3600, 3480], ['娱乐', 12000, 14300], ['其他支出', 10000, 7600]];
      let r = 2;
      const money = { fmt: '#,##0.00', bd: BOX };
      const line = (label, b, a) => { put(r, 0, label, { bd: BOX }); put(r, 1, b, money); put(r, 2, a, money); put(r, 3, '=C' + (r + 1) + '-B' + (r + 1), money); put(r, 4, '=IF(B' + (r + 1) + '=0,"",C' + (r + 1) + '/B' + (r + 1) + ')', { fmt: '0.0%', bd: BOX }); r++; };
      const total = (label, a, b) => { const st = Object.assign({ b: true, bg: '#f3f4f6' }, money); put(r, 0, label, { b: true, bg: '#f3f4f6', bd: BOX }); put(r, 1, '=SUM(B' + a + ':B' + b + ')', st); put(r, 2, '=SUM(C' + a + ':C' + b + ')', st); put(r, 3, '=C' + (r + 1) + '-B' + (r + 1), st); put(r, 4, '=IF(B' + (r + 1) + '=0,"",C' + (r + 1) + '/B' + (r + 1) + ')', { b: true, bg: '#f3f4f6', fmt: '0.0%', bd: BOX }); r++; };
      let start = r + 1;
      rows.forEach((row) => { if (row === null) { total('收入小计', start, r); start = r + 1; } else line(row[0], row[1], row[2]); });
      const incomeRow = 6, expStart = start, expEnd = r;
      total('支出小计', expStart, expEnd);
      put(r, 0, '结余', { b: true, bg: '#e6f4ea', bd: BOX });
      put(r, 1, '=B' + incomeRow + '-B' + r, { b: true, bg: '#e6f4ea', fmt: '#,##0.00', bd: BOX });
      put(r, 2, '=C' + incomeRow + '-C' + r, { b: true, bg: '#e6f4ea', fmt: '#,##0.00', bd: BOX });
      put(r, 3, '=C' + (r + 1) + '-B' + (r + 1), { b: true, bg: '#e6f4ea', fmt: '#,##0.00', bd: BOX });
      put(r, 4, '', { bg: '#e6f4ea', bd: BOX });
      s.colW = { 0: 130, 1: 120, 2: 120, 3: 120, 4: 90 };
      s.frozen = { r: 2, c: 0 };
    },
    attendance(app) {
      const { s, put } = builder(app, '考勤表');
      const days = 31;
      put(0, 0, '员工考勤表', { b: true, fs: 16, al: 'center', va: 'middle' }); s.merges.push({ r1: 0, c1: 0, r2: 0, c2: days + 3 }); s.rowH[0] = 38;
      put(1, 0, '姓名', HEAD);
      for (let d = 1; d <= days; d++) { put(1, d, d, HEAD); s.colW[d] = 30; }
      ['出勤', '请假', '迟到'].forEach((t, i) => { put(1, days + 1 + i, t, HEAD); s.colW[days + 1 + i] = 52; });
      const names = ['张伟', '王芳', '李娜', '刘洋', '陈静', '杨帆'];
      names.forEach((n, i) => {
        const r = 2 + i, row = r + 1;
        put(r, 0, n, { bd: BOX });
        for (let d = 1; d <= days; d++) { const wk = (d + 3) % 7; const mark = wk >= 5 ? '' : (i === 1 && d === 9) || (i === 3 && d === 17) ? '假' : (i === 2 && d === 4) || (i === 4 && d === 22) ? '迟' : '√'; put(r, d, mark, { al: 'center', bd: BOX, color: mark === '假' ? '#d6362b' : mark === '迟' ? '#e0620d' : undefined, bg: wk >= 5 ? '#f3f4f6' : undefined }); }
        const a = F.addr(r, 1), b = F.addr(r, days);
        put(r, days + 1, '=COUNTIF(' + a + ':' + b + ',"√")+COUNTIF(' + a + ':' + b + ',"迟")', { al: 'center', bd: BOX, b: true });
        put(r, days + 2, '=COUNTIF(' + a + ':' + b + ',"假")', { al: 'center', bd: BOX });
        put(r, days + 3, '=COUNTIF(' + a + ':' + b + ',"迟")', { al: 'center', bd: BOX });
        void row;
      });
      put(names.length + 3, 0, '说明：√ 出勤　假 请假　迟 迟到；灰色列为周末。', { color: '#6b7280' });
      s.colW[0] = 80; s.frozen = { r: 2, c: 1 };
    },
    inventory(app) {
      const { s, put } = builder(app, '库存清单');
      ['编号', '品名', '规格', '单位', '库存数量', '单价', '金额', '安全库存', '状态'].forEach((t, c) => put(0, c, t, HEAD));
      const rows = [['A001', 'A4 打印纸', '70g 500张', '包', 42, 23.5, 20], ['A002', '中性笔', '0.5mm 黑', '盒', 8, 18, 10], ['A003', '文件夹', 'A4 蓝色', '个', 120, 3.2, 50], ['A004', '订书钉', '24/6', '盒', 15, 2.5, 20], ['A005', '硒鼓', 'CF283A', '个', 3, 268, 4], ['A006', '便利贴', '76×76mm', '本', 60, 4.8, 30], ['A007', '白板笔', '黑色', '支', 25, 3.5, 20]];
      rows.forEach((row, i) => {
        const r = i + 1, n = r + 1;
        row.slice(0, 4).forEach((v, c) => put(r, c, v, { bd: BOX }));
        put(r, 4, row[4], { bd: BOX }); put(r, 5, row[5], { fmt: '¥#,##0.00', bd: BOX });
        put(r, 6, '=E' + n + '*F' + n, { fmt: '¥#,##0.00', bd: BOX }); put(r, 7, row[6], { bd: BOX });
        put(r, 8, '=IF(E' + n + '<H' + n + ',"需补货","正常")', { al: 'center', bd: BOX });
      });
      const r = rows.length + 1;
      put(r, 0, '合计', { b: true, bd: BOX, bg: '#f3f4f6' }); for (let c = 1; c < 9; c++) put(r, c, '', { bd: BOX, bg: '#f3f4f6' });
      put(r, 4, '=SUM(E2:E' + r + ')', { b: true, bd: BOX, bg: '#f3f4f6' }); put(r, 6, '=SUM(G2:G' + r + ')', { b: true, fmt: '¥#,##0.00', bd: BOX, bg: '#f3f4f6' });
      put(r, 8, '=COUNTIF(I2:I' + r + ',"需补货")&" 项需补货"', { al: 'center', bd: BOX, bg: '#f3f4f6', color: '#d6362b' });
      s.colW = { 0: 70, 1: 120, 2: 110, 3: 56, 4: 84, 5: 90, 6: 100, 7: 84, 8: 100 };
      s.frozen = { r: 1, c: 0 };
      s.filter = { r1: 0, c1: 0, r2: rows.length, c2: 8, cols: {} };
    },
  };

  const FUNC_HELP = {
    SUM: ['SUM(数值1, [数值2], …)', '求和'], AVERAGE: ['AVERAGE(数值1, …)', '求平均值'], COUNT: ['COUNT(值1, …)', '统计数字个数'], COUNTA: ['COUNTA(值1, …)', '统计非空单元格个数'],
    MAX: ['MAX(数值1, …)', '最大值'], MIN: ['MIN(数值1, …)', '最小值'], MEDIAN: ['MEDIAN(数值1, …)', '中位数'], ROUND: ['ROUND(数值, 小数位)', '四舍五入'], ROUNDUP: ['ROUNDUP(数值, 小数位)', '向上舍入'], ROUNDDOWN: ['ROUNDDOWN(数值, 小数位)', '向下舍入'],
    INT: ['INT(数值)', '向下取整'], ABS: ['ABS(数值)', '绝对值'], MOD: ['MOD(被除数, 除数)', '求余数'], POWER: ['POWER(底数, 指数)', '乘幂'], SQRT: ['SQRT(数值)', '平方根'], RAND: ['RAND()', '0~1 的随机数'], RANDBETWEEN: ['RANDBETWEEN(最小, 最大)', '指定范围的随机整数'],
    IF: ['IF(条件, 真值, 假值)', '条件判断'], IFS: ['IFS(条件1, 值1, 条件2, 值2, …)', '多条件判断'], IFERROR: ['IFERROR(值, 出错时的值)', '出错时返回指定值'], AND: ['AND(条件1, 条件2, …)', '全部成立才为真'], OR: ['OR(条件1, 条件2, …)', '任一成立即为真'], NOT: ['NOT(条件)', '取反'],
    SUMIF: ['SUMIF(条件区域, 条件, [求和区域])', '按条件求和'], SUMIFS: ['SUMIFS(求和区域, 条件区域1, 条件1, …)', '多条件求和'], COUNTIF: ['COUNTIF(区域, 条件)', '按条件计数'], COUNTIFS: ['COUNTIFS(区域1, 条件1, …)', '多条件计数'], AVERAGEIF: ['AVERAGEIF(条件区域, 条件, [求值区域])', '按条件求平均'], SUMPRODUCT: ['SUMPRODUCT(数组1, 数组2, …)', '对应相乘后求和'],
    VLOOKUP: ['VLOOKUP(查找值, 表格区域, 返回第几列, [FALSE 精确])', '按首列纵向查找'], HLOOKUP: ['HLOOKUP(查找值, 表格区域, 返回第几行, [FALSE 精确])', '按首行横向查找'], XLOOKUP: ['XLOOKUP(查找值, 查找区域, 返回区域, [未找到时])', '灵活查找'], INDEX: ['INDEX(区域, 行号, [列号])', '返回区域中指定位置的值'], MATCH: ['MATCH(查找值, 区域, [0 精确])', '返回值在区域中的位置'],
    LEFT: ['LEFT(文本, [字符数])', '从左截取文本'], RIGHT: ['RIGHT(文本, [字符数])', '从右截取文本'], MID: ['MID(文本, 起始位置, 字符数)', '从中间截取文本'], LEN: ['LEN(文本)', '文本长度'], TRIM: ['TRIM(文本)', '去掉多余空格'], UPPER: ['UPPER(文本)', '转大写'], LOWER: ['LOWER(文本)', '转小写'],
    CONCAT: ['CONCAT(文本1, 文本2, …)', '连接文本'], TEXTJOIN: ['TEXTJOIN(分隔符, 是否忽略空值, 文本1, …)', '用分隔符连接文本'], SUBSTITUTE: ['SUBSTITUTE(文本, 旧文本, 新文本)', '替换文本'], FIND: ['FIND(查找文本, 源文本)', '查找文本位置（区分大小写）'], TEXT: ['TEXT(数值, "格式")', '按格式把数值转成文本'], VALUE: ['VALUE(文本)', '把文本转成数值'],
    TODAY: ['TODAY()', '今天的日期'], NOW: ['NOW()', '当前日期和时间'], DATE: ['DATE(年, 月, 日)', '生成日期'], YEAR: ['YEAR(日期)', '取年份'], MONTH: ['MONTH(日期)', '取月份'], DAY: ['DAY(日期)', '取日'], WEEKDAY: ['WEEKDAY(日期, [2 表示周一为 1])', '星期几'], DATEDIF: ['DATEDIF(开始日期, 结束日期, "Y"/"M"/"D")', '日期间隔（年/月/日）'], EDATE: ['EDATE(日期, 月数)', '几个月之后的日期'], EOMONTH: ['EOMONTH(日期, 月数)', '月末日期'], NETWORKDAYS: ['NETWORKDAYS(开始, 结束, [假日])', '工作日天数'],
    PMT: ['PMT(利率, 期数, 现值)', '等额还款每期金额'], FV: ['FV(利率, 期数, 每期金额, [现值])', '终值'], PV: ['PV(利率, 期数, 每期金额, [终值])', '现值'], NPV: ['NPV(折现率, 现金流…)', '净现值'], IRR: ['IRR(现金流区域)', '内部收益率'],
    RANK: ['RANK(数值, 区域, [1 升序])', '排名'], LARGE: ['LARGE(区域, k)', '第 k 大的值'], SMALL: ['SMALL(区域, k)', '第 k 小的值'], STDEV: ['STDEV(数值1, …)', '样本标准差'],
  };

  QY.registerModule('sheet', {
    parseDelimited, FUNC_HELP,
    async create(tab, src) {
      const app = new QY.SheetApp(tab);
      app.io = new SheetIO(app);
      app.charts = new Charts(app);
      if (src.file) await app.io.load(src.file);
      else if (src.template && TEMPLATES[src.template]) TEMPLATES[src.template](app);
      app.si = 0;
      app.undoStack.length = 0; app.redoStack.length = 0;
      app.sheets.forEach((s) => { if (s.filter) { const keep = app.si; app.si = app.sheets.indexOf(s); app.applyFilter(); app.si = keep; } });
      app.changed(true);
      app.renderTabs();
      app.select(0, 0, false, true);
      tab.setDirty(false);
      return app;
    },
  });
})();
