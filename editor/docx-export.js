/* Adapted from 轻页Office (MIT) for homeffice办公. */
/* 轻页 Office — 把编辑区的 DOM 按“所见样式”转换成真正的 .docx（基于 docx 库） */
(function () {
  'use strict';

  const px2tw = (px) => Math.round(px * 15);
  const mm2tw = (mm) => Math.round(mm * 56.6929);
  function hex(color) {
    if (!color) return null;
    const m = /rgba?\(\s*(\d+)[,\s]+(\d+)[,\s]+(\d+)(?:[,\s/]+([\d.]+%?))?\s*\)/.exec(color);
    if (!m) { const h6 = /^#([0-9a-f]{6})$/i.exec(color); return h6 ? h6[1].toUpperCase() : null; }
    if (m[4] != null && parseFloat(m[4]) === 0) return null;
    return [m[1], m[2], m[3]].map((v) => (+v).toString(16).padStart(2, '0')).join('').toUpperCase();
  }
  const GENERIC = /^(serif|sans-serif|monospace|system-ui|ui-sans-serif|ui-serif|cursive|fantasy|inherit|-apple-system|blinkmacsystemfont)$/i;
  function fontName(family) {
    for (const part of String(family || '').split(',')) { const n = part.trim().replace(/^["']|["']$/g, ''); if (n && !GENERIC.test(n)) return n; }
    return null;
  }
  const BLOCK_TAGS = /^(P|DIV|H[1-6]|UL|OL|LI|TABLE|TBODY|THEAD|TR|TD|TH|BLOCKQUOTE|PRE|HR|SECTION|ARTICLE|HEADER|FOOTER|FIGURE|FIGCAPTION|ADDRESS|DL|DT|DD|CENTER)$/;
  const isBlockEl = (el) => el.nodeType === 1 && (BLOCK_TAGS.test(el.tagName) || /^(block|list-item|table|table-cell|table-row|flex|grid|flow-root)$/.test(getComputedStyle(el).display));

  async function imageData(img) {
    let src = img.currentSrc || img.src;
    if (!src || !/^(?:data:image\/|blob:)/i.test(src)) return null;
    let bytes, mime;
    if (/^data:/.test(src)) { const d = QY.dataURLToBytes(src); if (!d) return null; bytes = d.bytes; mime = d.mime; }
    else { try { const r = await fetch(src); const b = await r.blob(); mime = b.type; bytes = new Uint8Array(await b.arrayBuffer()); } catch (e) { return null; } }
    let type = { 'image/png': 'png', 'image/jpeg': 'jpg', 'image/jpg': 'jpg', 'image/gif': 'gif', 'image/bmp': 'bmp' }[mime];
    if (!type) { // svg / webp 等：先画到画布转成 PNG
      try {
        const im = await QY.loadImage(src);
        const cv = document.createElement('canvas');
        cv.width = im.naturalWidth || img.offsetWidth || 300; cv.height = im.naturalHeight || img.offsetHeight || 150;
        cv.getContext('2d').drawImage(im, 0, 0, cv.width, cv.height);
        const d = QY.dataURLToBytes(cv.toDataURL('image/png')); bytes = d.bytes; type = 'png';
      } catch (e) { return null; }
    }
    return { bytes, type };
  }

  QY.docxExport = async function (paper, page) {
    await QY.need('docx');
    const D = QY.lib.docx;
    const maxW = (page.w - page.ml - page.mr) * 96 / 25.4;
    const csCache = new WeakMap();
    const CS = (el) => { let c = csCache.get(el); if (!c) { c = getComputedStyle(el); csCache.set(el, c); } return c; };
    let olInstance = 0;

    function runProps(el, ctx) {
      const cs = CS(el);
      const p = {};
      if (parseInt(cs.fontWeight, 10) >= 600) p.bold = true;
      if (/italic|oblique/.test(cs.fontStyle)) p.italics = true;
      if (ctx.u) p.underline = {};
      if (ctx.s) p.strike = true;
      const col = hex(cs.color); if (col) p.color = col; // 黑色也显式写出，避免标题样式自带的颜色生效
      const size = Math.round(parseFloat(cs.fontSize) * 0.75 * 2); if (size) p.size = size;
      const fn = fontName(cs.fontFamily); if (fn) p.font = fn;
      if (ctx.bg) p.shading = { type: D.ShadingType.CLEAR, color: 'auto', fill: ctx.bg };
      if (ctx.va === 'super') p.superScript = true; else if (ctx.va === 'sub') p.subScript = true;
      return p;
    }
    function childCtx(el, ctx) {
      const cs = CS(el), n = Object.assign({}, ctx);
      const td = cs.textDecorationLine || '';
      if (/underline/.test(td)) n.u = true; if (/line-through/.test(td)) n.s = true;
      const bg = hex(cs.backgroundColor); if (bg && !isBlockEl(el)) n.bg = bg;
      if (cs.verticalAlign === 'super' || el.tagName === 'SUP') n.va = 'super'; else if (cs.verticalAlign === 'sub' || el.tagName === 'SUB') n.va = 'sub';
      return n;
    }
    const inlineRuns = (node, ctx, out) => inlineNodes([...node.childNodes], node, ctx, out);
    /* nodes 是 node 的（部分）子节点 */
    async function inlineNodes(nodes, node, ctx, out) {
      for (const ch of nodes) {
        if (ch.nodeType === 3) {
          let t = ch.nodeValue;
          if (!t) continue;
          const pre = /^pre/.test(CS(node).whiteSpace);
          if (!pre) { t = t.replace(/[ \t\r\n]+/g, ' '); if (t === ' ' && (!out.length || out._lastSpace)) continue; }
          else t = t.replace(/\t/g, '    ');
          const props = runProps(node, ctx);
          const lines = pre ? t.split('\n') : [t];
          lines.forEach((line, i) => { if (i > 0) out.push(new D.TextRun({ break: 1 })); if (line !== '') out.push(new D.TextRun(Object.assign({ text: line }, props))); });
          out._lastSpace = / $/.test(t);
          continue;
        }
        if (ch.nodeType !== 1) continue;
        const tag = ch.tagName;
        if (tag === 'BR') { if (ch.nextSibling || ch.parentNode !== node || out.length) { if (ch.nextSibling) out.push(new D.TextRun({ break: 1 })); } continue; }
        if (tag === 'IMG') {
          const d = await imageData(ch);
          if (d) {
            let w = ch.offsetWidth || ch.naturalWidth || 200, hgt = ch.offsetHeight || ch.naturalHeight || 150;
            if (w > maxW) { hgt = hgt * maxW / w; w = maxW; }
            out.push(new D.ImageRun({ type: d.type, data: d.bytes, transformation: { width: Math.round(w), height: Math.round(hgt) } }));
          }
          continue;
        }
        if (tag === 'STYLE' || tag === 'SCRIPT') continue;
        const c2 = childCtx(ch, ctx);
        if (tag === 'A' && ch.getAttribute('href') && /^(https?:\/\/|mailto:|tel:)/i.test(ch.getAttribute('href'))) {
          const kids = []; await inlineRuns(ch, c2, kids);
          if (kids.length) out.push(new D.ExternalHyperlink({ link: ch.getAttribute('href'), children: kids }));
          continue;
        }
        await inlineRuns(ch, c2, out);
      }
      return out;
    }

    function paraProps(el, extra) {
      const cs = CS(el), fontPx = parseFloat(cs.fontSize) || 14;
      const o = {};
      const al = cs.textAlign;
      if (al === 'center' || al === '-webkit-center') o.alignment = D.AlignmentType.CENTER; else if (al === 'right' || al === 'end') o.alignment = D.AlignmentType.RIGHT; else if (al === 'justify') o.alignment = D.AlignmentType.BOTH;
      const sp = {};
      const mt = parseFloat(cs.marginTop) || 0, mb = parseFloat(cs.marginBottom) || 0;
      if (mt > 0) sp.before = px2tw(mt); if (mb > 0) sp.after = px2tw(mb);
      if (cs.lineHeight !== 'normal') { const lh = parseFloat(cs.lineHeight) / fontPx; if (lh > 0) { sp.line = Math.round(lh * 240); sp.lineRule = D.LineRuleType.AUTO; } }
      else { sp.line = 288; sp.lineRule = D.LineRuleType.AUTO; }
      o.spacing = sp;
      if (!(extra && extra.noIndent)) {
        const left = (parseFloat(cs.marginLeft) || 0) + (parseFloat(cs.paddingLeft) || 0) + ((extra && extra.indent) || 0);
        const first = parseFloat(cs.textIndent) || 0;
        if (left > 0 || first) { o.indent = {}; if (left > 0) o.indent.left = px2tw(left); if (first > 0) o.indent.firstLine = px2tw(first); else if (first < 0) o.indent.hanging = px2tw(-first); }
      }
      const hm = /^H([1-6])$/.exec(el.tagName);
      if (hm) o.heading = D.HeadingLevel['HEADING_' + hm[1]];
      const bg = hex(cs.backgroundColor);
      if (bg && bg !== 'FFFFFF' && el.tagName !== 'TD' && el.tagName !== 'TH') o.shading = { type: D.ShadingType.CLEAR, color: 'auto', fill: bg };
      if (el.tagName === 'BLOCKQUOTE' || parseFloat(cs.borderLeftWidth) >= 2) { const bc = hex(cs.borderLeftColor); if (bc && parseFloat(cs.borderLeftWidth) > 0) o.border = { left: { style: D.BorderStyle.SINGLE, size: 18, space: 8, color: bc } }; }
      return Object.assign(o, extra && extra.props);
    }
    async function makePara(el, extra) {
      const kids = await inlineRuns(el, childCtx(el, {}), []);
      return new D.Paragraph(Object.assign(paraProps(el, extra), { children: kids }));
    }
    const hasBlockChild = (el) => [...el.children].some((c) => isBlockEl(c) && c.tagName !== 'BR');

    async function listItems(list, level, out, instance) {
      const ordered = list.tagName === 'OL';
      for (const li of [...list.children]) {
        if (li.tagName !== 'LI') { if (li.tagName === 'UL' || li.tagName === 'OL') await listItems(li, level + 1, out, li.tagName === 'OL' ? ++olInstance : instance); continue; }
        const lv = Math.min(level, 8);
        const props = ordered ? { numbering: { reference: 'qy-ol', level: lv, instance } } : { bullet: { level: lv } };
        // 列表项里的直接行内内容作为一个段落；嵌套列表递归处理
        const ctx = childCtx(li, {});
        let first = true;
        const flush = async (nodes) => {
          if (!nodes.length) return;
          const runs = await inlineNodes(nodes, li, ctx, []);
          if (!runs.length) return;
          out.push(new D.Paragraph(Object.assign(paraProps(li, { noIndent: true, props: first ? props : { indent: { left: 720 * (lv + 1) } } }), { children: runs })));
          first = false;
        };
        let pending = [];
        for (const ch of [...li.childNodes]) {
          if (ch.nodeType === 1 && (ch.tagName === 'UL' || ch.tagName === 'OL')) { await flush(pending); pending = []; await listItems(ch, level + 1, out, ch.tagName === 'OL' ? ++olInstance : instance); }
          else if (ch.nodeType === 1 && isBlockEl(ch)) {
            await flush(pending); pending = [];
            if (ch.tagName === 'TABLE') out.push(await makeTable(ch));
            else { out.push(await makePara(ch, { noIndent: true, props: first ? props : { indent: { left: 720 * (lv + 1) } } })); first = false; }
          } else pending.push(ch);
        }
        await flush(pending);
      }
    }

    function borderOf(cs, side) {
      const w = parseFloat(cs['border' + side + 'Width']) || 0, st = cs['border' + side + 'Style'];
      if (!w || st === 'none' || st === 'hidden') return { style: D.BorderStyle.NONE, size: 0, color: 'auto' };
      const style = st === 'dashed' ? D.BorderStyle.DASHED : st === 'dotted' ? D.BorderStyle.DOTTED : st === 'double' ? D.BorderStyle.DOUBLE : D.BorderStyle.SINGLE;
      return { style, size: Math.max(2, Math.round(w * 6)), color: hex(cs['border' + side + 'Color']) || '000000' };
    }
    async function makeTable(table) {
      const trs = [...table.rows];
      // 先算出网格列数与各列宽度
      const occ = [];
      const colW = [];
      trs.forEach((tr, r) => {
        occ[r] = occ[r] || [];
        let c = 0;
        [...tr.cells].forEach((cell) => {
          while (occ[r][c]) c++;
          const cs = cell.colSpan || 1, rs = cell.rowSpan || 1;
          for (let i = 0; i < rs; i++) { occ[r + i] = occ[r + i] || []; for (let j = 0; j < cs; j++) occ[r + i][c + j] = true; }
          if (cs === 1 && !colW[c]) colW[c] = cell.offsetWidth;
          c += cs;
        });
      });
      const ncol = Math.max(1, ...occ.map((row) => row.length));
      const tw = table.offsetWidth || maxW;
      const known = colW.filter(Boolean).reduce((a, b) => a + b, 0), missing = ncol - colW.filter(Boolean).length;
      for (let c = 0; c < ncol; c++) if (!colW[c]) colW[c] = Math.max(20, (tw - known) / Math.max(1, missing));
      const scale = tw > maxW ? maxW / tw : 1;
      const rows = [];
      for (const tr of trs) {
        const cells = [];
        for (const cell of [...tr.cells]) {
          const cs = CS(cell);
          let kids = await blocks(cell);
          if (!kids.length) kids = [new D.Paragraph({ children: [] })];
          const o = {
            children: kids,
            width: { size: px2tw(cell.offsetWidth * scale), type: D.WidthType.DXA },
            borders: { top: borderOf(cs, 'Top'), bottom: borderOf(cs, 'Bottom'), left: borderOf(cs, 'Left'), right: borderOf(cs, 'Right') },
            margins: { top: px2tw(parseFloat(cs.paddingTop) || 0), bottom: px2tw(parseFloat(cs.paddingBottom) || 0), left: px2tw(parseFloat(cs.paddingLeft) || 0), right: px2tw(parseFloat(cs.paddingRight) || 0) },
          };
          if (cell.colSpan > 1) o.columnSpan = cell.colSpan;
          if (cell.rowSpan > 1) o.rowSpan = cell.rowSpan;
          const bg = hex(cs.backgroundColor); if (bg) o.shading = { type: D.ShadingType.CLEAR, color: 'auto', fill: bg };
          if (cs.verticalAlign === 'middle') o.verticalAlign = D.VerticalAlign.CENTER; else if (cs.verticalAlign === 'bottom') o.verticalAlign = D.VerticalAlign.BOTTOM;
          cells.push(new D.TableCell(o));
        }
        if (cells.length) rows.push(new D.TableRow({ children: cells }));
      }
      const tcs = CS(table);
      const opts = { rows, width: { size: px2tw(tw * scale), type: D.WidthType.DXA }, columnWidths: colW.map((w) => px2tw(w * scale)) };
      const ml = tcs.marginLeft, mr = tcs.marginRight;
      if (ml === mr && parseFloat(ml) > 4) opts.alignment = D.AlignmentType.CENTER;
      return new D.Table(opts);
    }

    /* 把一个容器里的内容转换成段落 / 表格序列 */
    async function blocks(container) {
      const out = [];
      let pending = [];
      const flush = async () => {
        if (!pending.length) return;
        const nodes = pending; pending = [];
        if (nodes.every((n) => n.nodeType === 3 && !n.nodeValue.trim())) return;
        // 行内内容直接出现在块容器中：包成一个段落
        const runs = await inlineNodes(nodes, container, childCtx(container, {}), []);
        if (runs.length) { const pp = paraProps(container, { noIndent: true }); delete pp.heading; delete pp.shading; delete pp.border; if (container.tagName === 'TD' || container.tagName === 'TH' || container === paper) { pp.spacing = { line: pp.spacing.line, lineRule: pp.spacing.lineRule }; } out.push(new D.Paragraph(Object.assign(pp, { children: runs }))); }
      };
      for (const ch of [...container.childNodes]) {
        if (ch.nodeType === 3) { pending.push(ch); continue; }
        if (ch.nodeType !== 1) continue;
        const tag = ch.tagName;
        if (tag === 'STYLE' || tag === 'SCRIPT' || tag === 'COLGROUP') continue;
        if (!isBlockEl(ch)) { pending.push(ch); continue; }
        await flush();
        if (ch.classList.contains('page-break')) { out.push(new D.Paragraph({ children: [new D.PageBreak()] })); continue; }
        if (tag === 'TABLE') { out.push(await makeTable(ch)); continue; }
        if (tag === 'UL' || tag === 'OL') { await listItems(ch, 0, out, tag === 'OL' ? ++olInstance : 0); continue; }
        if (tag === 'HR') { out.push(new D.Paragraph({ children: [], border: { bottom: { style: D.BorderStyle.SINGLE, size: 6, space: 1, color: hex(CS(ch).borderTopColor) || '999999' } } })); continue; }
        if (hasBlockChild(ch)) {
          const inner = await blocks(ch);
          out.push(...inner);
          continue;
        }
        out.push(await makePara(ch));
      }
      await flush();
      return out;
    }

    const children = await blocks(paper);
    if (!children.length) children.push(new D.Paragraph({ children: [] }));
    const landscape = page.w > page.h;
    const section = {
      properties: { page: { size: { width: mm2tw(Math.min(page.w, page.h)), height: mm2tw(Math.max(page.w, page.h)), orientation: landscape ? D.PageOrientation.LANDSCAPE : D.PageOrientation.PORTRAIT }, margin: { top: mm2tw(page.mt), bottom: mm2tw(page.mb), left: mm2tw(page.ml), right: mm2tw(page.mr) } } },
      children,
    };
    if (page.header) section.headers = { default: new D.Header({ children: [new D.Paragraph({ alignment: D.AlignmentType.CENTER, children: [new D.TextRun({ text: page.header, size: 18, color: '666666' })] })] }) };
    if (page.pageNum) section.footers = { default: new D.Footer({ children: [new D.Paragraph({ alignment: D.AlignmentType.CENTER, children: [new D.TextRun({ children: [D.PageNumber.CURRENT], size: 18, color: '666666' })] })] }) };
    const pcs = getComputedStyle(paper);
    const doc = new D.Document({
      creator: 'homeffice办公', title: page.title || '',
      styles: { default: { document: { run: { font: fontName(pcs.fontFamily) || 'Microsoft YaHei', size: Math.round(parseFloat(pcs.fontSize) * 1.5) } } } },
      numbering: { config: [{ reference: 'qy-ol', levels: [0, 1, 2, 3, 4, 5, 6, 7, 8].map((lv) => ({ level: lv, format: lv % 3 === 0 ? D.LevelFormat.DECIMAL : lv % 3 === 1 ? D.LevelFormat.LOWER_LETTER : D.LevelFormat.LOWER_ROMAN, text: '%' + (lv + 1) + '.', alignment: D.AlignmentType.LEFT, style: { paragraph: { indent: { left: 720 * (lv + 1), hanging: 360 } } } })) }] },
      sections: [section],
    });
    return D.Packer.toBlob(doc);
  };
})();
