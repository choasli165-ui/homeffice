/* Adapted from 轻页Office (MIT) for homeffice办公. */
/* 轻页 Office — 解析 .pptx 为可编辑的幻灯片模型
   支持：文本框/占位符（含版式与母版继承）、图片、基本形状、组合、表格、背景、备注。
   不支持：图表、SmartArt、动画、渐变细节、艺术字效果（会以占位框或近似样式呈现）。 */
(function () {
  'use strict';
  const EMU = 9525; // 每像素的 EMU 数（96dpi）
  const kids = (n, name) => (n ? [...n.children].filter((c) => c.localName === name) : []);
  const kid = (n, name) => (n ? [...n.children].find((c) => c.localName === name) || null : null);
  const q = (n, ...path) => { for (const p of path) { n = kid(n, p); if (!n) return null; } return n; };
  const num = (n, attr, def) => { const v = n && n.getAttribute(attr); return v == null || v === '' || !Number.isFinite(Number(v)) ? def : Number(v); };
  const esc = QY.esc;

  function hsl(r, g, b) { r /= 255; g /= 255; b /= 255; const mx = Math.max(r, g, b), mn = Math.min(r, g, b); let hh = 0, s = 0; const l = (mx + mn) / 2; if (mx !== mn) { const d = mx - mn; s = l > 0.5 ? d / (2 - mx - mn) : d / (mx + mn); hh = mx === r ? (g - b) / d + (g < b ? 6 : 0) : mx === g ? (b - r) / d + 2 : (r - g) / d + 4; hh /= 6; } return [hh, s, l]; }
  function rgb(hh, s, l) { const f = (p, qq, t) => { if (t < 0) t += 1; if (t > 1) t -= 1; return t < 1 / 6 ? p + (qq - p) * 6 * t : t < 1 / 2 ? qq : t < 2 / 3 ? p + (qq - p) * (2 / 3 - t) * 6 : p; }; if (s === 0) return [l, l, l].map((v) => Math.round(v * 255)); const qq = l < 0.5 ? l * (1 + s) : l + s - l * s, p = 2 * l - qq; return [f(p, qq, hh + 1 / 3), f(p, qq, hh), f(p, qq, hh - 1 / 3)].map((v) => Math.round(v * 255)); }
  const PRESET = { black: '000000', white: 'FFFFFF', red: 'FF0000', green: '008000', blue: '0000FF', yellow: 'FFFF00', gray: '808080', grey: '808080', orange: 'FFA500', purple: '800080', darkBlue: '00008B', lightGray: 'D3D3D3', darkGray: 'A9A9A9' };
  const SYM = { '\uf0b7': '•', '\uf0a7': '▪', '\uf0d8': '➢', '\uf06c': '●', '\uf06e': '■', '\uf0fc': '✓', '\uf075': '◆', '\uf0e0': '→', '\uf0b2': '□', '\u00a7': '▪', '\u00d8': '➢', '\u00fc': '✓', 'q': '□', 'n': '■', 'l': '●', 'u': '◆', 'v': '❖' };
  const MIME = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', svg: 'image/svg+xml', webp: 'image/webp' };
  const SHAPES = { rect: 'rect', roundRect: 'round', round1Rect: 'round', round2SameRect: 'round', snipRoundRect: 'round', ellipse: 'ellipse', triangle: 'triangle', rtTriangle: 'triangle', diamond: 'diamond', line: 'line', straightConnector1: 'line', flowChartProcess: 'rect', flowChartAlternateProcess: 'round', flowChartDecision: 'diamond', flowChartConnector: 'ellipse', flowChartTerminator: 'round' };

  QY.pptxImport = async function (buf) {
    await QY.need('jszip');
    const zip = await window.JSZip.loadAsync(buf);
    const xmlCache = Object.create(null);
    const xml = async (path) => {
      if (!(path in xmlCache)) { const f = zip.file(path); xmlCache[path] = f ? new DOMParser().parseFromString(await f.async('string'), 'application/xml').documentElement : null; }
      return xmlCache[path];
    };
    const resolve = (dir, target) => { if (target[0] === '/') return target.slice(1); const parts = (dir + '/' + target).split('/'); const out = []; for (const p of parts) { if (p === '..') out.pop(); else if (p !== '.' && p !== '') out.push(p); } return out.join('/'); };
    const relCache = Object.create(null);
    const rels = async (path) => {
      if (relCache[path]) return relCache[path];
      const i = path.lastIndexOf('/'), dir = path.slice(0, i), doc = await xml(dir + '/_rels/' + path.slice(i + 1) + '.rels');
      const m = Object.create(null);
      if (doc) for (const r of kids(doc, 'Relationship')) m[r.getAttribute('Id')] = { target: r.getAttribute('TargetMode') === 'External' ? r.getAttribute('Target') : resolve(dir, r.getAttribute('Target')), type: (r.getAttribute('Type') || '').split('/').pop(), external: r.getAttribute('TargetMode') === 'External' };
      return (relCache[path] = m);
    };
    const mediaCache = Object.create(null);
    const media = async (path) => {
      if (path in mediaCache) return mediaCache[path];
      const f = zip.file(path), ext = QY.extOf(path);
      mediaCache[path] = f && MIME[ext] ? 'data:' + MIME[ext] + ';base64,' + (await f.async('base64')) : null;
      return mediaCache[path];
    };

    const pres = await xml('ppt/presentation.xml');
    if (!pres) throw new Error('不是有效的 PPTX 文件');
    const presRels = await rels('ppt/presentation.xml');
    const sz = kid(pres, 'sldSz');
    const deck = { w: Math.round(num(sz, 'cx', 12192000) / EMU), h: Math.round(num(sz, 'cy', 6858000) / EMU), slides: [] };
    if (deck.w <= 0 || deck.h <= 0 || deck.w > 16384 || deck.h > 16384) throw new Error('幻灯片画布尺寸异常。');
    const defaultText = kid(pres, 'defaultTextStyle');

    /* ---- 每个母版的主题色 ---- */
    const themeCache = Object.create(null);
    async function masterInfo(masterPath) {
      if (themeCache[masterPath]) return themeCache[masterPath];
      const master = await xml(masterPath), mr = await rels(masterPath);
      const themeRel = Object.values(mr).find((r) => r.type === 'theme');
      const theme = themeRel ? await xml(themeRel.target) : null;
      const scheme = Object.create(null);
      const cs = theme && q(theme, 'themeElements', 'clrScheme');
      if (cs) for (const c of cs.children) {
        const s = kid(c, 'srgbClr'), sys = kid(c, 'sysClr');
        const hex = s ? s.getAttribute('val') : sys?.getAttribute('lastClr');
        scheme[c.localName] = /^[a-f0-9]{6}$/i.test(hex) ? hex : '000000';
      }
      const map = { bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2' };
      const cm = master && kid(master, 'clrMap');
      if (cm) for (const a of cm.attributes) map[a.name] = a.value;
      const fonts = { major: null, minor: null };
      const fs = theme && q(theme, 'themeElements', 'fontScheme');
      if (fs) for (const k of ['major', 'minor']) { const f = kid(fs, k + 'Font'); const ea = f && kid(f, 'ea'), lat = f && kid(f, 'latin'); fonts[k] = (ea && ea.getAttribute('typeface')) || (lat && lat.getAttribute('typeface')) || null; }
      return (themeCache[masterPath] = { master, rels: mr, scheme, map, fonts });
    }
    function color(node, mi, phClr) {
      if (!node) return null;
      const c = [...node.children].find((x) => /Clr$/.test(x.localName));
      if (!c) return null;
      let hexv;
      if (c.localName === 'srgbClr') hexv = c.getAttribute('val');
      else if (c.localName === 'sysClr') hexv = c.getAttribute('lastClr') || '000000';
      else if (c.localName === 'prstClr') hexv = PRESET[c.getAttribute('val')] || '000000';
      else if (c.localName === 'schemeClr') { let v = c.getAttribute('val'); if (v === 'phClr') { if (!phClr) return null; hexv = phClr.replace('#', ''); } else { v = mi.map[v] || v; hexv = mi.scheme[v] || '000000'; } }
      else if (c.localName === 'scrgbClr') hexv = ['r', 'g', 'b'].map((k) => Math.round(num(c, k, 0) / 100000 * 255).toString(16).padStart(2, '0')).join('');
      else return null;
      if (!/^[a-f0-9]{6}$/i.test(hexv)) return null;
      let [r, g, b] = [0, 2, 4].map((i) => parseInt(hexv.substr(i, 2), 16));
      let alpha = 1;
      for (const m of c.children) {
        const v = num(m, 'val', 100000) / 100000;
        if (m.localName === 'lumMod' || m.localName === 'lumOff') { const [hh, s, l] = hsl(r, g, b); [r, g, b] = rgb(hh, s, QY.clamp(m.localName === 'lumMod' ? l * v : l + v, 0, 1)); }
        else if (m.localName === 'tint') { r = Math.round(r + (255 - r) * (1 - v)); g = Math.round(g + (255 - g) * (1 - v)); b = Math.round(b + (255 - b) * (1 - v)); }
        else if (m.localName === 'shade') { r = Math.round(r * v); g = Math.round(g * v); b = Math.round(b * v); }
        else if (m.localName === 'alpha') alpha = v;
      }
      if (alpha <= 0.02) return null;
      const hx = '#' + [r, g, b].map((x) => QY.clamp(x, 0, 255).toString(16).padStart(2, '0')).join('');
      return alpha < 0.98 ? hx + Math.round(alpha * 255).toString(16).padStart(2, '0') : hx;
    }
    /* 填充：返回 undefined（未指定）/ null（无填充）/ 颜色 / {img} */
    async function fillOf(pr, mi, partPath, phClr) {
      if (!pr) return undefined;
      if (kid(pr, 'noFill')) return null;
      const solid = kid(pr, 'solidFill'); if (solid) return color(solid, mi, phClr);
      const grad = kid(pr, 'gradFill'); if (grad) { const gs = kids(kid(grad, 'gsLst'), 'gs'); return gs.length ? color(gs[Math.floor(gs.length / 2)], mi, phClr) : undefined; }
      const blip = kid(pr, 'blipFill'); if (blip) { const b = kid(blip, 'blip'); const id = b && (b.getAttribute('r:embed') || b.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'embed')); const rr = id && (await rels(partPath))[id]; const src = rr && !rr.external && (await media(rr.target)); return src ? { img: src } : undefined; }
      const patt = kid(pr, 'pattFill'); if (patt) return color(kid(patt, 'fgClr'), mi, phClr);
      return undefined;
    }

    /* ---- 文本样式继承 ---- */
    function levelProps(chain, lvl, mi) {
      const out = {};
      for (const src of chain) {
        if (!src) continue;
        const pp = kid(src, 'lvl' + (lvl + 1) + 'pPr') || (src.localName === 'pPr' ? src : null);
        if (!pp) continue;
        if (out.algn == null && pp.getAttribute('algn')) out.algn = pp.getAttribute('algn');
        if (out.marL == null && pp.getAttribute('marL') != null) out.marL = num(pp, 'marL', 0);
        if (out.indent == null && pp.getAttribute('indent') != null) out.indent = num(pp, 'indent', 0);
        if (out.bu == null) { if (kid(pp, 'buNone')) out.bu = false; else if (kid(pp, 'buChar')) out.bu = { ch: kid(pp, 'buChar').getAttribute('char') }; else if (kid(pp, 'buAutoNum')) out.bu = { auto: kid(pp, 'buAutoNum').getAttribute('type') || 'arabicPeriod' }; }
        if (out.lnSpc == null) { const ls = q(pp, 'lnSpc', 'spcPct'); if (ls) out.lnSpc = num(ls, 'val', 100000) / 100000; }
        if (out.spcBef == null) { const sb = q(pp, 'spcBef', 'spcPts'); if (sb) out.spcBef = num(sb, 'val', 0) / 100; }
        const rp = kid(pp, 'defRPr');
        if (rp) {
          if (out.sz == null && rp.getAttribute('sz')) out.sz = num(rp, 'sz', 1800);
          if (out.b == null && rp.getAttribute('b') != null) out.b = rp.getAttribute('b') === '1';
          if (out.i == null && rp.getAttribute('i') != null) out.i = rp.getAttribute('i') === '1';
          if (out.color == null) { const c = color(kid(rp, 'solidFill'), mi); if (c) out.color = c; }
          if (out.font == null) { const f = fontOf(rp, mi); if (f) out.font = f; }
        }
      }
      return out;
    }
    function fontOf(rp, mi) {
      const ea = kid(rp, 'ea'), lat = kid(rp, 'latin');
      let f = (ea && ea.getAttribute('typeface')) || (lat && lat.getAttribute('typeface')) || null;
      if (!f) return null;
      if (/^\+mj/.test(f)) f = mi.fonts.major; else if (/^\+mn/.test(f)) f = mi.fonts.minor;
      return f || null;
    }

    /* ---- 解析一个形状树 ---- */
    async function parseTree(tree, ctx, out, tf, onlyNonPh, depth=0) {
      if (depth > 40) throw new Error('幻灯片组合嵌套过深。');
      for (const node of tree.children) {
        const tag = node.localName;
        if (tag === 'sp' || tag === 'cxnSp') { const el = await parseSp(node, ctx, tf, onlyNonPh); if (el) out.push(el); }
        else if (tag === 'pic') { const el = await parsePic(node, ctx, tf, onlyNonPh); if (el) out.push(el); }
        else if (tag === 'grpSp') {
          const x = q(node, 'grpSpPr', 'xfrm');
          let t2 = tf;
          if (x) {
            const off = kid(x, 'off'), ext = kid(x, 'ext'), co = kid(x, 'chOff'), ce = kid(x, 'chExt');
            const g = { ox: num(off, 'x', 0), oy: num(off, 'y', 0), sx: (num(ext, 'cx', 1) / (num(ce, 'cx', 0) || num(ext, 'cx', 1))) || 1, sy: (num(ext, 'cy', 1) / (num(ce, 'cy', 0) || num(ext, 'cy', 1))) || 1, cx: num(co, 'x', 0), cy: num(co, 'y', 0) };
            t2 = (r) => tf({ x: g.ox + (r.x - g.cx) * g.sx, y: g.oy + (r.y - g.cy) * g.sy, w: r.w * g.sx, h: r.h * g.sy });
          }
          await parseTree(node, ctx, out, t2, onlyNonPh, depth+1);
        } else if (tag === 'graphicFrame') { const el = await parseFrame(node, ctx, tf); if (el && !onlyNonPh) out.push(el); }
        else if (tag === 'AlternateContent') { const ch = kid(node, 'Choice') || kid(node, 'Fallback'); if (ch) await parseTree(ch, ctx, out, tf, onlyNonPh, depth+1); }
      }
    }
    function xfrmOf(pr, tf) {
      const x = pr && kid(pr, 'xfrm');
      if (!x) return null;
      const off = kid(x, 'off'), ext = kid(x, 'ext');
      if (!off || !ext) return null;
      const r = tf({ x: num(off, 'x', 0), y: num(off, 'y', 0), w: num(ext, 'cx', 0), h: num(ext, 'cy', 0) });
      return { x: r.x / EMU, y: r.y / EMU, w: r.w / EMU, h: r.h / EMU, rot: num(x, 'rot', 0) / 60000, flipH: x.getAttribute('flipH') === '1', flipV: x.getAttribute('flipV') === '1' };
    }
    const phOf = (sp) => { const nv = [...sp.children].find((c) => /^nv/.test(c.localName)); return nv ? q(nv, 'nvPr', 'ph') : null; };
    function findPh(tree, ph) {
      if (!tree || !ph) return null;
      const type = ph.getAttribute('type') || 'body', idx = ph.getAttribute('idx');
      const all = kids(tree, 'sp').map((sp) => ({ sp, ph: phOf(sp) })).filter((x) => x.ph);
      const tOf = (p) => p.getAttribute('type') || 'body';
      const same = (a, b) => a === b || (/title/i.test(a) && /title/i.test(b) && !/sub/i.test(a) && !/sub/i.test(b)) || (a === 'subTitle' && b === 'body') || (a === 'body' && b === 'subTitle') || (a === 'obj' && b === 'body') || (a === 'body' && b === 'obj');
      let hit = idx != null ? all.find((x) => x.ph.getAttribute('idx') === idx) : null;
      if (!hit) hit = all.find((x) => tOf(x.ph) === type) || all.find((x) => same(tOf(x.ph), type));
      return hit ? hit.sp : null;
    }

    async function textHtml(txBody, chain, ctx, isTitle) {
      const mi = ctx.mi;
      const bodyPr = kid(txBody, 'bodyPr');
      const scale = num(bodyPr && kid(bodyPr, 'normAutofit'), 'fontScale', 100000) / 100000;
      const autoNum = {};
      let html = '', firstSz = null, firstColor = null, firstAlign = null, anyText = false, firstFont = null, firstBold = null;
      for (const p of kids(txBody, 'p')) {
        const pPr = kid(p, 'pPr'), lvl = num(pPr, 'lvl', 0);
        const lp = levelProps([pPr].concat(chain), lvl, mi);
        const defSz = lp.sz || 1800;
        let runs = '', hasText = false, pCol = null;
        for (const r of p.children) {
          if (r.localName === 'br') { runs += '<br>'; continue; }
          if (r.localName !== 'r' && r.localName !== 'fld') continue;
          const t = kid(r, 't'); const text = t ? t.textContent : '';
          if (!text) continue;
          const rp = kid(r, 'rPr');
          const szv = (num(rp, 'sz', defSz) / 100) * scale / 0.75;
          const col = (rp && color(kid(rp, 'solidFill'), mi)) || lp.color || null;
          const bold = rp && rp.getAttribute('b') != null ? rp.getAttribute('b') === '1' : !!lp.b;
          const ital = rp && rp.getAttribute('i') != null ? rp.getAttribute('i') === '1' : !!lp.i;
          const und = rp && rp.getAttribute('u') && rp.getAttribute('u') !== 'none';
          const strike = rp && rp.getAttribute('strike') && rp.getAttribute('strike') !== 'noStrike';
          const font = (rp && fontOf(rp, mi)) || lp.font || (isTitle ? mi.fonts.major : mi.fonts.minor);
          if (firstSz == null) { firstSz = szv; firstColor = col; firstFont = font; firstBold = bold; }
          if (pCol == null) pCol = col;
          let st = 'font-size:' + Math.round(szv * 10) / 10 + 'px;';
          if (col) st += 'color:' + col + ';'; if (bold) st += 'font-weight:700;'; else st += 'font-weight:400;'; if (ital) st += 'font-style:italic;';
          if (und || strike) st += 'text-decoration:' + (und ? 'underline ' : '') + (strike ? 'line-through' : '') + ';';
          if (font) st += "font-family:'" + esc(font.replace(/['"<>;\\]/g, '')) + "';";
          runs += '<span style="' + st + '">' + esc(text) + '</span>';
          hasText = true;
        }
        anyText = anyText || hasText;
        let pst = '';
        const algn = { ctr: 'center', r: 'right', just: 'justify', l: 'left' }[lp.algn];
        if (algn) pst += 'text-align:' + algn + ';';
        if (firstAlign == null && hasText) firstAlign = algn || 'left';
        const marL = (lp.marL || 0) / EMU, ind = (lp.indent || 0) / EMU;
        let prefix = '';
        if (hasText && lp.bu) {
          const szp = Math.round((defSz / 100) * scale / 0.75 * 10) / 10;
          if (lp.bu.ch != null) prefix = '<span style="font-size:' + szp + 'px;' + (lp.color || pCol ? 'color:' + (lp.color || pCol) : '') + '">' + esc(SYM[lp.bu.ch] || (/[\uf000-\uf8ff]/.test(lp.bu.ch) ? '•' : lp.bu.ch)) + '\u2002</span>';
          else if (lp.bu.auto) { autoNum[lvl] = (autoNum[lvl] || 0) + 1; for (const k in autoNum) if (+k > lvl) delete autoNum[k]; const n = autoNum[lvl]; const t = /alphaLc/.test(lp.bu.auto) ? String.fromCharCode(96 + n) : /alphaUc/.test(lp.bu.auto) ? String.fromCharCode(64 + n) : String(n); prefix = '<span style="font-size:' + szp + 'px;' + (lp.color || pCol ? 'color:' + (lp.color || pCol) : '') + '">' + t + (/ParenR/.test(lp.bu.auto) ? ')' : /ParenBoth/.test(lp.bu.auto) ? ')' : '.') + '\u2002</span>'; }
          if (marL) pst += 'margin-left:' + Math.round(marL) + 'px;';
          if (ind) pst += 'text-indent:' + Math.round(ind) + 'px;';
        } else if (marL && hasText) pst += 'margin-left:' + Math.round(marL) + 'px;';
        if (lp.lnSpc) pst += 'line-height:' + Math.round(lp.lnSpc * 120) / 100 + ';';
        if (lp.spcBef) pst += 'margin-top:' + Math.round(lp.spcBef / 0.75) + 'px;';
        if (!hasText) { const ep = kid(p, 'endParaRPr'); const esz = (num(ep, 'sz', defSz) / 100) * scale / 0.75; pst += 'font-size:' + Math.round(esz) + 'px;'; }
        html += '<p' + (pst ? ' style="' + pst + '"' : '') + '>' + (hasText ? prefix + runs : '<br>') + '</p>';
      }
      const anchor = bodyPr && bodyPr.getAttribute('anchor');
      return { html: anyText ? html : '', fs: firstSz, color: firstColor, align: firstAlign, font: firstFont, bold: firstBold, anchor, bodyPr };
    }

    async function parseSp(sp, ctx, tf, onlyNonPh) {
      const mi = ctx.mi, ph = phOf(sp);
      if (onlyNonPh && ph) return null;
      const spPr = kid(sp, 'spPr');
      const lph = ph ? findPh(ctx.layoutTree, ph) : null, mph = ph ? findPh(ctx.masterTree, lph ? phOf(lph) || ph : ph) : null;
      const box = xfrmOf(spPr, tf) || (lph && xfrmOf(kid(lph, 'spPr'), (r) => r)) || (mph && xfrmOf(kid(mph, 'spPr'), (r) => r));
      if (!box) return null;
      const phType = ph ? (ph.getAttribute('type') || 'body') : null;
      if (phType && /^(dt|ftr|sldNum|hdr)$/.test(phType)) return null;
      const isTitle = phType ? /title/i.test(phType) && phType !== 'subTitle' : false;
      const geom = spPr && kid(spPr, 'prstGeom');
      const prst = geom ? geom.getAttribute('prst') : (sp.localName === 'cxnSp' ? 'line' : 'rect');
      const style = kid(sp, 'style');
      // 填充与线条：显式 > 样式引用
      let fill = await fillOf(spPr, mi, ctx.partPath);
      if (fill === undefined && style) { const fr = kid(style, 'fillRef'); if (fr && num(fr, 'idx', 0) > 0) fill = color(fr, mi) || undefined; }
      if (fill === undefined && lph) fill = await fillOf(kid(lph, 'spPr'), mi, ctx.layoutPath);
      const ln = spPr && kid(spPr, 'ln');
      let stroke, sw = 1;
      if (ln) { if (kid(ln, 'noFill')) stroke = null; else { const c = color(kid(ln, 'solidFill'), mi); if (c) stroke = c; } if (ln.getAttribute('w')) sw = Math.max(0.75, num(ln, 'w', 9525) / EMU); }
      if (stroke === undefined && style) { const lr = kid(style, 'lnRef'); if (lr && num(lr, 'idx', 0) > 0) { stroke = color(lr, mi) || undefined; if (!ln || !ln.getAttribute('w')) sw = num(lr, 'idx', 1) === 1 ? 1 : num(lr, 'idx', 1) * 1.2; } }
      const el = { id: QY.uid(), type: 'shape', x: box.x, y: box.y, w: box.w, h: box.h, rot: box.rot || 0, shape: SHAPES[prst] || 'rect', fill: null, stroke: stroke || null, sw };
      if (fill && fill.img) { el.type = 'image'; el.src = fill.img; return el; }
      el.fill = fill || null;
      if (el.shape === 'line') {
        el.flip = box.flipH !== box.flipV;
        if (ln && (kid(ln, 'tailEnd') && kid(ln, 'tailEnd').getAttribute('type') && kid(ln, 'tailEnd').getAttribute('type') !== 'none')) el.arrow = true;
        if (ln && (kid(ln, 'headEnd') && kid(ln, 'headEnd').getAttribute('type') && kid(ln, 'headEnd').getAttribute('type') !== 'none')) el.arrow = true;
        if (!el.stroke) el.stroke = '#000000';
        el.w = Math.max(el.w, 1); el.h = Math.max(el.h, 1);
        return el;
      }
      const tx = kid(sp, 'txBody');
      if (tx) {
        const styles = q(ctx.master, 'txStyles');
        const base = isTitle ? kid(styles, 'titleStyle') : phType ? kid(styles, 'bodyStyle') : kid(styles, 'otherStyle');
        const chain = [kid(tx, 'lstStyle'), lph && q(lph, 'txBody', 'lstStyle'), mph && q(mph, 'txBody', 'lstStyle'), base, phType ? null : defaultText];
        const t = await textHtml(tx, chain, ctx, isTitle);
        el.html = t.html;
        el.fs = Math.round(t.fs || (isTitle ? 58 : phType ? 32 : 24));
        // 文字颜色：样式引用里的 fontRef > 主题文字色
        let dc = t.color;
        if (!dc && style) dc = color(kid(style, 'fontRef'), mi);
        el.color = dc || '#' + (mi.scheme[mi.map.tx1] || '000000');
        el.align = t.align || 'left';
        if (t.font) el.ff = t.font;
        const bp = t.bodyPr || (lph && q(lph, 'txBody', 'bodyPr')) || null;
        const anc = (t.anchor) || (lph && num0(q(lph, 'txBody', 'bodyPr'), 'anchor')) || (mph && num0(q(mph, 'txBody', 'bodyPr'), 'anchor')) || (isTitle ? 'ctr' : 't');
        el.valign = anc === 'ctr' ? 'middle' : anc === 'b' ? 'bottom' : 'top';
        el.pad = Math.round(num(bp, 'lIns', 91440) / EMU);
        if (phType && !t.html) { if (ctx.isMaster) return null; el.ph = isTitle ? '单击此处添加标题' : '单击此处添加文本'; }
        if (isTitle) el.role = 'title'; else if (phType) el.role = 'body';
      }
      if (!tx && !el.fill && !el.stroke) return null;
      if (!el.html && !el.fill && !el.stroke && !el.ph) return null;
      if (el.html && !el.fill && !el.stroke && el.shape === 'rect') el.type = 'text';
      if (el.ph && !el.fill && !el.stroke) el.type = 'text';
      return el;
    }
    const num0 = (n, attr) => (n ? n.getAttribute(attr) : null);

    async function parsePic(pic, ctx, tf, onlyNonPh) {
      if (onlyNonPh && phOf(pic)) return null;
      const box = xfrmOf(kid(pic, 'spPr'), tf);
      if (!box) return null;
      const blip = q(pic, 'blipFill', 'blip');
      const id = blip && (blip.getAttribute('r:embed') || blip.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'embed'));
      const rr = id && (await rels(ctx.partPath))[id];
      const src = rr && !rr.external ? await media(rr.target) : null;
      if (!src) return { id: QY.uid(), type: 'shape', shape: 'rect', x: box.x, y: box.y, w: box.w, h: box.h, rot: box.rot, fill: '#eceef1', stroke: '#b9c0cc', sw: 1, html: '<p style="text-align:center"><span style="font-size:16px;color:#6b7280">此图片格式暂不支持显示</span></p>', fs: 16, color: '#6b7280', align: 'center', valign: 'middle', pad: 6 };
      return { id: QY.uid(), type: 'image', x: box.x, y: box.y, w: box.w, h: box.h, rot: box.rot || 0, src };
    }

    async function parseFrame(frame, ctx, tf) {
      const x = kid(frame, 'xfrm');
      if (!x) return null;
      const off = kid(x, 'off'), ext = kid(x, 'ext');
      const r = tf({ x: num(off, 'x', 0), y: num(off, 'y', 0), w: num(ext, 'cx', 0), h: num(ext, 'cy', 0) });
      const box = { x: r.x / EMU, y: r.y / EMU, w: r.w / EMU, h: r.h / EMU };
      const tbl = q(frame, 'graphic', 'graphicData', 'tbl');
      if (!tbl) return { id: QY.uid(), type: 'shape', shape: 'rect', ...box, rot: 0, fill: '#f3f4f6', stroke: '#b9c0cc', sw: 1, html: '<p style="text-align:center"><span style="font-size:18px;color:#6b7280">图表 / SmartArt 对象（暂不支持显示）</span></p>', fs: 18, color: '#6b7280', align: 'center', valign: 'middle', pad: 8 };
      const mi = ctx.mi;
      const cols = kids(kid(tbl, 'tblGrid'), 'gridCol').map((c) => num(c, 'w', 0) / EMU);
      const total = cols.reduce((a, b) => a + b, 0) || 1;
      const firstRow = kid(tbl, 'tblPr') && kid(tbl, 'tblPr').getAttribute('firstRow') === '1';
      const accent = '#' + (mi.scheme.accent1 || '4472C4');
      let html = '<table style="width:100%;height:100%;border-collapse:collapse;table-layout:fixed"><colgroup>' + cols.map((w) => '<col style="width:' + (w / total * 100).toFixed(2) + '%">').join('') + '</colgroup>';
      let ri = 0, fsz = 18;
      for (const tr of kids(tbl, 'tr')) {
        html += '<tr style="height:' + Math.round(num(tr, 'h', 0) / EMU) + 'px">';
        for (const tc of kids(tr, 'tc')) {
          if (tc.getAttribute('hMerge') === '1' || tc.getAttribute('vMerge') === '1') continue;
          const tcPr = kid(tc, 'tcPr');
          let bg = await fillOf(tcPr, mi, ctx.partPath);
          if (bg === undefined) bg = firstRow && ri === 0 ? accent : ri % 2 ? '#e9edf5' : '#f6f8fb';
          const txb = kid(tc, 'txBody');
          const t = txb ? await textHtml(txb, [kid(txb, 'lstStyle'), q(ctx.master, 'txStyles', 'otherStyle'), defaultText], ctx, false) : { html: '' };
          if (t.fs) fsz = Math.round(t.fs);
          const cols = Math.min(500,Math.floor(num(tc,'gridSpan',1))), rows = Math.min(10000,Math.floor(num(tc,'rowSpan',1)));
          const span = (cols > 1 ? ' colspan="' + cols + '"' : '') + (rows > 1 ? ' rowspan="' + rows + '"' : '');
          const white = firstRow && ri === 0 && !t.color;
          html += '<td' + span + ' style="border:1px solid #fff;padding:4px 8px;vertical-align:' + ({ ctr: 'middle', b: 'bottom' }[tcPr && tcPr.getAttribute('anchor')] || 'top') + ';' + (bg && typeof bg === 'string' ? 'background:' + bg + ';' : '') + (white ? 'color:#fff;font-weight:700;' : '') + '">' + (t.html || '<p><br></p>') + '</td>';
        }
        html += '</tr>'; ri++;
      }
      html += '</table>';
      return { id: QY.uid(), type: 'text', ...box, rot: 0, html, fs: fsz, color: '#' + (mi.scheme[mi.map.tx1] || '000000'), align: 'left', valign: 'top', pad: 0, isTable: true };
    }

    async function background(root, mi, partPath) {
      const bg = q(root, 'cSld', 'bg');
      if (!bg) return undefined;
      const pr = kid(bg, 'bgPr');
      if (pr) { const f = await fillOf(pr, mi, partPath); if (f !== undefined) return f; }
      const ref = kid(bg, 'bgRef');
      if (ref) { const c = color(ref, mi); if (c) return c; }
      return undefined;
    }

    /* ---- 逐页解析 ---- */
    const ids = kids(kid(pres, 'sldIdLst'), 'sldId');
    if (ids.length > 1000) throw new Error('演示文稿编辑最多支持 1000 页。');
    for (const sid of ids) {
      const rid = sid.getAttribute('r:id') || sid.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
      const rel = presRels[rid];
      if (!rel) continue;
      const path = rel.target, slide = await xml(path);
      if (!slide) continue;
      const sr = await rels(path);
      const lrel = Object.values(sr).find((r) => r.type === 'slideLayout');
      const layoutPath = lrel ? lrel.target : null, layout = layoutPath ? await xml(layoutPath) : null;
      const mrel = layoutPath ? Object.values(await rels(layoutPath)).find((r) => r.type === 'slideMaster') : null;
      const masterPath = mrel ? mrel.target : null;
      const mi = masterPath ? await masterInfo(masterPath) : { master: null, scheme: { dk1: '000000', lt1: 'FFFFFF' }, map: { tx1: 'dk1', bg1: 'lt1' }, fonts: {}, rels: {} };
      const ctx = { mi, master: mi.master, partPath: path, layoutPath, layoutTree: layout && q(layout, 'cSld', 'spTree'), masterTree: mi.master && q(mi.master, 'cSld', 'spTree') };
      const s = { els: [], notes: '', bg: '#ffffff', bgImg: null };
      let bg = await background(slide, mi, path);
      if (bg === undefined && layout) bg = await background(layout, mi, layoutPath);
      if (bg === undefined && mi.master) bg = await background(mi.master, mi, masterPath);
      if (bg && bg.img) s.bgImg = bg.img; else if (typeof bg === 'string') s.bg = bg.slice(0, 7); else s.bg = '#' + (mi.scheme[mi.map.bg1] || 'FFFFFF');
      const idt = (r) => r;
      // 母版与版式上的装饰元素（非占位符）
      const showMaster = !layout || layout.getAttribute('showMasterSp') !== '0';
      if (ctx.masterTree && showMaster && slide.getAttribute('showMasterSp') !== '0') await parseTree(ctx.masterTree, Object.assign({}, ctx, { partPath: masterPath, layoutTree: null, masterTree: null, isMaster: true }), s.els, idt, true);
      if (ctx.layoutTree && slide.getAttribute('showMasterSp') !== '0') await parseTree(ctx.layoutTree, Object.assign({}, ctx, { partPath: layoutPath, layoutTree: null, isMaster: true }), s.els, idt, true);
      const tree = q(slide, 'cSld', 'spTree');
      if (tree) await parseTree(tree, ctx, s.els, idt, false);
      s.els.forEach((el) => { for (const k of ['x', 'y', 'w', 'h']) el[k] = Math.round(el[k] * 10) / 10; });
      // 备注
      const nrel = Object.values(sr).find((r) => r.type === 'notesSlide');
      if (nrel) {
        const notes = await xml(nrel.target);
        const tr = notes && q(notes, 'cSld', 'spTree');
        if (tr) for (const sp of kids(tr, 'sp')) { const ph = phOf(sp); if (ph && ph.getAttribute('type') === 'body') s.notes = kids(kid(sp, 'txBody'), 'p').map((p) => [...p.getElementsByTagName('*')].filter((n) => n.localName === 't').map((n) => n.textContent).join('')).join('\n').trim(); }
      }
      deck.slides.push(s);
    }
    if (!deck.slides.length) deck.slides.push({ els: [], notes: '', bg: '#ffffff', bgImg: null });
    return deck;
  };
})();
