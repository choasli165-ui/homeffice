/* Adapted from 轻页Office (MIT) for homeffice办公. */
/* 轻页 Office — 文字处理：页面式富文本编辑、docx 导入导出、查找替换、表格、图片 */
(function () {
  'use strict';
  const { h, tb } = QY;

  const PAGE_SIZES = { A4: [210, 297], A3: [297, 420], A5: [148, 210], B5: [176, 250], '16K': [195, 270], Letter: [215.9, 279.4], Legal: [215.9, 355.6] };
  const FONTS = [['', '默认字体'], ['宋体, SimSun', '宋体'], ['黑体, SimHei', '黑体'], ['微软雅黑, Microsoft YaHei', '微软雅黑'], ['楷体, KaiTi', '楷体'], ['仿宋, FangSong', '仿宋'], ['等线, DengXian', '等线'], ['Arial', 'Arial'], ['Times New Roman', 'Times New Roman'], ['Calibri', 'Calibri'], ['Georgia', 'Georgia'], ['Consolas, monospace', 'Consolas']];
  const SIZES = [['初号', 42], ['小初', 36], ['一号', 26], ['小一', 24], ['二号', 22], ['小二', 18], ['三号', 16], ['小三', 15], ['四号', 14], ['小四', 12], ['五号', 10.5], ['小五', 9]].concat([8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48, 72].map((n) => [String(n), n]));
  const BLOCKS = [['p', '正文'], ['h1', '标题 1'], ['h2', '标题 2'], ['h3', '标题 3'], ['h4', '标题 4'], ['blockquote', '引用'], ['pre', '代码']];
  const SYMBOLS = '，。、；：？！“”‘’（）【】《》—…·￥％℃°±×÷≈≠≤≥∞√∑→←↑↓★☆●○■□▲△◆◇✓✗①②③④⑤⑥⑦⑧⑨⑩§№©®™';

  /* 文档正文的基础排版：编辑区、打印、导出 HTML 共用 */
  const contentCss = (sel) => `
${sel}{font-family:"Microsoft YaHei","PingFang SC","Segoe UI",sans-serif;font-size:10.5pt;line-height:1.75;color:#000;overflow-wrap:break-word}
${sel} p{margin:0}
${sel} h1{font-size:22pt;line-height:1.4;margin:.6em 0 .4em;font-weight:700}
${sel} h2{font-size:16pt;line-height:1.4;margin:.7em 0 .35em;font-weight:700}
${sel} h3{font-size:14pt;line-height:1.4;margin:.7em 0 .3em;font-weight:700}
${sel} h4{font-size:12pt;line-height:1.4;margin:.7em 0 .3em;font-weight:700}
${sel} ul,${sel} ol{margin:0;padding-left:2em}
${sel} blockquote{margin:.4em 0;padding:.1em 0 .1em 1em;border-left:3px solid #c9ced6;color:#555}
${sel} pre{margin:.4em 0;padding:.6em .8em;background:#f5f6f8;border-radius:4px;font:9.5pt/1.5 Consolas,"Courier New",monospace;white-space:pre-wrap}
${sel} table{border-collapse:collapse;max-width:100%}
${sel} td,${sel} th{vertical-align:top}
${sel} img{max-width:100%;height:auto}
${sel} a{color:#1a5fd0}
${sel} hr{border:0;border-top:1px solid #999;margin:.8em 0}
`;
  const TABLE_TD = 'border:1px solid #000;padding:4px 7px;min-width:2em;vertical-align:top';
  let cssInjected = false;

  function alphaNum(n, upper) { let s = ''; while (n > 0) { n--; s = String.fromCharCode((upper ? 65 : 97) + n % 26) + s; n = Math.floor(n / 26); } return s; }
  function roman(n, upper) { const t = [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']]; let s = ''; for (const [v, r] of t) while (n >= v) { s += r; n -= v; } return upper ? s.toUpperCase() : s; }
  function chineseNum(n) { const d = '零一二三四五六七八九'; if (n <= 0 || n > 9999) return String(n); if (n < 10) return d[n]; if (n < 20) return '十' + (n % 10 ? d[n % 10] : ''); let s = ''; const u = ['', '十', '百', '千']; const ds = String(n).split('').map(Number); ds.forEach((x, i) => { const pos = ds.length - 1 - i; if (x) s += d[x] + u[pos]; else if (!s.endsWith('零') && ds.slice(i).some(Boolean)) s += '零'; }); return s; }
  function counterText(v, style) {
    if (!Number.isSafeInteger(v) || Math.abs(v)>39999) return String(v);
    switch (style) {
      case 'lower-alpha': case 'lower-latin': return alphaNum(v, false); case 'upper-alpha': case 'upper-latin': return alphaNum(v, true);
      case 'lower-roman': return roman(v, false); case 'upper-roman': return roman(v, true);
      case 'decimal-leading-zero': return String(v).padStart(2, '0');
      case 'simp-chinese-informal': case 'simp-chinese-formal': case 'cjk-ideographic': case 'trad-chinese-informal': case 'trad-chinese-formal': case 'japanese-informal': return chineseNum(v);
      case 'none': return '';
      default: return String(v);
    }
  }
  const SYMBOL_MAP = { '\uf0b7': '•', '\uf0a7': '▪', '\uf0d8': '➢', '\uf06c': '●', '\uf06e': '■', '\uf0fc': '✓', '\uf075': '◆', '\uf0a8': '◆', '\uf076': '❖', '\uf0b2': '□', '\uf0e0': '→', 'o': '○', '\u00b7': '•', '\u00a7': '▪' };

  /* 用 docx-preview 渲染，再把样式内联、把自动编号写成文字，得到可编辑且不依赖外部样式表的 HTML */
  async function importDocx(buf) {
    await QY.need('docxPreview');
    // 与编辑区同样的基础排版环境下计算样式，这样只需写出与默认值不同的属性；行距按 Word 的单倍行距估算
    const host = h('div', { class: 'wr-paper', style: { position: 'fixed', left: '-20000px', top: '0', width: '1200px', visibility: 'hidden', pointerEvents: 'none', lineHeight: '1.3', boxShadow: 'none' } });
    const styleHost = h('div'), body = h('div');
    host.append(styleHost, body);
    document.body.append(host);
    try {
      const parsed = await QY.lib.docxPreview.renderAsync(buf, body, styleHost, { className: 'docx', inWrapper: false, ignoreWidth: false, ignoreHeight: true, ignoreFonts: true, renderAltChunks: false, breakPages: true, ignoreLastRenderedPageBreaks: true, experimental: true, trimXmlDeclaration: true, useBase64URL: true, renderHeaders: false, renderFooters: false, renderFootnotes: true, renderEndnotes: true, renderComments: false, renderChanges: false });
      const sections = [...body.querySelectorAll(':scope > section')];
      if (sections.length > 1000 || body.querySelectorAll('*').length > 160000) throw new Error('文字文档过于复杂，请改用快速预览。');
      if (!sections.length) throw new Error('文档内容为空或无法解析');
      // 页面设置
      const page = {};
      const s0 = sections[0].style, toMm = (v) => { const n = parseFloat(v); if (!n) return null; return /pt$/.test(v) ? n * 0.352778 : /px$/.test(v) ? n * 0.264583 : /cm$/.test(v) ? n * 10 : /mm$/.test(v) ? n : /in$/.test(v) ? n * 25.4 : n * 0.352778; };
      const w = toMm(s0.width), mt = toMm(s0.paddingTop), mb = toMm(s0.paddingBottom), ml = toMm(s0.paddingLeft), mr = toMm(s0.paddingRight);
      if (w) page.w = Math.round(w * 10) / 10;
      if (mt != null) page.mt = Math.round(mt * 10) / 10; if (mb != null) page.mb = Math.round(mb * 10) / 10; if (ml != null) page.ml = Math.round(ml * 10) / 10; if (mr != null) page.mr = Math.round(mr * 10) / 10;
      // docx-preview 在忽略高度时不给出页高：按宽度匹配常见纸张
      if (page.w) { for (const k in PAGE_SIZES) { const [a, b] = PAGE_SIZES[k]; if (Math.abs(a - page.w) < 1.5) { page.h = b; break; } if (Math.abs(b - page.w) < 1.5) { page.h = a; break; } } if (!page.h) page.h = Math.round(page.w * 1.414); }

      // 标题样式（含中文 Word 里样式 id 为数字的情况）→ 记下对应的类名，稍后还原成 h1~h6
      const headingCls = {};
      try {
        ((parsed && parsed.stylesPart && parsed.stylesPart.styles) || []).forEach((st) => {
          const m = /^(?:heading|标题)\s*([1-6])$/i.exec(st.name || '') || /^heading([1-6])$/i.exec(st.id || '');
          if (m && st.id) headingCls['docx_' + String(st.id).replace(/[ .]+/g, '-').replace(/[&]+/g, 'and').toLowerCase()] = +m[1];
        });
      } catch (e) { /* 没有样式表时忽略 */ }
      const headings = [];
      body.querySelectorAll('p[class]').forEach((p) => { for (const c of p.classList) if (headingCls[c]) { headings.push([p, headingCls[c]]); break; } });

      // 1) 自动编号 → 文字
      const counters = {};
      const applyCounter = (str, set) => { if (!str || str === 'none') return; const parts = str.trim().split(/\s+/); for (let i = 0; i < parts.length; i++) { const name = parts[i]; let val = set ? 0 : 1; if (i + 1 < parts.length && /^-?\d+$/.test(parts[i + 1])) { val = parseInt(parts[++i], 10); } if (set) counters[name] = val; else counters[name] = (counters[name] || 0) + val; } };
      applyCounter(getComputedStyle(sections[0]).counterReset, true);
      const numbered = [];
      body.querySelectorAll('p[class*="docx-num-"]').forEach((p) => {
        const cs = getComputedStyle(p), bf = getComputedStyle(p, '::before');
        applyCounter(cs.counterSet, true);
        applyCounter(bf.counterIncrement, false);
        const content = bf.content;
        if (!content || content === 'none' || content === 'normal') return;
        let text = '';
        const re = /"((?:[^"\\]|\\.)*)"|counter\(\s*([^,)\s]+)\s*(?:,\s*([^)]+?)\s*)?\)/g;
        let m;
        while ((m = re.exec(content))) {
          if (m[1] != null) text += m[1].replace(/\\([0-9a-f]{1,6})\s?/gi, (x, c) => String.fromCodePoint(parseInt(c, 16))).replace(/\\(.)/g, '$1');
          else text += counterText(counters[m[2]] || 0, (m[3] || 'decimal').trim());
        }
        const symFont = /symbol|wingdings/i.test(bf.fontFamily);
        text = text.replace(/[\t\u00a0]+$/, '').replace(/[\uf000-\uf8ff]/g, (c) => SYMBOL_MAP[c] || '•');
        if (symFont) text = text.replace(/^./, (c) => SYMBOL_MAP[c] || c);
        if (!text.trim()) return;
        numbered.push({ p, text, color: bf.color, weight: bf.fontWeight, size: bf.fontSize, sym: symFont });
      });

      // 2) 读取所有元素的计算样式（此时类样式仍然生效）
      const INHERIT = ['fontFamily', 'fontSize', 'fontWeight', 'fontStyle', 'color', 'textAlign', 'lineHeight', 'textIndent', 'letterSpacing', 'whiteSpace'];
      const jobs = [];
      sections.forEach((sec) => {
        const art = sec.querySelector(':scope > article') || sec;
        const walk = (el, parentCs, top) => {
          const cs = getComputedStyle(el), st = {};
          for (const k of INHERIT) { if (cs[k] !== parentCs[k] || (top && k === 'lineHeight')) st[k] = cs[k]; }
          const fpx = parseFloat(cs.fontSize);
          if (st.fontSize) st.fontSize = Math.round(fpx * 0.75 * 2) / 2 + 'pt';
          if (st.lineHeight && /px$/.test(st.lineHeight)) st.lineHeight = String(Math.round(parseFloat(st.lineHeight) / fpx * 100) / 100);
          else if (st.lineHeight === 'normal') st.lineHeight = '1.3';
          if (st.whiteSpace && el.tagName !== 'SPAN' && el.tagName !== 'PRE') delete st.whiteSpace;
          if (cs.backgroundColor !== 'rgba(0, 0, 0, 0)' && cs.backgroundColor !== 'transparent') st.backgroundColor = cs.backgroundColor;
          if (cs.textDecorationLine && cs.textDecorationLine !== 'none') st.textDecoration = cs.textDecorationLine;
          if (cs.verticalAlign !== 'baseline') st.verticalAlign = cs.verticalAlign;
          const disp = cs.display;
          if (disp === 'block' || disp === 'list-item' || disp === 'table' || disp === 'table-cell') {
            for (const side of ['Top', 'Right', 'Bottom', 'Left']) {
              const mg = cs['margin' + side]; if (disp !== 'table-cell' && mg !== '0px' && mg !== 'auto') st['margin' + side] = mg;
              const pd = cs['padding' + side]; if (pd !== '0px') st['padding' + side] = pd;
              if (cs['border' + side + 'Style'] !== 'none' && parseFloat(cs['border' + side + 'Width']) > 0) st['border' + side] = cs['border' + side + 'Width'] + ' ' + cs['border' + side + 'Style'] + ' ' + cs['border' + side + 'Color'];
            }
            if (disp === 'list-item') { st.display = 'list-item'; st.listStyleType = cs.listStyleType; st.listStylePosition = 'inside'; }
          }
          if (el.tagName === 'TABLE') { st.borderCollapse = cs.borderCollapse; if (cs.marginLeft === cs.marginRight && parseFloat(cs.marginLeft) > 2) { st.marginLeft = 'auto'; st.marginRight = 'auto'; } }
          jobs.push([el, st]);
          for (const ch of el.children) walk(ch, cs, false);
        };
        const acs = getComputedStyle(art);
        for (const ch of art.children) walk(ch, acs, true);
      });

      // 3) 写回内联样式，去掉类名
      jobs.forEach(([el, st]) => {
        el.removeAttribute('class'); el.removeAttribute('id');
        for (const k in st) { try { el.style[k] = st[k]; } catch (e) { /* 忽略无法设置的属性 */ } }
        if (el.style.position === 'absolute' || el.style.position === 'fixed') { el.style.position = ''; el.style.left = ''; el.style.top = ''; }
        if (el.tagName === 'P' && !el.firstChild) el.append(document.createElement('br'));
      });
      numbered.forEach((n) => {
        const span = document.createElement('span');
        span.textContent = n.text + '\u2002';
        if (n.color) span.style.color = n.color;
        if (n.weight && n.weight !== getComputedStyle(n.p).fontWeight) span.style.fontWeight = n.weight;
        n.p.insertBefore(span, n.p.firstChild);
        n.p.style.display = ''; n.p.style.listStyleType = ''; n.p.style.listStylePosition = '';
      });
      headings.forEach(([p, lv]) => {
        const hd = document.createElement('h' + lv);
        hd.style.cssText = p.style.cssText;
        while (p.firstChild) hd.append(p.firstChild);
        p.replaceWith(hd);
      });
      const frag = document.createDocumentFragment();
      sections.forEach((sec, i) => {
        if (i > 0) frag.append(h('div', { class: 'page-break', contentEditable: 'false' }));
        const art = sec.querySelector(':scope > article') || sec;
        while (art.firstChild) frag.append(art.firstChild);
      });
      const out = document.createElement('div');
      out.append(frag);
      return { html: await sanitize(out.innerHTML), page };
    } finally { host.remove(); }
  }

  async function sanitize(html) {
    await QY.need('purify');
    const clean = window.DOMPurify.sanitize(html, {
      ALLOWED_TAGS: ['p','h1','h2','h3','h4','h5','h6','div','span','br','hr','a','img','b','strong','i','em','font','u','s','strike','del','ins','sub','sup','small','mark','pre','code','blockquote','ol','ul','li','table','thead','tbody','tfoot','tr','th','td','colgroup','col','caption','center'],
      ALLOWED_ATTR: ['style','class','href','src','alt','title','width','height','align','color','size','face','rowspan','colspan','span','start','type','dir','valign','border','cellpadding','cellspacing'],
      ALLOW_DATA_ATTR: false, ALLOW_ARIA_ATTR: false, RETURN_DOM_FRAGMENT: true,
    });
    const root = document.createElement('div');
    root.append(clean);
    for (const el of root.querySelectorAll('*')) {
      const pageBreak = el.tagName === 'DIV' && el.classList.contains('page-break');
      el.removeAttribute('class');
      if (pageBreak) el.className = 'page-break';
      if (el.tagName === 'A' && /^(?:https?:\/\/|mailto:|tel:|#)/i.test(el.getAttribute('href') || '')) {
        el.target='_blank'; el.rel='noopener noreferrer';
      } else el.removeAttribute('href');
      if (el.tagName === 'IMG') {
        if (!/^data:image\/(?:png|jpe?g|webp|gif|bmp);base64,/i.test(el.getAttribute('src') || '')) {
          el.replaceWith(document.createTextNode(el.alt || '')); continue;
        }
      } else el.removeAttribute('src');
      if (!el.hasAttribute('style')) continue;
      const retained = {};
      for (const name of el.style) {
        if (!/^(?:font[-a-z]*|color|background-color|text-(?:align|decoration[-a-z]*|indent)|word-spacing|letter-spacing|line-height|white-space|vertical-align|border[-a-z]*|padding[-a-z]*|margin[-a-z]*|(?:min-|max-)?(?:width|height)|list-style-(?:type|position))$/.test(name)) continue;
        const value = el.style.getPropertyValue(name);
        if (!/(?:url|var|expression|image-set)\s*\(/i.test(value)) retained[name] = value;
      }
      el.removeAttribute('style');
      for (const [name,value] of Object.entries(retained)) el.style.setProperty(name, value);
    }
    return root.innerHTML;
  }

  const TEMPLATES = {
    meeting: () => `<h1 style="text-align:center">会议纪要</h1>
<table style="border-collapse:collapse;width:100%"><tbody>
<tr><td style="${TABLE_TD};width:18%;background:#f3f4f6"><b>会议主题</b></td><td style="${TABLE_TD}" colspan="3"><br></td></tr>
<tr><td style="${TABLE_TD};background:#f3f4f6"><b>会议时间</b></td><td style="${TABLE_TD};width:32%">${new Date().toLocaleDateString('zh-CN')}</td><td style="${TABLE_TD};width:18%;background:#f3f4f6"><b>会议地点</b></td><td style="${TABLE_TD}"><br></td></tr>
<tr><td style="${TABLE_TD};background:#f3f4f6"><b>主持人</b></td><td style="${TABLE_TD}"><br></td><td style="${TABLE_TD};background:#f3f4f6"><b>记录人</b></td><td style="${TABLE_TD}"><br></td></tr>
<tr><td style="${TABLE_TD};background:#f3f4f6"><b>参会人员</b></td><td style="${TABLE_TD}" colspan="3"><br></td></tr>
</tbody></table>
<h2>一、会议议题</h2><ol><li>议题一</li><li>议题二</li></ol>
<h2>二、讨论内容</h2><p>在这里记录各项议题的讨论要点。</p>
<h2>三、会议决议</h2><ol><li>决议事项</li></ol>
<h2>四、待办事项</h2>
<table style="border-collapse:collapse;width:100%"><tbody>
<tr><td style="${TABLE_TD};background:#f3f4f6;width:10%"><b>序号</b></td><td style="${TABLE_TD};background:#f3f4f6"><b>事项</b></td><td style="${TABLE_TD};background:#f3f4f6;width:18%"><b>负责人</b></td><td style="${TABLE_TD};background:#f3f4f6;width:20%"><b>完成时间</b></td></tr>
<tr><td style="${TABLE_TD}">1</td><td style="${TABLE_TD}"><br></td><td style="${TABLE_TD}"><br></td><td style="${TABLE_TD}"><br></td></tr>
<tr><td style="${TABLE_TD}">2</td><td style="${TABLE_TD}"><br></td><td style="${TABLE_TD}"><br></td><td style="${TABLE_TD}"><br></td></tr>
</tbody></table><p><br></p>`,
    notice: () => `<p><br></p><h1 style="text-align:center;font-family:黑体,SimHei">关于××××的通知</h1><p><br></p>
<p>各部门：</p>
<p style="text-indent:2em">为了××××，根据××××的要求，现将有关事项通知如下：</p>
<p style="text-indent:2em"><b>一、时间安排</b></p><p style="text-indent:2em">请在此填写具体时间。</p>
<p style="text-indent:2em"><b>二、有关要求</b></p><p style="text-indent:2em">请在此填写具体要求。</p>
<p style="text-indent:2em"><b>三、联系方式</b></p><p style="text-indent:2em">联系人：×××　电话：××××××××</p>
<p style="text-indent:2em">特此通知。</p><p><br></p><p><br></p>
<p style="text-align:right">××××部门　　</p><p style="text-align:right">${new Date().getFullYear()}年${new Date().getMonth() + 1}月${new Date().getDate()}日　　</p>`,
    resume: () => `<h1 style="margin-bottom:0">姓名</h1><p style="color:#555">求职意向：××××　｜　电话：138-0000-0000　｜　邮箱：name@example.com　｜　城市：××</p><hr>
<h3 style="color:#1a5fd0">教育背景</h3><p><b>××大学</b>　××专业　本科　<span style="color:#777">2018.09 – 2022.06</span></p><ul><li>主修课程：××、××、××</li><li>GPA 3.7/4.0，获校级奖学金</li></ul>
<h3 style="color:#1a5fd0">工作经历</h3><p><b>××公司</b>　××岗位　<span style="color:#777">2022.07 – 至今</span></p><ul><li>负责××，完成××，使××提升 30%</li><li>主导××项目，协调 5 人团队按期交付</li></ul>
<h3 style="color:#1a5fd0">项目经验</h3><p><b>××项目</b>　<span style="color:#777">2023.03 – 2023.09</span></p><ul><li>项目描述与个人职责</li><li>取得的成果</li></ul>
<h3 style="color:#1a5fd0">专业技能</h3><ul><li>熟练使用××、××</li><li>英语 CET-6，可阅读英文技术文档</li></ul>
<h3 style="color:#1a5fd0">自我评价</h3><p>认真负责，善于沟通，具备良好的学习能力和团队协作精神。</p>`,
    leave: () => `<p><br></p><h1 style="text-align:center">请 假 条</h1><p><br></p>
<p>尊敬的领导：</p>
<p style="text-indent:2em">本人因××××，需请假 × 天，自 ${new Date().getFullYear()} 年 × 月 × 日至 × 月 × 日。请假期间的工作已交接给×××同事，如有紧急事项可通过电话联系。</p>
<p style="text-indent:2em">恳请批准！</p><p><br></p><p><br></p>
<p style="text-align:right">请假人：×××　　</p><p style="text-align:right">${new Date().getFullYear()}年${new Date().getMonth() + 1}月${new Date().getDate()}日　　</p>`,
  };

  class Writer {
    constructor(tab) {
      this.tab = tab;
      this.page = { size: 'A4', w: 210, h: 297, mt: 25.4, mb: 25.4, ml: 31.8, mr: 31.8, header: '', pageNum: false };
      this.zoom = 1;
      this.hist = []; this.hi = -1;
      if (!cssInjected) { cssInjected = true; document.head.append(h('style', { text: contentCss('.wr-paper') })); }
      this.build();
    }

    build() {
      const el = this.tab.el;
      this.toolbar = h('div', { class: 'toolbar' });
      this.paper = h('div', { class: 'wr-paper', contentEditable: 'true', spellcheck: false });
      this.imgBox = h('div', { class: 'img-box' }, h('div', { class: 'img-handle' }));
      this.canvas = h('div', { class: 'wr-canvas' }, h('div', { class: 'wr-pagewrap' }, this.paper), this.imgBox);
      this.outline = h('div', { class: 'side-body' });
      this.outlinePanel = h('aside', { class: 'side-panel wr-outline', hidden: true }, h('div', { class: 'side-head' }, '文档导航', h('button', { class: 'dlg-x', onClick: () => this.toggleOutline() }, QY.icon('x', 14))), this.outline);
      this.stat = h('span', {});
      this.zv = h('span', { class: 'zv', text: '100%' });
      el.append(this.toolbar, h('div', { class: 'wr-body' }, this.outlinePanel, this.canvas),
        h('div', { class: 'statusbar' }, this.stat, h('span', { class: 'grow' }),
          h('div', { class: 'zoom-ctl' }, h('button', { title: '缩小', onClick: () => this.setZoom(this.zoom - 0.1) }, '−'), this.zv, h('button', { title: '放大', onClick: () => this.setZoom(this.zoom + 0.1) }, '+'), h('button', { title: '适合页宽', onClick: () => this.setZoom('fit') }, '适合页宽'))));
      this.buildToolbar();
      this.bind();
      this.applyPage();
    }

    buildToolbar() {
      const b = (o) => tb.btn(o), T = this.toolbar, ui = (this.ui = {});
      const cmd = (c, v) => () => this.exec(c, v);
      ui.block = tb.dropdown({ title: '段落样式', width: 82, value: 'p', items: BLOCKS.map(([value, label]) => ({ value, label, style: value === 'p' ? null : { fontWeight: /^h/.test(value) ? '700' : '400' } })), onPick: (v) => this.exec('formatBlock', '<' + v + '>') });
      ui.font = tb.dropdown({ title: '字体', width: 104, value: '', items: FONTS.map(([value, label]) => ({ value, label, style: { fontFamily: value || 'inherit' } })), onPick: (v) => this.setFont(v) });
      ui.size = tb.dropdown({ title: '字号', width: 62, value: 10.5, items: SIZES.map(([label, value]) => ({ value, label })), onPick: (v) => this.setFontSize(v) });
      T.append(
        tb.group(b({ icon: 'save', title: '保存 (Ctrl+S)', onClick: () => this.save() }),
          b({ icon: 'download', title: '导出 / 打印', caret: true, onClick: (e, btn) => QY.menu(btn, [
            { label: '另存为 Word 文档 (.docx)', onClick: () => this.save(true) },
            { label: '导出为 PDF（通过打印）', icon: 'pdf', onClick: () => this.print(true) },
            { label: '导出为网页 (.html)', onClick: () => QY.exportFlow(this.tab, 'html', () => new Blob([this.toHTML()], { type: 'text/html' })) },
            { label: '导出为纯文本 (.txt)', onClick: () => QY.exportFlow(this.tab, 'txt', () => new Blob([this.paper.innerText], { type: 'text/plain' })) },
            { sep: true }, { label: '打印…', icon: 'print', hint: 'Ctrl+P', onClick: () => this.print() }]) }),
          b({ icon: 'undo', title: '撤销 (Ctrl+Z)', onClick: () => this.undo() }), b({ icon: 'redo', title: '重做 (Ctrl+Y)', onClick: () => this.redo() }),
          (ui.painter = b({ icon: 'brush', title: '格式刷：先选中带格式的文字，点此按钮，再选中要应用的文字', onClick: () => this.formatPainter() }))),
        tb.sep(),
        tb.group(ui.block, ui.font, ui.size),
        tb.sep(),
        tb.group(
          (ui.bold = b({ glyph: '<b>B</b>', title: '加粗 (Ctrl+B)', onClick: cmd('bold') })), (ui.italic = b({ glyph: '<i>I</i>', title: '斜体 (Ctrl+I)', onClick: cmd('italic') })),
          (ui.underline = b({ glyph: '<u>U</u>', title: '下划线 (Ctrl+U)', onClick: cmd('underline') })), (ui.strikeThrough = b({ glyph: '<s>S</s>', title: '删除线', onClick: cmd('strikeThrough') })),
          (ui.superscript = b({ glyph: 'x<sup>2</sup>', title: '上标', onClick: cmd('superscript') })), (ui.subscript = b({ glyph: 'x<sub>2</sub>', title: '下标', onClick: cmd('subscript') })),
          tb.color({ glyph: 'A', title: '文字颜色', value: '#e03131', none: '自动（黑色）', onPick: (c) => this.exec('foreColor', c || '#000000') }),
          tb.color({ glyph: '<span style="background:#ffec99;padding:0 2px">ab</span>', title: '突出显示', value: '#ffec99', none: '无底色', onPick: (c) => this.exec('hiliteColor', c || 'transparent') }),
          b({ icon: 'eraser', title: '清除格式', onClick: () => { this.exec('removeFormat'); } })),
        tb.sep(),
        tb.group(
          (ui.justifyLeft = b({ icon: 'alignLeft', title: '左对齐', onClick: cmd('justifyLeft') })), (ui.justifyCenter = b({ icon: 'alignCenter', title: '居中', onClick: cmd('justifyCenter') })),
          (ui.justifyRight = b({ icon: 'alignRight', title: '右对齐', onClick: cmd('justifyRight') })), (ui.justifyFull = b({ icon: 'alignJustify', title: '两端对齐', onClick: cmd('justifyFull') })),
          b({ glyph: '↕', title: '行距与段落间距', caret: true, onClick: (e, btn) => QY.menu(btn, [
            { header: '行距' }, ...[1, 1.15, 1.5, 1.75, 2, 2.5, 3].map((v) => ({ label: v + ' 倍', onClick: () => this.blockStyle({ lineHeight: String(v) }) })),
            { sep: true }, { header: '段落间距' },
            { label: '段前加 0.5 行', onClick: () => this.blockStyle({ marginTop: '0.5em' }) }, { label: '段后加 0.5 行', onClick: () => this.blockStyle({ marginBottom: '0.5em' }) }, { label: '取消段前段后间距', onClick: () => this.blockStyle({ marginTop: '', marginBottom: '' }) },
            { sep: true }, { label: '首行缩进 2 字符', onClick: () => this.blockStyle({ textIndent: '2em' }) }, { label: '取消首行缩进', onClick: () => this.blockStyle({ textIndent: '' }) }]) }),
          (ui.insertUnorderedList = b({ icon: 'listUl', title: '项目符号', onClick: cmd('insertUnorderedList') })), (ui.insertOrderedList = b({ icon: 'listOl', title: '编号', onClick: cmd('insertOrderedList') })),
          b({ icon: 'outdent', title: '减少缩进', onClick: cmd('outdent') }), b({ icon: 'indent', title: '增加缩进', onClick: cmd('indent') })),
        tb.sep(),
        tb.group(
          b({ icon: 'table', title: '表格', caret: true, onClick: (e, btn) => this.tableMenu(btn) }),
          b({ icon: 'image', title: '插入图片', onClick: () => this.insertImage() }),
          b({ icon: 'link', title: '插入链接', onClick: () => this.insertLink() }),
          b({ glyph: 'Ω', title: '更多插入', caret: true, onClick: (e, btn) => QY.menu(btn, [
            { label: '分页符', icon: 'break', hint: 'Ctrl+Enter', onClick: () => this.insertPageBreak() }, { label: '水平线', onClick: () => this.exec('insertHorizontalRule') },
            { label: '当前日期', onClick: () => { const d = new Date(); this.exec('insertText', d.getFullYear() + '年' + (d.getMonth() + 1) + '月' + d.getDate() + '日'); } },
            { label: '当前时间', onClick: () => this.exec('insertText', new Date().toLocaleTimeString('zh-CN', { hour: '2-digit', minute: '2-digit' })) },
            { label: '特殊符号…', onClick: () => this.symbolPicker(btn) }]) })),
        tb.sep(),
        tb.group(
          b({ icon: 'search', title: '查找和替换 (Ctrl+F)', onClick: () => this.findReplace() }),
          b({ icon: 'layout', title: '页面设置', onClick: () => this.pageSetup() }),
          (ui.outline = b({ icon: 'notes', title: '文档导航（标题大纲）', onClick: () => this.toggleOutline() }))));
    }

    /* ---------- 选区 ---------- */
    saveSel() { const s = getSelection(); if (s.rangeCount && this.paper.contains(s.anchorNode)) this.range = s.getRangeAt(0).cloneRange(); }
    restoreSel() {
      this.paper.focus({ preventScroll: true });
      const s = getSelection();
      if (this.range && this.paper.contains(this.range.startContainer)) { s.removeAllRanges(); s.addRange(this.range); }
      else if (!s.rangeCount || !this.paper.contains(s.anchorNode)) { const r = document.createRange(); r.selectNodeContents(this.paper); r.collapse(false); s.removeAllRanges(); s.addRange(r); }
    }
    pathOf(node) { const p = []; while (node && node !== this.paper) { const par = node.parentNode; if (!par) return null; p.unshift(Array.prototype.indexOf.call(par.childNodes, node)); node = par; } return node ? p : null; }
    nodeAt(path) { let n = this.paper; for (const i of path) { n = n.childNodes[i]; if (!n) return null; } return n; }
    selState() { const s = getSelection(); if (!s.rangeCount || !this.paper.contains(s.anchorNode)) return null; const r = s.getRangeAt(0); const a = this.pathOf(r.startContainer), b = this.pathOf(r.endContainer); return a && b ? { a, ao: r.startOffset, b, bo: r.endOffset } : null; }
    applySel(st) {
      if (!st) return;
      const a = this.nodeAt(st.a), b = this.nodeAt(st.b);
      if (!a || !b) return;
      try { const r = document.createRange(); r.setStart(a, Math.min(st.ao, a.nodeType === 3 ? a.length : a.childNodes.length)); r.setEnd(b, Math.min(st.bo, b.nodeType === 3 ? b.length : b.childNodes.length)); const s = getSelection(); s.removeAllRanges(); s.addRange(r); this.range = r.cloneRange(); } catch (e) { /* 选区失效时忽略 */ }
    }
    blocksInSel() {
      const s = getSelection();
      if (!s.rangeCount) return [];
      const r = s.getRangeAt(0), out = [];
      const isB = (n) => n.nodeType === 1 && /^(P|H[1-6]|LI|BLOCKQUOTE|PRE|DIV|TD|TH)$/.test(n.tagName) && n !== this.paper;
      const up = (n) => { while (n && n !== this.paper && !isB(n)) n = n.parentNode; return n && n !== this.paper ? n : null; };
      const first = up(r.startContainer);
      if (r.collapsed) return first ? [first] : [];
      const all = this.paper.querySelectorAll('p,h1,h2,h3,h4,h5,h6,li,blockquote,pre,div');
      for (const el of all) { if (el.classList.contains('page-break')) continue; if (r.intersectsNode(el) && ![...el.children].some((c) => isB(c) && r.intersectsNode(c))) out.push(el); }
      return out.length ? out : first ? [first] : [];
    }

    /* ---------- 命令 ---------- */
    exec(cmd, val) {
      this.restoreSel();
      this.flush();
      try { document.execCommand('styleWithCSS', false, true); } catch (e) {}
      document.execCommand(cmd, false, val == null ? null : val);
      if (cmd === 'removeFormat') { this.blocksInSel().forEach((el) => { el.style.textAlign = ''; el.style.textIndent = ''; el.style.lineHeight = ''; }); }
      this.afterChange();
    }
    setFont(v) { this.exec('fontName', v || 'inherit'); }
    setFontSize(pt) {
      this.restoreSel(); this.flush();
      try { document.execCommand('styleWithCSS', false, true); } catch (e) {}
      const s = getSelection();
      if (s.isCollapsed) { // 没有选中文字：作用于整个段落
        this.blocksInSel().forEach((el) => { el.style.fontSize = pt + 'pt'; el.querySelectorAll('[style*="font-size"]').forEach((x) => { x.style.fontSize = ''; }); });
      } else {
        document.execCommand('fontSize', false, '7');
        this.paper.querySelectorAll('font[size="7"]').forEach((f) => { const sp = document.createElement('span'); sp.style.fontSize = pt + 'pt'; while (f.firstChild) sp.append(f.firstChild); f.replaceWith(sp); });
        this.paper.querySelectorAll('[style*="xxx-large"]').forEach((sp) => { sp.style.fontSize = pt + 'pt'; sp.querySelectorAll('[style*="font-size"]').forEach((x) => { x.style.fontSize = ''; }); });
      }
      this.afterChange();
    }
    blockStyle(st) {
      this.restoreSel(); this.flush();
      this.blocksInSel().forEach((el) => { for (const k in st) el.style[k] = st[k]; });
      this.afterChange();
    }
    insertHTML(html) { this.exec('insertHTML', html); }
    insertPageBreak() { this.insertHTML('<div class="page-break" contenteditable="false"></div><p><br></p>'); }
    async insertImage(dataUrl) {
      this.saveSel();
      const src = dataUrl || (await QY.pickImage());
      if (!src) return;
      let w = '';
      try { const im = await QY.loadImage(src); const maxW = (this.page.w - this.page.ml - this.page.mr) * 96 / 25.4; if (im.naturalWidth > maxW) w = ' style="width:' + Math.round(maxW) + 'px"'; } catch (e) { QY.toast('图片无法读取', 'error'); return; }
      this.insertHTML('<img src="' + QY.esc(src) + '"' + w + '>');
    }
    async insertLink() {
      this.saveSel();
      const s = getSelection();
      const a = s.anchorNode && (s.anchorNode.nodeType === 1 ? s.anchorNode : s.anchorNode.parentNode).closest('a');
      const v = await QY.form('链接', [{ key: 'text', label: '显示文字', value: a ? a.textContent : s.toString() }, { key: 'url', label: '网址', value: a ? a.getAttribute('href') : 'https://' }, a ? { key: 'remove', label: '移除这个链接', type: 'checkbox' } : null].filter(Boolean));
      if (!v) return;
      this.restoreSel();
      v.url=v.url.trim();
      if (!v.remove && !/^(?:https?:\/\/|mailto:|tel:)[^\s]+$/i.test(v.url)) {
        QY.toast('请输入完整网址，例如 https://example.com'); return;
      }
      if (a) { this.flush(); if (v.remove) { a.replaceWith(...a.childNodes); } else { a.setAttribute('href', v.url); if (v.text) a.textContent = v.text; } this.afterChange(); return; }
      this.insertHTML('<a href="' + QY.esc(v.url) + '" target="_blank" rel="noopener">' + QY.esc(v.text || v.url) + '</a>');
    }
    symbolPicker(anchor) {
      const grid = h('div', { class: 'sym-grid' }, [...SYMBOLS].map((ch) => h('button', { text: ch, onClick: () => this.exec('insertText', ch) })));
      QY.popover(anchor, grid);
    }
    formatPainter() {
      if (this.painter) { this.painter = null; this.ui.painter.classList.remove('on'); return; }
      this.restoreSel();
      const s = getSelection();
      const node = s.anchorNode && (s.anchorNode.nodeType === 1 ? s.anchorNode : s.anchorNode.parentNode);
      if (!node || !this.paper.contains(node)) return;
      const cs = getComputedStyle(node);
      let bg = null, u = false, st = false;
      for (let n = node; n && n !== this.paper; n = n.parentNode) { const c = getComputedStyle(n); if (!bg && c.backgroundColor !== 'rgba(0, 0, 0, 0)' && !/^(TD|TH|P|DIV|H\d|LI)$/.test(n.tagName)) bg = c.backgroundColor; if (/underline/.test(c.textDecorationLine)) u = true; if (/line-through/.test(c.textDecorationLine)) st = true; }
      this.painter = { fontFamily: cs.fontFamily, fontSize: cs.fontSize, fontWeight: cs.fontWeight, fontStyle: cs.fontStyle, color: cs.color, backgroundColor: bg || '', textDecoration: [u ? 'underline' : '', st ? 'line-through' : ''].join(' ').trim() };
      this.ui.painter.classList.add('on');
      QY.toast('格式已拾取，现在选中要套用格式的文字');
    }
    applyPainter() {
      const p = this.painter, s = getSelection();
      if (!p || s.isCollapsed || !this.paper.contains(s.anchorNode)) return;
      this.painter = null; this.ui.painter.classList.remove('on');
      this.flush();
      document.execCommand('removeFormat');
      document.execCommand('fontSize', false, '7');
      const apply = (el) => { el.style.fontSize = Math.round(parseFloat(p.fontSize) * 0.75 * 2) / 2 + 'pt'; el.style.fontFamily = p.fontFamily; el.style.fontWeight = p.fontWeight; el.style.fontStyle = p.fontStyle; el.style.color = p.color; el.style.backgroundColor = p.backgroundColor; el.style.textDecoration = p.textDecoration; };
      this.paper.querySelectorAll('font[size="7"]').forEach((f) => { const sp = document.createElement('span'); while (f.firstChild) sp.append(f.firstChild); f.replaceWith(sp); apply(sp); });
      this.paper.querySelectorAll('[style*="xxx-large"]').forEach(apply);
      this.afterChange();
    }

    /* ---------- 表格 ---------- */
    curCell() { const s = getSelection(); if (!s.rangeCount) return null; let n = s.anchorNode; n = n && (n.nodeType === 1 ? n : n.parentNode); const c = n && n.closest && n.closest('td,th'); return c && this.paper.contains(c) ? c : null; }
    tableMenu(btn) {
      this.saveSel();
      const cell = this.curCell();
      const op = (fn) => () => { this.restoreSel(); const c = this.curCell(); if (!c) return; this.flush(); fn(c, c.parentNode, c.closest('table')); this.afterChange(); };
      const newCell = (like) => { const td = document.createElement(like.tagName); td.style.cssText = like.style.cssText; td.style.width = ''; td.innerHTML = '<br>'; return td; };
      const colIdx = (c) => { let i = 0; for (let x = c.previousElementSibling; x; x = x.previousElementSibling) i += x.colSpan || 1; return i; };
      const cellAt = (tr, idx) => { let i = 0; for (const c of tr.cells) { if (i >= idx) return c; i += c.colSpan || 1; } return null; };
      const addRow = (after) => op((c, tr) => { const row = document.createElement('tr'); [...tr.cells].forEach((x) => { const n = newCell(x); n.colSpan = x.colSpan; row.append(n); }); tr.parentNode.insertBefore(row, after ? tr.nextSibling : tr); });
      const addCol = (after) => op((c, tr, table) => { const idx = colIdx(c) + (after ? (c.colSpan || 1) : 0); [...table.rows].forEach((r) => { const ref = cellAt(r, idx); const like = ref || r.cells[r.cells.length - 1]; if (like) r.insertBefore(newCell(like), ref); }); table.querySelectorAll('col').forEach((col) => { col.style.width = ''; }); });
      QY.menu(btn, [
        { label: '插入表格…', icon: 'table', onClick: () => this.gridPicker(btn) },
        { sep: true },
        { label: '在上方插入行', disabled: !cell, onClick: addRow(false) }, { label: '在下方插入行', disabled: !cell, onClick: addRow(true) },
        { label: '在左侧插入列', disabled: !cell, onClick: addCol(false) }, { label: '在右侧插入列', disabled: !cell, onClick: addCol(true) },
        { sep: true },
        { label: '单元格底色…', disabled: !cell, onClick: () => QY.colorPicker(btn, (col) => { this.restoreSel(); const c = this.curCell(); if (!c) return; this.flush(); c.style.backgroundColor = col || ''; this.afterChange(); }, { none: '无底色' }) },
        { label: '表格居中 / 靠左', disabled: !cell, onClick: op((c, tr, table) => { const centered = table.style.marginLeft === 'auto'; table.style.marginLeft = centered ? '' : 'auto'; table.style.marginRight = centered ? '' : 'auto'; }) },
        { label: '表格宽度铺满页面', disabled: !cell, onClick: op((c, tr, table) => { table.style.width = '100%'; }) },
        { sep: true },
        { label: '删除当前行', danger: true, disabled: !cell, onClick: op((c, tr, table) => { if (table.rows.length <= 1) table.remove(); else tr.remove(); }) },
        { label: '删除当前列', danger: true, disabled: !cell, onClick: op((c, tr, table) => { const idx = colIdx(c); if ((table.rows[0] ? [...table.rows[0].cells].reduce((a, x) => a + (x.colSpan || 1), 0) : 0) <= 1) { table.remove(); return; } [...table.rows].forEach((r) => { const x = cellAt(r, idx); if (x) { if ((x.colSpan || 1) > 1) x.colSpan -= 1; else x.remove(); } }); }) },
        { label: '删除整个表格', danger: true, disabled: !cell, onClick: op((c, tr, table) => table.remove()) },
      ]);
    }
    gridPicker(anchor) {
      const N = 8, label = h('div', { class: 'grid-pick-label', text: '移动鼠标选择行列数' });
      const cells = [];
      const grid = h('div', { class: 'grid-pick' });
      for (let r = 0; r < N; r++) for (let c = 0; c < 10; c++) {
        const d = h('i', { onMouseenter: () => { cells.forEach((x) => x.el.classList.toggle('on', x.r <= r && x.c <= c)); label.textContent = (r + 1) + ' 行 × ' + (c + 1) + ' 列'; }, onClick: () => { QY.closePopover(); this.insertTable(r + 1, c + 1); } });
        cells.push({ el: d, r, c }); grid.append(d);
      }
      QY.popover(anchor, h('div', { class: 'grid-pick-wrap' }, grid, label));
    }
    insertTable(rows, cols) {
      let html = '<table style="border-collapse:collapse;width:100%"><tbody>';
      for (let r = 0; r < rows; r++) { html += '<tr>'; for (let c = 0; c < cols; c++) html += '<td style="' + TABLE_TD + ';width:' + (100 / cols).toFixed(2) + '%"><br></td>'; html += '</tr>'; }
      this.insertHTML(html + '</tbody></table><p><br></p>');
    }

    /* ---------- 历史记录 ---------- */
    record() {
      const html = this.paper.innerHTML;
      if (this.hi >= 0 && this.hist[this.hi].html === html) { this.hist[this.hi].sel = this.selState(); return; }
      this.hist.length = this.hi + 1;
      this.hist.push({ html, sel: this.selState() });
      let total = 0; for (const x of this.hist) total += x.html.length;
      while (this.hist.length > 150 || (total > 6e7 && this.hist.length > 3)) total -= this.hist.shift().html.length;
      this.hi = this.hist.length - 1;
    }
    flush() { clearTimeout(this._rt); this._rt = null; this.record(); }
    afterChange() { this.flush(); this.tab.setDirty(); this.refresh(); this.saveSel(); }
    undo() { this.flush(); if (this.hi <= 0) return; this.hi--; this.restoreHist(); }
    redo() { this.flush(); if (this.hi >= this.hist.length - 1) return; this.hi++; this.restoreHist(); }
    restoreHist() { const x = this.hist[this.hi]; this.paper.innerHTML = x.html; this.paper.focus({ preventScroll: true }); this.applySel(x.sel); this.tab.setDirty(); this.refresh(); }

    /* ---------- 事件 ---------- */
    bind() {
      const p = this.paper;
      p.addEventListener('input', () => {
        this.tab.setDirty();
        if (!this._rt) this._rt = setTimeout(() => { this._rt = null; this.record(); }, 600);
        this.refreshSoon();
        if (!p.firstChild) p.innerHTML = '<p><br></p>';
      });
      p.addEventListener('beforeinput', (e) => { if (e.inputType === 'historyUndo') { e.preventDefault(); this.undo(); } else if (e.inputType === 'historyRedo') { e.preventDefault(); this.redo(); } });
      p.addEventListener('keydown', (e) => {
        const ctrl = e.ctrlKey || e.metaKey;
        if (ctrl && !e.altKey) {
          const k = e.key.toLowerCase();
          if (k === 'z') { e.preventDefault(); if (e.shiftKey) this.redo(); else this.undo(); }
          else if (k === 'y') { e.preventDefault(); this.redo(); }
          else if (k === 'f' || k === 'h') { e.preventDefault(); this.findReplace(); }
          else if (k === 'k') { e.preventDefault(); this.insertLink(); }
          else if (e.key === 'Enter') { e.preventDefault(); this.insertPageBreak(); }
          else if (k === 'b' || k === 'i' || k === 'u') { e.preventDefault(); this.exec({ b: 'bold', i: 'italic', u: 'underline' }[k]); }
        } else if (e.key === 'Tab') {
          e.preventDefault();
          const cell = this.curCell();
          if (cell) { // 表格里 Tab 跳到下一个单元格
            const all = [...cell.closest('table').querySelectorAll('td,th')], i = all.indexOf(cell) + (e.shiftKey ? -1 : 1);
            if (all[i]) { const r = document.createRange(); r.selectNodeContents(all[i]); r.collapse(false); const s = getSelection(); s.removeAllRanges(); s.addRange(r); }
          } else {
            const blk = this.blocksInSel()[0];
            if (blk && blk.tagName === 'LI') this.exec(e.shiftKey ? 'outdent' : 'indent'); else this.exec('insertText', '\u3000\u3000');
          }
        }
      });
      p.addEventListener('drop', e => {
        // Prevent unsanitized external HTML from reaching contentEditable.
        if (e.dataTransfer?.types.includes('text/html') || e.dataTransfer?.types.includes('text/uri-list')) {
          e.preventDefault();
          const text = e.dataTransfer.getData('text/plain');
          if (text) this.exec('insertText', text);
        }
      });
      p.addEventListener('paste', async (e) => {
        const dt = e.clipboardData;
        if (!dt) return;
        const img = [...dt.files].find((f) => /^image\//.test(f.type));
        const html = dt.getData('text/html');
        if (img && !html) { e.preventDefault(); this.insertImage(await QY.blobToDataURL(img)); return; }
        if (html) {
          e.preventDefault();
          this.saveSel();
          let clean = await sanitize(html);
          const box = document.createElement('div');
          box.innerHTML = clean;
          box.querySelectorAll('*').forEach((el) => { el.removeAttribute('class'); const st = el.getAttribute('style'); if (st) { const kept = st.split(';').filter((d) => d.trim() && !/^\s*(mso-|-webkit-|font-variant|orphans|widows|word-spacing|text-transform|letter-spacing|white-space|text-decoration-(style|color|thickness)|caret-color|tab-stops|page-break|background-image|position|float|z-index)/i.test(d)).join(';'); if (kept) el.setAttribute('style', kept); else el.removeAttribute('style'); } });
          box.querySelectorAll('o\\:p,meta,title').forEach((el) => el.remove());
          this.insertHTML(box.innerHTML);
        }
      });
      p.addEventListener('click', (e) => {
        if (e.target.tagName === 'IMG') this.selectImage(e.target); else this.hideImgBox();
        const a = e.target.closest('a');
        if (a) {
          e.preventDefault();
          if (e.ctrlKey || e.metaKey) QY.toast('链接将在导出的文档中保留。');
        }
      });
      p.addEventListener('mouseup', () => { if (this.painter) setTimeout(() => this.applyPainter(), 0); });
      this.onSel = () => { if (QY.active !== this.tab) return; const s = getSelection(); if (s.rangeCount && p.contains(s.anchorNode)) { this.saveSel(); this.syncToolbar(); } };
      document.addEventListener('selectionchange', this.onSel);
      this.canvas.addEventListener('scroll', () => this.hideImgBox(), { passive: true });
      this.canvas.addEventListener('mousedown', (e) => { if (e.target === this.canvas || e.target.classList.contains('wr-pagewrap')) { e.preventDefault(); this.restoreSel(); } });
      // 图片缩放手柄
      this.imgBox.querySelector('.img-handle').addEventListener('mousedown', (e) => {
        e.preventDefault();
        const img = this.curImg; if (!img) return;
        this.flush();
        const sx = e.clientX, w0 = img.offsetWidth, ratio = img.offsetHeight / Math.max(1, w0);
        const mv = (ev) => { const w = Math.max(24, Math.round(w0 + (ev.clientX - sx) / this.zoom)); img.style.width = w + 'px'; img.style.height = Math.round(w * ratio) + 'px'; img.removeAttribute('width'); img.removeAttribute('height'); this.placeImgBox(); };
        const up = () => { document.removeEventListener('mousemove', mv); document.removeEventListener('mouseup', up); this.afterChange(); };
        document.addEventListener('mousemove', mv); document.addEventListener('mouseup', up);
      });
      this.ro = new ResizeObserver(() => { if (this.fitMode) this.setZoom('fit'); });
      this.ro.observe(this.canvas);
    }
    selectImage(img) {
      this.curImg = img;
      const r = document.createRange(); r.selectNode(img); const s = getSelection(); s.removeAllRanges(); s.addRange(r);
      this.placeImgBox();
      this.imgBox.classList.add('show');
    }
    placeImgBox() {
      const img = this.curImg; if (!img || !img.isConnected) { this.hideImgBox(); return; }
      const a = img.getBoundingClientRect(), c = this.canvas.getBoundingClientRect();
      Object.assign(this.imgBox.style, { left: a.left - c.left + this.canvas.scrollLeft + 'px', top: a.top - c.top + this.canvas.scrollTop + 'px', width: a.width + 'px', height: a.height + 'px' });
    }
    hideImgBox() { this.imgBox.classList.remove('show'); this.curImg = null; }
    onDropFiles(files) {
      const imgs = files.filter((f) => /^image\//.test(f.type));
      if (!imgs.length || imgs.length !== files.length) return false;
      (async () => { for (const f of imgs) await this.insertImage(await QY.blobToDataURL(f)); })();
      return true;
    }

    syncToolbar() {
      const ui = this.ui;
      for (const c of ['bold', 'italic', 'underline', 'strikeThrough', 'superscript', 'subscript', 'justifyLeft', 'justifyCenter', 'justifyRight', 'justifyFull', 'insertUnorderedList', 'insertOrderedList']) { let on = false; try { on = document.queryCommandState(c); } catch (e) {} ui[c].classList.toggle('on', on); }
      const s = getSelection(); let n = s.anchorNode; n = n && (n.nodeType === 1 ? n : n.parentNode);
      if (!n || !this.paper.contains(n)) return;
      const cs = getComputedStyle(n);
      const pt = Math.round(parseFloat(cs.fontSize) * 0.75 * 2) / 2;
      const sz = SIZES.find((x) => x[1] === pt);
      ui.size.setValue(pt, sz ? sz[0] : String(pt));
      const fam = cs.fontFamily.split(',')[0].trim().replace(/^["']|["']$/g, '');
      const f = FONTS.find((x) => x[0] && x[0].split(',').some((y) => y.trim().toLowerCase() === fam.toLowerCase()));
      ui.font.setValue(f ? f[0] : '', f ? f[1] : (n.closest('[style*="font-family"]') && n.closest('[style*="font-family"]') !== this.paper ? fam : '默认字体'));
      const blk = n.closest('h1,h2,h3,h4,blockquote,pre');
      const tag = blk && this.paper.contains(blk) && blk !== this.paper ? blk.tagName.toLowerCase() : 'p';
      ui.block.setValue(tag);
    }
    refreshSoon() { clearTimeout(this._ft); this._ft = setTimeout(() => this.refresh(), 250); }
    refresh() {
      const text = this.paper.innerText || '';
      const cjk = (text.match(/[\u4e00-\u9fff\u3400-\u4dbf]/g) || []).length;
      const words = (text.replace(/[\u4e00-\u9fff\u3400-\u4dbf]/g, ' ').match(/[A-Za-z0-9_\-']+/g) || []).length;
      const pageH = this.page.h * 96 / 25.4, mt = this.page.mt * 96 / 25.4, mb = this.page.mb * 96 / 25.4;
      const pages = Math.max(1, Math.ceil((this.paper.scrollHeight - mt - mb) / Math.max(100, pageH - mt - mb) - 0.02));
      this.stat.textContent = '字数 ' + (cjk + words).toLocaleString() + '　字符 ' + text.replace(/\s/g, '').length.toLocaleString() + '　约 ' + pages + ' 页　' + this.page.size + (this.page.w > this.page.h ? ' 横向' : '');
      if (!this.outlinePanel.hidden) this.renderOutline();
    }

    /* ---------- 页面 ---------- */
    applyPage() {
      const pg = this.page, p = this.paper, mm = (v) => v * 96 / 25.4 + 'px';
      p.style.width = mm(pg.w); p.style.minHeight = mm(pg.h);
      p.style.padding = mm(pg.mt) + ' ' + mm(pg.mr) + ' ' + mm(pg.mb) + ' ' + mm(pg.ml);
      // 分页参考线：每隔一页正文高度画一条
      const bodyH = (pg.h - pg.mt - pg.mb) * 96 / 25.4, top = pg.mt * 96 / 25.4;
      // 第一层白色盖住顶部页边距里多出来的那条线
      p.style.backgroundImage = 'linear-gradient(#fff,#fff),repeating-linear-gradient(to bottom, transparent 0, transparent ' + (bodyH - 1) + 'px, #b9c0cc ' + (bodyH - 1) + 'px, #b9c0cc ' + bodyH + 'px)';
      p.style.backgroundPosition = '0 0, 0 ' + top + 'px'; p.style.backgroundRepeat = 'no-repeat, repeat-y';
      p.style.backgroundSize = '100% ' + (top + 2) + 'px, 100% ' + bodyH + 'px';
      this.setZoom(this.fitMode ? 'fit' : this.zoom);
      this.refresh();
    }
    setZoom(z) {
      if (z === 'fit') { this.fitMode = true; z = (this.canvas.clientWidth - 56) / (this.page.w * 96 / 25.4); if (!(z > 0)) z = 1; z = Math.min(z, 2.2); }
      else this.fitMode = false;
      this.zoom = QY.clamp(Math.round(z * 100) / 100, 0.3, 3);
      this.paper.style.zoom = this.zoom;
      this.zv.textContent = Math.round(this.zoom * 100) + '%';
      this.hideImgBox();
    }
    async pageSetup() {
      const pg = this.page;
      const v = await QY.form('页面设置', [
        { key: 'size', label: '纸张', type: 'select', value: pg.size, options: Object.keys(PAGE_SIZES).map((k) => [k, k + '（' + PAGE_SIZES[k][0] + ' × ' + PAGE_SIZES[k][1] + ' mm）']) },
        { key: 'ori', label: '方向', type: 'select', value: pg.w > pg.h ? 'l' : 'p', options: [['p', '纵向'], ['l', '横向']] },
        { key: 'mt', label: '上边距 (mm)', type: 'number', value: pg.mt, min: 0, max: 100, step: 0.1 }, { key: 'mb', label: '下边距 (mm)', type: 'number', value: pg.mb, min: 0, max: 100, step: 0.1 },
        { key: 'ml', label: '左边距 (mm)', type: 'number', value: pg.ml, min: 0, max: 100, step: 0.1 }, { key: 'mr', label: '右边距 (mm)', type: 'number', value: pg.mr, min: 0, max: 100, step: 0.1 },
        { key: 'header', label: '页眉文字（打印和导出 docx 时生效）', value: pg.header },
        { key: 'pageNum', label: '页脚显示页码（打印和导出 docx 时生效）', type: 'checkbox', value: pg.pageNum },
      ]);
      if (!v) return;
      const [a, b2] = PAGE_SIZES[v.size] || [pg.w, pg.h];
      Object.assign(pg, { size: v.size, w: v.ori === 'l' ? Math.max(a, b2) : Math.min(a, b2), h: v.ori === 'l' ? Math.min(a, b2) : Math.max(a, b2), mt: v.mt || 0, mb: v.mb || 0, ml: v.ml || 0, mr: v.mr || 0, header: v.header, pageNum: v.pageNum });
      this.applyPage(); this.tab.setDirty();
    }
    toggleOutline() { this.outlinePanel.hidden = !this.outlinePanel.hidden; this.ui.outline.classList.toggle('on', !this.outlinePanel.hidden); if (!this.outlinePanel.hidden) this.renderOutline(); if (this.fitMode) this.setZoom('fit'); }
    renderOutline() {
      const hs = [...this.paper.querySelectorAll('h1,h2,h3,h4')].filter((x) => x.textContent.trim());
      this.outline.textContent = '';
      if (!hs.length) { this.outline.append(h('div', { class: 'muted', text: '文档里还没有标题。把段落样式设为“标题 1/2/3”后会显示在这里。' })); return; }
      hs.forEach((hd) => this.outline.append(h('button', { class: 'ol-item lv' + hd.tagName[1], text: hd.textContent.trim(), title: hd.textContent.trim(), onClick: () => hd.scrollIntoView({ block: 'start', behavior: 'smooth' }) })));
    }

    /* ---------- 查找替换 ---------- */
    findReplace() {
      if (this.findPanel) { this.findPanel.querySelector('input').focus(); return; }
      const q = h('input', { class: 'inp', placeholder: '查找内容', value: getSelection().toString().slice(0, 60).replace(/\n/g, '') }), rp = h('input', { class: 'inp', placeholder: '替换为' });
      const info = h('span', { class: 'muted' });
      let cur = -1, ranges = [];
      const hl = window.CSS && CSS.highlights && window.Highlight ? CSS.highlights : null;
      const search = () => {
        ranges = [];
        const needle = q.value.toLowerCase();
        if (hl) hl.delete('qy-find');
        if (!needle) { info.textContent = ''; return; }
        const walker = document.createTreeWalker(this.paper, NodeFilter.SHOW_TEXT);
        const nodes = []; let text = '';
        for (let n = walker.nextNode(); n; n = walker.nextNode()) { nodes.push({ n, start: text.length }); text += n.nodeValue; }
        const low = text.toLowerCase();
        const locate = (pos) => { let lo = 0, hi = nodes.length - 1; while (lo < hi) { const mid = (lo + hi + 1) >> 1; if (nodes[mid].start <= pos) lo = mid; else hi = mid - 1; } return [nodes[lo].n, pos - nodes[lo].start]; };
        for (let i = low.indexOf(needle); i >= 0 && ranges.length < 5000; i = low.indexOf(needle, i + needle.length)) {
          const r = document.createRange(); const [a, ao] = locate(i), [b, bo] = locate(i + needle.length - 1);
          r.setStart(a, ao); r.setEnd(b, bo + 1); ranges.push(r);
        }
        if (hl && ranges.length) hl.set('qy-find', new window.Highlight(...ranges));
        info.textContent = ranges.length ? '共 ' + ranges.length + ' 处' : '未找到';
      };
      const go = (dir) => {
        search();
        if (!ranges.length) return;
        cur = (cur + dir + ranges.length) % ranges.length;
        const r = ranges[cur], s = getSelection();
        s.removeAllRanges(); s.addRange(r);
        const rect = r.getBoundingClientRect(), c = this.canvas.getBoundingClientRect();
        if (rect.top < c.top + 20 || rect.bottom > c.bottom - 20) this.canvas.scrollTop += rect.top - c.top - c.height / 3;
        info.textContent = '第 ' + (cur + 1) + ' / ' + ranges.length + ' 处';
      };
      const replaceOne = (r) => { r.deleteContents(); r.insertNode(document.createTextNode(rp.value)); };
      const close = () => { if (hl) hl.delete('qy-find'); this.findPanel.remove(); this.findPanel = null; this.paper.focus(); };
      this.findPanel = h('div', { class: 'find-panel' },
        h('div', { class: 'find-row' }, q, h('button', { class: 'btn sm', onClick: () => go(-1) }, '上一个'), h('button', { class: 'btn sm primary', onClick: () => go(1) }, '下一个')),
        h('div', { class: 'find-row' }, rp, h('button', { class: 'btn sm', onClick: () => { search(); if (!ranges.length) return; if (cur < 0 || cur >= ranges.length) cur = 0; this.flush(); replaceOne(ranges[cur]); cur--; this.afterChange(); go(1); } }, '替换'),
          h('button', { class: 'btn sm', onClick: () => { search(); const n = ranges.length; if (!n) return; this.flush(); for (let i = n - 1; i >= 0; i--) replaceOne(ranges[i]); this.paper.normalize(); this.afterChange(); search(); info.textContent = '已替换 ' + n + ' 处'; } }, '全部替换')),
        h('div', { class: 'find-row' }, info, h('span', { class: 'tb-spacer' }), h('button', { class: 'btn sm', onClick: close }, '关闭')));
      q.addEventListener('input', () => { cur = -1; search(); });
      this.findPanel.addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); go(e.shiftKey ? -1 : 1); } else if (e.key === 'Escape') close(); });
      this.tab.el.append(this.findPanel);
      q.focus(); q.select();
      if (q.value) search();
    }

    /* ---------- 内容读写 ---------- */
    setHTML(html) {
      this.paper.innerHTML = html && html.trim() ? html : '<p><br></p>';
      this.paper.querySelectorAll('.page-break').forEach((d) => { d.contentEditable = 'false'; });
      this.hist = []; this.hi = -1; this.record();
      this.refresh();
    }
    cleanHTML() { const c = this.paper.cloneNode(true); c.querySelectorAll('.page-break').forEach((d) => { d.removeAttribute('contenteditable'); }); return c.innerHTML; }
    printCss() {
      const pg = this.page;
      const box = (pos, content) => '@' + pos + '{content:' + content + ';font:9pt "Microsoft YaHei",sans-serif;color:#666}';
      return '@page{size:' + pg.w + 'mm ' + pg.h + 'mm;margin:' + pg.mt + 'mm ' + pg.mr + 'mm ' + pg.mb + 'mm ' + pg.ml + 'mm;' + (pg.header ? box('top-center', JSON.stringify(pg.header)) : '') + (pg.pageNum ? box('bottom-center', 'counter(page)') : '') + '}' +
        'html,body{margin:0;padding:0}' + contentCss('body') + '.page-break{break-after:page;page-break-after:always;height:0;border:0}tr,img{break-inside:avoid}h1,h2,h3,h4{break-after:avoid}';
    }
    toHTML() {
      const pg = this.page;
      return '<!DOCTYPE html>\n<html lang="zh-CN"><head><meta charset="utf-8"><title>' + QY.esc(QY.baseName(this.tab.title)) + '</title><style>' + contentCss('.doc') + 'body{background:#eceef1;margin:0;padding:24px}.doc{background:#fff;box-sizing:border-box;width:' + pg.w + 'mm;max-width:100%;margin:0 auto;padding:' + pg.mt + 'mm ' + pg.mr + 'mm ' + pg.mb + 'mm ' + pg.ml + 'mm;box-shadow:0 1px 6px rgba(0,0,0,.15)}.page-break{border-top:1px dashed #bbb;margin:1em 0}@media print{body{background:none;padding:0}.doc{box-shadow:none;width:auto;padding:0}.page-break{break-after:page;border:0}}</style></head><body><div class="doc">' + this.cleanHTML() + '</div></body></html>';
    }
    save(saveAs) {
      this.flush();
      return QY.saveFlow(this.tab, { ext: 'docx', saveAs, build: () => QY.docxExport(this.paper, Object.assign({ title: QY.baseName(this.tab.title) }, this.page)), lossy: this.tab.fileName ? '原文件的页眉页脚、批注、修订记录、文本框、自动编号域等' : null });
    }
    print(asPdf) {
      if (asPdf) QY.toast('在打印窗口的“目标打印机”里选择“另存为 PDF”', '', 5000);
      QY.printHTML(this.cleanHTML(), this.printCss());
    }
    onShow() { if (this.fitMode) this.setZoom('fit'); }
    destroy() { clearTimeout(this._rt); document.removeEventListener('selectionchange', this.onSel); this.ro.disconnect(); if (window.CSS && CSS.highlights) CSS.highlights.delete('qy-find'); }
  }

  QY.registerModule('writer', {
    async create(tab, src) {
      const w = new Writer(tab);
      let html = '';
      if (src.file) {
        const ext = QY.extOf(src.file.name);
        if (['docx','docm','dotx','dotm'].includes(ext)) { const r = await importDocx(await src.file.arrayBuffer()); html = r.html; Object.assign(w.page, r.page); const hit = Object.keys(PAGE_SIZES).find((k) => { const [a, b] = PAGE_SIZES[k]; return (Math.abs(a - w.page.w) < 1.5 && Math.abs(b - w.page.h) < 1.5) || (Math.abs(b - w.page.w) < 1.5 && Math.abs(a - w.page.h) < 1.5); }); w.page.size = hit || '自定义'; }
        else { const raw = await QY.readText(src.file); const m = /<body[^>]*>([\s\S]*)<\/body>/i.exec(raw); html = await sanitize(m ? m[1] : raw); }
      } else if (src.data && src.data.html) html = await sanitize(src.data.html);
      else if (src.template && TEMPLATES[src.template]) html = TEMPLATES[src.template]();
      w.applyPage();
      w.setHTML(html);
      w.setZoom(1);
      tab.setDirty(!!(src.data && src.data.html));
      setTimeout(() => { if (QY.active === tab) { w.restoreSel(); if (!src.file) { const r = document.createRange(); r.selectNodeContents(w.paper); r.collapse(true); const s = getSelection(); s.removeAllRanges(); s.addRange(r); } } }, 30);
      return w;
    },
  });
  QY.writerUtil = { sanitize };
})();
