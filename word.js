import { unzipSync, zipSync, strToU8 } from 'fflate';

const MiB = 1024 * 1024;
const mainPath = 'word/document.xml';
const mediaPath = /^word\/media\/[^/\\:]+\.(?:png|jpe?g|gif|bmp|webp)$/i;
const xmlPath = /^(?:\[Content_Types\]\.xml|word\/(?:(?:document|settings|numbering|styles|footnotes|endnotes|header\d*|footer\d*|theme\/theme\d*)\.xml|_rels\/(?:document|header\d*|footer\d*|numbering|footnotes|endnotes)\.xml\.rels))$/i;

class WordError extends Error {}
const tooLarge = () => new WordError('文档内容过多，超出快速预览范围。请尝试版式预览。');
const corrupt = () => new WordError('无法读取 Word 文档，请确认文件完整且没有加密。');

function parts(bytes, textOnly) {
  if (bytes.length > 64 * MiB) throw tooLarge();
  if (bytes[0] === 0xd0 && bytes[1] === 0xcf) {
    throw new WordError('文件可能已加密或为旧版 Word 格式。请尝试版式预览。');
  }
  if (bytes[0] !== 0x50 || bytes[1] !== 0x4b) throw corrupt();
  let entries = 0, expanded = 0, compressed = 0, markup = 0;
  const names = new Set();
  try {
    // The filter runs before fflate allocates output. Never hand the original
    // unbounded ZIP to the renderer, or unpack macros and embedded objects.
    const files = unzipSync(bytes, {
      filter({ name, originalSize, size, compression }) {
        if (++entries > 6000 || name.length > 1024) throw tooLarge();
        if (textOnly ? name !== mainPath : !xmlPath.test(name) && !mediaPath.test(name)) return false;
        if (names.has(name) || (!compression && originalSize !== size)) throw corrupt();
        names.add(name);
        if (originalSize > 24 * MiB || (expanded += originalSize) > 112 * MiB ||
            (compressed += size) > bytes.length || (!mediaPath.test(name) && (markup += originalSize) > 32 * MiB))
          throw tooLarge();
        return true;
      }
    });
    if (!files[mainPath]) throw corrupt();
    return files;
  } catch (e) {
    if (e instanceof WordError) throw e;
    throw corrupt();
  }
}

function xmlSource(bytes) {
  const enc = bytes[0] === 255 && bytes[1] === 254 ? 'utf-16le' :
              bytes[0] === 254 && bytes[1] === 255 ? 'utf-16be' : 'utf-8';
  let text;
  try { text = new TextDecoder(enc, {fatal:true}).decode(bytes); }
  catch { throw corrupt(); }
  if (/<!(?:DOCTYPE|ENTITY)|<\?xml-stylesheet/i.test(text)) throw corrupt();
  return text;
}

function readXml(text) {
  const doc = new DOMParser().parseFromString(text, 'application/xml');
  if (doc.getElementsByTagName('parsererror').length) throw corrupt();
  return doc;
}

// Independent of docx-preview. Preserve paragraph and table separators while
// omitting formatting metadata, field instructions and deleted revisions.
export async function extractWordText(bytes) {
  const text = xmlSource(parts(bytes, true)[mainPath]);
  if (text.length > 24 * MiB) throw tooLarge();
  const doc = readXml(text);
  const body = doc.getElementsByTagNameNS('*', 'body')[0];
  if (!body) throw corrupt();
  const pieces = [];
  function walk(el, depth) {
    if (depth > 180 || pieces.length > 1000000) throw tooLarge();
    const tag = el.localName;
    if (tag === 't') { pieces.push(el.textContent); return; }
    if (tag === 'tab') { pieces.push('\t'); return; }
    if (tag === 'br' || tag === 'cr') { pieces.push('\n'); return; }
    if (tag === 'noBreakHyphen') { pieces.push('‑'); return; }
    if (/^(?:pPr|rPr|tblPr|tcPr|del|instrText|moveFrom|Fallback)$/.test(tag)) return;
    for (let n = el.firstElementChild; n; n = n.nextElementSibling) walk(n, depth + 1);
    if (tag === 'p') pieces.push('\n');
    if (tag === 'tc' || tag === 'tr') {
      if (pieces.at(-1) === (tag === 'tc' ? '\n' : '\t')) pieces.pop();
      pieces.push(tag === 'tc' ? '\t' : '\n');
    }
  }
  walk(body, 0);
  const result = pieces.join('').replace(/\n{4,}/g, '\n\n\n').trim();
  if (!result) throw new WordError('没有找到可提取的正文。图片或嵌入式内容请尝试版式预览。');
  return result;
}

function prepare(bytes) {
  const files = parts(bytes, false);
  const markup = Object.create(null);
  const media = new Map();
  let nodes = 0;
  for (const [name, data] of Object.entries(files)) {
    if (mediaPath.test(name)) { media.set(name, data); continue; }
    let text = xmlSource(data);
    for (let i = text.indexOf('<'); i >= 0; i = text.indexOf('<', i + 1)) {
      if (++nodes > 520000) throw tooLarge();
    }
    if (name.endsWith('.rels')) {
      const doc = readXml(text);
      for (const rel of [...doc.documentElement.children]) {
        const dest = rel.getAttribute('Target') || '';
        if (/external/i.test(rel.getAttribute('TargetMode')) || /[:\\]|^\/\/|(^|\/)\.\.\//.test(dest) ||
            !/\/(?:image|styles|settings|header|footer|theme|footnotes|endnotes|numbering)$/.test(rel.getAttribute('Type')))
          rel.remove();
      }
      text = new XMLSerializer().serializeToString(doc);
    }
    markup[name] = strToU8(text);
  }
  const xmlns = 'http://schemas.openxmlformats.org/package/2006/relationships';
  const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument';
  markup['_rels/.rels'] = strToU8('<Relationships xmlns="' + xmlns + '"><Relationship Id="rId1" Type="' + office + '" Target="' + mainPath + '"/></Relationships>');
  return { archive:zipSync(markup, {level:0}), media };
}

function imageType(data) {
  if (!data || data.length < 12) return null;
  const prefix = String.fromCharCode(...data.subarray(0,12));
  if (prefix.startsWith('\x89PNG\r\n\x1a\n')) return 'image/png';
  if (prefix.startsWith('\xff\xd8\xff')) return 'image/jpeg';
  if (prefix.startsWith('GIF87a') || prefix.startsWith('GIF89a')) return 'image/gif';
  if (prefix.startsWith('BM')) return 'image/bmp';
  if (prefix.startsWith('RIFF') && prefix.endsWith('WEBP')) return 'image/webp';
  return null;
}

const htmlTags = new Set('style div section header article footer table tr th td colgroup col p span a img br wbr li ol sup sub ins del'.split(' '));
const mathTags = new Set('math mn mo ms mi mtext mrow mfrac msub msup msubsup msqrt mroot mover munder munderover mtable mtr mtd'.split(' '));
const svgTags = new Set('svg g image path rect ellipse circle line polygon polyline'.split(' '));

// Build in an inert document. No arbitrary element names, events, hyperlink
// destinations or child browsing contexts are allowed into the live page.
function inertRenderer() {
  const inert = document.implementation.createHTMLDocument('');
  let count = 0;
  function h(input) {
    if (input instanceof Node) return input;
    if (++count > 220000) throw tooLarge();
    if (typeof input === 'string') return inert.createTextNode(input);
    const {tagName, ns, style, className, children, colSpan, lang} = input;
    if (tagName === '#comment') return inert.createComment('');
    let el;
    if (tagName === '#fragment') el = inert.createDocumentFragment();
    else {
      if (ns === 'http://www.w3.org/2000/svg') el = inert.createElementNS(ns, svgTags.has(tagName) ? tagName : 'g');
      else if (ns === 'http://www.w3.org/1998/Math/MathML') el = inert.createElementNS(ns, mathTags.has(tagName) ? tagName : 'mrow');
      else el = inert.createElement(htmlTags.has(tagName) ? tagName : 'span');
      if (className) el.setAttribute('class', className);
      if (colSpan) el.colSpan = colSpan;
      if (lang) el.lang = lang;
      if (typeof style === 'string') el.style.cssText = style;
      else if (style) {
        for (const [k,v] of Object.entries(style)) {
          if (typeof v === 'string' || typeof v === 'number')
            el.style.setProperty(k.replace(/[A-Z]/g, c => '-' + c.toLowerCase()), v);
        }
      }
    }
    for (const child of children || []) if (child != null) el.appendChild(h(child));
    return el;
  }
  return h;
}

const cssProps = /^(?:--docx-[\w-]+-(?:font|color)|font(?:-[\w-]+)?|line-height|letter-spacing|word-spacing|white-space|word-break|overflow-wrap|hyphens|text-[\w-]+|color|background-color|vertical-align|direction|display|position|float|clear|overflow|z-index|(?:min-|max-)?(?:width|height)|box-sizing|(?:margin|padding|flex|column|border)(?:-[\w-]+)?|align-items|justify-content|list-style-(?:type|position)|counter-(?:reset|increment|set)|content|transform|transform-origin|clip-path|top|left|right|bottom)$/;
function cleanStyle(style) {
  for (const k of Array.from(style)) {
    const v = style.getPropertyValue(k);
    if (!cssProps.test(k) || k.includes('image') || /(?:url|image|image-set|cross-fade|paint|attr|element)\s*\(|@import|\\(?![0-9a-f]{1,6}\s?)/i.test(v) ||
        (k === 'position' && !/^(relative|absolute|static)$/.test(v))) style.removeProperty(k);
  }
}

function safeSheet(text) {
  const parsed = new CSSStyleSheet();
  parsed.replaceSync(text);
  const rules = [];
  for (const rule of parsed.cssRules) {
    if (!(rule instanceof CSSStyleRule) || !/^[\w\u0080-\uffff\s.,>+~-]+(?:::?before)?$/.test(rule.selectorText)) continue;
    cleanStyle(rule.style);
    rules.push(rule.selectorText + '{' + rule.style.cssText + '}');
  }
  return rules.join('\n');
}

async function cleanBody(wrapper, local, signal) {
  const allowed = /^(?:class|style|colspan|rowspan|lang|width|height|viewBox|d|x|y|cx|cy|r|x1|x2|y1|y2|rx|ry|points|transform)$/;
  let checkpoint = performance.now(), count = 0;
  for (const el of wrapper.querySelectorAll('*')) {
    // Yield while the DOM is still inert; never expose half-cleaned content.
    if (++count % 512 === 0 && performance.now() - checkpoint > 16) {
      await new Promise(resolve => setTimeout(resolve, 0));
      signal?.throwIfAborted();
      checkpoint = performance.now();
    }
    if (el.localName === 'style') { el.remove(); continue; }
    for (const attr of [...el.attributes]) {
      if (allowed.test(attr.name)) continue;
      if (el.localName === 'img' && attr.name === 'src' && local.has(attr.value)) continue;
      if (el.localName === 'image' && attr.name === 'href' && local.has(attr.value)) continue;
      if (/^(?:fill|stroke)$/.test(attr.name) && /^(?:#[a-f0-9]{3,8}|[a-z]+)$/i.test(attr.value)) continue;
      el.removeAttributeNode(attr);
    }
    if (el.hasAttribute('style')) cleanStyle(el.style);
    if (el.localName === 'img') {
      if (!el.hasAttribute('src')) { el.remove(); continue; }
      el.decoding = 'async';
      el.loading = 'lazy';
      el.draggable = false;
    }
  }
}

const appearance = `
  :host { display:block; width:max-content; min-width:100%; user-select:text; }
  .word-body { display:block; font:12pt/1.4 "Times New Roman",SimSun,serif; color:#111; user-select:text; }
  .docx-wrapper { background:transparent; display:flex; flex-direction:column; align-items:center; gap:20px; padding:20px; }
  .docx-wrapper>section.docx { box-sizing:border-box; position:relative; width:595.3pt; min-height:841.9pt;
    padding:72pt; background:white; margin:0; box-shadow:0 1px 7px #25353122,0 0 0 1px #2535310b; }
  .docx table { border-collapse:collapse }
  .docx p { margin:0; min-height:1em }
  .docx span { white-space:pre-wrap; overflow-wrap:break-word }
  .docx a { color:inherit; text-decoration:inherit }
  .docx img { max-width:100%; }
  ::selection { background:#c7dcff; }
  ::highlight(hit) { background:#ffe599; color:#352c14 }
  ::highlight(current) { background:#ffb964; color:#261900 }
  @media print {
    .docx-wrapper { display:block; padding:0; }
    .docx-wrapper>section.docx { box-shadow:none; break-after:page; }
    .docx-wrapper>section.docx:last-child { break-after:auto; }
  }
`;

function attachWord(container, root, wrapper, release) {
  const pageNodes = Array.from(wrapper.querySelectorAll(':scope > section.docx'));
  if (!pageNodes.length) throw corrupt();
  let scale = 1, current = 1, frame = null, closed = false, jumpTop = null;
  function select(page) {
    if (current === page) return;
    current = page;
    api.onPage?.(page);
  }
  function locate() {
    frame = null;
    if (closed || !container.clientHeight) return;
    // The last few small pages can share a clamped scroll position. Preserve
    // an explicit jump until the reader actually scrolls away from it.
    if (jumpTop !== null && Math.abs(jumpTop - container.scrollTop) < 1) return;
    jumpTop = null;
    if (container.scrollTop < 1) return select(1);
    if (container.scrollTop + container.clientHeight >= container.scrollHeight - 1)
      return select(pageNodes.length);
    const y = container.getBoundingClientRect().top + container.clientHeight * .42;
    let lo = 0, hi = pageNodes.length - 1;
    while (lo < hi) {
      const mid = (lo + hi) >>> 1;
      if (pageNodes[mid].getBoundingClientRect().bottom < y) lo = mid + 1;
      else hi = mid;
    }
    select(lo + 1);
  }
  function onScroll() {
    if (frame === null && !closed) frame = requestAnimationFrame(locate);
  }
  const api = {
    root, pageNodes, pages:pageNodes.length, onPage:null,
    go(value) {
      if (closed) return;
      const n = Math.min(pageNodes.length, Math.max(1, Math.round(Number(value) || 1)));
      const target = pageNodes[n - 1];
      container.scrollTop += target.getBoundingClientRect().top - container.getBoundingClientRect().top - 16;
      jumpTop = container.scrollTop;
      select(n);
    },
    zoom(percent) {
      const next = Math.min(5, Math.max(.25, Number(percent) / 100 || 1));
      if (closed || next === scale) return;
      const top = container.scrollTop, left = container.scrollLeft, factor = next / scale;
      root.style.zoom = next;
      scale = next;
      if (jumpTop !== null && Math.abs(jumpTop - top) < 1) api.go(current);
      else container.scrollTop = top * factor;
      container.scrollLeft = left * factor;
    },
    dispose() {
      if (closed) return;
      closed = true;
      cancelAnimationFrame(frame);
      container.removeEventListener('scroll', onScroll);
      api.onPage = null;
      pageNodes.length = 0;
      root.replaceChildren();
      release();
    }
  };
  container.addEventListener('scroll', onScroll, {passive:true});
  return api;
}

export async function mountWord(container, bytes, ext, signal) {
  signal?.throwIfAborted();
  if (!/^(?:docx|docm|dotx|dotm)$/i.test(ext)) throw new WordError('此文件不支持快速预览。请尝试版式预览。');
  const urls = new Map();
  const host = document.createElement('div');
  host.className = 'word-preview';
  function dispose() {
    host.remove();
    for (const url of urls.values()) URL.revokeObjectURL(url);
    urls.clear();
  }
  try {
    const {archive, media} = prepare(bytes);
    const {parseAsync, renderDocument} = await import('docx-preview');
    signal?.throwIfAborted();
    const options = {
      inWrapper:true, className:'docx', breakPages:true, ignoreLastRenderedPageBreak:false,
      ignoreFonts:true, renderAltChunks:false, renderChanges:false, renderComments:false,
      experimental:false, h:inertRenderer()
    };
    const doc = await parseAsync(archive, options);
    signal?.throwIfAborted();
    if (!doc.documentPart?.body) throw corrupt();
    doc.documentPart.body.props ??= {};
    doc.documentPart.rels ??= [];
    doc.loadNumberingImage = async () => null;
    doc.loadDocumentImage = async (id, part = doc.documentPart) => {
      const rel = (part || doc.documentPart).rels?.find(r => r.id === id);
      if (!rel || rel.targetMode === 'External') return null;
      const path = rel.target.startsWith('/') ? rel.target.slice(1) : 'word/' + rel.target;
      if (urls.has(path)) return urls.get(path);
      const data = media.get(path), type = imageType(data);
      if (!type) return null;
      const url = URL.createObjectURL(new Blob([data], {type}));
      urls.set(path, url);
      return url;
    };
    const nodes = await renderDocument(doc, options);
    signal?.throwIfAborted();
    const wrapper = nodes.find(n => n.classList?.contains('docx-wrapper'));
    if (!wrapper) throw corrupt();
    await cleanBody(wrapper, new Set(urls.values()), signal);
    signal?.throwIfAborted();
    if (!wrapper.textContent.trim() && !wrapper.querySelector('img,svg image,table'))
      throw new WordError('快速预览没有找到可显示的内容。请尝试版式预览。');
    const shadow = host.attachShadow({mode:'open'});
    const style = document.createElement('style');
    style.textContent = nodes.filter(n => n.localName === 'style').map(n => safeSheet(n.textContent)).join('\n') + '\n' + appearance;
    const root = document.createElement('div');
    root.className = 'word-body';
    root.append(wrapper);
    shadow.append(style, root);
    container.append(host);
    return attachWord(container, root, wrapper, dispose);
  } catch (e) {
    dispose();
    signal?.throwIfAborted();
    if (e instanceof WordError) throw e;
    throw new WordError('未能生成 Word 快速预览。请尝试提取正文或切换版式预览。');
  }
}
