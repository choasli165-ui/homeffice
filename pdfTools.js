import { PDFDocument, degrees, ParseSpeeds } from 'pdf-lib';
import {
  createElement, Files, FileText, FilePlus2, X, ArrowUp, ArrowDown, Trash2,
  RotateCw, RotateCcw, Scissors, Download, CircleAlert, Layers, ChevronDown, Images, ImagePlus,
} from 'lucide';

const tools = {
  merge: ['合并文件', Layers, '合并'],
  extract: ['提取页面', Scissors, '提取'],
  rotate: ['旋转页面', RotateCw, '旋转'],
};
const loadPdf = bytes => PDFDocument.load(bytes, { updateMetadata: false, parseSpeed: ParseSpeeds.Fast });
const whole = count => count === 1 ? '1' : '1-' + count;
const sizeText = n => n < 1048576 ? Math.ceil(n / 1024) + ' KB' : (n / 1048576).toFixed(1) + ' MB';
const MiB = 1024 * 1024;

// Bound the decoded raster before allocating it. File.size alone is insufficient
// for a highly compressed PNG. Only admit raster formats, regardless of suffix.
function imageDimensions(bytes) {
  const data = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const u16 = n => data.getUint16(n, true);
  const u24 = n => u16(n) + (bytes[n + 2] << 16);
  const head = data.getUint32(0);
  if (head === 0x89504e47 && data.getUint32(4) === 0x0d0a1a0a && data.getUint32(12) === 0x49484452)
    return [data.getUint32(16), data.getUint32(20)]; // PNG / IHDR
  if (head === 0x47494638) return [u16(6), u16(8)]; // GIF logical screen
  if (bytes[0] === 66 && bytes[1] === 77) // BMP CORE / INFO headers
    return data.getUint32(14, true) === 12 ? [u16(18), u16(20)]
      : [data.getInt32(18, true), Math.abs(data.getInt32(22, true))];
  if (head === 0x52494646 && data.getUint32(8) === 0x57454250) {
    switch (data.getUint32(12)) {
      case 0x56503858: return [u24(24) + 1, u24(27) + 1]; // VP8X
      case 0x56503820: return [u16(26) & 16383, u16(28) & 16383]; // VP8
      case 0x5650384c: return [(u16(21) & 16383) + 1, ((u24(22) >> 6) & 16383) + 1]; // VP8L
    }
  }
  if (data.getUint16(0) === 0xffd8) {
    // JPEG: skip metadata segments and read the first start-of-frame header.
    let p = 2;
    while (p < bytes.length && bytes[p] === 255) {
      while (bytes[p] === 255) p++;
      const marker = bytes[p++], length = data.getUint16(p);
      if (length < 2 || marker === 0xda || marker === 0xd9) break;
      if (marker >= 0xc0 && marker <= 0xcf && ![0xc4, 0xc8, 0xcc].includes(marker))
        return [data.getUint16(p + 5), data.getUint16(p + 3)];
      p += length;
    }
  }
  throw new Error('format');
}

async function prepareImage(file, remaining) {
  const size = file.size ?? file.bytes.byteLength;
  if (size > 32 * MiB) throw new RangeError('size');
  const raw = file instanceof File ? new Uint8Array(await file.arrayBuffer()) : file.bytes;
  const [w, h] = imageDimensions(raw);
  if (!(w > 0 && h > 0) || Math.max(w, h) > 16384 || w * h > 50000000)
    throw new RangeError('pixels');
  // One bitmap at a time. Bake EXIF orientation and a white background into a
  // bounded JPEG so transparent PNGs and rotated phone photos print correctly.
  const canvas = document.createElement('canvas');
  const bitmap = await createImageBitmap(file instanceof File ? file : new Blob([raw]), { imageOrientation: 'from-image' });
  const { width, height } = bitmap;
  try {
    const scale = Math.min(1, 3200 / Math.max(width, height));
    canvas.width = Math.max(1, Math.round(width * scale));
    canvas.height = Math.max(1, Math.round(height * scale));
    const ctx = canvas.getContext('2d', { alpha: false });
    ctx.fillStyle = 'white';
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    ctx.imageSmoothingQuality = 'high';
    ctx.drawImage(bitmap, 0, 0, canvas.width, canvas.height);
  } finally {
    bitmap.close();
  }
  try {
    const blob = await new Promise(resolve => canvas.toBlob(resolve, 'image/jpeg', 0.94));
    if (!blob || blob.type !== 'image/jpeg') throw new Error('encode');
    if (blob.size > remaining) throw new RangeError('budget');
    const thumb = document.createElement('canvas');
    const scale = 96 / Math.max(width, height);
    thumb.width = Math.max(1, Math.round(width * scale));
    thumb.height = Math.max(1, Math.round(height * scale));
    thumb.getContext('2d').drawImage(canvas, 0, 0, thumb.width, thumb.height);
    return { name: file.name, width, height, size, thumb: thumb.toDataURL('image/jpeg', 0.8),
      bytes: new Uint8Array(await blob.arrayBuffer()) };
  } finally {
    canvas.width = canvas.height = 0;
  }
}

function el(tag, cls, ...children) {
  const node = document.createElement(tag);
  node.className = cls;
  node.append(...children);
  return node;
}

function icon(shape, size = 17) {
  return createElement(shape, { width: size, height: size, 'stroke-width': 1.8, 'aria-hidden': 'true' });
}

function button(cls, action, ...children) {
  const b = el('button', cls, ...children);
  b.type = 'button';
  b.addEventListener('click', action);
  return b;
}

function iconButton(shape, title, action, disabled = false) {
  const b = button('pt-icon', action, icon(shape));
  b.setAttribute('aria-label', title);
  b.title = title;
  b.disabled = disabled;
  return b;
}

// Return zero-based indices in the order the user wrote them.
function pagesFor(text, count) {
  const pages = new Set();
  const normalized = text.normalize('NFKC').trim();
  if (!normalized) return { error: '请输入页码或选择全部页面。' };
  for (const part of normalized.split(/[,、;]/)) {
    const match = /^([0-9]+)(?:\s*[-–—~至]\s*([0-9]+))?$/.exec(part.trim());
    if (!match) return { error: '请用逗号分隔页码，用短横线表示连续页。' };
    const first = Number(match[1]), last = Number(match[2] || match[1]);
    if (first < 1 || last < 1 || first > count || last > count)
      return { error: count === 1 ? '文件只有 1 页，请输入 1。' : '页码超出范围，请输入 1 到 ' + count + ' 之间的页码。' };
    if (first > last) return { error: '连续页的起始页码应小于结束页码。' };
    for (let p = first - 1; p < last; p++) {
      if (pages.has(p)) return { error: '第 ' + (p + 1) + ' 页重复，请检查页码。' };
      pages.add(p);
    }
  }
  return { pages: [...pages] };
}

async function buildPdf(mode, files, source, pages, angle) {
  let out;
  if (mode === 'images') {
    out = await PDFDocument.create();
    for (const file of files) {
      const image = await out.embedJpg(file.bytes);
      const sheet = file.width > file.height ? [841.89, 595.28] : [595.28, 841.89];
      const page = out.addPage(sheet);
      const fit = Math.min((sheet[0] - 36) / file.width, (sheet[1] - 36) / file.height);
      const width = file.width * fit, height = file.height * fit;
      page.drawImage(image, { x: (sheet[0] - width) / 2, y: (sheet[1] - height) / 2, width, height });
    }
  } else if (mode === 'rotate') {
    // Work on a fresh document so cancelling Save As never accumulates rotations.
    out = await loadPdf(source.bytes);
    for (const index of pages) {
      const page = out.getPage(index);
      page.setRotation(degrees((page.getRotation().angle + angle + 360) % 360));
    }
  } else {
    out = await PDFDocument.create();
    for (const item of mode === 'merge' ? files : [source]) {
      const indices = mode === 'merge' ? item.doc.getPageIndices() : pages;
      const copies = await out.copyPages(item.doc, indices);
      for (const page of copies) out.addPage(page);
    }
  }
  return out.save({ addDefaultPage: false, updateFieldAppearances: false });
}

export function showPdfTools({ initial = null, save, notify, mode = 'merge' }) {
  const images = mode === 'images';
  if (!images && !Object.hasOwn(tools, mode)) mode = 'merge';
  const ordered = () => images || mode === 'merge';
  const files = [];
  let source = null, angle = 90, busy = false, persisting = false, field = null;
  const dialog = el('dialog', 'pdf-tools');
  const title = images ? '图片转 PDF' : 'PDF 工具';
  dialog.setAttribute('aria-label', title);
  dialog.addEventListener('keydown', e => e.stopPropagation());
  dialog.addEventListener('cancel', e => { if (persisting) e.preventDefault(); });
  dialog.addEventListener('close', () => {
    files.length = 0;
    source = field = null;
    dialog.remove();
  }, { once: true });
  const close = () => { if (!persisting) dialog.close(); };
  const cross = iconButton(X, '关闭', close);
  const picker = el('input', 'pt-picker');
  picker.type = 'file';
  picker.hidden = true;
  picker.accept = images ? '.jpg,.jpeg,.png,.gif,.webp,.bmp' : '.pdf,application/pdf';
  picker.addEventListener('change', () => {
    const picked = Array.from(picker.files);
    picker.value = '';
    if (picked.length) read(picked);
  });
  const pick = () => { if (!busy) picker.click(); };
  // Keep drops within this modal instead of also opening a new document tab.
  dialog.addEventListener('dragover', e => {
    e.preventDefault();
    e.stopPropagation();
    e.dataTransfer.dropEffect = busy ? 'none' : 'copy';
  });
  dialog.addEventListener('drop', e => {
    e.preventDefault();
    e.stopPropagation();
    const picked = Array.from(e.dataTransfer.files);
    if (picked.length) read(picked);
  });
  const tabs = el('div', 'pt-tabs');
  tabs.hidden = images;
  tabs.setAttribute('role', 'group');
  tabs.setAttribute('aria-label', '处理方式');
  for (const [key, [label, glyph]] of images ? [] : Object.entries(tools)) {
    const b = button('pt-tab', () => {
      if (busy || mode === key) return;
      mode = key;
      draw();
    }, icon(glyph), label);
    b.dataset.mode = key;
    tabs.append(b);
  }
  const area = el('div', 'pt-area');
  const error = el('div', 'pt-error');
  error.setAttribute('role', 'alert');
  const status = el('span', 'pt-status');
  status.setAttribute('role', 'status');
  const cancel = button('pt-cancel', close, '取消');
  const run = button('pt-save', submit);
  dialog.append(picker, el('div', 'pt-header',
    el('span', 'pt-logo', icon(images ? Images : Files, 20)), el('h2', '', title), cross),
    tabs, el('div', 'pt-scroll', area, error),
    el('div', 'pt-footer', status, cancel, run));

  function report(text = '') {
    error.replaceChildren();
    if (text) error.append(icon(CircleAlert), el('span', '', text));
    error.hidden = !text;
  }

  function lock(flag, text = '') {
    busy = flag;
    tabs.inert = area.inert = flag;
    cross.disabled = cancel.disabled = persisting;
    dialog.setAttribute('aria-busy', String(flag));
    run.disabled = true;
    status.textContent = text;
  }

  async function read(inputs) {
    if (busy) return;
    report();
    const issues = [];
    const added = [];
    const retained = !ordered() && files.length === 1 ? [] : files;
    let remaining = images ? 96 * MiB - retained.reduce((n, f) => n + f.bytes.length, 0) : 0;
    const total = retained.concat(inputs).reduce((n, f) => n + (f.size ?? f.bytes.byteLength), 0);
    if (total > 256 * MiB || (images && retained.length + inputs.length > 100)) {
      report(total > 256 * MiB ? '所选文件总大小超过 256 MB，请选择较小的文件或分批处理。'
        : '一次最多处理 100 张图片，请分批转换。');
      error.scrollIntoView({ block: 'nearest' });
      return;
    }
    for (const [i, file] of inputs.entries()) {
      if (!dialog.open) return;
      lock(true, inputs.length > 1 ? '正在读取 ' + (i + 1) + ' / ' + inputs.length : '正在读取文件…');
      try {
        if (images) {
          const image = await prepareImage(file, remaining);
          remaining -= image.bytes.length;
          added.push(image);
          continue;
        }
        const bytes = file instanceof File ? new Uint8Array(await file.arrayBuffer()) : file.bytes;
        const doc = await loadPdf(bytes);
        const count = doc.getPageCount();
        if (!count) throw new Error('empty');
        added.push({ name: file.name, bytes, doc, count, extract: '', rotate: whole(count) });
      } catch (e) {
        let reason = /encrypted/i.test(e.message)
          ? '已加密，请改用未加密的副本。' : '无法读取，请检查 PDF 是否完整。';
        if (images) {
          if (e.message === 'size') reason = '超过单张 32 MB 的限制，请先缩小图片。';
          else if (e.message === 'pixels') reason = '尺寸过大。请将长边缩到 16384 像素以内，且总像素不超过 5000 万。';
          else if (e.message === 'budget') reason = '加入后图像数据将超过 96 MB，请分批转换。';
          else reason = '无法读取，请选择完整的 JPG、PNG、WebP、BMP 或 GIF 图片。';
        }
        issues.push('“' + file.name + '”' + reason);
      }
    }
    if (!dialog.open) return;
    if (added.length) {
      if (!ordered() && files.length === 1) files.length = 0;
      files.push(...added);
      if (!source || !ordered()) source = added[0];
    }
    lock(false);
    draw();
    if (issues.length) {
      report(issues[0] + (issues.length > 1 ? ' 共有 ' + issues.length + ' 个文件未添加。' : ''));
      error.scrollIntoView({ block: 'nearest' });
    } else if (ordered()) area.querySelector('.pt-list')?.lastChild?.scrollIntoView({ block: 'nearest' });
  }

  function summary(showErrors = true) {
    if (busy) return;
    let ready = false, text = '';
    report();
    if (images) {
      ready = files.length > 0;
      text = ready ? '共 ' + files.length + ' 页 · 每张图片一页' : '每张图片生成一页';
    } else if (mode === 'merge') {
      ready = files.length > 1;
      text = ready ? '合并后共 ' + files.reduce((n, f) => n + f.count, 0) + ' 页' : '至少选择 2 个 PDF';
    } else if (source) {
      const result = pagesFor(source[mode], source.count);
      ready = !result.error;
      field.setAttribute('aria-invalid', String(!ready && showErrors));
      if (ready) text = '将' + tools[mode][2] + ' ' + result.pages.length + ' 页';
      else if (showErrors) report(result.error);
    }
    status.textContent = text;
    run.disabled = !ready;
  }

  function reorder(index, offset) {
    const [item] = files.splice(index, 1);
    if (offset) files.splice(index + offset, 0, item);
    else if (item === source) source = files[0] || null;
    draw();
    const row = area.querySelector('.pt-list')?.children[Math.min(index + offset, files.length - 1)];
    if (row) {
      row.scrollIntoView({ block: 'nearest' });
      const next = row.querySelectorAll('button')[offset ? (offset < 0 ? 0 : 1) : 2];
      (next.disabled ? row.querySelector('button:enabled') : next)?.focus({ preventScroll: true });
    }
  }

  function fileRow(file, index) {
    const row = el('div', 'pt-row');
    if (ordered()) row.append(el('span', 'pt-num', String(index + 1)));
    const name = el('span', 'pt-name', file.name);
    name.title = file.name;
    const details = el('span', 'pt-detail', images
      ? file.width + ' × ' + file.height + '  ·  ' + (file.width > file.height ? '横向' : '纵向') + ' A4'
      : file.count + ' 页  ·  ' + sizeText(file.bytes.length));
    if (images) {
      const thumb = el('img', 'pt-thumb');
      thumb.src = file.thumb;
      thumb.alt = '';
      row.append(thumb);
    } else row.append(el('span', 'pt-doc', icon(FileText, 19)));
    row.append(el('div', 'pt-meta', name, details));
    if (ordered()) {
      row.append(
        iconButton(ArrowUp, '上移', () => reorder(index, -1), !index),
        iconButton(ArrowDown, '下移', () => reorder(index, 1), index === files.length - 1),
        iconButton(Trash2, '移除', () => reorder(index, 0)));
    } else if (files.length > 1) {
      const select = el('select', 'pt-select');
      select.setAttribute('aria-label', '选择源文件');
      for (const f of files) select.append(new Option(f.name + ' · ' + f.count + ' 页'));
      select.selectedIndex = files.indexOf(source);
      select.addEventListener('change', () => {
        source = files[select.selectedIndex];
        draw();
        area.querySelector('select').focus();
      });
      row.append(icon(ChevronDown), select);
    }
    return row;
  }

  function draw() {
    field = null;
    area.replaceChildren();
    for (const tab of tabs.children) tab.setAttribute('aria-pressed', String(tab.dataset.mode === mode));
    picker.multiple = ordered();
    run.replaceChildren(icon(Download), images ? '保存为 PDF' : tools[mode][2] + '并另存');
    if (!files.length) {
      area.append(button('pt-choose', pick, el('span', 'pt-add-icon', icon(images ? ImagePlus : FilePlus2, 25)),
        el('strong', '', images ? '选择图片，或拖到这里' : '选择 PDF 文件'),
        el('span', '', images ? '可多选 JPG、PNG、WebP、BMP 和 GIF（仅首帧）'
          : mode === 'merge' ? '可一次选择多个文件，添加后可调整顺序' : '从电脑中选择一个 PDF 文件')));
    } else {
      const listTitle = images ? '图片顺序' : '合并顺序';
      area.append(el('div', 'pt-line', el('strong', '', ordered() ? listTitle + '（' + files.length + '）' : '源文件'),
        button('pt-link', pick, icon(images ? ImagePlus : FilePlus2, 16), images ? '添加图片'
          : !ordered() && files.length === 1 ? '更换文件' : '添加 PDF')));
      if (ordered()) {
        area.append(el('div', 'pt-list', ...files.map(fileRow)));
      } else {
        area.append(el('div', 'pt-source', fileRow(source)));
        field = el('input', 'pt-input');
        field.type = 'text';
        field.autocomplete = 'off';
        field.spellcheck = false;
        field.placeholder = source.count > 4 ? '例如 1, 3-5' : source.count > 2 ? '例如 1, 3' : '例如 1';
        field.setAttribute('aria-label', '页码范围');
        field.value = source[mode];
        field.addEventListener('input', () => { source[mode] = field.value; summary(); });
        field.addEventListener('keydown', e => {
          if (e.key === 'Enter' && !e.isComposing && !run.disabled) submit();
        });
        area.append(el('div', 'pt-line', el('strong', '', '页码范围'),
          button('pt-link', () => {
            field.value = source[mode] = whole(source.count);
            summary();
            field.focus();
            field.select();
          }, '选择全部')), field);
        if (mode === 'rotate') {
          const choices = el('div', 'pt-angle');
          for (const [value, title, glyph] of [[-90, '向左 90°', RotateCcw], [90, '向右 90°', RotateCw], [180, '旋转 180°', RotateCw]]) {
            const b = button('pt-choice', () => {
              angle = value;
              for (const it of choices.children) it.setAttribute('aria-pressed', String(it === b));
            }, icon(glyph, 16), title);
            b.setAttribute('aria-pressed', String(value === angle));
            choices.append(b);
          }
          area.append(el('div', 'pt-line', el('strong', '', '旋转角度')), choices);
        }
      }
      area.append(el('p', 'pt-tip', {
        images: '按顺序生成 A4 页面，自动调整横竖方向并等比居中。透明区域铺白，图片以 JPEG 压缩，长边最多 3200 像素。',
        merge: '按从上到下的顺序合并。书签、表单和签名可能无法保留。',
        extract: '按输入顺序另存为一个 PDF。书签、表单和签名可能无法保留。',
        rotate: '仅旋转指定页面。另存后保留全部页面，原数字签名将失效。',
      }[mode]));
    }
    summary(false);
  }

  async function submit() {
    if (busy || run.disabled) return;
    const pages = ordered() ? null : pagesFor(source[mode], source.count).pages;
    const name = images ? (files.length > 1 ? '图片合集.pdf' : source.name.replace(/\.[^.]+$/, '') + '.pdf')
      : mode === 'merge' ? '合并文档.pdf'
      : source.name.replace(/\.pdf$/i, '') + ' - ' + tools[mode][2] + '页面.pdf';
    const readyText = status.textContent;
    report();
    lock(true, '正在生成 PDF…');
    try {
      const result = await buildPdf(mode, files, source, pages, angle);
      if (!dialog.open) return;
      if (result.byteLength > 512 * 1024 * 1024) {
        report('生成的 PDF 超过 512 MB，请减少文件数或提取更少的页面。');
        return;
      }
      persisting = true;
      lock(true, '请选择保存位置…');
      if (await save(result, name)) {
        dialog.close();
        notify(images ? '已将图片保存为 PDF' : '已保存' + tools[mode][2] + '后的 PDF');
      }
    } catch {
      if (dialog.open) report(persisting ? '保存失败，请检查可用空间或换个文件夹重试。' : '未能生成 PDF，请检查文件是否完整，或减少处理的页数。');
    } finally {
      persisting = false;
      if (dialog.open) {
        lock(false, readyText);
        run.disabled = false;
        run.focus();
      }
    }
  }

  draw();
  document.body.append(dialog);
  dialog.showModal();
  if (initial) read([initial]);
}
