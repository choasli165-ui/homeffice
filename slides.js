import { inflateSync } from 'fflate';

// Read only parts used by the slide renderer. Never load OLE objects, embedded
// programs, external resources, or HTML supplied by the presentation.
const MiB = 1024 * 1024;
const formats = {png:'png', jpg:'jpeg', jpeg:'jpeg', gif:'gif', bmp:'bmp', webp:'webp'};
const decode = new TextDecoder('utf-8', {fatal:true});
const damaged = () => new Error('演示文稿不完整，或格式无法识别。请检查文件或切换到打印版式。');
const tooBig = () => new Error('演示文稿较大或版式过于复杂，请切换到打印版式。');
const clamp = (n, min, max) => Math.min(max, Math.max(min,n));
const attr = (n, key) => n?.getAttribute(key) ?? undefined;
const num = (n, key, fallback = 0) => {
  const v = Number(attr(n,key));
  return Number.isFinite(v) ? v : fallback;
};
const yes = v => ['true','1','on'].includes(v);
const no = v => ['false','0','off'].includes(v);
const emu = value => clamp(value / 9525,-30000,30000);
const px = n => n + 'px';
const points = n => n / 75; // hundredths of a point -> CSS pixels at 96 dpi
function child(node, tag) {
  if (node) for (let c = node.firstElementChild; c; c = c.nextElementSibling) if (c.localName === tag) return c;
}
const children = (n, tag) => Array.from(n?.children || []).filter(c => c.localName === tag);
const at = (n, ...tags) => tags.reduce(child, n);
const inherited = (nodes, key, fallback) => {
  for (const n of nodes) if (n?.hasAttribute(key)) return n.getAttribute(key);
  return fallback;
};
function first(nodes, ...tags) {
  for (const node of nodes) {
    const part = at(node,...tags);
    if (part) return part;
  }
}
function rel(n, name = 'id') {
  for (const a of n?.attributes || []) if (a.localName === name && a.namespaceURI?.endsWith('/relationships')) return a.value;
}
function div(parent, cls = '', tag = 'div') {
  const el = document.createElement(tag);
  el.className = cls;
  parent.append(el);
  return el;
}

function zipReader(input) {
  const bytes = input instanceof Uint8Array ? input : new Uint8Array(input);
  if (bytes.length > 200 * MiB) throw tooBig();
  if (bytes[0] === 0xd0 && bytes[1] === 0xcf) throw new Error('文件可能已加密或使用旧版格式，请先用未加密的 PPTX 副本打开。');
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.length);
  const u16 = i => view.getUint16(i,true), u32 = i => view.getUint32(i,true);
  let end = bytes.length - 22;
  while (end >= Math.max(0, bytes.length - 65557) && u32(end) !== 0x06054b50) end--;
  if (end < 0 || u32(end) !== 0x06054b50) throw damaged();
  const count = u16(end+10), index = new Map();
  let pos = u32(end+16), inflated = 0, xmlSize = 0;
  if (count > 12000) throw tooBig();
  for (let i=0;i<count;i++) {
    if (pos+46 > end || u32(pos) !== 0x02014b50) throw damaged();
    const nameLen = u16(pos+28);
    if (nameLen > 2048) throw damaged();
    const name = decode.decode(bytes.subarray(pos+46, pos+46+nameLen));
    if (/^ppt\/[\s\S]+\.(xml|rels|png|jpe?g|gif|webp|bmp)$/i.test(name)) index.set(name,pos);
    pos += 46 + nameLen + u16(pos+30) + u16(pos+32);
  }
  return path => {
    if (!index.has(path)) return null;
    const p = index.get(path), local = u32(p+42), compressed = u32(p+20), size = u32(p+24);
    if (local+30 > end || u32(local)!==0x04034b50 || u16(p+8)&1) throw damaged();
    const offset = local + 30 + u16(local+26) + u16(local+28);
    if (offset + compressed > end) throw damaged();
    inflated += size;
    if (inflated > 240 * MiB || size > 64 * MiB) throw tooBig();
    if (/\.(xml|rels)$/i.test(path)) {
      xmlSize += size;
      if (size > 8 * MiB || xmlSize > 40 * MiB) throw tooBig();
    }
    const raw = bytes.subarray(offset,offset+compressed);
    if (u16(p+10) === 0 && compressed === size) return raw;
    if (u16(p+10) !== 8) throw damaged();
    const result = inflateSync(raw, {out:new Uint8Array(size)});
    if (result.length !== size) throw damaged();
    return result;
  };
}

function target(base, raw) {
  if (!raw || raw.length>2048) return;
  let path;
  try { path = decodeURIComponent(raw); } catch { return; }
  if (path.includes(':') || path.includes('\\') || path.startsWith('//')) return;
  const parts = path.startsWith('/') ? [] : base.split('/').slice(0,-1);
  for (const part of path.split('/')) {
    if (!part || part === '.') continue;
    if (part === '..') { if (!parts.length) return; parts.pop(); }
    else parts.push(part);
  }
  if (parts[0] === 'ppt') return parts.join('/');
}

function archive(input, urls) {
  const read = zipReader(input), parser = new DOMParser(), cache = new Map();
  let nodes = 0;
  function xml(path) {
    if (!path || !/\.(xml|rels)$/i.test(path)) return;
    if (cache.has(path)) return cache.get(path);
    const data = read(path);
    if (!data) return;
    const text = decode.decode(data);
    if (/<!DOCTYPE|<!ENTITY|<\?xml-stylesheet/i.test(text)) throw damaged();
    const doc = parser.parseFromString(text, 'application/xml');
    if (doc.getElementsByTagName('parsererror').length) throw damaged();
    nodes += doc.getElementsByTagName('*').length;
    if (nodes > 350000) throw tooBig();
    cache.set(path,doc.documentElement);
    return doc.documentElement;
  }
  const parts = new Map();
  function part(path) {
    if (parts.has(path)) return parts.get(path);
    const node = xml(path);
    if (!node) return;
    const rels = new Map();
    const relFile = path.replace(/([^/]+)$/, '_rels/$1.rels');
    for (const r of children(xml(relFile),'Relationship')) {
      if (attr(r,'TargetMode')?.toLowerCase() === 'external') continue;
      const link = target(path,attr(r,'Target'));
      if (link) rels.set(attr(r,'Id'), {type:attr(r,'Type')?.split('/').pop(), path:link});
    }
    const result = {
      node, tree:at(node,'cSld','spTree'), rels,
      related(type) { for (const r of rels.values()) if (r.type===type) return part(r.path); },
    };
    parts.set(path,result);
    return result;
  }
  function image(owner, id) {
    const item = owner?.rels.get(id);
    if (item?.type !== 'image') return;
    const path = item.path, ext = path.split('.').pop().toLowerCase();
    if (!Object.hasOwn(formats,ext)) return;
    if (urls.has(path)) return urls.get(path);
    const data = read(path);
    if (!data || data.length < 12) return;
    // Check the raster header before exposing a local blob URL.
    const sig = String.fromCharCode(...data.subarray(0,12));
    if (!(sig.startsWith('\x89PNG\r\n\x1a\n') || sig.startsWith('\xff\xd8\xff') ||
        sig.startsWith('GIF8') || sig.startsWith('BM') || (sig.startsWith('RIFF') && sig.endsWith('WEBP')))) return;
    const url = URL.createObjectURL(new Blob([data],{type:'image/'+formats[ext]}));
    urls.set(path,url);
    return url;
  }
  return {part,image};
}

const baseColors = {lt1:'FFFFFF',dk1:'000000',lt2:'E7E6E6',dk2:'44546A',accent1:'4472C4',accent2:'ED7D31',
  accent3:'A5A5A5',accent4:'FFC000',accent5:'5B9BD5',accent6:'70AD47',hlink:'0563C1',folHlink:'954F72'};
const colorAliases = {bg1:'lt1',bg2:'lt2',tx1:'dk1',tx2:'dk2'};
function palette(master, layout, slide) {
  const colors = {...baseColors};
  const theme = master?.related('theme');
  const scheme = at(theme?.node,'themeElements','clrScheme');
  for (const k of Object.keys(colors)) {
    const c = child(scheme,k)?.firstElementChild;
    const value = attr(c,'lastClr') || attr(c,'val');
    if (/^[a-f0-9]{6}$/i.test(value)) colors[k] = value;
  }
  const map = [at(slide.node,'clrMapOvr','overrideClrMapping'),at(layout?.node,'clrMapOvr','overrideClrMapping'),child(master?.node,'clrMap')];
  const result = Object.create(null);
  for (const key of [...Object.keys(colors), ...Object.keys(colorAliases)])
    result[key] = colors[inherited(map,key,colorAliases[key] || key)] || colors[key];
  return result;
}
function color(fill, ctx) {
  const c = fill?.firstElementChild;
  if (!c) return;
  const val = attr(c,'val');
  const hex = c.localName==='schemeClr' ? ctx.colors[val] : attr(c,'lastClr') || val;
  if (!/^[\da-f]{6}$/i.test(hex)) {
    if (c.localName==='prstClr' && /^(black|white|gray|red|blue|green|yellow|orange|purple|cyan|magenta)$/i.test(val)) return val;
    return;
  }
  let rgb = hex.match(/../g).map(s=>parseInt(s,16)), opacity=1;
  for (const f of c.children) {
    const v = clamp(num(f,'val')/100000,0,2);
    if (f.localName==='alpha') opacity=v;
    else if (f.localName==='shade' || f.localName==='lumMod') rgb=rgb.map(n=>n*v);
    else if (f.localName==='lumOff') rgb=rgb.map(n=>n+255*v);
    else if (f.localName==='tint') rgb=rgb.map(n=>255-(255-n)*v);
  }
  return 'rgba('+rgb.map(n=>clamp(Math.round(n),0,255)).join(',')+','+opacity+')';
}

function imageFill(el, fill, ctx, owner) {
  const blip = child(fill,'blip');
  const url = ctx.pack.image(owner,rel(blip,'embed'));
  if (!url) return false;
  const crop = child(fill,'srcRect');
  const [l,r,t,b] = ['l','r','t','b'].map(side=>clamp(num(crop,side)/100000,-5,1));
  const w = 100 / Math.max(0.02,1-l-r), h = 100 / Math.max(0.02,1-t-b);
  const img = div(el,'qs-picture','img');
  img.alt=''; img.draggable=false;
  img.decoding=ctx.page===1?'auto':'async';
  img.loading=ctx.page<=2?'eager':'lazy';
  Object.assign(img.style,{left:-l*w+'%',top:-t*h+'%',width:w+'%',height:h+'%',
    opacity:clamp(num(child(blip,'alphaModFix'),'amt',100000)/100000,0,1)});
  img.src=url;
  return true;
}
function paint(el, pr, ref, ctx, owner) {
  if (child(pr,'noFill')) return;
  const solid = color(child(pr,'solidFill'),ctx);
  if (solid) { el.style.backgroundColor=solid; return; }
  const gradient = child(pr,'gradFill');
  if (gradient) {
    const stops = children(child(gradient,'gsLst'),'gs').slice(0,24).map(g=>
      (color(g,ctx) || 'transparent')+' '+(clamp(num(g,'pos')/1000,0,100))+'%');
    if (stops.length>1) el.style.backgroundImage='linear-gradient('+(num(child(gradient,'lin'),'ang')/60000+90)+'deg,'+stops.join(',')+')';
    return;
  }
  if (child(pr,'blipFill')) { imageFill(el,child(pr,'blipFill'),ctx,owner); return; }
  if (ref && attr(ref,'idx') !== '0') el.style.backgroundColor=color(ref,ctx) || '';
}
function stroke(line, ref, ctx) {
  if (child(line,'noFill')) return 'none';
  const value = color(child(line,'solidFill'),ctx) || (num(ref,'idx') ? color(ref,ctx) : undefined);
  if (!value) return '';
  const dash = attr(child(line,'prstDash'),'val') || 'solid';
  return px(clamp(emu(num(line,'w',12700)),0.5,80))+' '+(dash==='solid'?'solid':dash==='dot'?'dotted':'dashed')+' '+value;
}

function placeholder(shape) {
  return at(shape?.firstElementChild,'nvPr','ph');
}
function placeholders(part) {
  if (!part?.tree) return [];
  if (!part.ph) part.ph = Array.from(part.tree.children).filter(s=>placeholder(s));
  return part.ph;
}
function inheritedShape(shape, ctx) {
  const ph=placeholder(shape);
  if (!ph) return {shapes:[shape],type:''};
  const idx = num(ph,'idx');
  const layout = placeholders(ctx.layout).find(s=>num(placeholder(s),'idx')===idx);
  const type = inherited([ph,placeholder(layout)],'type','obj');
  const style = type==='ctrTitle' ? 'title' : ['obj','subTitle','chart','tbl','pic'].includes(type) ? 'body' : type;
  const master = placeholders(ctx.master).find(s=>attr(placeholder(s),'type')===style);
  return {shapes:[shape,layout,master].filter(Boolean),type:style};
}
function fontSize(props, fallback, scale) {
  const n = +inherited(props,'sz',fallback);
  return clamp(points(Number.isFinite(n)?n:1800)*scale,1,1200);
}
function runStyle(el, props, ctx, scale, size, defaultColor) {
  const style=el.style;
  style.fontSize=px(fontSize(props,size,scale));
  style.color=defaultColor;
  if (yes(inherited(props,'b'))) style.fontWeight='700';
  if (yes(inherited(props,'i'))) style.fontStyle='italic';
  const under=inherited(props,'u','none')!=='none', strike=inherited(props,'strike','noStrike')!=='noStrike';
  if (under || strike) style.textDecoration=[under?'underline':'',strike?'line-through':''].join(' ').trim();
  const spacing = +inherited(props,'spc',0);
  if (spacing) style.letterSpacing=px(points(clamp(spacing,-800,4000)));
  const baseline = +inherited(props,'baseline',0);
  if (baseline) style.verticalAlign=clamp(baseline/1000,-100,100)+'%';
  const families=[];
  for (const part of ['latin','ea','cs']) {
    const family=attr(first(props,part),'typeface');
    if (family && /^[\p{L}\p{N} ._-]{1,80}$/u.test(family)) families.push('"'+family+'"');
  }
  if (families.length) style.fontFamily=[...families,'"Microsoft YaHei"','sans-serif'].join(',');
  const bg=color(first(props,'highlight'),ctx);
  if (bg) style.backgroundColor=bg;
}
function spacing(props, key, font, fallback) {
  const value=first(props,key)?.firstElementChild;
  if (!value) return fallback;
  const v=num(value,'val');
  return px(clamp(value.localName==='spcPct' ? v/100000*font : points(v),0,2000));
}

function textBox(parent, bodies, ctx, type, extra) {
  const body=bodies[0], paragraphs=children(body,'p');
  if (!paragraphs.length) return;
  const box=div(parent,'qs-text');
  const bodyProps=[extra,...bodies.map(b=>child(b,'bodyPr'))].filter(Boolean);
  const pad = (name, def) => {
    const key = extra ? 'mar'+name.toUpperCase() : name+'Ins';
    return px(Math.max(0,emu(+inherited(bodyProps,key,def))));
  };
  box.style.padding=[pad('t',45720),pad('r',91440),pad('b',45720),pad('l',91440)].join(' ');
  const anchor=inherited(bodyProps,'anchor',extra?'ctr':'t');
  box.style.justifyContent=anchor==='ctr'?'center':anchor==='b'?'flex-end':'flex-start';
  if (inherited(bodyProps,'wrap')==='none') box.style.whiteSpace='pre';
  const scale=clamp(num(first(bodyProps,'normAutofit'),'fontScale',100000)/100000,0.1,1);
  const masterStyle=at(ctx.master?.node,'txStyles',type==='title'?'titleStyle':type==='body'?'bodyStyle':'otherStyle');
  const lists=bodies.map(b=>child(b,'lstStyle')).filter(Boolean);
  const size=type==='title'?3200:extra?1400:1800;
  const defaultColor=ctx.fontColor || '#'+ctx.colors.tx1;
  const counters=[];
  for (const [i,p] of paragraphs.entries()) {
    if (++ctx.budget.elements>50000) throw tooBig();
    const pp=child(p,'pPr'), lvl=clamp(num(pp,'lvl'),0,8);
    const level='lvl'+(lvl+1)+'pPr';
    const paragraphStyle=s=>[child(s,level),child(s,'defPPr')];
    const local=[pp,...lists.flatMap(paragraphStyle)].filter(Boolean);
    const props=[...local,...paragraphStyle(masterStyle),...paragraphStyle(ctx.defaults)].filter(Boolean);
    const def=props.map(p=>child(p,'defRPr')).filter(Boolean);
    const runs=Array.from(p.children).filter(r=>['r','fld','br'].includes(r.localName));
    const initial=child(runs[0],'rPr') || child(p,'endParaRPr');
    const font=fontSize([initial,...def],size,scale);
    const line=div(box,'qs-p');
    const alignment=inherited(local,'algn',ctx.center?'ctr':inherited(props,'algn'));
    line.style.textAlign=alignment==='ctr'?'center':alignment==='r'?'right':alignment==='just'?'justify':'left';
    line.style.fontSize=px(font);
    line.style.color=defaultColor;
    if (yes(inherited(props,'rtl'))) line.dir='rtl';
    line.style.lineHeight=spacing(props,'lnSpc',font*1.22,'1.22');
    if (i>0) line.style.marginTop=spacing(props,'spcBef',font,'0');
    line.style.marginBottom=spacing(props,'spcAft',font,'0');
    const left=emu(+inherited(props,'marL',0)), indent=emu(+inherited(props,'indent',0));
    line.style.marginLeft=px(left);
    line.style.marginRight=px(emu(+inherited(props,'marR',0)));
    const bullet=props.map(p=>child(p,'buNone') || child(p,'buChar') || child(p,'buAutoNum')).find(Boolean);
    if (bullet && bullet.localName!=='buNone' && runs.length) {
      const marker=div(line,'qs-bullet','span');
      counters[lvl]=(counters[lvl] || num(bullet,'startAt',1)-1)+1;
      marker.textContent=(attr(bullet,'char') || counters[lvl]+'.').replace(/[\uf000-\uf8ff]/g,'•');
      marker.style.color=color(first(def,'solidFill'),ctx) || defaultColor;
      if (indent<0) { marker.style.marginLeft=px(indent); marker.style.width=px(-indent); }
    } else if (indent>0) line.style.textIndent=px(indent);
    if (!runs.length) line.append(document.createElement('br'));
    for (const run of runs) {
      if (++ctx.budget.elements>50000) throw tooBig();
      if (run.localName==='br') { line.append(document.createElement('br')); continue; }
      const span=div(line,'','span');
      const rp=child(run,'rPr');
      const runColor=color(child(rp,'solidFill'),ctx) || color(first(local,'defRPr','solidFill'),ctx)
        || ctx.fontColor || color(first(def,'solidFill'),ctx) || defaultColor;
      runStyle(span,[rp,...def],ctx,scale,size,runColor);
      const text=child(run,'t')?.textContent || '';
      span.textContent=attr(run,'type')?.toLowerCase()==='slidenum'?String(ctx.page):text;
      ctx.budget.chars+=text.length;
      if (ctx.budget.chars>3000000) throw tooBig();
    }
  }
}

function table(parent, tbl, ctx) {
  const el=div(parent,'qs-table','table');
  const props=child(tbl,'tblPr');
  const grid=children(child(tbl,'tblGrid'),'gridCol');
  const colgroup=div(el,'','colgroup');
  const total=grid.reduce((sum,c)=>sum+num(c,'w'),0);
  if (total) for (const c of grid) div(colgroup,'','col').style.width=100*num(c,'w')/total+'%';
  const tbody=div(el,'','tbody');
  const rows=children(tbl,'tr');
  for (const [i,row] of rows.entries()) {
    const tr=div(tbody,'','tr');
    tr.style.height=px(emu(num(row,'h')));
    const header=!i && yes(attr(props,'firstRow'));
    for (const cell of children(row,'tc')) {
      if (++ctx.budget.elements>50000) throw tooBig();
      if (yes(attr(cell,'hMerge')) || yes(attr(cell,'vMerge'))) continue;
      const td=div(tr,'','td'), cp=child(cell,'tcPr');
      td.colSpan=clamp(num(cell,'gridSpan',1),1,1000);
      td.rowSpan=clamp(num(cell,'rowSpan',1),1,rows.length);
      const box=div(td,'qs-cell');
      td.style.backgroundColor=header?'#'+ctx.colors.accent1:i%2 && yes(attr(props,'bandRow'))?'#eef2f6':'white';
      paint(td,cp,null,ctx,ctx.slide);
      for (const side of ['Left','Right','Top','Bottom']) {
        const border=stroke(child(cp,'ln'+side[0]),null,ctx);
        if (border) td.style['border'+side]=border;
      }
      if (header) box.style.fontWeight='bold';
      const lightText=header && !child(cp,'solidFill');
      textBox(box,[child(cell,'txBody')],{...ctx,fontColor:lightText?'#ffffff':null},'',cp || cell);
    }
  }
}

function shapeTree(parent, tree, owner, ctx, depth = 0) {
  if (!tree) return;
  if (depth > 18) throw tooBig();
  for (const shape of tree.children) {
    const kind=shape.localName;
    if (kind==='AlternateContent') {
      shapeTree(parent,child(shape,'Fallback') || child(shape,'Choice'),owner,ctx,depth+1);
      continue;
    }
    if (!['sp','pic','cxnSp','graphicFrame','grpSp'].includes(kind)) continue;
    if (++ctx.budget.elements>50000) throw tooBig();
    if (ctx.slide !== owner && placeholder(shape)) continue;
    const info=child(shape.firstElementChild,'cNvPr');
    if (yes(attr(info,'hidden'))) continue;
    const {shapes,type}=inheritedShape(shape,ctx);
    const pr=shapes.map(s=>child(s,'spPr'));
    const x=child(shape,'xfrm') || at(shape,'grpSpPr','xfrm') || first(pr,'xfrm');
    if (!x) continue;
    const off=child(x,'off'), ext=child(x,'ext');
    const w=emu(num(ext,'cx')), h=emu(num(ext,'cy'));
    const box=div(parent,'qs-shape');
    Object.assign(box.style,{left:px(emu(num(off,'x'))),top:px(emu(num(off,'y'))),width:px(w),height:px(h)});
    const angle=num(x,'rot')/60000, sx=yes(attr(x,'flipH'))?-1:1, sy=yes(attr(x,'flipV'))?-1:1;
    if (angle || sx<0 || sy<0) box.style.transform='rotate('+angle+'deg) scale('+sx+','+sy+')';
    if (kind==='grpSp') {
      const inner=div(box,'qs-group'), co=child(x,'chOff'), ce=child(x,'chExt');
      const kx=clamp(w/(emu(num(ce,'cx')) || w || 1),0.0001,1000);
      const ky=clamp(h/(emu(num(ce,'cy')) || h || 1),0.0001,1000);
      inner.style.transform='scale('+kx+','+ky+') translate('+px(-emu(num(co,'x')))+','+px(-emu(num(co,'y')))+')';
      shapeTree(inner,shape,owner,ctx,depth+1);
      continue;
    }
    if (kind==='graphicFrame') {
      const data=at(shape,'graphic','graphicData');
      if (child(data,'tbl')) table(box,child(data,'tbl'),ctx);
      else {
        const preview=at(data,'oleObj','pic','blipFill');
        if (!(preview && imageFill(box,preview,ctx,owner))) {
          const hint=div(box,'qs-missing');
          hint.textContent='请切换到打印版式查看此对象';
        }
      }
      continue;
    }
    const geom=attr(first(pr,'prstGeom'),'prst');
    const border=stroke(first(pr,'ln'),first(shapes,'style','lnRef'),ctx);
    if (kind==='cxnSp' || geom==='line') {
      const line=div(box,'qs-line');
      line.style.width=px(Math.hypot(w,h));
      line.style.borderTop=border || '1px solid #89959a';
      line.style.transform='rotate('+Math.atan2(h,w)+'rad)';
      continue;
    }
    const layer=div(box,'qs-paint');
    if (geom==='ellipse') layer.style.borderRadius='50%';
    if (geom==='roundRect') layer.style.borderRadius=px(Math.min(w,h)/6);
    if (geom==='triangle') layer.style.clipPath='polygon(50% 0,100% 100%,0 100%)';
    if (geom==='diamond') layer.style.clipPath='polygon(50% 0,100% 50%,50% 100%,0 50%)';
    if (border) layer.style.border=border;
    if (kind==='pic') {
      if (!imageFill(layer,child(shape,'blipFill'),ctx,owner)) {
        const hint=div(layer,'qs-missing');
        hint.textContent='图片无法预览';
      }
    } else {
      const fillPr=pr.find(p=>['noFill','solidFill','gradFill','blipFill'].some(k=>child(p,k)));
      paint(layer,fillPr,first(shapes,'style','fillRef'),ctx,owner);
    }
    if (child(shape,'txBody')) {
      const fontColor=color(first(shapes,'style','fontRef'),ctx);
      const center=!!fontColor && !type && !yes(attr(at(shape,'nvSpPr','cNvSpPr'),'txBox'));
      textBox(box,shapes.map(s=>child(s,'txBody')),{...ctx,fontColor,center},type);
    }
  }
}

function buildSlide(root, part, page, common) {
  const slide=common.pack.part(part);
  if (!slide?.tree) throw damaged();
  const layout=slide.related('slideLayout');
  const master=layout?.related('slideMaster');
  const ctx={...common,slide,layout,master,page,colors:palette(master,layout,slide)};
  const outer=div(root,'quick-slide','section');
  outer.dataset.slide=String(page);
  const hidden=no(attr(slide.node,'show'));
  if (hidden) outer.dataset.hiddenSlide='true';
  outer.setAttribute('aria-label','幻灯片 '+page+(hidden?'，放映时跳过':''));
  const sheet=div(outer,'qs-sheet');
  sheet.style.width=px(common.width);
  sheet.style.height=px(common.height);
  for (const owner of [slide,layout,master]) {
    const bg=at(owner?.node,'cSld','bg');
    if (bg) {
      const backdrop=div(sheet,'qs-paint');
      paint(backdrop,child(bg,'bgPr'),child(bg,'bgRef'),ctx,owner);
      break;
    }
  }
  if (!no(attr(slide.node,'showMasterSp'))) {
    if (master && !no(attr(layout?.node,'showMasterSp'))) shapeTree(sheet,master.tree,master,ctx);
    if (layout) shapeTree(sheet,layout.tree,layout,ctx);
  }
  shapeTree(sheet,slide.tree,slide,ctx);
}

// Keep only one extra copy of the sanitized sheet while presenting. Reusing
// the preview's blob URLs avoids a second parse, and leaves search ranges intact.
function slideshow(slides, width, height, from, finish) {
  const total=slides.length;
  const dialog=div(document.body,'qs-show','dialog');
  dialog.setAttribute('aria-label','幻灯片放映');
  const frame=div(dialog,'quick-slide');
  const bar=div(dialog,'qs-controls');
  bar.setAttribute('role','group');
  bar.setAttribute('aria-label','放映控制');
  const button=(label,action)=>{
    const b=div(bar,'','button');
    b.type='button';
    b.textContent=label;
    b.onclick=action;
    return b;
  };
  const prev=button('上一页',()=>move(page-1));
  const status=div(bar,'qs-progress','span');
  status.setAttribute('aria-live','polite');
  const next=button('下一页',()=>move(page+1));
  const exit=button('退出放映',close);
  exit.title='退出放映  Esc';
  const controller=new AbortController();
  const {signal}=controller;
  let page=0, hideTimer, wheelReady=0;
  const observer=new ResizeObserver(fit);

  function fit() {
    const scale=Math.min(dialog.clientWidth/width,dialog.clientHeight/height);
    frame.style.setProperty('--qs-width',px(width*scale));
    frame.style.setProperty('--qs-height',px(height*scale));
    frame.style.setProperty('--qs-scale',String(scale));
  }
  function wake() {
    dialog.classList.remove('qs-idle');
    clearTimeout(hideTimer);
    hideTimer=setTimeout(()=>dialog.classList.add('qs-idle'),2400);
  }
  function move(n) {
    if (n>total) { close(); return; }
    if (n<1 || n===page) return;
    const sheet=slides[n-1].firstElementChild.cloneNode(true);
    for (const img of sheet.querySelectorAll('img')) img.loading='eager';
    frame.replaceChildren(sheet);
    page=n;
    frame.setAttribute('aria-label','幻灯片 '+page);
    status.textContent=page+' / '+total;
    if (page===1 && document.activeElement===prev) dialog.focus();
    prev.disabled=page===1;
    next.textContent=page===total?'结束放映':'下一页';
  }
  function close() {
    if (signal.aborted) return;
    controller.abort();
    observer.disconnect();
    clearTimeout(hideTimer);
    dialog.close();
    dialog.remove();
    finish(Number(slides[page-1].dataset.slide));
  }
  function onKey(e) {
    const activeDialog=e.target.closest?.('dialog');
    if (activeDialog && activeDialog!==dialog) return;
    e.stopPropagation();
    if (e.key==='Tab') { wake(); return; }
    if (e.key==='Enter' && e.target.matches?.('button:focus-visible')) return;
    e.preventDefault();
    if (e.key==='Escape') close();
    else if (['ArrowDown','ArrowRight','PageDown',' ','Enter'].includes(e.key)) {
      if (page<total || !e.repeat) move(page+1);
    } else if (['ArrowUp','ArrowLeft','PageUp','Backspace'].includes(e.key)) move(page-1);
    else if (e.key==='Home') move(1);
    else if (e.key==='End') move(total);
  }
  dialog.addEventListener('cancel',e=>{ e.preventDefault(); close(); },{signal});
  dialog.addEventListener('close',close,{signal});
  dialog.addEventListener('pointermove',wake,{signal});
  dialog.addEventListener('click',e=>{ if (!bar.contains(e.target)) move(page+1); },{signal});
  dialog.addEventListener('wheel',e=>{
    e.preventDefault(); e.stopPropagation();
    if (e.ctrlKey || !e.deltaY || performance.now()<wheelReady) return;
    wheelReady=performance.now()+320;
    move(clamp(page+Math.sign(e.deltaY),1,total));
  },{signal,passive:false});
  window.addEventListener('keydown',onKey,{signal,capture:true});
  move(from);
  dialog.showModal();
  dialog.focus();
  fit();
  observer.observe(dialog);
  wake();
  return close;
}

function attach(container, root, width, height, release) {
  const pages=root.childElementCount;
  const gap=18;
  let zoom=100, stride=0, current=1, closed=false, pending=0, stopShow=null;
  const observer=new ResizeObserver(layout);
  function onScroll() {
    if (!stride || closed || container.clientHeight===0) return;
    const center=container.scrollTop+Math.min(stride,container.clientHeight)/2;
    const page=clamp(1+Math.floor(center/stride),1,pages);
    if (page!==current) {
      current=page;
      api.onPage?.(current);
    }
  }
  function layout() {
    if (closed || container.clientWidth<1) return;
    const position=pending ? pending-1 : stride ? container.scrollTop/stride : current-1;
    pending=0;
    const viewport=container.clientWidth;
    const widthPx=Math.max(16,viewport-44)*zoom/100;
    const scale=widthPx/width, heightPx=height*scale;
    stride=heightPx+gap;
    root.style.width=px(Math.max(viewport,widthPx+44));
    root.style.setProperty('--qs-width',px(widthPx));
    root.style.setProperty('--qs-height',px(heightPx));
    root.style.setProperty('--qs-scale',String(scale));
    // Even at minimum zoom a jump to the last page must reach its own stride.
    root.style.paddingBottom=px(Math.max(gap,container.clientHeight-stride));
    container.scrollTop=position*stride;
    onScroll();
  }
  const api={
    pages, onPage:null, slideSize:{width,height},
    get presenting() { return !!stopShow; },
    present({from=current,onExit}={}) {
      if (closed || stopShow || !container.isConnected) return false;
      // A hidden slide may contain private presenter material. Keep it in the
      // reader, but never put it on the presentation surface.
      const slides=Array.from(root.children).filter(el=>!el.dataset.hiddenSlide);
      if (!slides.length) return false;
      const requested=clamp(Math.round(Number(from)||1),1,pages);
      const start=slides.findIndex(el=>Number(el.dataset.slide)>=requested)+1 || 1;
      stopShow=slideshow(slides,width,height,start,page=>{
        stopShow=null;
        api.go(page);
        onExit?.();
      });
      return true;
    },
    stopPresent() { stopShow?.(); },
    go(value) {
      if (closed) return;
      const page=clamp(Math.round(Number(value) || 1),1,pages);
      if (!stride || !container.clientWidth) { pending=page; return; }
      container.scrollTop=(page-1)*stride;
      onScroll();
    },
    zoom(percent) {
      if (closed) return;
      zoom=clamp(Number(percent)||100,10,600);
      layout();
    },
    dispose() {
      if (closed) return;
      closed=true;
      api.stopPresent();
      observer.disconnect();
      container.removeEventListener('scroll',onScroll);
      api.onPage=null;
      root.remove();
      root.replaceChildren();
      release();
    },
  };
  container.replaceChildren(root);
  container.scrollTop=container.scrollLeft=0;
  layout();
  observer.observe(container);
  container.addEventListener('scroll',onScroll,{passive:true});
  return api;
}

export async function mountSlides(container, bytes, ext, signal) {
  const urls=new Map();
  function release() {
    for (const url of urls.values()) URL.revokeObjectURL(url);
    urls.clear();
  }
  try {
    signal?.throwIfAborted();
    if (ext && !/^\.?(pptx|pptm|ppsx|ppsm|potx|potm)$/i.test(ext)) throw new Error('此演示文稿格式需要使用打印版式。');
    const pack=archive(bytes,urls);
    const doc=pack.part('ppt/presentation.xml');
    if (!doc) throw damaged();
    const ids=children(child(doc.node,'sldIdLst'),'sldId');
    if (!ids.length) throw new Error('演示文稿中没有可显示的幻灯片。');
    if (ids.length>500) throw tooBig();
    const size=child(doc.node,'sldSz');
    const width=emu(num(size,'cx',9144000)),height=emu(num(size,'cy',6858000));
    if (width<24 || height<24 || width/height>12 || height/width>12) throw damaged();
    const common={pack,width,height,defaults:child(doc.node,'defaultTextStyle'),budget:{elements:0,chars:0}};
    const root=document.createElement('div');
    root.style.cssText='display:flex;flex-direction:column;gap:18px;padding-top:18px;overflow-anchor:none';
    let last=performance.now();
    for (const [i,id] of ids.entries()) {
      const ref=doc.rels.get(rel(id));
      if (ref?.type!=='slide') throw damaged();
      buildSlide(root,ref.path,i+1,common);
      if (performance.now()-last>16) {
        await new Promise(done=>setTimeout(done,0));
        signal?.throwIfAborted();
        last=performance.now();
      }
    }
    return attach(container,root,width,height,release);
  } catch (e) {
    release();
    signal?.throwIfAborted();
    if (/[\u4e00-\u9fff]/.test(e?.message)) throw e;
    throw damaged();
  }
}
