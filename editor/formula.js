/* Adapted from 轻页Office (MIT) for homeffice办公. */
/* 轻页 Office — 公式引擎：词法/语法分析、求值、函数库、数字格式、引用改写
   不依赖 DOM，可在 Node 中单独测试。 */
(function (root) {
  'use strict';
  const E = (code) => ({ err: code });
  const isErr = (v) => v !== null && typeof v === 'object' && 'err' in v;
  const isRange = (v) => v !== null && typeof v === 'object' && 'rows' in v;
  const MAXR = 1048576, MAXC = 16384;

  function colName(c) { let s = ''; c++; while (c > 0) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); } return s; }
  function colIndex(s) { let n = 0; s = s.toUpperCase(); for (let i = 0; i < s.length; i++) n = n * 26 + (s.charCodeAt(i) - 64); return n - 1; }
  const addr = (r, c) => colName(c) + (r + 1);

  /* ---------------- 词法分析 ---------------- */
  const RE_SHEET = /^(?:'((?:[^']|'')+)'|([A-Za-z_\u4e00-\u9fff][\w.\u4e00-\u9fff]*))!/;
  const RE_CELL = /^(\$?)([A-Za-z]{1,3})(\$?)([1-9]\d{0,6})(?![\w(])/;
  const RE_COLR = /^(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})(?![\w(])/;
  const RE_ROWR = /^(\$?)([1-9]\d*):(\$?)([1-9]\d*)(?![\w.])/;
  const RE_NUM = /^(?:\d+\.?\d*(?:[eE][+-]?\d+)?|\.\d+(?:[eE][+-]?\d+)?)/;
  const RE_NAME = /^[A-Za-z_\u4e00-\u9fff][\w.\u4e00-\u9fff]*/;
  const RE_ERR = /^#(?:N\/A|REF!|VALUE!|DIV\/0!|NAME\?|NUM!|NULL!)/;
  const OPS2 = ['<=', '>=', '<>'];

  function tokenize(src) {
    const out = [];
    let i = 0;
    const n = src.length;
    while (i < n) {
      const ch = src[i];
      if (ch === ' ' || ch === '\t' || ch === '\n' || ch === '\r') { i++; continue; }
      const rest = src.slice(i);
      let m;
      if (ch === '"') {
        let j = i + 1, s = '';
        while (j < n) { if (src[j] === '"') { if (src[j + 1] === '"') { s += '"'; j += 2; continue; } break; } s += src[j++]; }
        if (j >= n) throw new Error('字符串缺少结束引号');
        out.push({ t: 'str', v: s, start: i, end: j + 1 }); i = j + 1; continue;
      }
      if ((m = RE_ERR.exec(rest))) { out.push({ t: 'err', v: m[0], start: i, end: i + m[0].length }); i += m[0].length; continue; }
      // 工作表前缀
      let sheet = null, sl = 0;
      if ((m = RE_SHEET.exec(rest))) { sheet = m[1] != null ? m[1].replace(/''/g, "'") : m[2]; sl = m[0].length; }
      const body = sl ? rest.slice(sl) : rest;
      if ((m = RE_CELL.exec(body))) {
        out.push({ t: 'cell', sheet, ca: !!m[1], c: colIndex(m[2]), ra: !!m[3], r: parseInt(m[4], 10) - 1, start: i, end: i + sl + m[0].length });
        i += sl + m[0].length; continue;
      }
      if ((m = RE_COLR.exec(body))) {
        out.push({ t: 'colr', sheet, a1: !!m[1], c1: colIndex(m[2]), a2: !!m[3], c2: colIndex(m[4]), start: i, end: i + sl + m[0].length });
        i += sl + m[0].length; continue;
      }
      if ((m = RE_ROWR.exec(body))) {
        out.push({ t: 'rowr', sheet, a1: !!m[1], r1: parseInt(m[2], 10) - 1, a2: !!m[3], r2: parseInt(m[4], 10) - 1, start: i, end: i + sl + m[0].length });
        i += sl + m[0].length; continue;
      }
      if (sl) throw new Error('无效的引用');
      if ((m = RE_NUM.exec(rest))) { out.push({ t: 'num', v: parseFloat(m[0]), start: i, end: i + m[0].length }); i += m[0].length; continue; }
      if ((m = RE_NAME.exec(rest))) {
        const up = m[0].toUpperCase();
        let j = i + m[0].length;
        while (src[j] === ' ') j++;
        if (src[j] === '(') out.push({ t: 'fn', v: up, start: i, end: i + m[0].length });
        else if (up === 'TRUE' || up === 'FALSE') out.push({ t: 'bool', v: up === 'TRUE', start: i, end: i + m[0].length });
        else out.push({ t: 'name', v: up, start: i, end: i + m[0].length });
        i += m[0].length; continue;
      }
      const two = src.substr(i, 2);
      if (OPS2.includes(two)) { out.push({ t: 'op', v: two, start: i, end: i + 2 }); i += 2; continue; }
      if ('+-*/^&=<>%(),:;{}'.includes(ch)) { out.push({ t: 'op', v: ch === ';' ? ',' : ch, start: i, end: i + 1 }); i++; continue; }
      // 全角符号容错
      const half = { '（': '(', '）': ')', '，': ',', '：': ':', '＋': '+', '－': '-', '＊': '*', '／': '/' }[ch];
      if (half) { out.push({ t: 'op', v: half, start: i, end: i + 1 }); i++; continue; }
      throw new Error('无法识别的字符：' + ch);
    }
    return out;
  }

  /* ---------------- 语法分析 ---------------- */
  function parse(src) {
    const toks = tokenize(src);
    let p = 0;
    const peek = () => toks[p];
    const isOp = (v) => toks[p] && toks[p].t === 'op' && toks[p].v === v;
    const eat = (v) => { if (!isOp(v)) throw new Error('缺少 ' + v); p++; };

    function cmp() {
      let l = cat();
      while (toks[p] && toks[p].t === 'op' && ['=', '<>', '<', '>', '<=', '>='].includes(toks[p].v)) { const op = toks[p++].v; l = { t: 'bin', op, l, r: cat() }; }
      return l;
    }
    function cat() { let l = add(); while (isOp('&')) { p++; l = { t: 'bin', op: '&', l, r: add() }; } return l; }
    function add() { let l = mul(); while (isOp('+') || isOp('-')) { const op = toks[p++].v; l = { t: 'bin', op, l, r: mul() }; } return l; }
    function mul() { let l = pow(); while (isOp('*') || isOp('/')) { const op = toks[p++].v; l = { t: 'bin', op, l, r: pow() }; } return l; }
    function pow() { let l = unary(); while (isOp('^')) { p++; l = { t: 'bin', op: '^', l, r: unary() }; } return l; }
    function unary() {
      if (isOp('-')) { p++; return { t: 'neg', x: unary() }; }
      if (isOp('+')) { p++; return unary(); }
      return postfix();
    }
    function postfix() { let x = primary(); while (isOp('%')) { p++; x = { t: 'pct', x }; } return x; }
    function refOf(tk) { return { t: 'ref', sheet: tk.sheet, r: tk.r, c: tk.c }; }
    function primary() {
      const tk = peek();
      if (!tk) throw new Error('公式不完整');
      if (tk.t === 'num' || tk.t === 'str' || tk.t === 'bool' || tk.t === 'err') { p++; return { t: tk.t, v: tk.v }; }
      if (tk.t === 'cell') {
        p++;
        if (isOp(':') && toks[p + 1] && toks[p + 1].t === 'cell') {
          const b = toks[p + 1]; p += 2;
          return { t: 'range', sheet: tk.sheet, r1: Math.min(tk.r, b.r), c1: Math.min(tk.c, b.c), r2: Math.max(tk.r, b.r), c2: Math.max(tk.c, b.c) };
        }
        return refOf(tk);
      }
      if (tk.t === 'colr') { p++; return { t: 'range', sheet: tk.sheet, r1: 0, c1: Math.min(tk.c1, tk.c2), r2: MAXR - 1, c2: Math.max(tk.c1, tk.c2) }; }
      if (tk.t === 'rowr') { p++; return { t: 'range', sheet: tk.sheet, r1: Math.min(tk.r1, tk.r2), c1: 0, r2: Math.max(tk.r1, tk.r2), c2: MAXC - 1 }; }
      if (tk.t === 'fn') {
        p++; eat('(');
        const args = [];
        if (!isOp(')')) {
          for (;;) {
            if (isOp(',') || isOp(')')) args.push({ t: 'empty' }); else args.push(cmp());
            if (isOp(',')) { p++; if (isOp(')')) { args.push({ t: 'empty' }); break; } continue; }
            break;
          }
        }
        eat(')');
        return { t: 'call', name: tk.v, args };
      }
      if (tk.t === 'name') { p++; return { t: 'err', v: '#NAME?' }; }
      if (isOp('(')) { p++; const x = cmp(); eat(')'); return x; }
      if (isOp('{')) { // 数组常量 {1,2,3}
        p++; const row = [];
        while (!isOp('}')) { const x = unary(); row.push(x); if (isOp(',')) p++; else if (!isOp('}')) throw new Error('数组常量有误'); }
        p++; return { t: 'arr', items: row };
      }
      throw new Error('公式有误');
    }
    const ast = cmp();
    if (p < toks.length) throw new Error('公式有多余内容');
    return ast;
  }

  /* ---------------- 值转换（出错时抛出错误值） ---------------- */
  const top = (v) => (isRange(v) ? (v.rows[0] ? (v.rows[0][0] === undefined ? null : v.rows[0][0]) : null) : v);
  function parseDateStr(s) {
    let m = /^(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})日?(?:[ T]+(\d{1,2}):(\d{2})(?::(\d{2}))?)?$/.exec(s);
    if (m) {
      const y = +m[1], mo = +m[2], d = +m[3];
      if (mo < 1 || mo > 12 || d < 1 || d > 31) return null;
      return Date.UTC(y, mo - 1, d) / 864e5 + 25569 + ((+m[4] || 0) * 3600 + (+m[5] || 0) * 60 + (+m[6] || 0)) / 86400;
    }
    m = /^(\d{1,2}):(\d{2})(?::(\d{2}))?$/.exec(s);
    if (m && +m[1] < 24 && +m[2] < 60) return (+m[1] * 3600 + +m[2] * 60 + (+m[3] || 0)) / 86400;
    return null;
  }
  function num(v) {
    v = top(v);
    if (isErr(v)) throw v;
    if (v == null || v === '') return 0;
    if (typeof v === 'number') return v;
    if (typeof v === 'boolean') return v ? 1 : 0;
    const s = String(v).trim();
    if (s === '') return 0;
    const n = Number(s.replace(/,/g, ''));
    if (!isNaN(n)) return n;
    if (/%$/.test(s)) { const q = Number(s.slice(0, -1)); if (!isNaN(q)) return q / 100; }
    const d = parseDateStr(s);
    if (d != null) return d;
    throw E('#VALUE!');
  }
  function numToStr(n) {
    if (!isFinite(n)) return '#NUM!';
    if (Number.isInteger(n) && Math.abs(n) < 1e15) return String(n);
    let s = String(parseFloat(n.toPrecision(15)));
    return s;
  }
  function str(v) {
    v = top(v);
    if (isErr(v)) throw v;
    if (v == null) return '';
    if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
    if (typeof v === 'number') return numToStr(v);
    return String(v);
  }
  function bool(v) {
    v = top(v);
    if (isErr(v)) throw v;
    if (typeof v === 'string') { const u = v.toUpperCase(); if (u === 'TRUE') return true; if (u === 'FALSE') return false; if (v === '') return false; throw E('#VALUE!'); }
    return !!v;
  }
  function eachVal(args, fn) {
    for (const a of args) {
      if (isRange(a)) { for (const row of a.rows) for (const v of row) fn(v === undefined ? null : v, true); }
      else fn(a, false);
    }
  }
  function nums(args) {
    const out = [];
    eachVal(args, (v, inRange) => {
      if (isErr(v)) throw v;
      if (typeof v === 'number') out.push(v);
      else if (!inRange && v != null) out.push(num(v));
    });
    return out;
  }
  const typeRank = (v) => (v == null ? 0 : typeof v === 'number' ? 1 : typeof v === 'string' ? 2 : 3);
  function compare(a, b) {
    if (a == null && b == null) return 0;
    if (a == null) a = typeof b === 'string' ? '' : typeof b === 'boolean' ? false : 0;
    if (b == null) b = typeof a === 'string' ? '' : typeof a === 'boolean' ? false : 0;
    const ra = typeRank(a), rb = typeRank(b);
    if (ra !== rb) return ra < rb ? -1 : 1;
    if (typeof a === 'string') { const x = a.toLowerCase(), y = b.toLowerCase(); return x < y ? -1 : x > y ? 1 : 0; }
    return a < b ? -1 : a > b ? 1 : 0;
  }
  /* SUMIF / COUNTIF 条件 */
  function criterion(crit) {
    crit = top(crit);
    if (isErr(crit)) throw crit;
    if (typeof crit === 'number' || typeof crit === 'boolean') return (v) => v === crit || (typeof v === 'string' && v !== '' && Number(v) === crit);
    if (crit == null) return (v) => v == null || v === '';
    let s = String(crit), op = '=';
    const m = /^(<=|>=|<>|=|<|>)/.exec(s);
    if (m) { op = m[1]; s = s.slice(op.length); }
    const n = s.trim() === '' ? NaN : Number(s);
    let dateN = NaN;
    if (isNaN(n)) { const d = parseDateStr(s.trim()); if (d != null) dateN = d; }
    const target = !isNaN(n) ? n : !isNaN(dateN) ? dateN : null;
    if (target != null) {
      return (v) => {
        const x = typeof v === 'number' ? v : (typeof v === 'string' && v.trim() !== '' && !isNaN(Number(v)) ? Number(v) : null);
        if (x == null) return op === '<>';
        switch (op) { case '=': return x === target; case '<>': return x !== target; case '<': return x < target; case '>': return x > target; case '<=': return x <= target; default: return x >= target; }
      };
    }
    if (op === '=' || op === '<>') {
      const re = new RegExp('^' + s.replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/~\*/g, '\u0001').replace(/~\?/g, '\u0002').replace(/\*/g, '.*').replace(/\?/g, '.').replace(/\u0001/g, '\\*').replace(/\u0002/g, '\\?') + '$', 'i');
      return (v) => { const hit = re.test(v == null ? '' : typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : String(v)); return op === '=' ? hit : !hit; };
    }
    const t = s.toLowerCase();
    return (v) => { if (typeof v !== 'string') return false; const x = v.toLowerCase(); return op === '<' ? x < t : op === '>' ? x > t : op === '<=' ? x <= t : x >= t; };
  }
  const rangeOf = (v) => (isRange(v) ? v : { rows: [[v]] });
  const flat = (v) => { const out = []; eachVal([v], (x) => out.push(x)); return out; };

  /* 日期 */
  const toSerial = (y, m, d) => Date.UTC(y, m - 1, d) / 864e5 + 25569;
  const fromSerial = (n) => new Date(Math.round((n - 25569) * 864e5));
  const todaySerial = () => { const d = new Date(); return toSerial(d.getFullYear(), d.getMonth() + 1, d.getDate()); };
  const nowSerial = () => { const d = new Date(); return todaySerial() + (d.getHours() * 3600 + d.getMinutes() * 60 + d.getSeconds()) / 86400; };

  /* ---------------- 函数库 ---------------- */
  const FN = {};
  const def = (names, fn) => names.split(',').forEach((n) => { FN[n] = fn; });
  const agg = (fn) => (a) => fn(nums(a));
  const sumArr = (a) => { let s = 0; for (const x of a) s += x; return s; };
  const variance = (a, sample) => { const n = a.length; if (n < (sample ? 2 : 1)) throw E('#DIV/0!'); const m = sumArr(a) / n; let s = 0; for (const x of a) s += (x - m) * (x - m); return s / (sample ? n - 1 : n); };
  const roundTo = (x, d, mode) => {
    const f = Math.pow(10, d);
    const y = Math.abs(x) * f;
    const eps = 1e-9 * Math.max(1, y);
    const r = mode === 'up' ? Math.ceil(y - eps) : mode === 'down' ? Math.floor(y + eps) : Math.round(y + eps);
    return (x < 0 ? -1 : 1) * r / f;
  };

  def('SUM', agg(sumArr));
  def('AVERAGE', agg((a) => { if (!a.length) throw E('#DIV/0!'); return sumArr(a) / a.length; }));
  def('COUNT', (a) => { let n = 0; eachVal(a, (v, r) => { if (typeof v === 'number') n++; else if (!r && typeof v === 'string' && v.trim() !== '' && !isNaN(Number(v))) n++; }); return n; });
  def('COUNTA', (a) => { let n = 0; eachVal(a, (v) => { if (v != null && v !== '') n++; }); return n; });
  def('COUNTBLANK', (a) => { let n = 0; eachVal(a, (v) => { if (v == null || v === '') n++; }); return n; });
  def('MAX', agg((a) => (a.length ? Math.max.apply(null, a) : 0)));
  def('MIN', agg((a) => (a.length ? Math.min.apply(null, a) : 0)));
  def('PRODUCT', agg((a) => a.reduce((x, y) => x * y, 1)));
  def('MEDIAN', agg((a) => { if (!a.length) throw E('#NUM!'); a.sort((x, y) => x - y); const m = a.length >> 1; return a.length % 2 ? a[m] : (a[m - 1] + a[m]) / 2; }));
  def('MODE,MODE.SNGL', agg((a) => { const c = new Map(); let best = null, bn = 1; for (const x of a) { const k = (c.get(x) || 0) + 1; c.set(x, k); if (k > bn) { bn = k; best = x; } } if (best == null) throw E('#N/A'); return best; }));
  def('STDEV,STDEV.S', agg((a) => Math.sqrt(variance(a, true))));
  def('STDEVP,STDEV.P', agg((a) => Math.sqrt(variance(a, false))));
  def('VAR,VAR.S', agg((a) => variance(a, true)));
  def('VARP,VAR.P', agg((a) => variance(a, false)));
  def('LARGE', (a) => { const v = nums([a[0]]).sort((x, y) => y - x); const k = num(a[1]); if (k < 1 || k > v.length) throw E('#NUM!'); return v[Math.floor(k) - 1]; });
  def('SMALL', (a) => { const v = nums([a[0]]).sort((x, y) => x - y); const k = num(a[1]); if (k < 1 || k > v.length) throw E('#NUM!'); return v[Math.floor(k) - 1]; });
  def('RANK,RANK.EQ', (a) => { const x = num(a[0]); const v = nums([a[1]]); const asc = a[2] != null && num(a[2]) !== 0; if (!v.includes(x)) throw E('#N/A'); let r = 1; for (const y of v) if (asc ? y < x : y > x) r++; return r; });
  def('SUMSQ', agg((a) => a.reduce((s, x) => s + x * x, 0)));
  def('SUMPRODUCT', (a) => {
    const arrs = a.map((x) => flat(x));
    const n = arrs[0].length;
    if (arrs.some((x) => x.length !== n)) throw E('#VALUE!');
    let s = 0;
    for (let i = 0; i < n; i++) { let prod = 1; for (const arr of arrs) { const v = arr[i]; if (isErr(v)) throw v; prod *= typeof v === 'number' ? v : typeof v === 'boolean' ? (v ? 1 : 0) : 0; } s += prod; }
    return s;
  });
  function condAgg(a, hasSumRange, firstIsSum) {
    // 返回满足所有条件的数值数组
    let sumR, pairs = [];
    if (firstIsSum) { sumR = rangeOf(a[0]); for (let i = 1; i + 1 < a.length; i += 2) pairs.push([rangeOf(a[i]), criterion(a[i + 1])]); }
    else { pairs.push([rangeOf(a[0]), criterion(a[1])]); sumR = hasSumRange && a[2] != null ? rangeOf(a[2]) : rangeOf(a[0]); }
    const out = [];
    const base = pairs[0][0];
    for (let r = 0; r < base.rows.length; r++) {
      for (let c = 0; c < base.rows[r].length; c++) {
        let ok = true;
        for (const [rg, test] of pairs) { const v = rg.rows[r] ? rg.rows[r][c] : null; if (!test(v === undefined ? null : v)) { ok = false; break; } }
        if (ok) out.push(sumR.rows[r] ? (sumR.rows[r][c] === undefined ? null : sumR.rows[r][c]) : null);
      }
    }
    return out;
  }
  const onlyNums = (arr) => { const o = []; for (const v of arr) { if (isErr(v)) throw v; if (typeof v === 'number') o.push(v); } return o; };
  def('SUMIF', (a) => sumArr(onlyNums(condAgg(a, true, false))));
  def('SUMIFS', (a) => sumArr(onlyNums(condAgg(a, true, true))));
  def('COUNTIF', (a) => condAgg([a[0], a[1]], false, false).length);
  def('COUNTIFS', (a) => condAgg([a[0]].concat(a), true, true).length);
  def('AVERAGEIF', (a) => { const v = onlyNums(condAgg(a, true, false)); if (!v.length) throw E('#DIV/0!'); return sumArr(v) / v.length; });
  def('AVERAGEIFS', (a) => { const v = onlyNums(condAgg(a, true, true)); if (!v.length) throw E('#DIV/0!'); return sumArr(v) / v.length; });
  def('MAXIFS', (a) => { const v = onlyNums(condAgg(a, true, true)); return v.length ? Math.max.apply(null, v) : 0; });
  def('MINIFS', (a) => { const v = onlyNums(condAgg(a, true, true)); return v.length ? Math.min.apply(null, v) : 0; });

  def('ABS', (a) => Math.abs(num(a[0])));
  def('SQRT', (a) => { const x = num(a[0]); if (x < 0) throw E('#NUM!'); return Math.sqrt(x); });
  def('POWER', (a) => Math.pow(num(a[0]), num(a[1])));
  def('EXP', (a) => Math.exp(num(a[0])));
  def('LN', (a) => { const x = num(a[0]); if (x <= 0) throw E('#NUM!'); return Math.log(x); });
  def('LOG10', (a) => { const x = num(a[0]); if (x <= 0) throw E('#NUM!'); return Math.log10(x); });
  def('LOG', (a) => { const x = num(a[0]); const b = a[1] == null ? 10 : num(a[1]); if (x <= 0 || b <= 0) throw E('#NUM!'); return Math.log(x) / Math.log(b); });
  def('MOD', (a) => { const x = num(a[0]), y = num(a[1]); if (y === 0) throw E('#DIV/0!'); return x - y * Math.floor(x / y); });
  def('INT', (a) => Math.floor(num(a[0])));
  def('TRUNC', (a) => roundTo(num(a[0]), a[1] == null ? 0 : num(a[1]), 'down'));
  def('ROUND', (a) => roundTo(num(a[0]), a[1] == null ? 0 : num(a[1])));
  def('ROUNDUP', (a) => roundTo(num(a[0]), a[1] == null ? 0 : num(a[1]), 'up'));
  def('ROUNDDOWN', (a) => roundTo(num(a[0]), a[1] == null ? 0 : num(a[1]), 'down'));
  def('CEILING,CEILING.MATH', (a) => { const x = num(a[0]), s = a[1] == null ? 1 : Math.abs(num(a[1])); if (s === 0) return 0; return Math.ceil(x / s - 1e-12) * s; });
  def('FLOOR,FLOOR.MATH', (a) => { const x = num(a[0]), s = a[1] == null ? 1 : Math.abs(num(a[1])); if (s === 0) throw E('#DIV/0!'); return Math.floor(x / s + 1e-12) * s; });
  def('MROUND', (a) => { const x = num(a[0]), s = num(a[1]); if (s === 0) return 0; return Math.round(x / s) * s; });
  def('SIGN', (a) => Math.sign(num(a[0])));
  def('PI', () => Math.PI);
  def('RAND', () => Math.random());
  def('RANDBETWEEN', (a) => { const lo = Math.ceil(num(a[0])), hi = Math.floor(num(a[1])); return lo + Math.floor(Math.random() * (hi - lo + 1)); });
  def('SIN', (a) => Math.sin(num(a[0]))); def('COS', (a) => Math.cos(num(a[0]))); def('TAN', (a) => Math.tan(num(a[0])));
  def('ASIN', (a) => Math.asin(num(a[0]))); def('ACOS', (a) => Math.acos(num(a[0]))); def('ATAN', (a) => Math.atan(num(a[0])));
  def('ATAN2', (a) => Math.atan2(num(a[1]), num(a[0])));
  def('RADIANS', (a) => num(a[0]) * Math.PI / 180); def('DEGREES', (a) => num(a[0]) * 180 / Math.PI);
  def('FACT', (a) => { let n = Math.floor(num(a[0])); if (n < 0) throw E('#NUM!'); let r = 1; for (; n > 1; n--) r *= n; return r; });
  def('GCD', (a) => nums(a).map((x) => Math.abs(Math.floor(x))).reduce((x, y) => { while (y) { [x, y] = [y, x % y]; } return x; }, 0));
  def('LCM', (a) => nums(a).map((x) => Math.abs(Math.floor(x))).reduce((x, y) => { if (!x || !y) return 0; let g = x, t = y; while (t) { [g, t] = [t, g % t]; } return x / g * y; }, 1));
  def('QUOTIENT', (a) => { const y = num(a[1]); if (y === 0) throw E('#DIV/0!'); return Math.trunc(num(a[0]) / y); });
  def('EVEN', (a) => { const x = num(a[0]); const r = Math.ceil(Math.abs(x) / 2) * 2; return x < 0 ? -r : r; });
  def('ODD', (a) => { const x = num(a[0]); let r = Math.ceil(Math.abs(x)); if (r % 2 === 0) r++; return x < 0 ? -r : r; });

  def('AND', (a) => { let r = true, seen = false; eachVal(a, (v, inR) => { if (isErr(v)) throw v; if (inR && (v == null || typeof v === 'string')) return; seen = true; if (!bool(v)) r = false; }); if (!seen) throw E('#VALUE!'); return r; });
  def('OR', (a) => { let r = false, seen = false; eachVal(a, (v, inR) => { if (isErr(v)) throw v; if (inR && (v == null || typeof v === 'string')) return; seen = true; if (bool(v)) r = true; }); if (!seen) throw E('#VALUE!'); return r; });
  def('XOR', (a) => { let n = 0; eachVal(a, (v, inR) => { if (isErr(v)) throw v; if (inR && (v == null || typeof v === 'string')) return; if (bool(v)) n++; }); return n % 2 === 1; });
  def('NOT', (a) => !bool(a[0]));
  def('TRUE', () => true); def('FALSE', () => false);
  def('NA', () => { throw E('#N/A'); });
  def('ISBLANK', (a) => top(a[0]) == null);
  def('ISNUMBER', (a) => typeof top(a[0]) === 'number');
  def('ISTEXT', (a) => typeof top(a[0]) === 'string');
  def('ISNONTEXT', (a) => typeof top(a[0]) !== 'string');
  def('ISLOGICAL', (a) => typeof top(a[0]) === 'boolean');
  def('ISERROR', (a) => isErr(top(a[0])));
  def('ISERR', (a) => { const v = top(a[0]); return isErr(v) && v.err !== '#N/A'; });
  def('ISNA', (a) => { const v = top(a[0]); return isErr(v) && v.err === '#N/A'; });
  def('ISEVEN', (a) => Math.floor(Math.abs(num(a[0]))) % 2 === 0);
  def('ISODD', (a) => Math.floor(Math.abs(num(a[0]))) % 2 === 1);
  def('N', (a) => { const v = top(a[0]); if (isErr(v)) throw v; return typeof v === 'number' ? v : v === true ? 1 : 0; });
  def('T', (a) => { const v = top(a[0]); return typeof v === 'string' ? v : ''; });

  function joinText(args, delimiter, skipEmpty) {
    let result='', n=0;
    eachVal(args, (v) => {
      const s=str(v);
      if (skipEmpty && !s) return;
      if (n++) result+=delimiter;
      if (result.length+s.length>32767) throw E('#VALUE!');
      result+=s;
    });
    return result;
  }
  def('CONCATENATE,CONCAT', (a) => joinText(a,'',false));
  def('TEXTJOIN', (a) => joinText(a.slice(2),str(a[0]),bool(a[1])));
  def('LEFT', (a) => str(a[0]).slice(0, a[1] == null ? 1 : Math.max(0, num(a[1]))));
  def('RIGHT', (a) => { const s = str(a[0]); const n = a[1] == null ? 1 : Math.max(0, num(a[1])); return n === 0 ? '' : s.slice(-n); });
  def('MID', (a) => { const s = str(a[0]), st = num(a[1]), n = num(a[2]); if (st < 1 || n < 0) throw E('#VALUE!'); return s.substr(st - 1, n); });
  def('LEN', (a) => str(a[0]).length);
  def('LOWER', (a) => str(a[0]).toLowerCase());
  def('UPPER', (a) => str(a[0]).toUpperCase());
  def('PROPER', (a) => str(a[0]).toLowerCase().replace(/(^|[^a-z])([a-z])/g, (m, p, c) => p + c.toUpperCase()));
  def('TRIM', (a) => str(a[0]).replace(/ +/g, ' ').replace(/^ | $/g, ''));
  def('CLEAN', (a) => str(a[0]).replace(/[\x00-\x1f]/g, ''));
  def('REPT', (a) => {
    const value=str(a[0]), times=Math.floor(num(a[1]));
    if (times<0 || times*value.length>32767) throw E('#VALUE!');
    return value.repeat(times);
  });
  def('EXACT', (a) => str(a[0]) === str(a[1]));
  def('SUBSTITUTE', (a) => {
    const s = str(a[0]), o = str(a[1]), n = str(a[2]);
    if (o === '') return s;
    if (a[3] == null) {
      const parts=s.split(o);
      if (s.length+(parts.length-1)*(n.length-o.length)>32767) throw E('#VALUE!');
      return parts.join(n);
    }
    const k = num(a[3]); let idx = -1;
    for (let i = 0; i < k; i++) { idx = s.indexOf(o, idx + 1); if (idx < 0) return s; }
    return s.slice(0, idx) + n + s.slice(idx + o.length);
  });
  def('REPLACE', (a) => { const s = str(a[0]), st = num(a[1]), n = num(a[2]); return s.slice(0, st - 1) + str(a[3]) + s.slice(st - 1 + n); });
  def('FIND', (a) => { const i = str(a[1]).indexOf(str(a[0]), a[2] == null ? 0 : num(a[2]) - 1); if (i < 0) throw E('#VALUE!'); return i + 1; });
  def('SEARCH', (a) => { const i = str(a[1]).toLowerCase().indexOf(str(a[0]).toLowerCase(), a[2] == null ? 0 : num(a[2]) - 1); if (i < 0) throw E('#VALUE!'); return i + 1; });
  def('VALUE', (a) => num(a[0]));
  def('TEXT', (a) => formatValue(top(a[0]), str(a[1])));
  def('FIXED', (a) => { const d = a[1] == null ? 2 : num(a[1]); if (d>100) throw E('#VALUE!'); return formatValue(num(a[0]), (a[2] != null && bool(a[2]) ? '0' : '#,##0') + (d > 0 ? '.' + '0'.repeat(d) : '')); });
  def('CHAR', (a) => String.fromCharCode(num(a[0])));
  def('CODE', (a) => { const s = str(a[0]); if (!s) throw E('#VALUE!'); return s.charCodeAt(0); });

  function lookupIdx(list, key, approx) {
    if (approx) { // 升序近似匹配：最后一个 <= key
      let hit = -1;
      for (let i = 0; i < list.length; i++) { const v = list[i]; if (v == null) continue; if (typeRank(v) !== typeRank(key)) continue; if (compare(v, key) <= 0) hit = i; else break; }
      return hit;
    }
    if (typeof key === 'string' && /[*?]/.test(key)) { const t = criterion(key); for (let i = 0; i < list.length; i++) if (typeof list[i] === 'string' && t(list[i])) return i; return -1; }
    for (let i = 0; i < list.length; i++) if (list[i] != null && compare(list[i], key) === 0) return i;
    return -1;
  }
  const keyOf = (v) => { v = top(v); if (isErr(v)) throw v; return v; };
  def('VLOOKUP', (a) => {
    const key = keyOf(a[0]), t = rangeOf(a[1]), ci = Math.floor(num(a[2])), approx = a[3] == null ? true : bool(a[3]);
    if (ci < 1) throw E('#VALUE!'); if (ci > (t.rows[0] || []).length) throw E('#REF!');
    const i = lookupIdx(t.rows.map((r) => r[0]), key, approx);
    if (i < 0) throw E('#N/A');
    const v = t.rows[i][ci - 1]; return v === undefined ? null : v;
  });
  def('HLOOKUP', (a) => {
    const key = keyOf(a[0]), t = rangeOf(a[1]), ri = Math.floor(num(a[2])), approx = a[3] == null ? true : bool(a[3]);
    if (ri < 1) throw E('#VALUE!'); if (ri > t.rows.length) throw E('#REF!');
    const i = lookupIdx(t.rows[0] || [], key, approx);
    if (i < 0) throw E('#N/A');
    const v = t.rows[ri - 1][i]; return v === undefined ? null : v;
  });
  def('XLOOKUP', (a) => {
    const key = keyOf(a[0]), look = flat(a[1]), ret = rangeOf(a[2]);
    const i = lookupIdx(look, key, false);
    if (i < 0) { if (a[3] != null) return top(a[3]); throw E('#N/A'); }
    const vertical = rangeOf(a[1]).rows.length > 1;
    const v = vertical ? (ret.rows[i] || [])[0] : (ret.rows[0] || [])[i];
    return v === undefined ? null : v;
  });
  def('LOOKUP', (a) => { const key = keyOf(a[0]), look = flat(a[1]), ret = a[2] != null ? flat(a[2]) : look; const i = lookupIdx(look, key, true); if (i < 0) throw E('#N/A'); return ret[i] === undefined ? null : ret[i]; });
  def('MATCH', (a) => {
    const key = keyOf(a[0]), list = flat(a[1]), type = a[2] == null ? 1 : num(a[2]);
    let i;
    if (type === 0) i = lookupIdx(list, key, false);
    else if (type > 0) i = lookupIdx(list, key, true);
    else { i = -1; for (let k = 0; k < list.length; k++) { if (list[k] != null && compare(list[k], key) >= 0) i = k; else break; } }
    if (i < 0) throw E('#N/A');
    return i + 1;
  });
  def('INDEX', (a) => {
    const t = rangeOf(a[0]); let r = a[1] == null ? 0 : Math.floor(num(a[1])), c = a[2] == null ? 0 : Math.floor(num(a[2]));
    const h = t.rows.length, w = (t.rows[0] || []).length;
    if (a[2] == null && h === 1 && w > 1) { c = r; r = 1; }
    if (r === 0 && h === 1) r = 1; if (c === 0 && w === 1) c = 1;
    if (r === 0 && c === 0) return t;
    if (r === 0) return { rows: t.rows.map((row) => [row[c - 1]]) };
    if (c === 0) return { rows: [t.rows[r - 1]] };
    if (r < 1 || r > h || c < 1 || c > w) throw E('#REF!');
    const v = t.rows[r - 1][c - 1]; return v === undefined ? null : v;
  });
  def('CHOOSE', (a) => { const i = Math.floor(num(a[0])); if (i < 1 || i >= a.length) throw E('#VALUE!'); return a[i]; });
  def('ROWS', (a) => rangeOf(a[0]).rows.length);
  def('COLUMNS', (a) => (rangeOf(a[0]).rows[0] || []).length);

  const dparts = (v) => { const d = fromSerial(Math.floor(num(v) + 1e-9)); return [d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate(), d.getUTCDay()]; };
  const secs = (v) => Math.round((num(v) % 1 + 1) % 1 * 86400) % 86400;
  def('TODAY', () => todaySerial());
  def('NOW', () => nowSerial());
  def('DATE', (a) => toSerial(num(a[0]), num(a[1]), num(a[2])));
  def('TIME', (a) => (num(a[0]) * 3600 + num(a[1]) * 60 + num(a[2])) / 86400);
  def('YEAR', (a) => dparts(a[0])[0]); def('MONTH', (a) => dparts(a[0])[1]); def('DAY', (a) => dparts(a[0])[2]);
  def('HOUR', (a) => Math.floor(secs(a[0]) / 3600)); def('MINUTE', (a) => Math.floor(secs(a[0]) % 3600 / 60)); def('SECOND', (a) => secs(a[0]) % 60);
  def('WEEKDAY', (a) => { const w = dparts(a[0])[3]; const t = a[1] == null ? 1 : num(a[1]); return t === 2 ? (w + 6) % 7 + 1 : t === 3 ? (w + 6) % 7 : w + 1; });
  def('WEEKNUM', (a) => { const [y] = dparts(a[0]); const s = Math.floor(num(a[0])); const jan1 = toSerial(y, 1, 1); const wd = fromSerial(jan1).getUTCDay(); const off = a[1] != null && num(a[1]) === 2 ? (wd + 6) % 7 : wd; return Math.floor((s - jan1 + off) / 7) + 1; });
  def('DAYS', (a) => Math.floor(num(a[0])) - Math.floor(num(a[1])));
  def('EDATE', (a) => { const [y, m, d] = dparts(a[0]); const k = Math.trunc(num(a[1])); const last = new Date(Date.UTC(y, m - 1 + k + 1, 0)).getUTCDate(); return toSerial(y, m + k, Math.min(d, last)); });
  def('EOMONTH', (a) => { const [y, m] = dparts(a[0]); const k = Math.trunc(num(a[1])); return Date.UTC(y, m + k, 0) / 864e5 + 25569; });
  def('DATEVALUE', (a) => { const d = parseDateStr(str(a[0]).trim()); if (d == null) throw E('#VALUE!'); return Math.floor(d); });
  def('DATEDIF', (a) => {
    const s = Math.floor(num(a[0])), e = Math.floor(num(a[1])), u = str(a[2]).toUpperCase();
    if (s > e) throw E('#NUM!');
    const [y1, m1, d1] = dparts(s), [y2, m2, d2] = dparts(e);
    const months = (y2 - y1) * 12 + (m2 - m1) - (d2 < d1 ? 1 : 0);
    if (u === 'D') return e - s;
    if (u === 'M') return months;
    if (u === 'Y') return Math.floor(months / 12);
    if (u === 'YM') return months % 12;
    if (u === 'MD') { let d = d2 - d1; if (d < 0) d += new Date(Date.UTC(y2, m2 - 1, 0)).getUTCDate(); return d; }
    if (u === 'YD') { let st = toSerial(y2, m1, d1); if (st > e) st = toSerial(y2 - 1, m1, d1); return e - st; }
    throw E('#NUM!');
  });
  def('NETWORKDAYS', (a) => {
    let s = Math.floor(num(a[0])), e = Math.floor(num(a[1])); const sign = s > e ? -1 : 1; if (s > e) [s, e] = [e, s];
    const hol = new Set(a[2] != null ? nums([a[2]]).map(Math.floor) : []);
    let n = 0; for (let d = s; d <= e; d++) { const w = fromSerial(d).getUTCDay(); if (w !== 0 && w !== 6 && !hol.has(d)) n++; }
    return n * sign;
  });
  def('WORKDAY', (a) => {
    let d = Math.floor(num(a[0])); let k = Math.trunc(num(a[1])); const hol = new Set(a[2] != null ? nums([a[2]]).map(Math.floor) : []);
    const step = k < 0 ? -1 : 1; k = Math.abs(k);
    while (k > 0) { d += step; const w = fromSerial(d).getUTCDay(); if (w !== 0 && w !== 6 && !hol.has(d)) k--; }
    return d;
  });

  def('PMT', (a) => { const r = num(a[0]), n = num(a[1]), pv = num(a[2]), fv = a[3] == null ? 0 : num(a[3]), t = a[4] == null ? 0 : num(a[4]); if (r === 0) return -(pv + fv) / n; const q = Math.pow(1 + r, n); return -(r * (pv * q + fv)) / ((q - 1) * (1 + r * t)); });
  def('FV', (a) => { const r = num(a[0]), n = num(a[1]), pmt = num(a[2]), pv = a[3] == null ? 0 : num(a[3]), t = a[4] == null ? 0 : num(a[4]); if (r === 0) return -(pv + pmt * n); const q = Math.pow(1 + r, n); return -(pv * q + pmt * (1 + r * t) * (q - 1) / r); });
  def('PV', (a) => { const r = num(a[0]), n = num(a[1]), pmt = num(a[2]), fv = a[3] == null ? 0 : num(a[3]), t = a[4] == null ? 0 : num(a[4]); if (r === 0) return -(fv + pmt * n); const q = Math.pow(1 + r, n); return -(fv + pmt * (1 + r * t) * (q - 1) / r) / q; });
  def('NPV', (a) => { const r = num(a[0]); const v = nums(a.slice(1)); let s = 0; v.forEach((x, i) => { s += x / Math.pow(1 + r, i + 1); }); return s; });
  def('IRR', (a) => {
    const v = nums([a[0]]); let r = a[1] == null ? 0.1 : num(a[1]);
    for (let it = 0; it < 100; it++) { let f = 0, df = 0; v.forEach((x, i) => { f += x / Math.pow(1 + r, i); df -= i * x / Math.pow(1 + r, i + 1); }); if (Math.abs(f) < 1e-9) return r; if (df === 0) break; r -= f / df; }
    throw E('#NUM!');
  });

  /* 需要惰性求值或上下文的函数 */
  const LAZY = {
    IF(n, ctx, eng) { const c = bool(eng.ev(n[0], ctx)); if (c) return n[1] ? eng.ev(n[1], ctx) : true; return n[2] ? eng.ev(n[2], ctx) : false; },
    IFS(n, ctx, eng) { for (let i = 0; i + 1 < n.length; i += 2) if (bool(eng.ev(n[i], ctx))) return eng.ev(n[i + 1], ctx); throw E('#N/A'); },
    IFERROR(n, ctx, eng) { const v = top(eng.ev(n[0], ctx)); return isErr(v) ? (n[1] ? eng.ev(n[1], ctx) : '') : v; },
    IFNA(n, ctx, eng) { const v = top(eng.ev(n[0], ctx)); return isErr(v) && v.err === '#N/A' ? (n[1] ? eng.ev(n[1], ctx) : '') : v; },
    SWITCH(n, ctx, eng) { const v = top(eng.ev(n[0], ctx)); let i = 1; for (; i + 1 < n.length; i += 2) if (compare(top(eng.ev(n[i], ctx)), v) === 0) return eng.ev(n[i + 1], ctx); if (i < n.length) return eng.ev(n[i], ctx); throw E('#N/A'); },
    ROW(n, ctx) { if (!n.length) return ctx.r + 1; const a = n[0]; if (a.t === 'ref') return a.r + 1; if (a.t === 'range') return a.r1 + 1; throw E('#VALUE!'); },
    COLUMN(n, ctx) { if (!n.length) return ctx.c + 1; const a = n[0]; if (a.t === 'ref') return a.c + 1; if (a.t === 'range') return a.c1 + 1; throw E('#VALUE!'); },
  };

  /* ---------------- 求值 ---------------- */
  class Engine {
    constructor(host) { this.host = host; this.cache = new Map(); this.asts = new Map(); this.stack = new Set(); }
    invalidate() { this.cache.clear(); }
    parse(f) {
      let a = this.asts.get(f);
      if (a === undefined) {
        try { a = parse(f); } catch (e) { a = { t: 'err', v: /#REF!/.test(f) ? '#REF!' : '#ERROR!' }; }
        if (this.asts.size > 50000) this.asts.clear();
        this.asts.set(f, a);
      }
      return a;
    }
    cellValue(si, r, c) {
      if (!Number.isInteger(r) || !Number.isInteger(c) || r<0 || c<0 || r>=1048576 || c>=16384) return E('#REF!');
      const cell = this.host.getCell(si, r, c);
      if (!cell) return null;
      if (cell.f == null) return cell.v === undefined || cell.v === '' ? null : cell.v;
      const key = si + ':' + r + ':' + c;
      const hit = this.cache.get(key);
      if (hit !== undefined) return hit === this.NULL ? null : hit;
      if (this.stack.has(key)) return E('#循环!');
      this.stack.add(key);
      let v;
      try { v = top(this.ev(this.parse(cell.f), { si, r, c })); }
      catch (e) { v = isErr(e) ? e : E(e instanceof RangeError ? '#循环!' : '#ERROR!'); }
      this.stack.delete(key);
      if (v === undefined) v = null;
      if (isErr(v) && v.err === '#NAME?' && cell.cv !== undefined) v = cell.cv; // 不支持的函数：沿用文件中缓存的结果
      if (typeof v === 'number' && !isFinite(v)) v = E('#NUM!');
      this.cache.set(key, v === null ? this.NULL : v);
      return v;
    }
    sheetIdx(name, ctx) {
      if (name == null) return ctx.si;
      const i = this.host.sheetIndex(name);
      if (i < 0) throw E('#REF!');
      return i;
    }
    ev(n, ctx) {
      try { return this.evalNode(n, ctx); } catch (e) { if (isErr(e)) return e; throw e; }
    }
    evalNode(n, ctx) {
      switch (n.t) {
        case 'num': case 'str': case 'bool': return n.v;
        case 'err': return E(n.v);
        case 'empty': return null;
        case 'ref': return this.cellValue(this.sheetIdx(n.sheet, ctx), n.r, n.c);
        case 'range': {
          const si = this.sheetIdx(n.sheet, ctx);
          const b = this.host.bounds(si);
          const r2 = Math.min(n.r2, Math.max(n.r1, b.rows - 1)), c2 = Math.min(n.c2, Math.max(n.c1, b.cols - 1));
          if ((r2 - n.r1 + 1) * (c2 - n.c1 + 1) > 2000000) throw E('#NUM!');
          const rows = [];
          for (let r = n.r1; r <= r2; r++) { const row = new Array(c2 - n.c1 + 1); for (let c = n.c1; c <= c2; c++) row[c - n.c1] = this.cellValue(si, r, c); rows.push(row); }
          return { rows };
        }
        case 'arr': return { rows: [n.items.map((x) => top(this.ev(x, ctx)))] };
        case 'neg': return -num(this.ev(n.x, ctx));
        case 'pct': return num(this.ev(n.x, ctx)) / 100;
        case 'bin': {
          const l = this.ev(n.l, ctx), r = this.ev(n.r, ctx);
          switch (n.op) {
            case '+': return num(l) + num(r);
            case '-': return num(l) - num(r);
            case '*': return num(l) * num(r);
            case '/': { const a = num(l), d = num(r); if (d === 0) throw E('#DIV/0!'); return a / d; }
            case '^': return Math.pow(num(l), num(r));
            case '&': {
              const result=str(l)+str(r);
              if (result.length>32767) throw E('#VALUE!');
              return result;
            }
            default: {
              const a = top(l), b = top(r);
              if (isErr(a)) throw a; if (isErr(b)) throw b;
              const k = compare(a, b);
              switch (n.op) { case '=': return k === 0; case '<>': return k !== 0; case '<': return k < 0; case '>': return k > 0; case '<=': return k <= 0; default: return k >= 0; }
            }
          }
        }
        case 'call': {
          const lazy = LAZY[n.name];
          if (lazy) return lazy(n.args, ctx, this);
          const fn = FN[n.name];
          if (!fn) throw E('#NAME?');
          const args = n.args.map((a) => (a.t === 'empty' ? null : this.ev(a, ctx)));
          return fn(args, ctx, this);
        }
      }
      throw E('#ERROR!');
    }
  }
  Engine.prototype.NULL = { nullMarker: true };

  /* ---------------- 数字 / 日期格式 ---------------- */
  const WEEK = ['星期日', '星期一', '星期二', '星期三', '星期四', '星期五', '星期六'];
  const MON = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  function general(v) {
    if (Number.isInteger(v) && Math.abs(v) < 1e11) return String(v);
    const a = Math.abs(v);
    if (a !== 0 && (a >= 1e11 || a < 1e-9)) return v.toExponential(5).replace(/\.?0+e/, 'E').replace('e', 'E').replace('E+', 'E+');
    return String(parseFloat(v.toPrecision(10)));
  }
  const fmtCache = new Map();
  function compileFmt(fmt) {
    let c = fmtCache.get(fmt);
    if (c) return c;
    const sections = [];
    let cur = '', q = false;
    for (let i = 0; i < fmt.length; i++) {
      const ch = fmt[i];
      if (ch === '"') q = !q;
      if (ch === ';' && !q) { sections.push(cur); cur = ''; } else cur += ch;
    }
    sections.push(cur);
    c = sections.map(compileSection);
    if (fmtCache.size > 500) fmtCache.clear();
    fmtCache.set(fmt, c);
    return c;
  }
  function compileSection(sec) {
    // 拆成字面量与占位符
    const parts = [];
    let i = 0, isDate = false, hasNum = false;
    const lit = (s) => { if (parts.length && parts[parts.length - 1].lit != null) parts[parts.length - 1].lit += s; else parts.push({ lit: s }); };
    while (i < sec.length) {
      const ch = sec[i];
      if (ch === '"') { const j = sec.indexOf('"', i + 1); const e = j < 0 ? sec.length : j; lit(sec.slice(i + 1, e)); i = e + 1; continue; }
      if (ch === '\\') { lit(sec[i + 1] || ''); i += 2; continue; }
      if (ch === '_') { lit(' '); i += 2; continue; }
      if (ch === '*') { i += 2; continue; }
      if (ch === '[') {
        const j = sec.indexOf(']', i); const inner = sec.slice(i + 1, j < 0 ? sec.length : j);
        if (inner[0] === '$') lit(inner.slice(1).split('-')[0]);
        else if (/^[hms]+$/i.test(inner)) { parts.push({ d: '[' + inner.toLowerCase() + ']' }); isDate = true; }
        i = j < 0 ? sec.length : j + 1; continue;
      }
      const m = /^(yyyy|yy|mmmmm|mmmm|mmm|mm|m|dddd|ddd|dd|d|hh|h|ss|s|AM\/PM|am\/pm|A\/P|aaaa|aaa)/.exec(sec.slice(i));
      if (m && !/^[0#?]/.test(ch)) { parts.push({ d: m[1] }); isDate = true; i += m[1].length; continue; }
      if (/[0#?.,%]/.test(ch) || ((ch === 'E' || ch === 'e') && /[+-]/.test(sec[i + 1] || '') && hasNum)) {
        let j = i;
        while (j < sec.length && (/[0#?.,%]/.test(sec[j]) || ((sec[j] === 'E' || sec[j] === 'e') && /[+-]/.test(sec[j + 1] || '')) || (/[+-]/.test(sec[j]) && /[Ee]/.test(sec[j - 1] || '')))) j++;
        parts.push({ n: sec.slice(i, j) }); hasNum = true; i = j; continue;
      }
      if (ch === '@') { parts.push({ at: true }); i++; continue; }
      if (/^General/i.test(sec.slice(i))) { parts.push({ g: true }); i += 7; continue; }
      lit(ch); i++;
    }
    return { parts, isDate, hasNum, isText: parts.some((p) => p.at) };
  }
  function fmtNumCore(v, pat) {
    let pct = (pat.match(/%/g) || []).length;
    let x = Math.abs(v) * Math.pow(100, pct);
    const expM = /[Ee]([+-])(0+)/.exec(pat);
    let body = pat.replace(/%/g, '').replace(/[Ee][+-]0+/, '');
    // 末尾逗号 = 按千缩小
    while (/,$/.test(body)) { body = body.slice(0, -1); x /= 1000; }
    const dot = body.indexOf('.');
    const ip = dot < 0 ? body : body.slice(0, dot), fp = dot < 0 ? '' : body.slice(dot + 1).replace(/,/g, '');
    const thousands = /,/.test(ip);
    const minInt = (ip.match(/0/g) || []).length, maxDec = fp.length, minDec = (fp.match(/0/g) || []).length;
    let exp = 0;
    if (expM && x !== 0) { exp = Math.floor(Math.log10(x)); x = x / Math.pow(10, exp); if (+x.toFixed(maxDec) >= 10) { x /= 10; exp++; } }
    let s = x.toFixed(Math.min(maxDec, 20));
    let [is, fs = ''] = s.split('.');
    while (fs.length > minDec && fs.endsWith('0')) fs = fs.slice(0, -1);
    if (is === '0' && minInt === 0 && (fs || !ip)) is = '';
    while (is.length < minInt) is = '0' + is;
    if (thousands) is = is.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
    let out = is + (fs ? '.' + fs : (maxDec && minDec === 0 && dot >= 0 && !fs ? '' : ''));
    if (expM) out += 'E' + (exp < 0 ? '-' : expM[1] === '+' ? '+' : '') + String(Math.abs(exp)).padStart(expM[2].length, '0');
    return out + '%'.repeat(pct);
  }
  function fmtDate(v, parts) {
    const day = Math.floor(v + 1e-9);
    const d = fromSerial(day);
    let secsAll = Math.round((v - day) * 86400);
    if (secsAll >= 86400) secsAll = 86399;
    const H = Math.floor(secsAll / 3600), M = Math.floor(secsAll % 3600 / 60), S = secsAll % 60;
    const ampm = parts.some((p) => p.d && /^(AM\/PM|am\/pm|A\/P)$/.test(p.d));
    const p2 = (n) => String(n).padStart(2, '0');
    let out = '';
    parts.forEach((p, idx) => {
      if (p.lit != null) { out += p.lit; return; }
      if (!p.d) { if (p.n) out += fmtNumCore(v, p.n); return; }
      const t = p.d;
      // m 紧跟 h 之后或 s 之前表示“分钟”
      let minute = false;
      if (t === 'm' || t === 'mm') {
        for (let k = idx - 1; k >= 0; k--) { if (parts[k].d) { minute = /^h|^\[h/.test(parts[k].d); break; } }
        if (!minute) for (let k = idx + 1; k < parts.length; k++) { if (parts[k].d) { minute = /^s/.test(parts[k].d); break; } }
      }
      switch (t) {
        case 'yyyy': out += d.getUTCFullYear(); break;
        case 'yy': out += p2(d.getUTCFullYear() % 100); break;
        case 'mmmmm': out += MON[d.getUTCMonth()][0]; break;
        case 'mmmm': case 'mmm': out += MON[d.getUTCMonth()]; break;
        case 'mm': out += minute ? p2(M) : p2(d.getUTCMonth() + 1); break;
        case 'm': out += minute ? M : d.getUTCMonth() + 1; break;
        case 'dddd': case 'aaaa': out += WEEK[d.getUTCDay()]; break;
        case 'ddd': case 'aaa': out += WEEK[d.getUTCDay()].slice(2); break;
        case 'dd': out += p2(d.getUTCDate()); break;
        case 'd': out += d.getUTCDate(); break;
        case 'hh': out += p2(ampm ? (H % 12 || 12) : H); break;
        case 'h': out += ampm ? (H % 12 || 12) : H; break;
        case 'ss': out += p2(S); break;
        case 's': out += S; break;
        case '[h]': case '[hh]': out += Math.floor(v * 24 + 1e-9); break;
        case '[m]': case '[mm]': out += Math.floor(v * 1440 + 1e-9); break;
        case '[s]': case '[ss]': out += Math.round(v * 86400); break;
        case 'AM/PM': out += H < 12 ? 'AM' : 'PM'; break;
        case 'am/pm': out += H < 12 ? 'am' : 'pm'; break;
        case 'A/P': out += H < 12 ? 'A' : 'P'; break;
      }
    });
    return out;
  }
  function formatValue(v, fmt) {
    if (v == null) return '';
    if (isErr(v)) return v.err;
    if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
    if (!fmt || /^general$/i.test(fmt)) return typeof v === 'number' ? general(v) : String(v);
    const secs = compileFmt(fmt);
    if (typeof v === 'string') {
      const ts = secs.find((s) => s.isText);
      if (!ts) return v;
      return ts.parts.map((p) => (p.at ? v : p.lit != null ? p.lit : '')).join('');
    }
    let sec = secs[0], neg = false;
    if (secs.length >= 2 && v < 0) { sec = secs[1]; neg = true; }
    if (secs.length >= 3 && !secs[2].isText && v === 0) sec = secs[2];
    if (sec.isDate) { if (v < 0) return '#####'; return fmtDate(v, sec.parts); }
    if (sec.isText && !sec.hasNum) return sec.parts.map((p) => (p.at ? general(v) : p.lit != null ? p.lit : '')).join('');
    let out = '';
    for (const p of sec.parts) {
      if (p.lit != null) out += p.lit;
      else if (p.n) out += fmtNumCore(v, p.n);
      else if (p.g) out += general(Math.abs(v));
    }
    if (!sec.hasNum && !sec.parts.some((p) => p.g)) return out || general(v);
    if (v < 0 && !neg) { const z = out.replace(/[^1-9]/g, ''); if (z !== '' || /[1-9]/.test(out)) out = '-' + out; }
    return out;
  }
  const isDateFmt = (fmt) => !!fmt && !/^general$/i.test(fmt) && compileFmt(fmt)[0].isDate;

  /* 把用户键入的文字解析成单元格内容 */
  function parseInput(text) {
    if (text == null) return { v: null };
    const s = String(text);
    if (s === '') return { v: null };
    if (s[0] === '=' && s.length > 1) return { f: s.slice(1) };
    if (s[0] === "'") return { v: s.slice(1), text: true };
    const t = s.trim();
    if (/^[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?$/.test(t)) {
      // Preserve leading zeroes and identifier strings beyond Excel's
      // 15-digit numeric precision, e.g. account or shipping numbers.
      if ((/^[+-]?0\d/.test(t) && !/\./.test(t)) || /^[+-]?\d{16,}$/.test(t)) return {v:s};
      const n=Number(t);
      return {v:Number.isFinite(n)?n:s};
    }
    if (/^[+-]?\d{1,3}(,\d{3})+(\.\d+)?$/.test(t)) return { v: Number(t.replace(/,/g, '')), fmt: /\./.test(t) ? '#,##0.00' : '#,##0' };
    if (/^[+-]?(\d+\.?\d*|\.\d+)%$/.test(t)) { const dec = (t.split('.')[1] || '%').length - 1; return { v: Number(t.slice(0, -1)) / 100, fmt: dec > 0 ? '0.' + '0'.repeat(dec) + '%' : '0%' }; }
    if (/^[¥￥$]\s?[+-]?\d[\d,]*(\.\d+)?$/.test(t)) return { v: Number(t.replace(/[¥￥$,\s]/g, '')), fmt: (t[0] === '$' ? '$' : '¥') + '#,##0.00' };
    if (/^(true|false)$/i.test(t)) return { v: /^true$/i.test(t) };
    const d = parseDateStr(t);
    if (d != null) {
      const hasDate = /\d{4}/.test(t), hasTime = /:/.test(t);
      return { v: d, fmt: hasDate ? (/年/.test(t) ? 'yyyy"年"m"月"d"日"' : 'yyyy-mm-dd') + (hasTime ? ' hh:mm' : '') : (/:\d{2}:\d{2}/.test(t) ? 'hh:mm:ss' : 'hh:mm') };
    }
    return { v: s };
  }

  /* ---------------- 引用改写（复制 / 填充 / 插入删除行列） ---------------- */
  const sheetPrefix = (name) => (name == null ? '' : (/^[A-Za-z_\u4e00-\u9fff][\w.\u4e00-\u9fff]*$/.test(name) ? name : "'" + name.replace(/'/g, "''") + "'") + '!');
  function rewrite(f, fn) {
    let toks;
    try { toks = tokenize(f); } catch (e) { return f; }
    let out = '', last = 0;
    toks.forEach((tk, i) => {
      if (tk.t !== 'cell' && tk.t !== 'colr' && tk.t !== 'rowr') return;
      const rep = fn(tk, i, toks);
      if (rep == null) return;
      out += f.slice(last, tk.start) + rep; last = tk.end;
    });
    return out + f.slice(last);
  }
  const cellText = (tk, r, c) => sheetPrefix(tk.sheet) + (tk.ca ? '$' : '') + colName(c) + (tk.ra ? '$' : '') + (r + 1);
  /* 相对引用随复制位置平移 */
  function shiftFormula(f, dr, dc) {
    if (!dr && !dc) return f;
    return rewrite(f, (tk) => {
      if (tk.t === 'cell') {
        const r = tk.ra ? tk.r : tk.r + dr, c = tk.ca ? tk.c : tk.c + dc;
        if (r < 0 || c < 0 || r >= MAXR || c >= MAXC) return '#REF!';
        return cellText(tk, r, c);
      }
      if (tk.t === 'colr') { const c1 = tk.a1 ? tk.c1 : tk.c1 + dc, c2 = tk.a2 ? tk.c2 : tk.c2 + dc; if (c1 < 0 || c2 < 0) return '#REF!'; return sheetPrefix(tk.sheet) + (tk.a1 ? '$' : '') + colName(c1) + ':' + (tk.a2 ? '$' : '') + colName(c2); }
      const r1 = tk.a1 ? tk.r1 : tk.r1 + dr, r2 = tk.a2 ? tk.r2 : tk.r2 + dr; if (r1 < 0 || r2 < 0) return '#REF!';
      return sheetPrefix(tk.sheet) + (tk.a1 ? '$' : '') + (r1 + 1) + ':' + (tk.a2 ? '$' : '') + (r2 + 1);
    });
  }
  /* 插入(count>0)/删除(count<0) 行或列后修正引用。
     applies(sheetName|null) 判断该引用是否指向被改动的工作表 */
  function adjustFormula(f, kind, at, count, applies) {
    const mv = (idx, role) => {
      if (count > 0) return idx >= at ? idx + count : idx;
      const n = -count;
      if (idx >= at + n) return idx - n;
      if (idx >= at) return role === 'start' ? at : role === 'end' ? at - 1 : -1;
      return idx;
    };
    return rewrite(f, (tk, i, toks) => {
      if (!applies(tk.sheet)) return null;
      if (tk.t === 'cell') {
        const isStart = toks[i + 1] && toks[i + 1].t === 'op' && toks[i + 1].v === ':' && toks[i + 2] && toks[i + 2].t === 'cell';
        const isEnd = toks[i - 1] && toks[i - 1].t === 'op' && toks[i - 1].v === ':' && toks[i - 2] && toks[i - 2].t === 'cell';
        const role = isStart ? 'start' : isEnd ? 'end' : 'single';
        let r = tk.r, c = tk.c;
        if (kind === 'row') r = mv(r, role); else c = mv(c, role);
        if (r < 0 || c < 0) return '#REF!';
        if (isEnd) { const st = toks[i - 2]; const sv = kind === 'row' ? mv(st.r, 'start') : mv(st.c, 'start'); if ((kind === 'row' ? r : c) < sv) return '#REF!'; }
        return cellText(tk, r, c);
      }
      if (tk.t === 'colr' && kind === 'col') { const c1 = mv(tk.c1, 'start'), c2 = mv(tk.c2, 'end'); if (c2 < c1) return '#REF!'; return sheetPrefix(tk.sheet) + (tk.a1 ? '$' : '') + colName(c1) + ':' + (tk.a2 ? '$' : '') + colName(c2); }
      if (tk.t === 'rowr' && kind === 'row') { const r1 = mv(tk.r1, 'start'), r2 = mv(tk.r2, 'end'); if (r2 < r1) return '#REF!'; return sheetPrefix(tk.sheet) + (tk.a1 ? '$' : '') + (r1 + 1) + ':' + (tk.a2 ? '$' : '') + (r2 + 1); }
      return null;
    });
  }
  /* 工作表改名后修正引用 */
  function renameSheetInFormula(f, oldName, newName) {
    return rewrite(f, (tk) => {
      if (tk.sheet == null || tk.sheet.toLowerCase() !== oldName.toLowerCase()) return null;
      const t2 = Object.assign({}, tk, { sheet: newName });
      if (tk.t === 'cell') return cellText(t2, tk.r, tk.c);
      if (tk.t === 'colr') return sheetPrefix(newName) + (tk.a1 ? '$' : '') + colName(tk.c1) + ':' + (tk.a2 ? '$' : '') + colName(tk.c2);
      return sheetPrefix(newName) + (tk.a1 ? '$' : '') + (tk.r1 + 1) + ':' + (tk.a2 ? '$' : '') + (tk.r2 + 1);
    });
  }

  const api = { Engine, parse, tokenize, formatValue, isDateFmt, parseInput, parseDateStr, shiftFormula, adjustFormula, renameSheetInFormula, colName, colIndex, addr, isErr, E, toSerial, fromSerial, todaySerial, FUNCTIONS: () => Object.keys(FN).concat(Object.keys(LAZY)).sort() };
  root.QYFormula = api;
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
})(typeof window !== 'undefined' ? window : globalThis);
