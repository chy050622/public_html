/*!
 * docx-render.js — 브라우저 내부 DOCX → HTML 변환기 (이 프로젝트 자체 제작)
 * - 의존: JSZip 3.10.1 (assets/lib/jszip.min.js)
 * - 모든 처리는 브라우저 안에서 수행되며 문서는 어디로도 전송되지 않습니다.
 * - Word의 조판 엔진이 아니므로 쪽 나눔은 "근사값"입니다. (README 참고)
 */
(function (global) {
  'use strict';

  const NS = {
    w: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    wp: 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
    a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
    pic: 'http://schemas.openxmlformats.org/drawingml/2006/picture',
    v: 'urn:schemas-microsoft-com:vml',
    mc: 'http://schemas.openxmlformats.org/markup-compatibility/2006',
    m: 'http://schemas.openxmlformats.org/officeDocument/2006/math',
    pr: 'http://schemas.openxmlformats.org/package/2006/relationships'
  };

  class DocxError extends Error {
    constructor(code, message) { super(message || code); this.code = code; }
  }

  /* ---------- 작은 유틸 ---------- */
  const tick = () => new Promise((r) => setTimeout(r, 0));
  const num = (v, d) => { if (v === null || v === undefined || v === '') return d; const n = Number(v); return Number.isFinite(n) ? n : d; };
  const tw2px = (v) => v / 15;
  const emu2px = (v) => v / 9525;
  const hexOk = (c) => typeof c === 'string' && /^[0-9a-fA-F]{6}$/.test(c);
  const wattr = (el, name) => {
    if (!el) return null;
    const v = el.getAttributeNS(NS.w, name);
    return v !== null && v !== undefined ? v : el.getAttribute('w:' + name);
  };
  const child = (el, name, ns) => {
    if (!el) return null;
    ns = ns || NS.w;
    for (const c of el.children) if (c.localName === name && c.namespaceURI === ns) return c;
    return null;
  };
  const childrenOf = (el, name, ns) => {
    const out = [];
    if (!el) return out;
    ns = ns || NS.w;
    for (const c of el.children) if (c.localName === name && c.namespaceURI === ns) out.push(c);
    return out;
  };
  const onoff = (c) => { const v = wattr(c, 'val'); return !(v === '0' || v === 'false' || v === 'off'); };
  const el = (tag, cls) => { const e = document.createElement(tag); if (cls) e.className = cls; return e; };
  const cleanFont = (s) => String(s || '').replace(/["'\\;{}<>]/g, '').trim();

  function parseXml(str) {
    if (str.charCodeAt(0) === 0xFEFF) str = str.slice(1);
    const d = new DOMParser().parseFromString(str, 'application/xml');
    if (d.getElementsByTagName('parsererror').length) throw new DocxError('XML', 'XML 구문 오류');
    return d;
  }

  function parseCssLen(s) {
    const m = /^(-?[\d.]+)(pt|px|in|cm|mm|pc)?$/.exec(String(s || '').trim());
    if (!m) return null;
    const v = parseFloat(m[1]);
    switch (m[2]) {
      case 'pt': return v * 4 / 3;
      case 'in': return v * 96;
      case 'cm': return v * 37.7953;
      case 'mm': return v * 3.77953;
      case 'pc': return v * 16;
      default: return v;
    }
  }

  /* ---------- OPC 패키지 ---------- */
  class Pkg {
    constructor(zip) { this.zip = zip; this.urls = new Map(); this.relCache = new Map(); }
    has(p) { return !!this.zip.file(p); }
    async text(p) { const f = this.zip.file(p); return f ? f.async('string') : null; }
    async xml(p) { const t = await this.text(p); return t === null ? null : parseXml(t); }
    static dir(p) { const i = p.lastIndexOf('/'); return i < 0 ? '' : p.slice(0, i); }
    static resolve(base, target) {
      if (target.startsWith('/')) return target.slice(1);
      const parts = (Pkg.dir(base) ? Pkg.dir(base).split('/') : []);
      for (const seg of target.split('/')) {
        if (seg === '..') parts.pop(); else if (seg !== '.' && seg !== '') parts.push(seg);
      }
      return parts.join('/');
    }
    async rels(part) {
      if (this.relCache.has(part)) return this.relCache.get(part);
      const dir = Pkg.dir(part); const file = part.slice(dir.length ? dir.length + 1 : 0);
      const rp = (dir ? dir + '/' : '') + '_rels/' + file + '.rels';
      const map = new Map();
      const x = await this.xml(rp).catch(() => null);
      if (x) {
        for (const r of x.documentElement.children) {
          if (r.localName !== 'Relationship') continue;
          const ext = r.getAttribute('TargetMode') === 'External';
          const t = r.getAttribute('Target') || '';
          map.set(r.getAttribute('Id'), { type: r.getAttribute('Type') || '', target: ext ? t : Pkg.resolve(part, t), external: ext });
        }
      }
      this.relCache.set(part, map);
      return map;
    }
    async mediaUrl(path) {
      if (this.urls.has(path)) return this.urls.get(path);
      const f = this.zip.file(path);
      if (!f) return null;
      const ext = path.split('.').pop().toLowerCase();
      const mime = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', jpe: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', webp: 'image/webp', svg: 'image/svg+xml' }[ext];
      if (!mime) { this.urls.set(path, null); return null; }
      const blob = await f.async('blob');
      const url = URL.createObjectURL(new Blob([blob], { type: mime }));
      this.urls.set(path, url);
      return url;
    }
    dispose() { for (const u of this.urls.values()) if (u) URL.revokeObjectURL(u); this.urls.clear(); }
  }

  /* ---------- 속성 파서 ---------- */
  function parseBorders(el) {
    const o = {};
    if (!el) return o;
    for (const c of el.children) {
      if (c.namespaceURI !== NS.w) continue;
      const n = c.localName;
      if (['top', 'left', 'bottom', 'right', 'insideH', 'insideV', 'start', 'end', 'between', 'bar'].includes(n)) {
        const key = n === 'start' ? 'left' : n === 'end' ? 'right' : n;
        o[key] = { val: wattr(c, 'val'), sz: num(wattr(c, 'sz'), 4), color: wattr(c, 'color'), space: num(wattr(c, 'space'), 0) };
      }
    }
    return o;
  }

  function parseRPr(rPr) {
    const o = {};
    if (!rPr) return o;
    for (const c of rPr.children) {
      if (c.namespaceURI !== NS.w) continue;
      switch (c.localName) {
        case 'rStyle': o.rStyle = wattr(c, 'val'); break;
        case 'rFonts': o.fonts = { ascii: wattr(c, 'ascii'), hAnsi: wattr(c, 'hAnsi'), eastAsia: wattr(c, 'eastAsia'), cs: wattr(c, 'cs'), asciiTheme: wattr(c, 'asciiTheme'), hAnsiTheme: wattr(c, 'hAnsiTheme'), eastAsiaTheme: wattr(c, 'eastAsiaTheme') }; break;
        case 'b': o.b = onoff(c); break;
        case 'i': o.i = onoff(c); break;
        case 'strike': o.strike = onoff(c); break;
        case 'dstrike': o.dstrike = onoff(c); break;
        case 'caps': o.caps = onoff(c); break;
        case 'smallCaps': o.smallCaps = onoff(c); break;
        case 'vanish': o.vanish = onoff(c); break;
        case 'u': o.u = wattr(c, 'val') || 'single'; break;
        case 'color': { const v = wattr(c, 'val'); if (v) o.color = v; break; }
        case 'sz': o.sz = num(wattr(c, 'val')); break;
        case 'highlight': o.highlight = wattr(c, 'val'); break;
        case 'vertAlign': o.vertAlign = wattr(c, 'val'); break;
        case 'spacing': o.spacing = num(wattr(c, 'val')); break;
        case 'shd': o.shd = { fill: wattr(c, 'fill'), val: wattr(c, 'val') }; break;
        default: break;
      }
    }
    return o;
  }

  function parsePPr(pPr) {
    const o = {};
    if (!pPr) return o;
    for (const c of pPr.children) {
      if (c.namespaceURI !== NS.w) continue;
      switch (c.localName) {
        case 'pStyle': o.styleId = wattr(c, 'val'); break;
        case 'jc': o.jc = wattr(c, 'val'); break;
        case 'ind': o.ind = { left: num(wattr(c, 'left') ?? wattr(c, 'start')), right: num(wattr(c, 'right') ?? wattr(c, 'end')), firstLine: num(wattr(c, 'firstLine')), hanging: num(wattr(c, 'hanging')) }; break;
        case 'spacing': o.spacing = { before: num(wattr(c, 'before')), after: num(wattr(c, 'after')), line: num(wattr(c, 'line')), lineRule: wattr(c, 'lineRule'), bAuto: wattr(c, 'beforeAutospacing') === '1', aAuto: wattr(c, 'afterAutospacing') === '1' }; break;
        case 'keepNext': o.keepNext = onoff(c); break;
        case 'keepLines': o.keepLines = onoff(c); break;
        case 'pageBreakBefore': o.pageBreakBefore = onoff(c); break;
        case 'contextualSpacing': o.contextual = onoff(c); break;
        case 'outlineLvl': o.outlineLvl = num(wattr(c, 'val')); break;
        case 'numPr': { const ni = child(c, 'numId'); const il = child(c, 'ilvl'); o.numPr = { numId: ni ? num(wattr(ni, 'val')) : undefined, ilvl: il ? num(wattr(il, 'val'), 0) : undefined }; break; }
        case 'shd': o.shd = { fill: wattr(c, 'fill'), val: wattr(c, 'val') }; break;
        case 'pBdr': o.pBdr = parseBorders(c); break;
        case 'tabs': o.tabs = childrenOf(c, 'tab').map((t) => ({ val: wattr(t, 'val'), pos: num(wattr(t, 'pos'), 0), leader: wattr(t, 'leader') })); break;
        case 'rPr': o.markR = parseRPr(c); break;
        default: break;
      }
    }
    return o;
  }

  function mergeObj(a, b) {
    const o = Object.assign({}, a);
    for (const k of Object.keys(b || {})) { if (b[k] !== undefined && b[k] !== null) o[k] = b[k]; }
    return o;
  }
  function mergeP(a, b) {
    if (!b) return a || {};
    const o = mergeObj(a, b);
    if (a && a.ind && b.ind) o.ind = mergeObj(a.ind, b.ind);
    if (a && a.spacing && b.spacing) o.spacing = mergeObj(a.spacing, b.spacing);
    return o;
  }
  function mergeR(a, b) {
    if (!b) return a || {};
    const o = mergeObj(a, b);
    if (a && a.fonts && b.fonts) o.fonts = mergeObj(a.fonts, b.fonts);
    return o;
  }

  function parseTblPr(tblPr) {
    const o = {};
    if (!tblPr) return o;
    for (const c of tblPr.children) {
      if (c.namespaceURI !== NS.w) continue;
      switch (c.localName) {
        case 'tblStyle': o.styleId = wattr(c, 'val'); break;
        case 'tblW': o.w = { type: wattr(c, 'type'), w: num(wattr(c, 'w'), 0) }; break;
        case 'jc': o.jc = wattr(c, 'val'); break;
        case 'tblInd': o.ind = num(wattr(c, 'w'), 0); break;
        case 'tblBorders': o.borders = parseBorders(c); break;
        case 'tblLayout': o.layout = wattr(c, 'type'); break;
        case 'tblCellMar': {
          o.cellMar = {};
          for (const m of c.children) { const k = m.localName === 'start' ? 'left' : m.localName === 'end' ? 'right' : m.localName; o.cellMar[k] = num(wattr(m, 'w'), 0); }
          break;
        }
        case 'tblLook': {
          const val = parseInt(wattr(c, 'val') || '0', 16) || 0;
          const flag = (name, bit) => { const a = wattr(c, name); return a === null ? !!(val & bit) : (a === '1' || a === 'true'); };
          o.look = { firstRow: flag('firstRow', 0x20), lastRow: flag('lastRow', 0x40), firstCol: flag('firstColumn', 0x80), lastCol: flag('lastColumn', 0x100), noHBand: flag('noHBand', 0x200), noVBand: flag('noVBand', 0x400) };
          break;
        }
        default: break;
      }
    }
    return o;
  }
  function mergeTbl(a, b) {
    const o = mergeObj(a, b);
    if (a && b && a.borders && b.borders) o.borders = mergeObj(a.borders, b.borders);
    if (a && b && a.cellMar && b.cellMar) o.cellMar = mergeObj(a.cellMar, b.cellMar);
    return o;
  }
  function parseTcPr(tcPr) {
    const o = {};
    if (!tcPr) return o;
    for (const c of tcPr.children) {
      if (c.namespaceURI !== NS.w) continue;
      switch (c.localName) {
        case 'tcW': o.w = { type: wattr(c, 'type'), w: num(wattr(c, 'w'), 0) }; break;
        case 'gridSpan': o.gridSpan = num(wattr(c, 'val'), 1); break;
        case 'vMerge': o.vMerge = wattr(c, 'val') === 'restart' ? 'restart' : 'continue'; break;
        case 'tcBorders': o.borders = parseBorders(c); break;
        case 'shd': o.shd = { fill: wattr(c, 'fill'), val: wattr(c, 'val') }; break;
        case 'vAlign': o.vAlign = wattr(c, 'val'); break;
        case 'tcMar': { o.cellMar = {}; for (const m of c.children) { const k = m.localName === 'start' ? 'left' : m.localName === 'end' ? 'right' : m.localName; o.cellMar[k] = num(wattr(m, 'w'), 0); } break; }
        default: break;
      }
    }
    return o;
  }

  function parseSect(sp) {
    const s = { pw: 794, ph: 1123, mt: 96, mr: 96, mb: 96, ml: 96, hd: 48, fd: 48, hdr: {}, ftr: {}, titlePg: false, type: 'nextPage', cols: 1 };
    if (!sp) return s;
    const sz = child(sp, 'pgSz');
    if (sz) {
      const w = num(wattr(sz, 'w')), h = num(wattr(sz, 'h'));
      if (w && h) { s.pw = tw2px(w); s.ph = tw2px(h); }
    }
    const mar = child(sp, 'pgMar');
    if (mar) {
      s.mt = tw2px(num(wattr(mar, 'top'), 1440)); s.mb = tw2px(num(wattr(mar, 'bottom'), 1440));
      s.ml = tw2px(num(wattr(mar, 'left'), 1440)); s.mr = tw2px(num(wattr(mar, 'right'), 1440));
      s.hd = tw2px(num(wattr(mar, 'header'), 720)); s.fd = tw2px(num(wattr(mar, 'footer'), 720));
      s.gutter = tw2px(num(wattr(mar, 'gutter'), 0));
    }
    for (const h of childrenOf(sp, 'headerReference')) s.hdr[wattr(h, 'type') || 'default'] = h.getAttributeNS(NS.r, 'id');
    for (const f of childrenOf(sp, 'footerReference')) s.ftr[wattr(f, 'type') || 'default'] = f.getAttributeNS(NS.r, 'id');
    s.titlePg = !!child(sp, 'titlePg');
    const t = child(sp, 'type'); if (t) s.type = wattr(t, 'val') || 'nextPage';
    const cols = child(sp, 'cols'); if (cols) s.cols = num(wattr(cols, 'num'), 1);
    return s;
  }

  /* ---------- 테마/스타일/번호 ---------- */
  function parseTheme(x) {
    const t = { major: {}, minor: {} };
    if (!x) return t;
    for (const [kind, key] of [['majorFont', 'major'], ['minorFont', 'minor']]) {
      const f = x.getElementsByTagNameNS(NS.a, kind)[0];
      if (!f) continue;
      const lat = child(f, 'latin', NS.a); const ea = child(f, 'ea', NS.a);
      t[key].latin = lat ? lat.getAttribute('typeface') : '';
      t[key].ea = ea ? ea.getAttribute('typeface') : '';
      for (const fnt of f.getElementsByTagNameNS(NS.a, 'font')) {
        if (fnt.getAttribute('script') === 'Hang') t[key].hang = fnt.getAttribute('typeface');
      }
    }
    return t;
  }

  class Styles {
    constructor(x) {
      this.defaults = { pPr: {}, rPr: {} };
      this.map = new Map();
      this.defPara = null; this.defChar = null; this.defTable = null;
      this._p = new Map(); this._c = new Map(); this._t = new Map();
      if (!x) return;
      const dd = child(x.documentElement, 'docDefaults');
      if (dd) {
        const rpd = child(dd, 'rPrDefault'); const ppd = child(dd, 'pPrDefault');
        if (rpd) this.defaults.rPr = parseRPr(child(rpd, 'rPr'));
        if (ppd) this.defaults.pPr = parsePPr(child(ppd, 'pPr'));
      }
      for (const s of childrenOf(x.documentElement, 'style')) {
        const id = wattr(s, 'styleId'); const type = wattr(s, 'type');
        const nm = child(s, 'name'); const bo = child(s, 'basedOn');
        const st = { id, type, name: nm ? wattr(nm, 'val') : '', basedOn: bo ? wattr(bo, 'val') : null, pPr: parsePPr(child(s, 'pPr')), rPr: parseRPr(child(s, 'rPr')), tblPr: parseTblPr(child(s, 'tblPr')), tcPr: parseTcPr(child(s, 'tcPr')), cond: {} };
        for (const cs of childrenOf(s, 'tblStylePr')) {
          st.cond[wattr(cs, 'type')] = { pPr: parsePPr(child(cs, 'pPr')), rPr: parseRPr(child(cs, 'rPr')), tcPr: parseTcPr(child(cs, 'tcPr')), tblPr: parseTblPr(child(cs, 'tblPr')) };
        }
        this.map.set(id, st);
        if (wattr(s, 'default') === '1') {
          if (type === 'paragraph') this.defPara = id; else if (type === 'character') this.defChar = id; else if (type === 'table') this.defTable = id;
        }
      }
    }
    chain(id) {
      const out = []; const seen = new Set();
      let cur = id;
      while (cur && this.map.has(cur) && !seen.has(cur)) { seen.add(cur); const s = this.map.get(cur); out.unshift(s); cur = s.basedOn; }
      return out;
    }
    para(id) {
      const k = id || '';
      if (this._p.has(k)) return this._p.get(k);
      let pPr = {}, rPr = {};
      for (const s of this.chain(id)) { pPr = mergeP(pPr, s.pPr); rPr = mergeR(rPr, s.rPr); }
      const r = { pPr, rPr }; this._p.set(k, r); return r;
    }
    char(id) {
      if (!id) return {};
      if (this._c.has(id)) return this._c.get(id);
      let rPr = {};
      for (const s of this.chain(id)) rPr = mergeR(rPr, s.rPr);
      this._c.set(id, rPr); return rPr;
    }
    table(id) {
      const k = id || '';
      if (this._t.has(k)) return this._t.get(k);
      let tblPr = {}, pPr = {}, rPr = {}, tcPr = {}; const cond = {};
      for (const s of this.chain(id)) {
        tblPr = mergeTbl(tblPr, s.tblPr); pPr = mergeP(pPr, s.pPr); rPr = mergeR(rPr, s.rPr);
        tcPr = mergeObj(tcPr, s.tcPr);
        for (const t of Object.keys(s.cond)) {
          const c = s.cond[t]; const prev = cond[t] || { pPr: {}, rPr: {}, tcPr: {}, tblPr: {} };
          cond[t] = { pPr: mergeP(prev.pPr, c.pPr), rPr: mergeR(prev.rPr, c.rPr), tcPr: mergeObj(prev.tcPr, c.tcPr), tblPr: mergeTbl(prev.tblPr, c.tblPr) };
        }
      }
      const r = { tblPr, pPr, rPr, tcPr, cond }; this._t.set(k, r); return r;
    }
  }

  function parseNumbering(x) {
    const n = { abstract: new Map(), nums: new Map() };
    if (!x) return n;
    for (const a of childrenOf(x.documentElement, 'abstractNum')) {
      const id = num(wattr(a, 'abstractNumId'));
      const levels = new Map();
      for (const l of childrenOf(a, 'lvl')) {
        const il = num(wattr(l, 'ilvl'), 0);
        const nf = child(l, 'numFmt'); const lt = child(l, 'lvlText'); const st = child(l, 'start'); const su = child(l, 'suff');
        levels.set(il, { fmt: nf ? wattr(nf, 'val') : 'decimal', text: lt ? (wattr(lt, 'val') || '') : '', start: st ? num(wattr(st, 'val'), 1) : 1, pPr: parsePPr(child(l, 'pPr')), rPr: parseRPr(child(l, 'rPr')), suff: su ? wattr(su, 'val') : 'tab' });
      }
      n.abstract.set(id, { levels });
    }
    for (const m of childrenOf(x.documentElement, 'num')) {
      const id = num(wattr(m, 'numId'));
      const an = child(m, 'abstractNumId');
      const ov = new Map();
      for (const o of childrenOf(m, 'lvlOverride')) {
        const so = child(o, 'startOverride');
        if (so) ov.set(num(wattr(o, 'ilvl'), 0), num(wattr(so, 'val'), 1));
      }
      n.nums.set(id, { abstractId: an ? num(wattr(an, 'val')) : -1, overrides: ov });
    }
    return n;
  }

  const GANADA = '가나다라마바사아자차카타파하';
  const CHOSUNG = 'ㄱㄴㄷㄹㅁㅂㅅㅇㅈㅊㅋㅌㅍㅎ';
  const KO_NUM = ['영', '일', '이', '삼', '사', '오', '육', '칠', '팔', '구'];
  function toRoman(n, lower) {
    const m = [[1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'], [100, 'C'], [90, 'XC'], [50, 'L'], [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I']];
    let s = ''; for (const [v, r] of m) { while (n >= v) { s += r; n -= v; } }
    return lower ? s.toLowerCase() : s;
  }
  function alpha(n, up) { let s = ''; while (n > 0) { n--; s = String.fromCharCode(97 + (n % 26)) + s; n = Math.floor(n / 26); } return up ? s.toUpperCase() : s; }
  function koCount(n) {
    if (n < 10) return KO_NUM[n];
    if (n < 100) { const t = Math.floor(n / 10), u = n % 10; return (t > 1 ? KO_NUM[t] : '') + '십' + (u ? KO_NUM[u] : ''); }
    return String(n);
  }
  function fmtNum(n, fmt) {
    switch (fmt) {
      case 'decimalZero': return n < 10 ? '0' + n : String(n);
      case 'lowerLetter': return alpha(n, false);
      case 'upperLetter': return alpha(n, true);
      case 'lowerRoman': return toRoman(n, true);
      case 'upperRoman': return toRoman(n, false);
      case 'ganada': return GANADA[(n - 1) % GANADA.length];
      case 'chosung': return CHOSUNG[(n - 1) % CHOSUNG.length];
      case 'decimalEnclosedCircle': return n >= 1 && n <= 20 ? String.fromCharCode(0x2460 + n - 1) : String(n);
      case 'koreanCounting': case 'koreanDigital': case 'koreanLegal': return koCount(n);
      case 'none': return '';
      default: return String(n);
    }
  }
  const BULLET_MAP = { 0xB7: '•', 0xA7: '▪', 0xD8: '➢', 0xFC: '✓', 0x76: '❖', 0x6E: '■', 0xA8: '◦', 0x71: '❑', 0x6F: '○', 0x77: '◆' };
  function mapBullet(t) {
    if (!t) return '•';
    const c = t.codePointAt(0);
    if (c >= 0xF000) return BULLET_MAP[c & 0xFF] || '•';
    if (t === 'o') return '○';
    if (t === '§') return '▪';
    if (t === 'Ø') return '➢';
    return t;
  }

  const HILITE = { yellow: '#ffff00', green: '#00ff00', cyan: '#00ffff', magenta: '#ff00ff', blue: '#0000ff', red: '#ff0000', darkBlue: '#000080', darkCyan: '#008080', darkGreen: '#008000', darkMagenta: '#800080', darkRed: '#800000', darkYellow: '#808000', darkGray: '#808080', lightGray: '#c0c0c0', black: '#000000', white: '#ffffff' };

  function borderCss(b) {
    if (!b || b.val === 'nil' || b.val === 'none' || !b.val) return 'none';
    const w = Math.max(1, Math.round((b.sz || 4) / 6 * 10) / 10);
    let st = 'solid';
    if (b.val === 'double') st = 'double';
    else if (/dash/i.test(b.val)) st = 'dashed';
    else if (/dot/i.test(b.val)) st = 'dotted';
    const ww = st === 'double' ? Math.max(3, w) : w;
    const col = hexOk(b.color) ? '#' + b.color : '#000';
    return ww + 'px ' + st + ' ' + col;
  }

  /* ---------- 렌더러 ---------- */
  class Renderer {
    constructor(pkg, opts) {
      this.pkg = pkg; this.opts = opts || {};
      this.warnings = new Map();
      this.usedFonts = new Set();
      this.fieldStack = [];
      this.suppress = 0;
      this.counters = new Map();
      this.fnRefs = []; this.enRefs = [];
      this.lhCache = new Map();
      this.stats = { paragraphs: 0, tables: 0, images: 0 };
      this.host = el('div', 'dhost');
      this.host.style.cssText = 'position:fixed;left:-100000px;top:0;width:900px;visibility:hidden;pointer-events:none;contain:layout style;';
      document.body.appendChild(this.host);
    }
    warn(code, text) {
      const w = this.warnings.get(code);
      if (w) w.count++; else this.warnings.set(code, { text, count: 1 });
    }
    checkCancel() { if (this.opts.shouldCancel && this.opts.shouldCancel()) throw new DocxError('CANCELLED', '취소됨'); }

    themeLatin(name) {
      const t = this.theme; if (!t || !name) return '';
      if (/^major/.test(name)) return t.major.latin; if (/^minor/.test(name)) return t.minor.latin; return '';
    }
    themeEa(name) {
      const t = this.theme; if (!t || !name) return '';
      const k = /^major/.test(name) ? t.major : /^minor/.test(name) ? t.minor : null;
      return k ? (k.hang || k.ea || '') : '';
    }
    fontStack(f) {
      f = f || {};
      const asc = cleanFont(f.ascii || this.themeLatin(f.asciiTheme) || f.hAnsi || this.themeLatin(f.hAnsiTheme));
      const ea = cleanFont(f.eastAsia || this.themeEa(f.eastAsiaTheme));
      const names = [];
      if (asc) names.push(asc);
      if (ea && ea !== asc) names.push(ea);
      names.forEach((n) => this.usedFonts.add(n));
      const joined = names.join(' ');
      const serif = /batang|myeongjo|명조|바탕|serif|times|georgia|palatino|garamond|cambria|constantia|book/i.test(joined) && !/sans|gothic|dotum|돋움|고딕|굴림|gulim/i.test(joined);
      const fallback = serif
        ? '"Batang","AppleMyungjo","Noto Serif CJK KR","Noto Serif KR",serif'
        : '"Malgun Gothic","맑은 고딕","Apple SD Gothic Neo","Noto Sans CJK KR","Noto Sans KR",sans-serif';
      return names.map((n) => '"' + n + '"').concat([fallback]).join(',');
    }
    naturalLH(stack) {
      if (this.lhCache.has(stack)) return this.lhCache.get(stack);
      const p = el('div'); p.style.cssText = 'position:absolute;white-space:nowrap;font-size:100px;line-height:normal;font-family:' + stack;
      p.textContent = '가Ag한'; this.host.appendChild(p);
      const h = p.offsetHeight / 100 || 1.2; p.remove();
      this.lhCache.set(stack, h); return h;
    }

    /* 효과적 문단 속성 */
    effectiveP(direct, env) {
      const styleId = direct.styleId || this.styles.defPara;
      const st = this.styles.para(styleId);
      let p = mergeP(this.styles.defaults.pPr, env && env.tblPPr);
      p = mergeP(p, st.pPr);
      let r = mergeR(this.styles.defaults.rPr, env && env.tblRPr);
      r = mergeR(r, st.rPr);
      const np = direct.numPr || st.pPr.numPr;
      let lvl = null, numKey = null;
      if (np && np.numId) {
        const num_ = this.numbering.nums.get(np.numId);
        const abs = num_ && this.numbering.abstract.get(num_.abstractId);
        const il = (direct.numPr && direct.numPr.ilvl !== undefined) ? direct.numPr.ilvl : (np.ilvl !== undefined ? np.ilvl : 0);
        lvl = abs && abs.levels.get(il);
        if (lvl) { numKey = { numId: np.numId, ilvl: il, num: num_, abs, lvl }; p = mergeP(p, lvl.pPr); }
      }
      p = mergeP(p, Object.assign({}, direct, { numPr: undefined }));
      return { p, r, styleId, numKey, styleName: (this.styles.map.get(styleId) || {}).name || '' };
    }

    rCss(e, extra) {
      const s = [];
      const f = this.fontStack(e.fonts);
      s.push('font-family:' + f);
      let px = e.sz ? e.sz * 2 / 3 : 14.67;
      if (e.vertAlign === 'superscript' || e.vertAlign === 'subscript') {
        px *= 0.65;
        s.push('position:relative;line-height:0;top:' + (e.vertAlign === 'superscript' ? '-0.45em' : '0.25em'));
      }
      s.push('font-size:' + px.toFixed(2) + 'px');
      if (e.b !== undefined) s.push('font-weight:' + (e.b ? 700 : 400));
      if (e.i !== undefined) s.push('font-style:' + (e.i ? 'italic' : 'normal'));
      const deco = [];
      if (e.u && e.u !== 'none') deco.push('underline');
      if (e.strike || e.dstrike) deco.push('line-through');
      if (deco.length) {
        s.push('text-decoration:' + deco.join(' '));
        if (e.u === 'double') s.push('text-decoration-style:double');
        else if (/dotted/.test(e.u || '')) s.push('text-decoration-style:dotted');
        else if (/dash/.test(e.u || '')) s.push('text-decoration-style:dashed');
        else if (/wave/.test(e.u || '')) s.push('text-decoration-style:wavy');
      }
      if (e.color && e.color !== 'auto' && hexOk(e.color)) s.push('color:#' + e.color);
      if (e.highlight && HILITE[e.highlight]) s.push('background-color:' + HILITE[e.highlight]);
      else if (e.shd && hexOk(e.shd.fill)) s.push('background-color:#' + e.shd.fill);
      if (e.caps) s.push('text-transform:uppercase');
      if (e.smallCaps) s.push('font-variant:small-caps');
      if (e.spacing) s.push('letter-spacing:' + tw2px(e.spacing).toFixed(2) + 'px');
      if (extra) s.push(extra);
      return s.join(';');
    }

    pCss(p, r, numLabelHang) {
      const s = [];
      const jc = p.jc;
      if (jc === 'center') s.push('text-align:center');
      else if (jc === 'right' || jc === 'end') s.push('text-align:right');
      else if (jc === 'both' || jc === 'distribute' || jc === 'thaiDistribute') s.push('text-align:justify');
      else s.push('text-align:left');
      const ind = p.ind || {};
      if (ind.left) s.push('margin-left:' + tw2px(ind.left).toFixed(2) + 'px');
      if (ind.right) s.push('margin-right:' + tw2px(ind.right).toFixed(2) + 'px');
      if (ind.hanging) s.push('text-indent:-' + tw2px(ind.hanging).toFixed(2) + 'px');
      else if (ind.firstLine) s.push('text-indent:' + tw2px(ind.firstLine).toFixed(2) + 'px');
      const sp = p.spacing || {};
      const before = sp.bAuto ? 18.67 : (sp.before ? tw2px(sp.before) : 0);
      const after = sp.aAuto ? 18.67 : (sp.after ? tw2px(sp.after) : 0);
      s.push('margin-top:' + before.toFixed(2) + 'px');
      s.push('margin-bottom:' + after.toFixed(2) + 'px');
      const stack = this.fontStack(r.fonts);
      const px = r.sz ? r.sz * 2 / 3 : 14.67;
      s.push('font-family:' + stack, 'font-size:' + px.toFixed(2) + 'px');
      if (r.b) s.push('font-weight:700');
      if (r.i) s.push('font-style:italic');
      if (r.color && hexOk(r.color)) s.push('color:#' + r.color);
      if (sp.line) {
        const rule = sp.lineRule || 'auto';
        if (rule === 'auto') {
          const m = sp.line / 240;
          if (Math.abs(m - 1) < 0.01) s.push('line-height:normal');
          else s.push('line-height:' + (m * this.naturalLH(stack)).toFixed(3));
        } else s.push('line-height:' + tw2px(sp.line).toFixed(2) + 'px');
      }
      if (p.shd && hexOk(p.shd.fill)) s.push('background-color:#' + p.shd.fill);
      if (p.pBdr) {
        for (const side of ['top', 'bottom', 'left', 'right']) {
          const b = p.pBdr[side];
          if (b && b.val && b.val !== 'nil' && b.val !== 'none') {
            s.push('border-' + side + ':' + borderCss(b));
            s.push('padding-' + side + ':' + Math.max(1, (b.space || 1) * 4 / 3).toFixed(1) + 'px');
          }
        }
      }
      return s.join(';');
    }

    /* 번호 라벨 */
    makeLabel(nk, rBase) {
      const { numId, ilvl, num: nm, abs, lvl } = nk;
      const key = (nm && nm.overrides.size) ? 'n' + numId : 'a' + nm.abstractId;
      let cs = this.counters.get(key);
      if (!cs) { cs = new Array(9).fill(null); this.counters.set(key, cs); }
      const startOf = (k) => { const l = abs.levels.get(k); const ov = nm && nm.overrides.get(k); return ov !== undefined ? ov : (l ? l.start : 1); };
      cs[ilvl] = cs[ilvl] === null ? startOf(ilvl) : cs[ilvl] + 1;
      for (let k = ilvl + 1; k < 9; k++) cs[k] = null;
      let text;
      if (lvl.fmt === 'bullet') text = mapBullet(lvl.text);
      else {
        text = (lvl.text || '%' + (ilvl + 1) + '.').replace(/%(\d)/g, (m, d) => {
          const k = Number(d) - 1; const l = abs.levels.get(k);
          const v = cs[k] === null ? startOf(k) : cs[k];
          return fmtNum(v, l ? l.fmt : 'decimal');
        });
      }
      return { text, rPr: lvl.rPr, suff: lvl.suff };
    }

    /* ----- 문단 ----- */
    renderParagraph(p, part, env, out) {
      this.stats.paragraphs++;
      const pPrEl = child(p, 'pPr');
      const direct = parsePPr(pPrEl);
      const ef = this.effectiveP(direct, env);
      const P = ef.p; const baseR = mergeR(ef.r, direct.markR && { sz: direct.markR.sz });
      const sectEl = pPrEl ? child(pPrEl, 'sectPr') : null;

      let tag = 'div';
      const ol = P.outlineLvl;
      if (ol !== undefined && ol >= 0 && ol <= 5 && !env.inCell) tag = 'h' + (ol + 1);
      const mk = () => {
        const e = el(tag, 'dp');
        e.style.cssText = this.pCss(P, baseR);
        if (P.keepNext) e.dataset.keepNext = '1';
        if (P.keepLines) e.dataset.keepLines = '1';
        return e;
      };
      let cur = mk();
      const penv = { part, baseR, pStyle: ef.styleId, stack: [cur], deferBreak: false, env };

      // 번호 라벨
      if (ef.numKey) {
        const lab = this.makeLabel(ef.numKey, baseR);
        if (lab.text) {
          const sp = el('span', 'dlbl');
          let rr = mergeR(baseR, lab.rPr); if (lab.rPr && lab.rPr.fonts && ef.numKey.lvl.fmt === 'bullet') rr = mergeR(rr, { fonts: baseR.fonts });
          sp.style.cssText = this.rCss(rr);
          sp.textContent = lab.text;
          const hang = P.ind && P.ind.hanging ? tw2px(P.ind.hanging) : 0;
          if (lab.suff === 'tab' && hang) { sp.style.display = 'inline-block'; sp.style.minWidth = hang.toFixed(2) + 'px'; sp.style.textIndent = '0'; }
          else if (lab.suff === 'space') sp.textContent += ' ';
          else if (lab.suff === 'tab') sp.textContent += '\u00a0';
          cur.appendChild(sp);
        }
      }

      penv.out = out;
      penv.pageBreak = () => {
        if (penv.stack.length > 1) { penv.deferBreak = true; return; }
        this.finishPara(cur, P, baseR, ef, out);
        out.push({ kind: 'break', why: 'page' });
        cur = mk(); cur.style.marginTop = '0'; cur.style.textIndent = '0';
        penv.stack = [cur];
      };
      penv.top = () => penv.stack[penv.stack.length - 1];
      this.renderInline(p, penv);

      // 쪽 나눔 앞
      if (P.pageBreakBefore && !env.inCell) out.push({ kind: 'break', why: 'pbb' });
      this.finishPara(cur, P, baseR, ef, out);
      if (penv.deferBreak) out.push({ kind: 'break', why: 'page' });
      if (sectEl) out.push({ kind: 'sect', props: parseSect(sectEl) });
    }

    finishPara(cur, P, baseR, ef, out) {
      if (!cur.textContent && !cur.querySelector('img,table,.dph')) {
        // 빈 문단: 높이 유지
        const z = el('span'); z.textContent = '\u200b'; cur.appendChild(z);
      }
      this.applyTabs(cur, P);
      if (!out) return;
      out.push({ kind: 'p', el: cur, styleId: ef.styleId, contextual: !!P.contextual, keepNext: !!P.keepNext });
    }

    applyTabs(pEl, P) {
      const tabs = P.tabs || [];
      const right = tabs.find((t) => t.val === 'right' || t.val === 'end');
      if (!right) return;
      const tw = document.createTreeWalker(pEl, NodeFilter.SHOW_TEXT);
      let count = 0, first = null, n;
      while ((n = tw.nextNode())) { const c = (n.data.match(/\t/g) || []).length; count += c; if (c && !first) first = n; }
      if (count !== 1 || !first) return;
      const idx = first.data.indexOf('\t');
      const range = document.createRange(); range.setStart(pEl, 0); range.setEnd(first, idx);
      const leftFrag = range.extractContents();
      const tw2 = document.createTreeWalker(pEl, NodeFilter.SHOW_TEXT);
      const t0 = tw2.nextNode();
      if (t0 && t0.data.startsWith('\t')) t0.data = t0.data.slice(1);
      const left = el('span', 'dtl'); left.appendChild(leftFrag);
      const rightEl = el('span', 'dtr'); while (pEl.firstChild) rightEl.appendChild(pEl.firstChild);
      const fill = el('span', 'dtf');
      const lead = right.leader;
      if (lead === 'dot') fill.style.borderBottom = '1.5px dotted currentColor';
      else if (lead === 'hyphen' || lead === 'underscore') fill.style.borderBottom = '1px solid currentColor';
      pEl.classList.add('dtabrow');
      pEl.style.textIndent = '0';
      pEl.appendChild(left); pEl.appendChild(fill); pEl.appendChild(rightEl);
    }

    /* ----- 인라인 ----- */
    renderInline(parent, penv) {
      for (const c of parent.children) {
        const ns = c.namespaceURI; const n = c.localName;
        if (ns === NS.w) {
          switch (n) {
            case 'r': this.renderRun(c, penv); break;
            case 'hyperlink': {
              const rid = c.getAttributeNS(NS.r, 'id'); const anchor = wattr(c, 'anchor');
              let href = null;
              if (rid) { const rel = penv.part.rels.get(rid); if (rel && rel.external && /^(https?:|mailto:|tel:)/i.test(rel.target)) href = rel.target; }
              const a = el('a', 'dlink');
              if (href) { a.href = href; a.target = '_blank'; a.rel = 'noopener noreferrer'; a.title = href; }
              else if (anchor) a.dataset.anchor = anchor;
              penv.top().appendChild(a); penv.stack.push(a);
              this.renderInline(c, penv);
              penv.stack.pop();
              break;
            }
            case 'fldSimple': {
              const k = this.fieldKind(wattr(c, 'instr') || '');
              if (k === 'PAGE' || k === 'NUMPAGES') this.emitField(k, penv, null);
              else this.renderInline(c, penv);
              break;
            }
            case 'sdt': { const sc = child(c, 'sdtContent'); if (sc) this.renderInline(sc, penv); break; }
            case 'smartTag': case 'ins': case 'moveTo': case 'customXml': this.renderInline(c, penv); break;
            case 'del': case 'moveFrom': break;
            default: break;
          }
        } else if (ns === NS.m && (n === 'oMath' || n === 'oMathPara')) {
          const sp = el('span', 'dmath'); sp.textContent = Array.from(c.getElementsByTagNameNS(NS.m, 't')).map((t) => t.textContent).join('');
          penv.top().appendChild(sp); this.warn('math', '수식은 일반 텍스트로만 표시됩니다.');
        } else if (ns === NS.mc && n === 'AlternateContent') {
          const ch = child(c, 'Choice', NS.mc); if (ch) this.renderInline(ch, penv);
        }
      }
    }

    fieldKind(instr) { const m = /^\s*([A-Za-z]+)/.exec(instr); return m ? m[1].toUpperCase() : ''; }
    emitField(kind, penv, styleStr) {
      const sp = el('span', 'dfld'); sp.dataset.fld = kind; sp.textContent = kind === 'PAGE' ? '1' : '1';
      if (styleStr) sp.style.cssText = styleStr;
      penv.top().appendChild(sp);
    }
    inInstr() { const f = this.fieldStack[this.fieldStack.length - 1]; return !!f && f.phase === 'instr'; }

    renderRun(r, penv) {
      const d = parseRPr(child(r, 'rPr'));
      let eff = penv.baseR;
      if (d.rStyle) eff = mergeR(eff, this.styles.char(d.rStyle));
      eff = mergeR(eff, d);
      const hidden = !!eff.vanish;
      const css = this.rCss(eff);
      let span = null; let text = '';
      const ensure = () => { if (!span) { span = el('span'); span.style.cssText = css; } return span; };
      const flush = () => {
        if (text) { ensure().appendChild(document.createTextNode(text)); text = ''; }
        if (span && span.childNodes.length) penv.top().appendChild(span);
        span = null;
      };
      const visible = () => !hidden && this.suppress === 0 && !this.inInstr();
      const walk = (parent) => {
        for (const c of parent.children) {
          const n = c.localName; const ns = c.namespaceURI;
          if (ns === NS.mc && n === 'AlternateContent') { const ch = child(c, 'Choice', NS.mc); if (ch) walk(ch); continue; }
          if (ns === NS.mc && (n === 'Choice' || n === 'Fallback')) { walk(c); continue; }
          if (ns !== NS.w) continue;
          switch (n) {
            case 't': if (visible()) text += c.textContent; break;
            case 'tab': if (visible()) text += '\t'; break;
            case 'noBreakHyphen': if (visible()) text += '\u2011'; break;
            case 'softHyphen': if (visible()) text += '\u00ad'; break;
            case 'sym': {
              if (!visible()) break;
              const code = parseInt(wattr(c, 'char') || '', 16);
              if (code) text += code >= 0xF000 ? (BULLET_MAP[code & 0xFF] || '•') : String.fromCodePoint(code);
              break;
            }
            case 'br': case 'cr': {
              if (!visible()) break;
              const t = wattr(c, 'type');
              if (t === 'page') { flush(); penv.pageBreak(); }
              else if (t === 'column') { this.warn('colbreak', '단 나누기는 줄바꿈으로 처리됩니다.'); flush(); penv.top().appendChild(el('br')); }
              else { flush(); penv.top().appendChild(el('br')); }
              break;
            }
            case 'drawing': if (visible()) { flush(); const node = this.renderDrawing(c, penv); if (node) penv.top().appendChild(node); } break;
            case 'pict': if (visible()) { flush(); const node = this.renderPict(c, penv); if (node) penv.top().appendChild(node); } break;
            case 'object': if (visible()) { flush(); penv.top().appendChild(this.placeholder('OLE 개체', 120, 40)); this.warn('ole', '삽입된 OLE 개체는 표시되지 않고 자리표시자로 대체됩니다.'); } break;
            case 'footnoteReference': case 'endnoteReference': {
              if (!visible()) break;
              flush();
              const id = wattr(c, 'id'); const list = n === 'footnoteReference' ? this.fnRefs : this.enRefs;
              list.push(id);
              const sup = el('sup', 'dfn'); sup.style.cssText = css; sup.textContent = String(list.length); sup.style.fontSize = '0.7em';
              penv.top().appendChild(sup);
              break;
            }
            case 'fldChar': {
              const t = wattr(c, 'fldCharType');
              if (t === 'begin') this.fieldStack.push({ instr: '', phase: 'instr', suppress: false });
              else if (t === 'separate') {
                const f = this.fieldStack[this.fieldStack.length - 1];
                if (f) {
                  f.phase = 'result';
                  const k = this.fieldKind(f.instr);
                  if (!hidden && (k === 'PAGE' || k === 'NUMPAGES') && this.suppress === 0) { flush(); this.emitField(k, penv, css); f.suppress = true; this.suppress++; }
                }
              } else if (t === 'end') {
                const f = this.fieldStack.pop();
                if (f && f.suppress) this.suppress--;
              }
              break;
            }
            case 'instrText': { const f = this.fieldStack[this.fieldStack.length - 1]; if (f && f.phase === 'instr') f.instr += c.textContent; break; }
            default: break;
          }
        }
      };
      walk(r);
      flush();
    }

    placeholder(label, w, h) {
      const s = el('span', 'dph'); s.textContent = '[' + label + ']';
      s.style.width = Math.max(40, w).toFixed(0) + 'px'; s.style.height = Math.max(24, h).toFixed(0) + 'px';
      return s;
    }

    imgNode(url, w, h, alt, crop, penv) {
      this.stats.images++;
      const maxH = penv && penv.env && penv.env.maxH ? penv.env.maxH : 1e9;
      if (h > maxH) { w = w * maxH / h; h = maxH; }
      const mk = () => { const i = new Image(); i.src = url; i.alt = alt || ''; i.decoding = 'async'; i.draggable = false; return i; };
      if (crop && (crop.l || crop.t || crop.r || crop.b)) {
        const wrap = el('span', 'dcrop'); wrap.style.width = w.toFixed(1) + 'px'; wrap.style.height = h.toFixed(1) + 'px';
        const i = mk(); const fw = 1 - crop.l - crop.r, fh = 1 - crop.t - crop.b;
        if (fw > 0.01 && fh > 0.01) {
          const iw = w / fw, ih = h / fh;
          i.style.cssText = 'position:absolute;max-width:none;width:' + iw.toFixed(1) + 'px;height:' + ih.toFixed(1) + 'px;left:' + (-crop.l * iw).toFixed(1) + 'px;top:' + (-crop.t * ih).toFixed(1) + 'px';
          wrap.appendChild(i);
        }
        return wrap;
      }
      const i = mk(); i.className = 'dimg';
      i.style.cssText = 'width:' + w.toFixed(1) + 'px;height:auto;aspect-ratio:' + (w / h).toFixed(5) + ';max-width:100%';
      return i;
    }

    renderDrawing(dr, penv) {
      const holder = dr.firstElementChild;
      if (!holder) return null;
      const isAnchor = holder.localName === 'anchor';
      const ext = child(holder, 'extent', NS.wp);
      const w = ext ? emu2px(num(ext.getAttribute('cx'), 0)) : 100;
      const h = ext ? emu2px(num(ext.getAttribute('cy'), 0)) : 100;
      const dp = child(holder, 'docPr', NS.wp);
      const alt = dp ? (dp.getAttribute('descr') || dp.getAttribute('title') || '') : '';
      if (isAnchor) this.warn('anchor', '떠 있는(텍스트 감싸기) 개체는 문단 안에 인라인으로 배치됩니다. 위치가 원본과 다를 수 있습니다.');
      const gd = holder.getElementsByTagNameNS(NS.a, 'graphicData')[0];
      const uri = gd ? (gd.getAttribute('uri') || '') : '';
      const tx = holder.getElementsByTagNameNS(NS.w, 'txbxContent')[0];
      const pics = holder.getElementsByTagNameNS(NS.pic, 'pic');
      if (pics.length && !tx) {
        const frag = document.createDocumentFragment();
        const list = Array.from(pics);
        for (const pc of list) {
          const blip = pc.getElementsByTagNameNS(NS.a, 'blip')[0];
          const rid = blip && (blip.getAttributeNS(NS.r, 'embed') || '');
          const rel = rid && penv.part.rels.get(rid);
          let pw = w, ph = h;
          if (list.length > 1) { const xf = pc.getElementsByTagNameNS(NS.a, 'ext')[0]; if (xf) { pw = emu2px(num(xf.getAttribute('cx'), 0)) || w; ph = emu2px(num(xf.getAttribute('cy'), 0)) || h; } }
          if (list.length > 1) this.warn('group', '그룹으로 묶인 그림은 위치가 아닌 순서대로 나열됩니다.');
          const sr = pc.getElementsByTagNameNS(NS.a, 'srcRect')[0];
          const crop = sr ? { l: num(sr.getAttribute('l'), 0) / 100000, t: num(sr.getAttribute('t'), 0) / 100000, r: num(sr.getAttribute('r'), 0) / 100000, b: num(sr.getAttribute('b'), 0) / 100000 } : null;
          if (rel && !rel.external) {
            const node = penv.imgPromises(rel.target, pw, ph, alt, crop, penv);
            frag.appendChild(node);
          } else if (rel && rel.external) { frag.appendChild(this.placeholder('연결된 외부 이미지(불러오지 않음)', pw, ph)); this.warn('extimg', '외부 링크 이미지는 개인정보 보호를 위해 불러오지 않습니다.'); }
          else frag.appendChild(this.placeholder('이미지', pw, ph));
        }
        return frag;
      }
      if (tx) {
        const box = el('span', 'dtx');
        box.style.width = Math.max(40, w).toFixed(0) + 'px';
        this.renderTextboxInto(box, tx, penv);
        this.warn('textbox', '텍스트 상자는 문단 안의 상자로 단순화되어 표시됩니다. 위치와 모양이 원본과 다를 수 있습니다.');
        return box;
      }
      if (/chart/.test(uri)) { this.warn('chart', '차트는 표시되지 않고 자리표시자로 대체됩니다. PDF로 저장해 여세요.'); return this.placeholder('차트', w, h); }
      if (/diagram/.test(uri)) { this.warn('smartart', 'SmartArt는 표시되지 않고 자리표시자로 대체됩니다. PDF로 저장해 여세요.'); return this.placeholder('SmartArt', w, h); }
      this.warn('shape', '도형은 표시되지 않고 자리표시자로 대체됩니다.');
      return this.placeholder('도형', w, h);
    }

    renderTextboxInto(box, tx, penv) {
      const out = [];
      const env = Object.assign({}, penv.env, { inCell: true });
      this.renderBlockList(tx, penv.part, env, out);
      for (const b of out) if (b.el) box.appendChild(b.el);
    }

    renderPict(pict, penv) {
      const id = pict.getElementsByTagNameNS(NS.v, 'imagedata')[0];
      const tx = pict.getElementsByTagNameNS(NS.w, 'txbxContent')[0];
      const shape = id ? id.parentElement : pict.firstElementChild;
      const st = shape && shape.getAttribute ? (shape.getAttribute('style') || '') : '';
      const get = (k) => { const m = new RegExp('(?:^|;)\\s*' + k + '\\s*:\\s*([^;]+)').exec(st); return m ? parseCssLen(m[1]) : null; };
      const w = get('width') || 100, h = get('height') || 100;
      if (id) {
        const rid = id.getAttributeNS(NS.r, 'id');
        const rel = rid && penv.part.rels.get(rid);
        if (rel && !rel.external) return penv.imgPromises(rel.target, w, h, '', null, penv);
        return this.placeholder('이미지', w, h);
      }
      if (tx) {
        const box = el('span', 'dtx'); box.style.width = Math.max(40, w).toFixed(0) + 'px';
        this.renderTextboxInto(box, tx, penv);
        this.warn('textbox', '텍스트 상자는 문단 안의 상자로 단순화되어 표시됩니다. 위치와 모양이 원본과 다를 수 있습니다.');
        return box;
      }
      this.warn('shape', '도형은 표시되지 않고 자리표시자로 대체됩니다.');
      return this.placeholder('도형', w, h);
    }

    /* ----- 블록 목록 ----- */
    renderBlockList(parent, part, env, out) {
      for (const c of parent.children) {
        if (c.namespaceURI !== NS.w) {
          if (c.namespaceURI === NS.mc && c.localName === 'AlternateContent') { const ch = child(c, 'Choice', NS.mc); if (ch) this.renderBlockList(ch, part, env, out); }
          continue;
        }
        switch (c.localName) {
          case 'p': this.renderParagraph(c, part, env, out); break;
          case 'tbl': out.push({ kind: 'table', el: this.renderTable(c, part, env) }); break;
          case 'sdt': { const sc = child(c, 'sdtContent'); if (sc) this.renderBlockList(sc, part, env, out); break; }
          case 'customXml': case 'ins': this.renderBlockList(c, part, env, out); break;
          default: break;
        }
      }
    }

    /* ----- 표 ----- */
    renderTable(tbl, part, env) {
      this.stats.tables++;
      const direct = parseTblPr(child(tbl, 'tblPr'));
      const tst = this.styles.table(direct.styleId || this.styles.defTable);
      const tp = mergeTbl(tst.tblPr, direct);
      const look = tp.look || { firstRow: true, noHBand: false };
      const mar = Object.assign({ top: 0, left: 108, bottom: 0, right: 108 }, tp.cellMar || {});
      const grid = childrenOf(child(tbl, 'tblGrid'), 'gridCol').map((g) => tw2px(num(wattr(g, 'w'), 0)));
      const trs = childrenOf(tbl, 'tr');

      const rows = trs.map((tr) => {
        const trPr = child(tr, 'trPr');
        const info = { tr, cells: [], height: null, header: false };
        if (trPr) {
          const h = child(trPr, 'trHeight'); if (h) info.height = tw2px(num(wattr(h, 'val'), 0));
          info.header = !!child(trPr, 'tblHeader');
          const gb = child(trPr, 'gridBefore'); info.gridBefore = gb ? num(wattr(gb, 'val'), 0) : 0;
        }
        let col = info.gridBefore || 0;
        for (const tc of childrenOf(tr, 'tc')) {
          const tcPr = parseTcPr(child(tc, 'tcPr'));
          const span = tcPr.gridSpan || 1;
          info.cells.push({ tc, tcPr, col, span, rowSpan: 1, skip: false });
          col += span;
        }
        info.cols = col;
        return info;
      });
      const nCols = Math.max(grid.length, ...rows.map((r) => r.cols), 1);
      while (grid.length < nCols) grid.push(grid.length ? grid[grid.length - 1] : 80);
      // 세로 병합
      rows.forEach((ri, r) => {
        for (const cell of ri.cells) {
          if (cell.tcPr.vMerge === 'restart') {
            let k = r + 1;
            while (k < rows.length) {
              const nxt = rows[k].cells.find((c) => c.col === cell.col && c.tcPr.vMerge === 'continue');
              if (!nxt) break;
              nxt.skip = true; cell.rowSpan++; k++;
            }
          } else if (cell.tcPr.vMerge === 'continue') {
            // 이전 restart가 없는 경우를 대비해 skip 처리는 위에서만
            const prev = r > 0 ? rows[r - 1].cells.find((c) => c.col === cell.col) : null;
            if (!prev) cell.skip = false;
          }
        }
      });

      const t = el('table', 'dtbl');
      const totalGrid = grid.reduce((a, b) => a + b, 0);
      let wcss = totalGrid.toFixed(1) + 'px';
      if (tp.w && tp.w.type === 'dxa' && tp.w.w) wcss = tw2px(tp.w.w).toFixed(1) + 'px';
      else if (tp.w && tp.w.type === 'pct' && tp.w.w) wcss = (tp.w.w / 50).toFixed(2) + '%';
      let css = 'border-collapse:collapse;table-layout:fixed;width:' + wcss + ';';
      if (tp.jc === 'center') css += 'margin-left:auto;margin-right:auto;';
      else if (tp.jc === 'right' || tp.jc === 'end') css += 'margin-left:auto;';
      else if (tp.ind) css += 'margin-left:' + tw2px(tp.ind).toFixed(1) + 'px;';
      t.style.cssText = css;
      const cg = el('colgroup');
      grid.forEach((w) => { const c = el('col'); c.style.width = w.toFixed(1) + 'px'; cg.appendChild(c); });
      t.appendChild(cg);
      const tb = el('tbody'); t.appendChild(tb);

      const nRows = rows.length;
      const b0 = tp.borders || {};
      const firstRowOn = !!look.firstRow;
      rows.forEach((ri, r) => {
        const trEl = el('tr');
        if (ri.height) trEl.style.height = ri.height.toFixed(1) + 'px';
        if (ri.header) trEl.dataset.header = '1';
        tb.appendChild(trEl);
        for (const cell of ri.cells) {
          if (cell.skip) continue;
          const td = el('td');
          td.colSpan = cell.span; if (cell.rowSpan > 1) td.rowSpan = cell.rowSpan;
          // 조건부 서식
          const conds = ['wholeTable'];
          const bandIdx = firstRowOn ? r - 1 : r;
          if (!look.noHBand && !(firstRowOn && r === 0) && !(look.lastRow && r === nRows - 1)) conds.push(bandIdx % 2 === 0 ? 'band1Horz' : 'band2Horz');
          if (look.firstCol && cell.col === 0) conds.push('firstCol');
          if (look.lastCol && cell.col + cell.span >= nCols) conds.push('lastCol');
          if (look.firstRow && r === 0) conds.push('firstRow');
          if (look.lastRow && r === nRows - 1) conds.push('lastRow');
          let cPPr = {}, cRPr = {}, cTc = {};
          for (const k of conds) {
            const cd = tst.cond[k]; if (!cd) continue;
            cPPr = mergeP(cPPr, cd.pPr); cRPr = mergeR(cRPr, cd.rPr); cTc = mergeObj(cTc, cd.tcPr);
            if (cd.tcPr.borders) cTc.borders = mergeObj(cTc.borders || {}, cd.tcPr.borders);
          }
          // 테두리
          const lastRowIdx = r + cell.rowSpan - 1;
          const side = {
            top: r === 0 ? b0.top : b0.insideH,
            bottom: lastRowIdx === nRows - 1 ? b0.bottom : b0.insideH,
            left: cell.col === 0 ? b0.left : b0.insideV,
            right: cell.col + cell.span >= nCols ? b0.right : b0.insideV
          };
          const cb = cTc.borders || {}; const db = cell.tcPr.borders || {};
          for (const k of ['top', 'bottom', 'left', 'right']) { if (cb[k]) side[k] = cb[k]; if (db[k]) side[k] = db[k]; }
          const s = [];
          for (const k of ['top', 'bottom', 'left', 'right']) s.push('border-' + k + ':' + borderCss(side[k]));
          const shd = cell.tcPr.shd || cTc.shd || (tst.tcPr && tst.tcPr.shd);
          if (shd && hexOk(shd.fill)) s.push('background-color:#' + shd.fill);
          const cm = Object.assign({}, mar, cell.tcPr.cellMar || {});
          s.push('padding:' + tw2px(cm.top).toFixed(1) + 'px ' + tw2px(cm.right).toFixed(1) + 'px ' + tw2px(cm.bottom).toFixed(1) + 'px ' + tw2px(cm.left).toFixed(1) + 'px');
          const va = cell.tcPr.vAlign;
          s.push('vertical-align:' + (va === 'center' ? 'middle' : va === 'bottom' ? 'bottom' : 'top'));
          s.push('overflow:hidden;overflow-wrap:anywhere');
          td.style.cssText = s.join(';');
          const cellEnv = Object.assign({}, env, { inCell: true, tblPPr: mergeP(mergeP(tst.pPr, tst.cond.wholeTable && tst.cond.wholeTable.pPr), cPPr), tblRPr: mergeR(mergeR(tst.rPr, tst.cond.wholeTable && tst.cond.wholeTable.rPr), cRPr), maxH: env.maxH });
          const out = [];
          this.renderBlockList(cell.tc, part, cellEnv, out);
          let any = false;
          for (const b of out) { if (b.el) { td.appendChild(b.el); any = true; } }
          if (!any) { const e = el('div', 'dp'); e.style.cssText = 'margin:0;font-size:' + (cRPr.sz ? cRPr.sz * 2 / 3 : 14.67) + 'px'; e.textContent = '\u200b'; td.appendChild(e); }
          trEl.appendChild(td);
        }
      });
      return t;
    }
  }

  /* ---------- 이미지 비동기 로딩 도우미 ---------- */
  // 이미지 URL은 문서 로딩 단계에서 미리 만들어 두고(동기 접근), 렌더 중에는 동기적으로 참조한다.
  async function preloadMedia(pkg, paths) {
    for (const p of paths) await pkg.mediaUrl(p);
  }

  function collectMediaPaths(rels) {
    const arr = [];
    for (const rel of rels.values()) if (!rel.external && /\/image$/.test(rel.type)) arr.push(rel.target);
    return arr;
  }

  /* ---------- 문서 로딩 ---------- */
  async function load(buffer, opts) {
    opts = opts || {};
    const progress = opts.onProgress || (() => {});
    if (!global.JSZip) throw new DocxError('LIB', 'JSZip을 불러오지 못했습니다.');
    let zip;
    try { zip = await global.JSZip.loadAsync(buffer); }
    catch (e) { throw new DocxError('ZIP', '파일이 손상되었거나 DOCX(ZIP) 형식이 아닙니다.'); }
    if (!zip.file('word/document.xml')) throw new DocxError('NOT_DOCX', 'Word 문서 본문(word/document.xml)을 찾을 수 없습니다.');
    const pkg = new Pkg(zip);
    progress('문서 구조 분석 중', 0.05);

    let docXml;
    try { docXml = await pkg.xml('word/document.xml'); } catch (e) { throw new DocxError('XML', '문서 본문을 해석할 수 없습니다(손상된 파일일 수 있습니다).'); }
    const R = new Renderer(pkg, opts);
    try {
      const docRels = await pkg.rels('word/document.xml');
      let stylesXml = null, numXml = null, themeXml = null, fnXml = null, enXml = null, appXml = null, coreXml = null;
      stylesXml = await pkg.xml('word/styles.xml').catch(() => null);
      numXml = await pkg.xml('word/numbering.xml').catch(() => null);
      for (const rel of docRels.values()) {
        if (/\/theme$/.test(rel.type)) themeXml = await pkg.xml(rel.target).catch(() => null);
        if (/\/footnotes$/.test(rel.type)) fnXml = await pkg.xml(rel.target).catch(() => null);
        if (/\/endnotes$/.test(rel.type)) enXml = await pkg.xml(rel.target).catch(() => null);
      }
      appXml = await pkg.xml('docProps/app.xml').catch(() => null);
      coreXml = await pkg.xml('docProps/core.xml').catch(() => null);
      R.theme = parseTheme(themeXml);
      R.styles = new Styles(stylesXml);
      R.numbering = parseNumbering(numXml);

      // 이미지 미리 만들기 (본문 + 머리글/바닥글)
      const parts = new Map();
      const getPart = async (path) => {
        if (parts.has(path)) return parts.get(path);
        const rels = await pkg.rels(path);
        const part = { path, rels };
        parts.set(path, part);
        await preloadMedia(pkg, collectMediaPaths(rels));
        return part;
      };
      const bodyPart = await getPart('word/document.xml');
      progress('이미지 준비 중', 0.12);

      // 이미지 노드 생성기 (동기)
      const imgPromises = (path, w, h, alt, crop, penv) => {
        const url = pkg.urls.get(path);
        if (!url) {
          const ext = path.split('.').pop().toLowerCase();
          R.warn('imgfmt', '브라우저가 표시할 수 없는 이미지 형식(' + ext.toUpperCase() + ')은 자리표시자로 대체됩니다.');
          return R.placeholder('이미지(' + ext.toUpperCase() + ') 표시 불가', w, h);
        }
        return R.imgNode(url, w, h, alt, crop, penv);
      };
      // renderInline이 penv를 만들 때 imgPromises를 쓰도록 prototype 패치
      const origRenderInline = R.renderInline.bind(R);
      R.renderInline = function (parent, penv) { penv.imgPromises = imgPromises; return origRenderInline(parent, penv); };

      // ----- 본문 -----
      const body = child(docXml.documentElement, 'body');
      if (!body) throw new DocxError('XML', '문서 본문이 비어 있습니다.');
      const out = [];
      const children = Array.from(body.children);
      // 섹션 속성 선행 파싱(이미지 최대 높이 산정용)
      const finalSect = child(body, 'sectPr');
      const firstSectGuess = parseSect(finalSect);
      const env = { inCell: false, maxH: firstSectGuess.ph - firstSectGuess.mt - firstSectGuess.mb - 4 };
      let count = 0;
      for (const c of children) {
        if (c.namespaceURI !== NS.w) continue;
        const tmp = { children: [c] };
        R.renderBlockList(tmp, bodyPart, env, out);
        if (++count % 120 === 0) { R.checkCancel(); progress('문서 변환 중', 0.12 + 0.4 * (count / children.length)); await tick(); }
      }
      // 각주/미주
      const noteBlocks = async (xml, refs, title, tagName) => {
        if (!xml || !refs.length) return;
        const notes = new Map();
        for (const n of childrenOf(xml.documentElement, tagName)) notes.set(wattr(n, 'id'), n);
        const head = el('div', 'dp dconv');
        head.style.cssText = 'margin:18px 0 6px;font:700 12px/1.4 sans-serif;color:#555;border-top:1px solid #999;padding-top:6px';
        head.textContent = title + ' (뷰어가 문서 끝에 모아 표시)';
        out.push({ kind: 'p', el: head, styleId: '', contextual: false });
        refs.forEach((id, i) => {
          const n = notes.get(id); if (!n) return;
          const local = [];
          R.renderBlockList(n, bodyPart, { inCell: false, maxH: env.maxH }, local);
          let first = true;
          for (const b of local) {
            if (b.kind === 'p') {
              if (first) { const lab = el('span'); lab.textContent = (i + 1) + ') '; lab.style.fontSize = '0.8em'; b.el.insertBefore(lab, b.el.firstChild); first = false; }
              b.el.style.fontSize = '12px'; out.push(b);
            }
          }
        });
      };
      await noteBlocks(fnXml, R.fnRefs, '각주', 'footnote');
      await noteBlocks(enXml, R.enRefs, '미주', 'endnote');
      if (R.fnRefs.length) R.warn('footnote', '각주 본문은 쪽 하단이 아니라 문서 끝에 모아 표시됩니다.');

      // 섹션 구성
      const sections = [];
      const blocks = [];
      let secIdx = 0;
      let lastP = null;
      for (const b of out) {
        if (b.kind === 'sect') { sections.push(b.props); secIdx++; lastP = null; continue; }
        if (b.kind === 'break') { blocks.push({ kind: 'break', sec: secIdx, why: b.why }); lastP = null; continue; }
        b.sec = secIdx;
        if (b.kind === 'p') {
          if (lastP && lastP.contextual && b.contextual && lastP.styleId === b.styleId) { lastP.el.style.marginBottom = '0'; b.el.style.marginTop = '0'; }
          lastP = b;
        } else lastP = null;
        blocks.push(b);
      }
      sections.push(parseSect(finalSect));
      // 섹션 병합(연속 구역 + 같은 크기)
      const geomSame = (a, b) => Math.abs(a.pw - b.pw) < 1 && Math.abs(a.ph - b.ph) < 1 && Math.abs(a.ml - b.ml) < 1 && Math.abs(a.mr - b.mr) < 1 && Math.abs(a.mt - b.mt) < 1 && Math.abs(a.mb - b.mb) < 1;
      const remap = []; const merged = [];
      sections.forEach((s, i) => {
        if (i > 0 && s.type === 'continuous' && geomSame(merged[merged.length - 1], s)) { remap[i] = merged.length - 1; R.warn('contsec', '연속 구역 나누기는 같은 쪽 안에서 이어서 표시되며, 구역별 단 설정은 반영되지 않습니다.'); }
        else { remap[i] = merged.length; merged.push(s); }
        if (s.cols > 1) R.warn('cols', '다단(여러 단) 구역은 한 단으로 표시됩니다. 글의 순서는 유지됩니다.');
      });
      blocks.forEach((b) => { b.sec = remap[b.sec] !== undefined ? remap[b.sec] : merged.length - 1; });
      // 머리글/바닥글
      progress('머리글·바닥글 처리 중', 0.55);
      let prevH = {}, prevF = {};
      for (const s of merged) {
        s.hf = { hdr: {}, ftr: {} };
        for (const [kind, refs, prev, dest] of [['hdr', s.hdr, prevH, s.hf.hdr], ['ftr', s.ftr, prevF, s.hf.ftr]]) {
          for (const type of ['default', 'first']) {
            const rid = refs[type];
            if (rid) {
              const rel = docRels.get(rid);
              if (rel) {
                const part = await getPart(rel.target);
                const hx = await pkg.xml(rel.target).catch(() => null);
                if (hx) {
                  const box = el('div', 'dhf');
                  const lo = [];
                  R.renderBlockList(hx.documentElement, part, { inCell: false, maxH: 200 }, lo);
                  for (const b of lo) if (b.el) box.appendChild(b.el);
                  dest[type] = box; prev[type] = box; continue;
                }
              }
            }
            dest[type] = prev[type] || null;
          }
        }
      }
      R.checkCancel();

      // ----- 쪽 나누기 -----
      progress('쪽 나누는 중', 0.6);
      try { await document.fonts.ready; } catch (e) { /* ignore */ }
      const pages = [];
      const pageSizeOf = (s) => ({ pw: s.pw, ph: s.ph });
      for (let si = 0; si < merged.length; si++) {
        const s = merged[si];
        const bl = blocks.filter((b) => b.sec === si);
        // 머리글/바닥글 높이
        const cw = s.pw - s.ml - s.mr;
        const meas = el('div', 'dbody dmeasure');
        meas.style.cssText = 'position:relative;width:' + cw.toFixed(2) + 'px;';
        R.host.appendChild(meas);
        const hfH = (box) => { if (!box) return 0; const c = box.cloneNode(true); c.style.cssText = 'position:relative;width:' + cw + 'px;'; R.host.appendChild(c); const h = c.offsetHeight; c.remove(); return h; };
        const hh = Math.max(hfH(s.hf.hdr.default), hfH(s.hf.hdr.first));
        const fh = Math.max(hfH(s.hf.ftr.default), hfH(s.hf.ftr.first));
        s.effTop = Math.max(s.mt, hh ? s.hd + hh + 4 : 0);
        s.effBottom = Math.max(s.mb, fh ? s.fd + fh + 4 : 0);
        s.cw = cw; s.ch = Math.max(100, s.ph - s.effTop - s.effBottom);
        for (const b of bl) if (b.el) meas.appendChild(b.el);
        void meas.offsetHeight;
        const mr = meas.getBoundingClientRect();
        for (let bi = 0; bi < bl.length; bi++) {
          const b = bl[bi]; if (!b.el) continue;
          const r = b.el.getBoundingClientRect();
          b.top = r.top - mr.top; b.bottom = r.bottom - mr.top; b.height = r.height;
          const cs = getComputedStyle(b.el);
          b.mt = parseFloat(cs.marginTop) || 0; b.mb = parseFloat(cs.marginBottom) || 0;
          if (b.kind === 'table') {
            b.rows = Array.from(b.el.rows).map((tr) => { const rr = tr.getBoundingClientRect(); return { top: rr.top - mr.top, bottom: rr.bottom - mr.top, header: tr.dataset.header === '1' }; });
            const noSplit = new Array(b.rows.length + 1).fill(false);
            Array.from(b.el.rows).forEach((tr, ri) => { for (const td of tr.cells) { if (td.rowSpan > 1) for (let k = 1; k < td.rowSpan; k++) noSplit[ri + k] = true; } });
            b.noSplit = noSplit;
            let hr = 0; while (hr < b.rows.length && b.rows[hr].header) hr++;
            b.hdrRows = hr;
          }
          if (bi % 150 === 149) { R.checkCancel(); progress('쪽 나누는 중', 0.6 + 0.3 * (bi / bl.length)); await tick(); }
        }
        // 분할 계산
        const H = s.ch;
        let page = null; let pageTop = 0;
        const newPage = () => { page = { sec: si, items: [], first: !pages.some((p) => p.sec === si) }; pages.push(page); };
        newPage();
        const finish = () => {
          // keepNext: 마지막 항목이 제목류이면 다음 쪽으로
          const carry = [];
          while (page.items.length > 1) {
            const last = page.items[page.items.length - 1];
            if (last.whole && last.src.keepNext) carry.unshift(page.items.pop()); else break;
          }
          newPage();
          for (const it of carry) page.items.push(it);
          pageTop = carry.length ? carry[0].top : 0;
        };
        const getLines = (b) => {
          if (b.lines) return b.lines;
          const range = document.createRange(); range.selectNodeContents(b.el);
          const rects = Array.from(range.getClientRects()).filter((r) => r.width > 0 && r.height > 0).map((r) => ({ top: r.top - mr.top, bottom: r.bottom - mr.top })).sort((x, y) => x.top - y.top);
          const lines = [];
          for (const r of rects) {
            const l = lines[lines.length - 1];
            if (l && r.top < l.bottom - 1) { l.bottom = Math.max(l.bottom, r.bottom); l.top = Math.min(l.top, r.top); } else lines.push({ top: r.top, bottom: r.bottom });
          }
          b.lines = lines; return lines;
        };
        for (let bi = 0; bi < bl.length; bi++) {
          const b = bl[bi];
          if (b.kind === 'break') { if (b.why === 'pbb' && !page.items.length) continue; finish(); continue; }
          if (b.el && b.el.dataset && b.el.dataset.keepNext === '1') b.keepNext = true;
          if (!page.items.length) pageTop = b.top;
          if (b.bottom - pageTop <= H + 0.5) { page.items.push({ src: b, whole: true, top: b.top }); continue; }
          // 안 들어감
          if (b.kind === 'table' && b.rows.length > 1) {
            let start = 0;
            let guard = 0;
            while (start < b.rows.length && guard++ < 5000) {
              const hdrH = start > 0 && b.hdrRows ? (b.rows[b.hdrRows - 1].bottom - b.rows[0].top) : 0;
              const baseTop = start === 0 ? pageTop : b.rows[start].top - hdrH;
              if (!page.items.length) { pageTop = start === 0 ? b.top : b.rows[start].top - hdrH; }
              let end = -1;
              for (let e = b.rows.length; e > start; e--) {
                if (e < b.rows.length && b.noSplit[e]) continue;
                const used = start === 0 ? b.rows[e - 1].bottom - pageTop : hdrH + b.rows[e - 1].bottom - b.rows[start].top + (page.items.length ? 0 : 0);
                if (used <= H + 0.5) { end = e; break; }
              }
              void baseTop;
              if (end <= start) {
                if (page.items.length) { finish(); continue; }
                end = start + 1; while (end < b.rows.length && b.noSplit[end]) end++;
              }
              page.items.push({ src: b, table: true, r0: start, r1: end, top: b.rows[start].top, repeat: start > 0 ? b.hdrRows : 0 });
              start = end;
              if (start < b.rows.length) finish();
            }
            continue;
          }
          if (b.kind === 'p') {
            const lines = getLines(b);
            const L = lines.length;
            if (L >= 4 && b.el.dataset.keepLines !== '1') {
              const cut = (k) => (lines[k - 1].bottom + lines[k].top) / 2;
              let sl = 0; let guard = 0;
              while (guard++ < 2000) {
                const fragTop = sl === 0 ? b.top : cut(sl);
                if (!page.items.length) pageTop = fragTop;
                if (b.bottom - pageTop <= H + 0.5) { page.items.push({ src: b, frag: true, from: fragTop - b.top, to: b.height, first: sl === 0, last: true, top: fragTop }); break; }
                let k = -1;
                for (let kk = L - 1; kk > sl; kk--) {
                  if (cut(kk) - pageTop > H + 0.5) continue;
                  if (kk - sl < 2 || L - kk < 2) { if (page.items.length) continue; }
                  k = kk; break;
                }
                if (k <= sl) {
                  if (page.items.length) { finish(); continue; }
                  k = sl + 1 < L ? sl + 1 : -1;
                  if (k < 0) { page.items.push({ src: b, frag: true, from: fragTop - b.top, to: b.height, first: sl === 0, last: true, top: fragTop }); break; }
                }
                page.items.push({ src: b, frag: true, from: fragTop - b.top, to: cut(k) - b.top, first: sl === 0, last: false, top: fragTop });
                sl = k; finish();
              }
              continue;
            }
          }
          // 분할 불가: 다음 쪽으로
          if (page.items.length) { finish(); if (!page.items.length) pageTop = b.top; page.items.push({ src: b, whole: true, top: b.top }); }
          else page.items.push({ src: b, whole: true, top: b.top });
        }
        meas.remove();
        for (const b of bl) { if (b.el && b.el.parentNode) b.el.remove(); }
        R.checkCancel();
        await tick();
      }
      // 빈 쪽(끝) 제거 — 단, 문서 전체가 비어도 1쪽은 유지
      while (pages.length > 1 && !pages[pages.length - 1].items.length) pages.pop();
      progress('마무리 중', 0.95);

      // 글꼴 가용성 검사
      const missing = [];
      const cv = document.createElement('canvas').getContext('2d');
      const sample = 'mmmmmmmmmmlli한글WwAaBb123';
      const wOf = (f) => { cv.font = '72px ' + f; return cv.measureText(sample).width; };
      const generic = /^(serif|sans-serif|monospace|cursive|fantasy|system-ui)$/i;
      for (const f of R.usedFonts) {
        if (!f || generic.test(f)) continue;
        const a = wOf('"' + f + '",monospace') !== wOf('monospace');
        const b = wOf('"' + f + '",serif') !== wOf('serif');
        if (!a && !b) missing.push(f);
      }
      if (missing.length) R.warn('fonts', '이 컴퓨터에 없는 글꼴이 있어 대체 글꼴로 표시됩니다(' + missing.slice(0, 6).join(', ') + (missing.length > 6 ? ' 외 ' + (missing.length - 6) + '개' : '') + '). 줄 바꿈과 쪽 나눔이 원본 Word와 달라질 수 있습니다.');

      const origPages = (() => { if (!appXml) return null; const p = appXml.getElementsByTagName('Pages')[0]; return p ? num(p.textContent, null) : null; })();
      const title = (() => { if (!coreXml) return ''; const t = coreXml.getElementsByTagNameNS('http://purl.org/dc/elements/1.1/', 'title')[0]; return t ? t.textContent.trim() : ''; })();

      const doc = new DocxDocument(R, pkg, merged, pages, { origPages, title, missingFonts: missing });
      progress('완료', 1);
      return doc;
    } catch (e) {
      R.host.remove(); pkg.dispose();
      throw e;
    }
  }

  /* ---------- 결과 문서 ---------- */
  class DocxDocument {
    constructor(R, pkg, sections, pages, meta) {
      this.R = R; this.pkg = pkg; this.sections = sections; this.pages = pages; this.meta = meta;
      this.pageCount = pages.length;
      this.warnings = Array.from(R.warnings.values());
      this.stats = R.stats;
      this.origPages = meta.origPages; this.title = meta.title;
      const first = sections[pages[0] ? pages[0].sec : 0] || sections[0];
      this.pw = first.pw; this.ph = first.ph;
      R.host.remove();
    }
    size(i) { const s = this.sections[this.pages[i].sec]; return { w: s.pw, h: s.ph }; }
    /** i: 0부터. 자연 크기(px)의 .dpage 요소를 만든다. */
    buildPage(i) {
      const pg = this.pages[i]; const s = this.sections[pg.sec];
      const root = el('div', 'dpage');
      root.style.width = s.pw.toFixed(2) + 'px'; root.style.height = s.ph.toFixed(2) + 'px';
      const useFirst = s.titlePg && pg.first;
      const hdr = useFirst ? (s.hf.hdr.first || null) : s.hf.hdr.default;
      const ftr = useFirst ? (s.hf.ftr.first || null) : s.hf.ftr.default;
      if (hdr) { const h = hdr.cloneNode(true); h.style.cssText = 'position:absolute;left:' + s.ml + 'px;top:' + s.hd + 'px;width:' + s.cw + 'px;'; root.appendChild(h); }
      if (ftr) { const f = ftr.cloneNode(true); f.style.cssText = 'position:absolute;left:' + s.ml + 'px;bottom:' + s.fd + 'px;width:' + s.cw + 'px;'; root.appendChild(f); }
      const body = el('div', 'dbody');
      body.style.cssText = 'position:absolute;left:' + s.ml + 'px;top:' + s.effTop + 'px;width:' + s.cw + 'px;height:' + s.ch + 'px;overflow:hidden;';
      pg.items.forEach((it, idx) => {
        const b = it.src; let node;
        if (it.whole) {
          node = b.el.cloneNode(true);
          if (idx === 0) node.style.marginTop = '0';
        } else if (it.frag) {
          node = el('div', 'dfrag');
          node.style.cssText = 'overflow:hidden;position:relative;height:' + (it.to - it.from).toFixed(2) + 'px;margin-top:' + (it.first && idx > 0 ? b.mt : 0) + 'px;margin-bottom:' + (it.last ? b.mb : 0) + 'px;';
          const inner = b.el.cloneNode(true);
          inner.style.margin = '0'; inner.style.position = 'relative'; inner.style.top = (-it.from).toFixed(2) + 'px';
          node.appendChild(inner);
        } else if (it.table) {
          const t = b.el.cloneNode(false);
          const cg = b.el.querySelector('colgroup'); if (cg) t.appendChild(cg.cloneNode(true));
          const tb = el('tbody'); t.appendChild(tb);
          const rows = Array.from(b.el.rows);
          for (let k = 0; k < it.repeat; k++) tb.appendChild(rows[k].cloneNode(true));
          for (let k = it.r0; k < it.r1; k++) tb.appendChild(rows[k].cloneNode(true));
          node = t;
          if (idx === 0) node.style.marginTop = '0';
        }
        if (node) body.appendChild(node);
      });
      root.appendChild(body);
      const total = this.pageCount;
      for (const f of root.querySelectorAll('[data-fld]')) f.textContent = f.dataset.fld === 'NUMPAGES' ? String(total) : String(i + 1);
      return root;
    }
    dispose() { this.pkg.dispose(); this.pages = []; }
  }

  global.DocxRender = { load, DocxError };
})(window);
