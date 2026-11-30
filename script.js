/*!
 * 매거진 전자책 뷰어 — script.js
 * PDF(pdf.js) · DOCX(assets/docx-render.js) 를 책처럼 넘겨 읽는 순수 브라우저 앱.
 * 문서는 어디로도 전송·저장되지 않습니다. (저장되는 것은 읽던 쪽 번호와 소리 설정뿐)
 */
(function () {
  'use strict';

  /* =========================================================
   * 0. 공통 유틸
   * ======================================================= */
  const $ = (id) => document.getElementById(id);
  const clamp = (v, a, b) => Math.min(b, Math.max(a, v));
  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
  const mk = (cls, tag) => { const e = document.createElement(tag || 'div'); if (cls) e.className = cls; return e; };
  const px = (v) => (Math.round(v * 100) / 100) + 'px';
  const reducedMq = window.matchMedia ? window.matchMedia('(prefers-reduced-motion: reduce)') : { matches: false };
  const reduced = () => !!reducedMq.matches;
  const easeInOut = (u) => (u < 0.5 ? 4 * u * u * u : 1 - Math.pow(-2 * u + 2, 3) / 2);
  const easeOut = (u) => 1 - Math.pow(1 - u, 3);

  const LS = {
    get(k, d) { try { const v = localStorage.getItem(k); return v === null ? d : JSON.parse(v); } catch (e) { return d; } },
    set(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) { /* 저장소 사용 불가 */ } },
    del(k) { try { localStorage.removeItem(k); } catch (e) { /* noop */ } }
  };

  class UserError extends Error { constructor(msg, hint) { super(msg); this.hint = hint || ''; } }

  /* =========================================================
   * 1. 효과음 (Web Audio 로 합성 — 별도 음원 파일 없음)
   * ======================================================= */
  const Sound = (() => {
    let ctx = null, master = null;
    const bufs = { flip: [], open: null, close: null };
    let enabled = LS.get('ebook.snd.on', true);
    let volume = clamp(LS.get('ebook.snd.vol', 0.3), 0, 1);
    let flipSrc = null, flipGain = null, lastFlipAt = -1e9;
    const log = [];
    let seed = 1;
    const rnd = () => { seed = (seed * 16807) % 2147483647; return seed / 2147483647; };

    function makeBuf(dur, fn) {
      const n = Math.floor(dur * ctx.sampleRate);
      const b = ctx.createBuffer(1, n, ctx.sampleRate);
      const d = b.getChannelData(0);
      fn(d, ctx.sampleRate, n);
      let peak = 0; for (let i = 0; i < n; i++) peak = Math.max(peak, Math.abs(d[i]));
      const g = peak > 0 ? 0.85 / peak : 1;
      const fade = Math.floor(0.025 * ctx.sampleRate);
      for (let i = 0; i < n; i++) { d[i] *= g; if (i > n - fade) d[i] *= (n - i) / fade; }
      return b;
    }
    // "사락" — 위로 올라가는 밴드패스 잡음 + 바스락거리는 진폭 변조
    function genFlip(variant) {
      seed = 977 + variant * 131;
      const dur = 0.52 + variant * 0.04;
      return makeBuf(dur, (d, sr, n) => {
        let low = 0, band = 0, sm = 0.6, am = 0.6;
        for (let i = 0; i < n; i++) {
          const t = i / sr, u = t / dur;
          const att = Math.pow(Math.sin(Math.min(1, t / 0.045) * Math.PI / 2), 1.6);
          let env = att * Math.exp(-t * 5.0) + 0.38 * Math.exp(-Math.pow((t - dur * 0.6) / 0.055, 2));
          const fc = 1900 + 5200 * Math.pow(u, 0.85);
          const f = 2 * Math.sin(Math.PI * Math.min(fc, sr / 6) / sr);
          const x = rnd() * 2 - 1;
          const high = x - low - 0.5 * band;
          band += f * high; low += f * band;
          if (i % 150 === 0) am = 0.35 + 0.65 * rnd();
          sm += (am - sm) * 0.03;
          d[i] = band * env * sm;
        }
      });
    }
    // 커버 — 딸깍(걸쇠) + 묵직한 아크릴 울림 + 유리 같은 잔향. closing=true 면 끝에서 "툭" 닫힘.
    function genCover(closing) {
      seed = closing ? 4242 : 2424;
      const dur = closing ? 1.15 : 1.0;
      return makeBuf(dur, (d, sr, n) => {
        const tHit = closing ? 0.80 : 0.03;
        let ph = 0, low = 0, band = 0;
        for (let i = 0; i < n; i++) {
          const t = i / sr;
          const x = rnd() * 2 - 1;
          // 바람 소리(커버가 움직이는 구간)
          const w0 = closing ? 0.05 : 0.12, w1 = closing ? 0.78 : 0.80;
          const wu = clamp((t - w0) / (w1 - w0), 0, 1);
          const wenv = Math.pow(Math.sin(Math.PI * wu), 2) * 0.22;
          const fc = 500 + 900 * wu;
          const f = 2 * Math.sin(Math.PI * fc / sr);
          const high = x - low - 0.9 * band; band += f * high; low += f * band;
          let v = band * wenv;
          const tt = t - tHit;
          if (tt >= 0) {
            const fr = 78 + 95 * Math.exp(-tt * 26);
            ph += 2 * Math.PI * fr / sr;
            v += Math.sin(ph) * Math.exp(-tt * 15) * 0.95;                 // 둔탁한 울림
            v += x * Math.exp(-tt * 420) * 0.55;                           // 접촉 순간의 짧은 "탁"
            v += Math.sin(2 * Math.PI * 2310 * tt) * Math.exp(-tt * 16) * 0.13; // 아크릴 고음
            v += Math.sin(2 * Math.PI * 3480 * tt) * Math.exp(-tt * 22) * 0.07;
          }
          d[i] = v;
        }
      });
    }

    function ensure() {
      if (ctx) return ctx;
      const AC = window.AudioContext || window.webkitAudioContext;
      if (!AC) return null;
      try {
        ctx = new AC();
        master = ctx.createGain();
        master.gain.value = volume;
        master.connect(ctx.destination);
        for (let v = 0; v < 3; v++) bufs.flip.push(genFlip(v));
        bufs.open = genCover(false);
        bufs.close = genCover(true);
      } catch (e) { ctx = null; }
      return ctx;
    }
    return {
      log,
      get enabled() { return enabled; },
      get volume() { return volume; },
      /** 사용자의 첫 클릭·터치·키 입력 이후 호출 (브라우저 자동재생 정책) */
      unlock() {
        const c = ensure();
        if (c && c.state === 'suspended') c.resume().catch(() => {});
      },
      setEnabled(v) { enabled = !!v; LS.set('ebook.snd.on', enabled); if (!enabled && flipSrc) { try { flipSrc.stop(); } catch (e) { /* noop */ } flipSrc = null; } },
      setVolume(v) { volume = clamp(v, 0, 1); LS.set('ebook.snd.vol', volume); if (master) master.gain.setTargetAtTime(volume, ctx.currentTime, 0.015); },
      /** 책장 넘김 소리. 같은 순간 중복 호출은 무시하고, 겹치면 앞 소리를 짧게 줄여 끕니다. */
      flip(rate) {
        if (!enabled) return false;
        const now = performance.now();
        if (now - lastFlipAt < 110) return false;
        lastFlipAt = now;
        log.push({ name: 'flip', t: Math.round(now) });
        if (!ctx || ctx.state !== 'running') return false;
        if (flipSrc && flipGain) { try { flipGain.gain.setTargetAtTime(0, ctx.currentTime, 0.02); flipSrc.stop(ctx.currentTime + 0.1); } catch (e) { /* noop */ } }
        const src = ctx.createBufferSource();
        src.buffer = bufs.flip[Math.floor(Math.random() * bufs.flip.length)];
        src.playbackRate.value = clamp(rate || 1, 0.8, 1.35);
        const g = ctx.createGain(); g.gain.value = 1;
        src.connect(g); g.connect(master);
        src.onended = () => { if (flipSrc === src) { flipSrc = null; flipGain = null; } };
        src.start();
        flipSrc = src; flipGain = g;
        return true;
      },
      cover(opening) {
        if (!enabled) return false;
        log.push({ name: opening ? 'coverOpen' : 'coverClose', t: Math.round(performance.now()) });
        if (!ctx || ctx.state !== 'running') return false;
        const src = ctx.createBufferSource();
        src.buffer = opening ? bufs.open : bufs.close;
        src.connect(master);
        src.start();
        return true;
      }
    };
  })();

  /* =========================================================
   * 2. 작업 큐 (현재 쪽 우선, 미리보기는 나중)
   * ======================================================= */
  class Sched {
    constructor(n) { this.n = n; this.run = 0; this.q = []; this.seq = 0; }
    push(pri, fn) {
      return new Promise((res, rej) => { this.q.push({ pri, seq: this.seq++, fn, res, rej }); this.q.sort((a, b) => a.pri - b.pri || a.seq - b.seq); this.pump(); });
    }
    pump() {
      while (this.run < this.n && this.q.length) {
        const t = this.q.shift(); this.run++;
        Promise.resolve().then(t.fn).then(t.res, t.rej).finally(() => { this.run--; this.pump(); });
      }
    }
    clear() { const q = this.q; this.q = []; q.forEach((t) => t.rej(new Error('cancelled'))); }
  }

  /* =========================================================
   * 3. 문서 제공자 (PDF / DOCX)
   * ======================================================= */
  const dpr = () => Math.min(window.devicePixelRatio || 1, 2);

  /* ---- 단일 HTML 빌드용 내장 리소스 ---- */
  let embedP = null;
  function embeddedFiles() {
    const E = window.__EBOOK_EMBED__;
    if (!E) return Promise.resolve(null);
    if (embedP) return embedP;
    embedP = (async () => {
      const bin = Uint8Array.from(atob(E.data), (c) => c.charCodeAt(0));
      const ds = new Blob([bin]).stream().pipeThrough(new DecompressionStream('gzip'));
      const all = new Uint8Array(await new Response(ds).arrayBuffer());
      const hl = new DataView(all.buffer, all.byteOffset).getUint32(0, true);
      const head = JSON.parse(new TextDecoder().decode(all.subarray(4, 4 + hl)));
      const base = 4 + hl, files = new Map();
      for (const k of Object.keys(head)) files.set(k, all.subarray(base + head[k][0], base + head[k][0] + head[k][1]));
      return files;
    })();
    return embedP;
  }

  let pdfjsP = null;
  function loadPdfjs() {
    if (pdfjsP) return pdfjsP;
    pdfjsP = (async () => {
      let mod, workerUrl, files = null;
      try {
        files = await embeddedFiles();
        if (files) {
          const blobUrl = (name, type) => URL.createObjectURL(new Blob([files.get(name)], { type: type || 'text/javascript' }));
          mod = await import(blobUrl('lib/pdf.min.mjs'));
          workerUrl = blobUrl('lib/pdf.worker.min.mjs');
        } else {
          mod = await import('./assets/lib/pdf.min.mjs');
          workerUrl = new URL('assets/lib/pdf.worker.min.mjs', document.baseURI).href;
        }
        mod.GlobalWorkerOptions.workerSrc = workerUrl;
      } catch (e) {
        pdfjsP = null;
        throw new UserError('PDF 엔진(pdf.js)을 불러오지 못했습니다.',
          location.protocol === 'file:'
            ? '이 폴더 버전은 file:// 로 직접 열면 PDF 엔진이 차단됩니다. 단일 HTML 파일(ebook-viewer-single.html)을 열거나 간단한 로컬 서버로 실행해 주세요.'
            : '네트워크 또는 assets/lib 경로를 확인해 주세요.');
      }
      return { mod, files };
    })();
    return pdfjsP;
  }

  class PdfDoc {
    constructor(pdf, aspect) {
      this.type = 'pdf'; this.pdf = pdf; this.n = pdf.numPages; this.aspect = aspect;
      this.imgs = new Map();      // i -> {url, px, p, used}
      this.thumbs = new Map();    // i -> url
      this.sched = new Sched(2);
      this.onReady = null; this.dead = false;
    }
    makeFace(i, W, H) {
      const f = mk('face');
      const img = new Image();
      img.className = 'pimg'; img.alt = ''; img.draggable = false; img.decoding = 'async'; img.dataset.i = String(i);
      f.appendChild(img);
      const e = this.imgs.get(i);
      if (e && e.url) { img.src = e.url; e.used = performance.now(); } else f.classList.add('loading');
      return f;
    }
    /** 쪽 이미지를 (W×H CSS px, 품질 q) 이상으로 준비. 이미 충분하면 즉시 완료. */
    request(i, W, H, q, pri) {
      if (this.dead || i < 0 || i >= this.n) return Promise.resolve();
      const need = Math.ceil(W * q);
      const e = this.imgs.get(i);
      if (e && e.px >= need * 0.9) { e.used = performance.now(); return e.p || Promise.resolve(); }
      if (e && e.pending && e.pendingPx >= need * 0.9) return e.pending;
      const entry = e || { url: null, px: 0, used: performance.now() };
      this.imgs.set(i, entry);
      entry.pendingPx = need;
      entry.pending = this.sched.push(pri, () => this._render(i, W * q, H * q)).then((r) => {
        entry.pending = null;
        if (this.dead || !r) return;
        const old = entry.url;
        entry.url = r.url; entry.px = r.px; entry.used = performance.now(); entry.p = Promise.resolve();
        if (old) setTimeout(() => URL.revokeObjectURL(old), 2500);
        if (this.onReady) this.onReady(i, r.url);
      }).catch(() => { entry.pending = null; });
      return entry.pending;
    }
    async _render(i, pxW, pxH) {
      if (this.dead) return null;
      const page = await this.pdf.getPage(i + 1);
      const v1 = page.getViewport({ scale: 1 });
      let s = Math.min(pxW / v1.width, pxH / v1.height);
      const maxPix = 13e6;
      if (v1.width * v1.height * s * s > maxPix) s = Math.sqrt(maxPix / (v1.width * v1.height));
      const vp = page.getViewport({ scale: s });
      const cv = document.createElement('canvas');
      cv.width = Math.max(1, Math.ceil(vp.width)); cv.height = Math.max(1, Math.ceil(vp.height));
      const g = cv.getContext('2d', { alpha: false });
      g.fillStyle = '#fff'; g.fillRect(0, 0, cv.width, cv.height);
      await page.render({ canvas: cv, canvasContext: g, viewport: vp }).promise;
      const blob = await new Promise((res) => cv.toBlob(res, 'image/webp', 0.93));
      const out = { url: blob ? URL.createObjectURL(blob) : cv.toDataURL('image/png'), px: cv.width };
      cv.width = cv.height = 0;
      try { page.cleanup(); } catch (e) { /* noop */ }
      return out;
    }
    /** 메모리 관리: 보호 목록 밖의 오래된 쪽 이미지를 버린다. */
    trim(keep, max) {
      if (this.imgs.size <= max) return;
      const arr = [...this.imgs.entries()].filter(([i, e]) => !keep.has(i) && e.url && !e.pending).sort((a, b) => a[1].used - b[1].used);
      let over = this.imgs.size - max;
      for (const [i, e] of arr) { if (over-- <= 0) break; setTimeout(() => URL.revokeObjectURL(e.url), 2500); this.imgs.delete(i); }
    }
    async thumb(i, tw, th, pri) {
      if (this.thumbs.has(i)) return this._timg(this.thumbs.get(i));
      const r = await this.sched.push(pri, async () => {
        if (this.dead) return null;
        const page = await this.pdf.getPage(i + 1);
        const v1 = page.getViewport({ scale: 1 });
        const s = Math.min(tw * 1.6 / v1.width, th * 1.6 / v1.height);
        const vp = page.getViewport({ scale: s });
        const cv = document.createElement('canvas'); cv.width = Math.ceil(vp.width); cv.height = Math.ceil(vp.height);
        const g = cv.getContext('2d', { alpha: false }); g.fillStyle = '#fff'; g.fillRect(0, 0, cv.width, cv.height);
        await page.render({ canvas: cv, canvasContext: g, viewport: vp }).promise;
        const blob = await new Promise((res) => cv.toBlob(res, 'image/jpeg', 0.75));
        try { page.cleanup(); } catch (e) { /* noop */ }
        return blob ? URL.createObjectURL(blob) : cv.toDataURL('image/jpeg', 0.75);
      });
      if (!r) return null;
      this.thumbs.set(i, r);
      return this._timg(r);
    }
    _timg(url) { const im = new Image(); im.src = url; im.alt = ''; im.draggable = false; return im; }
    dispose() {
      this.dead = true; this.sched.clear();
      this.imgs.forEach((e) => e.url && URL.revokeObjectURL(e.url)); this.imgs.clear();
      this.thumbs.forEach((u) => URL.revokeObjectURL(u)); this.thumbs.clear();
      try { this.pdf.destroy(); } catch (e) { /* noop */ }
    }
  }

  class DocxDoc {
    constructor(d) {
      this.type = 'docx'; this.d = d; this.n = d.pageCount; this.aspect = d.pw / d.ph;
      this.onReady = null; this.dead = false;
    }
    makeFace(i, W, H) {
      const f = mk('face');
      let page;
      try { page = this.d.buildPage(i); } catch (e) { f.classList.add('blank'); return f; }
      const sz = this.d.size(i);
      const s = Math.min(W / sz.w, H / sz.h);
      const sc = mk('scaler');
      sc.style.width = px(sz.w); sc.style.height = px(sz.h);
      sc.style.left = px((W - sz.w * s) / 2); sc.style.top = px((H - sz.h * s) / 2);
      sc.style.transform = 'scale(' + s + ')';
      sc.appendChild(page); f.appendChild(sc);
      return f;
    }
    request() { return Promise.resolve(); }
    trim() { /* DOM 은 필요할 때 만들고 바로 버립니다 */ }
    async thumb(i, tw, th) { const f = this.makeFace(i, tw, th); f.style.width = px(tw); f.style.height = px(th); return f; }
    dispose() { this.dead = true; try { this.d.dispose(); } catch (e) { /* noop */ } }
  }

  /* ---- 파일 형식 판별 ---- */
  function sniff(buf, name) {
    const u = new Uint8Array(buf, 0, Math.min(buf.byteLength, 1024));
    const ext = (name.split('.').pop() || '').toLowerCase();
    let pdf = false;
    for (let i = 0; i + 4 < u.length; i++) if (u[i] === 0x25 && u[i + 1] === 0x50 && u[i + 2] === 0x44 && u[i + 3] === 0x46 && u[i + 4] === 0x2d) { pdf = true; break; }
    if (pdf) return 'pdf';
    if (u[0] === 0x50 && u[1] === 0x4b && (u[2] === 3 || u[2] === 5)) {
      if (ext === 'pdf') throw new UserError('PDF 파일이 아닙니다.', '확장자는 .pdf 이지만 내용은 ZIP 형식입니다. 파일이 바뀌었거나 손상되었을 수 있습니다.');
      return 'docx';
    }
    if (u[0] === 0xd0 && u[1] === 0xcf && u[2] === 0x11 && u[3] === 0xe0) {
      throw new UserError('구형 Word 문서(.doc)는 지원하지 않습니다.', 'Word에서 "다른 이름으로 저장"으로 .docx 또는 PDF로 저장한 뒤 다시 열어 주세요.');
    }
    if (ext === 'pdf') throw new UserError('PDF 파일을 열 수 없습니다.', '파일이 손상되었거나 PDF 형식이 아닙니다.');
    if (ext === 'docx') throw new UserError('DOCX 파일을 열 수 없습니다.', '파일이 손상되었거나 Word(.docx) 형식이 아닙니다.');
    throw new UserError('지원하지 않는 파일입니다.', 'PDF(.pdf)와 Word(.docx) 파일만 열 수 있습니다.');
  }

  async function fileKey(file, buf) {
    try {
      if (!(window.crypto && crypto.subtle)) throw new Error('nosubtle');
      const head = new Uint8Array(buf, 0, Math.min(buf.byteLength, 65536));
      const tail = new Uint8Array(buf, Math.max(0, buf.byteLength - 65536));
      const meta = new TextEncoder().encode(file.name + '|' + buf.byteLength + '|');
      const all = new Uint8Array(meta.length + head.length + tail.length);
      all.set(meta, 0); all.set(head, meta.length); all.set(tail, meta.length + head.length);
      const h = new Uint8Array(await crypto.subtle.digest('SHA-256', all));
      return Array.from(h.slice(0, 16)).map((b) => b.toString(16).padStart(2, '0')).join('');
    } catch (e) {
      let h = 2166136261; const s = file.name + '|' + buf.byteLength + '|' + file.lastModified;
      for (let i = 0; i < s.length; i++) { h ^= s.charCodeAt(i); h = Math.imul(h, 16777619); }
      return 'f' + (h >>> 0).toString(16);
    }
  }

  async function openPdf(buf, onProgress, shouldCancel) {
    onProgress('PDF 엔진 준비 중…', 0.1);
    const { mod, files } = await loadPdfjs();
    if (shouldCancel()) throw new UserError('cancelled');
    onProgress('PDF 해석 중…', 0.3);
    const base = new URL('assets/lib/', document.baseURI).href;
    const params = { data: new Uint8Array(buf.slice(0)), isEvalSupported: false, enableXfa: false };
    if (files) {
      params.useWorkerFetch = false;
      params.BinaryDataFactory = class {
        constructor() {}
        async fetch({ kind, filename }) {
          const dir = kind === 'cMapUrl' ? 'cmaps/' : kind === 'standardFontDataUrl' ? 'standard_fonts/' : 'wasm/';
          const d = files.get(dir + filename);
          if (!d) throw new Error('missing ' + filename);
          return d;
        }
      };
      params.cMapUrl = 'embedded:cmaps/'; params.standardFontDataUrl = 'embedded:standard_fonts/'; params.wasmUrl = 'embedded:wasm/';
    } else {
      params.cMapUrl = base + 'cmaps/'; params.cMapPacked = true;
      params.standardFontDataUrl = base + 'standard_fonts/'; params.wasmUrl = base + 'wasm/';
    }
    const task = mod.getDocument(params);
    task.onPassword = () => { task.destroy(); };
    let pdf;
    try { pdf = await task.promise; } catch (e) {
      const nm = (e && e.name) || '';
      if (nm === 'PasswordException') throw new UserError('암호로 보호된 PDF는 열 수 없습니다.', '암호를 해제한 PDF로 저장한 뒤 다시 열어 주세요.');
      if (shouldCancel()) throw new UserError('cancelled');
      if (nm === 'InvalidPDFException' || nm === 'FormatError' || /Invalid PDF|XRef|Missing PDF/i.test(String(e && e.message))) throw new UserError('PDF 파일이 손상되었거나 올바른 형식이 아닙니다.', '다른 프로그램에서 다시 저장한 PDF를 시도해 보세요.');
      throw new UserError('PDF를 여는 중 오류가 발생했습니다.', String((e && e.message) || e));
    }
    if (shouldCancel()) { try { pdf.destroy(); } catch (e) { /* noop */ } throw new UserError('cancelled'); }
    onProgress('첫 페이지 확인 중…', 0.7);
    const p1 = await pdf.getPage(1);
    const v = p1.getViewport({ scale: 1 });
    return new PdfDoc(pdf, v.width / v.height);
  }

  async function openDocx(buf, onProgress, shouldCancel) {
    if (!window.DocxRender) throw new UserError('DOCX 변환기를 불러오지 못했습니다.', 'assets/docx-render.js 경로를 확인해 주세요.');
    try {
      const d = await window.DocxRender.load(buf.slice(0), {
        onProgress: (m, f) => onProgress('DOCX 변환 중 · ' + m, 0.1 + 0.85 * f),
        shouldCancel
      });
      return new DocxDoc(d);
    } catch (e) {
      if (e && e.code === 'CANCELLED') throw new UserError('cancelled');
      if (e instanceof UserError) throw e;
      const map = {
        ZIP: ['DOCX 파일이 손상되었습니다.', 'ZIP 구조를 읽을 수 없습니다. 원본을 다시 저장하거나 PDF로 저장해 열어 보세요.'],
        NOT_DOCX: ['Word(.docx) 문서가 아닙니다.', '본문(word/document.xml)을 찾을 수 없습니다. 엑셀·파워포인트 등 다른 형식일 수 있습니다.'],
        XML: ['DOCX 본문을 해석할 수 없습니다.', '파일이 손상되었을 수 있습니다. Word에서 PDF로 저장해 열어 보세요.'],
        LIB: ['ZIP 라이브러리를 불러오지 못했습니다.', 'assets/lib/jszip.min.js 경로를 확인해 주세요.']
      };
      const m = e && map[e.code];
      if (m) throw new UserError(m[0], m[1]);
      throw new UserError('DOCX를 변환하는 중 오류가 발생했습니다.', '브라우저 변환이 어려운 문서입니다. Word에서 PDF로 저장한 뒤 PDF를 열어 주세요. (' + ((e && e.message) || e) + ')');
    }
  }

  /* =========================================================
   * 4. 상태
   * ======================================================= */
  const S = {
    doc: null, key: '', name: '', n: 0,
    loadSeq: 0, loading: false
  };
  const V = {
    mode: 'spread',     // 'spread'(두 쪽) | 'single'(한 쪽)
    W: 0, H: 0, BW: 0, spineX: 0,
    pos: 0,             // 펼침(spread) 번호 또는 쪽 인덱스(single)
    c: 0,               // 아크릴 커버 열림 진행 0(닫힘)~1(열림)
    open: false,
    busy: false, queued: null,
    leaf: null, raf: 0,
    zoom: 1, panX: 0, panY: 0,
    touched: false, endDismissed: false,
    fold: null
  };

  const el = {
    viewport: $('viewport'), zoomwrap: $('zoomwrap'), book: $('book'), bookShadow: $('bookShadow'),
    layPages: $('layPages'), layAcr: $('layAcr'), layLeaf: $('layLeaf'),
    slotL: $('slotL'), slotR: $('slotR'), shL: $('shL'), shR: $('shR'), crease: $('crease')
  };
  el.shL.classList.add('l'); el.shR.classList.add('r');

  const maxPos = () => (V.mode === 'spread' ? Math.floor(S.n / 2) : S.n - 1);
  /** 해당 위치에서 보이는 쪽: null=아무것도 없음, -1=장식용 빈 면, 숫자=문서 쪽 인덱스(0부터) */
  function pagesAt(pos) {
    if (V.mode === 'single') return { L: null, R: pos };
    if (pos === 0) return { L: null, R: 0 };
    const r = 2 * pos;
    return { L: 2 * pos - 1, R: r < S.n ? r : -1 };
  }
  const visibleIdx = (pos) => { const p = pagesAt(pos); return [p.L, p.R].filter((x) => x !== null && x >= 0); };
  const posForIdx = (i) => (V.mode === 'single' ? clamp(i, 0, S.n - 1) : Math.ceil(clamp(i, 0, S.n - 1) / 2));
  const lastVisible = () => { const v = visibleIdx(V.open ? V.pos : 0); return v.length ? Math.max.apply(null, v) : 0; };

  /* =========================================================
   * 5. 배치 · 쪽 얼굴(face) · 슬롯
   * ======================================================= */
  const q = () => dpr() * Math.max(1.3, V.zoom);

  function faceFor(idx) {
    if (idx === null || idx === undefined) return null;
    if (idx === -1) return mk('face blank');
    return S.doc.makeFace(idx, V.W, V.H);
  }
  function setSlot(slot, idx, part) {
    const cur = slot.querySelector(':scope > .' + part);
    const want = (idx === null || idx === undefined) ? '' : String(idx) + '@' + V.W + 'x' + V.H;
    if (cur && cur.dataset.k === want) return;
    if (cur) cur.remove();
    if (!want) return;
    const holder = mk(part);
    holder.dataset.k = want;
    holder.appendChild(faceFor(idx));
    if (part === 'under') slot.insertBefore(holder, slot.firstChild); else slot.appendChild(holder);
  }
  function placeSlots() {
    const { W, H, spineX } = V;
    el.slotR.style.cssText = `left:${px(spineX)};width:${px(W)};height:${px(H)};`;
    el.slotL.style.cssText = `left:${px(spineX - W)};width:${px(W)};height:${px(H)};`;
    el.slotL.style.display = V.mode === 'spread' ? '' : 'none';
  }
  function updateBookDecor() {
    const { W, H, spineX } = V;
    const both = V.mode === 'spread' && V.open && V.pos > 0;
    el.crease.style.left = px(spineX); el.crease.style.display = both ? '' : 'none';
    const left = both ? spineX - W : spineX, width = both ? 2 * W : W;
    el.bookShadow.style.left = px(left); el.bookShadow.style.width = px(width); el.bookShadow.style.right = 'auto'; el.bookShadow.style.height = px(H);
  }
  function renderSlots() {
    if (!S.doc) return;
    const p = V.open ? pagesAt(V.pos) : { L: null, R: 0 };
    setSlot(el.slotL, p.L, 'cur'); setSlot(el.slotR, p.R, 'cur');
    setSlot(el.slotL, null, 'under'); setSlot(el.slotR, null, 'under');
    el.slotL.querySelectorAll(':scope > .cur').forEach((n) => { n.style.clipPath = ''; n.style.filter = ''; });
    el.slotR.querySelectorAll(':scope > .cur').forEach((n) => { n.style.clipPath = ''; n.style.filter = ''; });
    updateBookDecor();
    el.layPages.querySelectorAll('.paper-stack-edge').forEach(n=>n.remove());
    const edge = (side, count) => { if (!count) return; const n=mk('paper-stack-edge'); const d=Math.min(8,Math.max(2,count/4)); n.style.cssText=`left:${px(side==='L'?V.spineX-V.W-d:V.spineX+V.W)};top:3px;width:${px(d)};height:${px(V.H-3)};`; el.layPages.prepend(n); };
    if(V.mode==='spread' && V.open && V.pos>0) edge('L',V.pos);
    edge('R',Math.max(0,S.n-V.pos-1));
    applyCoverVisual();
  }

  function layout() {
    if (!S.doc) return false;
    const vw = el.viewport.clientWidth, vh = el.viewport.clientHeight;
    if (vw < 50 || vh < 50) return false;
    const single = vw < 780;
    const padX = single ? 12 : 28, padY = single ? 14 : 26;
    const aw = vw - 2 * padX, ah = vh - 2 * padY;
    const a = S.doc.aspect || 0.707;
    let W = single ? Math.min(aw, ah * a) : Math.min(aw / 2, ah * a);
    W = Math.max(60, Math.floor(W));
    const H = Math.max(80, Math.floor(W / a));
    const oldMode = V.mode;
    V.mode = single ? 'single' : 'spread';
    V.W = W; V.H = H; V.BW = single ? W : 2 * W; V.spineX = single ? 0 : W;
    el.zoomwrap.style.cssText = `width:${px(V.BW)};height:${px(H)};margin-left:${px(-V.BW / 2)};margin-top:${px(-H / 2)};`;
    el.book.classList.toggle('single', single);
    [el.layPages, el.layAcr, el.layLeaf].forEach((l) => { l.style.perspective = l === el.layPages ? 'none' : Math.round(W * 3.2) + 'px'; });
    placeSlots();
    buildPlate();
    return oldMode;
  }

  /* =========================================================
   * 6. 아크릴 커버
   * ======================================================= */
  let plate = null;
  function buildPlate() {
    el.layAcr.textContent = '';
    const { W, H, spineX } = V;
    const Wp = W + 4, Hp = H + 8;
    plate = mk('plate');
    plate.style.cssText = `left:${px(spineX)};width:${px(Wp)};height:${px(Hp)};`;
    const f = mk('pf front'); f.appendChild(mk('shine'));
    const b = mk('pf back'); b.appendChild(mk('shine'));
    const er = mk('pe right'); er.style.left = px(Wp - 2); er.style.transform = 'rotateY(90deg)';
    const et = mk('pe top'); et.style.top = '-2px'; et.style.transform = 'rotateX(90deg)';
    const eb = mk('pe bot'); eb.style.top = px(Hp - 2); eb.style.transform = 'rotateX(90deg)';
    plate.append(f, b, er, et, eb);
    el.layAcr.appendChild(plate);
    plate._shines = plate.querySelectorAll('.shine');
  }
  const SHINE = 'linear-gradient(104deg, rgba(255,255,255,0) 34%, rgba(255,255,255,.62) 45%, rgba(255,255,255,.10) 53%, rgba(255,255,255,0) 62%)';
  function applyCoverVisual() {
    if (!plate) return;
    const c = V.c;
    plate.style.transform = `rotateY(${(-180 * c).toFixed(3)}deg)`;
    plate._shines.forEach((s, i) => { s.style.backgroundImage = SHINE; s.style.backgroundPosition = `${(i === 0 ? 100 - 100 * c : 100 * c).toFixed(1)}% 0`; });
    el.layAcr.style.zIndex = c < 0.5 ? '3' : '0';
    plate.style.visibility = (V.mode === 'single' && c >= 0.999) ? 'hidden' : 'visible';
    // 닫혀 있을 때 첫 페이지가 살짝 뿌옇게 비침 → 열리면 선명
    const blur = (1 - c) * 0.35;
    const fR = el.slotR.querySelector(':scope > .cur');
    if (fR && !V.fold) fR.style.filter = blur > 0.02 ? `blur(${blur.toFixed(2)}px) saturate(${(0.9 + 0.1 * c).toFixed(2)})` : '';
    el.book.style.transform = V.mode === 'spread' ? `translateX(${px(-V.W / 2 * (1 - c))})` : '';
    el.book.style.setProperty('--c', String(c));
    el.bookShadow.style.opacity = String(0.55 + 0.45 * c);
  }

  function tweenValue(from, to, ms, ease, fn) {
    return new Promise((res) => {
      if (reduced() || ms <= 0) { fn(to); res(); return; }
      const t0 = performance.now();
      const step = (now) => {
        const u = clamp((now - t0) / ms, 0, 1);
        fn(from + (to - from) * ease(u));
        if (u < 1) requestAnimationFrame(step); else res();
      };
      requestAnimationFrame(step);
    });
  }
  async function animateCover(opening) {
    hideFold(true);
    Sound.cover(opening);
    renderSlotsForCover();
    await tweenValue(V.c, opening ? 1 : 0, opening ? 1000 : 900, easeInOut, (v) => { V.c = v; applyCoverVisual(); });
    V.c = opening ? 1 : 0;
    V.open = opening;
    renderSlots();
    afterNav();
  }
  function renderSlotsForCover() { // 커버가 움직이는 동안에는 1쪽(표지)만 오른쪽에 둔다
    setSlot(el.slotL, null, 'cur'); setSlot(el.slotR, 0, 'cur');
  }

  /* =========================================================
   * 7. 책장 넘김 (여러 장의 얇은 세로 띠를 이어 붙여 휘어지게 하는 3D 변형)
   *    ※ 물리 기반 종이 시뮬레이션이 아닙니다.
   * ======================================================= */
  const K = 24, BEND = 0.95, LX = -0.42, LZ = 0.91;

  class Leaf {
    constructor(frontIdx, backIdx, dir) {
      const { W, H, spineX } = V;
      this.dir = dir; this.t = dir > 0 ? 0 : 1; this.target = this.t; this.dy = 0; this.dyTarget = 0; this.mode = 'idle';
      this.sw = W / K;
      this.root = mk('leaf3d');
      this.root.style.cssText = `left:${px(spineX)};width:${px(W)};height:${px(H)};`;
      const frontProto = faceFor(frontIdx) || mk('face blank');
      const backProto = faceFor(backIdx === null ? -1 : backIdx) || mk('face blank');
      this.strips = []; this.fShade = []; this.bShade = [];
      let parent = this.root;
      for (let i = 0; i < K; i++) {
        const st = mk('strip');
        st.style.width = px(this.sw); st.style.left = '0px';
        const wExtra = i < K - 1 ? 0.55 : 0;
        const ff = mk('sface front'); ff.style.width = px(this.sw + wExtra);
        const fc = frontProto.cloneNode(true); fc.className += ' pgclone'; fc.style.cssText = `position:absolute;top:0;left:${px(-i * this.sw)};width:${px(W)};height:${px(H)};`;
        const fs = mk('sh'); ff.append(fc, fs);
        const bf = mk('sface back'); bf.style.width = px(this.sw + wExtra);
        const bc = backProto.cloneNode(true); bc.className += ' pgclone'; bc.style.cssText = `position:absolute;top:0;left:${px(-(W - (i + 1) * this.sw))};width:${px(W)};height:${px(H)};`;
        const bs = mk('sh'); bf.append(bc, bs);
        st.append(ff, bf);
        this.root.appendChild(st);
        this.strips.push(st); this.fShade.push(fs); this.bShade.push(bs);
      }
      el.layLeaf.appendChild(this.root);
      this.apply(this.t);
    }
    apply(t) {
      const { sw } = this; const W = V.W;
      const phi = -t * Math.PI;
      const B = BEND * Math.pow(Math.max(0, Math.sin(Math.PI * t)), 0.9);
      let x = 0, z = 0, y = 0, prevE = 0;
      for (let i = 0; i < K; i++) {
        const e = B * Math.pow(i / (K - 1), 2);
        const th = phi - e;
        const slope = this.dy / W * (2*i+1)/K;
        const c0 = Math.cos(th), s0 = Math.sin(th);
        this.strips[i].style.transform = `matrix3d(${c0},${slope},${-s0},0,0,1,0,0,${s0},0,${c0},0,${x},${y},${z},1)`;
        y += sw * slope; z -= sw * s0;
        const s = Math.sin(th), c = Math.cos(th);
        const lam = (s * LX + c * LZ) / LZ;        // 앞면 기준 상대 밝기 (평평할 때 1)
        const curv = Math.abs(e - prevE) * 2.4; prevE = e;
        if (c >= 0) shade(this.fShade[i], lam, curv); else shade(this.bShade[i], -lam, curv);
        x += sw * c;
      }
      this.edgeX = x;
      // 아래 페이지에 드리우는 그림자
      const sin = Math.sin(Math.PI * t);
      const a = Math.pow(Math.max(0, sin), 0.7);
      const reach = 0.34 * W * a + 6;
      const R = el.shR, Lh = el.shL;
      const xs = clamp(x, 0, W);
      const rw = clamp(Math.min(reach, W - xs), 0, W);
      R.style.left = px(V.spineX + xs); R.style.width = px(rw); R.style.opacity = x < W - 1 ? (0.95 * a).toFixed(3) : '0';
      if (V.mode === 'spread' && x < 0) {
        const xe = Math.max(x, -W);
        const lw = clamp(Math.min(reach, W + xe), 0, W);
        Lh.style.left = px(V.spineX + xe - lw); Lh.style.width = px(lw); Lh.style.opacity = (0.95 * a).toFixed(3);
      } else Lh.style.opacity = '0';
    }
    dispose() { this.root.remove(); el.shR.style.opacity = '0'; el.shL.style.opacity = '0'; }
  }
  function shade(node, r, curv) {
    const d = clamp(1 - r, 0, 1) * 0.32 + curv * 0.55;
    if (d > 0.012) node.style.backgroundColor = `rgba(0,0,0,${Math.min(d, 0.38).toFixed(3)})`;
    else { const b = clamp(r - 1, 0, 0.2) * 2.6; node.style.backgroundColor = b > 0.01 ? `rgba(255,255,255,${b.toFixed(3)})` : 'transparent'; }
  }

  /** 종이 이미지가 준비될 때까지 잠깐(최대 ms) 기다린다 */
  async function readyPages(idxs, ms) {
    if (!S.doc || S.doc.type !== 'pdf') return;
    const ps = idxs.filter((i) => i !== null && i >= 0).map((i) => S.doc.request(i, V.W, V.H, q(), 0));
    await Promise.race([Promise.all(ps), sleep(ms)]);
  }

  /** from → to(인접하거나 먼 위치) 로 넘기는 종이를 만들고 밑면을 준비한다 */
  function buildLeaf(dir, from, to) {
    hideFold(true);
    const A = pagesAt(from), B = pagesAt(to);
    let front, back;
    if (V.mode === 'spread') {
      if (dir > 0) { front = A.R; back = B.L; setSlot(el.slotR, B.R, 'cur'); }
      else { front = B.R; back = A.L; setSlot(el.slotL, B.L, 'cur'); }
    } else if (dir > 0) { front = A.R; back = -1; setSlot(el.slotR, B.R, 'cur'); }
    else { front = B.R; back = -1; }
    const leaf = new Leaf(front, back, dir);
    leaf.from = from; leaf.to = to;
    V.leaf = leaf;
    return leaf;
  }
  function startLoop() { if (!V.raf) V.raf = requestAnimationFrame(tick); }
  function tick(now) {
    V.raf = 0;
    const L = V.leaf; if (!L) return;
    if (L.mode === 'follow') {
      L.t += (L.target - L.t) * 0.82;
      L.dy += (L.dyTarget - L.dy) * 0.82;
      if (Math.abs(L.target - L.t) < 0.0006) L.t = L.target;
      L.apply(L.t);
    } else if (L.mode === 'tween') {
      const u = clamp((now - L.t0) / L.dur, 0, 1);
      L.t = L.tf + (L.tt - L.tf) * L.ease(u);
      L.dy = (L.dyFrom || 0) * (1 - L.ease(u));
      L.apply(L.t);
      if (u >= 1) { L.mode = 'idle'; const d = L.done; L.done = null; if (d) d(); }
    }
    if (V.leaf) V.raf = requestAnimationFrame(tick);
  }
  function tweenLeaf(L, to, ms, ease) {
    return new Promise((res) => {
      if (reduced()) { L.t = to; L.apply(to); res(); return; }
      L.dyFrom = L.dy; L.mode = 'tween'; L.tf = L.t; L.tt = to; L.dur = Math.max(1, ms); L.t0 = performance.now(); L.ease = ease; L.done = res;
      startLoop();
    });
  }
  function endLeaf(commit) {
    const L = V.leaf; if (!L) return;
    if (commit) V.pos = L.to;
    renderSlots();
    L.dispose();
    V.leaf = null;
    if (commit) { V.touched = true; saveProgress(); }
  }

  /** 한 번의 넘김(버튼·키·모서리 클릭·번호 이동 공통). 먼 쪽도 중간 쪽을 넘기지 않고 한 장만 넘긴다. */
  async function flipJump(target) {
    const from = V.pos; if (target === from) return;
    const dir = target > from ? 1 : -1;
    V.busy = true; hideEnd();
    try {
      await readyPages([...visibleIdx(target), ...visibleIdx(from)], 900);
      if (reduced()) { V.pos = target; V.touched = true; renderSlots(); saveProgress(); return; }
      const leaf = buildLeaf(dir, from, target);
      const dur = 890;
      Sound.flip(0.52 / (dur / 1000));
      await tweenLeaf(leaf, dir > 0 ? 1 : 0, dur, easeInOut);
      endLeaf(true);
    } finally { V.busy = false; afterNav(); drain(); }
  }

  /* =========================================================
   * 8. 이동(내비게이션)
   * ======================================================= */
  function drain() {
    if (V.busy || !V.queued) return;
    const qd = V.queued; V.queued = null;
    if (qd.kind === 'pos') navigate(qd.pos); else if (qd.kind === 'close') closeToCover(); else if (qd.kind === 'open') openCover();
  }
  async function openCover() {
    if (V.busy || !S.doc) { if (V.busy) V.queued = { kind: 'open' }; return; }
    if (V.open) return;
    V.busy = true;
    try { await animateCover(true); } finally { V.busy = false; afterNav(); drain(); }
  }
  async function navigate(pos, opt) {
    if (!S.doc) return;
    pos = clamp(pos, 0, maxPos());
    if (V.busy) { V.queued = { kind: 'pos', pos }; return; }
    opt = opt || {};
    if (opt.instant) {
      hideFold(true); V.open = true; V.c = 1; V.pos = pos; V.touched = true;
      await readyPages(visibleIdx(pos), 600);
      renderSlots(); applyCoverVisual(); afterNav(); saveProgress();
      return;
    }
    if (!V.open) {
      V.busy = true;
      try {
        V.pos = 0; await animateCover(true);
      } finally { V.busy = false; }
      if (pos !== 0) { await flipJump(pos); } else { afterNav(); drain(); }
      return;
    }
    if (pos === V.pos) { afterNav(); return; }
    await flipJump(pos);
  }
  async function closeToCover() {
    if (!S.doc) return;
    if (V.busy) { V.queued = { kind: 'close' }; return; }
    hideEnd();
    if (!V.open) { V.pos = 0; afterNav(); return; }
    if (V.pos !== 0) await flipJump(0);
    V.busy = true;
    try { await animateCover(false); V.pos = 0; V.touched = true; saveProgress(); } finally { V.busy = false; afterNav(); drain(); }
  }
  function step(d) {
    if (!S.doc) return;
    if (d > 0) {
      if (!V.open) { openCover(); return; }
      if (V.pos >= maxPos()) { if (!V.busy) showEnd(true); return; }
      navigate((V.queued && V.queued.kind === 'pos' ? V.queued.pos : V.pos) + 1);
    } else {
      if (!V.open || V.pos <= 0) return;
      navigate((V.queued && V.queued.kind === 'pos' ? V.queued.pos : V.pos) - 1);
    }
  }
  const pageToPos = (n1) => posForIdx(n1 - 1);

  /* =========================================================
   * 9. 포인터: 모서리 들림 · 드래그 · 클릭 · 확대 이동
   * ======================================================= */
  const P = { id: null, down: false, x0: 0, y0: 0, x: 0, y: 0, mode: null, dir: 0, d: 0, sx: 0, hist: [], pointers: new Map(), pinch0: 0, z0: 1, ptype: 'mouse' };

  function bookLocal(cx, cy) {
    const r = el.book.getBoundingClientRect();
    const k = r.width / V.BW || 1;
    return { x: (cx - r.left) / k, y: (cy - r.top) / k };
  }
  function cornerAt(lx, ly) {
    // 반환: {side:'r'|'l', vert:'t'|'b', dir:+1|-1}
    const { W, H, spineX } = V;
    const zx = Math.max(54, W * 0.22), zy = Math.max(54, H * 0.2);
    const vert = ly < zy ? 't' : (ly > H - zy ? 'b' : null);
    if (!vert) return null;
    const rx = lx - spineX;          // 오른쪽 쪽 기준 x
    if (rx >= W - zx && rx <= W + 12) return { side: 'r', vert, dir: 1 };
    if (V.mode === 'spread' && rx <= -(W - zx) && rx >= -W - 12) return { side: 'l', vert, dir: -1 };
    return null;
  }
  function canFlip(dir) {
    if (!S.doc || V.busy) return false;
    if (!V.open) return dir > 0;
    return dir > 0 ? V.pos < maxPos() : V.pos > 0;
  }

  /* 모서리 들림: 종이 끝이 살짝 접혀 올라오는 CSS 효과(실제 종이 말림 아님) */
  function hideFold(immediate) {
    const f = V.fold; if (!f) return;
    V.fold = null;
    f.node.remove();
    const slot = f.side === 'r' ? el.slotR : el.slotL;
    const cur = slot.querySelector(':scope > .cur');
    if (cur) { cur.style.filter = ''; const fc = cur.firstElementChild; if (fc) fc.style.clipPath = ''; }
    setSlot(slot, null, 'under');
    el.viewport.classList.remove('can-flip-r', 'can-flip-l');
    applyCoverVisual();
  }
  function clipFor(side, vert, s) {
    const S_ = s + 'px';
    if (side === 'r' && vert === 'b') return `polygon(0 0,100% 0,100% calc(100% - ${S_}),calc(100% - ${S_}) 100%,0 100%)`;
    if (side === 'r' && vert === 't') return `polygon(0 0,calc(100% - ${S_}) 0,100% ${S_},100% 100%,0 100%)`;
    if (side === 'l' && vert === 'b') return `polygon(0 0,100% 0,100% 100%,${S_} 100%,0 calc(100% - ${S_}))`;
    return `polygon(${S_} 0,100% 0,100% 100%,0 100%,0 ${S_})`;
  }
  function showFold(c, lx, ly) {
    if (!c || !canFlip(c.dir) || !V.open) { hideFold(); return; }
    const slot = c.side === 'r' ? el.slotR : el.slotL;
    const maxS = clamp(V.W * 0.09, 26, 52);
    // 모서리에 가까울수록 크게
    const rx = lx - V.spineX;
    const ex = c.side === 'r' ? (V.W - rx) : (rx + V.W);
    const ey = c.vert === 'b' ? (V.H - ly) : ly;
    const zx = Math.max(54, V.W * 0.22), zy = Math.max(54, V.H * 0.2);
    const prox = clamp(1 - Math.max(ex / zx, ey / zy), 0, 1);
    const s = Math.round(10 + (maxS - 10) * Math.pow(prox, 0.6));
    if (!V.fold || V.fold.side !== c.side || V.fold.vert !== c.vert) {
      hideFold();
      const to = V.pos + c.dir;
      const under = pagesAt(to);
      setSlot(slot, c.side === 'r' ? under.R : under.L, 'under');
      const node = mk('fold ' + c.side + '-' + c.vert);
      node.appendChild(mk('', 'i'));
      node.style[c.side === 'r' ? 'right' : 'left'] = '0'; node.style[c.vert === 'b' ? 'bottom' : 'top'] = '0';
      slot.appendChild(node);
      V.fold = { side: c.side, vert: c.vert, node, s: 0 };
      el.viewport.classList.add(c.side === 'r' ? 'can-flip-r' : 'can-flip-l');
    }
    const f = V.fold;
    f.s += (s - f.s) * 0.5; const sz = Math.max(4, Math.round(f.s));
    f.node.style.width = f.node.style.height = sz + 'px';
    const cur = slot.querySelector(':scope > .cur');
    if (cur) { cur.style.filter = 'drop-shadow(1px 2px 3px rgba(0,0,0,.28))'; const fc = cur.firstElementChild; if (fc) fc.style.clipPath = clipFor(c.side, c.vert, sz); }
  }

  function onHover(e) {
    if (P.down || e.pointerType !== 'mouse' || V.zoom > 1.02 || V.busy || V.leaf || reduced() || !S.doc) { if (!P.down && V.fold && (V.busy || V.leaf)) hideFold(); return; }
    const l = bookLocal(e.clientX, e.clientY);
    if (!V.open) { el.viewport.classList.add('can-flip-r'); return; }
    const c = cornerAt(l.x, l.y);
    if (c) showFold(c, l.x, l.y); else hideFold();
  }

  function leafTFromPointer(x) {
    const L = V.leaf; if (!L) return 0;
    const l = bookLocal(x, P.y);
    const e = l.x - V.spineX;
    if (V.mode === 'single' && L.dir < 0) {
      return clamp(0.62 - (x - P.x0) * 0.62 / (V.W * 0.75), 0, 1);
    }
    const desired = clamp((L.dir > 0 ? V.W : -V.W) + (l.x - bookLocal(P.x0,P.y0).x), -V.W, V.W);
    // Invert the curved leaf's projected horizontal edge position.
    let best = 0, err = Infinity;
    for(let j=0;j<=160;j++) {
      const t=j/160, B=BEND*Math.pow(Math.max(0,Math.sin(Math.PI*t)),.9);
      let edge=0; for(let i=0;i<K;i++) edge+=V.W/K*Math.cos(-t*Math.PI-B*Math.pow(i/(K-1),2));
      const d=Math.abs(edge-desired); if(d<err){err=d;best=t;}
    }
    return best;
  }
  function beginDrag(dir) {
    const to = clamp(V.pos + dir, 0, maxPos());
    if (to === V.pos) return false;
    readyPagesSync([...visibleIdx(to), ...visibleIdx(V.pos)]);
    const leaf = buildLeaf(dir, V.pos, to);
    leaf.mode = 'follow'; P.dir = dir;
    const l0 = bookLocal(P.x0, P.y0);
    const e0 = l0.x - V.spineX;
    P.d = Math.max(Math.abs(e0), V.W * 0.3);
    if (V.mode === 'single' && dir < 0) leaf.target = 0.62;
    V.busy = true; hideEnd(); startLoop();
    P.hist = [];
    return true;
  }
  function readyPagesSync(idxs) { if (S.doc && S.doc.type === 'pdf') idxs.forEach((i) => { if (i !== null && i >= 0) S.doc.request(i, V.W, V.H, q(), 0); }); }

  function onDown(e) {
    if (!S.doc || modalOpen()) return;
    if (e.pointerType === 'mouse' && e.button !== 0) return;
    Sound.unlock();
    P.pointers.set(e.pointerId, { x: e.clientX, y: e.clientY });
    try { el.viewport.setPointerCapture(e.pointerId); } catch (er) { /* noop */ }
    if (P.pointers.size === 2) {
      const [a, b] = [...P.pointers.values()];
      P.mode = 'pinch'; P.pinch0 = Math.hypot(a.x - b.x, a.y - b.y); P.z0 = V.zoom;
      if (V.leaf && V.leaf.mode === 'follow') finishDrag(false);
      return;
    }
    if (P.down) return;
    P.down = true; P.id = e.pointerId; P.ptype = e.pointerType;
    P.x0 = P.x = e.clientX; P.y0 = P.y = e.clientY; P.mode = null; P.dir = 0; P.panX0 = V.panX; P.panY0 = V.panY;
    hideFold();
  }
  function onMove(e) {
    if (P.pointers.has(e.pointerId)) P.pointers.set(e.pointerId, { x: e.clientX, y: e.clientY });
    if (P.mode === 'pinch' && P.pointers.size >= 2) {
      const [a, b] = [...P.pointers.values()];
      const dist = Math.hypot(a.x - b.x, a.y - b.y);
      if (P.pinch0 > 0) setZoom(P.z0 * dist / P.pinch0, null, true);
      return;
    }
    if (!P.down || e.pointerId !== P.id) { onHover(e); return; }
    P.x = e.clientX; P.y = e.clientY;
    const dx = P.x - P.x0, dy = P.y - P.y0;
    if (!P.mode) {
      if (Math.hypot(dx, dy) < 3) return;
      if (V.zoom > 1.02) { P.mode = 'pan'; el.viewport.classList.add('panning'); }
      else if (!V.open) { P.mode = 'cover'; }
      else if (V.busy || reduced()) { P.mode = 'none'; }
      else {
        let dir = 0;
        if (P.ptype === 'mouse') {
          const l = bookLocal(P.x0, P.y0);
          if (V.mode === 'spread') dir = (l.x >= V.spineX) ? 1 : -1; else dir = dx < 0 ? 1 : -1;
          if ((dir > 0 && dx > 0) || (dir < 0 && dx < 0)) { P.mode = 'none'; return; }   // 반대 방향으로 끌면 무시
        } else {
          if (Math.abs(dx) < Math.abs(dy) * 0.8) { P.mode = 'none'; return; }
          dir = dx < 0 ? 1 : -1;
        }
        if (!canFlip(dir)) { P.mode = 'none'; if (dir > 0 && V.pos >= maxPos()) showEnd(true); return; }
        if (beginDrag(dir)) P.mode = 'drag'; else P.mode = 'none';
      }
    }
    if (P.mode === 'pan') { V.panX = P.panX0 + dx; V.panY = P.panY0 + dy; applyZoom(); }
    else if (P.mode === 'drag' && V.leaf) {
      const t = leafTFromPointer(P.x);
      V.leaf.target = t;
      V.leaf.dyTarget = clamp(dy / V.zoom, -V.H * .28, V.H * .28);
      const now = performance.now(); P.hist.push([now, t]); while (P.hist.length > 2 && now - P.hist[0][0] > 120) P.hist.shift();
    }
  }
  function onUp(e) {
    P.pointers.delete(e.pointerId);
    try { el.viewport.releasePointerCapture(e.pointerId); } catch (er) { /* noop */ }
    if (P.mode === 'pinch') { if (P.pointers.size < 2) { P.mode = 'none'; P.down = P.pointers.size === 1; } return; }
    if (!P.down || e.pointerId !== P.id) return;
    P.down = false;
    el.viewport.classList.remove('panning');
    const mode = P.mode; P.mode = null;
    if (e.type === 'pointercancel') { if (mode === 'drag') finishDrag(false); return; }
    if (mode === 'drag') {
      const L = V.leaf; if (!L) return;
      let vel = 0; if (P.hist.length > 1) { const a = P.hist[0], b = P.hist[P.hist.length - 1]; vel = (b[1] - a[1]) / Math.max(1, b[0] - a[0]); }
      if (P.hist.length && performance.now()-P.hist[P.hist.length-1][0]>120) vel=0;
      const prog = L.dir > 0 ? L.target : 1 - L.target;            // 0(제자리) ~ 1(완전히 넘김)
      const flingFwd = (L.dir > 0 ? vel : -vel) > 0.0016;
      const flingBack = (L.dir > 0 ? vel : -vel) < -0.0016;
      const commit = flingFwd || (!flingBack && prog > 0.5);
      finishDrag(commit);
    } else if (mode === null) {
      onClick(e);
    } else if (mode === 'cover') {
      if (P.x - P.x0 < 0 || true) openCover();
    }
  }
  function onClick(e) {
    if (!S.doc || modalOpen()) return;
    if (!V.open) { openCover(); return; }
    if (V.zoom > 1.02) return;
    const l = bookLocal(e.clientX, e.clientY);
    const c = cornerAt(l.x, l.y);
    if (c) { if (c.dir > 0 && V.pos >= maxPos()) { showEnd(true); return; } if (canFlip(c.dir)) step(c.dir); else if (V.busy) step(c.dir); return; }
    if (V.mode === 'single') {          // 한 쪽 보기: 좌우 가장자리 탭으로도 넘김
      const rx = l.x / V.W;
      if (rx > 0.78) step(1); else if (rx < 0.22) step(-1);
    }
  }
  async function finishDrag(commit) {
    const L = V.leaf; if (!L) return;
    L.mode = 'idle';
    const goal = commit ? (L.dir > 0 ? 1 : 0) : (L.dir > 0 ? 0 : 1);
    const remain = Math.abs(goal - L.t);
    const dur = commit ? 130 + remain * 640 : 110 + remain * 520;
    if (commit) Sound.flip(0.52 / (dur / 1000 + 0.12));
    await tweenLeaf(L, goal, dur, commit ? easeOut : easeInOut);
    endLeaf(commit);
    V.busy = false; afterNav(); drain();
  }

  /* =========================================================
   * 10. 확대·축소 (확대 중에는 드래그 = 문서 이동, 넘김은 버튼·키)
   * ======================================================= */
  function clampPan() {
    const vw = el.viewport.clientWidth, vh = el.viewport.clientHeight;
    const bw = (V.mode === 'spread' && !V.open ? V.W : V.BW) * V.zoom, bh = V.H * V.zoom;
    const lx = Math.max(0, (bw - vw) / 2) + 30, ly = Math.max(0, (bh - vh) / 2) + 30;
    V.panX = clamp(V.panX, -lx, lx); V.panY = clamp(V.panY, -ly, ly);
    if (V.zoom <= 1.001) { V.panX = 0; V.panY = 0; }
  }
  let zoomTimer = 0;
  function applyZoom() {
    clampPan();
    el.zoomwrap.style.transform = `translate(${px(V.panX)},${px(V.panY)}) scale(${V.zoom.toFixed(4)})`;
    el.viewport.classList.toggle('zoomed', V.zoom > 1.02);
    $('zoomVal').textContent = Math.round(V.zoom * 100) + '%';
    $('btnZoomOut').disabled = V.zoom <= 1.001;
    $('btnZoomIn').disabled = V.zoom >= 3.999;
  }
  function setZoom(z, anchor, quiet) {
    z = clamp(z, 1, 4);
    if (Math.abs(z - V.zoom) < 1e-4 && !anchor) return;
    const r = el.viewport.getBoundingClientRect();
    const ax = anchor ? anchor.x - r.left - r.width / 2 : 0, ay = anchor ? anchor.y - r.top - r.height / 2 : 0;
    const k = z / V.zoom;
    V.panX = ax - (ax - V.panX) * k; V.panY = ay - (ay - V.panY) * k;
    V.zoom = z;
    hideFold();
    applyZoom();
    clearTimeout(zoomTimer);
    zoomTimer = setTimeout(() => { prefetch(); }, 220);   // 확대 후 선명한 해상도로 다시 그림
  }

  /* =========================================================
   * 11. 미리 읽기 · 갱신
   * ======================================================= */
  function prefetch() {
    if (!S.doc || !V.W) return;
    const keep = new Set();
    const cur = V.open ? V.pos : 0;
    const idxs = [];
    for (let d = 0; d <= 3; d++) for (const p of d === 0 ? [cur] : [cur + d, cur - d]) {
      if (p < 0 || p > maxPos()) continue;
      for (const i of visibleIdx(p)) { idxs.push([i, d]); keep.add(i); }
    }
    idxs.forEach(([i, d]) => S.doc.request(i, V.W, V.H, q(), d * 2 + 1));
    S.doc.trim(keep, 18);
  }
  function pageReady(i, url) {
    el.book.querySelectorAll('img.pimg[data-i="' + i + '"]').forEach((im) => { im.src = url; if (im.parentNode) im.parentNode.classList.remove('loading'); });
  }

  /* =========================================================
   * 12. UI: 라벨 · 버튼 · 진행률 · 미리보기 목록
   * ======================================================= */
  function labelText() {
    const n = S.n;
    if (!V.open) return `1 / ${n}`;
    const p = pagesAt(V.pos);
    if (V.mode === 'single') return `${V.pos + 1} / ${n}`;
    if (V.pos === 0) return `1 / ${n}`;
    if (p.R >= 0 && p.R !== null) return `${p.L + 1}–${p.R + 1} / ${n}`;
    return `${p.L + 1} / ${n}`;
  }
  function afterNav() {
    if (!S.doc) return;
    $('pageLabel').firstChild.nodeValue = labelText();
    const last = lastVisible();
    const pct = S.n ? Math.round(((V.open ? last + 1 : 1) / S.n) * 100) : 0;
    $('progBar').style.width = pct + '%';
    $('progWrap').setAttribute('aria-valuenow', String(pct));
    const atStart = !V.open || V.pos === 0, atEnd = V.open && V.pos >= maxPos();
    $('btnPrev').disabled = atStart;
    $('btnFirst').disabled = V.open && V.pos === 0;
    $('btnNext').disabled = atEnd;
    $('btnLast').disabled = atEnd;
    $('btnCover').disabled = !V.open;
    markThumbs();
    if (atEnd && !V.busy && !V.endDismissed) showEnd(false); else if (!atEnd) hideEnd();
    prefetch();
    const g = $('gotoInput'); g.max = String(S.n);
  }
  function showEnd(force) { if (force) V.endDismissed = false; if (V.open && V.pos >= maxPos()) $('endCard').hidden = false; }
  function hideEnd() { $('endCard').hidden = true; }

  let thumbObs = null; const thumbEls = [];
  function buildThumbs() {
    const list = $('thumbList'); list.textContent = '';
    thumbEls.length = 0;
    if (thumbObs) thumbObs.disconnect();
    const tw = Math.max(90, Math.floor(list.clientWidth) - 2), th = Math.round(tw / (S.doc.aspect || 0.707));
    thumbObs = new IntersectionObserver((ents) => {
      ents.forEach((en) => {
        if (!en.isIntersecting) return;
        const b = en.target; thumbObs.unobserve(b);
        const i = Number(b.dataset.i), box = b.firstElementChild;
        const doc = S.doc;
        Promise.resolve(doc.thumb(i, tw, th, 300 + Math.abs(i - lastVisible()))).then((node) => {
          if (node && doc === S.doc) { box.textContent = ''; box.appendChild(node); }
        }).catch(() => {});
      });
    }, { root: $('thumbs'), rootMargin: '300px 0px' });
    const frag = document.createDocumentFragment();
    for (let i = 0; i < S.n; i++) {
      const b = mk('thumb', 'button'); b.type = 'button'; b.dataset.i = String(i);
      b.setAttribute('aria-label', `${i + 1}쪽으로 이동`);
      const box = mk('tbox'); box.style.aspectRatio = String(S.doc.aspect || 0.707);
      const num = mk('tnum', 'span'); num.textContent = String(i + 1);
      b.append(box, num);
      frag.appendChild(b); thumbEls.push(b); thumbObs.observe(b);
    }
    list.appendChild(frag);
  }
  function markThumbs() {
    const vis = new Set(V.open ? visibleIdx(V.pos) : [0]);
    let first = null;
    thumbEls.forEach((b, i) => { const on = vis.has(i); b.classList.toggle('current', on); if (on) b.setAttribute('aria-current', 'page'); else b.removeAttribute('aria-current'); if (on && first === null) first = b; });
    if (first && !$('thumbs').classList.contains('collapsed')) { try { first.scrollIntoView({ block: 'nearest' }); } catch (e) { /* noop */ } }
  }

  /* 안내 · 토스트 · 로딩 */
  let toastTimer = 0;
  function toast(msg, err) {
    const t = $('toast'); t.textContent = msg; t.className = 'toast' + (err ? ' err' : ''); t.hidden = false;
    clearTimeout(toastTimer); toastTimer = setTimeout(() => { t.hidden = true; }, err ? 9000 : 3500);
  }
  function showLanding(err, hint) {
    const box = $('landingError');
    if (err) { box.hidden = false; box.textContent = ''; const b = document.createElement('b'); b.textContent = err; box.appendChild(b); if (hint) { box.appendChild(document.createElement('br')); box.appendChild(document.createTextNode(hint)); } } else box.hidden = true;
  }
  function setLoading(on, msg, f) {
    $('loading').hidden = !on;
    if (!on) return;
    if (msg) $('loadMsg').textContent = msg;
    const p = Math.round(clamp(f || 0, 0, 1) * 100);
    $('loadBar').style.width = p + '%'; $('loadPct').textContent = p + '%';
    $('loadBarWrap').setAttribute('aria-valuenow', String(p));
  }
  const modalOpen = () => !$('loading').hidden || !!document.querySelector('dialog[open]');

  /* =========================================================
   * 13. 읽던 위치 (브라우저 localStorage — 문서 자체는 저장하지 않음)
   * ======================================================= */
  const PKEY = 'ebook.progress.v1';
  let saveTimer = 0;
  function readAll() { return LS.get(PKEY, {}) || {}; }
  function saveProgress() {
    if (!S.doc || !V.touched) return;
    clearTimeout(saveTimer);
    saveTimer = setTimeout(() => {
      const all = readAll();
      all[S.key] = { name: S.name, page: (V.open ? lastVisible() : 0) + 1, total: S.n, type: S.doc.type, ts: Date.now() };
      const keys = Object.keys(all);
      if (keys.length > 60) keys.sort((a, b) => all[a].ts - all[b].ts).slice(0, keys.length - 60).forEach((k) => delete all[k]);
      LS.set(PKEY, all);
    }, 250);
  }
  function askResume(rec) {
    return new Promise((res) => {
      const dlg = $('dlgResume');
      $('dlgResumeP').textContent = rec.page >= rec.total
        ? `‘${S.name}’을(를) 마지막 쪽(${rec.total}쪽)까지 읽으셨습니다. 어디서부터 볼까요?`
        : `‘${S.name}’을(를) ${rec.page}쪽까지 읽으셨습니다. 이어서 읽을까요?`;
      $('btnContinue').textContent = `이어서 읽기 (${rec.page}쪽)`;
      let done = false;
      const fin = (v) => { if (done) return; done = true; $('btnContinue').onclick = $('btnFromStart').onclick = null; dlg.onclose = null; if (dlg.open) dlg.close(); res(v); };
      $('btnContinue').onclick = () => fin(true);
      $('btnFromStart').onclick = () => fin(false);
      dlg.onclose = () => fin(false);
      dlg.oncancel = () => { /* ESC → close → 처음부터 */ };
      dlg.showModal();
      $('btnContinue').focus();
    });
  }
  async function resumeFlow(rec) {
    if (!rec || rec.page < 1) return;
    const go = await askResume(rec);
    if (go) { await navigate(pageToPos(clamp(rec.page, 1, S.n)), { instant: true }); }
    else {
      const all = readAll(); delete all[S.key]; LS.set(PKEY, all);
      if (V.open) await closeToCover();
    }
  }

  /* =========================================================
   * 14. 파일 열기
   * ======================================================= */
  async function openFile(file) {
    if (!file) return;
    const my = ++S.loadSeq;
    const cancelled = () => my !== S.loadSeq;
    S.loading = true; hideFold();
    setLoading(true, '파일을 읽는 중…', 0.02);
    try {
      if (!file.size) throw new UserError('빈 파일입니다.', '내용이 없는 파일은 열 수 없습니다.');
      const buf = await file.arrayBuffer();
      if (cancelled()) return;
      const kind = sniff(buf, file.name);
      const key = await fileKey(file, buf);
      if (S.doc && key === S.key) {                     // 같은 파일을 다시 선택
        setLoading(false);
        const rec = readAll()[key] || { page: lastVisible() + 1, total: S.n };
        rec.page = (V.open ? lastVisible() : 0) + 1;
        await resumeFlow2(rec);
        return;
      }
      const prog = (m, f) => { if (!cancelled()) setLoading(true, m, f); };
      const doc = kind === 'pdf' ? await openPdf(buf, prog, cancelled) : await openDocx(buf, prog, cancelled);
      if (cancelled()) { doc.dispose(); return; }
      install(doc, file, key);
      setLoading(false);
      const rec = readAll()[key];
      if (rec && rec.page > 1) await resumeFlow(rec);
    } catch (e) {
      if (cancelled() || (e && e.message === 'cancelled')) return;
      setLoading(false);
      const msg = e instanceof UserError ? e.message : '문서를 여는 중 알 수 없는 오류가 발생했습니다.';
      const hint = e instanceof UserError ? e.hint : String((e && e.message) || e);
      if (S.doc) toast(msg + (hint ? ' ' + hint : '') + ' (현재 문서는 그대로 유지됩니다)', true); else showLanding(msg, hint);
      if (!(e instanceof UserError)) console.error(e);
    } finally { if (my === S.loadSeq) { S.loading = false; setLoading(false); } }
  }
  async function resumeFlow2(rec) { // 같은 파일 다시 선택: 현재 위치에서 이어서 / 처음부터
    const go = await askResume(rec);
    if (!go) { await closeToCover(); }
  }

  function install(doc, file, key) {
    if (V.leaf) { V.leaf.mode = 'idle'; endLeaf(false); }
    hideFold();
    if (S.doc) { S.doc.dispose(); }
    S.doc = doc; S.key = key; S.name = file.name; S.n = doc.n;
    doc.onReady = pageReady;
    Object.assign(V, { pos: 0, c: 0, open: false, busy: false, queued: null, zoom: 1, panX: 0, panY: 0, touched: false, endDismissed: false });
    el.slotL.textContent = ''; el.slotR.textContent = '';
    $('landing').hidden = true; $('paperFull').hidden = false; el.viewport.hidden = false; $('controls').hidden = false;
    $('btnThumbs').hidden = false; $('thumbs').hidden = false;
    $('docName').textContent = file.name; $('docName').title = file.name;
    showLanding(null);
    $('toast').hidden = true;
    hideEnd();
    el.viewport.style.visibility = 'hidden';
    const old = layout();
    renderSlots(); applyZoom();
    el.viewport.style.visibility = '';
    lastW = el.viewport.clientWidth; lastH = el.viewport.clientHeight;
    if (window.innerWidth > 780) { $('thumbs').classList.remove('collapsed'); $('btnThumbs').setAttribute('aria-expanded', 'true'); }
    else { $('thumbs').classList.add('collapsed'); $('btnThumbs').setAttribute('aria-expanded', 'false'); }
    buildThumbs();
    docxNotice(doc);
    $('gotoInput').value = ''; $('gotoMsg').textContent = '';
    afterNav();
    el.viewport.focus({ preventScroll: true });
    document.title = file.name + ' — 전자책 뷰어';
  }

  function docxNotice(doc) {
    const badge = $('docBadge'), note = $('docNote');
    note.hidden = true; badge.hidden = true; $('pageLabel').querySelector('small')?.remove();
    if (doc.type !== 'docx') return;
    const d = doc.d;
    badge.hidden = false; badge.textContent = `DOCX 변환 ${doc.n}쪽 · 원본 쪽수와 다를 수 있음`;
    const small = document.createElement('small'); small.textContent = '변환 기준 쪽수'; $('pageLabel').appendChild(small);
    let t = `브라우저에서 변환한 문서입니다(${doc.n}쪽). 쪽 나눔은 Word 원본과 다를 수 있으며 “원본 쪽”이 아닙니다.`;
    if (d.origPages && d.origPages !== doc.n) t += ` 문서 속성에는 원본이 ${d.origPages}쪽으로 기록되어 있습니다.`;
    $('docNoteText').textContent = t; note.hidden = false;
  }
  function docxDialog() {
    if (!S.doc || S.doc.type !== 'docx') return;
    const d = S.doc.d, body = $('dlgDocxBody'); body.textContent = '';
    const add = (tag, text, parent) => { const e = document.createElement(tag); e.textContent = text; (parent || body).appendChild(e); return e; };
    add('p', `이 DOCX는 브라우저 안에서 HTML로 변환해 ${S.doc.n}쪽으로 나누어 표시한 것입니다. Word의 조판 엔진을 쓰지 않으므로 아래 항목이 원본과 다를 수 있고, 여기 표시된 쪽 번호를 Word 원본의 쪽 번호와 같다고 볼 수 없습니다.`);
    if (d.origPages) add('p', `문서 속성(docProps/app.xml)에 기록된 원본 쪽수: ${d.origPages}쪽 / 이 뷰어의 변환 쪽수: ${S.doc.n}쪽`);
    const ul = document.createElement('ul');
    const base = ['쪽 나눔과 줄 바꿈은 근사값입니다(글꼴 폭·줄 간격 차이로 달라짐).', '문서는 외부 서버로 전송되지 않고 이 브라우저 안에서만 처리됩니다.'];
    base.forEach((s) => add('li', s, ul));
    (d.warnings || []).forEach((w) => add('li', w.text + (w.count > 1 ? ` (${w.count}곳)` : ''), ul));
    body.appendChild(ul);
    const note = add('div', '', null); note.className = 'note';
    note.textContent = '정확한 쪽 구성이 필요하면: Word에서 [파일] → [다른 이름으로 저장] (또는 [인쇄] → PDF로 저장) → 형식을 PDF로 선택해 저장한 뒤, 이 화면의 “다른 파일 열기”로 그 PDF를 여세요. PDF는 원본 페이지 그대로 표시됩니다.';
    $('dlgDocx').showModal();
  }

  /* =========================================================
   * 15. 이벤트 연결
   * ======================================================= */
  let rz = 0, lastW = 0, lastH = 0;
  const fileInput = $('fileInput');
  const pick = () => { Sound.unlock(); fileInput.click(); };
  $('btnPick').addEventListener('click', pick);
  $('btnOpen').addEventListener('click', pick);
  $('btnOtherFile').addEventListener('click', pick);
  fileInput.addEventListener('change', () => {
    const f = fileInput.files && fileInput.files[0];
    fileInput.value = '';           // 같은 파일을 다시 골라도 change 가 발생하도록
    if (f) openFile(f);             // 선택 취소 시에는 change 가 없으므로 현재 문서가 유지됩니다.
  });
  $('btnLoadCancel').addEventListener('click', () => { S.loadSeq++; S.loading = false; setLoading(false); if (!S.doc) showLanding('불러오기를 취소했습니다.'); });

  const drop = $('drop');
  ['dragenter', 'dragover'].forEach((ev) => window.addEventListener(ev, (e) => { if (e.dataTransfer && [...(e.dataTransfer.types || [])].includes('Files')) { e.preventDefault(); drop.classList.add('over'); } }));
  ['dragleave', 'drop'].forEach((ev) => window.addEventListener(ev, (e) => { if (ev === 'drop' || e.target === document.documentElement || e.relatedTarget === null) drop.classList.remove('over'); }));
  window.addEventListener('drop', (e) => {
    if (!(e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files.length)) return;
    e.preventDefault(); drop.classList.remove('over');
    Sound.unlock(); openFile(e.dataTransfer.files[0]);
  });

  el.viewport.addEventListener('pointerdown', onDown);
  el.viewport.addEventListener('pointermove', onMove);
  el.viewport.addEventListener('pointerup', onUp);
  el.viewport.addEventListener('pointercancel', onUp);
  el.viewport.addEventListener('pointerleave', (e) => { if (e.pointerType === 'mouse' && !P.down) hideFold(); });
  el.viewport.addEventListener('contextmenu', (e) => { if (P.down) e.preventDefault(); });
  el.viewport.addEventListener('wheel', (e) => {
    if (!S.doc || modalOpen()) return;
    if (e.ctrlKey || e.metaKey) { e.preventDefault(); setZoom(V.zoom * Math.exp(-e.deltaY * 0.0022), { x: e.clientX, y: e.clientY }); }
    else if (V.zoom > 1.02) { e.preventDefault(); V.panX -= e.deltaX; V.panY -= e.deltaY; applyZoom(); }
  }, { passive: false });

  document.addEventListener('keydown', (e) => {
    Sound.unlock();
    if (!S.doc || modalOpen() || e.altKey || e.ctrlKey || e.metaKey) return;
    const t = e.target, tag = t && t.tagName;
    if (tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT' || (t && t.isContentEditable)) return;
    let used = true;
    switch (e.key) {
      case 'ArrowRight': case 'PageDown': step(1); break;
      case 'ArrowLeft': case 'PageUp': step(-1); break;
      case 'Home': goFirst(); break;
      case 'End': goLast(); break;
      case '+': case '=': setZoom(V.zoom * 1.25); break;
      case '-': case '_': setZoom(V.zoom / 1.25); break;
      case '0': setZoom(1); V.panX = V.panY = 0; applyZoom(); break;
      default: used = false;
    }
    if (used) e.preventDefault();
  });
  document.addEventListener('pointerdown', () => Sound.unlock(), { capture: true });
  document.addEventListener('touchend', () => Sound.unlock(), { capture: true, passive: true });

  function goFirst() { if (!S.doc) return; V.endDismissed = false; navigate(0); }
  function goLast() { if (!S.doc) return; navigate(maxPos()); }
  $('btnFirst').addEventListener('click', goFirst);
  $('btnLast').addEventListener('click', goLast);
  $('btnPrev').addEventListener('click', () => step(-1));
  $('btnNext').addEventListener('click', () => step(1));
  $('btnCover').addEventListener('click', () => closeToCover());
  $('btnReread').addEventListener('click', () => { hideEnd(); closeToCover(); });
  $('btnEndClose').addEventListener('click', () => { V.endDismissed = true; hideEnd(); });
  $('btnZoomIn').addEventListener('click', () => setZoom(V.zoom * 1.25));
  $('btnZoomOut').addEventListener('click', () => setZoom(V.zoom / 1.25));
  $('btnFit').addEventListener('click', () => { V.zoom = 1; V.panX = V.panY = 0; applyZoom(); prefetch(); });

  $('gotoForm').addEventListener('submit', (e) => {
    e.preventDefault();
    if (!S.doc) return;
    const inp = $('gotoInput'), msg = $('gotoMsg');
    const v = inp.value.trim();
    const n = S.n;
    if (!/^\d+$/.test(v) || Number(v) < 1 || Number(v) > n) {
      msg.textContent = `쪽 번호는 1부터 ${n} 사이의 숫자로 입력해 주세요.`;
      inp.setAttribute('aria-invalid', 'true'); inp.focus(); inp.select();
      return;
    }
    msg.textContent = ''; inp.removeAttribute('aria-invalid');
    V.endDismissed = false;
    navigate(pageToPos(Number(v)));
    inp.blur();
  });
  $('gotoInput').addEventListener('input', () => { $('gotoMsg').textContent = ''; $('gotoInput').removeAttribute('aria-invalid'); });
  $('thumbList').addEventListener('click', (e) => {
    const b = e.target.closest('.thumb'); if (!b) return;
    V.endDismissed = false; navigate(pageToPos(Number(b.dataset.i) + 1));
    if (window.innerWidth <= 780) { $('thumbs').classList.add('collapsed'); $('btnThumbs').setAttribute('aria-expanded', 'false'); }
  });
  $('btnThumbs').addEventListener('click', () => {
    const c = $('thumbs').classList.toggle('collapsed');
    $('btnThumbs').setAttribute('aria-expanded', String(!c));
    if (!c) markThumbs();
  });

  /* 소리 */
  function syncSoundUi() {
    const on = Sound.enabled;
    $('btnSound').setAttribute('aria-pressed', String(on));
    $('btnSound').setAttribute('aria-label', on ? '효과음 끄기' : '효과음 켜기');
    $('sndLbl').textContent = on ? '소리 켬' : '소리 끔';
    $('sndWave').style.display = on ? '' : 'none';
    $('vol').disabled = !on;
  }
  $('vol').value = String(Math.round(Sound.volume * 100));
  syncSoundUi();
  $('btnSound').addEventListener('click', () => { Sound.setEnabled(!Sound.enabled); Sound.unlock(); syncSoundUi(); });
  $('vol').addEventListener('input', (e) => { Sound.unlock(); Sound.setVolume(Number(e.target.value) / 100); });
  $('vol').addEventListener('change', () => { Sound.flip(1); });   // 음량 확인용 미리듣기

  /* DOCX 안내 */
  $('docBadge').addEventListener('click', docxDialog);
  $('docNoteBtn').addEventListener('click', docxDialog);
  $('docNoteClose').addEventListener('click', () => { $('docNote').hidden = true; });
  $('btnDocxClose').addEventListener('click', () => $('dlgDocx').close());

  /* 크기 변경 */
  
  function relayout() {
    if (!S.doc || el.viewport.hidden) return;
    const w = el.viewport.clientWidth, h = el.viewport.clientHeight;
    if (w < 50 || h < 50 || (w === lastW && h === lastH)) return;
    lastW = w; lastH = h;
    if (V.leaf) { const L = V.leaf; L.mode = 'idle'; endLeaf(false); V.busy = false; }
    hideFold();
    // 두 쪽 ↔ 한 쪽 전환 시 보던 쪽 유지
    const prevMode = V.mode, curIdx = V.open ? (visibleIdx(V.pos)[0] ?? 0) : 0;
    const prevPos = V.pos;
    layout();
    if (V.mode !== prevMode && V.open) V.pos = posForIdx(V.mode === 'single' ? (prevMode === 'spread' && prevPos > 0 ? 2 * prevPos - 1 : curIdx) : curIdx);
    V.pos = clamp(V.pos, 0, maxPos());
    el.slotL.textContent = ''; el.slotR.textContent = '';
    renderSlots(); applyZoom(); afterNav();
  }
  if (window.ResizeObserver) new ResizeObserver(() => { clearTimeout(rz); rz = setTimeout(relayout, 90); }).observe(el.viewport);
  window.addEventListener('resize', () => { clearTimeout(rz); rz = setTimeout(relayout, 90); });
  reducedMq.addEventListener && reducedMq.addEventListener('change', () => { if (V.leaf) { const L = V.leaf; L.mode = 'idle'; endLeaf(false); V.busy = false; } });

  window.addEventListener('pagehide', () => { if (S.doc && V.touched) { clearTimeout(saveTimer); const all = readAll(); all[S.key] = { name: S.name, page: (V.open ? lastVisible() : 0) + 1, total: S.n, type: S.doc.type, ts: Date.now() }; LS.set(PKEY, all); } });

  /* 시험·점검용 읽기 전용 조회 (동작에는 영향 없음) */
  window.__ebook = {
    state: () => ({ mode: V.mode, pos: V.pos, open: V.open, c: V.c, busy: V.busy, n: S.n, type: S.doc && S.doc.type, label: $('pageLabel').textContent, zoom: V.zoom, leaf: !!V.leaf, W: V.W, H: V.H, name: S.name }),
    sound: Sound
  };
})();
;
(()=>{const o=document.getElementById('paperObject'),st=document.getElementById('paperStage'),b=document.getElementById('paperFull');o.addEventListener('click',()=>document.getElementById('btnPick').click());st.addEventListener('pointermove',e=>{if(matchMedia('(prefers-reduced-motion: reduce)').matches)return;const r=st.getBoundingClientRect(),x=(e.clientX-r.left)/r.width,y=(e.clientY-r.top)/r.height;o.style.setProperty('--rx',`${8+(0.5-y)*15}deg`);o.style.setProperty('--ry',`${-15+(x-.5)*24}deg`);o.style.setProperty('--mx',`${x*100}%`);o.style.setProperty('--my',`${y*100}%`)});st.addEventListener('pointerleave',()=>{o.style.removeProperty('--rx');o.style.removeProperty('--ry')});b.addEventListener('click',async()=>{try{if(document.fullscreenElement)await document.exitFullscreen();else await document.documentElement.requestFullscreen()}catch(e){b.title='이 브라우저에서는 전체 화면을 사용할 수 없습니다.'}});document.addEventListener('fullscreenchange',()=>b.textContent=document.fullscreenElement?'전체 화면 종료':'전체 화면');if(!document.fullscreenEnabled)b.disabled=true;})();
