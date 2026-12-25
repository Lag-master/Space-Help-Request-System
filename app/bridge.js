/* 展示版：放在手機頁、辦公頁最前面。把 google.script.run 接到外層的示範後端，並接收外層的示範動作。 */
(function () {
  'use strict';
  const C = window.__DEMO || {}, up = m => window.parent.postMessage(m, '*');
  // 每個畫面用自己的暫存，不寫進瀏覽器
  const ls = new Map(Object.entries(C.ls || {}));
  Object.defineProperty(window, 'localStorage', { configurable: true, value: { getItem: k => (ls.has(k) ? ls.get(k) : null), setItem: (k, v) => { ls.set(k, String(v)); }, removeItem: k => { ls.delete(k); } } });
  // 和示範後端用同一個時鐘
  const D = Date, off = C.now - D.now(); let skip = 0;
  window.Date = class extends D { constructor(...a) { if (a.length) super(...a); else super(D.now() + off + skip); } static now() { return D.now() + off + skip; } };
  // 桌面通知：展示版由外層畫出來，不使用真的瀏覽器通知
  window.Notification = class { constructor(t, o) { up({ type: 'desk', title: t, body: o && o.body }); } close() {} static requestPermission() { this.permission = 'granted'; return Promise.resolve('granted'); } };
  window.Notification.permission = C.desk ? 'granted' : 'default';
  window.confirm = () => true;
  // 捲動和游標聚焦只在這個畫面裡進行，不帶動外層
  const over = e => /(auto|scroll|overlay)/.test(getComputedStyle(e).overflowY) && e.scrollHeight > e.clientHeight + 1;
  const delta = (r, top, h, b) => b === 'center' ? r.top + r.height / 2 - top - h / 2 : b === 'end' ? r.bottom - top - h : b === 'nearest' ? (r.top < top ? r.top - top : r.bottom > top + h ? Math.min(r.bottom - top - h, r.top - top) : 0) : r.top - top;
  Element.prototype.scrollIntoView = function (o) {
    o = typeof o === 'object' && o ? o : {}; const b = o.block || 'start', behavior = o.behavior === 'smooth' ? 'smooth' : 'auto';
    for (let p = this.parentElement; p && p !== document.body && p !== document.documentElement; p = p.parentElement) if (over(p)) { const d = delta(this.getBoundingClientRect(), p.getBoundingClientRect().top, p.clientHeight, b); if (d) p.scrollTo({ top: p.scrollTop + d, behavior }); }
    const mt = parseFloat(getComputedStyle(this).scrollMarginTop) || 0, d = delta(this.getBoundingClientRect(), b === 'start' ? mt : 0, innerHeight, b); if (d) scrollTo({ top: scrollY + d, behavior });
  };
  const fc = HTMLElement.prototype.focus; HTMLElement.prototype.focus = function (o) { fc.call(this, Object.assign({}, o || {}, { preventScroll: true })); };
  const css = document.createElement('style'); css.textContent = (C.phone ? '::-webkit-scrollbar{width:0;height:0}html{scrollbar-width:none}' : '::-webkit-scrollbar{width:10px;height:10px}::-webkit-scrollbar-thumb{background:rgba(130,130,125,.45);border-radius:9px}');
  document.head.appendChild(css);

  // ---------- 伺服器呼叫 ----------
  const WAIT = {}; let seq = 0, pend = 0, net = true; const POLL = /^api(Room|Office)$/;
  const mk = (ok, ng) => new Proxy({}, { get(_, fn) {
    if (fn === 'withSuccessHandler') return h => mk(h, ng); if (fn === 'withFailureHandler') return h => mk(ok, h);
    return (...a) => { if (!net) { setTimeout(() => { if (ng) ng(new Error('NetworkError')); }, 300); return; } const id = ++seq; if (!POLL.test(fn)) pend++; WAIT[id] = { ok, ng, poll: POLL.test(fn) }; up({ type: 'gas', id, fn, args: JSON.parse(JSON.stringify(a)) }); };
  } });
  window.google = { script: { run: mk(), host: { close: () => up({ type: 'close' }) } } };

  // ---------- 外層送來的示範動作：只能執行下面列出的固定動作 ----------
  const wait = ms => new Promise(r => setTimeout(r, ms)), RM = matchMedia('(prefers-reduced-motion: reduce)').matches;
  const find = (sel, text) => { const L = [...document.querySelectorAll(sel)].filter(e => e.getClientRects().length); return text ? L.find(e => (e.textContent || '').includes(text)) : L[0]; };
  const fire = (e, t) => e.dispatchEvent(new Event(t, { bubbles: true }));
  let CUR = null, cx = innerWidth / 2, cy = innerHeight * .6;
  function cursor() {
    if (CUR) return CUR;
    const st = document.createElement('style');
    st.textContent = '#__cur{position:fixed;left:0;top:0;width:30px;height:30px;z-index:2147483647;pointer-events:none;transition:transform .7s cubic-bezier(.4,.1,.2,1);filter:drop-shadow(0 2px 3px rgba(0,0,0,.35))}#__cur.tap{width:34px;height:34px;margin:-17px 0 0 -17px;border-radius:50%;background:rgba(13,140,224,.35);border:2px solid #0d8ce0}#__cur.tap svg{display:none}#__rip{position:fixed;width:44px;height:44px;margin:-22px 0 0 -22px;border-radius:50%;border:3px solid #0d8ce0;z-index:2147483646;pointer-events:none;animation:__rip .55s ease-out forwards}@keyframes __rip{from{transform:scale(.3);opacity:1}to{transform:scale(1.5);opacity:0}}';
    document.head.appendChild(st); CUR = document.createElement('div'); CUR.id = '__cur'; if (C.phone) CUR.className = 'tap';
    CUR.innerHTML = '<svg viewBox="0 0 26 26" width="30" height="30"><path d="M3 2 L3 21 L8.5 16 L12.5 24.5 L16 23 L12 14.8 L19.5 14.8 Z" fill="#1d2327" stroke="#fff" stroke-width="1.6" stroke-linejoin="round"/></svg>';
    document.body.appendChild(CUR); CUR.style.transform = `translate(${cx}px,${cy}px)`; return CUR;
  }
  const ACT = {
    has: o => !!find(o.sel, o.text), pend: () => pend, top: () => { scrollTo(0, 0); return true; }, y: v => { scrollTo(0, v); return true; }, hide: () => { if (CUR) CUR.style.display = 'none'; return true; },
    skip: ms => { skip += ms; if (window.load && C.phone) window.load(); else if (window.poll) window.poll(); return true; },
    again: () => { if (C.phone) { if (window.load) window.load(); } else if (window.poll) window.poll(); return true; },
    view: v => { window.showView(v); return true; }, key: () => { const k = ls.get('otok'); return k || ''; },
    net: v => { net = !!v; return true; }, lang: () => { window.switchLang(); return true; }, open: sel => { const e = document.querySelector(sel); if (e) e.open = true; return !!e; },
    tap: o => { const e = find(o.sel, o.text); if (e) e.click(); return !!e; },
    fill: o => { const e = find(o.sel); if (!e) return false; e.value = String(o.v); fire(e, 'input'); fire(e, 'change'); return true; },
    into: o => { const e = find(o.sel, o.text); if (e) e.scrollIntoView({ block: o.block || 'center' }); return !!e; },
    rects: L => (L || []).map(o => { const e = o && find(o.sel, o.text); if (!e) return null; const r = e.getBoundingClientRect(); return { x: r.left, y: r.top, w: r.width, h: r.height }; }),
    report: () => { const d = window.STATD; return d && window.REPORT ? window.REPORT.pages(d, window.reportOpts(d)) : null; },
    cur: async o => {
      const c = cursor(), rate = Math.min(4, Math.max(.1, +o.rate || 1)), pace = ms => wait(ms / rate), el = find(o.sel, o.text); c.style.display = ''; if (!el) return false;
      c.style.transitionDuration = RM ? '0s' : .7 / rate + 's';
      const r0 = el.getBoundingClientRect(); if (r0.top < 70 || r0.bottom > innerHeight - 30) el.scrollIntoView({ block: o.block || 'center' }); await pace(120);
      const r = el.getBoundingClientRect(); cx = r.left + Math.min(r.width / 2, C.phone ? 400 : 60); cy = r.top + r.height / 2; c.style.transform = `translate(${cx}px,${cy}px)`; await pace(RM ? 60 : 760);
      if (o.click) { const p = document.createElement('div'); p.id = '__rip'; p.style.left = cx + 'px'; p.style.top = cy + 'px'; document.body.appendChild(p); setTimeout(() => p.remove(), 600); await pace(120); el.click(); }
      if (o.pick != null) { el.value = o.pick; fire(el, 'input'); fire(el, 'change'); }
      if (o.type != null) { el.focus(); el.value = ''; for (const ch of String(o.type)) { el.value += ch; fire(el, 'input'); await pace(RM ? 0 : 60); } fire(el, 'change'); }
      return true;
    }
  };
  window.addEventListener('message', async e => {
    const m = e.data; if (!m || e.source !== window.parent) return;
    if (m.type === 'gas-ret') { const w = WAIT[m.id]; if (!w) return; delete WAIT[m.id]; if (!w.poll) pend = Math.max(0, pend - 1); if (m.err) { if (w.ng) w.ng(new Error(m.err)); } else if (w.ok) w.ok(m.r); return; }
    if (m.type !== 'act' || !Object.prototype.hasOwnProperty.call(ACT, m.act)) return;
    let r = null; try { r = await ACT[m.act](m.arg); r = r === undefined ? null : JSON.parse(JSON.stringify(r)); } catch (x) { console.warn(m.act, x); }
    up({ type: 'act-ret', id: m.id, r });
  });
})();
