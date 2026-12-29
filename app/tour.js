/* 展示站：把所有畫面攤開、拉線、點進去放大操作。手機頁和辦公頁共用同一個示範後端（gas-mock.js），所以會互相連動。 */
(function () {
  'use strict';
  const $ = i => document.getElementById(i), $$ = s => document.querySelectorAll(s), esc = s => String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])), sleep = ms => new Promise(r => setTimeout(r, ms));
  const W = window.WORLD, F = window.FRAMES, SC = window.SECTIONS, BY = Object.fromEntries(F.map(f => [f.id, f])), H = 780, PW = 390, OX = 430, WD = { b: 1390, p: 390, o: 1100, s: 1100 }, OW = 1310, Q = new URLSearchParams(location.search), SHOT = Q.get('shot');
  F.forEach(f => { f.w = WD[f.k]; });
  const devX = (f, d) => d === 'O' && f.k === 'b' ? OX : 0, devW = (f, d) => f.k === 'b' && d === 'O' ? 960 : d === 'P' ? PW : f.w, dz = (f, d) => d === 'O' && !nar() ? (f.k === 'b' ? 960 : 1100) / OW : 1, UA = new URL('.', document.baseURI).href;

  // ---------- 版面：每一區排成一列 ----------
  const PD = 60, TT = 200, GX = { h: 160, p: 110, n: 160, c: 160, e: 160, d: 110 }, SH = TT + H + 90, GAP = 60, RY = r => r * (SH + GAP);
  SC.forEach(s => { s.f = s.f.split(' '); s.w = s.f.reduce((w, id) => w + BY[id].w, 0) + GX[s.id] * (s.f.length - 1) + PD * 2; s.h = SH; s.y = RY(s.r); });
  const WW = Math.max(...SC.filter(s => s.r !== 0).map(s => 0).concat([SC[0].w, SC[3].w + GAP + SC[4].w, SC[5].w])), WH = RY(4) - GAP;
  const SB = Object.fromEntries(SC.map(s => [s.id, s]));
  SB.h.x = 0; SB.n.x = WW - SB.n.w; SB.p.x = SB.n.x - GAP - SB.p.w; SB.c.x = 0; SB.e.x = WW - SB.e.w; SB.d.x = 0; const GW = SB.p.x - GAP;
  for (const k of ['h', 'd']) SB[k].w = WW; SB.c.w = SB.e.x - GAP;
  SC.forEach(s => { let x = s.x + PD; const g = s.f.length > 1 ? (s.w - PD * 2 - s.f.reduce((w, id) => w + BY[id].w, 0)) / (s.f.length - 1) : 0; s.f.forEach(id => { const f = BY[id]; f.s = s; f.X = x; f.Y = s.y + TT; x += f.w + g; f.g = g; }); });

  // ---------- 連線：起點是畫面上真正的按鈕（位置由畫面實際量出來） ----------
  const POS = window.POS || {}, bend = p => { let o = `M${p[0]}`; for (let i = 1; i < p.length - 1; i++) { const [a, b, c] = [p[i - 1], p[i], p[i + 1]], cut = q => { const l = Math.hypot(q[0] - b[0], q[1] - b[1]) || 1, m = Math.min(34, l / 2); return [b[0] + (q[0] - b[0]) * m / l, b[1] + (q[1] - b[1]) * m / l]; }; o += `L${cut(a)}Q${b} ${cut(c)}`; } return o + `L${p[p.length - 1]}`; };
  let s = '';
  F.forEach(f => (f.to || []).forEach(([id, dev, , , kind]) => {
    const b = POS[f.id + '>' + id]; if (!b) return; const t = BY[id], r = { x: f.X + devX(f, dev) + b[0], y: f.Y + b[1], w: b[2], h: b[3] }; let p, q, v, path;
    if (kind === 'under') { p = [r.x + r.w / 2, r.y + r.h]; q = [t.X + PW / 2, t.Y + H]; v = [0, 1]; const y = f.Y + H + 48; path = bend([p, [p[0], y], [q[0], y], [q[0], q[1] + 22]]); }
    else if (kind === 'up') { p = [r.x + r.w / 2, r.y]; q = [t.X + t.w / 2, t.Y + H]; v = [0, 1]; const y = f.s.y - 78; path = bend([p, [p[0], y], [q[0], y], [q[0], q[1] + 22]]); }
    else if (kind === 'over') { p = [r.x + r.w / 2, r.y]; q = [t.X + t.w / 2, t.Y]; v = [0, -1]; const y = f.Y - 104; path = bend([p, [p[0], y], [q[0], y], [q[0], q[1] - 22]]); }
    else { p = [r.x + r.w, r.y + r.h / 2]; q = [t.X, t.Y + (dev === 'P' ? H * .5 : Math.min(H - 60, Math.max(60, b[1] + b[3] / 2)))]; v = [-1, 0]; const mx = f.X + f.w + (t.X - f.X - f.w) / 2; path = Math.abs(p[1] - q[1]) < 4 ? `M${p}L${q[0] - 22} ${q[1]}` : bend([p, [mx, p[1]], [mx, q[1]], [q[0] - 22, q[1]]]); }
    s += `<rect x="${r.x}" y="${r.y}" width="${r.w}" height="${r.h}" rx="6"/><path d="${path}"/><circle cx="${p[0]}" cy="${p[1]}" r="10"/><polygon points="${q} ${q[0] + v[0] * 34 + v[1] * 17},${q[1] + v[1] * 34 + v[0] * 17} ${q[0] + v[0] * 34 - v[1] * 17},${q[1] + v[1] * 34 - v[0] * 17}"/>`;
  }));
  const pic = f => (f.k === 'b' || f.k === 'p' ? `<img class="p" src="img/${f.id}-p.webp" alt="${f.k === 'b' ? '手機：' : ''}${f.n}" draggable="false" loading="lazy">` : '') + (f.k !== 'p' ? `<img class="o" src="img/${f.id}-o.webp" alt="${f.k === 'b' ? '辦公電腦：' : ''}${f.n}" draggable="false" loading="lazy">` : '');
  $('ph').insertAdjacentHTML('beforebegin', `<div class="goal" style="left:0;top:0;width:${GW}px"><h1>操作展示</h1><p>點任何畫面都能放大操作，<br>手機和辦公電腦會一起更新。</p><small>畫面和正式使用的系統相同，人名和資料皆為虛構。不會真的寄出通知。</small></div>`
    + SC.map(c => `<div class="sc" style="left:${c.x}px;top:${c.y}px;width:${c.w}px;height:${c.h}px"><button class="st" data-s="${c.id}">${c.n}</button></div>` + c.f.map(id => `<button class="f" data-f="${id}" data-k="${BY[id].k}" style="left:${BY[id].X}px;top:${BY[id].Y}px;width:${BY[id].w}px"><span>${BY[id].n}</span>${pic(BY[id])}</button>`).join('')).join('') + `<svg width="1" height="1" aria-hidden="true">${s}</svg>`);
  $('nav').innerHTML = `<button data-s="">全部</button>` + SC.map(c => `<button data-s="${c.id}">${c.t}</button>`).join('');

  // ---------- 鏡頭 ----------
  const st = $('stage'), w = $('w'); let cam = { x: 0, y: 0, k: .15 }, SEL = '', SEC = '', et, own = false, sy = 0;
  const nar = () => innerWidth <= 1000 && !SHOT;
  function draw(e) { w.classList.toggle('e', !!e); clearTimeout(et); if (e) et = setTimeout(() => w.classList.remove('e'), 560); w.style.transform = `translate(${cam.x}px,${cam.y}px) scale(${cam.k})`; w.style.setProperty('--k', cam.k); w.classList.toggle('sm', cam.k < .2); }
  function fit(e) {
    own = false; const f = BY[SEL], c = SB[SEC], vw = innerWidth, vh = innerHeight; let b, x0, x1, y0, y1;
    if (f) { const m = Math.max(214, vw * (f.k === 'b' ? .15 : .2)); b = { x: f.X, y: f.Y, w: f.w, h: H }; [x0, x1, y0, y1] = [m, vw - m, 76, vh - 26]; }
    else { b = c || { x: 0, y: 0, w: WW, h: WH }; [x0, x1, y0, y1] = [24, vw - 24, 70, vh - 18]; }
    // 分區很寬時放大到看得清楚，從左邊開始，其餘左右拖曳
    let k = Math.min((x1 - x0) / b.w, (y1 - y0) / b.h, 1.2); const kk = c && !f ? Math.min((y1 - y0) / b.h, (x1 - x0) / 3400) : 0, cut = kk > k * 1.05; if (cut) k = kk; $('hi').hidden = !cut || nar();
    cam = { k, x: cut ? x0 - b.x * k : (x0 + x1 - b.w * k) / 2 - b.x * k, y: (y0 + y1 - b.h * k) / 2 - b.y * k }; draw(e); place();
  }
  addEventListener('resize', () => { if (!own) fit(false); });
  st.addEventListener('wheel', e => { if (SEL || nar()) return; e.preventDefault(); own = true; $('hi').hidden = true; const u = e.deltaMode ? 32 : 1; if (e.ctrlKey || e.metaKey) { const k = Math.max(.06, Math.min(1.5, cam.k * Math.exp(-e.deltaY * u * .0025))); cam = { k, x: e.clientX - (e.clientX - cam.x) * k / cam.k, y: e.clientY - (e.clientY - cam.y) * k / cam.k }; } else { cam.x -= (e.shiftKey ? e.deltaY : e.deltaX) * u; cam.y -= (e.shiftKey ? 0 : e.deltaY) * u; } keep(); }, { passive: false });
  const keep = () => { cam.x = Math.min(innerWidth - 120, Math.max(120 - WW * cam.k, cam.x)); cam.y = Math.min(innerHeight - 120, Math.max(120 - WH * cam.k, cam.y)); draw(); };
  let pt, mv = 0; st.addEventListener('pointerdown', e => { mv = 0; if (!SEL && !nar() && !e.button) pt = [e.clientX, e.clientY]; });
  addEventListener('pointermove', e => { if (!pt) return; const x = e.clientX - pt[0], y = e.clientY - pt[1]; mv += Math.abs(x) + Math.abs(y); pt = [e.clientX, e.clientY]; if (mv > 6) { own = true; $('hi').hidden = true; st.classList.add('drag'); cam.x += x; cam.y += y; keep(); } });
  for (const x of ['pointerup', 'pointercancel']) addEventListener(x, () => { pt = null; st.classList.remove('drag'); });
  st.addEventListener('scroll', () => { st.scrollLeft = st.scrollTop = 0; });

  // ---------- 示範後端：接手機頁、辦公頁和試算表對話框的呼叫 ----------
  const FR = { P: $('P'), O: $('O') }, BOX = { P: $('ph'), O: $('of'), S: $('sh') }, WT = {}, UP = { P: false, O: false }; let ID = 0, GEN = 0, BUSY = Promise.resolve(), LIVE = false, AUTO = null, EPOCH = 0;
  const CHANGE = /^api(Help|Cancel|Go|Ungo|Resolve|Save|Set|Add|Generate|Recat|Clear)/;
  const send = (d, act, arg) => new Promise(r => { if (!UP[d]) return r(); const id = ++ID; WT[id] = r; FR[d].contentWindow.postMessage({ type: 'act', id, act, arg }, '*'); setTimeout(() => { if (WT[id]) { delete WT[id]; r(); } }, 15000); });
  addEventListener('message', e => {
    const m = e.data, dl = $('dg').querySelector('iframe'), d = e.source === FR.P.contentWindow ? 'P' : e.source === FR.O.contentWindow ? 'O' : dl && e.source === dl.contentWindow ? 'D' : ''; if (!m || !d) return;
    if (m.type === 'act-ret' && WT[m.id]) { WT[m.id](m.r); delete WT[m.id]; }
    if (m.type === 'close') { $('dg').hidden = true; sheet(TAB); }
    if (m.type === 'desk') note('桌面通知', m.body || '');
    if (m.type === 'gas') { const src = e.source, ep = EPOCH; setTimeout(() => { if (ep !== EPOCH) return; let r = null, err = ''; try { if (typeof m.fn !== 'string' || !(d === 'D' ? /^menuSaveAccount$/ : /^api[A-Z]\w*$/).test(m.fn)) throw new Error('Script function not found'); r = d === 'D' ? W.menu(m.fn, ...m.args).r : W.call(m.fn, ...m.args); } catch (x) { err = String(x && x.message || x); }
      src.postMessage({ type: 'gas-ret', id: m.id, r, err }, '*'); if (!err && CHANGE.test(m.fn)) setTimeout(() => { if (ep === EPOCH) for (const o of ['P', 'O']) if (o !== d) send(o, 'again'); }, 700); }, SHOT ? 10 : /^api(Room|Office)$/.test(m.fn) ? 90 : 260 + Math.random() * 260); }
  });
  // 寄出的通知：畫面下方跳一下，讓人知道真的有送
  let quiet = false; const note = (t, x) => { if (quiet || SHOT) return; const e = document.createElement('div'); e.innerHTML = `<b>${esc(t)}</b>${esc(x)}`; $('no').append(e); while ($('no').children.length > 3) $('no').firstChild.remove(); setTimeout(() => e.remove(), 5200); };
  W.onNotice = (k, m) => k === 'mail' ? note('Email 寄到 ' + m.to, m.subject) : note('Teams 頻道', m.lines.slice(1).join('　'));

  const tok = c => (W.call('apiVerify', c, '4827') || {}).token || '', key = u => W.call('apiLogin', u, 'demo1234').token;
  const SRV = { help: (c, cat) => W.call('apiHelp', c, tok(c), cat, true, 'demodevice'), set: (k, v) => { W.sheets['設定']._d.find(r => r[0] === k)[1] = v; }, go: (c, u) => W.call('apiGo', key(u || 'admin'), c), verify: (c, p) => W.call('apiVerify', c, p), stop: c => W.call('apiSetRoomOn', key('admin'), c, false), skip: ms => W.skipMs(ms) };
  const mount = (d, html, o) => new Promise(r => { UP[d] = false; if (!html.includes('<head>')) html = `<!DOCTYPE html><html><head></head><body>${html}</body></html>`; const h = html.replace('<head>', () => `<head><base href="${esc(UA)}"><script>window.__DEMO=${JSON.stringify(o).replace(/</g, '\\u003c')}<\/script><script src="app/bridge.js"><\/script>`); FR[d].onload = () => { UP[d] = true; r(); }; FR[d].srcdoc = h; });
  const rate = () => AUTO ? +$('rate').value : 1.15;
  function tool(g) {
    const dead = () => g !== GEN, dev = d => { const t = { ev: async (x, y) => dead() ? undefined : send(d, x, y), cur: async (sel, o) => { if (dead()) return; if (nar()) front(d); const r = await t.ev('cur', { sel, rate: rate(), ...o }); if (!r && !dead()) console.warn('找不到', d, sel, o && o.text || ''); return r; }, click: (sel, text) => t.cur(sel, { click: true, text }), type: (sel, v) => t.cur(sel, { type: v }), until: async (x, y) => { for (let i = 0; i < 100 && !dead(); i++) { if (await t.ev(x, y)) return true; await sleep(60); } } }; return t; };
    const a = { dead, P: dev('P'), O: dev('O'), skip: ms => { W.skipMs(ms); send('P', 'skip', ms); send('O', 'skip', ms); },
      idle: async () => { await sleep(SHOT ? 40 : 150); const t = Date.now(); while (!dead() && Date.now() - t < 9000) { const n = (await a.P.ev('pend') || 0) + (await a.O.ev('pend') || 0); if (!n) break; await sleep(50); } await sleep(SHOT ? 60 : 120); },
      cell: async (sel, v) => { const L = $$(sel), e = L[L.length - 1]; if (!e || dead()) return; e.scrollIntoView({ block: 'nearest', inline: 'nearest' }); e.style.outline = '3px solid #007fae'; e.value = ''; for (const c of v) { if (dead()) break; e.value += c; await sleep(60 / rate()); } put(e); await sleep(500); e.style.outline = ''; },
      sheetMenu: async t => { $('ml').hidden = false; await sleep(500 / rate()); menu(t); await sleep(600); }, tab: async t => { sheet(t); await sleep(300); } };
    return a;
  }
  async function job(fn) { const g = ++GEN; await BUSY; if (g !== GEN) return; BUSY = fn(tool(g)).catch(console.error); await BUSY; }
  const front = d => { for (const x of ['P', 'O']) { BOX[x].classList.toggle('back', x !== d); } $$('#dt button').forEach(b => b.setAttribute('aria-selected', String(b.dataset.dv === d))); };
  const off = () => { for (const k in BOX) BOX[k].classList.remove('on'); document.body.classList.remove('run', 'live'); $('dg').hidden = true; $('ml').hidden = true; };
  async function enter(a, id) {
    const f = BY[id]; LIVE = false; R = []; off(); $('ld').textContent = '載入中…'; EPOCH++; for (const i in WT) { WT[i](); delete WT[i]; } UP.P = UP.O = false; quiet = true; $('no').innerHTML = '';
    W.reset(); if (f.pre) f.pre(SRV); const hasP = f.k === 'b' || f.k === 'p', hasO = f.k === 'b' || f.k === 'o' || f.view === 'report', now = () => ({ now: W.now() }), jobs = [];
    if (hasP) jobs.push(mount('P', W.page({ r: f.room }), { ...now(), phone: 1, ls: { dev: 'demodevice', ['tok_' + f.room]: f.pin ? '' : tok(f.room), lang: f.lang || 'zh' } }));
    if (hasO) jobs.push(mount('O', W.page({ view: 'office' }), { ...now(), ls: f.out ? { bell: 'off' } : { bell: id === 'd5' ? 'on' : 'off', otok: key('admin'), officeView: f.view === 'report' ? 'stats' : f.view || 'monitor' } }));
    quiet = false; for (const [d, x] of Object.entries(BOX)) { x.style.left = f.X + (d === 'P' || d === 'O' ? devX(f, d) : 0) + 'px'; x.style.top = f.Y + 'px'; } $('of').style.width = (f.k === 'b' ? 960 : 1100) + 'px'; $('of').style.setProperty('--z', (f.k === 'b' ? 960 : 1100) / OW);
    await Promise.all(jobs); if (a.dead()) return;
    if (hasP) await a.P.until('has', { sel: f.plain ? 'div' : '#view > *:not(#loading)' });
    if (hasO) { await a.O.until('has', { sel: f.out ? '#lbtn' : f.view === 'settings' ? '#roomsarea .rm' : f.view === 'share' ? '#sharearea .sh' : f.view === 'stats' || f.view === 'report' ? '#stlocs .hb' : '#rows .row' }); await a.idle(); }
    if (f.set) await f.set(a); if (f.k === 's') { if (f.view === 'sheet') { sheet(f.tab); const D = SHOT && Q.get('do'); if (D === 'menu') $('ml').hidden = false; if (D === 'acc') { menu('新增帳號'); await sleep(400); } if (D && W.sheets[D]) sheet(D); } else if (f.view === 'notice') notice(); else await report(a); }
    if (a.dead()) return; await sleep(80); if (a.dead()) return;
    if (SHOT && hasP) { const c = FR.P.contentWindow; if (id === 'h6') { c.doneUntil = Infinity; c.render(c.S); } for (let i = 1; i < 9999; i++) { c.clearTimeout(i); c.clearInterval(i); } } if (hasP) $('ph').classList.add('on'); if (hasO && f.k !== 's') $('of').classList.add('on'); if (f.k === 's') $('sh').classList.add('on'); document.body.classList.add('live'); LIVE = true; $('ld').textContent = ''; poll();
  }
  function go(id, sec) {
    const was = SEL; if (nar() && !was && id) sy = scrollY; SEL = id; if (id) SEC = BY[id].s.id; else SEC = sec || ''; LIVE = false; R = []; const f = BY[id]; off(); document.body.classList.toggle('in', !!id); document.body.classList.toggle('two', !!f && f.k === 'b'); $$('.f').forEach(x => x.classList.toggle('on', x.dataset.f === id)); if (f) front(f.notes[0][1] === 'O' && f.k === 'b' ? 'O' : f.k === 'o' ? 'O' : 'P');
    $('ti').textContent = f ? f.n : ''; $('ti').parentNode.hidden = !f; $('ld').textContent = ''; for (const b of ['bk', 'pv', 'nx']) $(b).hidden = !f; $('nav').hidden = !!f; $('in').hidden = !!f; $$('#nav button').forEach(b => b.setAttribute('aria-current', String(b.dataset.s === SEC)));
    if (!SHOT) try { history.replaceState(null, '', id ? '#' + id : location.pathname + location.search); } catch (e) {}
    $('ns').hidden = !f; $('ns').scrollTop = 0; $('ns').innerHTML = f ? f.notes.map((n, i) => { const t = typeof n[6] === 'string' ? '前往：' + BY[n[6]].n : n[7]; return `<button class="n" data-n="${i}"><b>${n[4]}</b>${n[5]}${t ? `<br><em>${t}</em>` : ''}</button>`; }).join('') : ''; $('lines').innerHTML = '';
    if (f) job(a => enter(a, id)); else { ++GEN; EPOCH++; UP.P = UP.O = false; FR.P.srcdoc = FR.O.srcdoc = ''; }
    fit(true); setTimeout(place, 580); if (nar()) { if (!id && sec != null) { const e = document.querySelector(`.st[data-s="${sec}"]`); scrollTo(0, e ? e.getBoundingClientRect().top + scrollY - 70 : 0); } else if (!id) scrollTo(0, sy); }
  }

  // ---------- 標註：跟著畫面上真正的元件走 ----------
  let R = [], pb = false;
  const local = q => { const o = $('sh').getBoundingClientRect(), k = o.width / 1100 || 1, g = $('sG').getBoundingClientRect(); if (!q) return null; const e = [...$('sh').querySelectorAll(q.sel)].find(x => x.getClientRects().length && (!q.text || x.textContent.trim().startsWith(q.text))); if (!e) return null; const r = e.getBoundingClientRect(), inG = $('sG').contains(e), x0 = inG ? Math.max(r.left, g.left) : r.left, x1 = inG ? Math.min(r.right, g.right) : r.right, y0 = inG ? Math.max(r.top, g.top) : r.top, y1 = inG ? Math.min(r.bottom, g.bottom) : r.bottom; return { x: (x0 - o.left) / k, y: (y0 - o.top) / k, w: (x1 - x0) / k, h: (y1 - y0) / k }; };
  async function measure(f) { const pick = d => f.notes.map(n => n[1] === d ? { sel: n[2], text: n[3] } : null), [p, o] = await Promise.all([send('P', 'rects', pick('P')), send('O', 'rects', pick('O'))]); return f.notes.map((n, i) => { const r = n[1] === 'S' ? local({ sel: n[2], text: n[3] }) : (n[1] === 'P' ? p : o) && (n[1] === 'P' ? p : o)[i]; const z = dz(f, n[1]); return r ? { x: r.x * z + devX(f, n[1]), y: r.y * z, w: r.w * z, h: r.h * z, l: devX(f, n[1]), r: devX(f, n[1]) + devW(f, n[1]) } : null; }); }
  async function poll() { if (pb) return; pb = true; while (SEL && LIVE) { const id = SEL, r = await measure(BY[id]); if (id === SEL && LIVE) { R = r; place(); } await sleep(220); } pb = false; }
  function place() {
    const f = BY[SEL]; if (!f || nar()) return; const L = cam.x + f.X * cam.k, T = cam.y + f.Y * cam.k, B = T + H * cam.k, Rt = L + f.w * cam.k, mw = Math.min(300, L - 46); let o = '';
    for (const sd of ['L', 'R']) {
      const g = f.notes.map((n, i) => ({ i, n, r: R[i], el: $('ns').children[i] })).filter(x => x.n[0] === sd); g.forEach(x => { x.el.style.width = mw + 'px'; x.h = x.el.offsetHeight; });
      const tot = g.reduce((q, x) => q + x.h, 0), gap = Math.max(10, Math.min(60, (innerHeight - 90 - tot) / (g.length + 1))); let y = Math.max(68, Math.min(T + (B - T - tot - gap * (g.length - 1)) / 2, innerHeight - 14 - tot - gap * (g.length - 1)));
      g.forEach((x, j) => {
        const x0 = sd === 'L' ? L - 32 - mw : Rt + 32; x.el.style.left = x0 + 'px'; x.el.style.top = y + 'px'; const ok = x.r && x.r.w > 0 && x.r.h > 0 && x.r.y + x.r.h > 4 && x.r.y < H - 4; x.el.classList.toggle('off', LIVE && R.length > 0 && !ok);
        if (ok) {
          const qx = Math.max(L + x.r.l * cam.k, L + x.r.x * cam.k), qy = Math.max(T, T + x.r.y * cam.k), qw = Math.min(L + (x.r.x + x.r.w) * cam.k, L + x.r.r * cam.k) - qx, qh = Math.min(T + (x.r.y + x.r.h) * cam.k, B) - qy, cy = y + x.h / 2, m = sd === 'L' ? L - 20 - j * 3 : Rt + 20 + j * 3, sx = sd === 'L' ? x0 + mw : x0, ex = sd === 'L' ? qx : qx + qw;
          o += `<rect x="${qx}" y="${qy}" width="${qw}" height="${qh}" rx="5"/>`; const pd = Math.abs(m - ex) > 90 ? `M${sx} ${cy}H${m}V${qy + qh + 7}H${sd === 'L' ? qx + Math.min(26, qw / 2) : qx + qw - Math.min(26, qw / 2)}V${qy + qh}` : `M${sx} ${cy}H${m}V${qy + qh / 2}H${ex}`; o += `<path class="h" d="${pd}"/><path d="${pd}"/>`;
        }
        y += x.h + gap;
      });
    }
    $('lines').innerHTML = o;
  }
  // 執行一個標註：示範操作、前往下一個畫面，或只是把畫面捲到那裡
  async function run(a, id, i) {
    const x = BY[id].notes[i], el = $('ns').children[i], d = x[1] === 'S' ? null : a[x[1]], seen = async () => !d || !!(await d.ev('has', { sel: x[2], text: x[3] })); if (!LIVE) await enter(a, id); if (a.dead()) return;
    if (x[6] && !(await seen())) await enter(a, id); if (a.dead()) return;
    $$('.n.now').forEach(e => e.classList.remove('now')); el.classList.add('now'); if (nar()) { el.scrollIntoView({ block: 'nearest' }); if (d) front(x[1]); } document.body.classList.add('run');
    if (!x[6]) { if (d) await d.ev('into', { sel: x[2], text: x[3] || undefined, block: 'nearest' }); else { const e = $('sh').querySelector(x[2]); if (e) e.scrollIntoView({ block: 'nearest', inline: 'nearest' }); } await sleep(AUTO ? 0 : 700); }
    else if (typeof x[6] === 'string') { if (d && BY[id].k !== 's') { if (x[8]) await x[8](a); await d.cur(x[2], { text: x[3] || undefined, click: !x[9] && BY[x[6]].k === BY[id].k && BY[x[6]].k === 'b' }); await sleep(420); } if (!a.dead()) setTimeout(() => go(x[6])); }
    else { await x[6](a); await sleep(400); await a.P.ev('hide'); await a.O.ev('hide'); }
    if (!a.dead()) { el.classList.remove('now'); document.body.classList.remove('run'); }
  }

  // ---------- 自動展示 ----------
  const nap = async (my, ms) => { let t = 0; while (AUTO === my && t < ms) { await sleep(50); if (!my.p) t += 50 * rate(); } }, ORD = SC.flatMap(c => c.f);
  async function auto() {
    const my = AUTO = { p: false }; document.body.classList.add('auto'); $('au').textContent = '停止'; $('pz').hidden = $('rate').hidden = false; $('pz').textContent = '暫停';
    for (const id of ORD.slice(Math.max(0, ORD.indexOf(SEL)))) {
      const f = BY[id], act = i => typeof f.notes[i][6] === 'function'; go(id); for (let i = 0; i < 400 && !LIVE && AUTO === my; i++) await sleep(60); await nap(my, 900);
      for (const i of f.notes.map((n, i) => i).sort((x, y) => act(x) - act(y))) { if (AUTO !== my) return; if (typeof f.notes[i][6] === 'string') { const e = $('ns').children[i]; e.classList.add('now'); if (nar()) { e.scrollIntoView({ block: 'nearest' }); if (f.k === 'b') front(f.notes[i][1]); } await nap(my, 1700); e.classList.remove('now'); } else { await job(a => run(a, id, i)); if (AUTO !== my) return; const e = $('ns').children[i]; e && e.classList.add('now'); await nap(my, 1700); e && e.classList.remove('now'); } }
    }
    if (AUTO === my) { stop(); go(''); }
  }
  function stop() { if (!AUTO) return; AUTO = null; document.body.classList.remove('auto', 'run'); $('au').textContent = '自動展示'; $('pz').hidden = $('rate').hidden = true; }
  $('au').onclick = () => AUTO ? stop() : auto(); $('pz').onclick = () => { AUTO.p = !AUTO.p; $('pz').textContent = AUTO.p ? '繼續' : '暫停'; };

  // ---------- 試算表、通知、報表 ----------
  let TAB = ''; const panel = (t, sh) => { $('sN').textContent = t; $('mn').hidden = $('sT').hidden = !sh; $('ml').hidden = true; };
  const SETK = ['通知信箱', '頁首文字', '頁尾內容', '等候過久分鐘', '再次提醒分鐘', '冷卻秒數', '錯誤上限', '鎖定分鐘', 'Email 通知', 'Teams 通知', '自行排錯'], YN = { 'Email 通知': ['開', '關'], 'Teams 通知': ['開', '關'], 自行排錯: ['開', '關'] };
  const can = (n, r, c, h, row) => n === '求助紀錄' ? h === '處理說明' : n === '設定' ? c === 2 && SETK.includes(row[0]) : n === '房間' ? ['位置說明', '啟用', '歡迎提示'].includes(h) : n === '帳號' ? h === '啟用' && row[0] !== 'admin' : false;
  function stat() { const d = W.sheets['求助紀錄']._d.slice(1), n = f => d.filter(f).length, dn = d.filter(r => r[9] === '已處理' && r[7] !== ''); return [n(r => r[9] !== '自行排除'), n(r => r[9] === '已處理'), Math.round(dn.reduce((x, r) => x + r[7], 0) / dn.length * 10) / 10, n(r => r[11] === '是'), n(r => r[9] === '自行排除'), n(r => r[1] === '2026-12' && r[9] !== '自行排除')]; }
  function sheet(n) {
    TAB = n; panel('舉手｜空間協助系統（Google 試算表）', true); const sh = W.sheets[n], d = sh._d.map(r => Array.from(r, v => v == null ? '' : v)), last = sh.getLastRow(), cols = Math.max(...d.slice(0, last).map(r => r.length)), from = n === '求助紀錄' ? Math.max(1, last - 14) : 1, idx = [0]; for (let i = from; i < Math.min(last, from + 60); i++) idx.push(i);
    $('sT').innerHTML = W.order.map(k => `<button role="tab" data-t="${esc(k)}" aria-selected="${k === n}">${esc(k)}</button>`).join(''); const ST = n === '統計' ? stat() : null, head = d[0] || [];
    $('sG').innerHTML = `<table>${idx.map(i => { const r = d[i] || []; return `<tr><td class="rn">${i + 1}</td>${Array.from({ length: cols }, (_, j) => { let v = r[j] == null ? '' : String(r[j]); if (ST && j === 1 && i >= 3) v = String(ST[i - 3]); const t = esc(v).replace(/\n/g, ' ⏎ '); if (!i && !ST) return `<th>${t}</th>`; if (!ST && can(n, i + 1, j + 1, head[j], r)) { const at = `data-r="${i + 1}" data-c="${j + 1}" aria-label="${esc((n === '設定' ? r[0] : head[j]) + '，第 ' + (i + 1) + ' 列')}"`, L = n === '設定' ? YN[r[0]] : head[j] === '啟用' ? ['是', '否'] : null; return L ? `<td><select ${at}>${L.map(x => `<option${x === v ? ' selected' : ''}>${x}</option>`).join('')}</select></td>` : `<td><input ${at} value="${esc(v)}" autocomplete="off"></td>`; } return `<td class="${v === '處理中' || v[0] === '▍' ? 'red' : ''}" title="${esc(v)}">${t}</td>`; }).join('')}</tr>`; }).join('')}</table>`;
    $('sG').scrollTop = $('sG').scrollLeft = 0; if (n === '求助紀錄') { const e = $('sG').querySelector('tr:last-child input'); if (e && !nar()) { $('sG').scrollTop = 1e5; } }
  }
  const put = e => W.edit(TAB, +e.dataset.r, +e.dataset.c, e.value);
  const MENU = [['1. 初始化', 'setup'], ['2. 整理版面', 'tidySheets'], ['新增帳號', 'addAccount'], ['重設帳號密碼', 'resetAccountPw']];
  function menu(t) {
    $('ml').hidden = true; const m = MENU.find(x => x[0] === t); if (!m) return; const { dialog: g } = W.menu(m[1]); sheet(TAB); if (!g) return; const D = $('dg'); D.hidden = false;
    D.innerHTML = `<div><h3>${esc(g.title)}<button aria-label="關閉">×</button></h3>${g.html ? `<iframe title="${esc(g.title)}" style="width:${g.w}px;height:${g.h}px"></iframe>` : `<p>${esc(g.text)}</p><button class="bt">確定</button>`}</div>`; D.querySelectorAll('button').forEach(b => { b.onclick = () => { D.hidden = true; sheet(TAB); }; });
    if (g.html) D.querySelector('iframe').srcdoc = `<!DOCTYPE html><html><head><base href="${esc(UA)}"><script>window.__DEMO=${JSON.stringify({ now: W.now() })}<\/script><script src="app/bridge.js"><\/script></head><body>${g.html}</body></html>`;
  }
  $('mn').onclick = () => { $('ml').hidden = !$('ml').hidden; }; $('ml').innerHTML = MENU.map(m => `<button data-m="${m[0]}">${m[0]}</button>`).join(''); $('ml').onclick = e => { const b = e.target.closest('[data-m]'); if (b) menu(b.dataset.m); };
  $('sG').addEventListener('change', e => { if (e.target.dataset.r) put(e.target); }); $('sT').onclick = e => { const b = e.target.closest('[data-t]'); if (b) sheet(b.dataset.t); };
  function notice() {
    panel('同一次求助送出的通知', false); const m = W.mails[0], t = W.teams[0];
    $('sG').innerHTML = `<div class="nt"><div><h3>Email</h3><div class="cd ml"><strong>${esc(m.subject)}</strong><small>寄給 ${esc(m.to)}　${m.at}</small>${esc(m.body)}</div></div><div><h3>Teams 頻道</h3><div class="cd tm"><i>${esc(t.lines[0])}</i><strong>${esc(t.lines[1])}</strong>${t.lines.slice(2).map(esc).join('\n')}</div></div><div><h3>桌面通知</h3><div class="cd dk"><small>瀏覽器</small><strong>舉手</strong>錄音間 1 求助中：麥克風</div></div></div>`;
  }
  async function report(a) { panel('求助統計報表（PDF）', false); await a.O.until('has', { sel: '#sttrend svg' }); const L = await a.O.ev('report') || []; $('sG').innerHTML = `<div class="pg">${L.map((x, i) => `<img alt="報表第 ${i + 1} 頁" src="data:image/svg+xml;charset=utf-8,${encodeURIComponent(x)}">`).join('')}</div>`; await Promise.all([...$$('.pg img')].map(i => i.decode().catch(() => {}))); }

  // ---------- 點擊 ----------
  document.addEventListener('click', e => {
    const c = e.target.closest('[data-s]'); if (c && mv < 7) return go('', c.dataset.s);
    const v = e.target.closest('[data-dv]'); if (v) return front(v.dataset.dv);
    const b = e.target.closest('.f'); if (b && mv < 7 && !SEL) return go(b.dataset.f);
    const n = e.target.closest('.n'); if (n) { stop(); const id = SEL, i = +n.dataset.n; job(a => run(a, id, i)); }
  });
  const step = k => { stop(); go(ORD[(ORD.indexOf(SEL) + k + ORD.length) % ORD.length]); };
  $('bk').onclick = () => { stop(); go('', nar() ? undefined : ''); }; $('pv').onclick = () => step(-1); $('nx').onclick = () => step(1); addEventListener('keydown', e => { if (e.key !== 'Escape') return; stop(); if (SEL || SEC) go(''); });
  const start = () => { const h = location.hash.slice(1); go(BY[h] ? h : ''); };
  // 檢查與截圖用
  window.TOUR = { get live() { return LIVE; }, get sel() { return SEL; }, get rects() { return R; }, go, tool, measureTo: async id => { const f = BY[id], o = {}; for (const [t, d, sel, text] of f.to || []) { const r = await send(d, 'rects', [{ sel, text }]); const z = dz(f, d); if (r && r[0]) o[id + '>' + t] = [r[0].x, r[0].y, r[0].w, r[0].h].map(v => Math.round(v * z)); } return o; }, run: (id, i) => job(a => run(a, id, i)) };
  if (SHOT) { document.body.classList.add('shot'); go(SHOT); const d = Q.get('dev'); if (d) { front(d); setInterval(() => { document.title = LIVE ? 'ready' : 'wait'; }, 50); } } else { addEventListener('hashchange', start); start(); }
})();
