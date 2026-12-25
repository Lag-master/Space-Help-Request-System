/* 展示版：在瀏覽器裡模擬 Google Apps Script 環境，讓 install/code.gs 直接執行在虛構資料上。
   試算表、快取、設定值都只存在這個分頁的記憶體裡，重新整理就還原。不會寄信，也不會連到 Teams。 */
(function () {
  'use strict';
  const utf8 = s => Array.from(new TextEncoder().encode(String(s)));
  const signed = a => a.map(b => (b > 127 ? b - 256 : b));
  function sha256(bytes) {
    const K = [0x428a2f98, 0x71374491, 0xb5c0fbcf, 0xe9b5dba5, 0x3956c25b, 0x59f111f1, 0x923f82a4, 0xab1c5ed5, 0xd807aa98, 0x12835b01, 0x243185be, 0x550c7dc3, 0x72be5d74, 0x80deb1fe, 0x9bdc06a7, 0xc19bf174,
      0xe49b69c1, 0xefbe4786, 0x0fc19dc6, 0x240ca1cc, 0x2de92c6f, 0x4a7484aa, 0x5cb0a9dc, 0x76f988da, 0x983e5152, 0xa831c66d, 0xb00327c8, 0xbf597fc7, 0xc6e00bf3, 0xd5a79147, 0x06ca6351, 0x14292967,
      0x27b70a85, 0x2e1b2138, 0x4d2c6dfc, 0x53380d13, 0x650a7354, 0x766a0abb, 0x81c2c92e, 0x92722c85, 0xa2bfe8a1, 0xa81a664b, 0xc24b8b70, 0xc76c51a3, 0xd192e819, 0xd6990624, 0xf40e3585, 0x106aa070,
      0x19a4c116, 0x1e376c08, 0x2748774c, 0x34b0bcb5, 0x391c0cb3, 0x4ed8aa4a, 0x5b9cca4f, 0x682e6ff3, 0x748f82ee, 0x78a5636f, 0x84c87814, 0x8cc70208, 0x90befffa, 0xa4506ceb, 0xbef9a3f7, 0xc67178f2];
    const H = [0x6a09e667, 0xbb67ae85, 0x3c6ef372, 0xa54ff53a, 0x510e527f, 0x9b05688c, 0x1f83d9ab, 0x5be0cd19];
    const n = bytes.length, m = bytes.slice();
    m.push(0x80); while (m.length % 64 !== 56) m.push(0);
    const bl = n * 8; const hi = Math.floor(bl / 4294967296), lo = bl >>> 0;
    m.push((hi >>> 24) & 255, (hi >>> 16) & 255, (hi >>> 8) & 255, hi & 255, (lo >>> 24) & 255, (lo >>> 16) & 255, (lo >>> 8) & 255, lo & 255);
    const R = (x, k) => (x >>> k) | (x << (32 - k));
    for (let o = 0; o < m.length; o += 64) {
      const W = [];
      for (let i = 0; i < 64; i++) {
        if (i < 16) W[i] = (m[o + i * 4] << 24) | (m[o + i * 4 + 1] << 16) | (m[o + i * 4 + 2] << 8) | m[o + i * 4 + 3];
        else { const s0 = R(W[i - 15], 7) ^ R(W[i - 15], 18) ^ (W[i - 15] >>> 3), s1 = R(W[i - 2], 17) ^ R(W[i - 2], 19) ^ (W[i - 2] >>> 10); W[i] = (W[i - 16] + s0 + W[i - 7] + s1) | 0; }
      }
      let [a, b, c, d, e, f, g, h] = H;
      for (let i = 0; i < 64; i++) {
        const t1 = (h + (R(e, 6) ^ R(e, 11) ^ R(e, 25)) + ((e & f) ^ (~e & g)) + K[i] + W[i]) | 0;
        const t2 = ((R(a, 2) ^ R(a, 13) ^ R(a, 22)) + ((a & b) ^ (a & c) ^ (b & c))) | 0;
        h = g; g = f; f = e; e = (d + t1) | 0; d = c; c = b; b = a; a = (t1 + t2) | 0;
      }
      [a, b, c, d, e, f, g, h].forEach((v, i) => { H[i] = (H[i] + v) | 0; });
    }
    const out = []; H.forEach(v => out.push((v >>> 24) & 255, (v >>> 16) & 255, (v >>> 8) & 255, v & 255));
    return out;
  }

  function hmac(msg, key) {
    let k = utf8(key); if (k.length > 64) k = sha256(k); while (k.length < 64) k.push(0);
    return sha256(k.map(x => x ^ 0x5c).concat(sha256(k.map(x => x ^ 0x36).concat(utf8(msg)))));
  }
  const b64 = a => btoa(String.fromCharCode.apply(null, a.map(x => x & 255)));

  // ---------- 時鐘：固定從一個上班日下午開始，之後照實際時間走；skip 可以快轉 ----------
  const RealDate = Date, BASE = RealDate.parse('2026-12-22T14:20:00+08:00');
  let T0 = RealDate.now(), SKIP = 0;
  const now = () => BASE + SKIP + (RealDate.now() - T0);
  class FakeDate extends RealDate {
    constructor(...a) { if (a.length) super(...a); else super(now()); }
    static now() { return now(); }
  }
  const pad = n => String(n).padStart(2, '0');
  const fmt = (d, f) => { const t = new RealDate(d.getTime() + 288e5), v = { yyyy: t.getUTCFullYear(), MM: pad(t.getUTCMonth() + 1), dd: pad(t.getUTCDate()), HH: pad(t.getUTCHours()), mm: pad(t.getUTCMinutes()), ss: pad(t.getUTCSeconds()) }; return f.replace(/yyyy|MM|dd|HH|mm|ss/g, k => v[k]); };

  // ---------- 試算表 ----------
  let sheets = {}, order = [], cache = new Map(), props = new Map(), mails = [], teams = [], dialog = null, menu = false, onNotice = null;
  const col = s => s.split('').reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
  function mkSheet(name, data) {
    const d = (data || []).map(r => (r || []).slice()), blank = v => v === '' || v == null;
    let S;
    const lastRow = () => { let n = d.length; while (n > 0 && (d[n - 1] || []).every(blank)) n--; return n; };
    const lastCol = () => { let m = 0; d.forEach(r => { let k = r.length; while (k > 0 && blank(r[k - 1])) k--; m = Math.max(m, k); }); return m; };
    const maxRows = () => Math.max(d.length, 200);
    function rng(r, c, nr, nc) {
      const each = f => { for (let i = 0; i < nr; i++) for (let j = 0; j < nc; j++) f(r - 1 + i, c - 1 + j, i, j); };
      const read = f => { const o = []; for (let i = 0; i < nr; i++) { const row = []; for (let j = 0; j < nc; j++) { const v = (d[r - 1 + i] || [])[c - 1 + j]; row.push(f(v == null ? '' : v)); } o.push(row); } return o; };
      const write = v => each((y, x, i, j) => { while (d.length <= y) d.push([]); const row = d[y], q = v(i, j); while (row.length < x) row.push(''); row[x] = typeof q === 'string' && q[0] === "'" ? q.slice(1) : q; });
      const R = {
        getRow: () => r, getColumn: () => c, getNumRows: () => nr, getNumColumns: () => nc, getLastRow: () => r + nr - 1, getLastColumn: () => c + nc - 1, getSheet: () => S, getA1Notation: () => 'R' + r + 'C' + c,
        getValues: () => read(v => v), getDisplayValues: () => read(v => String(v)), getValue: () => read(v => v)[0][0],
        setValues: v => { write((i, j) => v[i][j]); return P; }, setValue: x => { write(() => x); return P; }, setFormula: x => { write(() => x); return P; },
        clearContent: () => { each((y, x) => { if (d[y]) d[y][x] = ''; }); return P; }
      };
      const P = new Proxy(R, { get: (t, k) => (k in t ? t[k] : () => P) });
      return P;
    }
    const base = {
      getName: () => name, setName: n => { const i = order.indexOf(name); delete sheets[name]; name = n; sheets[n] = S; order[i] = n; return S; },
      getLastRow: lastRow, getLastColumn: lastCol, getMaxRows: maxRows, getMaxColumns: () => Math.max(lastCol(), 1),
      getDataRange: () => rng(1, 1, Math.max(1, lastRow()), Math.max(1, lastCol())),
      getRange: (r, c, nr, nc) => { if (typeof r === 'string') { const m = r.match(/^([A-Z]+):([A-Z]+)$/); return rng(1, col(m[1]), maxRows(), col(m[2]) - col(m[1]) + 1); } return rng(r, c, nr || 1, nc || 1); },
      appendRow: a => { const n = lastRow(); d.length = n; d.push(a.map(x => (typeof x === 'string' && x[0] === "'" ? x.slice(1) : x))); return S; },
      deleteRow: r => { d.splice(r - 1, 1); return S; }, deleteRows: (r, n) => { d.splice(r - 1, n); return S; }, insertRowAfter: () => S,
      deleteColumn: c => { d.forEach(r => r.splice(c - 1, 1)); return S; }, deleteColumns: () => S,
      moveColumns: (R, to) => { const c = R.getColumn(); d.forEach(r => { const [v] = r.splice(c - 1, 1); r.splice(to - 1 - (to > c ? 1 : 0), 0, v); }); return S; },
      clear: () => { d.length = 0; return S; }, getCharts: () => [], getProtections: () => [], _d: d
    };
    S = new Proxy(base, { get: (t, k) => (k in t ? t[k] : () => S) });
    return S;
  }
  const BOOK = {
    getId: () => 'demo', getName: () => '求助系統', rename: () => {}, getSpreadsheetTimeZone: () => 'Asia/Taipei', setSpreadsheetTimeZone: () => {},
    getSheetByName: n => sheets[n] || null, insertSheet: n => { order.push(n); return (sheets[n] = mkSheet(n)); }, getSheets: () => order.map(n => sheets[n]),
    deleteSheet: s => { const n = s.getName(); delete sheets[n]; order = order.filter(x => x !== n); }, setActiveSheet: s => { BOOK._a = s.getName(); },
    moveActiveSheet: i => { order = order.filter(x => x !== BOOK._a); order.splice(i - 1, 0, BOOK._a); }, toast: () => {}
  };
  const chain = () => { const p = new Proxy({}, { get: () => () => p }); return p; };
  const page = html => { const o = { getContent: () => html, setTitle: t => { o.title = t; return o; }, addMetaTag: () => o, setWidth: w => { o.w = w; return o; }, setHeight: h => { o.h = h; return o; } }; return o; };
  // 自動翻譯：展示版不連 Google 翻譯，只認得示範資料會用到的句子
  const DICT = { '數位學習中心': 'Digital Learning Center', '分機 1234': 'Ext. 1234', '數位學習中心｜分機 1234': 'Digital Learning Center | Ext. 1234', '創意大樓 2F 服務台': 'Service desk, Creative Building 2F', '攝影棚 A': 'Studio A', '錄音間 1': 'Recording Booth 1', '教材自製室': 'Media Lab', '電腦教室 301': 'Computer Classroom 301', '自學空間': 'Self-study Area', '創意大樓 2F': 'Creative Building 2F', '圖書館 3F': 'Library 3F', '圖書館 1F': 'Library 1F', '教學大樓 3F': 'Teaching Building 3F' };

  const G = {
    Date: FakeDate,
    SpreadsheetApp: {
      getActive: () => BOOK, getActiveSpreadsheet: () => BOOK, openById: () => BOOK, flush: () => {}, newDataValidation: chain, newConditionalFormatRule: chain, BorderStyle: {}, ProtectionType: {},
      getUi: () => {
        if (!menu) throw new Error('Cannot call SpreadsheetApp.getUi() from this context.');
        const ui = { ButtonSet: { OK: 'OK', YES_NO: 'YN' }, Button: { YES: 'YES', OK: 'OK' }, alert: (a, b) => { dialog = { title: a, text: typeof b === 'string' ? b : '' }; return 'YES'; }, showModalDialog: (h, t) => { dialog = { title: t, html: h.getContent(), w: h.w, h: h.h }; } };
        return ui;
      }
    },
    CacheService: { getScriptCache: () => ({
      get: k => { const v = cache.get(k); if (!v) return null; if (v.e < now()) { cache.delete(k); return null; } return v.v; }, put: (k, v, s) => { cache.set(k, { v: String(v), e: now() + (s || 600) * 1000 }); },
      remove: k => { cache.delete(k); }, removeAll: a => a.forEach(k => cache.delete(k)),
      getAll: ks => { const o = {}; ks.forEach(k => { const v = cache.get(k); if (v && v.e >= now()) o[k] = v.v; }); return o; } }) },
    PropertiesService: { getScriptProperties: () => ({ getProperty: k => (props.has(k) ? props.get(k) : null), setProperty: (k, v) => { props.set(k, String(v)); }, deleteProperty: k => { props.delete(k); }, getKeys: () => [...props.keys()], getProperties: () => Object.fromEntries(props) }) },
    LockService: { getScriptLock: () => ({ waitLock: () => {}, tryLock: () => true, releaseLock: () => {} }) },
    Session: { getEffectiveUser: () => ({ getEmail: () => 'service@example.com' }) },
    ScriptApp: { getService: () => ({ getUrl: () => '' }) },
    HtmlService: { createHtmlOutputFromFile: n => page(window.PAGES[n]), createHtmlOutput: page },
    MailApp: { getRemainingDailyQuota: () => 100, sendEmail: o => { const m = { to: o.to, subject: o.subject, body: o.body, at: fmt(new FakeDate(), 'HH:mm') }; mails.push(m); if (onNotice) onNotice('mail', m); } },
    UrlFetchApp: { fetch: (u, o) => { const c = JSON.parse(o.payload).attachments[0].content.body.map(x => x.text), m = { lines: c, at: fmt(new FakeDate(), 'HH:mm') }; teams.push(m); if (onNotice) onNotice('teams', m); return { getResponseCode: () => 202 }; } },
    LanguageApp: { translate: s => DICT[s] || 'English text from Google Translate' },
    Utilities: {
      DigestAlgorithm: { SHA_256: 'sha256' }, computeDigest: (a, s) => signed(sha256(utf8(s))), computeHmacSha256Signature: (v, k) => signed(hmac(v, k)),
      base64Encode: b64, base64EncodeWebSafe: a => b64(a).replace(/\+/g, '-').replace(/\//g, '_'),
      getUuid: () => 'xxxxxxxx-xxxx-4xxx-8xxx-xxxxxxxxxxxx'.replace(/x/g, () => (Math.random() * 16 | 0).toString(16)), formatDate: (d, tz, f) => fmt(d, f)
    }
  };

  let SNAP = null;
  const gas = () => window.makeGAS(G);
  window.WORLD = {
    G, fmt, now, BASE, get skip() { return SKIP; }, get sheets() { return sheets; }, get order() { return order; }, get mails() { return mails; }, get teams() { return teams; }, set onNotice(f) { onNotice = f; },
    // 執行一個伺服器函式，和 Apps Script 一樣每次都是全新的執行
    call: (fn, ...a) => { const g = gas(); if (typeof g[fn] !== 'function') throw new Error('Script function not found: ' + fn); const r = g[fn](...JSON.parse(JSON.stringify(a))); return r === undefined ? null : JSON.parse(JSON.stringify(r)); },
    page: p => gas().doGet({ parameter: p }).getContent(),
    // 從試算表選單執行：這時才有對話框可用
    menu: (fn, ...a) => { menu = true; dialog = null; try { const r = gas()[fn](...a); return { r, dialog }; } finally { menu = false; } },
    // 在試算表直接改一格，照樣觸發 onEdit
    edit: (n, r, c, v) => { const s = sheets[n], old = s.getRange(r, c).getValue(); s.getRange(r, c).setValue(v); gas().onEdit({ range: s.getRange(r, c), value: v, oldValue: old }); },
    skipMs: ms => { SKIP += ms; },
    begin: () => { sheets = {}; order = []; cache = new Map(); props = new Map(); mails = []; teams = []; SKIP = 0; T0 = RealDate.now(); },
    save: () => { SNAP = { s: order.map(n => [n, JSON.stringify(sheets[n]._d)]), p: [...props] }; },
    reset: () => { sheets = {}; order = SNAP.s.map(x => x[0]); SNAP.s.forEach(([n, d]) => { sheets[n] = mkSheet(n, JSON.parse(d)); }); cache = new Map(); props = new Map(SNAP.p); mails = []; teams = []; SKIP = 0; T0 = RealDate.now(); }
  };
})();