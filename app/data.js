/* 展示版的虛構資料：先跑系統自己的「初始化」，再放進示範的地點、帳號和一年份的求助紀錄。 */
(function () {
  'use strict';
  const W = window.WORLD;
  const ROOMS = [
    // 代碼, 名稱, 空間類型, 位置, 每月約幾件
    ['DEMOstudio', '攝影棚 A', '攝影棚', '創意大樓 2F', 9],
    ['DEMOrecord', '錄音間 1', '錄音間', '創意大樓 2F', 12],
    ['DEMOmedia1', '教材自製室', '自製室', '圖書館 3F', 8],
    ['DEMOclass1', '電腦教室 301', '教室', '教學大樓 3F', 14],
    ['DEMOstudy1', '自學空間', '自學空間', '圖書館 1F', 6]
  ];
  const TYPE = {
    攝影棚: { w: '歡迎使用攝影棚，遇到燈光、相機或錄影的問題，請按下方按鈕。', c: ['燈光', '相機', '提詞機', '錄影軟體', '其他'], p: [5, 4, 3, 3, 1] },
    錄音間: { w: '歡迎使用錄音間，遇到麥克風、耳機或錄音軟體的問題，請按下方按鈕。', c: ['麥克風', '耳機', '錄音軟體', '電腦', '其他'], p: [7, 3, 4, 2, 1] },
    自製室: { w: '歡迎使用自製室，遇到電腦、軟體或設備的問題，請按下方按鈕。', c: ['電腦', '軟體', '螢幕', '網路', '其他'], p: [4, 6, 2, 2, 1] },
    教室: { w: '歡迎使用教室，遇到投影、音響或電腦的問題，請按下方按鈕。', c: ['投影機', '麥克風', '電腦', '網路', '其他'], p: [8, 4, 3, 2, 1] },
    自學空間: { w: '歡迎使用自學空間，遇到電腦、耳機或網路的問題，請按下方按鈕。', c: ['電腦', '耳機', '網路', '座位設備', '其他'], p: [4, 2, 4, 2, 1] }
  };
  // 固定種子的亂數：每次打開資料都一樣
  let seed = 20261222; const rnd = () => { seed = (seed * 1103515245 + 12345) % 2147483648; return seed / 2147483648; };
  const pick = (a, w) => { let t = w.reduce((x, y) => x + y, 0) * rnd(); for (let i = 0; i < a.length; i++) { t -= w[i]; if (t < 0) return a[i]; } return a[0]; };

  W.begin(); W.menu('setup');
  const S = n => W.sheets[n], put = (n, rows) => { const d = S(n)._d; d.length = 1; rows.forEach(r => d.push(r)); };
  put('房間', ROOMS.map(r => [r[0], r[1], r[2], r[3], '是', TYPE[r[2]].w, TYPE[r[2]].c.join('、'), '全手動', '4827', '']));
  put('帳號', [['admin', '小林', '管理者', '是', '2026-12-22 09:02', '2026-03-02 10:15'], ['desk', '小陳', '值班人員', '是', '2026-12-22 13:01', '2026-03-02 10:20']]);
  S('帳號')._d[0][7] = '新增帳號、重設密碼請用選單「求助系統」；停用請把「啟用」改成「否」';
  put('自行排錯', [['全部', '全部', '確認設備電源已開啟\n重新插拔連接線\n關機十秒後重新開機，再試一次']]);
  const set = { 網頁網址: 'https://example.com/help/exec', 通知信箱: 'service@example.com', 自行排錯: '開', 'Teams 通知': '開', 'Email 通知': '開', 密碼連動: '是', 共用密碼模式: '全手動', 共用密碼: '4827' };
  S('設定')._d.forEach(r => { if (r[0] in set) r[1] = set[r[0]]; });
  [['頁首文字', '數位學習中心', '顯示在 logo 旁的文字，例如中心名稱，可留白'], ['頁尾內容', '數位學習中心｜分機 1234\n創意大樓 2F 服務台', '每行一段；網址與 Email 會自動變成連結'], ['深色模式', '淺色', '自動：跟隨手機或電腦設定；淺色、深色：固定使用'], ['背景色', '#fafaf7', '淺色模式的背景色'], ['背景色（深色）', '#121212', '深色模式的背景色']].forEach(r => S('設定')._d.push(r));

  // 一年份的求助紀錄（寒暑假較少）
  const SEASON = { 1: .7, 2: .35, 3: 1.05, 4: 1.15, 5: 1.25, 6: .95, 7: .3, 8: .3, 9: 1.1, 10: 1.25, 11: 1.2, 12: 1.15 };
  const NOTE = ['', '', '', '', '', '', '重新選擇輸入裝置後正常', '更換連接線', '協助重新登入', '電池沒電，已更換', '延長線開關沒開', '已回報廠商檢修'];
  const at = (y, m, d, h, i, s) => Date.UTC(y, m - 1, d, h - 8, i, s), ts = t => W.fmt(new Date(t), 'yyyy-MM-dd HH:mm:ss'), rows = [];
  for (let k = 0; k < 13; k++) {
    const y = k ? 2026 : 2025, m = k || 12, last = k === 12 ? 21 : new Date(Date.UTC(y, m, 0)).getUTCDate();
    ROOMS.forEach(r => {
      const n = Math.max(1, Math.round(r[4] * SEASON[m] * (.8 + rnd() * .4) * (k === 12 ? .72 : 1)));
      for (let i = 0; i < n; i++) {
        let d; do { d = 1 + Math.floor(rnd() * last); } while ([0, 6].includes(new Date(Date.UTC(y, m - 1, d)).getUTCDay()));
        const t = at(y, m, d, 9 + Math.floor(rnd() * 8), Math.floor(rnd() * 60), Math.floor(rnd() * 60)), q = TYPE[r[2]];
        rows.push({ t, r, cat: pick(q.c, q.p), x: rnd() });
      }
    });
  }
  rows.sort((a, b) => a.t - b.t);
  const cnt = {};
  put('求助紀錄', rows.map(o => {
    const day = W.fmt(new Date(o.t), 'yyyyMMdd'); cnt[day] = (cnt[day] || 0) + 1;
    const id = day + '-' + String(cnt[day]).padStart(3, '0'), head = [id, W.fmt(new Date(o.t), 'yyyy-MM'), o.r[1], o.r[2], o.cat, ts(o.t)], tip = rnd() < .8 ? '是' : '';
    if (o.x < .2) return head.concat(['', '', '', '自行排除', '', '', '是', '', '', '', '']);
    const nt = 'Teams 已發送；Email 已寄出', by = rnd() < .62 ? '小陳' : '小林';
    if (o.x < .25) { const s = 60 + Math.floor(rnd() * 200); return head.concat([ts(o.t + s * 1e3), Math.round(s / 6) / 10, Math.floor(s / 60) + ' 分 ' + s % 60 + ' 秒', '使用者取消', '（使用者）', '', tip, nt, '', '', '']); }
    if (o.x < .256) return head.concat(['', '', '', '逾時未結案', '（系統自動）', '', tip, nt, '', '', '']);
    const go = 30 + Math.floor(rnd() * rnd() * 420), long = o.x > .985, s = go + 150 + Math.floor(rnd() * 620) + (long ? 1500 : 0), min = Math.round(s / 6) / 10;
    return head.concat([ts(o.t + s * 1e3), min, Math.floor(s / 60) + ' 分 ' + s % 60 + ' 秒', '已處理', by, min >= 30 ? '是' : '', tip, nt, NOTE[Math.floor(rnd() * NOTE.length)], ts(o.t + go * 1e3), Math.round(go / 6) / 10]);
  }));
  put('設定紀錄', [['2026-12-01 09:12:40', '全部', '等候過久分鐘', '20', '30', '辦公頁', '小林'], ['2026-12-03 10:05:11', '錄音間 1', '地點資料', '', '已更新', '辦公頁', '小林'], ['2026-12-10 08:55:02', '全部', '共用密碼', '', '已變更', '辦公頁', '小林'], ['2026-12-15 16:30:27', '全部', '自行排錯', '關', '開', '辦公頁', '小林']]);

  // 近 30 天的異常紀錄、帳號密碼、Teams 網址（都是假的）
  const P = W.G.PropertiesService.getScriptProperties(), ev = (d, o) => P.setProperty('EV_' + d, JSON.stringify(o));
  ev('20261221', { '錄音間 1|密碼錯誤': { r: '錄音間 1', e: '密碼錯誤', n: 3, f: '10:12', l: '10:13', m: '第 3 次' } });
  ev('20261217', { '電腦教室 301|逾時未結案': { r: '電腦教室 301', e: '逾時未結案', n: 1, f: '08:31', l: '08:31', m: '2026-12-16 16:40 的求助沒有按「已處理」，隔天自動結案' } });
  ev('20261209', { '全部|登入失敗': { r: '全部', e: '登入失敗', n: 2, f: '09:01', l: '09:02', m: '帳號：admin' }, '攝影棚 A|鎖定': { r: '攝影棚 A', e: '鎖定', n: 1, f: '15:20', l: '15:20', m: '連續錯誤 5 次，鎖定 15 分鐘' } });
  P.setProperty('TEAMS_URL', 'https://demo.logic.azure.com/workflows/example-demo01');
  W.call('setUserPw_', 'admin', 'demo1234'); W.call('setUserPw_', 'desk', 'demo1234');
  W.G.CacheService.getScriptCache(); W.save(); W.reset();
})();
