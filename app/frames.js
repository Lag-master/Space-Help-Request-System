/* 展示站的畫面清單。
   k：b 手機＋辦公頁並排、p 手機、o 辦公頁、s 試算表／通知／報表
   pre：先在示範後端做的事；set：載入後在畫面上做的事；to：從哪個按鈕拉線到哪個畫面 [目標, 裝置, 選擇器, 文字, 走法]
   notes：標註 [左右, 裝置, 選擇器, 文字, 標題, 說明, 示範動作或前往的畫面, 按鈕文字, 前往前要做的事] */
(function () {
  'use strict';
  const REC = 'DEMOrecord', STU = 'DEMOstudio', CLA = 'DEMOclass1', sleep = ms => new Promise(r => setTimeout(r, ms));
  const HELP = '[data-act="help"]', CAT = '[data-act="cat"]', GO = '#hero [data-act="go"]', DONE = '#hero [data-act="resolve"]';
  const keys = async (a, s) => { for (const c of s) await a.P.click(`.key[data-k="${c}"]`); await a.idle(); };
  // 新畫面剛出現時，手機頁會先擋住太快的連點，所以要等一下
  const tap = async (a, sel, text) => { await sleep(520); await a.P.ev('tap', { sel, text }); };
  const save = async a => { await a.O.click('[data-act="saveall"]'); await a.idle(); };
  const block = id => a => a.O.ev('into', { sel: id, block: 'start' });
  const idleRoom = (id, n, room, d1, d2) => ({ id, n, k: 'p', room, notes: [
    ['L', 'P', '#view svg', '', '專屬插圖', d1], ['R', 'P', HELP, '', '常見問題', d2, async a => { await a.P.click(HELP); }, '看問題選項']] });

  window.FRAMES = [
    // ---------- 一次求助，從頭到尾 ----------
    { id: 'h1', n: '平常的畫面', k: 'b', room: REC, to: [['h2', 'P', HELP, '', 'under']], notes: [
      ['L', 'P', '#nm', '', '一個空間一個 QR code', '掃門口的 QR code 就會打開，不用安裝，也不用登入。'],
      ['L', 'P', '#view svg', '', '空間的插圖', '每種空間不一樣，方便確認有沒有掃錯。'],
      ['L', 'P', HELP, '', '我需要協助', '遇到問題就按這裡。', 'h2'],
      ['R', 'O', '#hero', '', '辦公電腦開著這一頁', '沒有人求助時很安靜，大約每 4 秒自動更新。'],
      ['R', 'O', '#rows', '', '所有空間', '哪一間有狀況，一眼看完。']] },
    { id: 'h2', n: '選問題類型', k: 'b', room: REC, set: a => a.P.ev('tap', { sel: HELP }), to: [['h3', 'P', CAT, '麥克風', 'under']], notes: [
      ['L', 'P', CAT, '麥克風', '選最接近的一項', '工作人員出發前就知道要帶什麼。', 'h3'],
      ['L', 'P', '#auto', '', '15 秒沒有選', '會直接送出，不用怕選錯。'],
      ['L', 'P', '[data-act="back"]', '', '返回', '按錯了可以退回去。', 'h1'],
      ['R', 'O', '#hero', '', '還沒有送出', '這時候辦公頁不會有反應。']] },
    { id: 'h3', n: '先試試看', k: 'b', room: REC, set: async a => { await a.P.ev('tap', { sel: HELP }); await tap(a, CAT, '麥克風'); }, to: [['h4', 'P', '[data-act="tipsend"]', '', 'under']], notes: [
      ['L', 'P', '.steps', '', '排錯提示', '依剛才選的問題，列出可以自己檢查的步驟。'],
      ['L', 'P', '[data-act="tipsend"]', '', '仍需協助，送出', '試過還是不行，就送出求助。', 'h4'],
      ['L', 'P', '[data-act="solved"]', '', '問題解決了', '不用等人來，系統會記一筆「自行排除」。', async a => { await a.P.click('[data-act="solved"]'); await a.idle(); }, '按下去'],
      ['R', 'O', '.nav button', '設定', '可以不要這一步', '在「設定」關掉自行排錯，選完問題就直接送出。', 'd4']] },
    { id: 'h4', n: '求助送出，辦公頁變紅', k: 'b', room: REC, pre: s => { s.help(REC, '麥克風'); s.skip(2 * 6e4); }, to: [['h5', 'O', GO, '', ''], ['n1', 'O', '#hero .hn', '', 'up']], notes: [
      ['L', 'P', '.state', '', '已送出求助', '畫面會停在這裡，直到有人處理。'],
      ['L', 'P', '#wmin', '', '等了幾分鐘', '下方也會用過去的紀錄，估計通常多久有人到。'],
      ['L', 'P', '[data-act="cancel"]', '', '取消求助', '問題自己好了，按這裡通知辦公室不用來。', async a => { await a.P.click('[data-act="cancel"]'); await a.P.click('#askyes'); await a.idle(); }, '按取消'],
      ['L', 'P', '[data-act="recat"]', '', '更改類型', '選錯了可以重選，不用取消重來。', async a => { await a.P.click('[data-act="recat"]'); }, '更改類型'],
      ['R', 'O', '#hero .hn', '', '整塊變紅', '哪一間、什麼問題、等了多久，坐在位子上就看得到。'],
      ['R', 'O', GO, '', '我去處理', '出發前按一下，現場的人就知道有人要來了。', 'h5'],
      ['R', 'O', '#hero .hsub', '', '沒有人接手', '還沒人按「我去處理」，每過 5 分鐘會再通知一次。', async a => { a.skip(5 * 6e4); await sleep(2600); }, '快轉 5 分鐘']] },
    { id: 'h5', n: '工作人員正在前往', k: 'b', room: REC, pre: s => { s.help(REC, '麥克風'); s.skip(2 * 6e4); s.go(REC); s.skip(6e4); }, to: [['h6', 'O', DONE, '', '']], notes: [
      ['L', 'P', '.state', '', '現場同步更新', '求助的人看得到有人出發了，不用一直打電話問。'],
      ['L', 'P', '#view svg', '', '前往中', '換成工具箱，遠遠看也知道狀態變了。'],
      ['R', 'O', '#hero .hst', '', '誰正在前往', '其他同事也看得到，不會兩個人跑同一間。'],
      ['R', 'O', DONE, '', '已處理', '處理完按這裡，這次求助就結束。', 'h6'],
      ['R', 'O', '#hero [data-act="ungo"]', '', '取消前往', '臨時走不開時使用，只有本人看得到這個按鈕。', async a => { await a.O.click('#hero [data-act="ungo"]'); await a.idle(); }, '按取消前往']] },
    { id: 'h6', n: '處理完成', k: 'b', room: REC, pre: s => { s.help(REC, '麥克風'); s.skip(2 * 6e4); s.go(REC); s.skip(6e4); }, set: async a => { await a.O.ev('tap', { sel: DONE }); await a.idle(); for (let i = 0; i < 12 && !(await a.P.ev('has', { sel: '.state', text: '工作人員已處理' })); i++) { await a.P.ev('again'); await sleep(200); } }, notes: [
      ['L', 'P', '#view .state', '', '回到待機', '先顯示「已處理」，幾秒後就能給下一個人用。'],
      ['L', 'P', '#nm', '', '間隔 30 秒', '剛結束時不能馬上再按，避免誤觸。秒數可以改。', 'd8'],
      ['R', 'O', '#hero', '', '紅色消失', '辦公頁恢復成平常的樣子。'],
      ['R', 'O', '.nav button', '統計', '自動留下紀錄', '開始、接手、結束的時間都會存起來。', 'c2']] },

    // ---------- 手機頁的其他狀況 ----------
    { id: 'p1', n: '輸入門口密碼', k: 'p', room: REC, pin: true, to: [['p2', 'P', '.key', '2', '']], notes: [
      ['L', 'P', '#cells', '', '4 位數密碼', '寫在門口，只有在現場的人看得到。不想用也能關掉。', 'd6'],
      ['R', 'P', '.key', '5', '輸入正確', '手機會記住，換密碼前不用再輸入。', a => keys(a, '4827'), '輸入 4827'],
      ['R', 'P', '#msg', '', '輸入錯誤', '會說還可以試幾次。', a => keys(a, '1111'), '輸入 1111']] },
    { id: 'p2', n: '輸錯太多次', k: 'p', room: REC, pin: true, pre: s => { for (let i = 0; i < 5; i++) s.verify(REC, '0000'); }, notes: [
      ['L', 'P', '#lockt', '', '暫時鎖定', '連錯 5 次鎖 5 分鐘，次數和時間都能改。', 'd8'],
      ['R', 'P', '.bfoot', '', '聯絡方式', '真的很急，可以改打頁面下方的分機。']] },
    { id: 'p3', n: '自己排除了', k: 'p', room: REC, set: async a => { await a.P.ev('tap', { sel: HELP }); await tap(a, CAT, '耳機'); await tap(a, '[data-act="solved"]'); await a.idle(); }, notes: [
      ['L', 'P', '.state', '', '不用等人來', '不會通知任何人。'],
      ['R', 'P', '[data-act="back"]', '', '回到首頁', '之後有狀況，隨時可以再按。', async a => { await a.P.click('[data-act="back"]'); }, '回到首頁']] },
    { id: 'p4', n: '英文版', k: 'p', room: REC, lang: 'en', set: a => a.P.ev('tap', { sel: HELP }), notes: [
      ['L', 'P', '#langbtn', '', '中英切換', '手機不是中文時，會自動顯示英文。', async a => { await a.P.click('#langbtn'); }, '切換語言'],
      ['R', 'P', CAT, '', '自動翻譯', '翻得不好，可以在設定裡自己改。', 'd3']] },
    { id: 'p9', n: '暫停使用', k: 'p', room: STU, plain: true, pre: s => s.stop(STU), notes: [
      ['L', 'P', 'section', '', '地點停用時', '掃 QR code 會看到這一頁，不能送出求助。'],
      ['R', 'P', 'div > svg', '', '重新開放', '在「設定」把地點打開，原本的 QR code 就能再用。', 'd3']] },
    { id: 'p11', n: '不在服務時間', k: 'p', room: REC, pre: s => { s.set('服務時間', '週一至週五 08:00-17:00'); s.skip(3.5 * 36e5); }, notes: [
      ['L', 'P', '.hrs', '', '服務時間', '下班後和休息日不能送出求助，這裡會寫服務時間。', 'd7'],
      ['R', 'P', '.callus', '', '聯絡方式', '急著需要協助，可以直接打電話。']] },
    { id: 'p10', n: '網路中斷', k: 'p', room: REC, set: async a => { await a.P.ev('net', false); await a.P.ev('tap', { sel: HELP }); await tap(a, CAT, '麥克風'); await tap(a, '[data-act="tipsend"]'); await a.P.until('has', { sel: '[data-act="retry"]' }); }, notes: [
      ['L', 'P', '.state', '', '沒有網路', '會提醒求助可能沒有送出，不會讓人一直空等。'],
      ['L', 'P', '[data-act="retry"]', '', '重新連線', '網路恢復後按這裡。不按也會自動重試。', async a => { await a.P.ev('net', true); await a.P.click('[data-act="retry"]'); await a.idle(); }, '恢復網路並重試'],
      ['R', 'P', '.bfoot', '', '聯絡方式', '一直連不上，就改打頁面下方的分機。']] },
    idleRoom('p5', '攝影棚', STU, '攝影棚顯示相機。', '燈光、相機、提詞機和錄影軟體。'),
    idleRoom('p6', '自製室', 'DEMOmedia1', '自製室顯示電腦。', '電腦、軟體、螢幕和網路。'),
    idleRoom('p7', '教室', CLA, '教室顯示投影機。', '投影機、麥克風、電腦和網路。'),
    idleRoom('p8', '自學空間', 'DEMOstudy1', '自學空間顯示書本和檯燈。', '電腦、耳機、網路和座位設備。'),

    // ---------- 通知 ----------
    { id: 'n1', n: '同時送出的通知', k: 's', pre: s => s.help(REC, '麥克風'), view: 'notice', notes: [
      ['L', 'S', '.cd.ml', '', 'Email', '寄到設定好的信箱，最多 5 個。'],
      ['L', 'S', '.cd.dk', '', '桌面通知', '辦公頁開著時，電腦右下角會跳出來。Chrome 可能會擋下，請用響鈴、Email 或 Teams。'],
      ['R', 'S', '.cd.tm', '', 'Teams 頻道', '手機裝了 Teams，人不在座位也收得到。有人前往或取消前往，也會再傳一則。'],
      ['R', 'S', '#sN', '', '都能分開開關', '在辦公頁的「設定」調整，響鈴也在那裡。', 'd5']] },

    // ---------- 辦公頁 ----------
    { id: 'c1', n: '好幾間同時求助', k: 'o', view: 'monitor', pre: s => { s.help(CLA, '投影機'); s.skip(3 * 6e4); s.help(REC, '麥克風'); s.go(CLA, 'desk'); s.skip(1.2 * 6e4); s.help(STU, '燈光'); s.skip(6e4); }, set: a => a.O.ev('into', { sel: '#rows .row.going', block: 'end' }), notes: [
      ['L', 'O', '#hero .hn', '', '等最久的在最上面', '還沒有人去的優先，已經有人前往的排後面。'],
      ['L', 'O', '#rows .row.help', '攝影棚', '其他求助', '都列在下面，一樣可以按「我去處理」。', async a => { await a.O.click('#rows .row.help .act button', '我去處理'); await a.idle(); }, '按我去處理'],
      ['R', 'O', '#rows .row.going', '', '同事已經出發', '顯示是誰，不用再互相問。'],
      ['R', 'O', '#hero .hsub', '', '等太久會標出來', '超過 30 分鐘顯示「等候過久」，時間可以改。', 'd8']] },
    { id: 'c2', n: '統計', k: 'o', view: 'stats', to: [['c3', 'O', '[data-act="stx"][data-v="pdf"]', '', 'over']], notes: [
      ['L', 'O', '.stseg', '', '期間', '本月、近 3 個月、近 12 個月、年度，或自己選日期（一次最多一年）。', async a => { await a.O.click('.stseg button', '近 12 個月'); await a.idle(); }, '看近 12 個月'],
      ['L', 'O', '#stkpi', '', '六個數字', '件數、多久有人回應、多久處理完、有幾件等太久。'],
      ['L', 'O', '#sttrend', '', '趨勢', '哪個月特別忙，可以提早排人力。'],
      ['R', 'O', '#stloc', '', '只看一個地點', '下面所有數字會跟著換。', async a => { await a.O.cur('#stloc', { pick: '錄音間 1' }); await a.idle(); }, '選錄音間 1'],
      ['R', 'O', '[data-act="stx"][data-v="xlsx"]', '', '匯出 Excel', '把統計存成 Excel 檔。可以自己按按看。'],
      ['R', 'O', '[data-act="stx"][data-v="pdf"]', '', '下載 PDF 報表', '開會或結案報告可以直接用。', 'c3', '', null, true]] },
    { id: 'c4', n: '各地點與異常紀錄', k: 'o', view: 'stats', set: async a => { await a.O.until('has', { sel: '#stlocs .hb' }); await sleep(150); await a.O.ev('into', { sel: '#stlocs', block: 'start' }); await a.O.ev('into', { sel: '#stlocs .hb', block: 'nearest' }); }, notes: [
      ['L', 'O', '#stlocs', '', '各地點', '哪一間最常求助，平均多久有人到。', async a => { await a.O.click('#stlocs .hb', '攝影棚 A'); }, '點攝影棚 A'],
      ['R', 'O', '#stcats', '', '問題類型排行', '跟著左邊選的地點換，看得出該換什麼設備。'],
      ['R', 'O', '#stevents', '', '異常紀錄', '密碼一直輸錯、通知沒寄出、忘了按「已處理」都會列出來。']] },
    { id: 'c3', n: 'PDF 報表', k: 's', view: 'report', notes: [
      ['L', 'S', '.pg img', '', 'A4 報表', '件數、趨勢和各空間的問題類型。'],
      ['R', 'S', '.pg img:last-child', '', '跟著篩選走', '全部地點：每個空間一張圓餅圖。單一地點：列出完整的問題排行。', 'c2']] },
    { id: 'c5', n: '分享 QR code', k: 'o', view: 'share', notes: [
      ['L', 'O', '#sharearea img.qr', '', 'QR code', '每個空間一張。圖上是示範網址，掃了不會連到系統。'],
      ['R', 'O', '#sharearea a[download]', '', '下載', '印出來貼在門口。'],
      ['R', 'O', '[data-act="copy"]', '', '複製連結', '也可以直接把連結傳給使用的人。'],
      ['L', 'O', '#sharearea .shname', '', '改名不用重印', '空間改名字，原本的 QR code 還是能用。', 'd3']] },

    // ---------- 登入與設定 ----------
    { id: 'd1', n: '辦公頁登入', k: 'o', out: true, notes: [
      ['L', 'O', '#lid', '', '每人一個帳號', '紀錄上才看得出是誰處理的。', 'e2'],
      ['L', 'O', '#lpw', '', '連錯 5 次會鎖住', '先鎖 15 分鐘，再錯時間會加倍。'],
      ['R', 'O', '#lbtn', '', '管理者', '所有功能都能用，包含修改設定。', async a => { await a.O.type('#lid', 'admin'); await a.O.type('#lpw', 'demo1234'); await a.O.click('#lbtn'); await a.idle(); }, '用管理者登入', null, false, true],
      ['R', 'O', '#loginf', '', '值班人員', '只有監看、統計、分享，和自己電腦的響鈴、桌面通知。', async a => { await a.O.type('#lid', 'desk'); await a.O.type('#lpw', 'demo1234'); await a.O.click('#lbtn'); await a.idle(); await sleep(500); await a.O.click('.nav button', '設定'); }, '用值班人員登入', null, false, true],
      ['L', 'O', '#login .note', '', '記住 30 天', '公用電腦用完記得按登出。']] },
    { id: 'd2', n: '外觀', k: 'o', view: 'settings', set: block('#s-look'), notes: [
      ['L', 'O', '#b_logo', '', '單位 Logo', '貼上圖片連結。放在雲端硬碟的圖要先開共用。深色模式可以另外放一張。'],
      ['L', 'O', '#b_head', '', '頁首文字', '改了會先在這裡預覽。', async a => { await a.O.type('#b_head', '影音服務中心'); }, '改名稱'],
      ['R', 'O', '#b_theme', '', '深色模式', '可以固定，也可以跟著手機切換。', async a => { await a.O.click('#b_theme button', '深色'); }, '切成深色'],
      ['R', 'O', '#b_foot', '', '頁尾聯絡方式', '斷線或鎖定時，會請使用者改打這裡的電話。'],
      ['R', 'O', '#savebar', '', '記得儲存', '改完按下方的「儲存」，手機頁才會套用。不想改了，按「放棄變更」。', async a => { if (!(await a.O.ev('has', { sel: 'body.sbon' }))) await a.O.type('#b_head', '影音服務中心'); await save(a); }, '改名並儲存'],
      ['L', 'O', '.colors', '', '背景色', '淺色、深色各設一種，文字顏色會自動跟著換。', async a => { await a.O.cur('#b_bg', { pick: '#e4eef4' }); }, '換成淡藍色']] },
    { id: 'd3', n: '地點', k: 'o', view: 'settings', set: block('#s-rooms'), notes: [
      ['L', 'O', '#roomsarea .sw', '', '啟用／停用', '整修時先停用，掃 QR code 會看到「暫停使用」。', async a => { await a.O.click('#roomsarea .sw'); await a.idle(); }, '停用攝影棚 A'],
      ['L', 'O', '#r_cats_DEMOstudio', '', '問題選項', '用頓號分開，最多 10 個。'],
      ['L', 'O', '#e_wel_DEMOstudio', '', '英文', '灰色字是自動翻譯，自己填的優先。沒看到這一欄，就勾選上方的「顯示英文欄位」。'],
      ['R', 'O', '#r_type_DEMOstudio', '', '空間類型', '決定動畫、預設的問題和排錯提示。'],
      ['R', 'O', '[data-act="newroom"]', '', '新增地點', '新增後到「分享」拿 QR code。', async a => { await a.O.click('[data-act="newroom"]'); await sleep(300); await a.O.type('#newroom', '剪輯室'); await a.O.cur('#newtype', { pick: '自製室' }); await a.O.click('[data-act="addroom"]'); await a.idle(); }, '新增剪輯室'],
      ['R', 'O', '#r_wel_DEMOstudio', '', '歡迎提示', '顯示在手機頁首頁，按鈕的上方。']] },
    { id: 'd4', n: '自行排錯', k: 'o', view: 'settings', set: async a => { await a.O.ev('into', { sel: '#s-self', block: 'start' }); await a.O.ev('fill', { sel: '#tipsel', v: REC }); }, notes: [
      ['L', 'O', '#tipsel', '', '先選地點', '每個地點可以寫不一樣的步驟。', async a => { await a.O.cur('#tipsel', { pick: CLA }); }, '選電腦教室 301'],
      ['L', 'O', '#r_tips_DEMOrecord .tipv', '', '每種問題的步驟', '一行一個步驟。已經有建議內容，改成你們的設備會更準。', async a => { await a.O.ev('fill', { sel: '#tipsel', v: REC }); await a.O.click('#r_tips_DEMOrecord [data-act="tipedit"]'); await a.O.type('#r_tips_DEMOrecord .tip textarea:not(.en)', '確認錄音介面的紅燈有亮\n麥克風線插在 1 號孔\n仍沒有聲音就送出求助'); await save(a); }, '改步驟並儲存'],
      ['R', 'O', '#r_tips_DEMOrecord .tb', '', '系統建議或自己寫的', '按「改回系統建議」就會恢復。'],
      ['R', 'O', '#selfarea .sw', '', '整個關掉', '關掉後，選完問題就直接送出。', async a => { await a.O.click('#selfarea .sw'); await a.idle(); }, '關閉自行排錯']] },
    { id: 'd5', n: '通知設定', k: 'o', view: 'settings', set: block('#s-notify'), notes: [
      ['L', 'O', '#mailarea .sw', '', 'Email', '不想收信可以關掉。', async a => { await a.O.click('#mailarea .sw'); await a.idle(); }, '關閉 Email'],
      ['L', 'O', '#c_to', '', '通知信箱', '換承辦人時，記得改這裡。'],
      ['R', 'O', '#teamsarea [data-act="teamstest"]', '', 'Teams', '貼上頻道的工作流程網址就能用，先傳一則測試。換頻道按「更換網址」。', async a => { await a.O.click('[data-act="teamstest"]'); await a.idle(); }, '傳送測試'],
      ['L', 'O', '[data-act="belltest"]', '', '響鈴', '有人求助就響，每 15 秒一次，直到有人按「我去處理」。音量可以調。', async a => { await a.O.click('[data-act="belltest"]'); }, '試聽'],
      ['R', 'O', '#deskarea .sw', '', '桌面通知', '每台電腦各自打開。Chrome 可能會擋下，請用響鈴、Email 或 Teams。', async a => { await a.O.click('#deskarea .sw'); await sleep(900); if (await a.O.ev('has', { sel: '[data-act="desktest"]' })) await a.O.click('[data-act="desktest"]'); }, '打開並測試']] },
    { id: 'd6', n: '密碼', k: 'o', view: 'settings', set: block('#s-pw'), notes: [
      ['L', 'O', '#pwarea [data-sw="link"]', '', '共用或各自設定', '所有空間用同一組，或每間不一樣。', async a => { await a.O.click('#pwarea [data-sw="link"]'); await a.idle(); }, '改成各自設定'],
      ['L', 'O', '#pwarea .pwbig', '', '目前密碼', '門口貼的數字要和這裡一樣。'],
      ['R', 'O', '#pwarea select[data-mode]', '', '四種模式', '無密碼、自己設、隨機產生，或每天自動換。', async a => { await a.O.cur('#pwarea select[data-mode]', { pick: '全自動' }); await a.idle(); }, '改成每天自動換'],
      ['R', 'O', '#pwarea [data-act="gen"]', '', '隨機產生', '一換密碼，手機都要重新輸入，門口的也要換。', async a => { await a.O.click('#pwarea [data-act="gen"]'); await a.idle(); }, '換一組密碼']] },
    { id: 'd7', n: '服務時間、休息日期', k: 'o', view: 'settings', pre: s => { s.set('服務時間', '週一至週五 08:00-17:00'); s.set('休息日期', '2027-01-01、2027-02-05~2027-02-10'); }, set: block('#s-sec'), notes: [
      ['L', 'O', '#h_on', '', '不限或指定時間', '不限時間就是隨時都能求助。'],
      ['L', 'O', '#h_days', '', '星期', '點一下選取或取消。', async a => { await a.O.click('#h_days button', '六'); }, '加上週六'],
      ['R', 'O', '#h_from', '', '開始和結束', '這段時間以外，手機頁不能送出求助。', 'p11'],
      ['R', 'O', '#offbtn', '', '休息日期', '打開月曆，一次選好一年內不服務的日子。', async a => { await a.O.click('#offbtn'); await sleep(500); await a.O.click('#calg [data-d="2026-12-31"]'); await a.O.click('[data-act="offok"]'); }, '選 12 月 31 日'],
      ['L', 'O', '#h_offs', '', '已選的日子', '按 × 可以拿掉。過去的日期會自動清掉。']] },
    { id: 'd8', n: '次數、時間和清除紀錄', k: 'o', view: 'settings', set: async a => { await a.O.ev('into', { sel: '#secarea .f', text: '錯誤上限', block: 'start' }); await a.O.ev('into', { sel: '#s-data', block: 'end' }); }, notes: [
      ['L', 'O', '#secarea .f', '錯誤上限', '安全', '密碼錯幾次、鎖多久。'],
      ['L', 'O', '#secarea .f', '冷卻秒數', '間隔', '處理完多久才能再求助。'],
      ['L', 'O', '#secarea .f', '再次提醒', '提醒', '多久沒人接手就再通知。填 0 就不提醒。'],
      ['R', 'O', '#clrdate', '', '清除舊紀錄', '先顯示會刪幾筆，處理中的不會被刪。', async a => { await a.O.cur('#clrdate', { pick: '2026-06-30' }); await a.idle(); }, '選 6 月 30 日'],
      ['R', 'O', '[data-act="clear"]', '', '再確認一次', '會跳出視窗，說明要刪幾筆，再按一次才刪除。', async a => { await a.O.cur('#clrdate', { pick: '2026-06-30' }); await a.idle(); await a.O.click('[data-act="clear"]'); }, '看確認視窗'],
      ['R', 'O', '[data-act="resetsec"]', '', '填入預設值', '數字改亂了就按這裡，再按「儲存」。', async a => { await a.O.type('#s_冷卻秒數', '90'); await a.O.click('[data-act="resetsec"]'); await a.idle(); }, '改掉再恢復']] },

    // ---------- 試算表 ----------
    { id: 'e1', n: '求助紀錄', k: 's', view: 'sheet', tab: '求助紀錄', pre: s => { s.help(REC, '麥克風'); s.go(REC); }, notes: [
      ['L', 'S', '#sG tr:last-child', '', '一次求助一列', '送出時就寫進來，處理完自動補上時間。'],
      ['L', 'S', '#sG th', '結果', '結果', '已處理、使用者取消、自行排除或逾時未結案。'],
      ['R', 'S', '#sG tr:last-child input', '', '處理說明', '黃色這一欄可以自己寫，下次遇到就有參考。', async a => { await a.cell('#sG tr:last-child input', '更換麥克風線'); }, '填一筆'],
      ['R', 'S', '#sT button', '求助紀錄', '其他欄位不要改', '時間和編號由系統寫入，統計會用到。']] },
    { id: 'e2', n: '帳號與選單', k: 's', view: 'sheet', tab: '帳號', notes: [
      ['L', 'S', '#mn', '', '「舉手」選單', '初始化、整理版面和帳號都在這裡。', async a => { await a.sheetMenu('新增帳號'); }, '新增帳號'],
      ['L', 'S', '#sG th', '權限', '權限', '管理者或值班人員。'],
      ['R', 'S', '#sG th', '啟用', '停用帳號', '改成「否」，那個人馬上就不能登入。'],
      ['R', 'S', '#sT button', '設定', '設定工作表', '和辦公頁的設定是同一份，改哪邊都可以。', async a => { await a.tab('設定'); }, '打開設定']] }
  ];
  window.SECTIONS = [
    { id: 'h', n: '一次求助，兩邊同時更新', t: '求助流程', f: 'h1 h2 h3 h4 h5 h6', r: 1 }, { id: 'p', n: '手機頁的其他狀況', t: '手機頁', f: 'p1 p2 p3 p4 p11 p9 p10 p5 p6 p7 p8', r: 0 }, { id: 'n', n: '通知', t: '通知', f: 'n1', r: 0 },
    { id: 'c', n: '辦公頁', t: '辦公頁', f: 'c1 c2 c4 c3 c5', r: 2 }, { id: 'e', n: 'Google 試算表', t: '試算表', f: 'e1 e2', r: 2 }, { id: 'd', n: '登入與設定', t: '設定', f: 'd1 d2 d3 d4 d5 d6 d7 d8', r: 3 }];
})();
