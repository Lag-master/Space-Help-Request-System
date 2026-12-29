# 舉手｜空間協助系統

**Raise Hand: Space Help Request System**

攝影棚、錄音間、教室這類外借空間，使用的人遇到問題時掃門口的 QR code 求助，辦公電腦立刻收到。用 **Google 試算表 + Google Apps Script** 做成，不用買主機，也不用付費。

- **系統介紹**：<https://lag-master.github.io/Space-Help-Request-System/>
- **結構與功能**：<https://lag-master.github.io/Space-Help-Request-System/structure.html>
- **操作展示**：<https://lag-master.github.io/Space-Help-Request-System/demo.html>
  手機頁和辦公頁並排、即時連動，每個畫面都可以直接操作（資料皆為虛構）。
- **安裝教學**：<https://lag-master.github.io/Space-Help-Request-System/install-guide/>
  從零安裝約 30 分鐘，後半段說明每個功能的用法和注意事項。

![舉手｜空間協助系統](site/cover.jpg)

## 它做什麼

| 誰 | 做什麼 |
|---|---|
| **使用空間的人** | 掃 QR code，選問題類型送出。看得到有沒有人要來，不用找電話。 |
| **工作人員** | 辦公頁變紅並響鈴，顯示哪一間、什麼問題、等了多久。按「我去處理」，現場同步更新。 |
| **管理者** | 看統計、匯出 Excel 和 PDF，調整地點、通知、門口密碼、服務時間和休息日期。 |

## 它怎麼運作

```mermaid
flowchart LR
  A["手機頁<br/>room.html"] -- 送出求助 --> B["伺服器程式<br/>code.gs"]
  B -- 變紅、響鈴 --> C["辦公頁<br/>office.html"]
  C -- 我去處理、已處理 --> B
  B -- 正在前往 --> A
  B -- 寫入紀錄 --> D["Google 試算表"]
  B -- 通知 --> E["Email、Teams"]
```

## 從零安裝（文字版）

想對照畫面一步一步做，請看[安裝教學](https://lag-master.github.io/Space-Help-Request-System/install-guide/)。

1. 打開 <https://sheets.new>，把試算表改名為「舉手」。
2. 「擴充功能 → Apps Script」，把 [`install/code.gs`](install/code.gs) 全部內容貼到「程式碼.gs」。
3. 按「＋ → HTML」新增 `room` 和 `office` 兩個檔案，分別貼上 [`install/room.html`](install/room.html) 和 [`install/office.html`](install/office.html)。檔名不要打 .html。儲存。
4. 回試算表重新整理，按「舉手 → 1. 初始化」，依畫面同意權限。同意後沒有自動開始的話，再按一次。
5. 按「舉手 → 新增帳號」，建立第一個管理者帳號。
6. 回 Apps Script，「部署 → 新增部署作業 → 網頁應用程式」，執行身分選「我」，誰可以存取選「所有人」。
7. 把得到的網址（/exec 結尾）貼到「設定」工作表的「網頁網址」。
8. 打開「網址 + `?view=office`」登入，在「設定」改成自己的單位和地點，到「分享」下載 QR code。

## 更新程式

1. 用新版內容蓋掉三個檔案，儲存。
2. 「部署 → **管理部署作業**」→ 鉛筆圖示 → 版本選「**建立新版本**」→「部署」。

> 不要用「新增部署作業」更新，那樣會產生新網址，貼出去的 QR code 會全部失效。

## 費用與安全

- 只使用 Google 免費功能。免費帳號每天寄信數量有限，系統快用完時會先停止寄信。
- 試算表維持「限制」，不用分享出去。
- 辦公頁要帳號密碼，連錯 5 次會鎖定；密碼加鹽雜湊後儲存，不寫在試算表裡。
- 門口密碼連錯 5 次會鎖定 5 分鐘；同一地點每小時最多 20 次求助。

## 檔案

| 檔案 | 內容 |
|---|---|
| `install/` | **安裝用**的三個程式檔 |
| `install-guide/` | 安裝教學與功能說明 |
| `index.html`、`structure.html`、`site/` | 系統介紹、結構與功能 |
| `demo.html`、`app/`、`img/` | 操作展示（在瀏覽器裡模擬整個系統） |
