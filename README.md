# BoltNut 資財管理（Google 試算表版）

```
GitHub Pages（docs/）→ Google Apps Script（apps-script/）→ Google 試算表
```

## 部署步驟

### 1. 試算表與後端
1. 用**社團的** Google 帳號建立一個空白試算表（交接時移交帳號即可）。
2. 選單「擴充功能 → Apps Script」，把 `apps-script/Code.gs` 貼到 `程式碼.gs`。（選用）要預先匯入資材清單，再新增指令碼檔 `Seed`，定義 `SEED_CATEGORIES` 和 `SEED_ITEMS`。清單含社團資料，不放進版本庫。
3. 上方函式選 `setup`，按「執行」並授權。試算表會出現五個工作表，你的帳號自動列為幹部。

### 2. Google 登入
1. 到 <https://console.cloud.google.com/> 建立專案，設定「OAuth 同意畫面」（外部）。
2. 「憑證 → 建立憑證 → OAuth 用戶端 ID → 網頁應用程式」。
3. 「已授權的 JavaScript 來源」填網站的來源，例如 `https://ncuboltnut.github.io`（不含路徑）。
4. 把用戶端 ID 填進 `Code.gs` 最上方的 `CLIENT_ID`。

### 3. 部署後端
Apps Script「部署 → 新增部署作業 → 網頁應用程式」：執行身分選**我**，存取權選**所有人**。複製 `/exec` 網址。

「所有人」是指任何人都能呼叫網址，但沒有通過 Google 登入且在名單內，拿不到任何資料。

之後修改程式要用「管理部署作業 → 編輯 → 新版本」，網址才不會變。

### 4. 部署介面
1. 把用戶端 ID 和 `/exec` 網址填進 `docs/config.js`。
2. 推到 GitHub，在 repo 的 Settings → Pages 選 `main` 分支的 `/docs` 資料夾。

## 日常管理

- **新增社員**：請對方開網站用 Google 登入一次，「使用者」工作表會自動多一列「待審核」，把角色改成 `社員` 或 `幹部` 即可。改成 `停用` 或刪掉該列就立即失去權限（刪掉後對方再登入會重新列為待審核）。
- **權限**：社員可以查詢、借用、領用、歸還自己借的；幹部另外可以入庫、盤點、編輯品項與分類、代人借還。
- **直接改試算表**：可以。新增品項時「編號」留空，網站會自動補。不要改工作表名稱和標題列。
- 請只把試算表的編輯權限給幹部。

## 本機測試

`node test/server.js` 用假的試算表在 <http://localhost:8792> 跑同一份後端程式，不會碰到 Google。
