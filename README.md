# 辦公室一起訂

訂飲料頁面以 Google 試算表作為訂單資料庫，透過綁定試算表的 Google Apps Script 提供登入與讀寫服務。飲料可逐杯調整甜度、冰塊，並從原菜單的加料區複選配料。

## 將網站連到你的試算表

你提供的試算表 ID：`1JFgW-gC-VQ0KIVOMamAgH73CkUUM9iaAHFOCOpnFScg`

1. 在試算表選 **擴充功能 → Apps Script**。
2. 將 Apps Script 編輯器的 `Code.gs` 內容換成此 repository 的 `Code.gs`。
3. 新增 HTML 檔案並命名為 `index`，將此 repository 的 `index.html` 全文貼入。
4. 在 Apps Script 專案設定的 **指令碼屬性**新增：
   - `SPREADSHEET_ID` = `1JFgW-gC-VQ0KIVOMamAgH73CkUUM9iaAHFOCOpnFScg`
   - `MANAGER_EMAIL` = 管理者登入 Email
   - `MANAGER_PASSWORD` = 管理者登入密碼
5. 回到編輯器，選擇並執行 `setupOrdersSheet`。首次執行會要求授權；完成後，試算表會新增 `訂單紀錄` 工作表。每杯飲料一列，前五欄依序是「訂購人姓名、飲料品種、甜度、冰塊、金額」，另附訂單編號及時間欄供彙總使用。
6. 選 **部署 → 新增部署 → 網頁應用程式**，執行身分選「我」，存取權依你的 Google Workspace 政策選擇。若要讓沒有 Google 帳號的使用者也能以姓名下單，需選「所有人」；這代表任何取得網址的人都能進入一般用戶下單頁。
7. 將部署產生的網址提供給訂購者。程式碼放 GitHub 供版本管理；實際執行的網頁由 Apps Script 提供，因為它需要以試算表授權讀寫資料。

## 帳戶與權限

- 一般用戶：輸入姓名即可登入與下單。這是簡易識別方式，不會驗證姓名真偽。
- 管理者：使用指令碼屬性中的管理者 Email 與密碼登入；只有管理者能清空訂單。管理者登入 token 由 Apps Script 暫存，六小時後失效。
- 訂單資料集中存放在試算表。訂購者可查看團體訂單，頁面每 15 秒更新一次。

若網址只允許公司內部人員使用，請限制 Apps Script 網頁應用程式的存取範圍到公司網域；這時一般用戶需使用公司的 Google 帳號開啟。
