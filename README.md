# 尚美線上排班

手機版的線上排班網頁。資料存在 Google 試算表，程式碼裡不含任何人員資料或密碼。網址：https://shangmei-schedule.web.app

| 檔案 | 用途 |
|---|---|
| `上架到Firebase.command` | 在 Mac 雙擊，把 `public` 上架到 Firebase（專案 shangmei-inventory 底下的獨立網站 shangmei-schedule，不影響耗材盤點） |
| `public/` | 手機網頁 |
| `public/config.js` | 後端網址，第一次上架時填入 |
| `apps-script/Code.gs` | 「尚美線上排班（系統資料）」試算表的 Apps Script 後端：登入、權限、存取資料、匯出班表 |

## 第一次安裝

1. Apps Script 執行一次 `authorize` 完成授權。
2. 部署 → 新增部署作業 → 網頁應用程式，執行身分「我」，存取權「所有人」，複製 /exec 網址。
3. 試算表「帳號」分頁的「設定新密碼」欄輸入密碼。
4. 雙擊 `上架到Firebase.command`，貼上網址。

之後網頁有更新，只要再雙擊一次。
