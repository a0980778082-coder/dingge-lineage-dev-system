# 丁哥技研｜天堂開發管理系統

這是一套可放在 GitHub Pages 的前端 + Google Apps Script / Google Sheet 後端架構。

## 已包含
- 多私服專案
- 管理員 / 工程師登入
- 工單新增、分類、緊急度、技術 ID
- 公開接單 / 指定工程師
- 工程師能力標籤
- 修改中 / 等待回覆 / 等待驗收 / 退回 / 完成
- 工單聊天室與完整歷程
- 修改前 / 修改後
- 玩家公告內容
- 版本 / 更新包
- 搜尋、篩選、工程師工作量
- 手機 / 電腦響應式介面

## 先測試
直接把資料夾放 GitHub Pages 即可。`config.js` 的 `API_URL` 留空時，會使用瀏覽器 localStorage Demo 模式。

Demo 帳號：
- 管理員：admin / 1234
- 工程師：engineer1 / 1234
- 工程師：engineer2 / 1234
- 工程師：engineer3 / 1234

## 正式多人共用
1. 新增一份 Google Sheet。
2. 到「擴充功能 → Apps Script」。
3. 把 `gas/Code.gs` 全部貼進去。
4. 執行一次 `setup()` 建立資料表與預設帳號。
5. Apps Script：部署 → 新增部署作業 → 網頁應用程式。
6. 執行身分選「我」，存取權限依你的需求選擇可存取的使用者。
7. 複製 Web App 網址，貼到 `config.js` 的 `API_URL`。
8. 重新上傳 GitHub Pages。

> 正式上線前請立刻修改預設密碼。
