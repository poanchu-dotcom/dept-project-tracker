# 部門機種與專案進度追蹤系統

使用 **GitHub Pages** 託管網頁介面，並以 **Google 試算表 (Google Sheets + Apps Script)** 作為多人同步資料庫，支援電腦與手機即時共用。

## 檔案說明
- `index.html`：響應式網頁版 App（支援手機卡片模式、電腦表格模式、變更履歷時間軸、CSV 匯出、週會簡報模式）。
- `google-apps-script/Code.gs`：Google 試算表後端 API，自動建立 `Projects`、`Tasks`、`History`、`Operators` 四個工作表。

## 設定 Google 試算表資料庫（約 2 分鐘）
1. 建立一個新的 [Google 試算表](https://sheets.new)。
2. 點選上方選單 **擴充功能 > Apps Script**。
3. 將 `google-apps-script/Code.gs` 的完整程式碼貼入編輯器中並按儲存。
4. 點選右上角 **部署 > 新增部署**，類型選擇 **網頁應用程式**：
   - **執行身分**：我 (Me)
   - **誰可以存取**：所有人 (Anyone)
5. 授權後複製產生的 **網頁應用程式網址**（結尾為 `/exec`）。
6. 將網址填入 `index.html` 中的 `DEFAULT_GAS_WEBAPP_URL`（或直接在網頁右上角點擊「資料庫圖示」貼上並測試連線）。
