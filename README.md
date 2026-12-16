# 學生網上資料統整與獨立分析儀表板（全雲端加密版）

本專案透過 **GitHub Actions** 每天中午 **12:00（澳門時間 UTC+8）** 自動於雲端執行，**即使個人電腦關機也會照常運作**：

1. 使用唯讀 Google Service Account 匯出 `sheets_config.json` 中所有啟用中的 Google Sheets。
2. 比對加密狀態檔 `data/state.enc`，偵測最新學生提交與課堂加分異動。
3. 使用 **AES-256-GCM（PBKDF2-SHA256, 200,000 次迭代）** 加密所有資料，發佈至 **GitHub Pages**（同事輸入密碼才可於本地瀏覽器解密查看，GitHub 公開頁面與日誌中完全不留任何明文學生資料）。
4. 若設定了 Gmail SMTP Secrets，偵測到新提交時自動寄送 Email 摘要通知。

---

## 日後如何新增或刪除 Google Sheet（免改程式碼）

### 方法 A：直接在 GitHub 網頁版修改（連電腦都不用開）
1. **新增試算表**：
   - 先把新的 Google Sheet 共用給你的 Google Service Account 電郵（權限設為 **檢視者 Viewer**）。
   - 在 GitHub 打開 `sheets_config.json`，點右上角鉛筆圖示編輯，在 `"sheets"` 陣列中加入一筆：
     ```json
     {
       "key": "新試算表代碼",
       "name": "新試算表顯示名稱",
       "label": "說明標題",
       "file_id": "Google Sheet 網址中 /d/ 後面的 ID",
       "parser": "generic",
       "color": "#7c3aed",
       "enabled": true
     }
     ```
   - 儲存變更後，到 **Actions → 每日同步學生試算表並更新加密儀表板 → Run workflow** 即可立即生成新分頁與圖表！
2. **暫停或刪除舊試算表**：
   - 打開 `sheets_config.json`，將該試算表的 `"enabled": true` 改為 `"enabled": false`（暫停），或直接刪除該區塊並儲存。

### 方法 B：使用本機小工具
```bash
python3 scripts/manage_sheets.py list
python3 scripts/manage_sheets.py add --id "https://docs.google.com/spreadsheets/d/..." --name "新測驗"
python3 scripts/manage_sheets.py disable "舊試算表名稱"
python3 scripts/manage_sheets.py remove "舊試算表名稱"
```

---

## 所需 GitHub Secrets（Settings → Secrets and variables → Actions）

| Secret 名稱 | 必填 | 說明 |
| :--- | :---: | :--- |
| `GOOGLE_SERVICE_ACCOUNT_JSON` | 必填 | Google Cloud Service Account 下載的完整 JSON 憑證內容 |
| `DASHBOARD_PASSWORD` | 必填 | 同事打開線上儀表板時輸入的存取密碼（更換密碼後按 Run workflow 即立即生效） |
| `SMTP_USER` | 選填 | 發信用的 Gmail 帳號（例如 `yourname@gmail.com`） |
| `SMTP_APP_PASSWORD` | 選填 | Gmail 的 16 位「應用程式密碼」（非登入密碼） |
| `NOTIFY_EMAIL` | 選填 | 收通知的電郵（可填多個，用逗號分隔；留空則預設寄給 `SMTP_USER`） |
