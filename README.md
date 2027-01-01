# python-work（個人工程進度紀錄系統 V3.3）

以 **Python（Tkinter + SQLite）** 為桌面端、**Google Sheets（`Tasks` 分頁）** 為雲端主資料來源，並可搭配 **Google Apps Script（GAS）** 網頁介面進行跨裝置雙向同步的工程進度與個人工作管理系統。

---

## 專案檔案結構

```text
python-work/
├── README.md                  # 專案總覽與快速開始
├── v3_3.py                    # 桌面主程式（Tkinter 介面、SQLite、Excel 匯出、背景雙向同步）
├── cloud_sync_v3_3.py         # Google Sheets 雙向同步核心模組（衝突保護、台灣時區、自動備份）
└── docs/
    └── system-guide.md        # 完整系統架構、操作說明、同步規則與安全設定
```

> **資安提醒**：本儲存庫**不包含** `service_account.json`（Google Cloud 服務帳號金鑰）、`sync_config.json`（試算表 ID）與本機 `工程進度紀錄.db`。使用者執行前需自行準備自己的金鑰與試算表。

---

## 快速開始

### 1. 安裝必要套件

```bash
pip install openpyxl gspread google-auth
```

### 2. 設定 Google Sheets 連線

1. 在 Google Cloud Console 啟用 **Google Sheets API**（免費，不需綁定信用卡）。
2. 建立服務帳號並下載 JSON 金鑰，重新命名為 `service_account.json`，放在與 `v3_3.py` 相同的資料夾。
3. 將你的 Google 試算表「共用」給服務帳號 Email（權限設為**編輯者**）。

### 3. 啟動程式

```bash
python v3_3.py
```

首次點擊 **「雙向同步」** 時，貼上你的 Google 試算表完整網址或 ID，程式會自動儲存設定至本機 `sync_config.json` 並執行同步。

---

## 詳細說明文件

- 系統架構、資料轉換規則、衝突處理與測試說明請見：[docs/system-guide.md](https://www.google.com/search?q=docs%2Fsystem-guide.md)
