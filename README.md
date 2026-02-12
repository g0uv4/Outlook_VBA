# Outlook VBA 自動化工具

Outlook VBA 巨集專案，用於自動監控收件匣子資料夾、下載 `.xlsx` 附件，並針對 Realtek 出貨通知進行庫存異常偵測與警報發送。

## 目錄

- [專案架構](#專案架構)
- [檔案說明](#檔案說明)
  - [ThisOutlookSession — 事件監聽與調度中心](#thisoutlooksession--事件監聽與調度中心)
  - [Module1 — Realtek 庫存異常檢查](#module1--realtek-庫存異常檢查)
  - [Module2 — 附件下載與歷史回溯](#module2--附件下載與歷史回溯)
- [呼叫關係](#呼叫關係)
- [監控資料夾](#監控資料夾)
- [安裝與使用](#安裝與使用)
- [注意事項](#注意事項)

## 專案架構

```
Outlook_VBA/
├── thisoutlooksession   # 事件監聽與調度中心
├── module1.vbs          # Realtek 庫存異常檢查模組
├── module2.vbs          # 附件下載與歷史回溯模組
└── README.md
```

## 檔案說明

### ThisOutlookSession — 事件監聽與調度中心

純粹負責監聽資料夾事件，不包含任何處理邏輯，所有工作委派給 Module1 / Module2。

| 程序 | 說明 |
|------|------|
| `Application_Startup()` | Outlook 啟動時自動執行。綁定 3 個資料夾的 `ItemAdd` 事件監聽，並呼叫 Module2 補下載歷史附件。 |
| `StartMonitoringManually()` | 手動啟動監控（可透過 `Alt+F8` 執行），功能同 `Application_Startup` 但會彈出確認視窗。 |
| `colPOBacklogItems_ItemAdd()` | PO Backlog 資料夾收到新信 → 呼叫 Module2 下載 `.xlsx` 附件。 |
| `colShippingRealtekItems_ItemAdd()` | Shipping Notice-Realtek 資料夾收到新信 → 呼叫 Module2 下載附件 + 呼叫 Module1 庫存檢查。 |
| `colShippingRaymxItems_ItemAdd()` | Shipping Notice-Raymx 資料夾收到新信 → 呼叫 Module2 下載 `.xlsx` 附件。 |

### Module1 — Realtek 庫存異常檢查

偵測 Realtek 出貨通知中的 Date Code 是否超過一年，若發現舊庫存則自動發送 HTML 格式的異常警報信。

| 程序 | 類型 | 說明 |
|------|------|------|
| `Manual_Scan_Realtek_Folder_Now()` | Public | 手動掃描 Shipping Notice-Realtek 資料夾，批次檢查信件中的 Date Code。 |
| `Check_Realtek_Auto()` | Public | 自動檢查接口，驗證信件標題含 "Realtek Shipping Notice"、寄件者含 "REALTEK"、且位於正確資料夾後，才進行處理。 |
| `Process_Mail_Logic()` | Private | 核心邏輯：開啟 Excel 附件，搜尋 Date Code 欄位，逐列判斷是否為超過一年的舊庫存，組裝 HTML 異常明細表格。 |
| `Send_Anomaly_Alert_HTML()` | Private | 發送異常通知信，內含紅色標記的 HTML 明細表格，附帶原始 Excel 附件。 |
| `IsDateCodeTooOld()` | Private | Date Code 日期解析函數。解讀格式為「字母+週數」（如 `P01` = 2025 年第 1 週），判斷是否早於一年前。 |

**異常通知收件人：** 共 8 位（寫死於 `ALERT_RECEIVER` 常數中）。

**判定標準：** Date Code 對應日期早於當前日期往前推一年。

### Module2 — 附件下載與歷史回溯

負責所有 `.xlsx` 附件的下載儲存，包含防重複機制與歷史信件回溯補下載。

| 程序 | 類型 | 說明 |
|------|------|------|
| `CheckHistoryForMissingAttachments()` | Public | 回溯 3 個監控資料夾過去 **5 天**的信件，補下載遺漏的 `.xlsx` 附件。由 `Application_Startup()` 於啟動時呼叫。 |
| `ProcessFolderHistory()` | Private | 處理單一資料夾的歷史信件。按接收時間倒序排列，遇到超過截止日期的信件即停止。 |
| `ProcessEmailAttachments()` | Public | 共用附件儲存函數。篩選 `.xlsx` 檔案、檢查目標檔案是否已存在（防重複）、目標資料夾不存在時自動建立。由 ThisOutlookSession 的各 `_ItemAdd` 事件呼叫。 |

## 呼叫關係

```
ThisOutlookSession（調度中心）
  │
  ├── [啟動時] ──→ Module2.CheckHistoryForMissingAttachments()
  │                  └── Module2.ProcessFolderHistory()
  │                        └── Module2.ProcessEmailAttachments()
  │
  ├── [PO Backlog 新信] ──→ Module2.ProcessEmailAttachments()
  │
  ├── [Shipping Notice-Realtek 新信]
  │     ├──→ Module2.ProcessEmailAttachments()   （下載附件）
  │     └──→ Module1.Check_Realtek_Auto()         （庫存檢查）
  │            └── Module1.Process_Mail_Logic()
  │                  └── Module1.Send_Anomaly_Alert_HTML()
  │
  └── [Shipping Notice-Raymx 新信] ──→ Module2.ProcessEmailAttachments()
```

## 監控資料夾

本專案監控收件匣下的 3 個子資料夾：

| 資料夾名稱 | 附件儲存路徑 | 觸發功能 |
|------------|-------------|----------|
| `PO Backlog` | `C:\Users\User\Documents\PO Backlog\` | 下載 `.xlsx` 附件 |
| `Shipping Notice-Realtek` | `C:\Users\User\Documents\Shipping Notice\` | 下載 `.xlsx` 附件 + 庫存異常檢查 |
| `Shipping Notice-Raymx` | `C:\Users\User\Documents\Shipping Notice\` | 下載 `.xlsx` 附件 |

## 安裝與使用

1. 開啟 Outlook，按 `Alt+F11` 進入 VBA 編輯器。
2. 將 `thisoutlooksession` 的內容貼入 **ThisOutlookSession** 物件。
3. 插入兩個模組（Module1、Module2），分別貼入對應的 `.vbs` 檔案內容。
4. 確認收件匣下已建立上述 3 個子資料夾。
5. 重新啟動 Outlook 即可自動開始監控。若需手動啟動，可按 `Alt+F8` 執行 `StartMonitoringManually`。

## 注意事項

- Module1 的 `IsDateCodeTooOld` 使用固定公式 `itemYear = 2025 + (Asc(yearChar) - 80)`，對應字母 P=2025、Q=2026 依此類推。
- 附件下載僅限 `.xlsx` 格式，其他格式（如 `.pdf`、`.csv`）會被跳過。
- Module1 庫存檢查支援 `.xls` 和 `.csv` 格式的附件。
- 歷史回溯預設檢查過去 **5 天**的信件。
- 異常通知收件人清單寫死在 Module1 的 `ALERT_RECEIVER` 常數中，如需修改請直接編輯該常數。
