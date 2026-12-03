# LengthReport — Allegro 線長報表一鍵匯出

Cadence Allegro 用的 SKILL 工具：輸入 `llexport`，先勾選要匯出的 Constraint Manager 頁面，
自動匯出後合成一份 Excel（保留 CM 顏色與階層縮排，逐格驗證）。可選的頁面：

| 類別 | 頁面 | 處理方式 |
|---|---|---|
| 線長分析（Electrical） | Min/Max Propagation Delays、Total Etch Length、Differential Pair、Relative Propagation Delay | 每頁 Analyze 一次；Analyze 前唯讀檢查配線狀態，未完成配線先警告 |
| 約束設定值（V22 新增） | Physical › Physical Constraint Set › All Layers、Physical › Net › All Layers、Spacing › Spacing Constraint Set › All Layers、Spacing › Net › All Layers | 不跑 Analyze；展開全部列，Spacing 頁展開全部欄位 |

> **V22 為測試版**：約束四頁已於 Allegro 17.4 實機驗證（與手動匯出逐格一致）；線長頁＋約束頁混合匯出、取消、換板與 25.1 尚待實測，請先用板子副本測試。

## 下載最新版

**最新版：V22（測試版）** → [releases/LengthReport_v22.zip](releases/LengthReport_v22.zip)

上一版：[V21](releases/LengthReport_v21.zip)（只有線長四頁、沒有勾選視窗）

在 GitHub 網頁點上面的連結，再按右上角的「Download raw file」（下載圖示）即可下載。
解壓後請先看裡面的 `使用說明.txt` 與 `V22更新說明.txt`。

## 快速安裝

1. 將完整資料夾解壓到 `C:/Cadence/LengthReport_v22`（不要只複製 .il，也不要混用舊版檔案）
2. 放其他位置時，修改 `lengthreport.il` 開頭的 `llexport_home`（路徑用 `/`，存檔維持 ASCII、無 BOM）
3. Allegro 指令列輸入 `skill load("C:/Cadence/LengthReport_v22/lengthreport.il")`
4. 輸入 `llexport`，在跳出的視窗勾選要匯出的頁面後按「開始匯出」（會記住上次的勾選）

下拉選單已指向 `llexport` 的不用改選單；但 `allegro.ilinit` 或選單若會先載入舊版 .il，要把路徑改成 V22。

## 指令

| 指令 | 用途 |
|---|---|
| `llexport` | 勾選頁面後匯出（勾幾頁 → 一份 Excel 幾個分頁） |
| `llreset` | 重播卡住且確定已停止時，清除「匯出進行中」狀態 |

## 輸出位置

| 位置 | 內容 |
|---|---|
| `<BRD 資料夾>/length/板名_length.xlsx` | 正式報表（同名選「否」依序 `_A`、`_B`…） |
| `<BRD 資料夾>/length/板名_length_DRAFT.xlsx` | 有勾線長頁、配線未完成且明確同意後產出的草稿（只勾約束頁不會有草稿） |
| `<BRD 資料夾>/length_work/run_XXX/` | 每次執行的 HTML、配線狀態與診斷紀錄，回報問題請附整個資料夾 |

## 板子檔名規則

主檔名只允許英文字母、數字、底線 `_`、連字號 `-`、中間半形空格（可連續）。
句點、中文、括號、全形空格、Tab、開頭或結尾空格都不支援（`.brd` 副檔名不計）。
例：`ABC_5_0.brd`、`ABC Rev A.brd` 可以；`ABC_5.0.brd` 不行。

## 資料夾說明

| 位置 | 內容 |
|---|---|
| `releases/` | 每一版的壓縮檔，下載這裡的就好 |
| `src/` | 最新版（V22）的原始檔，方便在網頁上直接看內容與每版差異 |
| `docs/` | 簡報 |

## 簡報

- [組內功能介紹與安裝教學](docs/LengthReport_team_intro.pptx)
- [主管簡報：導入效益說明](docs/LengthReport_manager_brief.pptx)

## 版本紀錄

| 版本 | 重點 |
|---|---|
| V22 | 約束四頁 17.4 實機驗證通過。匯出前跳勾選視窗（記住上次）；新增 Physical／Spacing 的 CSet 與 Net All Layers 四頁（不跑 Analyze）；約束頁以完整路徑辨識，列未全展開或 Spacing 欄位群組缺少就停止；只勾約束頁不問配線狀態 |
| V21 | 依 Allegro 17.4 S037 手動錄製修正 CM 板名定位：右鍵列識別碼轉大寫、每個空格換一個底線；僅離線比對錄製事件 |
| V20 | 檔名允許中間連續半形空格；HTML 解析保留 Dsn 名稱內部空格，板名仍精確比對 |
| V19 | 檔名允許中間單一半形空格 |
| V18 | 取消句點支援，恢復嚴格檔名規則（英數、`_`、`-`），保留中文警告 |
| V17 | Analyze 前唯讀配線預檢；多分支 Net 警告（預設「否」）；明確同意才產出 `_DRAFT` 草稿 |
| V16 | 四頁 currentChanged 更新事件，每頁 Analyze 一次（附加測試） |
| V14 | 正式版：CM 四頁匯出合成 Excel |

## 環境

Windows、Allegro PCB Editor 17.4（25.1 待驗證）、Windows PowerShell 5.1。不需 Excel 或 Python。
