# Excel Autoformat

這是一個用來排序並排版 sample-breakdown 測試表的 Excel Office Script。

整個腳本都在 [`excel-autoformat.ts`](excel-autoformat.ts) 這一個檔案裡。它會自動找出測試表、排序資料列，然後調整欄寬和列高。

[English README](README.md) · 繁體中文

## 專案結構

```text
Excel Autoformat/
├── excel-autoformat.ts          # 使用中的 Office Script（唯一來源）
├── README.md
├── README.zh.md
├── tsconfig.json                # 本機 TypeScript 檢查設定（noEmit）
├── types/
│   └── office-scripts.d.ts      # 給編輯器用的 ExcelScript API 型別定義
├── sources/
│   ├── SortConfigList 1.xlsm    # 優先順序設定的參考活頁簿
│   └── qima-short-names-2026-12-18.csv
└── excel-lib/
    ├── test-sort.js             # 排序測試
    ├── test-layout.js           # 排版測試
    └── archive/                 # 退役的腳本與舊版工具
```

- `sources/` 包含參考輸入：`SortConfigList 1.xlsm` 是優先順序設定的參考活頁簿；`qima-short-names-2026-12-18.csv` 是從 QIMAlabs data config 取得的 `TEST_SHORT_NAME` 快照。
- `sources/` 裡的檔案只供參考，腳本執行時不會讀取它們。
- `excel-lib/README.md` 有測試以及 `archive/` 內退役腳本的說明。

## 安裝

### 在 Excel 中使用這個腳本

1. 在 Excel 網頁版開啟活頁簿（需要包含 Office Scripts 的 Microsoft 365 帳號）。
2. 前往 **Automate → New Script**。
3. 把編輯器裡的內容換成完整份 `excel-autoformat.ts`。
4. 需要的話幫腳本改名，然後按 **Save**。

不需要建置步驟；貼進 Excel Office Script 編輯器的就是這份 `.ts` 原檔。

### 本機編輯與型別檢查（可選）

用 PyCharm（或 VS Code）開啟這個資料夾。

- `tsconfig.json` 包含 `excel-autoformat.ts` 和 `types/**/*.d.ts`。
- `types/office-scripts.d.ts` 提供 `ExcelScript` 命名空間，讓編輯器認得 `ExcelScript.Range`、`ExcelScript.Worksheet` 等型別。
- 用 TypeScript 4.0.3（Office Scripts 使用的版本）執行本機型別檢查：

```sh
npx --yes -p typescript@4.0.3 tsc --noEmit -p tsconfig.json
```

不需要 `npm install`，也沒有建置步驟。

## 使用方法

1. 開啟 breakdown 工作表，讓它成為**目前使用中的工作表**。
2. 確認測試表的表頭在第 **7 列**，而且 **F7 的內容是 `Breakdown version`**。
3. 從 **Automate** 執行 `excel-autoformat`（例如：Automate → All Scripts → 該腳本 → Run）。
4. **不需要先選取範圍。** 腳本會自己找出範圍。

腳本會：

- 檢查 F7 是否為 `Breakdown version`；如果不是，會印出訊息並停止，不會修改工作表；
- 用 `F7.getSurroundingRegion()` 找出測試表，並取 **A8:I<最後一列>** 作為資料範圍（不含第 7 列的表頭）；
- 按下面六條規則排序；
- 調整欄寬和列高；
- 印出摘要（範圍、列數、欄寬、最低列高）。

### 哪些列屬於資料範圍

資料列是 F7 表頭正下方的列，直到遇到第一個空白列為止。目前的 breakdown 範本在測試表之後、specimen 表之前有一列空白列，這就界定了範圍。

## 排序規則

資料列會依下列順序比較；只有在上一條規則平手時，才會用到下一條。

1. **A 欄 — Lab code**：依照 `LAB_CODE_PRIORITY` 的順序（由 `C15`、`C07`、`C11`… 開始，到 `UTLS-M`、`AFSH-M` 結束）。不在表上的 lab code 會排在已列出的 lab code 之後，並按字母排序；空白排最後。
2. **B 欄 — Short name**：依照 `SHORT_NAME_PRIORITY` 的順序。未知的 `SM-` 群組、`JFSL-` 群組以及其他測試會按字母排序；空白排最後。
3. **D 欄 — Surface Coating / Substrate**：包含 `Surface Coating` 的列最前，其次是 `Substrate`，再來是其他。
4. **C 欄 — Country**：依照 `COUNTRY_PRIORITY` 的順序。不在表上的 country 排在已知 country 之後；空白排最後。
5. **D 欄 — 法規類別**：`ASTM` → `16 CFR` → `CPSIA` → `California` → `Minnesota` → 其他 → 空白。其中「其他」的字母順序，要等下面的第 6 條比較完才套用。
6. **D 欄 — 物質**：`Pb` → `Cd` → 其他。

如果六條規則都還分不出勝負，就保持原來的列順序（用原本的列號做穩定排序）。

三個優先順序表集中在 `sortTestRange` 開頭的同一個 `Priority lists` region：

- `LAB_CODE_PRIORITY`
- `SHORT_NAME_PRIORITY`
- `COUNTRY_PRIORITY`

第 5 條要注意：D 欄「其他」的字母順序會先存到 `alpha`，等第 6 條（Pb/Cd）也比完、仍然平手後才使用。這樣 Pb 的列才會先排在一起，然後才是 Cd。

## 排版

排序完成後，測試表會做以下調整：

- **D 欄寬**：40–100 字元
- **E 欄寬**：20–40 字元
- **H+I 合計寬**：30–50 字元（H 固定，只調整 I）
- **列高下限**：33 pt
- **H:I 每行文字的高度**：16.5 pt
- **填滿比例**：0.88（寧可早一點換行，也不要切到文字）

腳本會先把三段寬度開到最大，讓 Excel 的 `autofitRows` 為每一列量出可能的最低列高；再用二分搜尋找 D、E、I 各自能維持相同列高的最窄寬度；最後套用列高，並把連續同高的列合併成一次寫入。

需要注意：

- 排序會**把測試表範圍內的公式換成值**。
- 調整欄寬與換行設定會套用在整欄 D、E、H、I，所以同一張表上的其他區域（例如 specimen 表）也會受影響。
- 腳本不會修改 specimen 表的資料列。

## 測試與開發

在專案根目錄執行兩個測試腳本：

```sh
node excel-lib/test-sort.js
node excel-lib/test-layout.js
```

以及 TypeScript 檢查：

```sh
npx --yes -p typescript@4.0.3 tsc --noEmit -p tsconfig.json
```

測試會把以下註解標記之間的真實程式碼抽出來，在 Node 裡用一個小型假的 ExcelScript API 執行：

- `[SORT:CODE:BEGIN]` … `[SORT:CODE:END]`
- `[LAYOUT:CODE:BEGIN]` … `[LAYOUT:CODE:END]`

**不要刪除或更改這些標記。** 它們只是註解，不會影響 Excel 腳本。

修改排序規則時，請新增或更新測試案例，並手動計算 `expected` 的順序。修改完 `excel-autoformat.ts` 後，要再次貼回 Excel，才會更新存好的腳本。

程式碼分成這幾個頂層函式：

- `main(workbook)` — 讀取目前使用中的工作表，依序呼叫下面三個函式。
- `findTestRange(sheet)` — 檢查 F7、找出測試表，回傳 A8:I<最後一列>。
- `sortTestRange(sheet, dataRange)` — 讀取排序鍵、排序列順序，然後把列寫回。
- `layoutTestRange(sheet, dataRange)` — 計算欄寬、估算換行、設定列高。

腳本裡也有 `//region ... //endregion` 註解，可以在 PyCharm 中把排序和排版區段折疊起來。
