# Excel Autoformat

這個專案提供一個 Excel Office Script，用來排序及排版 breakdown 測試表。

主要腳本是 [`excel-autoformat.ts`](excel-autoformat.ts)。它會找出測試表、排序資料列，再調整版面。

所有可調設定和排序優先順序表都在腳本最上面的 `getSettings()`。

[English README](README.md) · 繁體中文

## 檔案

```text
├── excel-autoformat.ts          # 使用中的 Office Script
├── README.md
├── README.zh.md
├── tsconfig.json                # 本機 TypeScript 設定
├── types/
│   └── office-scripts.d.ts      # ExcelScript API 型別
├── sources/
│   ├── SortConfigList 1.xlsm
│   └── qima-short-names-2026-12-18.csv
└── excel-lib/
    ├── test-sort.js
    ├── test-layout.js
    └── archive/
```

`sources/` 內是參考資料，腳本執行時不會讀取。
測試與舊版說明請見 [`excel-lib/README.md`](excel-lib/README.md)。

## 在 Excel 中使用

1. 在 Excel 網頁版開啟活頁簿（需要包含 Office Scripts 的 Microsoft 365 帳號）。
2. 前往 **Automate → New Script**。
3. 把編輯器內容換成 `excel-autoformat.ts`。
4. 儲存並執行腳本。

## 排序規則

依下列順序比較資料列：

1. **A 欄：Lab code**
2. **B 欄：Short name**
3. **D 欄：Surface coating 或 substrate**
4. **C 欄：Country**
5. **D 欄：法規類別**
6. **D 欄：物質**

前一條規則無法分出結果時，才比較下一條。全部相同時保留原始順序。

## 排版

腳本會調整文字換行、欄寬和列高。排序時會把測試表中的公式換成數值。

## 測試

在專案根目錄執行：

```sh
node excel-lib/test-sort.js
node excel-lib/test-layout.js
npx --yes -p typescript@4.0.3 tsc --noEmit -p tsconfig.json
```
