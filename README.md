# Excel Autoformat

Excel 排序＋排版用的 Office Script。

| 檔案 | 用途 |
|---|---|
| `excel-autoformat.ts` | Office Script 原始碼；Excel → Automate → New Script 貼上 |
| `excel-lib/` | 排序 / 排版測試與退役版本；見 [excel-lib/README.md](excel-lib/README.md) |
| `SortConfigList 1.xlsm` | 排序設定檔 |

## 用法

打開 Breakdown sheet，直接跑 `excel-autoformat` 就可以，不用先選取。
它會檢查 F7 是不是 `Breakdown version`，再由 F7 自動找到整張測試表
（資料列 = 表頭下一列 至 空白列之前，欄範圍 A–I），排序完再排版。

## 腳本結構

- `main`：讀 active sheet，叫下面三個 function
- `findTestRange(sheet)`：檢查 F7 是 `Breakdown version`，用 surrounding region 找列數，回傳 A8:I<最後一列>
- `sortTestRange(sheet, dataRange)`：讀 A–D 做 keys，六條規則排序後把整列寫回去
- `layoutTestRange(sheet, dataRange)`：D／E／I 欄寬、合併格估算、列高

## 改完跑測試

```sh
node excel-lib/test-sort.js
node excel-lib/test-layout.js
```
