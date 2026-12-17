# excel-lib — Excel 腳本的測試與備份

（從 `Excel Autoformat/` 目錄執行；專案說明見 [../README.md](../README.md)。）

## 現役腳本只有一支

`../excel-autoformat.ts` —— 由 F7 的 `Breakdown version` 表頭自動找出 A8:I<最後一列> → 先排序 → 再排版。
貼法：Excel → Automate → New Script → 全文貼上 → 改名 → Save。

（`excel-sort` / `excel-automate` / `excel-fit-a4` / `bak-address` 這四支都沒在用了，收在 `archive/`。）

## 改排序規則

直接改 `../excel-autoformat.ts`：規則就只有那一份，沒有產生流程、沒有第二個檔案要同步。

改完**一定要跑**：

```sh
node excel-lib/test-sort.js
```

它會把腳本裡 `SORT:CODE` 標記之間那段抽出來，接一個假的 ExcelScript API（`sheet` / `sel` / `rowCount`），
在 Node 裡真的跑一遍排序，再比對 9 個案例的輸出順序。**標記那兩行是給它定位用的，別刪。**

## 為什麼要有測試

排序是六層 lexicographic 比較，其中第 5 條「其他」的字母順序被刻意延後到第 6 條（Pb / Cd）
比完才生效，否則 `Total Pb` 會排到 `TSCA` 後面。這種「看起來該比較、其實要延後」的邏輯
改了很容易出事，所以測試直接打**真正會貼進 Excel 的那段程式碼**，不是副本。

- 案例格式：每列 `[A, B, C, D, 原索引]`，比對輸出順序。
- 加新規則時同時加案例，`expected` 請手算，不要拿程式輸出來貼（那就變成在測自己）。

## archive/

| 檔案 | 為什麼退役 |
|---|---|
| `excel-sort.ts` | 只有排序，功能被 `excel-autoformat.ts` 完全涵蓋 |
| `excel-automate.ts` | 舊版排版（靠 `autofitRows`），已被現在的字數估算版取代 |
| `excel-fit-a4.ts` | A4 橫向塞一頁；真的要用再貼回 Excel |
| `excel-autoformat.bak-address.ts` | 更早的「地址版」排版，規則已和現況不同步 |
| `excel-*.pre-lib.ts` | 導入產生流程前的手工版備份 |
| `sort-rules.ts`、`build.py` | 兩個腳本共用規則用的產生器；只剩一支腳本後不需要了 |
