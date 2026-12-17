/**
 * Excel 選取列 → A4 橫向 1 頁（Office Script / Automate 用）
 *
 * 目標：讓「從第 1 列到選取的最後一列」全部印在同一頁。
 * 做法：
 *   1. 頁面設 A4 橫向
 *   2. 算出可印寬度／高度
 *   3. 反覆調整 D 欄寬度與列高，必要時用「縮放比例」把內容壓進一頁
 *
 * 安裝：Excel → Automate → New Script → 貼上 → 改名 → Save
 */

function main(workbook: ExcelScript.Workbook): void {
  const sheet: ExcelScript.Worksheet = workbook.getActiveWorksheet();
  const sel: ExcelScript.Range = workbook.getSelectedRange();
  const startRow: number = sel.getRowIndex();
  const rowCount: number = sel.getRowCount();
  const lastSelRow: number = startRow + rowCount - 1;

  const A4_LONG: number = 841.89;   // 297 mm（橫向的寬）
  const A4_SHORT: number = 595.28;  // 210 mm（橫向的高）

  const layout: ExcelScript.PageLayout = sheet.getPageLayout();
  layout.setOrientation(ExcelScript.PageOrientation.landscape);

  // 邊界值可能拿到 null，先防護
  function safeMargin(v: number, fallback: number): number {
    if (typeof v !== "number" || !isFinite(v) || v < 0) return fallback;
    return v;
  }
  const marginL: number = safeMargin(layout.getLeftMargin(), 50.4);   // 0.7 in
  const marginR: number = safeMargin(layout.getRightMargin(), 50.4);
  const marginT: number = safeMargin(layout.getTopMargin(), 54);      // 0.75 in
  const marginB: number = safeMargin(layout.getBottomMargin(), 54);

  const printableW: number = A4_LONG - marginL - marginR;
  const printableH: number = A4_SHORT - marginT - marginB;

  function charsToPt(chars: number): number {
    return (Math.round(chars * 7) + 5) * 0.75;
  }

  function rowHeight(r: number): number {
    return sheet.getRangeByIndexes(r, 0, 1, 1).getEntireRow().getFormat().getRowHeight();
  }

  // 第 1 列到選取最後一列的總高度
  function contentHeight(): number {
    let h: number = 0;
    for (let r: number = 0; r <= lastSelRow; r++) {
      h += rowHeight(r);
    }
    return h;
  }

  // 用到的欄位
  const used: ExcelScript.Range = sheet.getUsedRange();
  const lastCol: number = used.getLastCell().getColumnIndex();

  // 除了 D 以外的欄寬總和
  let others: number = 0;
  for (let c: number = 0; c <= lastCol; c++) {
    if (c === 3) continue;
    const w: number = sheet.getRangeByIndexes(0, c, 1, 1).getEntireColumn().getFormat().getColumnWidth();
    if (w) others += w;
  }

  const MIN_CHARS: number = 20;
  const MIN_ROW_HEIGHT: number = 33;
  const SAFETY: number = 4;

  let scale: number = 100;
  let finalH: number = 0;
  let finalAllowed: number = 0;

  // 最多試 5 次：調寬 → autofit → 量高度 → 不夠就縮小比例
  for (let iter: number = 0; iter < 5; iter++) {
    const factor: number = scale / 100;

    // D 欄 = 這個縮放下剩下的寬度
    let dW: number = printableW / factor - others - SAFETY;
    const minD: number = charsToPt(MIN_CHARS);
    const maxD: number = charsToPt(250);   // Excel 欄寬上限約 255 字元
    if (typeof dW !== "number" || !isFinite(dW)) dW = minD;
    if (dW < minD) dW = minD;
    if (dW > maxD) dW = maxD;
    console.log("第 " + (iter + 1) + " 輪：可印寬 " + printableW.toFixed(0) + "、其他欄 " + others.toFixed(0) + "、D = " + dW.toFixed(1) + "、縮放 " + scale + "%");
    sheet.getRange("D:D").getFormat().setColumnWidth(dW);

    // 重新 autofit，再套列高下限
    sel.getFormat().autofitRows();
    for (let i: number = 0; i < rowCount; i++) {
      const r: number = startRow + i;
      const rr: ExcelScript.Range = sheet.getRangeByIndexes(r, 0, 1, 1).getEntireRow();
      const h: number = rr.getFormat().getRowHeight();
      if (h < MIN_ROW_HEIGHT) {
        rr.getFormat().setRowHeight(MIN_ROW_HEIGHT);
      }
    }

    finalH = contentHeight();
    finalAllowed = printableH / factor;

    if (finalH <= finalAllowed) {
      break;
    }

    // 縮小比例：留 3% 餘裕
    const next: number = Math.floor(scale * (finalAllowed / finalH) * 0.97);
    scale = Math.max(10, next);
  }

  layout.setScale(scale);

  console.log("A4 橫向可印：" + printableW.toFixed(0) + " × " + printableH.toFixed(0) + " pt");
  console.log("第 1 列～第 " + (lastSelRow + 1) + " 列高度：" + finalH.toFixed(0) + " pt");
  console.log("縮放：" + scale + "%");
  if (finalH > printableH / (scale / 100) + 1) {
    console.log("⚠ 已縮到最小仍放不下一頁，建議減少列數或調整列高");
  }
}
