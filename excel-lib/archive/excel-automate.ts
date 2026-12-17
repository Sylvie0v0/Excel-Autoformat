/**
 * Excel 快速排版（Office Script / Automate 用）
 *
 * (1) D 欄寬 = 70 字元
 * (2) 選取列的列高：由 D 欄決定（下限 33 pt）
 * (3) E 欄寬：收到「剛好不超過 D 的高度」的最小寬度
 *
 * Office Scripts 要求所有變數都有明確型別（noImplicitAny），
 * 所以下面每個變數都標了型別。
 */

function main(workbook: ExcelScript.Workbook): void {
  const sheet: ExcelScript.Worksheet = workbook.getActiveWorksheet();
  const sel: ExcelScript.Range = workbook.getSelectedRange();
  const startRow: number = sel.getRowIndex();
  const rowCount: number = sel.getRowCount();

  function charsToPt(chars: number): number {
    return (Math.round(chars * 7) + 5) * 0.75;
  }

  const MIN_ROW_HEIGHT: number = 33;
  const TOL: number = 0.6;

  // (1) D 欄寬 = 70 字元
  sheet.getRange("D:D").getFormat().setColumnWidth(charsToPt(70));

  // 選取範圍的每一整列
  const rows: ExcelScript.Range[] = [];
  for (let i: number = 0; i < rowCount; i++) {
    rows.push(sheet.getRangeByIndexes(startRow + i, 0, 1, 1).getEntireRow());
  }

  function heights(): number[] {
    const out: number[] = [];
    for (let j: number = 0; j < rows.length; j++) {
      out.push(rows[j].getFormat().getRowHeight());
    }
    return out;
  }

  const eCol: ExcelScript.RangeFormat = sheet.getRange("E:E").getFormat();

  // (2) 先把 E 拉到很寬，量出「只有 D 撐著」的列高
  eCol.setColumnWidth(charsToPt(200));
  sel.getFormat().autofitRows();

  const hs: number[] = heights();
  const targetH: number[] = [];
  for (let k: number = 0; k < hs.length; k++) {
    targetH.push(Math.max(hs[k], MIN_ROW_HEIGHT));
  }
  console.log("D 決定的列高：" + targetH.join(", "));

  function fits(): boolean {
    sel.getFormat().autofitRows();
    const h: number[] = heights();
    for (let m: number = 0; m < h.length; m++) {
      if (h[m] > targetH[m] + TOL) {
        return false;
      }
    }
    return true;
  }

  // (3) 二元搜尋最小 E 寬度（下限 20 字元）
  const MIN_E_CHARS: number = 20;
  let lo: number = MIN_E_CHARS;
  let hi: number = 200;
  let best: number = 200;

  eCol.setColumnWidth(charsToPt(200));
  if (!fits()) {
    console.log("E 欄內容太長，放到最大仍會超過 D 的高度，維持最大寬度");
  } else {
    while (lo <= hi) {
      const mid: number = Math.floor((lo + hi) / 2);
      eCol.setColumnWidth(charsToPt(mid));
      if (fits()) {
        best = mid;
        hi = mid - 1;
      } else {
        lo = mid + 1;
      }
    }
    if (best < MIN_E_CHARS) {
      best = MIN_E_CHARS;
    }
    eCol.setColumnWidth(charsToPt(best));
    fits();
    console.log("E 欄：" + best + " 字元（" + charsToPt(best).toFixed(1) + " pt）");
  }

  // 收尾：列高固定成 targetH
  for (let n: number = 0; n < rows.length; n++) {
    rows[n].getFormat().setRowHeight(targetH[n]);
  }
}
