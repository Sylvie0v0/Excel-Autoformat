/**
 * Excel 排序 + 排版（Office Script / Automate 用）
 *
 * 先排序，再排版。
 *
 * 【排序】依序：
 *   1. A 欄：A→Z（同值相鄰）
 *   2. B 欄：S8E → S19E → THM → 含 "Phth" → 其他（A→Z）→ 空白
 *   3. D 欄：含 "Surface Coating" → 含 "Substrate" → 其他
 *   4. C 欄：United States → Europe → Canada → International → 其他（A→Z）→ 空白
 *   5. D 欄：含 "ASTM" → 含 "16 CFR" → 含 "CPSIA" → 含 "California" → 含 "Minnesota" → 其他（A→Z）→ 空白
 *   6. D 欄：含 "Pb" → 含 "Cd" → 其他
 *
 * 【排版】
 *   - D 欄寬 = 70 字元
 *   - 列高由 D 欄決定（下限 33 pt）
 *   - E 欄固定 20 字元，不動它的換行設定（不參與列高計算）
 *   - D、I 欄開啟自動換行，列高會依這兩欄的內容自動長高
 *
 * 注意：排序是把選取範圍的儲存格重新排列，公式會被寫成值。
 *
 * 安裝：Excel → Automate → New Script → 貼上 → 改名 → Save
 */

function main(workbook: ExcelScript.Workbook): void {
  const sheet: ExcelScript.Worksheet = workbook.getActiveWorksheet();
  const sel: ExcelScript.Range = workbook.getSelectedRange();
  const startRow: number = sel.getRowIndex();
  const rowCount: number = sel.getRowCount();

  if (rowCount < 2) {
    console.log("至少選兩列才值得排序");
    return;
  }

  function norm(value: string | number | boolean): string {
    return String(value).trim().toUpperCase();
  }

  // ══════════════════════════════════════════════════════
  // 第一部分：排序
  // ══════════════════════════════════════════════════════

  const keyRange: ExcelScript.Range = sheet.getRangeByIndexes(startRow, 0, rowCount, 4);
  const keys: (string | number | boolean)[][] = keyRange.getValues();
  const values: (string | number | boolean)[][] = sel.getValues();

  function rankB(value: string | number | boolean): number {
    const t: string = norm(value);
    if (t === "S8E") return 0;
    if (t === "S19E") return 1;
    if (t === "THM") return 2;
    if (t.indexOf("PHTH") >= 0) return 3;
    if (t === "") return 5;
    return 4;
  }

  function rankC(value: string | number | boolean): number {
    const t: string = norm(value);
    if (t === "UNITED STATES") return 0;
    if (t === "EUROPE") return 1;
    if (t === "CANADA") return 2;
    if (t === "INTERNATIONAL") return 3;
    if (t === "") return 5;
    return 4;
  }

  const D_COAT_OTHERS: number = 2;
  function rankDCoating(value: string | number | boolean): number {
    const t: string = norm(value);
    if (t.indexOf("SURFACE COATING") >= 0) return 0;
    if (t.indexOf("SUBSTRATE") >= 0) return 1;
    return D_COAT_OTHERS;
  }

  const D_STD_OTHERS: number = 5;
  function rankDStd(value: string | number | boolean): number {
    const t: string = norm(value);
    if (t.indexOf("ASTM") >= 0) return 0;
    if (t.indexOf("16 CFR") >= 0) return 1;
    if (t.indexOf("CPSIA") >= 0) return 2;
    if (t.indexOf("CALIFORNIA") >= 0) return 3;
    if (t.indexOf("MINNESOTA") >= 0) return 4;
    if (t === "") return 6;
    return D_STD_OTHERS;
  }

  function rankDSubstance(value: string | number | boolean): number {
    const t: string = norm(value);
    if (t.indexOf("PB") >= 0) return 0;
    if (t.indexOf("CD") >= 0) return 1;
    return 2;
  }

  const order: number[] = [];
  for (let i: number = 0; i < rowCount; i++) {
    order.push(i);
  }

  order.sort((x: number, y: number) => {
    // 1) A
    const a1: string = norm(keys[x][0]);
    const a2: string = norm(keys[y][0]);
    if (a1 < a2) return -1;
    if (a1 > a2) return 1;

    // 2) B
    const b1r: number = rankB(keys[x][1]);
    const b2r: number = rankB(keys[y][1]);
    if (b1r !== b2r) return b1r - b2r;
    if (b1r === 4) {
      const b1: string = norm(keys[x][1]);
      const b2: string = norm(keys[y][1]);
      if (b1 < b2) return -1;
      if (b1 > b2) return 1;
    }

    // 3) D：Surface Coating / Substrate
    const d1c: number = rankDCoating(keys[x][3]);
    const d2c: number = rankDCoating(keys[y][3]);
    if (d1c !== d2c) return d1c - d2c;

    // 4) C
    const c1r: number = rankC(keys[x][2]);
    const c2r: number = rankC(keys[y][2]);
    if (c1r !== c2r) return c1r - c2r;
    if (c1r === 4) {
      const c1: string = norm(keys[x][2]);
      const c2: string = norm(keys[y][2]);
      if (c1 < c2) return -1;
      if (c1 > c2) return 1;
    }

    // 5) D：ASTM / 16 CFR / CPSIA / California / Minnesota
    const d1s: number = rankDStd(keys[x][3]);
    const d2s: number = rankDStd(keys[y][3]);
    if (d1s !== d2s) return d1s - d2s;

    // 「其他」的字母順序先記下來，不要立刻 return（否則 Pb/Cd 永遠比不上）
    let alpha: number = 0;
    if (d1s === D_STD_OTHERS) {
      const t1: string = norm(keys[x][3]);
      const t2: string = norm(keys[y][3]);
      if (t1 < t2) alpha = -1;
      else if (t1 > t2) alpha = 1;
    }

    // 6) D：Pb / Cd
    const d1p: number = rankDSubstance(keys[x][3]);
    const d2p: number = rankDSubstance(keys[y][3]);
    if (d1p !== d2p) return d1p - d2p;

    // 最後才用字母順序
    if (alpha !== 0) return alpha;

    // 穩定排序
    return x - y;
  });

  const sorted: (string | number | boolean)[][] = [];
  for (let k: number = 0; k < order.length; k++) {
    sorted.push(values[order[k]]);
  }
  sel.setValues(sorted);
  console.log("已重排 " + rowCount + " 列");

  // ══════════════════════════════════════════════════════
  // 第二部分：排版（不依賴 autofit——它在合併儲存格上不可靠）
  // ══════════════════════════════════════════════════════

  const D_WIDTH_CHARS: number = 70;
  const E_WIDTH_CHARS: number = 20;
  const MIN_ROW_HEIGHT: number = 33;
  const LINE_HEIGHT_PT: number = 13.5; // 10pt 中文字型，一行約 13.5pt
  const PADDING_PT: number = 2;
  const FILL_RATIO: number = 0.95;     // 保守一點，避免算太緊

  function charsToPt(chars: number): number {
    return (Math.round(chars * 7) + 5) * 0.75;
  }

  // 欄寬（換算成「字元」）——先一次讀完，避免在迴圈裡反覆呼叫 API
  const colWidthChars: number[] = [];
  (function cacheWidths(): void {
    for (let c: number = 0; c < 12; c++) {
      const pt: number = sheet.getRangeByIndexes(0, c, 1, 1).getEntireColumn().getFormat().getColumnWidth();
      const chars: number = (pt / 0.75 - 5) / 7;
      colWidthChars.push(chars > 1 ? chars : 1);
    }
  })();

  function colChars(c: number): number {
    return c >= 0 && c < colWidthChars.length ? colWidthChars[c] : 9;
  }

  // 一次讀完選取範圍的內容（避免在迴圈裡逐格呼叫 API）
  const grid: (string | number | boolean)[][] = sheet.getRangeByIndexes(startRow, 0, rowCount, 12).getValues();

  function cellText(r: number, c: number): string {
    const rr: number = r - startRow;
    if (rr >= 0 && rr < grid.length && c >= 0 && c < grid[rr].length) {
      const v = grid[rr][c];
      return v === null || v === undefined ? "" : String(v);
    }
    return String(sheet.getRangeByIndexes(r, c, 1, 1).getValue() || "");
  }

  // 文字寬度（中文算 2、其他算 1）
  function textUnits(text: string): number {
    let u: number = 0;
    for (let i: number = 0; i < text.length; i++) {
      u += text.charCodeAt(i) > 255 ? 2 : 1;
    }
    return u;
  }

  // D、I 開啟自動換行（列高靠這幾欄算）；E 不動它原本的設定
  const WRAP_COLUMNS: string[] = ["D", "I"];
  for (let w: number = 0; w < WRAP_COLUMNS.length; w++) {
    sheet.getRange(WRAP_COLUMNS[w] + ":" + WRAP_COLUMNS[w]).getFormat().setWrapText(true);
  }

  // 欄寬
  sheet.getRange("D:D").getFormat().setColumnWidth(charsToPt(D_WIDTH_CHARS));
  sheet.getRange("E:E").getFormat().setColumnWidth(charsToPt(E_WIDTH_CHARS));

  // 收集合併區域（沒有就空陣列）
  // 用 getAddress() 一次拿到所有合併位址（如 "H13:I13,B47:I47"），再在 JS 裡解析，
  // 避免在迴圈裡呼叫 API 造成效能警告。
  const spans: { r1: number; r2: number; c1: number; c2: number }[] = [];

  function colLetterToIndex(letters: string): number {
    let n: number = 0;
    for (let i: number = 0; i < letters.length; i++) {
      n = n * 26 + (letters.charCodeAt(i) - 64);
    }
    return n - 1;
  }

  function parseAddress(addr: string): { r1: number; r2: number; c1: number; c2: number } | null {
    const m: RegExpMatchArray | null = addr.match(/^\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$/);
    if (!m) return null;
    const c1: number = colLetterToIndex(m[1]);
    const r1: number = parseInt(m[2], 10) - 1;
    const c2: number = m[3] ? colLetterToIndex(m[3]) : c1;
    const r2: number = m[4] ? parseInt(m[4], 10) - 1 : r1;
    return { r1: r1, r2: r2, c1: c1, c2: c2 };
  }

  try {
    const mergedAreas: ExcelScript.RangeAreas = sel.getMergedAreas();
    const address: string = mergedAreas.getAddress();
    if (address) {
      const parts: string[] = address.split(",");
      for (let i: number = 0; i < parts.length; i++) {
        const a = parseAddress(parts[i].trim());
        if (a && (a.r2 > a.r1 || a.c2 > a.c1)) {
          spans.push(a);
        }
      }
    }
  } catch (e) {
    console.log("讀取合併區域失敗，當作沒有合併");
  }

  function spanOf(r: number, c: number): { r1: number; r2: number; c1: number; c2: number } {
    for (let i: number = 0; i < spans.length; i++) {
      const s2 = spans[i];
      if (r >= s2.r1 && r <= s2.r2 && c >= s2.c1 && c <= s2.c2) {
        return s2;
      }
    }
    return { r1: r, r2: r, c1: c, c2: c };
  }

  // 這一列需要幾行（看 D、I 兩欄，合併的話用合併後的寬度）
  function linesFor(r: number, c: number): number {
    const sp = spanOf(r, c);
    let widthChars: number = 0;
    for (let cc: number = sp.c1; cc <= sp.c2; cc++) {
      widthChars += colChars(cc);
    }
    const text: string = cellText(sp.r1, sp.c1);
    if (!text) return 1;
    const usable: number = widthChars * FILL_RATIO;
    return Math.max(1, Math.ceil(textUnits(text) / usable));
  }

  const rows: ExcelScript.Range[] = [];
  for (let i: number = 0; i < rowCount; i++) {
    rows.push(sheet.getRangeByIndexes(startRow + i, 0, 1, 1).getEntireRow());
  }

  const debugLines: string[] = [];

  for (let i: number = 0; i < rowCount; i++) {
    const r: number = startRow + i;
    const cCols: number[] = [3, 7, 8]; // D、H、I（H:I 合併時文字在 H）

    let needed: number = MIN_ROW_HEIGHT;

    for (let k: number = 0; k < cCols.length; k++) {
      const c: number = cCols[k];
      const sp = spanOf(r, c);
      const lines: number = linesFor(r, c);
      const rowsInSpan: number = sp.r2 - sp.r1 + 1;
      // 多行的話多留 2pt，避免字型量測誤差造成最後一行被切
      const extra: number = lines > 1 ? 2 : 0;
      const h: number = (lines * LINE_HEIGHT_PT + PADDING_PT + extra) / rowsInSpan;
      if (h > needed) {
        needed = h;
      }
    }

    rows[i].getFormat().setRowHeight(Math.round(needed));

    // 除錯：先收集，迴圈結束後一次印
    if (needed > MIN_ROW_HEIGHT + 1) {
      let detail: string = "";
      for (let k: number = 0; k < cCols.length; k++) {
        const c: number = cCols[k];
        const sp = spanOf(r, c);
        const ln: number = linesFor(r, c);
        const nm: string = ["A", "B", "C", "D", "E", "F", "G", "H", "I"][c];
        detail += nm + "(" + sp.c1 + "-" + sp.c2 + ")=" + ln + "行 ";
      }
      debugLines.push("第 " + (r + 1) + " 列 → " + Math.round(needed) + "pt：" + detail);
    }
  }

  if (debugLines.length > 0) {
    console.log(debugLines.join("\n"));
  }

  console.log("排版完成：D=" + D_WIDTH_CHARS + " 字元、E=" + E_WIDTH_CHARS + " 字元（不換行）");
}
