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
  // 每一行文字固定佔 16.5 pt
  const LINE_HEIGHT_PT: number = 16.5;
  const PADDING_PT: number = 0;
  const FILL_RATIO: number = 0.88;     // 可用寬度打折，寧可早換行也不要被切

  function charsToPt(chars: number): number {
    return (Math.round(chars * 7) + 5) * 0.75;
  }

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

  // D、H、I 開啟自動換行（H 是 H:I 合併的左上角，只開 I 沒用）
  const WRAP_COLUMNS: string[] = ["D", "H", "I"];
  for (let w: number = 0; w < WRAP_COLUMNS.length; w++) {
    sheet.getRange(WRAP_COLUMNS[w] + ":" + WRAP_COLUMNS[w]).getFormat().setWrapText(true);
  }

  // 欄寬（先設定，再快取，否則會讀到舊寬度）
  sheet.getRange("D:D").getFormat().setColumnWidth(charsToPt(D_WIDTH_CHARS));
  sheet.getRange("E:E").getFormat().setColumnWidth(charsToPt(E_WIDTH_CHARS));

  function widthOf(c: number): number {
    const pt: number = sheet.getRangeByIndexes(0, c, 1, 1).getEntireColumn().getFormat().getColumnWidth();
    const chars: number = (pt / 0.75 - 5) / 7;
    return chars > 1 ? chars : 1;
  }

  const colWidthChars: number[] = [
    widthOf(0), widthOf(1), widthOf(2), widthOf(3), widthOf(4), widthOf(5),
    widthOf(6), widthOf(7), widthOf(8), widthOf(9), widthOf(10), widthOf(11)
  ];

  console.log("實際欄寬 D=" + colWidthChars[3].toFixed(1) + " 字元、E=" + colWidthChars[4].toFixed(1) + " 字元");

  // 收集合併區域（沒有就空陣列）
  const spans: { r1: number; r2: number; c1: number; c2: number }[] = [];
  try {
    // getMergedAreas() 回傳的是 RangeAreas，要用 getAreas() 取出 Range[]
    const mergedAreas: ExcelScript.RangeAreas = sel.getMergedAreas();
    const merged: ExcelScript.Range[] = mergedAreas.getAreas();
    for (let i: number = 0; i < merged.length; i++) {
      const m: ExcelScript.Range = merged[i];
      const area: { r1: number; r2: number; c1: number; c2: number } = {
        r1: m.getRowIndex(),
        r2: m.getRowIndex() + m.getRowCount() - 1,
        c1: m.getColumnIndex(),
        c2: m.getColumnIndex() + m.getColumnCount() - 1
      };
      if (area.r2 > area.r1 || area.c2 > area.c1) {
        spans.push(area);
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

  // 模擬 Excel 的換行：
  //   英文以「單字」為單位換行、中文逐字換行，單字比整行還長才硬切
  function tokenUnits(t: string): number {
    let u: number = 0;
    for (let k: number = 0; k < t.length; k++) {
      u += t.charCodeAt(k) > 255 ? 2 : 1;
    }
    return u;
  }

  function wrapLineCount(text: string, width: number): number {
    if (width <= 0) return 1;
    let lines: number = 1;
    let cur: number = 0;
    let i: number = 0;

    while (i < text.length) {
      const ch: string = text.charAt(i);

      if (ch === "\n") {
        lines++;
        cur = 0;
        i++;
        continue;
      }

      let token: string = "";
      if (ch === " ") {
        token = " ";
        i++;
      } else if (text.charCodeAt(i) > 255) {
        token = ch;
        i++;
      } else {
        while (i < text.length) {
          const c2: string = text.charAt(i);
          if (text.charCodeAt(i) > 255 || c2 === " " || c2 === "\n") break;
          token += c2;
          i++;
        }
        if (!token) {
          token = ch;
          i++;
        }
      }

      const u: number = tokenUnits(token);

      if (u > width) {
        // 單字比整行寬 → 硬切
        const extra: number = Math.ceil(u / width) - 1;
        lines += extra;
        cur = u - extra * width;
        continue;
      }

      if (cur + u > width && cur > 0) {
        lines++;
        cur = 0;
      }
      cur += u;
    }

    return lines;
  }

  // 這一列需要幾行（看 D、H、I 欄，合併的話用合併後的寬度）
  function linesFor(r: number, c: number): number {
    const sp = spanOf(r, c);
    let widthChars: number = 0;
    for (let cc: number = sp.c1; cc <= sp.c2; cc++) {
      widthChars += colChars(cc);
    }
    const text: string = cellText(sp.r1, sp.c1);
    if (!text) return 1;
    return Math.max(1, wrapLineCount(text, widthChars * FILL_RATIO));
  }

  const rows: ExcelScript.Range[] = [];
  for (let i: number = 0; i < rowCount; i++) {
    rows.push(sheet.getRangeByIndexes(startRow + i, 0, 1, 1).getEntireRow());
  }

  const debugLines: string[] = [];
  const neededH: number[] = [];

  // 1) 先用 D／H／I 算出每一列需要的高度
  for (let i: number = 0; i < rowCount; i++) {
    const r: number = startRow + i;
    const cCols: number[] = [3, 7, 8]; // D、H、I（E 先不參與）

    let needed: number = MIN_ROW_HEIGHT;

    for (let k: number = 0; k < cCols.length; k++) {
      const c: number = cCols[k];
      const sp = spanOf(r, c);
      const lines: number = linesFor(r, c);
      const rowsInSpan: number = sp.r2 - sp.r1 + 1;
      const h: number = (lines * LINE_HEIGHT_PT + PADDING_PT) / rowsInSpan;
      if (h > needed) {
        needed = h;
      }
    }

    neededH.push(Math.round(needed));
  }

  // 2) E 欄：從 20 字元開始往上找，找到「剛好塞進各列列高」的最小寬度
  function eLines(r: number, widthChars: number): number {
    const text: string = cellText(r, 4);
    if (!text) return 1;
    return Math.max(1, wrapLineCount(text, widthChars * FILL_RATIO));
  }

  function eFits(widthChars: number): boolean {
    for (let i: number = 0; i < rowCount; i++) {
      const allowed: number = Math.max(1, Math.floor(neededH[i] / LINE_HEIGHT_PT));
      if (eLines(startRow + i, widthChars) > allowed) {
        return false;
      }
    }
    return true;
  }

  const MIN_E_CHARS: number = 20;
  const MAX_E_CHARS: number = 60;
  let eWidth: number = E_WIDTH_CHARS;

  if (eFits(MIN_E_CHARS)) {
    eWidth = MIN_E_CHARS;
  } else if (!eFits(MAX_E_CHARS)) {
    eWidth = MAX_E_CHARS;
    console.log("E 欄放到 " + MAX_E_CHARS + " 字元仍塞不下，維持 60 字元");
  } else {
    let lo: number = MIN_E_CHARS;
    let hi: number = MAX_E_CHARS;
    while (lo <= hi) {
      const mid: number = Math.floor((lo + hi) / 2);
      if (eFits(mid)) {
        eWidth = mid;
        hi = mid - 1;
      } else {
        lo = mid + 1;
      }
    }
  }

  sheet.getRange("E:E").getFormat().setColumnWidth(charsToPt(eWidth));

  // 2b) E 在最大寬度下仍塞不進去的列 → 直接把那一列加高
  for (let i: number = 0; i < rowCount; i++) {
    const r: number = startRow + i;
    const allowed: number = Math.max(1, Math.floor(neededH[i] / LINE_HEIGHT_PT));
    const need: number = eLines(r, eWidth);
    if (need > allowed) {
      neededH[i] = Math.round(need * LINE_HEIGHT_PT);
      console.log("第 " + (r + 1) + " 列：E 欄在 " + eWidth + " 字元仍要 " + need + " 行，列高加到 " + neededH[i] + "pt");
    }
  }

  // 3) 套用列高
  for (let i: number = 0; i < rowCount; i++) {
    rows[i].getFormat().setRowHeight(neededH[i]);

    if (neededH[i] > MIN_ROW_HEIGHT + 1) {
      debugLines.push("第 " + (startRow + i + 1) + " 列 → " + neededH[i] + "pt");
    }
  }

  if (debugLines.length > 0) {
    console.log(debugLines.join("\n"));
  }

  console.log("排版完成：D=" + D_WIDTH_CHARS + " 字元、E=" + eWidth + " 字元（自動加寬，最小 20）");
}
