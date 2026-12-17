/**
 * Excel 排序（Office Script / Automate 用）
 *
 * 重排「選取列」。排序規則寫在 work/tools/excel-lib/sort-rules.ts 一份，
 * 由 work/tools/excel-lib/build.py 注入下面的 SORT 區塊——要改規則請改那個檔案，
 * 不要直接改這裡（下次 build 會被蓋掉）。
 *
 * ┄ [SORT-DOC:BEGIN]
 * 【排序】依序（同一條比不出來才比下一條）：
 *   1. A 欄：A→Z（同值相鄰）
 *   2. B 欄：S8E → S19E → THM → 含 "Phth" → 其他（A→Z）→ 空白
 *   3. D 欄：含 "Surface Coating" → 含 "Substrate" → 其他
 *   4. C 欄：United States → Europe → Canada → International → 其他（A→Z）→ 空白
 *   5. D 欄：含 "ASTM" → 含 "16 CFR" → 含 "CPSIA" → 含 "California" → 含 "Minnesota" → 其他（A→Z）→ 空白
 *   6. D 欄：含 "Pb" → 含 "Cd" → 其他
 *
 * 註：第 5 條「其他」的字母順序不會立刻生效——要等第 6 條的 Pb/Cd 也比完
 * 才輪到它，否則 "Total Pb" 會排到 "TSCA" 後面去。
 * ┄ [SORT-DOC:END]
 *
 * 注意：這是「把選取範圍的儲存格重新排列」，公式會被寫成值。
 *       表頭列請排除在選取範圍之外，不然表頭也會被排進資料裡。
 *
 * 安裝：Excel → Automate → New Script → 貼上 → 改名 → Save
 */

function main(workbook: ExcelScript.Workbook): void {
  const sheet: ExcelScript.Worksheet = workbook.getActiveWorksheet();
  const sel: ExcelScript.Range = workbook.getSelectedRange();
  const startRow: number = sel.getRowIndex();
  const rowCount: number = sel.getRowCount();

  if (rowCount < 2) {
    console.log("至少選兩列才有排序意義");
    return;
  }

  // ┄ [SORT:CODE:BEGIN]（由 build.py 產生，改規則請改 work/tools/excel-lib/sort-rules.ts）
  function norm(value: string | number | boolean): string {
    return String(value).trim().toUpperCase();
  }

  // 排序鍵讀 A、B、C、D 四欄（D 用兩次：先看塗層/基材，再看法規、再看作物質）
  const keyRange: ExcelScript.Range = sheet.getRangeByIndexes(startRow, 0, rowCount, 4);
  const keys: (string | number | boolean)[][] = keyRange.getValues();
  const values: (string | number | boolean)[][] = sel.getValues();

  // 2) B 欄：S8E / S19E / THM / Phth / 其他 / 空白
  function rankB(value: string | number | boolean): number {
    const t: string = norm(value);
    if (t === "S8E") return 0;
    if (t === "S19E") return 1;
    if (t === "THM") return 2;
    if (t.indexOf("PHTH") >= 0) return 3;
    if (t === "") return 5;
    return 4;
  }

  // 4) C 欄：US / Europe / Canada / International / 其他 / 空白
  function rankC(value: string | number | boolean): number {
    const t: string = norm(value);
    if (t === "UNITED STATES") return 0;
    if (t === "EUROPE") return 1;
    if (t === "CANADA") return 2;
    if (t === "INTERNATIONAL") return 3;
    if (t === "") return 5;
    return 4;
  }

  // 3) D 欄：Surface Coating / Substrate / 其他
  const D_COAT_OTHERS: number = 2;
  function rankDCoating(value: string | number | boolean): number {
    const t: string = norm(value);
    if (t.indexOf("SURFACE COATING") >= 0) return 0;
    if (t.indexOf("SUBSTRATE") >= 0) return 1;
    return D_COAT_OTHERS;
  }

  // 5) D 欄：ASTM / 16 CFR / CPSIA / California / Minnesota / 其他 / 空白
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

  // 6) D 欄：Pb / Cd / 其他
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

    // 第 5 條「其他」的字母順序先記下來，不要立刻 return（否則 Pb/Cd 永遠比不上）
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

    // 最後才用第 5 條「其他」的字母順序
    if (alpha !== 0) return alpha;

    // 穩定排序
    return x - y;
  });

  const out: (string | number | boolean)[][] = [];
  for (let k: number = 0; k < order.length; k++) {
    out.push(values[order[k]]);
  }
  sel.setValues(out);
  console.log("已重排 " + rowCount + " 列");
  // ┄ [SORT:CODE:END]
}
