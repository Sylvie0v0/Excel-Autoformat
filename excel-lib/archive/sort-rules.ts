/* ══════════════════════════════════════════════════════════════════
 * 排序規則 —— 唯一來源（single source of truth）
 *
 * 這個檔案不會被貼進 Excel。work/tools/excel-lib/build.py 會把下面兩段
 * 原封不動注入到兩個 Office Script：
 *
 *   work/tools/excel-sort.ts        只有排序
 *   work/tools/excel-autoformat.ts  排序 + 排版
 *
 *   SORT-DOC 區塊    檔頭的文件註解（會被貼成「 * 」開頭的註解行）
 *   SORT:CODE 區塊   實際程式碼（含前後 2 空白縮排）
 *
 * 改完規則跑：
 *   python3 work/tools/excel-lib/build.py           # 重新產生兩個腳本
 *   node    work/tools/excel-lib/test-sort.js       # 驗排序邏輯（必跑）
 *   python3 work/tools/excel-lib/build.py --check   # 只檢查有沒有過期
 *
 * 注入位置的要求：兩個腳本在 SORT:CODE 之前都必須已經有
 * sheet / sel / startRow / rowCount。
 * ══════════════════════════════════════════════════════════════════ */

/*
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
 */

/* ↓ 下面這段會被原封不動貼進腳本的 main() 裡，縮排照抄，不要動 */
// ┄ [SORT:CODE:BEGIN]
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
