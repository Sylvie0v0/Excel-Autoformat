/**
 * Excel 排序 + 排版（Office Script / Automate 用）
 *
 * 這是唯一的 Excel 腳本，排序規則也只寫在這裡一份——要改規則就直接改下面的
 * 程式碼，改完跑 `node excel-lib/test-sort.js` 驗一下。
 *
 * ── 排序規則（唯一來源就是這裡） ──
 * 【排序】依序（同一條比不出來才比下一條）：
 *   1. A 欄：A→Z（同值相鄰）
 *   2. B 欄：依「Short name」優先順序表排序；其他 SM-/JFSL-/一般測試分別按字母排序；空白最後
 *   3. D 欄：含 "Surface Coating" → 含 "Substrate" → 其他
 *   4. C 欄：Country group priority 1→9：
 *      United States → Canada → Europe → Other European countries →
 *      Australia／New Zealand → Other Asian countries → Other Middle East countries →
 *      Other countries → International；同組按字母 → 空白
 *   5. D 欄：含 "ASTM" → 含 "16 CFR" → 含 "CPSIA" → 含 "California" → 含 "Minnesota" → 其他（A→Z）→ 空白
 *   6. D 欄：含 "Pb" → 含 "Cd" → 其他
 *
 * 註：第 5 條「其他」的字母順序不會立刻生效——要等第 6 條的 Pb/Cd 也比完
 * 才輪到它，否則 "Total Pb" 會排到 "TSCA" 後面去。
 *
 * 【排版】
 *   - D 欄寬 = 70 字元
 *   - 列高由 D 欄決定（下限 33 pt）
 *   - E 欄寬：收到「剛好不超過 D 的高度」的最小寬度（20～60 字元）
 *   - D、H、I 欄開啟自動換行，列高會依這幾欄的內容自動長高
 *
 * 注意：排序是把測試表的儲存格重新排列，公式會被寫成值。
 *
 * 安裝：Excel → Automate → New Script → 貼上 → 改名 → Save
 *
 * 執行前不用先選取：F7 的 "Breakdown version" 是表頭，程式會用它找出整張測試表，
 * 自動把 A8:I<最後一列> 當作排序範圍（不含表頭）。
 */

type CellValue = string | number | boolean;

function main(workbook: ExcelScript.Workbook): void {
  const sheet: ExcelScript.Worksheet = workbook.getActiveWorksheet(); //Get the active worksheet

  const dataRange: ExcelScript.Range | undefined = findTestRange(sheet); // 找出測試表範圍（A8:I<最後一列>，不含表頭）
  if (!dataRange) {
    return;
  }

  sortTestRange(sheet, dataRange); // 排序測試表範圍（A8:I<最後一列>，不含表頭）
  layoutTestRange(sheet, dataRange); // 排版測試表範圍（A8:I<最後一列>，不含表頭）
}

function findTestRange(sheet: ExcelScript.Worksheet): ExcelScript.Range | undefined {
  // ── 自動找出測試表範圍（不用手動選取）────────────────
  // F7 固定是表頭，F7 = "Breakdown version"（用 F 欄做錨點）。
  // getSurroundingRegion() 會由 F7 向外長，直到碰到空白列／空白欄為止：
  // 只用它來算列數；闊度固定取 A–I 九欄（H:I 是合併格，I 自己沒有值，
  // surrounding region 可能只數到 H）。再扣掉 header。
  const headerCell: ExcelScript.Range = sheet.getRange("F7");
  const headerText: string = String(headerCell.getValue()).trim();
  if (headerText !== "Breakdown version") {
    console.log("找不到測試表：F7 應是 \"Breakdown version\"，現在是「" + headerText + "」。已停手。");
    return undefined;
  }
  const table: ExcelScript.Range = headerCell.getSurroundingRegion();
  const startRow: number = table.getRowIndex() + 1; // 0-based：第 8 列
  const rowCount: number = table.getRowCount() - 1;  // 扣掉第 7 列 header
  const dataRange: ExcelScript.Range = sheet.getRangeByIndexes(startRow, 0, rowCount, 9); // A–I 九欄

  console.log("自動範圍：" + dataRange.getAddress() + "（" + rowCount + " 列）");

  if (rowCount < 2) {
    console.log("至少選兩列才值得排序");
    return undefined;
  }
  return dataRange;
}

function sortTestRange(sheet: ExcelScript.Worksheet, dataRange: ExcelScript.Range): void {
  const startRow: number = dataRange.getRowIndex();
  const rowCount: number = dataRange.getRowCount();

  // ══════════════════════════════════════════════════════
  // 第一部分：排序
  // ══════════════════════════════════════════════════════

  // ┄ [SORT:CODE:BEGIN]（test-sort.js 會抽這段來跑，標記不要刪）
  // 欄位代號（0 = A）：排序用到的四欄
  const COL = { lab: 0, shortName: 1, country: 2, testName: 3 };
  // 整段排序的流程只有三步：
  //   1. 把要用來比較的 A–D 欄讀成 keys，把整列資料讀成 values
  //   2. 把「第幾列」的編號 order = [0, 1, 2, …] 依六條規則排序
  //   3. 照 order 的次序把 values 的列重新排好，一次寫回測試表範圍
  // 下面用 rank 函式把「文字」換成「等級數字」，讓 sort 只要比數字就好。

  function norm(value: CellValue): string {
    // 先把值變成字串、去掉前後空白、全部轉大寫。
    // 這樣 " s8e " 和 "S8E" 會被當成一樣，比對時就不分大小寫。
    // 注意：這只是拿來比較的副本；最後寫回去的還是 values 裡原本的值。
    return String(value).trim().toUpperCase();
  }

  // 排序鍵讀 A(lab)、B(shortName)、C(country)、D(testName) 四欄（D 用兩次：先看塗層/基材，再看法規、再看作物質）
  // getRangeByIndexes(起始列, 起始欄, 列數, 欄數)：
  //   這裡是「從 startRow 開始、第 0 欄（A）開始、共 rowCount 列、4 欄寬」。
  // keys[i] 和 values[i] 是同一列的資料：前者只有 A–D，後者是整列 A–最後一欄。
  const keyRange: ExcelScript.Range = sheet.getRangeByIndexes(startRow, COL.lab, rowCount, COL.testName + 1);
  const keys: CellValue[][] = keyRange.getValues();
  const values: CellValue[][] = dataRange.getValues();

  // 2) B(shortName) 欄：依 Short name 優先順序表排序
  // 數字越小排越前。
  // 這個等級就是 short name 在下面 priority 陣列裡的位置（index）：
  //   1. priority 只建立一次
  //   2. 一開頭就把 priority 做成 Map（short name -> index）
  //   3. rankB 只做 Map 查表，不用每次都掃 125 個字串
  const priority: string[] = [
    "S8E", "S19E", "S19E-OT", "Cr3+6", "ExHM", "Ex-HM", "THM", "THM-Mic",
    "Boric", "Cr-GRAS", "NIOSH", "Wipe", "Ni-Spot", "Ni-ST", "Ni-R",
    "Ni-release", "Phth-R", "Phth-C", "BPA", "BPS", "BPA/BPS", "M-BPA",
    "Phenol", "M-phenol", "PAH", "OTC", "HCHO-Spot", "HCHO-ST", "HCHO",
    "HCHO-T", "HCHO-AATCC", "HCHO-P", "HCHO-W", "SCCP", "MCCP", "S&MCCP",
    "Styrene", "Toluene", "Benzene", "Xylene", "VA", "Quinoline", "pH",
    "pH-T", "CF", "PCP", "PBT", "PBT-C", "PCB", "FR", "FR-Br", "FR-Phos",
    "FR-PVC", "FR-Tris", "TDCPP", "HBCDD", "AP/APEO", "AP", "APEO", "AZO",
    "Aniline", "PAAB", "PAA", "D-Dye", "DDye", "DMAC", "DMFa", "DMFu",
    "NMP", "Hexachlorobenzene", "N-Nitrosamines", "Halogen", "PFAS-TF", "TF",
    "PFAS", "PFOS", "SVHC", "SVHC(Non-metal)", "SVHC (Non-metal)",
    "SVHC (Metal)", "16 CFR 1500.14", "GC Scan", "FDA-PECO", "FDA-PEHO",
    "FDA-PPCO", "FDA-PPHO", "FDA-VCM", "VCM", "FDA175.300", "FDA176.170",
    "FDA-177.1010", "FDA177.1210", "FDA-177.1240", "FDA-177.1350",
    "FDA-177.146", "FDA 177.1500", "FDA 177.1580", "FDA 177.1630",
    "FDA 177.1640", "FDA 177.1660", "FDA177.1810", "FDA177.1830",
    "FDA 177.2420", "FDA 177.2440", "FDA 177.2600", "FDA177.2600",
    "FDA177.2800", "FDA 180.22/181.32", "FDA180.22", "FDA-180.22", "OM",
    "OM-Sub", "LFGB-ExCom", "VOM", "SM-HM", "SM-PAA",
    "Other \"SM-\" related tests", "Butadiene", "Peroxide",
    "L-Pb&Cd", "FCM-CF", "OptBri",
    "\"JFSL-\" related tests", "KMnO4",
    "Other tests"
  ];

  // 用 priority 造 lookup table：key = short name，value = ranking。
  const SHORT_NAME_RANK: Map<string, number> = new Map<string, number>();
  for (let i: number = 0; i < priority.length; i++) {
    SHORT_NAME_RANK.set(priority[i], i);
  }

  // 這三個不是真的 short name，是 priority 裡面用來「佔位」的等級：
  // 未列在 priority 的 SM-…、JFSL-…、以及其他測試，會分別歸入這一級。
  // 用 indexOf 找它們在 priority 的位置，而不是寫死數字；
  // 以後在 priority 加減項目，這些等級會自動跟着移動。
  const SM_OTHER_RANK: number = priority.indexOf('Other "SM-" related tests');
  const JFSL_OTHER_RANK: number = priority.indexOf('"JFSL-" related tests');
  const OTHER_TEST_RANK: number = priority.indexOf('Other tests');
  if (SM_OTHER_RANK < 0 || JFSL_OTHER_RANK < 0 || OTHER_TEST_RANK < 0) {
    throw new Error("rankB priority table is missing an 'other' group label");
  }
  // 沒有 short name（空白儲存格）排最後。它的等級 = priority 的長度（全部等級之後）。
  const BLANK_RANK: number = priority.length;

  function rankB(value: CellValue): number {
    const t: string = String(value);

    // 第一步：空白格排在最後。
    if (t === "") return BLANK_RANK;

    // 第二步：priority 表裡有這個短名 → 直接回傳它的 index。
    // Map.get 回傳 number 或 undefined：undefined 代表「表裡沒有」。
    const exact: number | undefined = SHORT_NAME_RANK.get(t);
    if (exact !== undefined) return exact;

    // 第三步：表裡沒有的名字，看開頭字首分組（同組稍後按字母排）：
    //   SM-…   → 「Other SM-」那一級
    //   JFSL-… → 「Other JFSL-」那一級
    if (t.indexOf("SM-") === 0) return SM_OTHER_RANK;
    if (t.indexOf("JFSL-") === 0) return JFSL_OTHER_RANK;

    // 其他未列出的名字 → 最後的「Other tests」那一級。
    return OTHER_TEST_RANK;
  }

  // 4) C 欄：Country → country group 的排序等級
  // 等級 = Country group 的 priority（1 最前，9 最後）：
  //   1 United States → 2 Canada → 3 Europe → 4 Other European countries
  //   → 5 Australia / New Zealand → 6 Other Asian countries
  //   → 7 Other Middle East countries → 8 Other countries → 9 International
  // 同一 group 內按 country 字母排（下面的比較器做）。
  // 表上沒有列的 country（例如舊檔見到的 North-America）當「Other countries」；
  // 空白排最後（等級 10）。
  const COUNTRY_GROUPS: { priority: number; countries: string[] }[] = [
    { priority: 1, countries: ["United States"] },
    { priority: 2, countries: ["Canada"] },
    { priority: 3, countries: ["Europe"] },
    { priority: 4, countries: [
      "United Kingdom", "Denmark", "France", "Germany", "Italy", "Netherlands",
      "Norway", "Sweden", "Switzerland", "Spain", "Czech Republic"
    ] },
    { priority: 5, countries: ["Australia", "New Zealand"] },
    { priority: 6, countries: [
      "South Korea", "Taiwan, China", "China", "Hong Kong SAR, China", "Japan",
      "Singapore", "Malaysia", "Thailand", "Vietnam"
    ] },
    { priority: 7, countries: [
      "United Arab Emirates", "Saudi Arabia", "Bahrain", "Kuwait", "Qatar", "Oman", "Jordan"
    ] },
    { priority: 8, countries: ["Brazil", "Mercosur"] },
    { priority: 9, countries: ["International"] }
  ];
  const COUNTRY_RANK: Map<string, number> = new Map<string, number>();
  for (let g: number = 0; g < COUNTRY_GROUPS.length; g++) {
    for (let c: number = 0; c < COUNTRY_GROUPS[g].countries.length; c++) {
      COUNTRY_RANK.set(COUNTRY_GROUPS[g].countries[c], COUNTRY_GROUPS[g].priority);
    }
  }
  // 舊 BD 檔的香港寫法沒有逗號（Hong Kong SAR China）；同一個 group 6。
  COUNTRY_RANK.set("Hong Kong SAR China", 6);
  const OTHER_COUNTRY_RANK: number = 8;
  const BLANK_COUNTRY_RANK: number = 10;

  function rankC(value: CellValue): number {
    const t: string = String(value);
    if (t === "") return BLANK_COUNTRY_RANK;

    const exact: number | undefined = COUNTRY_RANK.get(t);
    if (exact !== undefined) return exact;

    return OTHER_COUNTRY_RANK;
  }

  // 3) D 欄：Surface Coating / Substrate / 其他
  // D 欄會分三次看：先看這一段叫什麼（塗層／基材／其他），
  // 之後再看法規類別，最後才看 Pb/Cd。
  // D_COAT_OTHERS 是「其他」的等級，命名起來讓下面 alpha 的邏輯讀得懂。
  const D_COAT_OTHERS: number = 2;
  function rankDCoating(value: CellValue): number {
    const t: string = norm(value);
    if (t.indexOf("SURFACE COATING") >= 0) return 0;
    if (t.indexOf("SUBSTRATE") >= 0) return 1;
    return D_COAT_OTHERS;
  }

  // 5) D 欄：ASTM / 16 CFR / CPSIA / California / Minnesota / 其他 / 空白
  // 「其他」等級是 D_STD_OTHERS（5）、空白是 6。
  // 注意：其他（5）和空白（6）不是按字母排，字母只會在同為「其他」時才出場，
  // 而且它的比較要等到第 6 條 Pb/Cd 也比完——這段在下面的 sort 裡有註解。
  const D_STD_OTHERS: number = 5;
  function rankDStd(value: CellValue): number {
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
  // 含 "PB" → 0、含 "CD" → 1，其餘都是 2。
  // 因為已經 norm 轉大寫，這裡用 indexOf("PB") 就能不分大小寫找到。
  function rankDSubstance(value: CellValue): number {
    const t: string = norm(value);
    if (t.indexOf("PB") >= 0) return 0;
    if (t.indexOf("CD") >= 0) return 1;
    return 2;
  }

  const order: number[] = [];
  // order = [0, 1, 2, …, rowCount - 1]：每個位置先放「原本的列號」。
  // 我們不動資料，只把這一串列號排序；排完它代表「新的第幾列要拿原本哪一列」。
  for (let i: number = 0; i < rowCount; i++) {
    order.push(i);
  }

  // B 欄等級每列先算一次放進 bRanks。
  // 比較器每次比較兩列時，直接用 bRanks[x]、bRanks[y]，
  // 不用每次比較都再 norm + Map lookup 一次。
  const bRanks: number[] = [];
  for (let i: number = 0; i < rowCount; i++) {
    bRanks.push(rankB(keys[i][COL.shortName]));
  }

  order.sort((x: number, y: number) => {
    // 這個比較函式是 sort 的核心：回傳負數 → x 排前面、正數 → y 排前面、
    // 0 → 分不出勝負（交回給 sort，平手時會保持原本的次序）。
    // 程式是一層層往下問：上一條規則分不出勝負，才輪到下一條。
    // x、y 都是「原本的列號」，所以 keys[x] 就是 x 那一列的 A–D 欄值。

    // 1) A
    // 第 1 條：A 欄按字母 A→Z。字串的 < 和 > 是逐字比較代碼順序，
    // 因為 norm 已轉大寫，所以是「不計大小寫」的字母序。
    const a1: string = norm(keys[x][COL.lab]);
    const a2: string = norm(keys[y][COL.lab]);
    if (a1 < a2) return -1;
    if (a1 > a2) return 1;

    // 2) B
    // 第 2 條：B 欄照 rankB 的等級排；同一等級按字母 A→Z 分先後。
    const b1r: number = bRanks[x];
    const b2r: number = bRanks[y];
    if (b1r !== b2r) return b1r - b2r;
    // 同一個 rank 的話（空白除外）按字母 A→Z 分先後。
    // priority 表內的名字同級＝同一個名字，字母比較不會改變次序；
    // 真正會用到這一步的是「其他 SM-」「其他 JFSL-」「Other tests」這三組。
    // 空白全部同級，不用比字母，直接交給下一條規則。
    if (b1r !== BLANK_RANK) {
      const b1: string = norm(keys[x][COL.shortName]);
      const b2: string = norm(keys[y][COL.shortName]);
      if (b1 < b2) return -1;
      if (b1 > b2) return 1;
    }

    // 3) D：Surface Coating / Substrate
    // 第 3 條：D 欄，Surface Coating 最先、Substrate 次之、其他最後。
    const d1c: number = rankDCoating(keys[x][COL.testName]);
    const d2c: number = rankDCoating(keys[y][COL.testName]);
    if (d1c !== d2c) return d1c - d2c;

    // 4) C
    // 第 4 條：C 欄按照 country group 的 priority 排。
    // 同一 group（例如 Other European countries）內按 country 字母 A→Z。
    const c1r: number = rankC(keys[x][COL.country]);
    const c2r: number = rankC(keys[y][COL.country]);
    if (c1r !== c2r) return c1r - c2r;
    if (c1r !== BLANK_COUNTRY_RANK) {
      const c1: string = norm(keys[x][COL.country]);
      const c2: string = norm(keys[y][COL.country]);
      if (c1 < c2) return -1;
      if (c1 > c2) return 1;
    }

    // 5) D：ASTM / 16 CFR / CPSIA / California / Minnesota
    // 第 5 條：D 欄的法規類別。先照 rankDStd 的等級分組。
    const d1s: number = rankDStd(keys[x][COL.testName]);
    const d2s: number = rankDStd(keys[y][COL.testName]);
    if (d1s !== d2s) return d1s - d2s;

    // 第 5 條的「其他」有個小陷阱：規則說「其他」要按字母排，
    // 但條列的順序是：先比第 5 條（法規）、再比第 6 條（Pb/Cd）、
    // 之後才輪到第 5 條「其他」的字母序。
    // 所以這裡只先算出字母比較的結果（-1 / 0 / 1）存進 alpha，先不 return；
    // 要等第 6 條也比完、仍然是平手，最後才拿 alpha 來決勝負。
    // （若現在就 return，Total Pb 會跟 TSCA 這類「其他」混在一起按字母排，
    //   而不是先分成 Pb 一組、Cd 一組。）
    let alpha: number = 0;
    if (d1s === D_STD_OTHERS) {
      const t1: string = norm(keys[x][COL.testName]);
      const t2: string = norm(keys[y][COL.testName]);
      if (t1 < t2) alpha = -1;
      else if (t1 > t2) alpha = 1;
    }

    // 6) D：Pb / Cd
    // 第 6 條：含 PB → 含 CD → 其他。到這裡才輪到 Pb/Cd 分組。
    const d1p: number = rankDSubstance(keys[x][COL.testName]);
    const d2p: number = rankDSubstance(keys[y][COL.testName]);
    if (d1p !== d2p) return d1p - d2p;

    // 最後才用第 5 條「其他」的字母順序
    // 到這裡中間幾層都平手了，才輪到剛剛暫存的 alpha。
    // 若 alpha 也是 0（字母也一樣），才會走到下面的最後一關。
    if (alpha !== 0) return alpha;

    // 穩定排序
    // 六條規則全都分不出勝負 → 用原本的列號 x - y 排。
    // 小列號放前面，代表同分的列保持它們在原表裡本來的上下次序。
    // JavaScript 的 sort 本身已經穩定，這行是把「同分就照原次序」明寫出來。
    return x - y;
  });

  const out: CellValue[][] = [];
  // 把排好的列號換回真正的資料：order[k] 是「第 k 位要放哪一列」。
  // 例如 order 是 [2, 0, 1]，就輸出 [values[2], values[0], values[1]]。
  // 最後一次 setValues 寫回測試表範圍（整列一起搬，而不是逐列寫）。
  for (let k: number = 0; k < order.length; k++) {
    out.push(values[order[k]]);
  }
  dataRange.setValues(out);
  console.log("已重排 " + rowCount + " 列");
  // ┄ [SORT:CODE:END]
}

function layoutTestRange(sheet: ExcelScript.Worksheet, dataRange: ExcelScript.Range): void {
  const startRow: number = dataRange.getRowIndex();
  const rowCount: number = dataRange.getRowCount();

  // ══════════════════════════════════════════════════════
  // 第二部分：排版
  //   目標：不切字、不取消自動換行的前提下，把測試表的列高壓到最低。
  //   手段：D 40–100、E 15–40、H+I 合計 30–50（單位＝Excel 欄寬字元數；只調 I，H 固定）。
  //   作法：先把三處寬度開到最大 → autofitRows 量出「理論最低列高」，
  //         再把各欄收到「還能維持同樣列高」的最小寬度（不浪費寬度）。
  //   D／E 不是合併格 → 交給 autofitRows；H:I 是合併格 → 自己估（每行 16.5pt）。
  // ══════════════════════════════════════════════════════

  // ┄ [LAYOUT:CODE:BEGIN]（test-layout.js 會抽這段來跑，標記不要刪）
  // ── 可調參數（單位：寬度 = Excel 字元數，高度 = pt）────────
  const D_MIN_CH: number = 40;      // D 欄最窄
  const D_MAX_CH: number = 100;     // D 欄最寬
  const E_MIN_CH: number = 15;      // E 欄最窄
  const E_MAX_CH: number = 40;      // E 欄最寬
  const HI_MIN_CH: number = 30;     // H+I 合計參考下限（低於此只提示，不會強迫加寬）
  const HI_MAX_CH: number = 50;     // H+I 合計最寬（只調 I，H 固定）
  const MIN_ROW_PT: number = 33;    // 列高下限
  const LINE_PT: number = 16.5;     // H:I 每一行文字的高度
  const FILL: number = 0.88;        // 可用寬度打折，寧可早換行也不要被切
  const EPS_PT: number = 0.51;      // 列高比較容差（Excel 會取整）
  const WIDTH_STEP_CH: number = 0.5; // 輸出的欄寬一律是 0.5 的倍數（1 就改成 1）

  // Excel 的欄寬：UI（Format → Column Width）顯示「字元數」，可以有兩位小數，例如 24.83；
  // API 吃「pt」。換算（Excel 自己就是這樣算的，這裡不取整，數值才對得回去）：
  //   寬度 pt = (字元 * 7 + 5) * 0.75
  function charsToPt(ch: number): number {
    return (ch * 7 + 5) * 0.75;
  }
  function ptToChars(pt: number): number {
    const c: number = (pt / 0.75 - 5) / 7;
    return c > 1 ? c : 1;
  }

  // 一次讀完 A–L 的內容，避免逐格呼叫 API
  const grid: CellValue[][] = sheet.getRangeByIndexes(startRow, 0, rowCount, 12).getValues();

  function cellText(r: number, c: number): string {
    const rr: number = r - startRow;
    if (rr >= 0 && rr < grid.length && c >= 0 && c < grid[rr].length) {
      const v = grid[rr][c];
      return v === null || v === undefined ? "" : String(v);
    }
    return "";
  }

  function textUnits(t: string): number {
    let u: number = 0;
    for (let k: number = 0; k < t.length; k++) {
      u += t.charCodeAt(k) > 255 ? 2 : 1;
    }
    return u;
  }

  // 模擬 Excel 換行：英文按單字、中文逐字，單字比整行寬才硬切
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

      const u: number = textUnits(token);

      if (u > width) {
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

  // 合併區域（沒有就空陣列）
  const spans: { r1: number; r2: number; c1: number; c2: number }[] = [];
  try {
    const mergedAreas: ExcelScript.RangeAreas = dataRange.getMergedAreas();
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

  // ── 欄位代號：D=3、E=4、H=7、I=8 ────────────────────
  const H_CHARS: number = ptToChars(sheet.getRange("H:H").getFormat().getColumnWidth());
  const I_CURRENT_CH: number = ptToChars(sheet.getRange("I:I").getFormat().getColumnWidth());
  // H+I 只准擴大、不准縮：下界 = 現在的 I，上限 = 合計 HI_MAX_CH
  // （H 可能像 24.83 這種小數，所以「對齊 0.5」要對 I，不是對合計）
  const I_FLOOR_CH: number = I_CURRENT_CH > 1 ? I_CURRENT_CH : 1;
  const I_CAP_CH: number = HI_MAX_CH - H_CHARS;
  const I_MAX_CH: number = I_CAP_CH > I_FLOOR_CH ? I_CAP_CH : I_FLOOR_CH;
  if (I_CAP_CH < I_FLOOR_CH) {
    console.log(
      "⚠ H+I 現值已是 " + (H_CHARS + I_FLOOR_CH).toFixed(2) + " 字元（超過 " + HI_MAX_CH +
      "），不能再縮也不能再擴，I 維持 " + I_FLOOR_CH.toFixed(2)
    );
  }

  function linesIn(c: number, r: number, ch: number): number {
    const text: string = cellText(r, c);
    if (!text) return 1;
    return Math.max(1, wrapLineCount(text, ch * FILL));
  }

  // H:I 合併格：寬度 = H（固定）+ I（可調），回傳這列需要幾行
  function linesHI(r: number, hiCh: number): number {
    const sp = spanOf(r, 7);
    const text: string = cellText(sp.r1, sp.c1);
    if (!text) return 1;
    const iCh: number = hiCh - H_CHARS > 1 ? hiCh - H_CHARS : 1;
    return Math.max(1, wrapLineCount(text, (H_CHARS + iCh) * FILL));
  }

  // 合併格跨多列時，高度平均分攤
  function hiRowHeight(r: number, hiCh: number): number {
    const sp = spanOf(r, 7);
    const k: number = sp.r2 - sp.r1 + 1;
    return (linesHI(r, hiCh) * LINE_PT) / k;
  }

  function applyWidths(dCh: number, eCh: number, iCh: number): void {
    sheet.getRange("D:D").getFormat().setColumnWidth(charsToPt(dCh));
    sheet.getRange("E:E").getFormat().setColumnWidth(charsToPt(eCh));
    sheet.getRange("I:I").getFormat().setColumnWidth(charsToPt(iCh));
  }

  const rows: ExcelScript.Range[] = [];
  for (let i: number = 0; i < rowCount; i++) {
    rows.push(sheet.getRangeByIndexes(startRow + i, 0, 1, 1).getEntireRow());
  }

  function readHeights(): number[] {
    const out: number[] = [];
    for (let i: number = 0; i < rows.length; i++) {
      out.push(rows[i].getFormat().getRowHeight());
    }
    return out;
  }

  // 開啟自動換行（H 是 H:I 的左上角，只開 I 沒用）
  const WRAP_COLUMNS: string[] = ["D", "H", "I"];
  for (let w: number = 0; w < WRAP_COLUMNS.length; w++) {
    sheet.getRange(WRAP_COLUMNS[w] + ":" + WRAP_COLUMNS[w]).getFormat().setWrapText(true);
  }

  // ── 步驟 1：寬度全開，量出理論最低列高 ──────────────
  applyWidths(D_MAX_CH, E_MAX_CH, I_MAX_CH);
  dataRange.getFormat().autofitRows();
  const hAtMax: number[] = readHeights();

  const targetH: number[] = [];
  let hStar: number = MIN_ROW_PT;
  for (let i: number = 0; i < rowCount; i++) {
    const r: number = startRow + i;
    let t: number = MIN_ROW_PT;
    if (hAtMax[i] > t) t = hAtMax[i];
    const hi: number = hiRowHeight(r, H_CHARS + I_MAX_CH);
    if (hi > t) t = hi;
    targetH.push(t);
    if (t > hStar) hStar = t;
  }

  // ── 步驟 2：收到「還能維持 targetH」的最小寬度 ──────
  function fitsD(ch: number): boolean {
    for (let i: number = 0; i < rowCount; i++) {
      if (linesIn(3, startRow + i, ch) * LINE_PT > targetH[i] + EPS_PT) return false;
    }
    return true;
  }
  function fitsE(ch: number): boolean {
    for (let i: number = 0; i < rowCount; i++) {
      if (linesIn(4, startRow + i, ch) * LINE_PT > targetH[i] + EPS_PT) return false;
    }
    return true;
  }
  function fitsHI(iCh: number): boolean {
    for (let i: number = 0; i < rowCount; i++) {
      if (hiRowHeight(startRow + i, H_CHARS + iCh) > targetH[i] + EPS_PT) return false;
    }
    return true;
  }

  // 找「還能維持 targetH」的最小寬度。寬度是連續值（Excel 可到 0.01 字元），
  // 用二分搜尋；fits 對寬度是單調的（越寬只會越少行），所以二分一定收斂。
  function snapUp(ch: number, maxCh: number): number {
    return Math.min(maxCh, Math.ceil(ch / WIDTH_STEP_CH) * WIDTH_STEP_CH);
  }

  function smallestFitting(minCh: number, maxCh: number, fits: (ch: number) => boolean): number {
    // 已經塞得下就維持原值（H+I 這條路徑下＝完全不動，避免多擴 0.3 這種沒必要的寬度）
    if (fits(minCh)) return minCh;
    if (!fits(maxCh)) return maxCh;   // 到上限都塞不下，照上限走並由呼叫端警告
    let lo: number = minCh;
    let hi: number = maxCh;
    for (let k: number = 0; k < 24; k++) {
      const mid: number = Math.round(((lo + hi) / 2) * 100) / 100;
      if (mid <= lo || mid >= hi) break;
      if (fits(mid)) {
        hi = mid;
      } else {
        lo = mid;
      }
    }
    // 往上取到 0.5 的倍數（往上是為了保證塞得下，不會因為取整而少 0.1 就換行）
    return snapUp(hi, maxCh);
  }

  const dCh: number = smallestFitting(D_MIN_CH, D_MAX_CH, fitsD);
  const eCh: number = smallestFitting(E_MIN_CH, E_MAX_CH, fitsE);
  const iCh: number = smallestFitting(I_FLOOR_CH, I_MAX_CH, fitsHI);
  const hiCh: number = H_CHARS + iCh;

  // ── 步驟 3：套用寬度 → autofit → 取三者較大者 ──────
  applyWidths(dCh, eCh, iCh);
  dataRange.getFormat().autofitRows();
  const hAtFinal: number[] = readHeights();

  const finalH: number[] = [];
  let grew: number = 0;
  for (let i: number = 0; i < rowCount; i++) {
    const r: number = startRow + i;
    let h: number = MIN_ROW_PT;
    if (hAtFinal[i] > h) h = hAtFinal[i];
    const hi: number = hiRowHeight(r, hiCh);
    if (hi > h) h = hi;
    if (h > targetH[i] + EPS_PT) grew++;
    finalH.push(Math.round(h));
  }

  // ── 步驟 4：套用列高（連續同高的列併成一次寫） ──────
  let i: number = 0;
  while (i < rowCount) {
    let j: number = i;
    while (j + 1 < rowCount && Math.abs(finalH[j + 1] - finalH[i]) < 0.5) {
      j++;
    }
    const block: ExcelScript.Range = sheet.getRangeByIndexes(startRow + i, 0, j - i + 1, 1).getEntireRow();
    block.getFormat().setRowHeight(finalH[i]);
    i = j + 1;
  }

  const usedI: number = hiCh - H_CHARS > 1 ? hiCh - H_CHARS : 1;
  function fmtCh(ch: number): string {
    return String(Math.round(ch * 100) / 100);
  }
  console.log(
    "欄寬：D=" + fmtCh(dCh) + "、E=" + fmtCh(eCh) + "、H+I=" + fmtCh(hiCh) +
    " 字元（I=" + fmtCh(usedI) + "）"
  );
  console.log("最低可能列高 " + Math.round(hStar) + "pt（下限 " + MIN_ROW_PT + "pt）");
  if (grew > 0) {
    console.log("⚠ 有 " + grew + " 列在最終寬度下比預估高（autofit 與估算有差），已照實際需要加高，不會切字");
  }
  // ┄ [LAYOUT:CODE:END]
}
