/**
 * Excel sort + layout (for Office Script / Automate)
 *
 * This is the only Excel script, and the sorting rules live only here.
 * To change them, edit the code below and run `node excel-lib/test-sort.js`.
 *
 * ── Sorting rules (single source of truth) ──
 * Sort in this order (move to the next rule only when tied):
 *   1. Column A: LAB_CODE_PRIORITY order (C15 → C07 → … → AFSH-M); unknown lab codes → blank
 *   2. Column B: Short name priority list → blanks last
 *   3. Column D: Contains "Surface Coating" → contains "Substrate" → other
 *   4. Column C: Country priority list → blanks last
 *   5. Column D: contains "ASTM" → contains "16 CFR" → contains "CPSIA" → contains "California" →
 *      contains "Minnesota" → other (A→Z) → blank
 *   6. Column D: contains "Pb" → contains "Cd" → other
 *
 * Note: the alphabetical order for "other" in rule 5 does not apply immediately — it waits
 * until rule 6 (Pb/Cd) has also been compared, otherwise "Total Pb" would sort after "TSCA".
 *
 * ── Layout ──
 *   - Column D width = 70 characters
 *   - Row height is driven by column D (minimum 33 pt)
 *   - Column E width: the smallest width that does not exceed the height of D (20–60 characters)
 *   - Columns D, H, I have wrap text enabled; row height grows with their content
 *
 * Note: sorting rearranges test-table cells; formulas are written back as values.
 *
 * Install: Excel → Automate → New Script → paste → rename → Save
 *
 * No need to select anything before running: F7's "Breakdown version" is the header.
 * The script uses it to find the whole test table and treats A8:I<last row> as the
 * sort range (header excluded).
 */

type CellValue = string | number | boolean;

function main(workbook: ExcelScript.Workbook): void {
  const sheet: ExcelScript.Worksheet = workbook.getActiveWorksheet(); // Get the active worksheet

  const dataRange: ExcelScript.Range | undefined = findTestRange(sheet); // Find the test-table range (A8:I<last row>, header excluded)
  if (!dataRange) {
    return;
  }

  sortTestRange(sheet, dataRange); // Sort the test-table range (A8:I<last row>, header excluded)
  layoutTestRange(sheet, dataRange); // Lay out the test-table range (A8:I<last row>, header excluded)
}

function findTestRange(sheet: ExcelScript.Worksheet): ExcelScript.Range | undefined {
  // ── Find the test-table range automatically (no manual selection) ────────
  // F7 is always the header: F7 = "Breakdown version" (column F is the anchor).
  // getSurroundingRegion() grows from F7 until it hits blank rows/columns:
  // We only use it to count rows. Width is fixed to A–I (9 columns): H:I is merged and I has no value,
  // so the surrounding region may only reach H. Then subtract the header row.
  const headerCell: ExcelScript.Range = sheet.getRange("F7");
  const headerText: string = String(headerCell.getValue()).trim();
  if (headerText !== "Breakdown version") {
    console.log("找不到測試表：F7 應是 \"Breakdown version\"，現在是「" + headerText + "」。已停手。");
    return undefined;
  }
  const table: ExcelScript.Range = headerCell.getSurroundingRegion();
const startRow: number = table.getRowIndex() + 1; // 0-based: row 8
const rowCount: number = table.getRowCount() - 1;  // subtract the row-7 header
const dataRange: ExcelScript.Range = sheet.getRangeByIndexes(startRow, 0, rowCount, 9); // columns A–I (9 columns)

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

  // ┄ [SORT:CODE:BEGIN] (test-sort.js extracts this block to run; keep the marker)
  //region Setup — keys, values, norm
  // Column constants (0 = A): the four columns used for sorting
  const COL = { lab: 0, shortName: 1, country: 2, testName: 3 };
  // The sorting flow has three steps:
  //   1. Read columns A–D into keys for comparison, and the full rows into values
  //   2. Sort the row numbers order = [0, 1, 2, …] using the six rules
  //   3. Reorder the rows of values by order and write them back to the test-table range
  // The rank functions below turn text into level numbers, so sort only has to compare numbers.

  function norm(value: CellValue): string {
    // Trim whitespace and uppercase for case-insensitive comparison
    return String(value).trim().toUpperCase();
  }

  // Sort keys come from A(lab), B(shortName), C(country), D(testName); D is used again for coating/substrate, standard, and substance.
  // getRangeByIndexes(startRow, startCol, rowCount, colCount):
  //   here: from startRow, column 0 (A), for rowCount rows, 4 columns wide.
  // keys[i] and values[i] are the same row: keys has A–D only; values is the full row A through the last column.
  const keyRange: ExcelScript.Range = sheet.getRangeByIndexes(startRow, COL.lab, rowCount, COL.testName + 1);
  const keys: CellValue[][] = keyRange.getValues();
  const values: CellValue[][] = dataRange.getValues();
  //endregion

  //region Priority lists — single source of order
  const LAB_CODE_PRIORITY: string[] = [
    "C15", "C07", "C11", "C13", "C20", "C22", "C17",
    "CMHK-C", "BVHK-C", "STDG-C", "BVSZ-C", "TSSH-C", "GZTC-C", "SQFS-C",
    "EMSZ-C", "HQFS-C", "EFFR-C", "CMHK-M", "ALHK-M", "UTLS-M", "AFSH-M"
  ];

  const SHORT_NAME_PRIORITY: string[] = [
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

  const COUNTRY_PRIORITY: string[] = [
    "United States",
    "Canada",
    "Europe",
    "United Kingdom",
    "Denmark",
    "France",
    "Germany",
    "Italy",
    "Netherlands",
    "Norway",
    "Sweden",
    "Switzerland",
    "Spain",
    "Czech Republic",
    "Australia",
    "New Zealand",
    "South Korea",
    "Taiwan, China",
    "China",
    "Hong Kong SAR, China",
    "Hong Kong SAR China",
    "Japan",
    "Singapore",
    "Malaysia",
    "Thailand",
    "Vietnam",
    "United Arab Emirates",
    "Saudi Arabia",
    "Bahrain",
    "Kuwait",
    "Qatar",
    "Oman",
    "Jordan",
    "Brazil",
    "Mercosur",
    "International"
  ];
  //endregion

  //region 1 Lab code priority (Col A)
  const LAB_CODE_RANK: Map<string, number> = new Map<string, number>();
  for (let i: number = 0; i < LAB_CODE_PRIORITY.length; i++) {
    LAB_CODE_RANK.set(LAB_CODE_PRIORITY[i], i);
  }
  const OTHER_LAB_CODE_RANK: number = LAB_CODE_PRIORITY.length;
  const BLANK_LAB_CODE_RANK: number = LAB_CODE_PRIORITY.length + 1;

  function rankA(value: CellValue): number {
    const t: string = String(value);
    if (t === "") return BLANK_LAB_CODE_RANK;

    const exact: number | undefined = LAB_CODE_RANK.get(t);
    if (exact !== undefined) return exact;

    return OTHER_LAB_CODE_RANK;
  }
  //endregion

  //region 2 Short name priority (Col B)
  // 2) Column B (shortName): sort by the Short name priority list
  // Smaller number = earlier position.
  // The rank is the short name index in the SHORT_NAME_PRIORITY array above
  // Build a lookup table from SHORT_NAME_PRIORITY: key = short name, value = ranking.
  const SHORT_NAME_RANK: Map<string, number> = new Map<string, number>();
  for (let i: number = 0; i < SHORT_NAME_PRIORITY.length; i++) {
    SHORT_NAME_RANK.set(SHORT_NAME_PRIORITY[i], i);
  }

  // These three are not real short names; they are placeholder ranks in SHORT_NAME_PRIORITY:
  // Short names not in SHORT_NAME_PRIORITY: SM-…, JFSL-…, and other tests each go to one of these levels.
  // Use indexOf to find their positions in SHORT_NAME_PRIORITY instead of hard-coding numbers;
  // adding or removing items in SHORT_NAME_PRIORITY moves these ranks automatically.
  const SM_OTHER_RANK: number = SHORT_NAME_PRIORITY.indexOf('Other "SM-" related tests');
  const JFSL_OTHER_RANK: number = SHORT_NAME_PRIORITY.indexOf('"JFSL-" related tests');
  const OTHER_TEST_RANK: number = SHORT_NAME_PRIORITY.indexOf('Other tests');
  if (SM_OTHER_RANK < 0 || JFSL_OTHER_RANK < 0 || OTHER_TEST_RANK < 0) {
    throw new Error("rankB priority table is missing an 'other' group label");
  }
  // A missing short name (blank cell) goes last.
  const BLANK_RANK: number = SHORT_NAME_PRIORITY.length;

  function rankB(value: CellValue): number {
    const t: string = String(value);

    // Step 1: a blank cell goes last.
    if (t === "") return BLANK_RANK;

    // Step 2: the short name is in the priority table → return its index directly.
    // Map.get returns number or undefined; undefined means "not in the table".
    const exact: number | undefined = SHORT_NAME_RANK.get(t);
    if (exact !== undefined) return exact;

    // Step 3: names not in the table fall into prefix groups (sorted alphabetically in the group later):
    //   SM-…   → the "Other SM-" rank
    //   JFSL-… → the "Other JFSL-" rank
    if (t.indexOf("SM-") === 0) return SM_OTHER_RANK;
    if (t.indexOf("JFSL-") === 0) return JFSL_OTHER_RANK;

    // Any other unlisted name → the final "Other tests" rank.
    return OTHER_TEST_RANK;
  }
  //endregion

  //region 3 Test name — Surface Coating / Substrate (col D)
  // 3) Column D: Surface Coating / Substrate / other
  // Column D is checked three times: first what this part is (coating / substrate / other),
  // then the regulation category, and finally Pb/Cd.
  // D_COAT_OTHERS is the rank for "other"; the name makes the alpha logic below easier to read.
  const D_COAT_OTHERS: number = 2;
  function rankDCoating(value: CellValue): number {
    const t: string = norm(value);
    if (t.indexOf("SURFACE COATING") >= 0) return 0;
    if (t.indexOf("SUBSTRATE") >= 0) return 1;
    return D_COAT_OTHERS;
  }
  //endregion

  //region 4 Country priority (col C)
  // 4) Column C: sort countries by COUNTRY_PRIORITY order
  // The index in COUNTRY_PRIORITY above is the rank.
  // go after all known countries, and blanks one level after that.
  const COUNTRY_RANK: Map<string, number> = new Map<string, number>();
  for (let i: number = 0; i < COUNTRY_PRIORITY.length; i++) {
    COUNTRY_RANK.set(COUNTRY_PRIORITY[i], i);
  }
  const OTHER_COUNTRY_RANK: number = COUNTRY_PRIORITY.length;
  const BLANK_COUNTRY_RANK: number = COUNTRY_PRIORITY.length + 1;

  function rankC(value: CellValue): number {
    const t: string = String(value);
    if (t === "") return BLANK_COUNTRY_RANK;

    const exact: number | undefined = COUNTRY_RANK.get(t);
    if (exact !== undefined) return exact;

    return OTHER_COUNTRY_RANK;
  }
  //endregion

  //region 5 Test name — standard / regulation (col D)
  // 5) Column D: ASTM / 16 CFR / CPSIA / California / Minnesota / other / blank
  // The "other" rank is D_STD_OTHERS (5); blank is 6.
  // Note: other (5) and blank (6) are not sorted alphabetically. Letters only come in when both are "other",
  // and that comparison waits until rule 6 (Pb/Cd) is also tied — see the note in sort below.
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
  //endregion

  //region 6 Test name — Pb / Cd (col D)
  // 6) Column D: Pb / Cd / other
  // contains "PB" → 0, contains "CD" → 1, everything else → 2.
  // norm has already uppercased it, so indexOf("PB") is case-insensitive.
  function rankDSubstance(value: CellValue): number {
    const t: string = norm(value);
    if (t.indexOf("PB") >= 0) return 0;
    if (t.indexOf("CD") >= 0) return 1;
    return 2;
  }
  //endregion

  //region Sort order and comparator
  const order: number[] = [];
  // order = [0, 1, 2, …, rowCount - 1]: each position starts with its original row number.
  // We do not move the data; we only sort this list of row numbers. Afterward it says which original row goes in each new position.
  for (let i: number = 0; i < rowCount; i++) {
    order.push(i);
  }

  // Precompute each row B rank into bRanks.
  // The comparator can use bRanks[x] / bRanks[y] directly,
  // instead of running norm + Map lookup again on every comparison.
  const bRanks: number[] = [];
  for (let i: number = 0; i < rowCount; i++) {
    bRanks.push(rankB(keys[i][COL.shortName]));
  }

  order.sort((x: number, y: number) => {
    // This comparator is the core of sort: negative → x comes first, positive → y comes first,
    // 0 → tied (sort keeps the original order when tied).
    // The code walks down the rules: the next rule runs only when the previous one ties.
    // x and y are original row numbers, so keys[x] is the A–D values of row x.

    // 1) A
    // Rule 1: column A by LAB_CODE_PRIORITY (rankA).
    // Unknown lab codes share a rank and are sorted alphabetically; blanks come last.
    const a1r: number = rankA(keys[x][COL.lab]);
    const a2r: number = rankA(keys[y][COL.lab]);
    if (a1r !== a2r) return a1r - a2r;
    if (a1r !== BLANK_LAB_CODE_RANK) {
      const a1: string = norm(keys[x][COL.lab]);
      const a2: string = norm(keys[y][COL.lab]);
      if (a1 < a2) return -1;
      if (a1 > a2) return 1;
    }

    // 2) B
    // Rule 2: column B by rankB; within the same rank, alphabetical A→Z.
    const b1r: number = bRanks[x];
    const b2r: number = bRanks[y];
    if (b1r !== b2r) return b1r - b2r;
    // Same rank (except blank) → alphabetical A→Z.
    // Priority-list names are unique, so equal rank = same name; letters do not change the order.
    // This step matters for the "Other SM-", "Other JFSL-", and "Other tests" groups.
    // All blanks share a rank; they need no letter comparison and go on to the next rule.
    if (b1r !== BLANK_RANK) {
      const b1: string = norm(keys[x][COL.shortName]);
      const b2: string = norm(keys[y][COL.shortName]);
      if (b1 < b2) return -1;
      if (b1 > b2) return 1;
    }

    // 3) D: Surface Coating / Substrate
    // Rule 3: column D — Surface Coating first, Substrate next, other last.
    const d1c: number = rankDCoating(keys[x][COL.testName]);
    const d2c: number = rankDCoating(keys[y][COL.testName]);
    if (d1c !== d2c) return d1c - d2c;

    // 4) C
    // Rule 4: column C in COUNTRY_PRIORITY order (rankC returns the index).
    // Same rank only happens for unknown countries or the two Hong Kong spellings; sort alphabetically there.
    const c1r: number = rankC(keys[x][COL.country]);
    const c2r: number = rankC(keys[y][COL.country]);
    if (c1r !== c2r) return c1r - c2r;
    if (c1r !== BLANK_COUNTRY_RANK) {
      const c1: string = norm(keys[x][COL.country]);
      const c2: string = norm(keys[y][COL.country]);
      if (c1 < c2) return -1;
      if (c1 > c2) return 1;
    }

    // 5) D: ASTM / 16 CFR / CPSIA / California / Minnesota
    // Rule 5: the regulation category in column D. First sort by rankDStd level.
    const d1s: number = rankDStd(keys[x][COL.testName]);
    const d2s: number = rankDStd(keys[y][COL.testName]);
    if (d1s !== d2s) return d1s - d2s;

    // There is a subtlety with "other" in rule 5: the rule says to sort "other" alphabetically,
    // but the rules are applied in this order: rule 5 (standard), then rule 6 (Pb/Cd),
    // and only then the alphabetical order for rule-5 "other".
    // So only compute the alphabetical result (-1 / 0 / 1), store it in alpha, and do not return yet;
    // after rule 6 is compared and still tied, alpha decides.
    // (If we returned now, "Total Pb" would mix with other names like "TSCA" alphabetically,
    //   instead of grouping Pb first and then Cd.)
    let alpha: number = 0;
    if (d1s === D_STD_OTHERS) {
      const t1: string = norm(keys[x][COL.testName]);
      const t2: string = norm(keys[y][COL.testName]);
      if (t1 < t2) alpha = -1;
      else if (t1 > t2) alpha = 1;
    }

    // 6) D: Pb / Cd
    // Rule 6: contains PB → contains CD → other. Pb/Cd grouping happens here.
    const d1p: number = rankDSubstance(keys[x][COL.testName]);
    const d2p: number = rankDSubstance(keys[y][COL.testName]);
    if (d1p !== d2p) return d1p - d2p;

    // Finally, use the alphabetical order for rule-5 "other".
    // All the middle rules have tied by now, so the saved alpha is used.
    // If alpha is also 0 (same letters), the final check below runs.
    if (alpha !== 0) return alpha;

    // Stable sort
    // All six rules tie → sort by original row number x - y.
    // Smaller row number first, so tied rows keep their original top-to-bottom order.
    // JavaScript sort is already stable; this line states "keep original order on a tie" explicitly.
    return x - y;
  });
  //endregion

  //region Write back
  const out: CellValue[][] = [];
  // Turn the sorted row numbers back into real data: order[k] says which original row goes in position k.
  // For example, order [2, 0, 1] outputs [values[2], values[0], values[1]].
  // Finally setValues writes the whole test-table range back (whole rows at once, not row by row).
  for (let k: number = 0; k < order.length; k++) {
    out.push(values[order[k]]);
  }
  dataRange.setValues(out);
  console.log("已重排 " + rowCount + " 列");
  //endregion
  // ┄ [SORT:CODE:END]
}

function layoutTestRange(sheet: ExcelScript.Worksheet, dataRange: ExcelScript.Range): void {
  const startRow: number = dataRange.getRowIndex();
  const rowCount: number = dataRange.getRowCount();

  // ══════════════════════════════════════════════════════
  // Part 2: Layout
  //   Goal: make the test-table rows as short as possible without clipping text or turning off wrap.
  //   Tools: D 40–100, E 15–40, H+I total 30–50 (unit: Excel column-width characters; only I changes, H fixed).
  //   Method: open all three widths to maximum → autofitRows measures the theoretical minimum row height,
  //           then shrink each column to the smallest width that keeps the same row height (no wasted width).
  //   D/E are not merged → let autofitRows handle them; H:I is merged → estimate ourselves (16.5pt per line).
  // ══════════════════════════════════════════════════════

  // ┄ [LAYOUT:CODE:BEGIN] (test-layout.js extracts this block to run; keep the marker)
  //region Layout settings and unit conversion
  // ── Tunable parameters (width = Excel character units, height = pt) ─────────
  const D_MIN_CH: number = 40;      // D: minimum width
  const D_MAX_CH: number = 100;     // D: maximum width
  const E_MIN_CH: number = 15;      // E: minimum width
  const E_MAX_CH: number = 40;      // E: maximum width
  const HI_MIN_CH: number = 30;     // H+I reference minimum (if below, only log a warning; do not force widening)
  const HI_MAX_CH: number = 50;     // H+I maximum total width (only I is adjusted; H is fixed)
  const MIN_ROW_PT: number = 33;    // Minimum row height
  const LINE_PT: number = 16.5;     // Height of one line of text in H:I
  const FILL: number = 0.88;        // Width discount: prefer wrapping early over clipping
  const EPS_PT: number = 0.51;      // Row-height comparison tolerance (Excel rounds)
  const WIDTH_STEP_CH: number = 0.5; // Returned column widths are always multiples of 0.5 (if the step is 1, use 1)

  // Excel column width: the UI (Format → Column Width) shows "characters" up to 2 decimals, e.g. 24.83;
  // the API takes "pt". Conversion (this is how Excel calculates it; do not round here or values will not match back):
  //   width pt = (characters * 7 + 5) * 0.75
  function charsToPt(ch: number): number {
    return (ch * 7 + 5) * 0.75;
  }
  function ptToChars(pt: number): number {
    const c: number = (pt / 0.75 - 5) / 7;
    return c > 1 ? c : 1;
  }
  //endregion

  //region Text wrapping and merged cells
  // Read A–L once to avoid per-cell API calls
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

  // Simulate Excel wrapping: split English by word and Chinese by character; hard-break a word only when wider than the line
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

  // Merged areas (empty array if none)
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
  //endregion

  //region Width, height and wrap helpers
  // ── Column indices: D=3, E=4, H=7, I=8 ────────────────────
  const H_CHARS: number = ptToChars(sheet.getRange("H:H").getFormat().getColumnWidth());
  const I_CURRENT_CH: number = ptToChars(sheet.getRange("I:I").getFormat().getColumnWidth());
  // H+I may only grow, not shrink: lower bound = current I; upper bound = HI_MAX_CH total
  // (H may be a decimal like 24.83, so "align to 0.5" applies to I, not the total)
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

  // H:I merged cell: width = H (fixed) + I (adjustable); returns how many lines this row needs
  function linesHI(r: number, hiCh: number): number {
    const sp = spanOf(r, 7);
    const text: string = cellText(sp.r1, sp.c1);
    if (!text) return 1;
    const iCh: number = hiCh - H_CHARS > 1 ? hiCh - H_CHARS : 1;
    return Math.max(1, wrapLineCount(text, (H_CHARS + iCh) * FILL));
  }

  // A merged cell spanning several rows shares its height evenly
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

  // Enable wrap text (H is the top-left of H:I; enabling only I does nothing)
  const WRAP_COLUMNS: string[] = ["D", "H", "I"];
  for (let w: number = 0; w < WRAP_COLUMNS.length; w++) {
    sheet.getRange(WRAP_COLUMNS[w] + ":" + WRAP_COLUMNS[w]).getFormat().setWrapText(true);
  }
  //endregion

  //region Step 1 — measure target height
  // ── Step 1: open all widths to maximum; measure the theoretical minimum row height ──────────────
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
  //endregion

  //region Step 2 — smallest fitting widths
  // ── Step 2: find the smallest width that still keeps targetH ──────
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

  // Find the smallest width that still keeps targetH. Width is continuous (Excel can use 0.01 characters),
  // so binary-search; fits is monotonic in width (wider never means more lines), so it converges.
  function snapUp(ch: number, maxCh: number): number {
    return Math.min(maxCh, Math.ceil(ch / WIDTH_STEP_CH) * WIDTH_STEP_CH);
  }

  function smallestFitting(minCh: number, maxCh: number, fits: (ch: number) => boolean): number {
    // If it already fits, keep the original value (for the H+I path this means no change; avoid widening by 0.3)
    if (fits(minCh)) return minCh;
    if (!fits(maxCh)) return maxCh;   // Still does not fit at max: cap at max and let the caller warn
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
    // Round up to a multiple of 0.5 (rounding up guarantees it fits; 0.1 less could wrap)
    return snapUp(hi, maxCh);
  }

  const dCh: number = smallestFitting(D_MIN_CH, D_MAX_CH, fitsD);
  const eCh: number = smallestFitting(E_MIN_CH, E_MAX_CH, fitsE);
  const iCh: number = smallestFitting(I_FLOOR_CH, I_MAX_CH, fitsHI);
  const hiCh: number = H_CHARS + iCh;
  //endregion

  //region Step 3 — apply widths and measure
  // ── Step 3: apply widths → autofit → take the largest of the three ──────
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
  //endregion

  //region Step 4 — apply row heights and report
  // ── Step 4: apply row heights (merge consecutive equal heights into one write) ──────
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
  //endregion
  // ┄ [LAYOUT:CODE:END]
}
