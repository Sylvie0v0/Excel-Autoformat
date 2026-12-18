#!/usr/bin/env node
/**
 * test-layout.js — tests the layout block (LAYOUT:CODE) of excel-autoformat.ts
 *
 * Same method as test-sort.js: extracts the LAYOUT:CODE block and runs it with a
 * fake ExcelScript API (sheet / dataRange / column widths / row heights / merged areas).
 *
 * Fake autofit model: only D and E are measured (merged H:I is ignored, as observed).
 * Wrapping is simulated without FILL (Excel itself does not apply our 0.88), so the
 * model wraps more loosely than the script's estimate → if the script's row height
 * is ≥ what the model needs, the text will not be clipped.
 *
 * Checks: widths are in range, H+I is within 30–50, row height ≥ 33, no text is
 * clipped, and two runs with the same input give the same result.
 *
 * Usage: node excel-lib/test-layout.js
 */

const fs = require("node:fs");
const path = require("node:path");
const { spawnSync } = require("node:child_process");

const LIB = __dirname;
const SRC = path.join(LIB, "..", "excel-autoformat.ts");
const HARNESS = path.join(LIB, ".layout-harness.tmp.ts");

const src = fs.readFileSync(SRC, "utf8").split("\n");
const begin = src.findIndex((l) => l.includes("[LAYOUT:CODE:BEGIN]"));
const end = src.findIndex((l) => l.includes("[LAYOUT:CODE:END]"));
if (begin < 0 || end < 0 || begin >= end) {
  console.error("✗ 在 excel-autoformat.ts 找不到 LAYOUT:CODE 區塊");
  process.exit(1);
}
const fragment = src.slice(begin + 1, end).join("\n");
const settingsBegin = src.findIndex((l) => l.includes("[SETTINGS:BEGIN]"));
const settingsEnd = src.findIndex((l) => l.includes("[SETTINGS:END]"));
if (settingsBegin < 0 || settingsEnd < 0 || settingsBegin >= settingsEnd) {
  console.error("✗ 在 excel-autoformat.ts 找不到 SETTINGS 區塊");
  process.exit(1);
}
const settingsFragment = src.slice(settingsBegin + 1, settingsEnd).join("\n");

// ── Test cases: texts[r][c]; only c=3(D), 4(E), 7(H) are used ──────────
const CASES = [
  {
    name: "短文字：D/E 縮到最小；I 不准縮，維持 25",
    widthsCh: [30, 20, 20, 70, 20, 20, 20, 25, 25, 15, 15, 15],
    texts: [
      ["C1", "", "", "ASTM F963 Total Lead", "Surface Coating", "", "", "Remark A", "", "", "", ""],
      ["C2", "", "", "16 CFR 1303 Total Lead", "Coating", "", "", "", "", "", "", ""],
      ["C3", "", "", "CPSIA Cd", "Substrate", "", "", "Remark C", "", "", "", ""],
    ],
  },
  {
    name: "D 欄文字長（140 字元）：D 撐到「剛好還是 2 行」就停，不硬撐到 100",
    widthsCh: [30, 20, 20, 70, 20, 20, 20, 25, 25, 15, 15, 15],
    texts: [
      ["C1", "", "", "Phthalates (DEHP, DBP, BBP, DINP, DIDP, DnOP) content in plasticized materials of the toy, tested after use and abuse, all colours", "Phthalates", "", "", "", "", "", "", ""],
      ["C2", "", "", "Short", "Coating", "", "", "", "", "", "", ""],
    ],
  },
  {
    name: "E 欄文字長：E 撐大讓 Test point 不換行太多",
    widthsCh: [30, 20, 20, 70, 20, 20, 20, 25, 25, 15, 15, 15],
    texts: [
      ["C1", "", "", "Lead", "Surface Coating, Substrate, Painted parts, Plastic parts and every accessible component of the product", "", "", "", "", "", "", ""],
      ["C2", "", "", "Lead", "Coating", "", "", "", "", "", "", ""],
    ],
  },
  {
    name: "H:I 合併（單列）且備註很長：I 只能往上擴，撐到剛好夠用就停",
    widthsCh: [30, 20, 20, 70, 20, 20, 20, 25, 25, 15, 15, 15],
    merged: [{ r1: 0, r2: 0, c1: 7, c2: 8 }],
    texts: [
      ["C1", "", "", "Lead", "Coating", "", "", "Remark: sample provided by client, testing per ASTM F963 clause 8.3.2, individual colours requested, report to state method and detection limit clearly", "", "", "", ""],
      ["C2", "", "", "Lead", "Coating", "", "", "", "", "", "", ""],
      ["C3", "", "", "Lead", "Coating", "", "", "", "", "", "", ""],
      ["C4", "", "", "Lead", "Coating", "", "", "", "", "", "", ""],
    ],
  },
  {
    name: "H 52 + I 25 已超上限 50 → 不能縮也不能擴，警告後維持原值",
    widthsCh: [30, 20, 20, 70, 20, 20, 20, 52, 25, 15, 15, 15],
    texts: [
      ["C1", "", "", "Lead", "Coating", "", "", "x", "", "", "", ""],
      ["C2", "", "", "Lead", "Coating", "", "", "y", "", "", "", ""],
    ],
  },
  {
    name: "I 現在只有 8 字元、備註很長 → 應該往上擴（不是縮）",
    widthsCh: [30, 20, 20, 70, 20, 20, 20, 25, 8, 15, 15, 15],
    merged: [{ r1: 0, r2: 0, c1: 7, c2: 8 }],
    texts: [
      ["C1", "", "", "Lead", "Coating", "", "", "Remark: sample provided by client, individual colours requested, report to state the method and the detection limit clearly", "", "", "", ""],
      ["C2", "", "", "Lead", "Coating", "", "", "", "", "", "", ""],
    ],
  },
  {
    name: "H 欄 24.83（小數）＋ I 現在 20 → 不加寬（已經夠用），維持 20",
    widthsCh: [30, 20, 20, 70, 20, 20, 20, 24.83, 20, 15, 15, 15],
    texts: [
      ["C1", "", "", "Lead", "Coating", "", "", "x", "", "", "", ""],
      ["C2", "", "", "Lead", "Coating", "", "", "y", "", "", "", ""],
    ],
  },
  {
    name: "全部空白 → 三處都收到最小、每列 33pt",
    widthsCh: [30, 20, 20, 70, 20, 20, 20, 25, 25, 15, 15, 15],
    texts: [
      ["", "", "", "", "", "", "", "", "", "", "", ""],
      ["", "", "", "", "", "", "", "", "", "", "", ""],
    ],
  },
];

// ── Generate the test file ───────────────────────────────
const harness = `// Auto-generated by test-layout.js; deleted after the run
type Cell = string | number | boolean;
type CellValue = Cell;

${settingsFragment}
type Merged = { r1: number; r2: number; c1: number; c2: number };
type Case = { name: string; widthsCh: number[]; texts: Cell[][]; merged?: Merged[] };

const CASES: Case[] = ${JSON.stringify(CASES)};
const EPS: number = 0.51;

// Fake Excel wrapping: no FILL (Excel does not know about our 0.88)
function wrapModel(text: string, width: number): number {
  if (width <= 0) return 1;
  let lines: number = 1;
  let cur: number = 0;
  let i: number = 0;
  const units = (t: string): number => {
    let u: number = 0;
    for (let k: number = 0; k < t.length; k++) u += t.charCodeAt(k) > 255 ? 2 : 1;
    return u;
  };
  while (i < text.length) {
    const ch: string = text.charAt(i);
    if (ch === "\\n") { lines++; cur = 0; i++; continue; }
    let token: string = "";
    if (ch === " ") { token = " "; i++; }
    else if (text.charCodeAt(i) > 255) { token = ch; i++; }
    else {
      while (i < text.length) {
        const c2: string = text.charAt(i);
        if (text.charCodeAt(i) > 255 || c2 === " " || c2 === "\\n") break;
        token += c2; i++;
      }
      if (!token) { token = ch; i++; }
    }
    const u: number = units(token);
    if (u > width) { const extra: number = Math.ceil(u / width) - 1; lines += extra; cur = u - extra * width; continue; }
    if (cur + u > width && cur > 0) { lines++; cur = 0; }
    cur += u;
  }
  return lines;
}

function charsOf(ch: number): number { return ch > 1 ? ch : 1; }

function runCase(c: Case): { widths: number[]; heights: number[]; logs: string[] } {
  const texts: Cell[][] = c.texts.map((r) => { const row: Cell[] = []; for (let i = 0; i < 12; i++) row.push(r[i] ?? ""); return row; });
  const widths: number[] = c.widthsCh.slice();   // stored in "characters"
  const merged: Merged[] = c.merged ? c.merged.slice() : [];
  const rowCount: number = texts.length;
  const startRow: number = 0;
  let heights: number[] = new Array(rowCount).fill(33);
  const logs: string[] = [];
  const realLog = console.log;
  console.log = (m?: unknown): void => { logs.push(String(m)); };

  const colFormat = (c0: number) => ({
    setColumnWidth: (pt: number): void => { widths[c0] = (pt / 0.75 - 5) / 7; },
    getColumnWidth: (): number => (widths[c0] * 7 + 5) * 0.75,
    setWrapText: (_v: boolean): void => {},
    getRowHeight: (): number => 33,
    setRowHeight: (_v: number): void => {},
  });
  const rowFormat = (r0: number, span: number) => ({
    setRowHeight: (pt: number): void => { for (let k = 0; k < span; k++) heights[r0 + k] = pt; },
    getRowHeight: (): number => heights[r0],
    setColumnWidth: (_v: number): void => {},
    getColumnWidth: (): number => 0,
    setWrapText: (_v: boolean): void => {},
  });
  const rangeObj = (r0: number, c0: number, h: number, w: number) => ({
    getValues: (): Cell[][] => {
      const out: Cell[][] = [];
      for (let i = 0; i < h; i++) {
        const row: Cell[] = [];
        for (let j = 0; j < w; j++) row.push(texts[r0 + i] && texts[r0 + i][c0 + j] !== undefined ? texts[r0 + i][c0 + j] : "");
        out.push(row);
      }
      return out;
    },
    getValue: (): Cell => (texts[r0] && texts[r0][c0] !== undefined ? texts[r0][c0] : ""),
    getEntireRow: () => ({ getFormat: () => rowFormat(r0, h) }),
    getFormat: () => colFormat(c0),
  });

  const sheet = {
    getRangeByIndexes: (r: number, c: number, h: number, w: number) => rangeObj(r, c, h, w),
    getRange: (a: string) => {
      const letter = a.split(":")[0];
      const idx = letter.charCodeAt(0) - 65;
      return { getFormat: () => colFormat(idx) };
    },
  };

  const dataRange = {
    getMergedAreas: () => ({
      getAreas: () => merged.map((m) => ({
        getRowIndex: (): number => m.r1,
        getRowCount: (): number => m.r2 - m.r1 + 1,
        getColumnIndex: (): number => m.c1,
        getColumnCount: (): number => m.c2 - m.c1 + 1,
      })),
    }),
    getFormat: () => ({
      autofitRows: (): void => {
        // Fake autofit: only D and E (merged cells are ignored); no FILL
        for (let r = 0; r < rowCount; r++) {
          let h: number = 33;
          for (const cc of [3, 4]) {
            const lines = wrapModel(String(texts[r][cc] ?? ""), charsOf(widths[cc]));
            if (lines * 16.5 > h) h = lines * 16.5;
          }
          heights[r] = h;
        }
      },
    }),
  };

${fragment}

  console.log = realLog;
  return { widths: widths, heights: heights, logs: logs };
}

// ── Validation ─────────────────────────────────────────────────
let pass: number = 0;
let fail: number = 0;
const realLog2 = console.log;

for (const c of CASES) {
  const r1 = runCase(c);
  const r2 = runCase(c);
  const errs: string[] = [];

  const dPx = r1.widths[3];
  const ePx = r1.widths[4];
  const hiPx = r1.widths[7] + r1.widths[8];

  if (dPx < 40 - 0.01 || dPx > 100 + 0.01) errs.push("D 寬 " + dPx.toFixed(1) + " 字元超出 40–100");
  if (ePx < 15 - 0.01 || ePx > 40 + 0.01) errs.push("E 寬 " + ePx.toFixed(1) + " 字元超出 15–40");
  if (c.widthsCh[7] < 50 && hiPx > 50.01 && c.widthsCh[7] + c.widthsCh[8] <= 50.01) errs.push("H+I " + hiPx.toFixed(1) + " 字元超出上限 50");

  for (const w of [dPx, ePx]) {
    if (Math.abs(w * 2 - Math.round(w * 2)) > 0.001) errs.push("欄寬 " + w + " 不是 0.5 的倍數");
  }
  const iBefore = c.widthsCh[8];
  const iAfter = r1.widths[8];
  if (iAfter < iBefore - 0.001) errs.push("I 被縮小了：" + iBefore + " → " + iAfter);
  if (iAfter > iBefore + 0.001 && Math.abs(iAfter * 2 - Math.round(iAfter * 2)) > 0.001) {
    errs.push("I 擴大後沒有對齊 0.5：" + iAfter);
  }
  const sumBefore = c.widthsCh[7] + iBefore;
  if (sumBefore <= 50.001 && hiPx > 50.001) errs.push("H+I 超過上限 50：" + hiPx);
  for (let r = 0; r < r1.heights.length; r++) {
    if (r1.heights[r] < 33 - 0.01) errs.push("第 " + (r + 1) + " 列高 " + r1.heights[r] + "pt 低於 33");
    // No clipping: the number of lines the model (without the discount) needs must fit in the final row height
    for (const cc of [3, 4]) {
      const need = wrapModel(String(c.texts[r][cc] ?? ""), charsOf(r1.widths[cc])) * 16.5;
      if (need > r1.heights[r] + EPS) errs.push("第 " + (r + 1) + " 列 D/E 被切：需要 " + need.toFixed(1) + "pt，只有 " + r1.heights[r]);
    }
  }

  if (JSON.stringify(r1.widths) !== JSON.stringify(r2.widths)) errs.push("跑兩次寬度不一致");
  if (JSON.stringify(r1.heights) !== JSON.stringify(r2.heights)) errs.push("跑兩次列高不一致");

  realLog2("");
  if (errs.length === 0) {
    pass++;
    realLog2("  ok   " + c.name);
    realLog2("       → D=" + dPx + " E=" + ePx + " I=" + r1.widths[8] + "（H+I=" + Math.round(hiPx * 100) / 100 + "）字元，列高 " + r1.heights.join("/") + "pt");
  } else {
    fail++;
    realLog2("  FAIL " + c.name);
    for (const e of errs) realLog2("       " + e);
  }
}

realLog2("");
realLog2(pass + " passed, " + fail + " failed");
if (fail > 0) process.exitCode = 1;
`;

fs.writeFileSync(HARNESS, harness, "utf8");
try {
  const res = spawnSync(process.execPath, [HARNESS], { stdio: "inherit" });
  if (res.error) throw res.error;
  if (res.status === 1) process.exitCode = 1;
} finally {
  fs.unlinkSync(HARNESS);
}
