#!/usr/bin/env node
/**
 * test-sort.js — 驗 excel-autoformat.ts 的排序區塊
 *
 * 做法：把腳本裡 SORT:CODE 那一段抽出來，包一個假的 ExcelScript API
 * （sheet / sel / rowCount / startRow），在 Node 裡跑真實的排序程式碼，
 * 再比對輸出順序。所以測到的是「真正會貼進 Excel 的那份程式碼」。
 *
 * 用法：
 *   node excel-lib/test-sort.js
 *
 * 每列格式：[A, B, C, D, 原索引]——前四欄是排序鍵，第五欄用來追原始位置。
 */

const fs = require("node:fs");
const path = require("node:path");
const { spawnSync } = require("node:child_process");

const LIB = __dirname;
const RULES = path.join(LIB, "..", "excel-autoformat.ts");
const HARNESS = path.join(LIB, ".sort-harness.tmp.ts");

// ── 1. 抽出要測的程式碼 ─────────────────────────────────────

const src = fs.readFileSync(RULES, "utf8").split("\n");
const begin = src.findIndex((l) => l.includes("[SORT:CODE:BEGIN]"));
const end = src.findIndex((l) => l.includes("[SORT:CODE:END]"));
if (begin < 0 || end < 0 || begin >= end) {
  console.error("✗ 在 excel-autoformat.ts 找不到 SORT:CODE 區塊");
  process.exit(1);
}
const fragment = src.slice(begin + 1, end).join("\n");

// ── 2. 測試案例 ────────────────────────────────────────────

const CASES = [
  {
    name: "A 欄 A→Z 主鍵",
    rows: [
      ["C", "S8E", "United States", "ASTM F963 Pb", 0],
      ["A", "S19E", "Europe", "16 CFR 1303 Pb", 1],
      ["B", "THM", "Canada", "CPSIA Pb", 2],
    ],
    expected: [1, 2, 0],
  },
  {
    name: "B 欄固定順序 → 其他(A→Z) → 空白",
    rows: [
      ["T", "Phthalates", "United States", "ASTM F963 Pb", 0],
      ["T", "Zebra", "United States", "ASTM F963 Pb", 1],
      ["T", "", "United States", "ASTM F963 Pb", 2],
      ["T", "S19E", "United States", "ASTM F963 Pb", 3],
      ["T", "THM", "United States", "ASTM F963 Pb", 4],
      ["T", "Alpha", "United States", "ASTM F963 Pb", 5],
      ["T", "S8E", "United States", "ASTM F963 Pb", 6],
    ],
    expected: [6, 3, 4, 5, 0, 1, 2],
  },
  {
    name: "B 欄完整優先順序",
    rows: [
      ["T", "Other tests", "United States", "ASTM F963 Pb", 0],
      ["T", "Boric", "United States", "ASTM F963 Pb", 1],
      ["T", "KMnO4", "United States", "ASTM F963 Pb", 2],
      ["T", "S8E", "United States", "ASTM F963 Pb", 3],
      ["T", "FDA 177.2600", "United States", "ASTM F963 Pb", 4],
      ["T", "Butadiene", "United States", "ASTM F963 Pb", 5],
      ["T", "HCHO-Spot", "United States", "ASTM F963 Pb", 6],
    ],
    expected: [3, 1, 6, 4, 5, 2, 0],
  },
  {
    name: "B 欄 SM-/JFSL-/一般未知值分組",
    rows: [
      ["T", "Zebra test", "United States", "ASTM F963 Pb", 0],
      ["T", "JFSL-Zebra", "United States", "ASTM F963 Pb", 1],
      ["T", "SM-Zebra", "United States", "ASTM F963 Pb", 2],
      ["T", "JFSL-Alpha", "United States", "ASTM F963 Pb", 3],
      ["T", "SM-Alpha", "United States", "ASTM F963 Pb", 4],
      ["T", "Alpha test", "United States", "ASTM F963 Pb", 5],
    ],
    expected: [4, 2, 3, 1, 5, 0],
  },
  {
    name: "B 欄要完全一致（大小寫 / 空白不同就不 match priority）",
    rows: [
      ["T", " phth ", "United States", "ASTM F963 Pb", 0],
      ["T", "s8e", "United States", "ASTM F963 Pb", 1],
    ],
    expected: [0, 1],
  },
  {
    name: "D 欄 Surface Coating → Substrate → 其他",
    rows: [
      ["T", "S8E", "United States", "Substrate only", 0],
      ["T", "S8E", "United States", "Surface Coating", 1],
      ["T", "S8E", "United States", "ASTM F963 Pb", 2],
    ],
    expected: [1, 0, 2],
  },
  {
    name: "C 欄 country group 順序 → 同組(A→Z) → 空白",
    rows: [
      ["T", "S8E", "International", "ASTM F963 Pb", 0],
      ["T", "S8E", "", "ASTM F963 Pb", 1],
      ["T", "S8E", "Zimbabwe", "ASTM F963 Pb", 2],
      ["T", "S8E", "Canada", "ASTM F963 Pb", 3],
      ["T", "S8E", "United States", "ASTM F963 Pb", 4],
      ["T", "S8E", "Europe", "ASTM F963 Pb", 5],
      ["T", "S8E", "Afghanistan", "ASTM F963 Pb", 6],
    ],
    expected: [4, 3, 5, 6, 2, 0, 1],
  },
  {
    name: "C 欄 country group 完整順序（同組按字母；唔喺表嘅去 Other countries）",
    rows: [
      ["T", "S8E", "Brazil", "ASTM F963 Pb", 0],
      ["T", "S8E", "United Kingdom", "ASTM F963 Pb", 1],
      ["T", "S8E", "China", "ASTM F963 Pb", 2],
      ["T", "S8E", "Australia", "ASTM F963 Pb", 3],
      ["T", "S8E", "Canada", "ASTM F963 Pb", 4],
      ["T", "S8E", "United States", "ASTM F963 Pb", 5],
      ["T", "S8E", "Europe", "ASTM F963 Pb", 6],
      ["T", "S8E", "International", "ASTM F963 Pb", 7],
      ["T", "S8E", "", "ASTM F963 Pb", 8],
      ["T", "S8E", "New Zealand", "ASTM F963 Pb", 9],
      ["T", "S8E", "Zimbabwe", "ASTM F963 Pb", 10],
      ["T", "S8E", "Germany", "ASTM F963 Pb", 11],
      ["T", "S8E", "Czech Republic", "ASTM F963 Pb", 12],
      ["T", "S8E", "Japan", "ASTM F963 Pb", 13],
      ["T", "S8E", "South Korea", "ASTM F963 Pb", 14],
      ["T", "S8E", "United Arab Emirates", "ASTM F963 Pb", 15],
      ["T", "S8E", "Hong Kong SAR China", "ASTM F963 Pb", 16],
      ["T", "S8E", "Hong Kong SAR, China", "ASTM F963 Pb", 17],
    ],
    expected: [5, 4, 6, 12, 11, 1, 3, 9, 2, 16, 17, 13, 14, 15, 0, 10, 7, 8],
  },
  {
    name: "D 欄法規順序 ASTM → 16 CFR → CPSIA → California → Minnesota → 其他 → 空白",
    rows: [
      ["T", "S8E", "United States", "Minnesota PFAS", 0],
      ["T", "S8E", "United States", "TSCA", 1],
      ["T", "S8E", "United States", "16 CFR 1303 Pb", 2],
      ["T", "S8E", "United States", "", 3],
      ["T", "S8E", "United States", "California Prop 65", 4],
      ["T", "S8E", "United States", "CPSIA Total Pb", 5],
      ["T", "S8E", "United States", "ASTM F963", 6],
    ],
    expected: [6, 2, 5, 4, 0, 1, 3],
  },
  {
    name: "D 欄「其他」裡 Pb → Cd → 其他，字母順序要等 Pb/Cd 比完",
    rows: [
      ["T", "S8E", "United States", "TSCA", 0],
      ["T", "S8E", "United States", "Total Cd", 1],
      ["T", "S8E", "United States", "DEHP", 2],
      ["T", "S8E", "United States", "Total Pb", 3],
    ],
    expected: [3, 1, 2, 0],
  },
  {
    name: "完全同值時保持原順序（穩定排序）",
    rows: [
      ["T", "S8E", "United States", "ASTM F963 Pb", 0],
      ["T", "S8E", "United States", "ASTM F963 Pb", 1],
      ["T", "S8E", "United States", "ASTM F963 Pb", 2],
      ["T", "S8E", "United States", "ASTM F963 Pb", 3],
    ],
    expected: [0, 1, 2, 3],
  },
  {
    name: "整張表混合（A、B、塗層、地區、法規、物質一起比）",
    rows: [
      ["C", "THM", "Canada", "Surface Coating - Total Pb", 0],
      ["A", "S19E", "Europe", "Substrate - 16 CFR 1303 Pb", 1],
      ["A", "S8E", "United States", "ASTM F963 - Substrate Pb", 2],
      ["A", "S8E", "United States", "Surface Coating - ASTM F963 Pb", 3],
      ["A", "S8E", "United States", "Surface Coating - Total Pb", 4],
      ["A", "S8E", "United States", "Surface Coating - Total Cd", 5],
      ["A", "S8E", "United States", "Surface Coating - TSCA", 6],
      ["A", "Phthalates", "United States", "Surface Coating - DEHP", 7],
      ["A", "", "United States", "Surface Coating - ASTM F963 Pb", 8],
      ["B", "S8E", "International", "Surface Coating - CPSIA Pb", 9],
    ],
    // B 欄（Phth、空白）排在塗層/地區/法規前面，所以 7、8 會落到 A 群最後
    expected: [3, 4, 5, 6, 2, 1, 7, 8, 9, 0],
  },
];

// ── 3. 產生測試檔並執行 ────────────────────────────────────

const harness = `// 由 test-sort.js 自動產生，跑完會刪掉
type Cell = string | number | boolean;
type CellValue = Cell;

const CASES: { name: string; rows: Cell[][]; expected: number[] }[] = ${JSON.stringify(
  CASES.map((c) => ({ name: c.name, rows: c.rows, expected: c.expected }))
)};

function orderOf(input: Cell[][]): number[] {
  const ROWS: Cell[][] = input.map((r) => r.slice());
  const rowCount: number = ROWS.length;
  const startRow: number = 0;
  let RESULT: Cell[][] = [];

  // 假 ExcelScript：keys 只讀前四欄
  const sheet = {
    getRangeByIndexes(r: number, c: number, h: number, w: number) {
      return {
        getValues(): Cell[][] {
          const grid: Cell[][] = [];
          for (let i = 0; i < h; i++) {
            const row: Cell[] = [];
            for (let j = 0; j < w; j++) {
              const src = ROWS[r + i];
              row.push(src && src[c + j] !== undefined ? src[c + j] : "");
            }
            grid.push(row);
          }
          return grid;
        },
      };
    },
  };

  const dataRange = {
    getValues(): Cell[][] {
      return ROWS.map((r) => r.slice());
    },
    setValues(v: Cell[][]): void {
      RESULT = v;
    },
  };

${fragment}

  return RESULT.map((r) => Number(r[4]));
}

let pass: number = 0;
let fail: number = 0;
const quiet = console.log;
console.log = (): void => {};
for (const c of CASES) {
  const got: number[] = orderOf(c.rows);
  const want: number[] = c.expected;
  const ok: boolean = got.length === want.length && got.every((v, i) => v === want[i]);
  console.log = quiet;
  if (ok) {
    pass++;
    console.log("  ok   " + c.name);
  } else {
    fail++;
    console.log("  FAIL " + c.name);
    console.log("       期望 " + JSON.stringify(want) + "，實得 " + JSON.stringify(got));
  }
  console.log = (): void => {};
}
console.log = quiet;
console.log("");
console.log(pass + " passed, " + fail + " failed");
if (fail > 0) {
  process.exitCode = 1;
}
`;

fs.writeFileSync(HARNESS, harness, "utf8");
try {
  const res = spawnSync(process.execPath, [HARNESS], { stdio: "inherit" });
  if (res.error) throw res.error;
  if (res.status !== 0 && res.status !== 1) process.exitCode = 1;
  else if (res.status === 1) process.exitCode = 1;
} finally {
  fs.unlinkSync(HARNESS);
}
