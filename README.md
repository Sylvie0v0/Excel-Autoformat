# Excel Autoformat

An Office Script for Excel that sorts and formats a sample-breakdown test table.

The whole script lives in one file, [`excel-autoformat.ts`](excel-autoformat.ts). It finds the test table automatically, sorts its rows, then adjusts the column widths and row heights.

[繁體中文版 README](README.zh.md)

## Project structure

```text
Excel Autoformat/
├── excel-autoformat.ts          # The active Office Script (single source of truth)
├── README.md
├── tsconfig.json                # Local TypeScript check (noEmit)
├── types/
│   └── office-scripts.d.ts      # ExcelScript API type definitions for the editor
├── sources/
│   ├── SortConfigList 1.xlsm    # Reference workbook for the priority configuration
│   └── qima-short-names-2026-12-18.csv
└── excel-lib/
    ├── test-sort.js             # Sort tests
    ├── test-layout.js           # Layout tests
    └── archive/                 # Retired scripts and old helpers
```

- `sources/` contains reference inputs: `SortConfigList 1.xlsm` for priority configuration and `qima-short-names-2026-12-18.csv`, a snapshot of `TEST_SHORT_NAME` values from the QIMAlabs data config.
- The files in `sources/` are reference data; the script does not read them at runtime.
- `excel-lib/README.md` has notes on the tests and the retired scripts in `archive/`.

## Installation

### Use the script in Excel

1. Open the workbook in Excel on the web (Microsoft 365 with Office Scripts).
2. Go to **Automate → New Script**.
3. Replace the editor contents with the whole of `excel-autoformat.ts`.
4. Rename the script if you like, then click **Save**.

There is no build step: the same `.ts` file is what you paste into Excel's Office Script editor.

### Local editing and type checking (optional)

Open this folder in PyCharm (or VS Code).

- `tsconfig.json` includes `excel-autoformat.ts` and `types/**/*.d.ts`.
- `types/office-scripts.d.ts` provides the `ExcelScript` namespace so the editor knows types such as `ExcelScript.Range` and `ExcelScript.Worksheet`.
- Run a local type check with TypeScript 4.0.3 (the version used by Office Scripts):

```sh
npx --yes -p typescript@4.0.3 tsc --noEmit -p tsconfig.json
```

No `npm install` or build step is required.

## How to use

1. Open the breakdown worksheet and make it the **active sheet**.
2. Make sure the test-table header is in **row 7** and that **F7 contains `Breakdown version`**.
3. Run `excel-autoformat` from **Automate** (for example: Automate → All Scripts → the script → Run).
4. **Do not select a range first.** The script finds the range itself.

The script will:

- check F7 is `Breakdown version`; if not, it prints a message and stops without changing the sheet;
- use `F7.getSurroundingRegion()` to find the test table and take **A8:I\<last row\>** as the data range (header row 7 is excluded);
- sort the rows using the six rules below;
- adjust the column widths and row heights;
- print a summary (range, row count, widths, minimum row height).

### What counts as a row

The data rows are the rows directly below the F7 header, up to the first blank row. The current breakdown template has one blank row after the test table (before the specimen table), and this is what bounds the range.

## Sorting rules

Rows are compared in this order; the next rule is used only when the previous rule ties.

1. **Column A — Lab code**: order of `LAB_CODE_PRIORITY` (starts `C15`, `C07`, `C11`, … and ends `UTLS-M`, `AFSH-M`). Unknown lab codes are sorted alphabetically and placed after the known ones; blanks go last.
2. **Column B — Short name**: order of `SHORT_NAME_PRIORITY`. Unknown names in the `SM-` group, `JFSL-` group, and all other tests are sorted alphabetically; blanks go last.
3. **Column D — Surface Coating / Substrate**: rows containing `Surface Coating` come first, then `Substrate`, then everything else.
4. **Column C — Country**: order of `COUNTRY_PRIORITY`. Unknown countries go after the known ones; blanks go last.
5. **Column D — Regulation category**: `ASTM` → `16 CFR` → `CPSIA` → `California` → `Minnesota` → other → blank. For the "other" group, alphabetical order is applied only after rule 6 below.
6. **Column D — Substance**: `Pb` → `Cd` → other.

If all six rules still tie, the original row order is kept (stable sort by the original row number).

All priority arrays are grouped in one `Priority lists` region near the top of `sortTestRange`:

- `LAB_CODE_PRIORITY`
- `SHORT_NAME_PRIORITY`
- `COUNTRY_PRIORITY`

Note for rule 5: the alphabetical order for the "other" group is saved in `alpha` and only applied after rule 6 (Pb/Cd) has also been compared. This keeps Pb rows together before Cd rows.

## Layout

After sorting, the test table is laid out:

- **Column D width**: 40–100 characters
- **Column E width**: 15–40 characters
- **H+I total width**: 30–50 characters (H is fixed; only I is adjusted)
- **Minimum row height**: 33 pt
- **Height per line of wrapped text in H:I**: 16.5 pt
- **Fill ratio**: 0.88 (wrap a little early rather than clip text)

The script first opens the widths to their maximum and lets Excel's `autofitRows` measure the minimum possible row height for each row. It then binary-searches for the narrowest width for D, E and I that still keeps the same row height. Finally it applies the row heights, grouping consecutive rows with the same height into one write.

Things to know:

- Sorting **replaces formulas in the test-table range with values**.
- Width and wrap settings apply to whole columns D, E, H and I. This also affects other tables on the same sheet (for example the specimen table).
- The script does not modify the specimen table's rows.

## Tests and development

Run both test scripts from the project root:

```sh
node excel-lib/test-sort.js
node excel-lib/test-layout.js
```

And the TypeScript check:

```sh
npx --yes -p typescript@4.0.3 tsc --noEmit -p tsconfig.json
```

The tests extract the actual code between these comment markers and run it in Node with a small fake ExcelScript API:

- `[SORT:CODE:BEGIN]` … `[SORT:CODE:END]`
- `[LAYOUT:CODE:BEGIN]` … `[LAYOUT:CODE:END]`

**Do not delete or rename these markers.** They are only comments, so they do not affect the Excel script.

When changing sorting rules, add or update a test case and compute its `expected` order by hand. After editing `excel-autoformat.ts`, paste the new file into Excel again to update the saved script.

The code is split into these top-level functions:

- `main(workbook)` — reads the active sheet and calls the three functions below.
- `findTestRange(sheet)` — checks F7, finds the table, and returns A8:I\<last row\>.
- `sortTestRange(sheet, dataRange)` — reads the sort keys, sorts the row order, and writes the rows back.
- `layoutTestRange(sheet, dataRange)` — width sizing, wrapping estimation, and row heights.

The script also contains `//region ... //endregion` comments so sorting and layout sections can be folded in PyCharm.
