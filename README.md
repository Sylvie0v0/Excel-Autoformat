# Excel Autoformat

This project contains an Office Script that sorts and formats the test table in an Excel breakdown sheet.

The script is in [`excel-autoformat.ts`](excel-autoformat.ts). It finds the table, sorts the rows, and adjusts the layout.

All tunable settings and priority lists are in `getSettings()` at the top of the script.

[繁體中文版 README](README.zh.md)

## Files

```text
├── excel-autoformat.ts          # Active Office Script
├── README.md
├── tsconfig.json                # Local TypeScript settings
├── types/
│   └── office-scripts.d.ts      # ExcelScript API types
├── sources/
│   ├── SortConfigList 1.xlsm
│   └── qima-short-names-2026-12-18.csv
└── excel-lib/
    ├── test-sort.js
    ├── test-layout.js
    └── archive/
```

`sources/` contains reference data. The script does not read these files while running.
See [`excel-lib/README.md`](excel-lib/README.md) for test and archive notes.

## Use in Excel

1. Open the workbook in Excel on the web (Microsoft 365 with Office Scripts).
2. Go to **Automate → New Script**.
3. Replace the editor contents with `excel-autoformat.ts`.
4. Save and run the script.

## Sorting rules

Rows are compared from left to right through these rules:

1. **Column A — Lab code**
2. **Column B — Short name**
3. **Column D — Surface coating or substrate**
4. **Column C — Country**
5. **Column D — Regulation category**
6. **Column D — Substance**

The first matching rule determines the order. When all rules tie, the original row order is kept.

## Layout

The script adjusts wrapped text, column widths, and row heights. Sorting replaces formulas in the test table with values.

## Tests

Run from the project root:

```sh
node excel-lib/test-sort.js
node excel-lib/test-layout.js
npx --yes -p typescript@4.0.3 tsc --noEmit -p tsconfig.json
```
