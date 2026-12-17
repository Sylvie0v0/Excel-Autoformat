# excel-lib — tests and archived versions

Run the commands below from the project root (`Excel Autoformat/`). The main project documentation is in [../README.md](../README.md).

## Active script

`../excel-autoformat.ts` is the only active script. It finds the test table from the F7 `Breakdown version` header (A8:I<last row>), sorts it, then lays it out.

To install it: Excel → Automate → New Script → paste the whole file → rename → Save.

## Tests

```sh
node excel-lib/test-sort.js
node excel-lib/test-layout.js
```

`test-sort.js` extracts the code between `[SORT:CODE:BEGIN]` and `[SORT:CODE:END]`, runs it in Node with a fake ExcelScript API, and compares the order of the output rows.

`test-layout.js` does the same with `[LAYOUT:CODE:BEGIN]` / `[LAYOUT:CODE:END]` and checks the resulting column widths and row heights.

**Do not delete those marker comments.** They are how the tests find the code that is pasted into Excel.

The source of truth for sorting is still `../excel-autoformat.ts`. After editing it, run:

```sh
node excel-lib/test-sort.js
node excel-lib/test-layout.js
npx --yes -p typescript@4.0.3 tsc --noEmit -p tsconfig.json
```

## Why these tests exist

The sort is a six-level lexicographic comparison. Some of its rules are subtle: for example, the alphabetical order for the rule-5 "other" group is deliberately deferred until rule 6 (Pb / Cd) has been compared. This is easy to break, so the tests run the real code that is pasted into Excel instead of a copy.

- A case is a list of rows in the format `[A, B, C, D, original index]`; the test compares the resulting order.
- When adding a rule, add a case and work out its `expected` order by hand. Do not copy the program's output into `expected`, or the test would only be testing itself.

## archive/

Retired scripts kept for reference:

| File | Why it is retired |
|---|---|
| `excel-sort.ts` | Sorting only; fully covered by `excel-autoformat.ts` |
| `excel-automate.ts` | Old layout using `autofitRows`; replaced by the current character-count estimate |
| `excel-fit-a4.ts` | Fit one landscape A4 page; only needed if you want that behaviour again |
| `excel-autoformat.bak-address.ts` | Older "address" layout; rules no longer match current behaviour |
| `excel-*.pre-lib.ts` | Manual versions from before the generation setup |
| `sort-rules.ts`, `build.py` | Shared rule generator from the two-script setup; not needed now that there is one script |
