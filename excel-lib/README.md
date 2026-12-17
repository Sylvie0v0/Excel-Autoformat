# excel-lib — tests and archived versions

Run commands from the project root. See [../README.md](../README.md) for the main documentation.

## Active script

`../excel-autoformat.ts` is the active script.

## Tests

```sh
node excel-lib/test-sort.js
node excel-lib/test-layout.js
```

The test scripts run the marked code from `../excel-autoformat.ts` with a small fake ExcelScript API.

Keep the `[SORT:CODE:BEGIN]`, `[SORT:CODE:END]`, `[LAYOUT:CODE:BEGIN]`, and `[LAYOUT:CODE:END]` comments. The tests use them to find the code.

After editing the script, run:

```sh
node excel-lib/test-sort.js
node excel-lib/test-layout.js
npx --yes -p typescript@4.0.3 tsc --noEmit -p tsconfig.json
```

## Convert TypeScript to text

Convert the active script:

```sh
python3 excel-lib/convert-ts-to-txt.py
```

Convert another file or choose the output file:

```sh
python3 excel-lib/convert-ts-to-txt.py path/to/file.ts
python3 excel-lib/convert-ts-to-txt.py path/to/file.ts -o path/to/file.txt
```

## archive/

Retired scripts:

| File | Why it is retired |
|---|---|
| `excel-sort.ts` | Sorting only; fully covered by `excel-autoformat.ts` |
| `excel-automate.ts` | Old layout using `autofitRows`; replaced by the current character-count estimate |
| `excel-fit-a4.ts` | Fit one landscape A4 page; only needed if you want that behaviour again |
| `excel-autoformat.bak-address.ts` | Older "address" layout; rules no longer match current behaviour |
| `excel-*.pre-lib.ts` | Manual versions from before the generation setup |
| `sort-rules.ts`, `build.py` | Shared rule generator from the two-script setup; not needed now that there is one script |
