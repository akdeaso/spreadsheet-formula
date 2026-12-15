# Price-List Diff: every changed/new SKU, 0 VLOOKUPs dragged (Excel 365)

[![make.fun](https://make.fun/badge/u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684.svg)](https://make.fun/bounty/u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684?utm_source=github&utm_medium=readme&utm_campaign=u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684)
[![rank](https://make.fun/badge/u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684/akdeaso/spreadsheet-formula/rank.svg)](https://make.fun/bounty/u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684?utm_source=github&utm_medium=readme&utm_campaign=u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684)
[![reward](https://make.fun/badge/u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684/akdeaso/spreadsheet-formula/reward.svg)](https://make.fun/bounty/u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684?utm_source=github&utm_medium=readme&utm_campaign=u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684)

Entry for the [make.fun](https://make.fun) bounty
[One Spreadsheet Formula That Saves an Hour](https://make.fun/bounty/u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684?utm_source=github&utm_medium=readme&utm_campaign=u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684):
one reusable Excel 365 formula with a tiny example table, a when-to-use
line and an error checklist.

## The formula

**Price-List Diff.** Old prices in `A2:B6` (SKU, price), the supplier's
new list in `D2:E6`; paste one `LET`/`XLOOKUP`/`FILTER` formula in `G2`
and it spills every changed or new SKU with old price, new price and
percentage change. Unchanged SKUs vanish; new SKUs are marked `NEW`.
One paste replaces a VLOOKUP dragged down thousands of rows plus manual
filtering every time a supplier sends a new price list.

## How it works

`main.py` (Python standard library only) audits the formula in code
before writing: it simulates `XLOOKUP(..., NA())` for new SKUs,
`IFNA((new-old)/old, "NEW")`, and the `FILTER` condition over the exact
example table, asserting the three returned rows (A-2 +20%, A-5 NEW,
A-6 -25%) and the 1-1000 character gate. It writes to
`$MAKEFUN_OUTPUT_DIR/entry.txt`, falling back to `/output/entry.txt`.

## Run it

```sh
MAKEFUN_OUTPUT_DIR=/tmp/out python3 main.py
cat /tmp/out/entry.txt
```
