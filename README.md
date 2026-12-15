# One Spreadsheet Formula That Saves an Hour

[![make.fun](https://make.fun/badge/u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684.svg)](https://make.fun/c/u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684)
[![Rank](https://make.fun/badge/u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684/qolbyadha14/spreadsheet-formula/rank.svg)](https://make.fun/c/u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684)
[![Reward](https://make.fun/badge/u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684/qolbyadha14/spreadsheet-formula/reward.svg)](https://make.fun/c/u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684)

One reusable Excel 365 formula, written by a deterministic
stdlib-only Python program (no network, no random, no clock,
no model call). It lists the bank references missing from a
ledger in one paste — TRIM + XMATCH + FILTER + UNIQUE + SORT —
replacing month-end Ctrl+F-per-ref reconciliation, with a tiny
example table, a when-to-use line and an error checklist. The
program simulates the formula's semantics and checks the
example table's stated result before writing the entry.

## Entry (v1, 996 of 1000 characters)

> EXCEL 365 ONLY — bank refs missing from your ledger
> Paste in E2:
> =SORT(UNIQUE(FILTER(TRIM(A2:A1000),(TRIM(A2:A1000)<>"")*ISNA(XMATCH(TRIM(A2:A1000),TRIM(C2:C1000))),"✓ all matched")))
> Example (A=Bank ref, C=Ledger ref):
> A: INV-101 | INV-102 | ' inv-103 ' | INV-104 | INV-104 | (blank)
> C: INV-101 | INV-103 | INV-105
> E2 spills: INV-102 / INV-104 (spaces+case ignored, duplicate once, blank skipped; none → ✓ all matched)
> When: 900 bank lines vs ledger at month-end — one paste replaces an hour of Ctrl+F per ref, helper columns and dragging; extend 1000 past your last row. Swap A/C for the reverse list.
> Checklist:
> • '00123 (text) never matches 123 (number): same type both columns, keep leading zeros.
> • #SPILL! → clear cells below E2. #NAME? → not Excel 365 (won't run in Sheets/old Excel).
> • Start at row 2: including headers lists 'Bank ref' as missing.
> • UNIQUE hides repeats: INV-104 twice shows once — COUNTIF first if duplicates matter.
> • Semicolon locale: swap commas for ; when pasting.

## Run

```sh
python3 main.py
```

Writes `entry.txt` to `/output` (or `$MAKEFUN_OUTPUT_DIR`).

## Bounty

[One Spreadsheet Formula That Saves an Hour](https://make.fun/c/u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684) on [make.fun](https://make.fun).
