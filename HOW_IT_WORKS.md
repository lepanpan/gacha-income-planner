# How It Works

A quick tour of the formulas behind each tab, for anyone who wants to modify or extend this.

## Rate Config

Just inputs — no real formulas except a sanity check:

- `Total Rate Check` = `SUM(B5:B7)` — confirms your SSR + SR + R rates add up to 100%. Conditional formatting flags it red if they don't.

## Roll Simulator

Each row simulates one pull:

- `Random Roll` = `RAND()` — a fresh random number between 0 and 1 per pull.
- `Result` — nested `IF`, checked in this order:
  1. **Pity check**: if pulls-since-last-SSR is at or past the pity threshold, force `"SSR (Pity)"`.
  2. Otherwise compare the random roll against cumulative probability bands from Rate Config: roll ≤ SSR rate → SSR; roll ≤ SSR rate + SR rate → SR; else R.
- `Cumulative SSR` — running total, +1 every time Result is SSR or SSR (Pity).
- `Pulls Since Last SSR` — resets to 0 on an SSR, otherwise increments.

The table is built out 500 rows deep so it can handle up to 500 simulated pulls. A data validation rule on the pull-count cell keeps inputs within that range (1–500) so the Dashboard's lookups never go out of bounds.

## Income & Spending

**Part 1 (Monthly Summary)** is fully derived — no manual inputs. Each month's Income and Spending are calculated with `SUMIFS` against the daily log, filtered by month:

```
=SUMIFS($C$21:$C$120, $E$21:$E$120, A5, $C$21:$C$120, ">0")
```

**Part 2 (Daily Balance Log)** is where you type in dates and your current total balance:

- `Change ($)` = difference between today's balance and the last logged balance.
- `Status` = `"Gain"` or `"Spent"` depending on the sign of Change, with conditional formatting (green/red).
- `Month` (hidden helper column) = `TEXT(date, "MMM")`, used by Part 1's SUMIFS to bucket entries by month.

Note: an entry needs a date to get counted in the monthly rollup — if you log a balance without a date, it won't show up in Part 1's totals.

## Dashboard

Pulls everything together with cross-sheet references:

- `INDEX` grabs the cumulative SSR count at the exact pull number you simulated.
- `COUNTIF` (wrapped in `INDEX`) counts SR/R results up to that same pull number.
- Financial stats reference the Income & Spending TOTAL row directly.
- Charts (pie for pull breakdown, bar for income vs. spending) just plot the cells above — no extra logic.
