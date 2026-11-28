# LLM extraction benchmark

Generated 2026-11-26 · tokens: **estimate (characters ÷ 4)** · facts: bench/truth.json (openpyxl, python-pptx, pypdf).

A fact passes when all of its values appear on one line, in order, as displayed by Excel/PowerPoint (for example `$66M`, `-3.6%`, `2025-01-01`), so the LLM can read them without guessing.

## Summary

| File | Quick script | MarkItDown 0.1.9 | docrender (all rows) | docrender (budget: big sheets profiled) |
|---|---|---|---|---|
| fy2025-workbook.xlsx | 22/24 facts · 80,543 tok | 3/24 facts · 100,072 tok | 24/24 facts · 78,267 tok | 24/24 facts · 823 tok |
| board-deck.pptx | 17/25 facts · 226 tok | 25/25 facts · 529 tok | 25/25 facts · 477 tok | 25/25 facts · 477 tok |
| fy2025-report.pdf | 33/33 facts · 2,388 tok | 33/33 facts · 2,523 tok | 33/33 facts · 702 tok | 33/33 facts · 702 tok |
| **All three** | **72/82 facts · 83,157 tok** | **61/82 facts · 103,124 tok** | **82/82 facts · 79,446 tok** | **82/82 facts · 2,002 tok** |

Attaching the PDF itself instead: ≈ 21,204 tokens (estimate: extracted text + up to 1,568 image tokens × 12 pages, per the PDF support docs).

## Failed facts

**Quick script · fy2025-workbook.xlsx** (2 failed)

- Bar chart exists (title): expected `Quarterly revenue by region`
- Line chart exists (title): expected `Units per month`

**MarkItDown 0.1.9 · fy2025-workbook.xlsx** (21 failed)

- Summary!B2 long date format: expected `Saturday, February 14, 2026 9:30 AM`
- Summary row North: Q1, Total ($M), Growth %, Share %: expected `North` `22,349,850` `$66M` `-3.6%` `20.3%`
- Summary row South: Q1, Total ($M), Growth %, Share %: expected `South` `14,377,459` `$61M` `15.6%` `18.7%`
- Summary row East: Q1, Total ($M), Growth %, Share %: expected `East` `21,994,050` `$61M` `12.2%` `18.6%`
- Summary row West: Q1, Total ($M), Growth %, Share %: expected `West` `13,960,453` `$57M` `2.3%` `17.4%`
- Summary row Central: Q1, Total ($M), Growth %, Share %: expected `Central` `19,774,590` `$82M` `9.7%` `25.0%`
- Orders row 2: ISO date, price, $ revenue, margin %: expected `SO-100000` `2025-01-01` `475.07` `$66,034.73` `26.23%`
- Trend row 2: 'mmm yy' month with its three series values: expected `Jan 25` `356` `141` `315`
- Formats!C3 displays '3.14' (code 0.00): expected `3.14`
- Formats!C4 displays '1,234,567' (code #,##0): expected `1,234,567`
- Formats!C5 displays '1.23E-04' (code 0.00E+00): expected `1.23E-04`
- Formats!C6 displays '3/4' (code # ?/?): expected `3/4`
- Formats!C8 displays '26%' (code 0%): expected `26%`
- Formats!C9 displays '($1,234.50)' (code $#,##0.00_);($#,##0.00)): expected `($1,234.50)`
- Formats!C13 displays '42:00' (code [h]:mm): expected `42:00`
- Formats!C14 displays 'Mar 1, 1900' (code mmm d, yyyy): expected `Mar 1, 1900`
- Formats!C15 displays '128 units' (code @" units"): expected `128 units`
- Formats!C16 displays '123-45-6789' (code 000-00-0000): expected `123-45-6789`
- Formats!C17 displays '2.5M' (code [>=1000000]0.0,,"M";[>=1000]0.0,"K";0): expected `2.5M`
- Bar chart exists (title): expected `Quarterly revenue by region`
- Line chart exists (title): expected `Units per month`

**Quick script · board-deck.pptx** (8 failed)

- Slide 1 speaker notes: expected `Welcome everyone`
- Slide 3 chart series North values: expected `North` `26` `29` `28` `11`
- Slide 3 chart series South values: expected `South` `11` `14` `24` `25`
- Slide 3 chart series East values: expected `East` `15` `28` `13` `10`
- Slide 3 chart series West values: expected `West` `26` `19` `20` `11`
- Slide 3 chart series Mix values: expected `Mix` `38` `27` `21` `14`
- Slide 4 chart series Cirrus values: expected `Cirrus` `109` `150` `174` `186` `238` `270` `313` `351` `387` `397` `451` `467`
- Slide 4 chart series Atlas values: expected `Atlas` `414` `403` `404` `381` `379` `377` `360` `331` `317` `293` `305` `298`

## Timing (ms, single run, this machine)

| File | Quick script | MarkItDown 0.1.9 | docrender (all rows) | docrender (budget: big sheets profiled) |
|---|---|---|---|---|
| fy2025-workbook.xlsx | 811 | 5,894 | 413 | 446 |
| board-deck.pptx | 6 | 127 | 13 | 7 |
| fy2025-report.pdf | 1,042 | 375 | 68 | 57 |

MarkItDown time includes its own Python start-up per file only after the first; quick script and docrender run in one Node process.

Outputs: `bench/out/<tool>/<file>.md`. Reproduce: `python bench/truth.py`, then `MARKITDOWN_PY=<venv python> npx tsx bench/run.ts`.